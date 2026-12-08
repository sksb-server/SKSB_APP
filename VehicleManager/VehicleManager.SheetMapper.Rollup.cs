namespace SKSB_App.VehicleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.DateFilter;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>
/// Declarative rollups for the vehicle workbook. 'AllVehiclesTable' expiry / cost columns are evaluated in C#
/// ([ColumnRollup] / [ColumnCalculate] on <see cref="VehicleDetail"/>) as All-Time totals (the per-date breakdown
/// lives on 'Vehicle Summary'). Workshops' cross-table rollups honour the B2 / C2 date filter on 'Workshops'.
/// </summary>
internal static partial class SheetMapper
{
    private const string FilterAnchorCell = "B2";
    private const string FilterScopeCell = "C2";

    // =========================================================================
    // 1. RECORD-LEVEL CALCULATION (extract + populate pipelines)
    // =========================================================================
    private static void ApplyVehicleCalculations(object wbObj, List<VehicleRecord> masters)
    {
        // 1. Claim-sourced prices on linked rows (unlinked rows keep their read-only legacy DB value).
        var claims = VehicleClaimLink.EnsureCacheLoaded();
        VehicleClaimLink.ResolveAllVehicleCosts(masters, claims);

        // Claim ids linked anywhere in the workbook: an unlinked bucket never re-counts a claim linked on any row.
        var allLinked = new HashSet<long>();
        foreach (var v in masters) allLinked.UnionWith(VehicleClaimLink.CollectLinkedIds(v));

        DateOnly anchor = DateOnly.FromDateTime(DateTime.Today);
        foreach (var vehicle in masters)
        {
            if (string.IsNullOrWhiteSpace(vehicle.VehiclePlate)) continue;

            // 2. Child rollups (linked / legacy row costs) + calculations.
            RuleCalculator.ApplyRecordCalculations(vehicle, null, null, anchor, DateFilterScope.All_Time);
            ApplyNextServiceRollup(vehicle);

            // 3. Unlinked "Out" claims (All-Time GL buckets), then Total Cost recomputed without double counting.
            ApplyUnlinkedClaimBuckets(vehicle, VehicleClaimLink.ComputeUnlinkedAllTime(vehicle.VehiclePlate, allLinked, claims));
        }
    }

    /// <summary>Adds unlinked 906-* / 960-* / other claim totals onto the master cost columns and recomputes Total Cost.</summary>
    private static void ApplyUnlinkedClaimBuckets(VehicleRecord vehicle, VehicleClaimLink.ClaimBucketTotals buckets)
    {
        var d = vehicle.VehicleDetail ??= new VehicleDetail();
        if (buckets.Maintenance != 0m) d.MaintenanceCost = (d.MaintenanceCost ?? 0m) + buckets.Maintenance;
        if (buckets.RoadTaxAndInspection != 0m) d.RoadTaxAndInspectionCost = (d.RoadTaxAndInspectionCost ?? 0m) + buckets.RoadTaxAndInspection;
        d.OtherClaimCost = buckets.OtherClaim != 0m ? buckets.OtherClaim : null;

        decimal?[] parts = { d.FuelCost, d.ServiceCost, d.MaintenanceCost, d.InsuranceCost, d.PermitCost, d.RoadTaxAndInspectionCost, d.OtherClaimCost };
        bool any = parts.Any(p => p.HasValue) || d.InsuranceClaimAmount.HasValue;
        d.TotalCost = any
            ? parts.Sum(p => p ?? 0m) - (d.InsuranceClaimAmount is > 0m ? d.InsuranceClaimAmount.Value : 0m)
            : null;
    }

    // =========================================================================
    // 1b. LIVE MASTER REFRESH (after a Claim ID dropdown toggle; macro thread)
    // =========================================================================
    private static readonly (string Header, Func<VehicleDetail, decimal?> Value)[] MasterCostColumns =
    {
        ("Bought Price", d => d.BoughtPrice),
        ("Sold Price", d => d.SoldPrice),
        ("Service Cost", d => d.ServiceCost),
        ("Maintenance Cost", d => d.MaintenanceCost),
        ("Insurance Cost", d => d.InsuranceCost),
        ("Permit Cost", d => d.PermitCost),
        ("Road Tax and Inspection Cost", d => d.RoadTaxAndInspectionCost),
        ("Insurance Claim", d => d.InsuranceClaimAmount),
        ("Other Claim Cost", d => d.OtherClaimCost),
        ("Total Cost", d => d.TotalCost),
    };

    /// <summary>
    /// Re-extracts the workbook (claim resolution + rollups via <see cref="ApplyVehicleCalculations"/>), bulk-writes the
    /// cost columns of 'AllVehiclesTable' one column at a time, then re-heals it (Total Cost overrides) and 'WorkshopsTable'.
    /// </summary>
    internal static void RefreshMasterRollups()
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;

        var records = ExtractVehicleRecordsWithDiagnostics().Data;
        if (records == null || records.Count == 0) return;
        var byPlate = new Dictionary<string, VehicleRecord>(StringComparer.OrdinalIgnoreCase);
        foreach (var v in records)
            if (!string.IsNullOrWhiteSpace(v.VehiclePlate)) byPlate[v.VehiclePlate.Trim()] = v;

        dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, AllVehicleAliases, MasterSheetName);
        dynamic? table = ws == null ? null : TableMapper.ResolveTable((object)ws, MasterTableName);
        dynamic? body = table?.DataBodyRange;
        if (table == null || body == null) return;

        int rows = (int)body!.Rows.Count;
        int plateCol = FindColumn(table, TableMapper.NormalizeHeader("Vehicle Plate"));
        if (rows <= 0 || plateCol == 0) return;

        object[,] plates = TableMapper.GetRange2DValues(table!.ListColumns[plateCol].DataBodyRange, rows, 1);
        int pLb0 = plates.GetLowerBound(0), pLb1 = plates.GetLowerBound(1);

        using (SheetOperations.Freeze((object?)xlApp))
        {
            foreach (var (header, value) in MasterCostColumns)
            {
                int col = FindColumn(table, TableMapper.NormalizeHeader(header));
                if (col == 0) continue;
                dynamic colRange = table.ListColumns[col].DataBodyRange;
                if ((colRange.Cells[1, 1].Formula?.ToString() ?? string.Empty).StartsWith("=")) continue;

                object[,] current = TableMapper.GetRange2DValues(colRange, rows, 1);
                int cLb0 = current.GetLowerBound(0), cLb1 = current.GetLowerBound(1);
                var output = new object?[rows, 1];
                for (int r = 0; r < rows; r++)
                {
                    string plate = plates[pLb0 + r, pLb1]?.ToString()?.Trim() ?? string.Empty;
                    if (plate.Length > 0 && byPlate.TryGetValue(plate, out var v))
                    {
                        decimal? val = value(v.VehicleDetail ?? new VehicleDetail());
                        output[r, 0] = val.HasValue ? (double)val.Value : null;
                    }
                    else output[r, 0] = current[cLb0 + r, cLb1];
                }
                colRange.Value2 = output;
            }

            try { RuleEvaluator.EvaluateAndHealTable((object)ws!, (object)table); }
            catch (Exception ex) { AppLogger.Warn($"[VehicleManager] AllVehiclesTable heal after claim link skipped: {ex.Message}"); }
        }

        RefreshWorkshopRollups();
    }

    /// <summary>
    /// Fills the UI-only Next Service Type / Odometer / Date columns of 'AllVehiclesTable' from the latest
    /// non-cancelled service of each <see cref="ServiceCategory"/> (each category is its own service cycle).
    /// </summary>
    private static void ApplyNextServiceRollup(VehicleRecord vehicle)
    {
        var detail = vehicle.VehicleDetail ??= new VehicleDetail();

        var latestPerCategory = (vehicle.Services ?? new List<VehicleService>())
            .Where(s => s.Status != VehicleServiceStatus.Cancelled)
            .GroupBy(s => s.ServiceCategory)
            .Select(g => g.OrderByDescending(s => s.ServiceDate).ThenByDescending(s => s.ServiceID).First())
            .ToList();

        var odos = latestPerCategory
            .Where(s => s.NextServiceOdometer.HasValue && s.NextServiceOdometer.Value > 0m)
            .Select(s => s.NextServiceOdometer!.Value)
            .ToList();
        detail.NextServiceOdometer = odos.Count > 0 ? odos.Min() : null;

        var dates = latestPerCategory
            .Where(s => s.NextServiceDate.HasValue && s.NextServiceDate.Value.Year > 1900)
            .Select(s => s.NextServiceDate!.Value)
            .ToList();
        detail.NextServiceDate = dates.Count > 0 ? dates.Min() : null;

        DateOnly today = DateOnly.FromDateTime(DateTime.Today);
        decimal curOdo = detail.CurrentOdometer ?? 0m;

        var overdue = latestPerCategory
            .Where(s => (s.NextServiceDate.HasValue && s.NextServiceDate.Value.Year > 1900 && s.NextServiceDate.Value < today) ||
                        (s.NextServiceOdometer.HasValue && s.NextServiceOdometer.Value > 0m && curOdo >= s.NextServiceOdometer.Value))
            .Select(s => s.ServiceCategory.ToString())
            .Distinct()
            .ToList();

        if (overdue.Count > 0)
        {
            detail.NextServiceType = string.Join(", ", overdue);
            return;
        }

        var candidates = latestPerCategory
            .Where(s => (s.NextServiceDate.HasValue && s.NextServiceDate.Value.Year > 1900) ||
                        (s.NextServiceOdometer.HasValue && s.NextServiceOdometer.Value > 0m))
            .ToList();

        var withDates = candidates.Where(s => s.NextServiceDate.HasValue && s.NextServiceDate.Value.Year > 1900).ToList();
        VehicleService? chosen = withDates.Count > 0
            ? withDates.OrderBy(s => s.NextServiceDate!.Value).First()
            : candidates.OrderBy(s => s.NextServiceOdometer ?? decimal.MaxValue).FirstOrDefault();

        detail.NextServiceType = chosen?.ServiceCategory.ToString() ?? string.Empty;
    }

    // =========================================================================
    // 2. DATE FILTER CHANGE OBSERVER
    // =========================================================================
    private static bool _rollupHooksRegistered;
    private static bool _workshopRefreshQueued;
    private static readonly Action<dynamic, dynamic> _filterObserver = OnFilterCellChanged;

    internal static void RegisterRollupHooks()
    {
        if (_rollupHooksRegistered) return;
        _rollupHooksRegistered = true;
        ParameterCells.RegisterChangeObserver(_filterObserver);
    }

    internal static void UnregisterRollupHooks()
    {
        ParameterCells.UnregisterChangeObserver(_filterObserver);
        _rollupHooksRegistered = false;
    }

    /// <summary>Only decides what changed (Excel event thread); COM mutation is deferred to a queued macro.</summary>
    private static void OnFilterCellChanged(dynamic sh, dynamic target)
    {
        try
        {
            if (SheetOperations.IsTemplateEditMode || SheetOperations.IsMasterTemplateFile()) return;

            dynamic xlApp = ExcelDnaUtil.Application;
            string sheetName = sh.Name?.ToString() ?? string.Empty;
            bool isFilterCell = SheetOperations.Hits(xlApp, target, sh.Range[FilterAnchorCell]) || SheetOperations.Hits(xlApp, target, sh.Range[FilterScopeCell]);
            if (!isFilterCell) return;

            if (WorkshopAliases.Any(a => a.Equals(sheetName, StringComparison.OrdinalIgnoreCase)))
            {
                if (_workshopRefreshQueued) return;
                _workshopRefreshQueued = true;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    _workshopRefreshQueued = false;
                    try { RefreshWorkshopRollups(); }
                    catch (Exception ex) { AppLogger.Error("[VehicleManager] RefreshWorkshopRollups failed", ex); }
                });
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[VehicleManager] OnFilterCellChanged failed", ex);
        }
    }

    // =========================================================================
    // 3. WORKSHOP REFRESH (macro thread)
    // =========================================================================
    /// <summary>Re-evaluates the cross-table rollups of 'WorkshopsTable' after its B2 / C2 changed.</summary>
    private static void RefreshWorkshopRollups()
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;

        dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb!, WorkshopAliases, "Workshops");
        dynamic? table = ws == null ? null : TableMapper.ResolveTable((object)ws, "WorkshopsTable");
        if (table == null) return;

        // Events only (ScreenUpdating / Calculation are intentionally left untouched here).
        using (SheetOperations.FreezeEventsOnly((object?)xlApp)) RuleEvaluator.EvaluateAndHealTable((object)ws!, (object)table!);
    }
}
