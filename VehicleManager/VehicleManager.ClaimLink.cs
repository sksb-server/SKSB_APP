namespace SKSB_App.VehicleManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;

/// <summary>
/// Hybrid claim-sourced costing: Vehicle Manager prices come from Claim Manager (claims_master). Rows link claims via
/// multi-select "Claim ID" cells; unlinked qualifying "Out" claims for a plate roll up into GL buckets; rows with no
/// link keep their read-only legacy DB cost.
/// </summary>
internal static class VehicleClaimLink
{
    // =========================================================================
    // 1. CLAIM CACHE (thread-safe; refreshed on every server load)
    // =========================================================================
    private static readonly object CacheLock = new();
    private static List<VehicleClaimLinkRow> _claims = new();
    private static Dictionary<long, VehicleClaimLinkRow> _byId = new();
    private static Dictionary<string, List<VehicleClaimLinkRow>> _byProject = new(StringComparer.OrdinalIgnoreCase);
    private static bool _cacheLoaded;

    /// <summary>Union of claim ids linked anywhere in the last full resolution (guards per-vehicle double counting).</summary>
    private static HashSet<long> _lastGlobalLinked = new();

    /// <summary>Legacy DB price per "Table|Key" as loaded from the server (restored when every link is removed).</summary>
    private static readonly Dictionary<string, decimal?> LegacyCosts = new(StringComparer.OrdinalIgnoreCase);

    internal static IReadOnlyList<VehicleClaimLinkRow> Claims
    {
        get { lock (CacheLock) return _claims; }
    }

    internal static void RefreshCache(List<VehicleClaimLinkRow>? claims)
    {
        var list = claims ?? new List<VehicleClaimLinkRow>();
        var byId = new Dictionary<long, VehicleClaimLinkRow>();
        foreach (var c in list) byId[c.ClaimId] = c;
        var byProject = IndexByProject(list);
        lock (CacheLock)
        {
            _claims = list;
            _byId = byId;
            _byProject = byProject;
            _cacheLoaded = true;
        }
        try { OfflineSnapshot.Save(list, writeToDatabase: false); }
        catch (Exception ex) { AppLogger.Warn($"[VehicleClaimLink] Claim snapshot save failed: {ex.Message}"); }
    }

    /// <summary>Server read when online, else the offline snapshot. No-op once loaded.</summary>
    internal static IReadOnlyList<VehicleClaimLinkRow> EnsureCacheLoaded()
    {
        lock (CacheLock) { if (_cacheLoaded) return _claims; }

        List<VehicleClaimLinkRow>? list = null;
        if (ServerEnvironment.IsOnline)
        {
            try { list = ServerDispatcher.FetchVehicleQualifyingClaims(); }
            catch (Exception ex) { AppLogger.Warn($"[VehicleClaimLink] Qualifying claim fetch failed: {ex.Message}"); }
        }

        if (list != null) { RefreshCache(list); return Claims; }

        try { list = OfflineSnapshot.Load<List<VehicleClaimLinkRow>>(); }
        catch (Exception ex) { AppLogger.Warn($"[VehicleClaimLink] Claim snapshot load failed: {ex.Message}"); }

        var loaded = list ?? new List<VehicleClaimLinkRow>();
        var byId = new Dictionary<long, VehicleClaimLinkRow>();
        foreach (var c in loaded) byId[c.ClaimId] = c;
        var loadedByProject = IndexByProject(loaded);
        lock (CacheLock)
        {
            _claims = loaded;
            _byId = byId;
            _byProject = loadedByProject;
            _cacheLoaded = true;
            return _claims;
        }
    }

    // =========================================================================
    // 2. LEGACY COST CAPTURE (server rows only)
    // =========================================================================
    private static string LegacyKey(string table, string key) => $"{table}|{key.Trim().ToUpperInvariant()}";

    /// <summary>Remembers the DB prices of freshly loaded server rows (before any claim resolution).</summary>
    internal static void CaptureLegacyCosts(IEnumerable<VehicleRecord> serverVehicles)
    {
        lock (LegacyCosts)
        {
            LegacyCosts.Clear();
            foreach (var v in serverVehicles ?? Enumerable.Empty<VehicleRecord>())
            {
                if (string.IsNullOrWhiteSpace(v.VehiclePlate)) continue;
                string plate = v.VehiclePlate;
                LegacyCosts[LegacyKey("AllVehiclesTable|Bought Price", plate)] = v.VehicleDetail?.BoughtPrice;
                LegacyCosts[LegacyKey("AllVehiclesTable|Sold Price", plate)] = v.VehicleDetail?.SoldPrice;
                foreach (var m in v.Maintenances ?? new()) LegacyCosts[LegacyKey("MaintenancesTable", Id(m.MaintenanceID))] = m.RepairCost;
                foreach (var s in v.Services ?? new()) LegacyCosts[LegacyKey("ServicesTable", Id(s.ServiceID))] = s.Cost;
                foreach (var i in v.Insurances ?? new()) LegacyCosts[LegacyKey("InsurancesTable", Id(i.InsuranceID))] = i.Amount;
                foreach (var p in v.Permits ?? new()) LegacyCosts[LegacyKey("PermitsTable", Id(p.PermitID))] = p.Amount;
                foreach (var r in v.RoadTaxes ?? new()) LegacyCosts[LegacyKey("RoadTaxesTable", Id(r.RoadTaxID))] = r.Amount;
                foreach (var i in v.Inspections ?? new()) LegacyCosts[LegacyKey("InspectionsTable", Id(i.InspectionID))] = i.Amount;
                foreach (var c in v.InsuranceClaims ?? new()) LegacyCosts[LegacyKey("InsuranceClaimsTable", Id(c.ClaimID))] = c.ClaimAmount;
            }
        }
    }

    private static string Id(long id) => id.ToString(CultureInfo.InvariantCulture);

    private static bool TryGetLegacy(string tableKey, string rowKey, out decimal? value)
    {
        lock (LegacyCosts) return LegacyCosts.TryGetValue(LegacyKey(tableKey, rowKey), out value);
    }

    // =========================================================================
    // 3. COST RESOLUTION
    // =========================================================================
    private static bool IsDirection(VehicleClaimLinkRow c, string direction) =>
        string.Equals(c.Direction, direction, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Linked ids present -> sum of qualifying claims in <paramref name="direction"/> (0 when none qualify; never the
    /// legacy value). No ids -> <paramref name="legacy"/> unchanged.
    /// </summary>
    private static decimal? Resolve(string? rawIds, string direction, decimal? legacy, IReadOnlyDictionary<long, VehicleClaimLinkRow> byId)
    {
        long[] ids = ClaimIdLinkHelper.ParseIds(rawIds);
        if (ids.Length == 0) return legacy;
        decimal sum = 0m;
        foreach (long id in ids)
            if (byId.TryGetValue(id, out var c) && IsDirection(c, direction)) sum += c.TotalAmount;
        return sum;
    }

    private static Dictionary<long, VehicleClaimLinkRow> Index(IReadOnlyList<VehicleClaimLinkRow> claims)
    {
        var d = new Dictionary<long, VehicleClaimLinkRow>();
        foreach (var c in claims ?? Array.Empty<VehicleClaimLinkRow>()) d[c.ClaimId] = c;
        return d;
    }

    private static Dictionary<string, List<VehicleClaimLinkRow>> IndexByProject(IEnumerable<VehicleClaimLinkRow>? claims)
    {
        var d = new Dictionary<string, List<VehicleClaimLinkRow>>(StringComparer.OrdinalIgnoreCase);
        foreach (var c in claims ?? Enumerable.Empty<VehicleClaimLinkRow>())
        {
            string key = (c.ProjectId ?? string.Empty).Trim();
            if (key.Length == 0) continue;
            if (!d.TryGetValue(key, out var list)) d[key] = list = new List<VehicleClaimLinkRow>();
            list.Add(c);
        }
        return d;
    }

    /// <summary>Qualifying claims in <paramref name="direction"/> targeting <paramref name="projectCode"/> (empty when none).</summary>
    private static List<VehicleClaimLinkRow> ProjectClaims(string? projectCode, string direction, IReadOnlyDictionary<string, List<VehicleClaimLinkRow>> byProject)
    {
        string key = (projectCode ?? string.Empty).Trim();
        if (key.Length == 0 || !byProject.TryGetValue(key, out var all)) return new List<VehicleClaimLinkRow>();
        return all.Where(c => IsDirection(c, direction)).ToList();
    }

    /// <summary>Project-code claims first (ProjectCode non-empty and matched), else legacy Claim ID matches.</summary>
    private static decimal? ResolveRow(string? projectCode, string? legacyIds, string direction, decimal? legacy,
        IReadOnlyDictionary<long, VehicleClaimLinkRow> byId, IReadOnlyDictionary<string, List<VehicleClaimLinkRow>> byProject)
    {
        var matched = ProjectClaims(projectCode, direction, byProject);
        return matched.Count > 0 ? matched.Sum(c => c.TotalAmount) : Resolve(legacyIds, direction, legacy, byId);
    }

    /// <summary>Claims backing a child row: ProjectCode-matched claims first, else legacy ClaimIds-matched claims.</summary>
    internal static List<VehicleClaimLinkRow> GetClaimsForRow(string? projectCode, string? legacyClaimIds, string direction)
    {
        EnsureCacheLoaded();
        Dictionary<long, VehicleClaimLinkRow> byId;
        Dictionary<string, List<VehicleClaimLinkRow>> byProject;
        lock (CacheLock) { byId = _byId; byProject = _byProject; }

        var matched = ProjectClaims(projectCode, direction, byProject);
        if (matched.Count > 0) return matched;
        var legacy = new List<VehicleClaimLinkRow>();
        foreach (long id in ClaimIdLinkHelper.ParseIds(legacyClaimIds))
            if (byId.TryGetValue(id, out var c) && IsDirection(c, direction)) legacy.Add(c);
        return legacy;
    }

    /// <summary>Every claim id linked anywhere on <paramref name="v"/> (master + 7 child tables, by Claim ID and by Project Code).</summary>
    internal static HashSet<long> CollectLinkedIds(VehicleRecord v, IReadOnlyDictionary<string, List<VehicleClaimLinkRow>>? byProject = null)
    {
        if (byProject == null) lock (CacheLock) byProject = _byProject;
        var set = new HashSet<long>();
        void Add(string? raw) { foreach (long id in ClaimIdLinkHelper.ParseIds(raw)) set.Add(id); }
        void AddProject(string? code, string direction) { foreach (var c in ProjectClaims(code, direction, byProject)) set.Add(c.ClaimId); }
        Add(v.VehicleDetail?.BoughtClaimIds);
        Add(v.VehicleDetail?.SoldClaimIds);
        foreach (var x in v.Maintenances ?? new()) { Add(x.ClaimIds); AddProject(x.ProjectCode, ClaimDirections.Out); }
        foreach (var x in v.Services ?? new()) { Add(x.ClaimIds); AddProject(x.ProjectCode, ClaimDirections.Out); }
        foreach (var x in v.Insurances ?? new()) { Add(x.ClaimIds); AddProject(x.ProjectCode, ClaimDirections.Out); }
        foreach (var x in v.Permits ?? new()) { Add(x.ClaimIds); AddProject(x.ProjectCode, ClaimDirections.Out); }
        foreach (var x in v.RoadTaxes ?? new()) { Add(x.ClaimIds); AddProject(x.ProjectCode, ClaimDirections.Out); }
        foreach (var x in v.Inspections ?? new()) { Add(x.ClaimIds); AddProject(x.ProjectCode, ClaimDirections.Out); }
        foreach (var x in v.InsuranceClaims ?? new()) { Add(x.ClaimIds); AddProject(x.ProjectCode, ClaimDirections.In); }
        return set;
    }

    /// <summary>Linked ids of <paramref name="v"/> plus those linked anywhere in the last full resolution.</summary>
    internal static HashSet<long> LinkedIdsWithGlobal(VehicleRecord v)
    {
        var set = CollectLinkedIds(v);
        lock (CacheLock) set.UnionWith(_lastGlobalLinked);
        return set;
    }

    /// <summary>Applies claim-sourced prices to every linked row / field; unlinked rows keep their legacy DB value.</summary>
    internal static void ResolveAllVehicleCosts(List<VehicleRecord> vehicles, IReadOnlyList<VehicleClaimLinkRow> claims)
    {
        if (vehicles == null) return;
        var byId = Index(claims);
        var byProject = IndexByProject(claims);
        var global = new HashSet<long>();

        foreach (var v in vehicles)
        {
            if (v == null) continue;
            var d = v.VehicleDetail ??= new VehicleDetail();
            d.BoughtPrice = Resolve(d.BoughtClaimIds, ClaimDirections.Out, d.BoughtPrice, byId);
            d.SoldPrice = Resolve(d.SoldClaimIds, ClaimDirections.In, d.SoldPrice, byId);

            foreach (var m in v.Maintenances ?? new()) m.RepairCost = ResolveRow(m.ProjectCode, m.ClaimIds, ClaimDirections.Out, m.RepairCost, byId, byProject);
            foreach (var s in v.Services ?? new()) s.Cost = ResolveRow(s.ProjectCode, s.ClaimIds, ClaimDirections.Out, s.Cost, byId, byProject);
            foreach (var i in v.Insurances ?? new()) i.Amount = ResolveRow(i.ProjectCode, i.ClaimIds, ClaimDirections.Out, i.Amount, byId, byProject);
            foreach (var p in v.Permits ?? new()) p.Amount = ResolveRow(p.ProjectCode, p.ClaimIds, ClaimDirections.Out, p.Amount, byId, byProject);
            foreach (var r in v.RoadTaxes ?? new()) r.Amount = ResolveRow(r.ProjectCode, r.ClaimIds, ClaimDirections.Out, r.Amount, byId, byProject);
            foreach (var i in v.Inspections ?? new()) i.Amount = ResolveRow(i.ProjectCode, i.ClaimIds, ClaimDirections.Out, i.Amount, byId, byProject);
            foreach (var c in v.InsuranceClaims ?? new()) c.ClaimAmount = ResolveRow(c.ProjectCode, c.ClaimIds, ClaimDirections.In, c.ClaimAmount, byId, byProject);

            global.UnionWith(CollectLinkedIds(v, byProject));
        }

        if (vehicles.Count > 1)
            lock (CacheLock) _lastGlobalLinked = global;
    }

    // =========================================================================
    // 4. UNLINKED "OUT" CLAIM BUCKETS (906-* / 960-* / other)
    // =========================================================================
    internal enum ClaimBucket { Maintenance, RoadTaxAndInspection, OtherClaim }

    internal readonly record struct ClaimBucketTotals(decimal Maintenance, decimal RoadTaxAndInspection, decimal OtherClaim)
    {
        public bool IsEmpty => Maintenance == 0m && RoadTaxAndInspection == 0m && OtherClaim == 0m;
    }

    internal static ClaimBucket BucketOf(VehicleClaimLinkRow c)
    {
        string gl = (c.ResolvedGlCode ?? string.Empty).Trim();
        string type = (c.ClaimTypeCode ?? string.Empty).Trim();
        if (gl.StartsWith("906-", StringComparison.OrdinalIgnoreCase) || type == "906-000") return ClaimBucket.Maintenance;
        if (gl.StartsWith("960-", StringComparison.OrdinalIgnoreCase) || type == "960-000") return ClaimBucket.RoadTaxAndInspection;
        return ClaimBucket.OtherClaim;
    }

    /// <summary>Qualifying "Out" claims for <paramref name="vehiclePlate"/> that no row links.</summary>
    internal static List<VehicleClaimLinkRow> ComputeUnlinkedOutBuckets(string vehiclePlate, ISet<long> allLinkedClaimIds, IReadOnlyList<VehicleClaimLinkRow> claims)
    {
        string key = VehicleGlAccountRecord.NormalizePlateKey(vehiclePlate);
        if (key.Length == 0 || claims == null) return new List<VehicleClaimLinkRow>();
        return claims
            .Where(c => IsDirection(c, ClaimDirections.Out)
                        && VehicleGlAccountRecord.NormalizePlateKey(c.VehiclePlate) == key
                        && !(allLinkedClaimIds?.Contains(c.ClaimId) ?? false))
            .ToList();
    }

    private static ClaimBucketTotals Sum(IEnumerable<VehicleClaimLinkRow> rows)
    {
        decimal m = 0m, r = 0m, o = 0m;
        foreach (var c in rows)
        {
            switch (BucketOf(c))
            {
                case ClaimBucket.Maintenance: m += c.TotalAmount; break;
                case ClaimBucket.RoadTaxAndInspection: r += c.TotalAmount; break;
                default: o += c.TotalAmount; break;
            }
        }
        return new ClaimBucketTotals(m, r, o);
    }

    /// <summary>All-Time bucket totals (AllVehiclesTable).</summary>
    internal static ClaimBucketTotals ComputeUnlinkedAllTime(string vehiclePlate, ISet<long> allLinkedClaimIds, IReadOnlyList<VehicleClaimLinkRow> claims) =>
        Sum(ComputeUnlinkedOutBuckets(vehiclePlate, allLinkedClaimIds, claims));

    /// <summary>Bucket totals per Receipt Date (VehicleSummaryTable).</summary>
    internal static Dictionary<DateOnly, ClaimBucketTotals> ComputeUnlinkedByDate(string vehiclePlate, ISet<long> allLinkedClaimIds, IReadOnlyList<VehicleClaimLinkRow> claims) =>
        ComputeUnlinkedOutBuckets(vehiclePlate, allLinkedClaimIds, claims)
            .GroupBy(c => c.ReceiptDate)
            .ToDictionary(g => g.Key, g => Sum(g));

    // =========================================================================
    // 5. MULTI-SELECT "CLAIM ID" DROPDOWNS
    // =========================================================================
    private sealed record LinkColumn(string Table, string ClaimHeader, string CostHeader, string KeyHeader, string Direction, string LegacyTable);

    private static readonly LinkColumn[] LinkColumns =
    {
        new("AllVehiclesTable", "Bought Claim ID", "Bought Price", "Vehicle Plate", ClaimDirections.Out, "AllVehiclesTable|Bought Price"),
        new("AllVehiclesTable", "Sold Claim ID", "Sold Price", "Vehicle Plate", ClaimDirections.In, "AllVehiclesTable|Sold Price"),
        new("MaintenancesTable", "Claim ID", "Repair Total Cost", "Maintenance ID", ClaimDirections.Out, "MaintenancesTable"),
        new("ServicesTable", "Claim ID", "Cost", "Service ID", ClaimDirections.Out, "ServicesTable"),
        new("InsurancesTable", "Claim ID", "Cost", "Insurance Renewal ID", ClaimDirections.Out, "InsurancesTable"),
        new("PermitsTable", "Claim ID", "Cost", "Permit ID", ClaimDirections.Out, "PermitsTable"),
        new("RoadTaxesTable", "Claim ID", "Cost", "Road Tax ID", ClaimDirections.Out, "RoadTaxesTable"),
        new("InspectionsTable", "Claim ID", "Cost", "Inspection ID", ClaimDirections.Out, "InspectionsTable"),
        new("InsuranceClaimsTable", "Claim ID", "Claim Amount", "Insurance Claim ID", ClaimDirections.In, "InsuranceClaimsTable"),
    };

    private const string PlateHeader = "Vehicle Plate";
    private static bool _registered;
    private static bool _rollupQueued;

    internal static void Register()
    {
        if (_registered) return;
        _registered = true;
        CustomDropdowns.Register(AppliesTo, Build, allowOnLockedCell: false);
    }

    /// <summary>Providers are removed by <see cref="CustomDropdowns.Clear"/> in AutoClose; this resets local state.</summary>
    internal static void Unregister()
    {
        _registered = false;
        _rollupQueued = false;
        lock (CacheLock)
        {
            _claims = new();
            _byId = new();
            _byProject = new(StringComparer.OrdinalIgnoreCase);
            _cacheLoaded = false;
            _lastGlobalLinked = new();
        }
        lock (LegacyCosts) LegacyCosts.Clear();
    }

    private static string NormHeader(object? v) => TableMapper.NormalizeHeader(v?.ToString()?.Trim() ?? string.Empty);

    /// <summary>1-based column index of <paramref name="header"/> in <paramref name="headers"/> (0 when absent).</summary>
    private static int ColumnOf(string[] headers, string header)
    {
        string target = TableMapper.NormalizeHeader(header);
        for (int c = 1; c < headers.Length; c++)
            if (headers[c] == target) return c;
        return 0;
    }

    private static string[] ReadHeaders(dynamic table, int colCount)
    {
        object[,] hdr = TableMapper.GetRange2DValues(table.HeaderRowRange, 1, colCount);
        int rLb = hdr.GetLowerBound(0), cLb = hdr.GetLowerBound(1);
        var headers = new string[colCount + 1];
        headers[0] = string.Empty;
        for (int c = 1; c <= colCount; c++) headers[c] = NormHeader(hdr[rLb, cLb + c - 1]);
        return headers;
    }

    /// <summary>Resolves the link column + table context for a single data-body cell, or null.</summary>
    private static (LinkColumn Link, dynamic Table, string[] Headers, int Row)? Locate(object cellObj)
    {
        if (SheetOperations.IsTemplateEditMode) return null;
        dynamic singleCell = cellObj;
        dynamic? table = null;
        try { table = singleCell.ListObject; } catch { }
        if (table == null) return null;

        string tableName = table.Name?.ToString() ?? string.Empty;
        var candidates = LinkColumns.Where(l => l.Table.Equals(tableName, StringComparison.OrdinalIgnoreCase)).ToArray();
        if (candidates.Length == 0) return null;
        if (!Commands.IsInsideTableDataBody(singleCell, table)) return null;

        int colCount = (int)table.ListColumns.Count;
        string[] headers = ReadHeaders(table, colCount);
        int col = (int)singleCell.Column - (int)table.Range.Column + 1;
        if (col < 1 || col > colCount) return null;

        var link = candidates.FirstOrDefault(l => headers[col] == TableMapper.NormalizeHeader(l.ClaimHeader));
        if (link == null) return null;

        dynamic ws = singleCell.Worksheet;
        dynamic wb = ws.Parent;
        if (SheetOperations.IsMasterTemplateFile(wb)) return null;
        if (!SheetOperations.IsModuleWorkbook(wb, Events.VehicleSyncDescriptor)) return null;

        int row = (int)singleCell.Row;
        return (link, table, headers, row);
    }

    private static bool AppliesTo(dynamic singleCell)
    {
        try { return Locate((object)singleCell) != null; }
        catch { return false; }
    }

    private static object?[] ReadRow(dynamic table, int sheetRow, int colCount)
    {
        dynamic ws = table.Parent;
        int firstCol = (int)table.Range.Column;
        dynamic rowRange = ws.Range[ws.Cells[sheetRow, firstCol], ws.Cells[sheetRow, firstCol + colCount - 1]];
        object[,] grid = TableMapper.GetRange2DValues(rowRange, 1, colCount);
        int rLb = grid.GetLowerBound(0), cLb = grid.GetLowerBound(1);
        var values = new object?[colCount + 1];
        for (int c = 1; c <= colCount; c++) values[c] = grid[rLb, cLb + c - 1];
        return values;
    }

    private static string CellText(object? v) => v switch
    {
        null => string.Empty,
        double d => d.ToString("0.##########", CultureInfo.InvariantCulture),
        _ => v.ToString()?.Trim() ?? string.Empty
    };

    /// <summary>Claim ids linked on every Claim ID cell of the active workbook, except <paramref name="skipSheetRow"/> of <paramref name="skip"/>.</summary>
    private static HashSet<long> CollectWorkbookLinkedIds(dynamic wb, LinkColumn skip, int skipSheetRow)
    {
        var set = new HashSet<long>();
        foreach (dynamic ws in wb.Worksheets)
        {
            dynamic? listObjects = null;
            try { listObjects = ws.ListObjects; } catch { }
            if (listObjects == null) continue;
            foreach (dynamic lo in listObjects)
            {
                string name = lo.Name?.ToString() ?? string.Empty;
                var links = LinkColumns.Where(l => l.Table.Equals(name, StringComparison.OrdinalIgnoreCase)).ToArray();
                if (links.Length == 0) continue;
                dynamic? body = null;
                try { body = lo.DataBodyRange; } catch { }
                if (body == null) continue;

                int rows = (int)body.Rows.Count, cols = (int)lo.ListColumns.Count;
                int firstRow = (int)body.Row;
                string[] headers = ReadHeaders(lo, cols);
                foreach (var l in links)
                {
                    int col = ColumnOf(headers, l.ClaimHeader);
                    if (col == 0) continue;
                    object[,] grid = TableMapper.GetRange2DValues(lo.ListColumns[col].DataBodyRange, rows, 1);
                    int rLb = grid.GetLowerBound(0), cLb = grid.GetLowerBound(1);
                    for (int r = 0; r < rows; r++)
                    {
                        if (ReferenceEquals(l, skip) && firstRow + r == skipSheetRow) continue;
                        foreach (long id in ClaimIdLinkHelper.ParseIds(CellText(grid[rLb + r, cLb]))) set.Add(id);
                    }
                }
            }
        }
        return set;
    }

    private static string OptionLabel(VehicleClaimLinkRow c, bool linkedElsewhere)
    {
        string who = !string.IsNullOrWhiteSpace(c.VendorName) ? c.VendorName.Trim()
                   : !string.IsNullOrWhiteSpace(c.Description) ? c.Description.Trim()
                   : c.ResolvedGlCode;
        string label = $"#{c.ClaimId} — {c.ReceiptDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)} · RM {c.TotalAmount.ToString("N2", CultureInfo.InvariantCulture)} · {who}";
        return linkedElsewhere ? label + " (linked)" : label;
    }

    private static CustomDropdownResult? Build(dynamic singleCell)
    {
        try
        {
            (LinkColumn Link, dynamic Table, string[] Headers, int Row)? located = Locate((object)singleCell);
            if (located == null) return null;
            LinkColumn link = located.Value.Link;
            dynamic table = located.Value.Table;
            string[] headers = located.Value.Headers;
            int sheetRow = located.Value.Row;

            IReadOnlyList<VehicleClaimLinkRow> claims = EnsureCacheLoaded();
            int colCount = headers.Length - 1;
            object?[] row = ReadRow(table, sheetRow, colCount);

            int plateCol = ColumnOf(headers, PlateHeader);
            string plateKey = plateCol > 0 ? VehicleGlAccountRecord.NormalizePlateKey(CellText(row[plateCol])) : string.Empty;
            int claimCol = ColumnOf(headers, link.ClaimHeader);
            long[] current = ClaimIdLinkHelper.ParseIds(claimCol > 0 ? CellText(row[claimCol]) : string.Empty);
            var currentSet = new HashSet<long>(current);

            dynamic wb = ((dynamic)table.Parent).Parent;
            HashSet<long> elsewhere = CollectWorkbookLinkedIds(wb, link, sheetRow);

            var options = new List<DropdownOption>();
            var seen = new HashSet<long>();
            foreach (var c in claims)
            {
                if (!IsDirection(c, link.Direction)) continue;
                if (plateKey.Length > 0 && VehicleGlAccountRecord.NormalizePlateKey(c.VehiclePlate) != plateKey) continue;
                bool linkedElsewhere = elsewhere.Contains(c.ClaimId) && !currentSet.Contains(c.ClaimId);
                options.Add(new DropdownOption
                {
                    Display = OptionLabel(c, linkedElsewhere),
                    Raw = Id(c.ClaimId),
                    Section = linkedElsewhere ? 1 : 0,
                    IsValid = true
                });
                seen.Add(c.ClaimId);
            }

            // Linked ids that no longer qualify (rejected / missing / other plate): listed so they can be unticked.
            foreach (long id in current.Where(id => !seen.Contains(id)))
            {
                options.Insert(0, new DropdownOption
                {
                    Display = $"#{id} — (not an Approved / Paid / Settled {link.Direction} claim for this plate)",
                    Raw = Id(id),
                    Section = 0,
                    IsValid = true
                });
            }

            return new CustomDropdownResult(
                options,
                (cell, opt) => OnToggle(cell, link, opt.Raw),
                IsMultiSelect: true,
                InitialChecked: current.Select(Id).ToArray());
        }
        catch (Exception ex)
        {
            AppLogger.Error("[VehicleClaimLink] Build failed", ex);
            return null;
        }
    }

    // =========================================================================
    // 6. TOGGLE (Claim ID cell + same-row cost cell, then queued master rollup)
    // =========================================================================
    private static void OnToggle(dynamic cell, LinkColumn link, string raw)
    {
        if (!long.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out long toggled) || toggled <= 0) return;
        try
        {
            dynamic? table = null;
            try { table = cell.ListObject; } catch { }
            if (table == null) return;

            int colCount = (int)table.ListColumns.Count;
            string[] headers = ReadHeaders(table, colCount);
            int sheetRow = (int)cell.Row;
            object?[] row = ReadRow(table, sheetRow, colCount);

            int claimCol = ColumnOf(headers, link.ClaimHeader);
            int costCol = ColumnOf(headers, link.CostHeader);
            int keyCol = ColumnOf(headers, link.KeyHeader);
            if (claimCol == 0) return;

            var ids = new SortedSet<long>(ClaimIdLinkHelper.ParseIds(CellText(row[claimCol])));
            if (!ids.Remove(toggled)) ids.Add(toggled);
            string canonical = string.Join(", ", ids);

            object? costValue = null;
            bool writeCost = costCol > 0;
            if (ids.Count > 0)
            {
                Dictionary<long, VehicleClaimLinkRow> byId;
                lock (CacheLock) byId = _byId;
                costValue = (double)(Resolve(canonical, link.Direction, null, byId) ?? 0m);
            }
            else if (keyCol > 0 && TryGetLegacy(link.LegacyTable, CellText(row[keyCol]), out decimal? legacy))
            {
                costValue = legacy.HasValue ? (double)legacy.Value : null;
            }

            dynamic ws = table.Parent;
            int firstCol = (int)table.Range.Column;
            using (SheetOperations.FreezeEventsOnly((object?)ExcelDnaUtil.Application))
            {
                dynamic claimCell = ws.Cells[sheetRow, firstCol + claimCol - 1];
                if (canonical.Length == 0) claimCell.ClearContents();
                else claimCell.Value2 = canonical;

                if (writeCost)
                {
                    dynamic costCell = ws.Cells[sheetRow, firstCol + costCol - 1];
                    if (!(costCell.Formula?.ToString() ?? string.Empty).StartsWith("=", StringComparison.Ordinal))
                    {
                        if (costValue == null) costCell.ClearContents();
                        else costCell.Value2 = costValue;
                    }
                }
            }

            QueueRollupRefresh();
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[VehicleClaimLink] Toggle on {link.Table}[{link.ClaimHeader}] failed", ex);
        }
    }

    /// <summary>Coalesced: one AllVehiclesTable / WorkshopsTable refresh per burst of toggles.</summary>
    private static void QueueRollupRefresh()
    {
        if (_rollupQueued) return;
        _rollupQueued = true;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            _rollupQueued = false;
            try { SheetMapper.RefreshMasterRollups(); }
            catch (Exception ex) { AppLogger.Error("[VehicleClaimLink] RefreshMasterRollups failed", ex); }
        });
    }
}
