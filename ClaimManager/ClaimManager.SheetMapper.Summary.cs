namespace SKSB_App.ClaimManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

internal static partial class SheetMapper
{
    // =========================================================================
    // 1. CONSTANTS & CACHED STATE
    // =========================================================================
    private static readonly string[] SummarySheetAliases = { "Claim Summary", "ClaimSummary" };
    private const string SummarySheetDefaultName = "Claim Summary";

    // Top-bar parameter cells (labels on row 1, values on row 2).
    private const string SummaryDateRangeCell = "A2";
    private const string SummaryStartDateCell = "B2";
    private const string SummaryEndDateCell = "C2";
    private const string SummaryStatusCell = "D2";
    private const string SummaryProjectCell = "E2";

    // KPI value cells (labels on row 4, values on row 5).
    private const string KpiTotalCountCell = "A5";
    private const string KpiTotalClaimedCell = "B5";
    private const string KpiDraftTotalCell = "C5";
    private const string KpiApprovedTotalCell = "D5";
    private const string KpiPaidTotalCell = "E5";

    private const string RangeAll = "All";
    private const string RangeCustom = "Custom";
    private static readonly string[] DateRangeOptions =
        { RangeAll, "This Week", "Last Week", "This Month", "Last Month", "This Year", RangeCustom };

    private const string StatusAllActive = "All (excl. Rejected)";
    private const string StatusUnpaid = "Unpaid (Draft + Approved)";
    private static readonly string[] StatusOptions =
        { StatusAllActive, StatusUnpaid, nameof(ClaimStatus.Draft), nameof(ClaimStatus.Approved), nameof(ClaimStatus.Paid), nameof(ClaimStatus.Rejected) };

    private static List<ClaimRecord> _summaryClaimCache = new();

    // Date Range beats Start / End; filters coalesce with earlier cells winning.
    private static readonly SummarySheetObserver SummaryObserver = new(
        () => Events.ClaimSyncDescriptor,
        SummarySheetAliases,
        new[] { SummaryDateRangeCell, SummaryStartDateCell, SummaryEndDateCell, SummaryStatusCell, SummaryProjectCell },
        EnsureSummaryCache,
        ApplySummarySelection,
        "ClaimManager");

    // =========================================================================
    // 2. HOOKS (observer + top-bar dropdown providers)
    // =========================================================================
    internal static void RegisterSummaryHooks()
    {
        if (!SummaryObserver.Register()) return;

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryDateRangeCell), _ =>
            new CustomDropdownResult(
                DateRangeOptions.Select(o => new DropdownOption { Raw = o, Display = o, Section = 0 }).ToList(),
                (cell, opt) => { cell.Value2 = opt.Raw; }));

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryStatusCell), _ =>
            new CustomDropdownResult(
                StatusOptions.Select(o => new DropdownOption { Raw = o, Display = o, Section = 0 }).ToList(),
                (cell, opt) => { cell.Value2 = opt.Raw; }));

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryProjectCell), _ =>
        {
            EnsureSummaryCache();
            var withClaims = new HashSet<string>(_summaryClaimCache.Select(x => x.ProjectId), StringComparer.OrdinalIgnoreCase);
            var options = withClaims.Concat(ServerSyncCommands.ProjectSqlMap.Keys)
                .Where(p => !string.IsNullOrWhiteSpace(p))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(p => withClaims.Contains(p) ? 0 : 1).ThenBy(p => p, StringComparer.OrdinalIgnoreCase)
                .Select(p =>
                {
                    bool has = withClaims.Contains(p);
                    return new DropdownOption { Raw = p, Display = p, IsValid = has, Section = has ? 0 : 1 };
                })
                .ToList();
            return new CustomDropdownResult(options, (cell, opt) => { cell.Value2 = opt.Raw; });
        });
    }

    internal static void UnregisterSummaryHooks() => SummaryObserver.Unregister();

    // =========================================================================
    // 3. CONTEXT INITIALISATION & REFRESH
    // =========================================================================
    private static void InitializeClaimSummaryContext(object wbObj, List<ClaimRecord> claims)
    {
        try
        {
            _summaryClaimCache = claims?.ToList() ?? new List<ClaimRecord>();
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, SummarySheetDefaultName);
            if (ws == null) return;
            if (ReadCellText(ws, SummaryDateRangeCell).Length == 0) ws.Range[SummaryDateRangeCell].Value2 = RangeAll;
            if (ReadCellText(ws, SummaryStatusCell).Length == 0) ws.Range[SummaryStatusCell].Value2 = StatusAllActive;
            WriteSummary(ws);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim Summary init warning: {ex.Message}");
        }
    }

    /// <summary>Re-renders the Claim Summary from fresh ClaimsTable rows (macro thread, own frozen scope).</summary>
    private static void RefreshClaimSummary(object wbObj, List<ClaimRecord> claims)
    {
        try
        {
            _summaryClaimCache = claims;
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, SummarySheetDefaultName);
            if (ws == null) return;
            SummaryObserver.ApplyFrozen(ws, SummaryStatusCell);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim Summary refresh warning: {ex.Message}");
        }
    }

    private static void EnsureSummaryCache()
    {
        if (_summaryClaimCache.Count > 0) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, MasterSheetAliases, MasterSheetName);
            if (ws == null) return;
            object? table = null;
            try { table = ws.ListObjects[MasterTableName]; } catch { }
            if (table == null) return;
            _summaryClaimCache = ClaimGrid.Read(table)?.ToClaims() ?? new List<ClaimRecord>();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim Summary cache load failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 4. SELECTION LOGIC (observer + freeze + re-entrancy guard: SummarySheetObserver)
    // =========================================================================
    private static void ApplySummarySelection(dynamic ws, string source)
    {
        if (source == SummaryDateRangeCell)
        {
            string preset = ReadCellText(ws, SummaryDateRangeCell);
            var range = ResolvePreset(preset, DateOnly.FromDateTime(DateTime.Today));
            if (range.HasValue)
            {
                WriteDate(ws, SummaryStartDateCell, range.Value.From);
                WriteDate(ws, SummaryEndDateCell, range.Value.To);
            }
            else if (string.Equals(preset, RangeAll, StringComparison.OrdinalIgnoreCase) || preset.Length == 0)
            {
                try { ws.Range[SummaryStartDateCell].ClearContents(); } catch { }
                try { ws.Range[SummaryEndDateCell].ClearContents(); } catch { }
            }
        }
        else if (source == SummaryStartDateCell || source == SummaryEndDateCell)
        {
            // A manual date edit switches the preset to Custom.
            try { ws.Range[SummaryDateRangeCell].Value2 = RangeCustom; } catch { }
        }

        WriteSummary(ws);
    }

    private static (DateOnly From, DateOnly To)? ResolvePreset(string preset, DateOnly today)
    {
        int offset = ((int)today.DayOfWeek + 6) % 7; // Monday-based week
        DateOnly weekStart = today.AddDays(-offset);
        var monthStart = new DateOnly(today.Year, today.Month, 1);
        return preset.Trim().ToLowerInvariant() switch
        {
            "this week" => (weekStart, weekStart.AddDays(6)),
            "last week" => (weekStart.AddDays(-7), weekStart.AddDays(-1)),
            "this month" => (monthStart, monthStart.AddMonths(1).AddDays(-1)),
            "last month" => (monthStart.AddMonths(-1), monthStart.AddDays(-1)),
            "this year" => (new DateOnly(today.Year, 1, 1), new DateOnly(today.Year, 12, 31)),
            _ => null
        };
    }

    private static void WriteSummary(dynamic ws)
    {
        DateOnly? from = ReadDate(ws, SummaryStartDateCell);
        DateOnly? to = ReadDate(ws, SummaryEndDateCell);
        string status = ReadCellText(ws, SummaryStatusCell);
        string project = RowDelta.NormUpperKey(ReadCellText(ws, SummaryProjectCell));

        // Date + project scope (KPIs per status ignore the status filter).
        var scoped = _summaryClaimCache.Where(c =>
                (!from.HasValue || c.ReceiptDate >= from.Value) &&
                (!to.HasValue || c.ReceiptDate <= to.Value) &&
                (project.Length == 0 || string.Equals(c.ProjectId, project, StringComparison.OrdinalIgnoreCase)))
            .ToList();
        var filtered = scoped.Where(c => MatchesStatus(c, status)).ToList();

        decimal Sum(IEnumerable<ClaimRecord> list) => list.Sum(c => c.Amount + c.TaxAmount);
        try { ws.Range[KpiTotalCountCell].Value2 = (double)filtered.Count; } catch { }
        try { ws.Range[KpiTotalClaimedCell].Value2 = (double)Sum(filtered); } catch { }
        try { ws.Range[KpiDraftTotalCell].Value2 = (double)Sum(scoped.Where(c => c.Status == ClaimStatus.Draft)); } catch { }
        try { ws.Range[KpiApprovedTotalCell].Value2 = (double)Sum(scoped.Where(c => c.Status == ClaimStatus.Approved)); } catch { }
        try { ws.Range[KpiPaidTotalCell].Value2 = (double)Sum(scoped.Where(c => c.Status == ClaimStatus.Paid)); } catch { }

        var rows = BuildSummaryRows(filtered);
        TableMapper.PopulateTableSafe<ClaimSummaryRow>((object)ws, rows, SummaryTableName);
    }

    private static bool MatchesStatus(ClaimRecord c, string statusFilter)
    {
        if (statusFilter.Length == 0 || string.Equals(statusFilter, StatusAllActive, StringComparison.OrdinalIgnoreCase))
            return c.Status != ClaimStatus.Rejected;
        if (string.Equals(statusFilter, StatusUnpaid, StringComparison.OrdinalIgnoreCase))
            return c.Status is ClaimStatus.Draft or ClaimStatus.Approved;
        return Enum.TryParse<ClaimStatus>(statusFilter, ignoreCase: true, out var s) ? c.Status == s : c.Status != ClaimStatus.Rejected;
    }

    /// <summary>One row per claim type (GL code), ordered by total descending; '% of Total' is a fraction (format as %).</summary>
    internal static List<ClaimSummaryRow> BuildSummaryRows(IEnumerable<ClaimRecord> claims)
    {
        var list = claims.ToList();
        decimal grand = list.Sum(c => c.Amount + c.TaxAmount);
        return list
            .GroupBy(c => ClaimTypeRecord.ExtractGlCode(c.ClaimType), StringComparer.OrdinalIgnoreCase)
            .Select(g =>
            {
                var type = ServerSyncCommands.FindClaimType(g.Key);
                decimal amount = g.Sum(c => c.Amount);
                decimal tax = g.Sum(c => c.TaxAmount);
                return new ClaimSummaryRow
                {
                    ClaimType = type?.Description ?? g.Select(c => c.ClaimType).FirstOrDefault(t => t.Length > 0) ?? g.Key,
                    GlCode = g.Key,
                    ClaimCount = g.Count(),
                    AmountExTax = amount,
                    TaxAmount = tax,
                    TotalAmount = amount + tax,
                    PercentOfTotal = grand == 0m ? 0m : decimal.Round((amount + tax) / grand, 4)
                };
            })
            .OrderByDescending(r => r.TotalAmount)
            .ThenBy(r => r.GlCode, StringComparer.Ordinal)
            .ToList();
    }

    // =========================================================================
    // 5. CELL HELPERS
    // =========================================================================
    private static string ReadCellText(dynamic ws, string address)
    {
        try { return SheetMapperHelper.CleanString((object?)ws.Range[address].Value2); }
        catch { return string.Empty; }
    }

    private static DateOnly? ReadDate(dynamic ws, string address)
    {
        try
        {
            object? raw = ws.Range[address].Value2;
            if (raw is double d && d > 0) return DateOnly.FromDateTime(DateTime.FromOADate(d));
            string text = raw?.ToString()?.Trim() ?? string.Empty;
            if (text.Length == 0) return null;
            if (DateTime.TryParseExact(text, new[] { "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt) ||
                DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.None, out dt))
                return DateOnly.FromDateTime(dt);
        }
        catch { }
        return null;
    }

    private static void WriteDate(dynamic ws, string address, DateOnly date)
    {
        try { ws.Range[address].Value2 = date.ToDateTime(TimeOnly.MinValue).ToOADate(); } catch { }
    }
}
