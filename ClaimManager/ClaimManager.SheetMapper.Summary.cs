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
    private const string SummaryDirectionCell = "F2";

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
        { StatusAllActive, StatusUnpaid, nameof(ClaimStatus.Draft), nameof(ClaimStatus.Approved), nameof(ClaimStatus.Paid), nameof(ClaimStatus.Rejected), nameof(ClaimStatus.Receivable) };

    private static readonly string[] DirectionOptions = { RangeAll, ClaimDirections.Out, ClaimDirections.In };

    private static List<ClaimRecord> _summaryClaimCache = new();

    // Date Range beats Start / End; filters coalesce with earlier cells winning.
    private static readonly SummarySheetObserver SummaryObserver = new(
        () => Events.ClaimSyncDescriptor,
        SummarySheetAliases,
        new[] { SummaryDateRangeCell, SummaryStartDateCell, SummaryEndDateCell, SummaryStatusCell, SummaryProjectCell, SummaryDirectionCell },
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

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryDirectionCell), _ =>
            new CustomDropdownResult(
                DirectionOptions.Select(o => new DropdownOption { Raw = o, Display = o, Section = 0 }).ToList(),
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
                    string name = ServerSyncCommands.ProjectNameOf(p);
                    return new DropdownOption { Raw = p, Display = name.Length > 0 ? $"{p} — {name}" : p, IsValid = has, Section = has ? 0 : 1 };
                })
                .ToList();
            return new CustomDropdownResult(options, (cell, opt) => { cell.Value2 = opt.Raw; });
        });
    }

    internal static void UnregisterSummaryHooks() => SummaryObserver.Unregister();

    // =========================================================================
    // 2b. GL CODE / CLAIM TYPE DROPDOWNS ("GL Code - Description" with duplicate disambiguator tags)
    // =========================================================================
    internal static void RegisterClaimDropdowns() =>
        CustomDropdowns.Register(IsClaimDropdownCell, BuildClaimDropdown);

    private static bool IsClaimDropdownCell(dynamic singleCell)
    {
        if (SheetOperations.IsTemplateEditMode) return false;
        try
        {
            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }
            if (table == null) return false;
            if (!IsClaimTable(table.Name?.ToString())) return false;

            dynamic body = table.DataBodyRange;
            if (body == null) return false;
            int row = (int)singleCell.Row, col = (int)singleCell.Column;
            int r0 = (int)body.Row, c0 = (int)body.Column;
            if (row < r0 || row >= r0 + (int)body.Rows.Count || col < c0 || col >= c0 + (int)body.Columns.Count) return false;

            dynamic ws = singleCell.Worksheet;
            string header = ws.Cells[(int)table.HeaderRowRange.Row, col].Value2?.ToString()?.Trim() ?? string.Empty;
            if (!string.Equals(header, HdrClaimType, StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(header, HdrGlCode, StringComparison.OrdinalIgnoreCase)) return false;

            return SheetOperations.IsModuleWorkbook((object)ws.Parent, Events.ClaimSyncDescriptor);
        }
        catch { return false; }
    }

    private static CustomDropdownResult? BuildClaimDropdown(dynamic singleCell)
    {
        try
        {
            ServerSyncCommands.EnsureLookupCaches();
            var types = ServerSyncCommands.CurrentClaimTypes;
            var labels = ClaimTypeRecord.BuildDropdownLabels(types);
            var options = types
                .Where(t => !string.IsNullOrWhiteSpace(t.GlCode))
                .Select(t => new DropdownOption
                {
                    Display = labels.TryGetValue(t.GlCode.Trim(), out string? l) ? l : t.DisplayLabel,
                    Raw = t.GlCode.Trim(),
                    Section = 0,
                    IsValid = true
                })
                .ToList();
            if (options.Count == 0) return null;
            return new CustomDropdownResult(options, (cell, opt) => CommitClaimDropdown(cell, opt.Raw));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim dropdown build failed: {ex.Message}");
            return null;
        }
    }

    /// <summary>Writes both "Claim Type" (clean description) and "GL Code" (vehicle sub-account when a plate is present). Runs with events suppressed.</summary>
    private static void CommitClaimDropdown(dynamic cell, string glCode)
    {
        try
        {
            var t = ServerSyncCommands.FindClaimType(glCode);
            if (t == null) return;

            dynamic table = cell.ListObject;
            dynamic body = table.DataBodyRange;
            int rowIdx = (int)cell.Row - (int)body.Row + 1;

            string ReadText(string header)
            {
                try { return (Convert.ToString(table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Text) ?? string.Empty).Trim(); }
                catch { return string.Empty; }
            }

            // Synced-row guard: ERP-owned rows keep their values (open AP_PI invoices stay editable).
            long.TryParse(ReadText(HdrClaimId), NumberStyles.Any, CultureInfo.InvariantCulture, out long claimId);
            string pvNo = ReadText(HdrPvNo), source = ReadText(HdrSource);
            ClaimRecord? baseline = claimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(claimId) : null;
            bool synced = (baseline != null && ServerSyncCommands.IsClaimSyncedToErp(baseline))
                || string.Equals(source, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase)
                || ServerSyncCommands.IsPvSyncedInErp(pvNo);
            bool openAp = baseline != null && ServerSyncCommands.IsOpenApInvoice(baseline) && !ServerSyncCommands.IsPvSyncedInErp(baseline.PvNo);
            if (synced && !openAp)
            {
                AppLogger.Warn("[ClaimManager] Claim Type / GL Code pick ignored: row is already synced to SQL Accounting.");
                SheetOperations.ShowStatusConfirmation("This record is already synced to SQL Accounting; edit it in SQL Accounting instead.");
                return;
            }

            string plate = ServerSyncCommands.VehiclePlateOf(ReadText(HdrProjectId));
            string resolved = ServerDispatcher.ResolveVehicleGlCode(t.GlCode, plate, ServerSyncCommands.CurrentVehicleGlAccounts).ResolvedCode;
            table.ListColumns[HdrClaimType].DataBodyRange.Cells[rowIdx, 1].Value2 = t.Description;
            table.ListColumns[HdrGlCode].DataBodyRange.Cells[rowIdx, 1].Value2 = resolved;

            object wb = ((dynamic)cell.Worksheet).Parent;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var rows = new List<ClaimRecord>();
                    foreach (var sheet in ClaimSheets)
                        if (ReadClaimGrid(wb, sheet) is { } g) rows.AddRange(g.ToClaims(sheet.Direction));
                    RefreshClaimSummary(wb, rows);
                }
                catch (Exception ex) { AppLogger.Warn($"[ClaimManager] Claim summary refresh after dropdown skipped: {ex.Message}"); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Claim dropdown commit failed", ex);
        }
    }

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
            if (ReadCellText(ws, SummaryDirectionCell).Length == 0) ws.Range[SummaryDirectionCell].Value2 = RangeAll;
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

    /// <summary>
    /// Merges freshly saved claims into the summary cache (replace by Claim ID; a newly inserted claim replaces its
    /// blank-ID placeholder) and re-renders the Claim Summary (macro thread). Used by the surgical post-save patch.
    /// </summary>
    private static void UpsertSummaryCacheAndRefresh(object wbObj, IReadOnlyList<ClaimRecord> touchedClaims)
    {
        EnsureSummaryCache();
        var merged = _summaryClaimCache.ToList();
        var indexById = new Dictionary<long, int>();
        for (int i = 0; i < merged.Count; i++)
            if (merged[i].ClaimId > 0) indexById.TryAdd(merged[i].ClaimId, i);

        static string PlaceholderKey(ClaimRecord c) => string.Join("|",
            c.ReceiptDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            RowDelta.NormUpperKey(c.ProjectId),
            c.StaffId.ToString(CultureInfo.InvariantCulture),
            ServerSyncCommands.ResolveParentGlCode(c).ToUpperInvariant(),
            decimal.Round(c.Amount, 2).ToString("0.00", CultureInfo.InvariantCulture));

        foreach (var c in touchedClaims)
        {
            if (c.ClaimId > 0 && indexById.TryGetValue(c.ClaimId, out int idx))
            {
                merged[idx] = c;
                continue;
            }
            string key = PlaceholderKey(c);
            int placeholder = merged.FindIndex(x => x.ClaimId <= 0 && PlaceholderKey(x) == key);
            if (placeholder >= 0) merged[placeholder] = c;
            else merged.Add(c);
            if (c.ClaimId > 0) indexById[c.ClaimId] = placeholder >= 0 ? placeholder : merged.Count - 1;
        }

        RefreshClaimSummary(wbObj, merged);
    }

    private static void EnsureSummaryCache()
    {
        if (_summaryClaimCache.Count > 0) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            var all = new List<ClaimRecord>();
            foreach (var sheet in ClaimSheets)
            {
                ClaimGrid? grid = ReadClaimGrid((object)wb, sheet);
                if (grid != null) all.AddRange(grid.ToClaims(sheet.Direction));
            }
            _summaryClaimCache = all;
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
        string dir = ReadCellText(ws, SummaryDirectionCell);
        bool byDirection = dir.Length > 0 && !string.Equals(dir, RangeAll, StringComparison.OrdinalIgnoreCase);

        // Date + project scope (KPIs per status ignore the status filter).
        var scoped = _summaryClaimCache.Where(c =>
                (!from.HasValue || c.ReceiptDate >= from.Value) &&
                (!to.HasValue || c.ReceiptDate <= to.Value) &&
                (project.Length == 0 || string.Equals(c.ProjectId, project, StringComparison.OrdinalIgnoreCase)) &&
                (!byDirection || string.Equals(c.Direction, dir, StringComparison.OrdinalIgnoreCase)))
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
        if (c.Status == ClaimStatus.Settled) return false;
        if (statusFilter.Length == 0 || string.Equals(statusFilter, StatusAllActive, StringComparison.OrdinalIgnoreCase))
            return c.Status != ClaimStatus.Rejected;
        if (string.Equals(statusFilter, StatusUnpaid, StringComparison.OrdinalIgnoreCase))
            return c.Status is ClaimStatus.Draft or ClaimStatus.Approved;
        return Enum.TryParse<ClaimStatus>(statusFilter, ignoreCase: true, out var s) ? c.Status == s : c.Status != ClaimStatus.Rejected;
    }

    private sealed class GlFlowComparer : IEqualityComparer<(string Gl, string Flow)>
    {
        public bool Equals((string Gl, string Flow) x, (string Gl, string Flow) y) =>
            string.Equals(x.Gl, y.Gl, StringComparison.OrdinalIgnoreCase) && string.Equals(x.Flow, y.Flow, StringComparison.OrdinalIgnoreCase);
        public int GetHashCode((string Gl, string Flow) k) =>
            HashCode.Combine(StringComparer.OrdinalIgnoreCase.GetHashCode(k.Gl), StringComparer.OrdinalIgnoreCase.GetHashCode(k.Flow));
    }

    /// <summary>One row per claim type (GL code), ordered by total descending; '% of Total' is a fraction (format as %).</summary>
    internal static List<ClaimSummaryRow> BuildSummaryRows(IEnumerable<ClaimRecord> claims)
    {
        var list = claims.ToList();
        decimal grand = list.Sum(c => c.Amount + c.TaxAmount);
        return list
            .GroupBy(c =>
            {
                string gl = ServerSyncCommands.ResolveParentGlCode(c);
                return gl.Length > 0 ? (Gl: gl, Flow: string.Empty) : (Gl: string.Empty, Flow: c.FlowType ?? string.Empty);
            }, new GlFlowComparer())
            .Select(g =>
            {
                bool byFlow = g.Key.Gl.Length == 0;
                var type = byFlow ? null : ServerSyncCommands.FindClaimType(g.Key.Gl);
                decimal amount = g.Sum(c => c.Amount);
                decimal tax = g.Sum(c => c.TaxAmount);
                return new ClaimSummaryRow
                {
                    ClaimType = byFlow ? g.Key.Flow : type?.Description ?? g.Select(c => c.ClaimType).FirstOrDefault(t => t.Length > 0) ?? g.Key.Gl,
                    GlCode = byFlow ? g.Select(c => c.Direction).FirstOrDefault(d => !string.IsNullOrEmpty(d)) ?? string.Empty : g.Key.Gl,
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
