namespace SKSB_App.StaffManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

public static partial class SheetMapper
{
    // =========================================================================
    // 1. CONSTANTS & CACHED STATE
    // =========================================================================
    private static readonly string[] SummarySheetAliases = { "Staff Summary", "StaffSummary" };
    private static readonly string[] SummaryTableFallbackNames = { "StaffSummaryTable", "SkillLicensesTable58" };
    private const string SummaryStaffIdCell = "A2";
    private const string SummaryStaffNameCell = "B2";
    private const string SummaryDepartmentCell = "C2";

    private static List<StaffRecord> _summaryStaffCache = new();

    // 3-way sync A2 <-> B2 <-> C2; a burst of edits coalesces with A2 beating B2 beating C2.
    private static readonly SummarySheetObserver SummaryObserver = new(
        () => Events.StaffSyncDescriptor,
        SummarySheetAliases,
        new[] { SummaryStaffIdCell, SummaryStaffNameCell, SummaryDepartmentCell },
        EnsureSummaryCache,
        ApplySummarySelection,
        "StaffManager");

    // =========================================================================
    // 2. DEPARTMENT HELPERS
    // =========================================================================
    private static string DepartmentOf(StaffRecord staff) => (staff.StaffDetails?.Department ?? string.Empty).Trim();

    // =========================================================================
    // 3. CONTEXT INITIALISATION (populate-time)
    // =========================================================================
    private static void InitializeStaffSummaryContext(object wbObj, List<StaffRecord> masters)
    {
        try
        {
            _summaryStaffCache = (masters ?? new List<StaffRecord>()).Where(s => s.StaffID > 0).OrderBy(s => s.StaffID).ToList();

            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, "Staff Summary");
            if (ws == null) return;

            bool hasSelection = ParseStaffId(ws.Range[SummaryStaffIdCell].Value2) != null
                                || FindStaffByName(ws.Range[SummaryStaffNameCell].Value2) != null;
            if (!hasSelection) return;

            SummaryObserver.ApplyFrozen(ws, SummaryStaffIdCell);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] Staff Summary init warning: {ex.Message}");
        }
    }

    private static void EnsureSummaryCache()
    {
        if (_summaryStaffCache.Count > 0) return;
        try
        {
            var list = ExtractStaffRecordsWithDiagnostics().Data;
            if (list == null || list.Count == 0) list = ServerSyncCommands.FetchStaffRecords();
            if (list != null)
                _summaryStaffCache = list.Where(s => s.StaffID > 0).OrderBy(s => s.StaffID).ToList();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] Staff Summary cache load failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 4. HOOKS (observer + dropdown providers)
    // =========================================================================
    internal static void RegisterSummaryHooks()
    {
        if (!SummaryObserver.Register()) return;

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryStaffIdCell), _ =>
        {
            EnsureSummaryCache();
            // Every staff is listed; those outside the selected Department (C2) are greyed out below the matching ones.
            string selectedDepartment = SelectedDepartment();
            var options = _summaryStaffCache.Select(s =>
            {
                bool matches = StaffMatchesDepartment(s, selectedDepartment);
                return new DropdownOption
                {
                    Raw = s.StaffID.ToString("D4"),
                    Display = string.IsNullOrWhiteSpace(s.StaffDetails.StaffName) ? s.StaffID.ToString("D4") : $"{s.StaffID:D4} — {s.StaffDetails.StaffName}",
                    IsValid = matches,
                    Section = matches ? 0 : 1
                };
            }).ToList();
            return new CustomDropdownResult(options, (cell, opt) =>
            {
                if (long.TryParse(opt.Raw, out long id)) { cell.NumberFormat = "0000"; cell.Value2 = (double)id; }
            });
        });

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryStaffNameCell), _ =>
        {
            EnsureSummaryCache();
            string selectedDepartment = SelectedDepartment();
            var options = _summaryStaffCache
                .Where(s => !string.IsNullOrWhiteSpace(s.StaffDetails.StaffName))
                .Select(s =>
                {
                    bool matches = StaffMatchesDepartment(s, selectedDepartment);
                    return new DropdownOption
                    {
                        Raw = s.StaffDetails.StaffName,
                        Display = s.StaffDetails.StaffName,
                        IsValid = matches,
                        Section = matches ? 0 : 1
                    };
                })
                .ToList();
            return new CustomDropdownResult(options, (cell, opt) => { cell.Value2 = opt.Raw; });
        });

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryDepartmentCell), _ =>
        {
            EnsureSummaryCache();
            var options = _summaryStaffCache.Select(DepartmentOf)
                .Where(v => v.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(v => v, StringComparer.OrdinalIgnoreCase)
                .Select(v => new DropdownOption { Raw = v, Display = v, Section = 0 })
                .ToList();
            return new CustomDropdownResult(options, (cell, opt) => { cell.Value2 = opt.Raw; });
        });
    }

    internal static void UnregisterSummaryHooks()
    {
        SummaryObserver.Unregister();
    }

    private static string SelectedDepartment() => SummaryObserver.ReadActiveCellText(SummaryDepartmentCell);

    private static bool StaffMatchesDepartment(StaffRecord s, string department) =>
        department.Length == 0 || DepartmentOf(s).Equals(department, StringComparison.OrdinalIgnoreCase);

    // =========================================================================
    // 5. SELECTION LOGIC (observer + freeze + re-entrancy guard: SummarySheetObserver)
    // =========================================================================
    private static string ToText(object? v) => v?.ToString()?.Trim() ?? string.Empty;

    private static long? ParseStaffId(object? raw)
    {
        switch (raw)
        {
            case null: return null;
            case double d: return d > 0 ? (long)d : null;
            case long l: return l > 0 ? l : null;
        }
        string text = ToText(raw);
        int dash = text.IndexOfAny(new[] { '—', '-', ' ' });
        if (dash > 0) text = text[..dash];
        return long.TryParse(text, out long id) && id > 0 ? id : null;
    }

    private static StaffRecord? FindStaffById(object? raw)
    {
        long? id = ParseStaffId(raw);
        return id == null ? null : _summaryStaffCache.FirstOrDefault(s => s.StaffID == id.Value);
    }

    private static StaffRecord? FindStaffByName(object? raw)
    {
        string name = ToText(raw);
        if (name.Length == 0) return null;
        return _summaryStaffCache.FirstOrDefault(s =>
            name.Equals(s.StaffDetails.StaffName?.Trim(), StringComparison.OrdinalIgnoreCase) ||
            name.Equals(s.StaffDetails.StaffShortName?.Trim(), StringComparison.OrdinalIgnoreCase));
    }

    private static void ApplySummarySelection(dynamic ws, string source)
    {
        StaffRecord? staff;
        if (source == SummaryStaffIdCell)
        {
            staff = FindStaffById(ws.Range[SummaryStaffIdCell].Value2);
            if (staff == null) { ClearSummary(ws, clearId: false, clearName: true, clearDepartment: true); return; }
        }
        else if (source == SummaryStaffNameCell)
        {
            staff = FindStaffByName(ws.Range[SummaryStaffNameCell].Value2);
            if (staff == null) { ClearSummary(ws, clearId: true, clearName: false, clearDepartment: true); return; }
        }
        else
        {
            string department = ToText(ws.Range[SummaryDepartmentCell].Value2);
            if (department.Length == 0) return; // all staff selectable again; keep the current selection

            var matching = _summaryStaffCache
                .Where(s => DepartmentOf(s).Equals(department, StringComparison.OrdinalIgnoreCase)).ToList();

            var current = FindStaffById(ws.Range[SummaryStaffIdCell].Value2);
            if (current != null && matching.Any(m => m.StaffID == current.StaffID)) return;
            if (matching.Count == 1) staff = matching[0];
            else { ClearSummary(ws, clearId: true, clearName: true, clearDepartment: false); return; }
        }

        WriteTopBar(ws, staff);
        TableMapper.PopulateTableSafe<StaffSummaryRow>((object)ws, ServerSyncCommands.FetchStaffSummaryRows(staff), SummaryTableFallbackNames);
        WriteSummaryKpis(ws, ServerSyncCommands.FetchStaffSummaryKpis(staff));
    }

    private static void WriteTopBar(dynamic ws, StaffRecord staff)
    {
        try { ws.Range[SummaryStaffIdCell].NumberFormat = "0000"; } catch { }
        try { ws.Range[SummaryStaffIdCell].Value2 = (double)staff.StaffID; } catch { }
        try { ws.Range[SummaryStaffNameCell].Value2 = staff.StaffDetails.StaffName; } catch { }
        try { ws.Range[SummaryDepartmentCell].Value2 = DepartmentOf(staff); } catch { }
    }

    private static void ClearSummary(dynamic ws, bool clearId, bool clearName, bool clearDepartment)
    {
        if (clearId) { try { ws.Range[SummaryStaffIdCell].ClearContents(); } catch { } }
        if (clearName) { try { ws.Range[SummaryStaffNameCell].ClearContents(); } catch { } }
        if (clearDepartment) { try { ws.Range[SummaryDepartmentCell].ClearContents(); } catch { } }
        TableMapper.PopulateTableSafe<StaffSummaryRow>((object)ws, new List<StaffSummaryRow>(), SummaryTableFallbackNames);
        ClearSummaryKpis(ws);
    }

    // =========================================================================
    // 6. KPI STRIP (A5:E5)
    // =========================================================================
    private const string KpiTotalCountCell = "A5";
    private const string KpiTotalClaimedCell = "B5";
    private const string KpiPendingReviewCell = "C5";
    private const string KpiStillOwedCell = "D5";
    private const string KpiActuallyPaidCell = "E5";
    private static bool _kpiTemplateWarned;

    /// <summary>False (with a single warning) when the summary table header sits on row &lt;= 5, i.e. an old template.</summary>
    private static bool IsKpiStripSafe(dynamic ws)
    {
        try
        {
            foreach (string name in SummaryTableFallbackNames)
            {
                dynamic? lo = null;
                try { lo = ws.ListObjects[name]; } catch { }
                if (lo == null) continue;
                int headerRow = (int)lo.HeaderRowRange.Row;
                if (headerRow > 5) return true;
                if (!_kpiTemplateWarned)
                {
                    _kpiTemplateWarned = true;
                    AppLogger.Warn($"[StaffManager] Staff_Manager_Template.xltx still has StaffSummaryTable header at row {headerRow} (<= 5); KPI strip A5:E5 skipped.");
                }
                return false;
            }
        }
        catch { }
        return true;
    }

    private static void WriteSummaryKpis(dynamic ws, StaffSummaryKpis kpis)
    {
        if (!IsKpiStripSafe(ws)) return;
        try { ws.Range[KpiTotalCountCell].Value2 = (double)kpis.TotalCount; } catch { }
        try { ws.Range[KpiTotalClaimedCell].Value2 = (double)kpis.TotalClaimed; } catch { }
        try { ws.Range[KpiPendingReviewCell].Value2 = (double)kpis.PendingReview; } catch { }
        try { ws.Range[KpiStillOwedCell].Value2 = (double)kpis.StillOwed; } catch { }
        try { ws.Range[KpiActuallyPaidCell].Value2 = (double)kpis.ActuallyPaid; } catch { }
    }

    private static void ClearSummaryKpis(dynamic ws)
    {
        if (!IsKpiStripSafe(ws)) return;
        foreach (string cell in new[] { KpiTotalCountCell, KpiTotalClaimedCell, KpiPendingReviewCell, KpiStillOwedCell, KpiActuallyPaidCell })
        {
            try { ws.Range[cell].Value2 = 0.0; } catch { }
        }
    }
}

public sealed record StaffSummaryKpis(
    int TotalCount,
    decimal TotalClaimed,
    decimal PendingReview,
    decimal StillOwed,
    decimal ActuallyPaid);
