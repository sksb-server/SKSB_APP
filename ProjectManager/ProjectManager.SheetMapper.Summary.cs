namespace SKSB_App.ProjectManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Files;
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
    private static readonly string[] SummarySheetAliases = { "Project Summary", "ProjectSummary" };
    private static readonly string[] SummaryTableFallbackNames = { "ProjectSummaryTable" };
    private const string SummaryProjectCodeCell = "A2";
    private const string SummaryCategoryCell = "B2";
    private const string SummaryCompanyCell = "C2";

    private static List<ProjectRecord> _summaryProjectCache = new();

    // 3-way sync A2 <-> B2 <-> C2; a burst of edits coalesces with A2 beating B2 beating C2.
    private static readonly SummarySheetObserver SummaryObserver = new(
        () => Events.ProjectSyncDescriptor,
        SummarySheetAliases,
        new[] { SummaryProjectCodeCell, SummaryCategoryCell, SummaryCompanyCell },
        EnsureSummaryCache,
        ApplySummarySelection,
        "ProjectManager");

    // =========================================================================
    // 2. HELPERS
    // =========================================================================
    private static string CompanyOf(ProjectRecord p) => p.ProjectDetails?.CompanyName?.Trim() ?? string.Empty;

    private static string ToText(object? v) => v?.ToString()?.Trim() ?? string.Empty;

    private static ProjectCategory ParseCategory(string text) =>
        Enum.TryParse<ProjectCategory>(text, ignoreCase: true, out var c) ? c : ProjectCategory.None;

    private static List<ProjectRecord> OrderForSummary(IEnumerable<ProjectRecord> records) =>
        records.Where(p => !string.IsNullOrWhiteSpace(p.ProjectCode))
               .OrderBy(p => CategoryOrder(p.Category))
               .ThenBy(p => p.ProjectCode, StringComparer.OrdinalIgnoreCase)
               .ToList();

    private static bool MatchesFilters(ProjectRecord p, ProjectCategory category, string company) =>
        (category == ProjectCategory.None || p.Category == category) &&
        (company.Length == 0 || CompanyOf(p).Equals(company, StringComparison.OrdinalIgnoreCase));

    // =========================================================================
    // 3. CONTEXT INITIALISATION (populate-time)
    // =========================================================================
    private static void InitializeProjectSummaryContext(object wbObj, List<ProjectRecord> masters)
    {
        try
        {
            _summaryProjectCache = OrderForSummary(masters ?? new List<ProjectRecord>());

            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, "Project Summary");
            if (ws == null) return;

            if (FindProjectByCode(ws.Range[SummaryProjectCodeCell].Value2) != null)
                SummaryObserver.ApplyFrozen(ws, SummaryProjectCodeCell);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Project Summary init warning: {ex.Message}");
        }
    }

    private static void EnsureSummaryCache()
    {
        if (_summaryProjectCache.Count > 0) return;
        try
        {
            var list = ExtractProjectRecordsWithDiagnostics().Data;
            if (list == null || list.Count == 0) list = ServerSyncCommands.FetchProjectRecords();
            if (list != null) _summaryProjectCache = OrderForSummary(list);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Project Summary cache load failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 4. HOOKS (observer + dropdown providers)
    // =========================================================================
    internal static void RegisterSummaryHooks()
    {
        if (!SummaryObserver.Register()) return;

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryProjectCodeCell), _ =>
        {
            EnsureSummaryCache();
            var category = ParseCategory(SummaryObserver.ReadActiveCellText(SummaryCategoryCell));
            string company = SummaryObserver.ReadActiveCellText(SummaryCompanyCell);
            var options = _summaryProjectCache.Select(p =>
            {
                bool matches = MatchesFilters(p, category, company);
                string name = p.ProjectDetails?.ProjectName ?? string.Empty;
                return new DropdownOption
                {
                    Raw = p.ProjectCode,
                    Display = string.IsNullOrWhiteSpace(name) ? p.ProjectCode : $"{p.ProjectCode} — {name}",
                    IsValid = matches,
                    Section = matches ? 0 : 1
                };
            }).ToList();
            return new CustomDropdownResult(options, (cell, opt) => { cell.Value2 = opt.Raw; });
        });

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryCategoryCell), _ =>
        {
            EnsureSummaryCache();
            var options = _summaryProjectCache.Select(p => p.Category)
                .Where(c => c != ProjectCategory.None)
                .Distinct().OrderBy(CategoryOrder)
                .Select(c => new DropdownOption { Raw = c.ToString(), Display = c.ToString(), Section = 0 })
                .ToList();
            return new CustomDropdownResult(options, (cell, opt) => { cell.Value2 = opt.Raw; });
        });

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryCompanyCell), _ =>
        {
            EnsureSummaryCache();
            var category = ParseCategory(SummaryObserver.ReadActiveCellText(SummaryCategoryCell));
            var options = _summaryProjectCache.Select(CompanyOf)
                .Where(v => v.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(v => v, StringComparer.OrdinalIgnoreCase)
                .Select(v =>
                {
                    bool valid = category == ProjectCategory.None || _summaryProjectCache.Any(p =>
                        p.Category == category && CompanyOf(p).Equals(v, StringComparison.OrdinalIgnoreCase));
                    return new DropdownOption { Raw = v, Display = v, IsValid = valid, Section = valid ? 0 : 1 };
                })
                .ToList();
            return new CustomDropdownResult(options, (cell, opt) => { cell.Value2 = opt.Raw; });
        });
    }

    internal static void UnregisterSummaryHooks()
    {
        SummaryObserver.Unregister();
    }

    // =========================================================================
    // 5. SELECTION LOGIC (observer + freeze + re-entrancy guard: SummarySheetObserver)
    // =========================================================================
    private static ProjectRecord? FindProjectByCode(object? raw)
    {
        string text = ToText(raw);
        int sep = text.IndexOf(" — ", StringComparison.Ordinal);
        if (sep >= 0) text = text[..sep].Trim();
        if (text.Length == 0) return null;
        return _summaryProjectCache.FirstOrDefault(p => p.ProjectCode.Trim().Equals(text, StringComparison.OrdinalIgnoreCase));
    }

    private static void ApplySummarySelection(dynamic ws, string source)
    {
        ProjectRecord? project;
        if (source == SummaryProjectCodeCell)
        {
            project = FindProjectByCode(ws.Range[SummaryProjectCodeCell].Value2);
            if (project == null) { ClearSummary(ws, clearCode: false, clearCategory: true, clearCompany: true); return; }
        }
        else
        {
            var category = ParseCategory(ToText(ws.Range[SummaryCategoryCell].Value2));
            string company = ToText(ws.Range[SummaryCompanyCell].Value2);
            if (category == ProjectCategory.None && company.Length == 0) return; // keep the current selection

            var matching = _summaryProjectCache.Where(p => MatchesFilters(p, category, company)).ToList();

            var current = FindProjectByCode(ws.Range[SummaryProjectCodeCell].Value2);
            if (current != null && matching.Any(m => ReferenceEquals(m, current))) return;
            if (matching.Count == 1) project = matching[0];
            else { ClearSummary(ws, clearCode: true, clearCategory: false, clearCompany: false); return; }
        }

        WriteTopBar(ws, project);

        var rows = ServerSyncCommands.FetchProjectSummaryRows(project);
        ProjectFilesCoordinator.RefreshDateCountsFromServer(project.ProjectCode, ProjectFileCategory.ClaimReceipt);
        ProjectFilesCoordinator.ApplySummaryFileLabels(project.ProjectCode, rows);
        foreach (var row in rows)
        {
            if (row.TimeStart != TimeOnly.MinValue || row.TimeEnd != TimeOnly.MinValue)
                RuleCalculator.ApplyRecordCalculations(row);
        }
        TableMapper.PopulateTableSafe<ProjectSummaryRow>((object)ws, rows, SummaryTableFallbackNames);
    }

    private static void WriteTopBar(dynamic ws, ProjectRecord project)
    {
        try { ws.Range[SummaryProjectCodeCell].Value2 = project.ProjectCode; } catch { }
        try { ws.Range[SummaryCategoryCell].Value2 = project.Category == ProjectCategory.None ? string.Empty : project.Category.ToString(); } catch { }
        try { ws.Range[SummaryCompanyCell].Value2 = CompanyOf(project); } catch { }
    }

    private static void ClearSummary(dynamic ws, bool clearCode, bool clearCategory, bool clearCompany)
    {
        if (clearCode) { try { ws.Range[SummaryProjectCodeCell].ClearContents(); } catch { } }
        if (clearCategory) { try { ws.Range[SummaryCategoryCell].ClearContents(); } catch { } }
        if (clearCompany) { try { ws.Range[SummaryCompanyCell].ClearContents(); } catch { } }
        TableMapper.PopulateTableSafe<ProjectSummaryRow>((object)ws, new List<ProjectSummaryRow>(), SummaryTableFallbackNames);
    }
}
