namespace SKSB_App.ProjectManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.FileButton;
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

    // Second top bar: labels on row 4, file-button cells on row 5.
    internal const int SummaryFileBarRow = 5;
    private const string SummaryLetterFileCell = "A5";
    private const string SummaryReportFileCell = "C5";
    private const string SummaryOtherFileCell = "D5";
    private const string SummaryTechnicalFileCell = "B5";
    private const string SummaryOneDriveCell = "E5";
    internal const string SummaryOneDriveAction = "__ONEDRIVE__";
    private static readonly (int Col, string Cell, string Category)[] SummaryFileCells =
    {
        (1, SummaryLetterFileCell, ProjectFileCategory.Letter),
        (2, SummaryTechnicalFileCell, ProjectFileCategory.TechnicalHse),
        (3, SummaryReportFileCell, ProjectFileCategory.Report),
        (4, SummaryOtherFileCell, ProjectFileCategory.Other),
        (5, SummaryOneDriveCell, SummaryOneDriveAction)
    };
    private static readonly string[] SummaryDateFileHeaders = { "Claim Files", "Daily Reports" };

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
        foreach (var row in rows)
        {
            if (row.TimeStart != TimeOnly.MinValue || row.TimeEnd != TimeOnly.MinValue)
                RuleCalculator.ApplyRecordCalculations(row);
        }
        ProjectFilesCoordinator.RefreshDateCountsForProject(project.ProjectCode);
        foreach (var row in rows)
        {
            row.ClaimFiles = ProjectFilesCoordinator.FormatDateCellLabel(project.ProjectCode, ProjectFileCategory.CombinedClaimsQuery, row.Date);
            row.DailyReports = ProjectFilesCoordinator.FormatDateCellLabel(project.ProjectCode, ProjectFileCategory.DailyReport, row.Date);
        }
        TableMapper.PopulateTableSafe<ProjectSummaryRow>((object)ws, rows, SummaryTableFallbackNames);
        FileButtonCellStyler.StyleTableColumns(ws, SummaryTableFallbackNames, SummaryDateFileHeaders,
            (Func<string, FileButtonState>)ProjectFilesCoordinator.ClassifyCellLabel);
    }

    private static void WriteTopBar(dynamic ws, ProjectRecord project)
    {
        try { ws.Range[SummaryProjectCodeCell].Value2 = project.ProjectCode; } catch { }
        try { ws.Range[SummaryCategoryCell].Value2 = project.Category == ProjectCategory.None ? string.Empty : project.Category.ToString(); } catch { }
        try { ws.Range[SummaryCompanyCell].Value2 = CompanyOf(project); } catch { }
        WriteSummaryFileBar(ws, project.ProjectCode);
    }

    // =========================================================================
    // 6. FILE BAR (row 4 labels, row 5 buttons)
    // =========================================================================
    internal static bool IsSummarySheet(string? sheetName)
    {
        string n = sheetName?.Trim() ?? string.Empty;
        return SummarySheetAliases.Any(a => a.Equals(n, StringComparison.OrdinalIgnoreCase));
    }

    internal static bool TryGetSummaryFileCategory(int row, int col, out string category)
    {
        category = string.Empty;
        if (row != SummaryFileBarRow) return false;
        foreach (var (c, _, cat) in SummaryFileCells)
        {
            if (c == col) { category = cat; return true; }
        }
        return false;
    }

    internal static string GetSummarySelectedProjectCode(dynamic ws)
    {
        try
        {
            string text = ToText(ws.Range[SummaryProjectCodeCell].Value2);
            int sep = text.IndexOf(" — ", StringComparison.Ordinal);
            if (sep >= 0) text = text[..sep];
            return text.Trim().ToUpperInvariant();
        }
        catch { return string.Empty; }
    }

    internal static void WriteSummaryFileBar(dynamic ws, string projectCode)
    {
        foreach (var (_, cellAddr, category) in SummaryFileCells)
        {
            try
            {
                dynamic cell = ws.Range[cellAddr];
                if (string.IsNullOrWhiteSpace(projectCode))
                {
                    cell.ClearContents();
                    FileButtonCellStyler.StyleSingleCell(cell, FileButtonState.Empty);
                }
                else if (category == SummaryOneDriveAction)
                {
                    cell.Value2 = "☁ Open Folder";
                    FileButtonCellStyler.StyleSingleCell(cell, FileButtonState.Preview);
                }
                else
                {
                    string label = ProjectFilesCoordinator.FormatCellLabel(projectCode, category, aggregateOther: false);
                    cell.Value2 = label;
                    FileButtonCellStyler.StyleSingleCell(cell, ProjectFilesCoordinator.ClassifyCellLabel(label));
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ProjectManager] Summary file bar write failed ({cellAddr}): {ex.Message}");
            }
        }
    }

    internal static void RefreshSummaryFileCellIfShowing(object wbObj, string projectCode, string category)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, "Project Summary");
            if (ws == null) return;
            if (!GetSummarySelectedProjectCode(ws).Equals(projectCode.Trim(), StringComparison.OrdinalIgnoreCase)) return;

            foreach (var (_, cellAddr, cat) in SummaryFileCells)
            {
                if (cat != category) continue;
                using var _ = SheetOperations.Freeze();
                dynamic cell = ws.Range[cellAddr];
                string label = ProjectFilesCoordinator.FormatCellLabel(projectCode, category);
                cell.Value2 = label;
                FileButtonCellStyler.StyleSingleCell(cell, ProjectFilesCoordinator.ClassifyCellLabel(label));
                break;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Summary file cell refresh failed: {ex.Message}");
        }
    }

    /// <summary>Updates one Claim Files / Daily Reports cell in ProjectSummaryTable (Excel macro thread).</summary>
    internal static void RefreshSummaryDateCellIfShowing(object? wbObj, string projectCode, string categoryKey, DateOnly date)
    {
        if (wbObj == null) return;
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, "Project Summary");
            if (ws == null) return;
            if (!GetSummarySelectedProjectCode(ws).Equals(projectCode.Trim(), StringComparison.OrdinalIgnoreCase)) return;

            string fileHeader = categoryKey == ProjectFileCategory.DailyReport ? "Daily Reports" : "Claim Files";
            dynamic table = ws.ListObjects[SummaryTableFallbackNames[0]];
            dynamic? body = table.DataBodyRange;
            if (body == null) return;
            if (table.HeaderRowRange.Value2 is not object[,] headers) return;

            int lo = headers.GetLowerBound(1), hi = headers.GetUpperBound(1);
            int dateIdx = -1, fileIdx = -1;
            for (int c = lo; c <= hi; c++)
            {
                string h = ToText(headers[headers.GetLowerBound(0), c]);
                if (dateIdx < 0 && h.Equals("Date", StringComparison.OrdinalIgnoreCase)) dateIdx = c - lo + 1;
                if (fileIdx < 0 && h.Equals(fileHeader, StringComparison.OrdinalIgnoreCase)) fileIdx = c - lo + 1;
            }
            if (dateIdx < 0 || fileIdx < 0) return;

            object? raw = body.Columns[dateIdx].Value2;
            int rowIdx = -1;
            if (raw is object[,] dates)
            {
                int rl = dates.GetLowerBound(0), ru = dates.GetUpperBound(0), cl = dates.GetLowerBound(1);
                for (int r = rl; r <= ru; r++)
                    if (CellToDate(dates[r, cl]) == date) { rowIdx = r - rl + 1; break; }
            }
            else if (CellToDate(raw) == date) rowIdx = 1;
            if (rowIdx < 0) return;

            using var _ = SheetOperations.Freeze();
            dynamic cell = body.Cells[rowIdx, fileIdx];
            string label = ProjectFilesCoordinator.FormatDateCellLabel(projectCode, categoryKey, date);
            cell.Value2 = label;
            FileButtonCellStyler.StyleSingleCell(cell, ProjectFilesCoordinator.ClassifyCellLabel(label));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Summary date cell refresh failed: {ex.Message}");
        }
    }

    internal static DateOnly? CellToDate(object? v)
        => v is double oa ? DateOnly.FromDateTime(DateTime.FromOADate(oa)) : ParseStartDate(ToText(v));

    /// <summary>Opens Project Summary for <paramref name="projectCode"/> (Excel macro thread).</summary>
    internal static void NavigateToProjectSummary(object? wbObj, string projectCode)
    {
        if (wbObj == null || string.IsNullOrWhiteSpace(projectCode)) return;
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, "Project Summary");
            if (ws == null) return;
            ws.Activate();
            ws.Range[SummaryProjectCodeCell].Value2 = projectCode.Trim();
            SummaryObserver.ApplyFrozen(ws, SummaryProjectCodeCell);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Navigate to Project Summary failed: {ex.Message}");
        }
    }

    private static void ClearSummary(dynamic ws, bool clearCode, bool clearCategory, bool clearCompany)
    {
        if (clearCode) { try { ws.Range[SummaryProjectCodeCell].ClearContents(); } catch { } }
        if (clearCategory) { try { ws.Range[SummaryCategoryCell].ClearContents(); } catch { } }
        if (clearCompany) { try { ws.Range[SummaryCompanyCell].ClearContents(); } catch { } }
        WriteSummaryFileBar(ws, string.Empty);
        TableMapper.PopulateTableSafe<ProjectSummaryRow>((object)ws, new List<ProjectSummaryRow>(), SummaryTableFallbackNames);
    }
}
