namespace SKSB_App.ProjectManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// FILE-VAULT CELLS -> SELECT IN SERVER FILE TREE
// =========================================================================
internal static class ProjectFileActionOverlay
{
    private static readonly string[] FileTables = { SheetMapper.GeneralTableName, SheetMapper.InternalTableName };
    private const string SummaryTableName = "ProjectSummaryTable";

    // Only react inside the Project Manager workbook.
    private static readonly FileActionOverlayHost OverlayHost = new("ProjectFiles", TryMatchDoubleClick, OnSelectionChange)
    {
        WorkbookGuard = sh => SheetOperations.IsModuleWorkbook((object)sh.Parent, Events.ProjectSyncDescriptor)
    };

    public static void Register() => OverlayHost.Register();

    public static void Unregister() => OverlayHost.Unregister();

    // =========================================================================
    // 1. EVENT HANDLERS
    // =========================================================================
    // Runs on the macro thread (queued by FileActionOverlayHost).
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        if (TryResolveFileCell(target, out string code, out string? subfolderHint))
            OpenInTree(code, subfolderHint, focusTree: false);
    }

    private static Action? TryMatchDoubleClick(dynamic sh, dynamic target)
    {
        if (!TryResolveFileCell(target, out string code, out string? subfolderHint)) return null;
        return () => OpenInTree(code, subfolderHint, focusTree: true);
    }

    /// <summary>
    /// True when <paramref name="target"/> is a single file-vault cell: the "Files" column of a project table,
    /// the Project Summary A5 button, or a Claim Files / Daily Reports cell in ProjectSummaryTable.
    /// </summary>
    private static bool TryResolveFileCell(dynamic target, out string code, out string? subfolderHint)
    {
        code = string.Empty;
        subfolderHint = null;

        string filesHeader = TableMapper.NormalizeHeader(ProjectFilesCoordinator.FilesHeader);

        // Case 1: General / Internal project tables -> "Files" column. Blank rows resolve with code = "" so the bar can still open the file tree.
        if (TableMapper.TryResolveDataCell((object)target, name => FileTables.Contains(name, StringComparer.OrdinalIgnoreCase),
                h => string.Equals(h, filesHeader, StringComparison.OrdinalIgnoreCase), out ResolvedTableCell fileCell))
        {
            string codeHeader = TableMapper.NormalizeHeader(ProjectFilesCoordinator.ProjectCodeHeader);
            if (!fileCell.NormalizedHeaders.Contains(codeHeader, StringComparer.OrdinalIgnoreCase)) return false;
            code = (Convert.ToString(fileCell.ReadRow()(ProjectFilesCoordinator.ProjectCodeHeader)) ?? string.Empty).Trim().ToUpperInvariant();
            return true;
        }

        // Case 2: Project Summary sheet.
        try
        {
            if (Convert.ToInt64((object)target.CountLarge) != 1) return false;
            dynamic ws = target.Worksheet;
            if (!SheetMapper.IsSummarySheet((string)ws.Name)) return false;

            if (SheetMapper.IsSummaryFilesCell((int)target.Row, (int)target.Column))
            {
                code = SheetMapper.GetSummarySelectedProjectCode(ws);
                return code.Length > 0;
            }

            string claimHeader = TableMapper.NormalizeHeader("Claim Files");
            string reportHeader = TableMapper.NormalizeHeader("Daily Reports");
            if (!TableMapper.TryResolveDataCell((object)target, name => name.Equals(SummaryTableName, StringComparison.OrdinalIgnoreCase),
                    h => string.Equals(h, claimHeader, StringComparison.OrdinalIgnoreCase) || string.Equals(h, reportHeader, StringComparison.OrdinalIgnoreCase),
                    out ResolvedTableCell sumCell))
                return false;

            subfolderHint = string.Equals(sumCell.NormalizedHeaders[sumCell.ColIndex - 1], claimHeader, StringComparison.OrdinalIgnoreCase) ? "Claim" : "Report";
            code = SheetMapper.GetSummarySelectedProjectCode(ws);
            return code.Length > 0;
        }
        catch { return false; }
    }

    // =========================================================================
    // 2. ACTION (always on the Excel macro thread)
    // =========================================================================
    private static void OpenInTree(string code, string? subfolderHint, bool focusTree)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(code)) ManagerRibbonBase.OpenDefaultFileTreeIfSupported();
            else ManagerRibbonBase.FocusFileTreeEntity(code, subfolderHint, focusTree);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Open in file tree failed for '{code}': {ex.Message}");
        }
    }
}
