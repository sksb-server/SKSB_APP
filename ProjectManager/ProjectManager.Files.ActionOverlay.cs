namespace SKSB_App.ProjectManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.Ribbon;

// =========================================================================
// FILE-VAULT CELLS -> SELECT IN SERVER FILE TREE
// =========================================================================
internal static class ProjectFileActionOverlay
{
    private static readonly string[] FileTables = { SheetMapper.GeneralTableName, SheetMapper.InternalTableName };
    private const string SummaryTableName = "ProjectSummaryTable";

    // Pinned COM event delegates (registered and unregistered with the same instances).
    private delegate void SheetSelectionChangeDelegate(dynamic sh, dynamic target);
    private delegate void SheetBeforeDoubleClickDelegate(dynamic sh, dynamic target, ref bool cancel);
    private static SheetSelectionChangeDelegate? _selectionHandler;
    private static SheetBeforeDoubleClickDelegate? _doubleClickHandler;
    private static bool _isHooked;

    // =========================================================================
    // 1. REGISTER / UNREGISTER
    // =========================================================================
    public static void Register()
    {
        if (_isHooked) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            _selectionHandler = new SheetSelectionChangeDelegate(OnSelectionChange);
            _doubleClickHandler = new SheetBeforeDoubleClickDelegate(OnBeforeDoubleClick);
            xlApp.SheetSelectionChange += _selectionHandler;
            xlApp.SheetBeforeDoubleClick += _doubleClickHandler;
            _isHooked = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Overlay hook failed: {ex.Message}");
        }
    }

    public static void Unregister()
    {
        try
        {
            if (_isHooked)
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                try { xlApp.SheetSelectionChange -= _selectionHandler; } catch { }
                try { xlApp.SheetBeforeDoubleClick -= _doubleClickHandler; } catch { }
            }
        }
        catch { }
        _isHooked = false;
        _selectionHandler = null;
        _doubleClickHandler = null;
    }

    // =========================================================================
    // 2. EVENT HANDLERS
    // =========================================================================
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (TryResolveFileCell(target, out string code, out string? subfolderHint))
                QueueOpenInTree(code, subfolderHint, focusTree: false);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Overlay selection failed: {ex.Message}");
        }
    }

    private static void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (!TryResolveFileCell(target, out string code, out string? subfolderHint)) return;
            cancel = true;
            QueueOpenInTree(code, subfolderHint, focusTree: true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    /// <summary>
    /// True when <paramref name="target"/> is a single file-vault cell: the "Files" column of a project table,
    /// the Project Summary A5 button, or a Claim Files / Daily Reports cell in ProjectSummaryTable.
    /// </summary>
    private static bool TryResolveFileCell(dynamic target, out string code, out string? subfolderHint)
    {
        code = string.Empty;
        subfolderHint = null;
        if (Convert.ToInt64((object)target.CountLarge) != 1) return false;

        dynamic? lo;
        try { lo = target.ListObject; } catch { lo = null; }
        string name = lo == null ? string.Empty : (string)lo.Name;

        // Case 1: General / Internal project tables -> "Files" column.
        if (lo != null && FileTables.Contains(name, StringComparer.OrdinalIgnoreCase))
        {
            if (!TryGetColumnHeader(target, lo, out string header, out int rowIdx, out dynamic range)) return false;
            if (!header.Equals(ProjectFilesCoordinator.FilesHeader, StringComparison.OrdinalIgnoreCase)) return false;

            int codeIdx = FindHeaderIndex(range, ProjectFilesCoordinator.ProjectCodeHeader);
            if (codeIdx < 0) return false;
            // Blank rows resolve with code = "" so the bar can still open the file tree.
            code = (Convert.ToString(range.Cells[rowIdx, codeIdx].Value2) ?? string.Empty).Trim().ToUpperInvariant();
            return true;
        }

        // Case 2: Project Summary sheet.
        try
        {
            dynamic ws = target.Worksheet;
            if (!SheetMapper.IsSummarySheet((string)ws.Name)) return false;

            if (SheetMapper.IsSummaryFilesCell((int)target.Row, (int)target.Column))
            {
                code = SheetMapper.GetSummarySelectedProjectCode(ws);
                return code.Length > 0;
            }

            if (lo == null || !name.Equals(SummaryTableName, StringComparison.OrdinalIgnoreCase)) return false;
            if (!TryGetColumnHeader(target, lo, out string header, out int _, out dynamic _)) return false;

            if (header.Equals("Claim Files", StringComparison.OrdinalIgnoreCase)) subfolderHint = "Claim";
            else if (header.Equals("Daily Reports", StringComparison.OrdinalIgnoreCase)) subfolderHint = "Report";
            else return false;

            code = SheetMapper.GetSummarySelectedProjectCode(ws);
            return code.Length > 0;
        }
        catch { return false; }
    }

    /// <summary>Resolves the header text and table-relative row of a single data-body cell.</summary>
    private static bool TryGetColumnHeader(dynamic target, dynamic lo, out string header, out int rowIdx, out dynamic range)
    {
        header = string.Empty;
        rowIdx = 0;
        range = lo.Range;

        dynamic? body = lo.DataBodyRange;
        if (body == null) return false;
        int row = (int)target.Row, col = (int)target.Column;
        int bodyTop = (int)body.Row;
        if (row < bodyTop || row >= bodyTop + (int)body.Rows.Count) return false;

        int colIdx = col - (int)range.Column + 1;
        rowIdx = row - (int)range.Row + 1;
        if (colIdx < 1 || colIdx > (int)range.Columns.Count) return false;

        header = (Convert.ToString(range.Cells[1, colIdx].Value2) ?? string.Empty).Trim();
        return true;
    }

    private static int FindHeaderIndex(dynamic range, string header)
    {
        int count = (int)range.Columns.Count;
        for (int c = 1; c <= count; c++)
        {
            string h = (Convert.ToString(range.Cells[1, c].Value2) ?? string.Empty).Trim();
            if (h.Equals(header, StringComparison.OrdinalIgnoreCase)) return c;
        }
        return -1;
    }

    // =========================================================================
    // 3. ACTION (always on the Excel macro thread)
    // =========================================================================
    private static void QueueOpenInTree(string code, string? subfolderHint, bool focusTree)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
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
        });
    }
}
