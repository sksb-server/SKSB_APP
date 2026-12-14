namespace SKSB_App.ClaimManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// ClaimsTable[Receipt File] CELLS -> SELECT IN SERVER FILE TREE
// =========================================================================
internal static class ClaimFileActionOverlay
{
    // Pinned COM event delegates (registered and unregistered with the same instances).
    private delegate void SheetSelectionChangeDelegate(dynamic sh, dynamic target);
    private delegate void SheetBeforeDoubleClickDelegate(dynamic sh, dynamic target, ref bool cancel);
    private static SheetSelectionChangeDelegate? _selectionHandler;
    private static SheetBeforeDoubleClickDelegate? _doubleClickHandler;
    private static bool _isHooked;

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
            AppLogger.Warn($"[ClaimFiles] Overlay hook failed: {ex.Message}");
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

    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (TryResolveReceiptCell(target, out long claimId, out string projectId))
                QueueOpenInTree(claimId, projectId, focusTree: false);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Overlay selection failed: {ex.Message}");
        }
    }

    private static void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (!TryResolveReceiptCell(target, out long claimId, out string projectId)) return;
            cancel = true;
            QueueOpenInTree(claimId, projectId, focusTree: true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    /// <summary>Opens (and focuses) the Folder Tree for the claim file cell <paramref name="target"/> (used by the Claim Files dropdown).</summary>
    internal static void OpenCellInTree(dynamic target)
    {
        try
        {
            if (TryResolveReceiptCell(target, out long claimId, out string projectId))
                QueueOpenInTree(claimId, projectId, focusTree: true);
            else
                ExcelAsyncUtil.QueueAsMacro(() => ManagerRibbonBase.OpenDefaultFileTreeIfSupported());
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Open in tree failed: {ex.Message}");
        }
    }

    /// <summary>True when <paramref name="target"/> is one data-body cell in a claims table's file column.</summary>
    private static bool TryResolveReceiptCell(dynamic target, out long claimId, out string projectId)
    {
        claimId = 0;
        projectId = string.Empty;
        if (Convert.ToInt64((object)target.CountLarge) != 1) return false;

        dynamic lo;
        try { lo = target.ListObject; } catch { return false; }
        if (lo == null) return false;
        if (!SheetMapper.IsClaimTable((string)lo.Name)) return false;

        dynamic? body = lo.DataBodyRange;
        if (body == null) return false;
        int row = (int)target.Row, col = (int)target.Column;
        int bodyTop = (int)body.Row;
        if (row < bodyTop || row >= bodyTop + (int)body.Rows.Count) return false;

        dynamic range = lo.Range;
        int firstCol = (int)range.Column;
        int colCount = (int)range.Columns.Count;
        int colIdx = col - firstCol + 1;
        if (colIdx < 1 || colIdx > colCount) return false;

        object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, colCount);
        var headers = new string[colCount];
        for (int c = 1; c <= colCount; c++) headers[c - 1] = TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty);
        if (!ClaimFilesCoordinator.IsFileColumnHeader(headers[colIdx - 1])) return false;

        dynamic ws = target.Worksheet;
        object rowRange = ws.Range[ws.Cells[row, firstCol], ws.Cells[row, firstCol + colCount - 1]];
        object[,] vals = TableMapper.GetRange2DValues(rowRange, 1, colCount);

        object? V(string header)
        {
            string key = TableMapper.NormalizeHeader(header);
            for (int i = 0; i < headers.Length; i++)
                if (string.Equals(headers[i], key, StringComparison.OrdinalIgnoreCase)) return vals[1, i + 1];
            return null;
        }

        claimId = TableMapper.ConvertValue(V("Claim ID"), typeof(long)) is long l ? l : 0;
        projectId = RowDelta.NormUpperKey(SheetMapperHelper.CleanString((V("Project Code") ?? V("Project ID"))));
        return true;
    }

    // Always on the Excel macro thread.
    private static void QueueOpenInTree(long claimId, string projectId, bool focusTree)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                long firstFileId = 0;
                if (claimId > 0)
                {
                    foreach (var f in ClaimFilesCoordinator.GetServerFiles(claimId))
                        if (f.FileId > 0) { firstFileId = f.FileId; break; }
                }

                if (firstFileId > 0) ManagerRibbonBase.FocusFileTreeEntity(firstFileId.ToString(), focusTree: focusTree);
                else if (!string.IsNullOrWhiteSpace(projectId)) ManagerRibbonBase.FocusFileTreeEntity(projectId, focusTree: focusTree);
                else ManagerRibbonBase.OpenDefaultFileTreeIfSupported();
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ClaimFiles] Open in file tree failed for claim {claimId}: {ex.Message}");
            }
        });
    }
}
