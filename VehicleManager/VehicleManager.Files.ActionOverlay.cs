namespace SKSB_App.VehicleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// OdometersTable[Source File] CELLS -> SELECT IN SERVER FILE TREE
// =========================================================================
internal static class OdometerFileActionOverlay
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
            AppLogger.Warn($"[OdometerFiles] Overlay hook failed: {ex.Message}");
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
            if (TryResolveCell(target, out long odometerId))
                QueueOpenInTree(odometerId, focusTree: false);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[OdometerFiles] Overlay selection failed: {ex.Message}");
        }
    }

    private static void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (!TryResolveCell(target, out long odometerId)) return;
            cancel = true;
            QueueOpenInTree(odometerId, focusTree: true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[OdometerFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    private static bool TryResolveCell(dynamic target, out long odometerId)
    {
        odometerId = 0;
        if (Convert.ToInt64((object)target.CountLarge) != 1) return false;

        dynamic lo;
        try { lo = target.ListObject; } catch { return false; }
        if (lo == null) return false;
        if (!string.Equals((string)lo.Name, "OdometersTable", StringComparison.OrdinalIgnoreCase)) return false;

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
        if (!string.Equals(headers[colIdx - 1], TableMapper.NormalizeHeader(OdometerFilesCoordinator.SourceFileHeader), StringComparison.OrdinalIgnoreCase))
            return false;

        string idKey = TableMapper.NormalizeHeader("Fuel Transaction ID");
        int idIdx = Array.FindIndex(headers, h => string.Equals(h, idKey, StringComparison.OrdinalIgnoreCase));
        if (idIdx >= 0)
        {
            dynamic ws = target.Worksheet;
            object? raw = ws.Cells[row, firstCol + idIdx].Value2;
            odometerId = TableMapper.ConvertValue(raw, typeof(long)) is long l ? l : 0;
        }
        return true;
    }

    // Always on the Excel macro thread.
    private static void QueueOpenInTree(long odometerId, bool focusTree)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                var (fileId, _) = odometerId > 0 ? OdometerFilesCoordinator.GetServerFile(odometerId) : (null, null);
                if (fileId is > 0) ManagerRibbonBase.FocusFileTreeEntity(fileId.Value.ToString(), focusTree: focusTree);
                else ManagerRibbonBase.OpenDefaultFileTreeIfSupported();
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[OdometerFiles] Open in file tree failed for fuel row {odometerId}: {ex.Message}");
            }
        });
    }
}
