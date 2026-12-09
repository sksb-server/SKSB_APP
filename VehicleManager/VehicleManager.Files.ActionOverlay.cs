namespace SKSB_App.VehicleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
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

    /// <summary>Resolved 'Source File' cell: target table, row identity and (for unsaved rows) the signature inputs.</summary>
    private sealed record CellContext(string ExcelTable, ComplianceTableInfo? Compliance, long RowId, string Plate, DateOnly Date, string TypeKey, int Row, int Col, string SheetName);

    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (TryResolveCell(target, out CellContext ctx))
                QueueOpenInTree(ctx, focusTree: false);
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
            if (!TryResolveCell(target, out CellContext ctx)) return;
            cancel = true;
            QueueOpenInTree(ctx, focusTree: true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[OdometerFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    private static DateOnly ToDateOnly(object? raw)
    {
        if (raw is double d) return DateOnly.FromDateTime(DateTime.FromOADate(d));
        if (raw is DateTime dt) return DateOnly.FromDateTime(dt);
        return DateTime.TryParse(raw?.ToString(), out var p) ? DateOnly.FromDateTime(p) : DateOnly.FromDateTime(DateTime.Today);
    }

    private static bool TryResolveCell(dynamic target, out CellContext ctx)
    {
        ctx = null!;
        if (Convert.ToInt64((object)target.CountLarge) != 1) return false;

        dynamic lo;
        try { lo = target.ListObject; } catch { return false; }
        if (lo == null) return false;
        string tableName = (string)lo.Name;
        bool isOdo = string.Equals(tableName, "OdometersTable", StringComparison.OrdinalIgnoreCase);
        bool isMaster = string.Equals(tableName, ComplianceFilesCoordinator.MasterTable, StringComparison.OrdinalIgnoreCase);
        var comp = isOdo || isMaster ? null : ComplianceFilesCoordinator.FindByExcelTable(tableName);
        if (!isOdo && !isMaster && comp == null) return false;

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

        dynamic ws = target.Worksheet;
        object? CellOf(string header)
        {
            string key = TableMapper.NormalizeHeader(header);
            int idx = Array.FindIndex(headers, h => string.Equals(h, key, StringComparison.OrdinalIgnoreCase));
            return idx >= 0 ? (object?)ws.Cells[row, firstCol + idx].Value2 : null;
        }

        string plate = CellOf("Vehicle Plate")?.ToString() ?? string.Empty;
        if (isMaster)
        {
            ctx = new CellContext(tableName, null, 0, plate, DateOnly.FromDateTime(DateTime.Today), string.Empty, row, col, (string)ws.Name);
            return true;
        }
        string idHeader = isOdo ? "Fuel Transaction ID" : comp!.IdHeader;
        long rowId = TableMapper.ConvertValue(CellOf(idHeader), typeof(long)) is long l ? l : 0;
        DateOnly date = ToDateOnly(CellOf(isOdo ? "Date" : comp!.DateHeader));
        string typeKey = comp != null && comp.TypeHeader.Length > 0 ? CellOf(comp.TypeHeader)?.ToString() ?? string.Empty : string.Empty;
        ctx = new CellContext(tableName, comp, rowId, plate, date, typeKey, row, col, (string)ws.Name);
        return true;
    }

    private static bool IsMaster(CellContext c)
        => string.Equals(c.ExcelTable, ComplianceFilesCoordinator.MasterTable, StringComparison.OrdinalIgnoreCase);

    private static (long? FileId, string FileName) GetServerFile(CellContext c)
        => IsMaster(c) ? ComplianceFilesCoordinator.GetMasterServerFile(c.Plate)
            : c.RowId <= 0 ? (null, string.Empty)
            : c.Compliance == null ? OdometerFilesCoordinator.GetServerFile(c.RowId)
            : ComplianceFilesCoordinator.GetServerFile(c.Compliance.DbTable, c.RowId);

    private static bool HasPending(CellContext c)
        => IsMaster(c) ? ComplianceFilesCoordinator.HasPendingMaster(c.Plate)
            : c.Compliance == null
            ? c.RowId > 0 && OdometerFilesCoordinator.IsSavedOdometer(c.RowId) && OdometerFilesCoordinator.HasPendingFor(c.RowId, string.Empty)
            : ComplianceFilesCoordinator.HasPendingFor(c.Compliance.DbTable, c.RowId,
                ComplianceFilesCoordinator.BuildSignature(c.Compliance.DbTable, c.Plate, c.Date, c.TypeKey));

    // Always on the Excel macro thread.
    // View/Tree: a linked file focuses it in the File Tree (double-click also focuses the pane).
    // Attach: double-click on an unlinked, non-pending cell picks a local file (upload+link when saved & online, else queued).
    private static void QueueOpenInTree(CellContext c, bool focusTree)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                var (fileId, _) = GetServerFile(c);
                if (fileId is > 0) ManagerRibbonBase.FocusFileTreeEntity(fileId.Value.ToString(), focusTree: focusTree);
                else if (focusTree && !HasPending(c) && !string.IsNullOrWhiteSpace(c.Plate)) AttachFile(c);
                else ManagerRibbonBase.OpenDefaultFileTreeIfSupported();
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[OdometerFiles] Open in file tree failed for {c.ExcelTable} row {c.RowId}: {ex.Message}");
            }
        });
    }

    private static void AttachFile(CellContext c)
    {
        bool master = IsMaster(c);
        bool saved = master ? ComplianceFilesCoordinator.IsSavedMaster(c.Plate)
            : c.Compliance == null ? OdometerFilesCoordinator.IsSavedOdometer(c.RowId)
            : ComplianceFilesCoordinator.IsSavedRow(c.Compliance.DbTable, c.RowId);
        if (c.Compliance == null && !master && !saved)
        {
            SheetOperations.UnfreezeForModal();
            MessageBox.Show("Save this fuel row to the system first, then attach its source file.", "Source File",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        SheetOperations.UnfreezeForModal();
        using var dlg = new OpenFileDialog { Title = "Select source file", Filter = OdometerFilesCoordinator.SourceFileFilter };
        if (dlg.ShowDialog() != DialogResult.OK) return;
        string path = dlg.FileName;

        string label;
        if (saved && !ServerEnvironment.IsOffline)
        {
            string err;
            bool ok = master
                ? ComplianceFilesCoordinator.TryUploadAndLinkMaster(c.Plate, path, OdometerFilesCoordinator.SourceManual, null, out err)
                : c.Compliance == null
                ? OdometerFilesCoordinator.TryUploadAndLinkSingle(c.RowId, c.Plate, c.Date, path, OdometerFilesCoordinator.SourceManual, null, out err)
                : ComplianceFilesCoordinator.TryUploadAndLinkSingle(c.Compliance.DbTable, c.RowId, c.Plate, c.Date, path,
                    OdometerFilesCoordinator.SourceManual, null, out err);
            if (!ok)
            {
                MessageBox.Show($"Could not attach the file: {err}", "Source File", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var (fileId, name) = GetServerFile(c);
            label = "▸ " + (string.IsNullOrWhiteSpace(name) ? $"File #{fileId}" : name);
        }
        else
        {
            if (master) ComplianceFilesCoordinator.QueueForMaster(c.Plate, path, OdometerFilesCoordinator.SourceManual);
            else if (c.Compliance == null) OdometerFilesCoordinator.QueueForSavedOdometer(c.RowId, path, OdometerFilesCoordinator.SourceManual);
            else if (saved) ComplianceFilesCoordinator.QueueForSavedRow(c.Compliance.DbTable, c.RowId, path, OdometerFilesCoordinator.SourceManual);
            else ComplianceFilesCoordinator.QueueForNewRow(c.Compliance.DbTable, c.Plate, c.Date, c.TypeKey, path, OdometerFilesCoordinator.SourceManual);
            label = OdometerFilesCoordinator.PendingLabel;
        }

        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic ws;
        try { ws = xlApp.ActiveWorkbook.Worksheets[c.SheetName]; }
        catch { ws = xlApp.ActiveSheet; }
        using (var _ =SheetOperations.Freeze())
        {
            ws.Cells[c.Row, c.Col].Value2 = label;
        }
        try { ComplianceFilesCoordinator.StyleSourceFileColumn(ws, c.ExcelTable); } catch { }
    }
}
