namespace SKSB_App.StaffManager;

using System.Diagnostics;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// STAFF CHILD TABLES [Source File] CELLS -> ATTACH / OPEN / DETACH (double-click)
// =========================================================================
internal static class StaffFileActionOverlay
{
    private delegate void SheetBeforeDoubleClickDelegate(dynamic sh, dynamic target, ref bool cancel);
    private static SheetBeforeDoubleClickDelegate? _doubleClickHandler;
    private static bool _isHooked;

    public static void Register()
    {
        if (_isHooked) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            _doubleClickHandler = new SheetBeforeDoubleClickDelegate(OnBeforeDoubleClick);
            xlApp.SheetBeforeDoubleClick += _doubleClickHandler;
            _isHooked = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffFiles] Overlay hook failed: {ex.Message}");
        }
    }

    public static void Unregister()
    {
        try
        {
            if (_isHooked)
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                try { xlApp.SheetBeforeDoubleClick -= _doubleClickHandler; } catch { }
            }
        }
        catch { }
        _isHooked = false;
        _doubleClickHandler = null;
    }

    private sealed record CellContext(StaffFileTableInfo Info, long RowId, long StaffId, DateOnly Date, string TypeKey, int Row, int Col, string SheetName);

    private static void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (!TryResolveCell(target, out CellContext ctx)) return;
            cancel = true;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { HandleClick(ctx); }
                catch (Exception ex) { AppLogger.Warn($"[StaffFiles] Overlay action failed for {ctx.Info.ExcelTable} row {ctx.RowId}: {ex.Message}"); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffFiles] Overlay double-click failed: {ex.Message}");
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
        var info = StaffFilesCoordinator.FindByExcelTable((string)lo.Name);
        if (info == null) return false;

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
        if (!string.Equals(headers[colIdx - 1], TableMapper.NormalizeHeader(StaffFilesCoordinator.SourceFileHeader), StringComparison.OrdinalIgnoreCase))
            return false;

        dynamic ws = target.Worksheet;
        object? CellOf(string header)
        {
            string key = TableMapper.NormalizeHeader(header);
            int idx = Array.FindIndex(headers, h => string.Equals(h, key, StringComparison.OrdinalIgnoreCase));
            return idx >= 0 ? (object?)ws.Cells[row, firstCol + idx].Value2 : null;
        }

        long rowId = TableMapper.ConvertValue(CellOf(info.IdHeader), typeof(long)) is long l ? l : 0;
        long staffId = TableMapper.ConvertValue(CellOf("Staff ID"), typeof(long)) is long s ? s : 0;
        DateOnly date = ToDateOnly(CellOf(info.DateHeader));
        string typeKey = info.TypeHeader.Length > 0 ? CellOf(info.TypeHeader)?.ToString() ?? string.Empty : string.Empty;
        ctx = new CellContext(info, rowId, staffId, date, typeKey, row, col, (string)ws.Name);
        return true;
    }

    // Always on the Excel macro thread.
    private static void HandleClick(CellContext c)
    {
        var (fileId, name) = StaffFilesCoordinator.GetServerFile(c.Info.DbTable, c.RowId);
        string sig = StaffFilesCoordinator.BuildSignature(c.Info.DbTable, c.StaffId, c.Date, c.TypeKey);
        bool pending = StaffFilesCoordinator.HasPendingFor(c.Info.DbTable, c.RowId, sig);

        SheetOperations.UnfreezeForModal();
        if (fileId is > 0)
        {
            var r = MessageBox.Show($"'{name}'\n\nYes = Open file\nNo = Detach file from this row\nCancel = Do nothing",
                "Source File", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (r == DialogResult.Yes) OpenServerFile(fileId.Value, name);
            else if (r == DialogResult.No) DetachServerFile(c);
        }
        else if (pending)
        {
            var r = MessageBox.Show("A file is queued for upload on this row.\n\nYes = Remove the queued file\nNo = Replace it with another file",
                "Source File", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (r == DialogResult.Yes) { StaffFilesCoordinator.RemovePending(c.Info.DbTable, c.RowId, sig); WriteLabel(c, StaffFilesCoordinator.AttachLabel); }
            else if (r == DialogResult.No) AttachFile(c);
        }
        else if (c.StaffId > 0 || c.RowId > 0)
        {
            AttachFile(c);
        }
    }

    private static void OpenServerFile(long fileId, string name)
    {
        try
        {
            string safe = string.Concat((string.IsNullOrWhiteSpace(name) ? $"File_{fileId}" : name).Split(Path.GetInvalidFileNameChars()));
            string dest = Path.Combine(Path.GetTempPath(), "SKSB_StaffFiles", fileId.ToString(), safe);
            Task.Run(() => StaffFileClient.DownloadFileToPathAsync(fileId, dest, makeReadOnly: true)).GetAwaiter().GetResult();
            Process.Start(new ProcessStartInfo(dest) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException ae ? ae.GetBaseException() : ex;
            AppLogger.Warn($"[StaffFiles] Open file {fileId} failed: {root.Message}");
            MessageBox.Show($"Could not open the file: {root.Message}", "Source File", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static void DetachServerFile(CellContext c)
    {
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show("Detaching a file requires a server connection.", "Source File", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        bool ok;
        try { ok = ServerSyncCommands.AttachSourceFileToSavedRow(c.Info.DbTable, c.RowId, 0, out _); }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffFiles] Detach failed for {c.Info.DbTable} {c.RowId}: {ex.Message}");
            ok = false;
        }
        if (!ok)
        {
            MessageBox.Show("Could not detach the file from this row.", "Source File", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        WriteLabel(c, StaffFilesCoordinator.AttachLabel);
    }

    private static void AttachFile(CellContext c)
    {
        bool saved = StaffFilesCoordinator.IsSavedRow(c.Info.DbTable, c.RowId);
        if (c.StaffId <= 0)
        {
            MessageBox.Show("Select a Staff first, then attach its source file.", "Source File", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        using var dlg = new OpenFileDialog { Title = "Select source file", Filter = "All files (*.*)|*.*" };
        if (dlg.ShowDialog() != DialogResult.OK) return;
        string path = dlg.FileName;

        string label;
        if (saved && !ServerEnvironment.IsOffline)
        {
            if (!StaffFilesCoordinator.TryUploadAndLinkSingle(c.Info.DbTable, c.RowId, c.StaffId, c.Date, path,
                    StaffFilesCoordinator.SourceManual, null, out string err))
            {
                MessageBox.Show($"Could not attach the file: {err}", "Source File", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var (fileId, name) = StaffFilesCoordinator.GetServerFile(c.Info.DbTable, c.RowId);
            label = "▸ " + (string.IsNullOrWhiteSpace(name) ? $"File #{fileId}" : name);
        }
        else
        {
            if (saved) StaffFilesCoordinator.QueueForSavedRow(c.Info.DbTable, c.RowId, path, StaffFilesCoordinator.SourceManual);
            else StaffFilesCoordinator.QueueForNewRow(c.Info.DbTable, c.StaffId, c.Date, c.TypeKey, path, StaffFilesCoordinator.SourceManual);
            label = StaffFilesCoordinator.PendingLabel;
        }
        WriteLabel(c, label);
    }

    private static void WriteLabel(CellContext c, string label)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic ws;
        try { ws = xlApp.ActiveWorkbook.Worksheets[c.SheetName]; }
        catch { ws = xlApp.ActiveSheet; }
        using (var _ = SheetOperations.Freeze())
        {
            ws.Cells[c.Row, c.Col].Value2 = label;
        }
        try { StaffFilesCoordinator.StyleSourceFileColumn(ws, c.Info.ExcelTable); } catch { }
    }
}
