namespace SKSB_App.StaffManager;

using ExcelDna.Integration;
using SKSB_App.Core.Localization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// STAFF CHILD TABLES [Source File] CELLS -> ATTACH / OPEN / DETACH (double-click)
// =========================================================================
internal static class StaffFileActionOverlay
{
    private static readonly FileActionOverlayHost OverlayHost = new("StaffFiles", TryMatchDoubleClick);

    public static void Register() => OverlayHost.Register();

    public static void Unregister() => OverlayHost.Unregister();

    private sealed record CellContext(StaffFileTableInfo Info, long RowId, long StaffId, DateOnly Date, string TypeKey, int Row, int Col, string SheetName);

    private static Action? TryMatchDoubleClick(dynamic sh, dynamic target)
    {
        if (!TryResolveCell(target, out CellContext ctx)) return null;
        return () =>
        {
            try { HandleClick(ctx); }
            catch (Exception ex) { AppLogger.Warn($"[StaffFiles] Overlay action failed for {ctx.Info.ExcelTable} row {ctx.RowId}: {ex.Message}"); }
        };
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
        string sourceHeader = TableMapper.NormalizeHeader(StaffFilesCoordinator.SourceFileHeader);
        if (!TableMapper.TryResolveDataCell((object)target, name => StaffFilesCoordinator.FindByExcelTable(name) != null,
                h => string.Equals(h, sourceHeader, StringComparison.OrdinalIgnoreCase), out ResolvedTableCell cell))
            return false;

        var info = StaffFilesCoordinator.FindByExcelTable(cell.TableName)!;
        var read = cell.ReadRow();
        long rowId = TableMapper.ConvertValue(read(info.IdHeader), typeof(long)) is long l ? l : 0;
        long staffId = TableMapper.ConvertValue(read("Staff ID"), typeof(long)) is long s ? s : 0;
        DateOnly date = ToDateOnly(read(info.DateHeader));
        string typeKey = info.TypeHeader.Length > 0 ? read(info.TypeHeader)?.ToString() ?? string.Empty : string.Empty;
        ctx = new CellContext(info, rowId, staffId, date, typeKey, cell.Row, cell.Col, cell.SheetName);
        return true;
    }

    // Always on the Excel macro thread.
    private static void HandleClick(CellContext c)
    {
        string sig = StaffFilesCoordinator.BuildSignature(c.Info.DbTable, c.StaffId, c.Date, c.TypeKey);
        FileCellAttachWorkflow.Run(new FileCellAttachOptions
        {
            LogTag = "StaffFiles",
            GetServerFile = () => StaffFilesCoordinator.GetServerFile(c.Info.DbTable, c.RowId),
            HasPending = () => StaffFilesCoordinator.HasPendingFor(c.Info.DbTable, c.RowId, sig),
            IsSavedRow = () => StaffFilesCoordinator.IsSavedRow(c.Info.DbTable, c.RowId),
            HasRowIdentity = () => c.StaffId > 0 || c.RowId > 0,
            PreAttachCheck = () =>
            {
                if (c.StaffId > 0) return true;
                MessageBox.Show(Loc.T("staff.files.selectStaff"), Loc.T("staff.files.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            },
            OpenServerFile = OpenServerFile,
            DetachServerFile = () => ServerSyncCommands.AttachSourceFileToSavedRow(c.Info.DbTable, c.RowId, 0, out _),
            RemovePending = () => StaffFilesCoordinator.RemovePending(c.Info.DbTable, c.RowId, sig),
            LabelAfterRemovePending = () =>
                StaffFilesCoordinator.IsSavedRow(c.Info.DbTable, c.RowId)
                || (c.Info.DbTable == "staff_leaves" && StaffLeave.IsFileExemptLeaveType(c.TypeKey))
                    ? StaffFilesCoordinator.AttachLabel
                    : FileButtonCellStyler.DraftAttachLabel,
            UploadAndLink = path =>
            {
                bool ok = StaffFilesCoordinator.TryUploadAndLinkSingle(c.Info.DbTable, c.RowId, c.StaffId, c.Date, path,
                    StaffFilesCoordinator.SourceManual, null, out string err);
                return (ok, err);
            },
            QueueLocal = path =>
            {
                if (StaffFilesCoordinator.IsSavedRow(c.Info.DbTable, c.RowId))
                    StaffFilesCoordinator.QueueForSavedRow(c.Info.DbTable, c.RowId, path, StaffFilesCoordinator.SourceManual);
                else
                    StaffFilesCoordinator.QueueForNewRow(c.Info.DbTable, c.StaffId, c.Date, c.TypeKey, path, StaffFilesCoordinator.SourceManual);
            },
            WriteLabel = label => WriteLabel(c, label)
        });
    }

    internal static void OpenServerFile(long fileId, string name)
    {
        try
        {
            string safe = FileShellHelper.SafeFileName(name, $"File_{fileId}");
            string dest = Path.Combine(Path.GetTempPath(), "SKSB_StaffFiles", fileId.ToString(), safe);
            Task.Run(() => StaffFileClient.DownloadFileToPathAsync(fileId, dest, makeReadOnly: true)).GetAwaiter().GetResult();
            FileShellHelper.OpenWithShell(dest);
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException ae ? ae.GetBaseException() : ex;
            AppLogger.Warn($"[StaffFiles] Open file {fileId} failed: {root.Message}");
            MessageBox.Show(Loc.T("staff.files.openFailed", root.Message), Loc.T("staff.files.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static void WriteLabel(CellContext c, string label)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic ws;
        try { ws = xlApp.ActiveWorkbook.Worksheets[c.SheetName]; }
        catch { ws = xlApp.ActiveSheet; }
        FileButtonCellStyler.WriteAndStyleCell((object)ws, c.Row, c.Col, label, new Func<string, FileButtonState>(StaffFilesCoordinator.ClassifyCellLabel));
        try { StaffFilesCoordinator.StyleSourceFileColumn(ws, c.Info.ExcelTable); } catch { }
    }
}
