namespace SKSB_App.InventoryManager;

using SKSB_App.Core.Localization;
using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// INVENTORY [Photo] CELLS -> LIST / OPEN / ATTACH / DELETE (double-click)
// =========================================================================
internal static class InventoryFileActionOverlay
{
    private const string PhotoHeader = "Photo";
    private static string Caption => Loc.T("inventory.files.title");

    private static readonly FileActionOverlayHost OverlayHost = new("InventoryFiles", TryMatchDoubleClick)
    {
        WorkbookGuard = sh => SheetOperations.IsModuleWorkbook((object)sh.Parent, Events.InventorySyncDescriptor)
    };

    public static void Register() => OverlayHost.Register();

    public static void Unregister() => OverlayHost.Unregister();

    private sealed record CellContext(string EntityType, string EntityId, string Category, string KeyLabel, int Row, int Col, string SheetName, Func<string, object?> ReadRow);

    private static (string EntityType, string KeyHeader, string Category, bool NumericKey)? Route(string table) => table switch
    {
        SheetMapper.MasterTableName => (InventoryFileEntityType.Item, "Item Code", InventoryFileCategory.Photo, false),
        SheetMapper.ToolsTableName => (InventoryFileEntityType.Tool, "Asset Code", InventoryFileCategory.Photo, false),
        SheetMapper.CheckInsTableName => (InventoryFileEntityType.Tx, "Check In ID", InventoryFileCategory.CheckIn, true),
        SheetMapper.CheckOutsTableName => (InventoryFileEntityType.Tx, "Check Out ID", InventoryFileCategory.CheckOut, true),
        _ => null
    };

    private static Action? TryMatchDoubleClick(dynamic sh, dynamic target)
    {
        string photoKey = TableMapper.NormalizeHeader(PhotoHeader);
        if (!TableMapper.TryResolveDataCell((object)target, name => Route(name) != null,
                h => string.Equals(h, photoKey, StringComparison.OrdinalIgnoreCase), out ResolvedTableCell cell))
            return null;

        var route = Route(cell.TableName)!.Value;
        object? raw = cell.ReadRow()(route.KeyHeader);
        string id;
        if (route.NumericKey)
            id = TableMapper.ConvertValue(raw, typeof(long)) is long l && l > 0 ? l.ToString(CultureInfo.InvariantCulture) : string.Empty;
        else
            id = (raw?.ToString() ?? string.Empty).Trim().ToUpperInvariant();

        var ctx = new CellContext(route.EntityType, id, route.Category, route.KeyHeader, cell.Row, cell.Col, cell.SheetName, cell.ReadRow());
        return () =>
        {
            try { HandleClick(ctx); }
            catch (Exception ex) { AppLogger.Warn($"[InventoryFiles] Overlay action failed for {ctx.EntityType} '{ctx.EntityId}': {ex.Message}"); }
        };
    }

    // Always on the Excel macro thread.
    private static void HandleClick(CellContext c)
    {
        if (string.IsNullOrWhiteSpace(c.EntityId))
        {
            MessageBox.Show(Loc.T("inventory.files.enterKeyFirst", c.KeyLabel), Caption, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        while (true)
        {
            List<InventoryFileRecord> files;
            try { files = Task.Run(() => InventoryFileClient.ListFilesAsync(c.EntityType, c.EntityId)).GetAwaiter().GetResult(); }
            catch (Exception ex) { ShowError(Loc.T("inventory.files.err.load"), ex); return; }

            if (files.Count == 0)
            {
                WriteLabel(c, Summarize(files));
                if (AuthContext.IsCurrentWorkbookReadOnly) return;
                if (!AttachNew(c)) return;
                continue; // refresh -> picker
            }

            WriteLabel(c, Summarize(files));
            var (action, selected) = ShowPicker(c, files);
            switch (action)
            {
                case PickerAction.Open when selected != null: OpenFile(selected); return;
                case PickerAction.Attach: AttachNew(c); break;
                case PickerAction.Analyze when selected != null:
                    InventoryPhotoEvaluator.AnalyzeFile(c.EntityType, c.EntityId, c.SheetName, c.Row, selected, c.ReadRow);
                    break;
                case PickerAction.Delete when selected != null: DeleteFile(selected); break;
                default: return;
            }
        }
    }

    private static string Summarize(List<InventoryFileRecord> files)
    {
        if (files.Count == 0) return string.Empty;
        string first = files[0].ResolveName($"File_{files[0].FileId}");
        return files.Count == 1 ? first : $"{files.Count} files ({first}, ...)";
    }

    private static bool AttachNew(CellContext c)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly)
        {
            MessageBox.Show(Loc.T("inventory.files.readOnlyAttach"), Caption, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return false;
        }
        using var dlg = new OpenFileDialog
        {
            Title = Loc.T("inventory.files.attachTitle", c.EntityId),
            Filter = Loc.T("inventory.files.filter.images") + "|*.jpg;*.jpeg;*.png;*.webp;*.pdf|" + Loc.T("inventory.files.filter.all") + "|*.*",
            CheckFileExists = true
        };
        if (dlg.ShowDialog() != DialogResult.OK) return false;
        try
        {
            string path = dlg.FileName;
            Task.Run(() => InventoryFileClient.UploadFileAsync(c.EntityType, c.EntityId, c.Category, path)).GetAwaiter().GetResult();
            var files = Task.Run(() => InventoryFileClient.ListFilesAsync(c.EntityType, c.EntityId)).GetAwaiter().GetResult();
            WriteLabel(c, Summarize(files));
            return true;
        }
        catch (Exception ex) { ShowError(Loc.T("inventory.files.err.upload"), ex); return false; }
    }

    private static void DeleteFile(InventoryFileRecord f)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly)
        {
            MessageBox.Show(Loc.T("inventory.files.readOnlyDelete"), Caption, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        string name = f.ResolveName($"File_{f.FileId}");
        if (MessageBox.Show(Loc.T("inventory.files.deleteConfirm", name), Caption, MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
        try { Task.Run(() => InventoryFileClient.DeleteFileAsync(f.FileId)).GetAwaiter().GetResult(); }
        catch (Exception ex) { ShowError(Loc.T("inventory.files.err.delete"), ex); }
    }

    private static void OpenFile(InventoryFileRecord f)
    {
        try
        {
            string name = f.ResolveName($"File_{f.FileId}");
            string safe = FileShellHelper.SafeFileName(name, $"File_{f.FileId}");
            string dest = Path.Combine(Path.GetTempPath(), "SKSB_InventoryFiles", f.FileId.ToString(CultureInfo.InvariantCulture), safe);
            Task.Run(() => InventoryFileClient.DownloadFileToPathAsync(f.FileId, dest, makeReadOnly: true)).GetAwaiter().GetResult();
            FileShellHelper.OpenWithShell(dest);
        }
        catch (Exception ex) { ShowError(Loc.T("inventory.files.err.open"), ex); }
    }

    private static void ShowError(string what, Exception ex)
    {
        var root = ex is AggregateException ae ? ae.GetBaseException() : ex;
        AppLogger.Warn($"[InventoryFiles] {what}: {root.Message}");
        MessageBox.Show($"{what}: {root.Message}", Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    // Updates the clicked cell's text without triggering dirty tracking.
    private static void WriteLabel(CellContext c, string label)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        bool prev = true;
        try { prev = (bool)xlApp.EnableEvents; } catch { }
        try
        {
            xlApp.EnableEvents = false;
            dynamic ws;
            try { ws = xlApp.ActiveWorkbook.Worksheets[c.SheetName]; }
            catch { ws = xlApp.ActiveSheet; }
            ws.Cells[c.Row, c.Col].Value2 = label;
        }
        catch (Exception ex) { AppLogger.Warn($"[InventoryFiles] Write cell failed: {ex.Message}"); }
        finally { try { xlApp.EnableEvents = prev; } catch { } }
    }

    // =========================================================================
    // PICKER DIALOG
    // =========================================================================
    private enum PickerAction { Close, Open, Attach, Analyze, Delete }

    private static (PickerAction, InventoryFileRecord?) ShowPicker(CellContext c, List<InventoryFileRecord> files)
    {
        PickerAction result = PickerAction.Close;
        using var form = new Form
        {
            Text = $"{c.EntityType.ToUpperInvariant()} {c.EntityId} - {InventoryFileCategory.GetDisplayLabel(c.Category)}",
            StartPosition = FormStartPosition.CenterScreen, FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false, MinimizeBox = false, ClientSize = new Size(590, 270), ShowInTaskbar = false
        };
        var list = new ListBox { Left = 10, Top = 10, Width = 570, Height = 210, IntegralHeight = false };
        foreach (var f in files)
            list.Items.Add($"{f.ResolveName($"File_{f.FileId}")}  ({f.Category}, {InventoryFileRecord.FormatFileSize(f.FileSize)}, {f.UploadedAt:yyyy-MM-dd})");
        list.SelectedIndex = 0;

        Button Make(string text, int left, PickerAction a, bool closes = true)
        {
            var b = new Button { Text = text, Left = left, Top = 230, Width = 105, Height = 28 };
            b.Click += (_, _) => { result = a; form.DialogResult = DialogResult.OK; form.Close(); };
            return b;
        }
        var close = new Button { Text = Loc.T("inventory.files.btn.close"), Left = 475, Top = 230, Width = 105, Height = 28, DialogResult = DialogResult.Cancel };
        form.Controls.AddRange(new Control[] { list, Make(Loc.T("inventory.files.btn.open"), 10, PickerAction.Open), Make(Loc.T("inventory.files.btn.attach"), 125, PickerAction.Attach),
            Make(Loc.T("inventory.files.btn.analyze"), 240, PickerAction.Analyze), Make(Loc.T("inventory.files.btn.delete"), 355, PickerAction.Delete), close });
        form.AcceptButton = null; form.CancelButton = close;
        list.DoubleClick += (_, _) => { result = PickerAction.Open; form.DialogResult = DialogResult.OK; form.Close(); };

        if (form.ShowDialog() != DialogResult.OK) return (PickerAction.Close, null);
        int idx = list.SelectedIndex;
        return (result, idx >= 0 && idx < files.Count ? files[idx] : null);
    }
}
