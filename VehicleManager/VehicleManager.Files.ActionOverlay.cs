namespace SKSB_App.VehicleManager;

using System.Diagnostics;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// FLOATING QUICK ACTION BAR (View / Download / Replace / Attach) OVER OdometersTable[Source File]
// =========================================================================
internal static class OdometerFileActionOverlay
{
    private delegate void SheetSelectionChangeDelegate(dynamic sh, dynamic target);
    private delegate void SheetBeforeDoubleClickDelegate(dynamic sh, dynamic target, ref bool cancel);
    private delegate void WindowDeactivateDelegate(dynamic wb, dynamic wn);
    private delegate void SheetDeactivateDelegate(dynamic sh);
    private static SheetSelectionChangeDelegate? _selectionHandler;
    private static SheetBeforeDoubleClickDelegate? _doubleClickHandler;
    private static WindowDeactivateDelegate? _windowDeactivateHandler;
    private static SheetDeactivateDelegate? _sheetDeactivateHandler;
    private static bool _isHooked;

    private static FileActionBarOverlay? _bar;
    private static bool _isBusy;

    private static readonly Color Blue = Color.FromArgb(0x25, 0x63, 0xEB);
    private static readonly Color Teal = Color.FromArgb(0x0F, 0x76, 0x6E);
    private static readonly Color Amber = Color.FromArgb(0xB4, 0x53, 0x09);
    private static readonly Color Slate = Color.FromArgb(0x47, 0x55, 0x69);
    private static readonly Color SlateDark = Color.FromArgb(0x33, 0x41, 0x55);

    private static readonly string CacheDir = Path.Combine(Path.GetTempPath(), "SKSB_VehicleFileCache");

    private sealed record CellContext(string SheetName, int SheetRow, int SheetCol, long OdometerId, string VehiclePlate,
        DateOnly Date, string Time, string ReceiptNumber, decimal Amount, decimal FuelAmount, decimal PriceAtFueling,
        string FuelCardNumber, string Display, string Signature);

    private enum OverlayAction { View, Download, Replace, Attach, Pending }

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
            _windowDeactivateHandler = new WindowDeactivateDelegate((wb, wn) => Hide());
            _sheetDeactivateHandler = new SheetDeactivateDelegate(sh => Hide());
            xlApp.SheetSelectionChange += _selectionHandler;
            xlApp.SheetBeforeDoubleClick += _doubleClickHandler;
            xlApp.WindowDeactivate += _windowDeactivateHandler;
            xlApp.SheetDeactivate += _sheetDeactivateHandler;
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
                try { xlApp.WindowDeactivate -= _windowDeactivateHandler; } catch { }
                try { xlApp.SheetDeactivate -= _sheetDeactivateHandler; } catch { }
            }
        }
        catch { }
        _isHooked = false;
        _selectionHandler = null;
        _doubleClickHandler = null;
        _windowDeactivateHandler = null;
        _sheetDeactivateHandler = null;

        try { _bar?.Dispose(); } catch { }
        _bar = null;
    }

    // =========================================================================
    // 2. EVENT HANDLERS
    // =========================================================================
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (_isBusy) return;
            if (!TryResolveCell(target, out CellContext? ctx) || ctx == null) { Hide(); return; }
            Show(target, ctx);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[OdometerFiles] Overlay selection failed: {ex.Message}");
            Hide();
        }
    }

    private static void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (_isBusy) return;
            bool isCell = TryResolveCell(target, out CellContext? resolved);
            if (!isCell || resolved == null) return;
            CellContext ctx = resolved;
            cancel = true;
            Hide();
            QueueAction(ctx, PrimaryActionFor(ctx));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[OdometerFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    private static bool TryResolveCell(dynamic target, out CellContext? ctx)
    {
        ctx = null;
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
        string S(string header) => SheetMapperHelper.CleanString(V(header));

        long odoId = TableMapper.ConvertValue(V("Fuel Transaction ID"), typeof(long)) is long l ? l : 0;
        DateOnly date = TableMapper.ConvertValue(V("Date"), typeof(DateOnly)) is DateOnly d ? d : DateOnly.FromDateTime(DateTime.Today);
        decimal Dec(string h) => TableMapper.ConvertValue(V(h), typeof(decimal)) is decimal m ? m : 0m;

        string plate = S("Vehicle Plate");
        var probe = new OdometerLog
        {
            Date = date,
            Time = S("Time"),
            ReceiptNumber = S("Receipt Number"),
            Amount = Dec("Transaction Amount"),
            FuelAmount = Dec("Fuel Amount"),
            PriceAtFueling = Dec("Price at Fueling"),
            FuelCardNumber = S("Fuel Card Number"),
            VehiclePlate = plate
        };

        ctx = new CellContext((string)ws.Name, row, col, odoId, plate, date, probe.Time, probe.ReceiptNumber, probe.Amount,
            probe.FuelAmount, probe.PriceAtFueling, probe.FuelCardNumber, S(OdometerFilesCoordinator.SourceFileHeader),
            OdometerFilesCoordinator.SignatureOf(probe));
        return true;
    }

    private static OverlayAction PrimaryActionFor(CellContext ctx)
    {
        if (OdometerFilesCoordinator.GetServerFile(ctx.OdometerId).FileId is > 0) return OverlayAction.View;
        bool pending = OdometerFilesCoordinator.HasPendingFor(ctx.OdometerId, ctx.Signature)
            && (OdometerFilesCoordinator.IsSavedOdometer(ctx.OdometerId) || OdometerFilesCoordinator.IsPendingLabel(ctx.Display));
        return pending ? OverlayAction.Pending : OverlayAction.Attach;
    }

    // =========================================================================
    // 3. QUICK ACTION BAR
    // =========================================================================
    private static void Hide() => _bar?.Hide();

    private static void Show(dynamic target, CellContext ctx)
    {
        _bar ??= new FileActionBarOverlay();
        ActionBarButton[] buttons;
        int minWidthDip;
        bool readOnly = AuthContext.IsCurrentWorkbookReadOnly;

        switch (PrimaryActionFor(ctx))
        {
            case OverlayAction.View:
                buttons = readOnly
                    ? new[]
                    {
                        new ActionBarButton("▸ View", Teal, () => QueueAction(ctx, OverlayAction.View), 50f, "Preview source file"),
                        new ActionBarButton("↓ Download", SlateDark, () => QueueAction(ctx, OverlayAction.Download), 50f, "Download source file")
                    }
                    : new[]
                    {
                        new ActionBarButton("▸ View", Teal, () => QueueAction(ctx, OverlayAction.View), 36f, "Preview source file"),
                        new ActionBarButton("↓ Download", SlateDark, () => QueueAction(ctx, OverlayAction.Download), 34f, "Download source file"),
                        new ActionBarButton("Replace", Slate, () => QueueAction(ctx, OverlayAction.Replace), 30f, "Replace source file")
                    };
                minWidthDip = readOnly ? 160 : 220;
                break;
            case OverlayAction.Pending:
                if (readOnly) { Hide(); return; }
                buttons = new[]
                {
                    new ActionBarButton("◷ Pending", Amber, () => QueueAction(ctx, OverlayAction.Pending), 58f),
                    new ActionBarButton("Change", Slate, () => QueueAction(ctx, OverlayAction.Attach), 42f)
                };
                minWidthDip = 175;
                break;
            default:
                if (readOnly) { Hide(); return; }
                buttons = new[] { new ActionBarButton("↑ Attach File", Blue, () => QueueAction(ctx, OverlayAction.Attach), 100f) };
                minWidthDip = 115;
                break;
        }
        _bar.Show(target, buttons, minWidthDip);
    }

    // =========================================================================
    // 4. ACTIONS (always on the Excel macro thread)
    // =========================================================================
    private static void QueueAction(CellContext ctx, OverlayAction action)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            if (_isBusy) return;
            _isBusy = true;
            try
            {
                switch (action)
                {
                    case OverlayAction.View: RunView(ctx); break;
                    case OverlayAction.Download: RunDownload(ctx); break;
                    case OverlayAction.Pending:
                        SheetOperations.UnfreezeForModal();
                        MessageBox.Show(
                            "This source file is queued and will be uploaded automatically when you click 'Save to System'.\n\n" +
                            "Use 'Change' to pick a different file.",
                            OdometerFilesCoordinator.PendingLabel, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        break;
                    default:
                        if (AuthContext.IsCurrentWorkbookReadOnly) break;
                        RunAttach(ctx, replace: action == OverlayAction.Replace); break;
                }
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Error($"[OdometerFiles] Source file action failed for fuel row {ctx.OdometerId}", root);
                SheetOperations.UnfreezeForModal();
                MessageBox.Show($"The source file action failed.\n\n{root.Message}", "Fuel Source File", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally { _isBusy = false; }
        });
    }

    private static bool CheckOnline(string what)
    {
        if (!ServerEnvironment.IsOffline) return true;
        SheetOperations.UnfreezeForModal();
        MessageBox.Show($"The file server is unavailable (Offline Mode). {what}", "Fuel Source File", MessageBoxButtons.OK, MessageBoxIcon.Information);
        return false;
    }

    private static string SafeFileName(string? name, string fallback)
    {
        string raw = string.IsNullOrWhiteSpace(name) ? fallback : name;
        var invalid = Path.GetInvalidFileNameChars();
        return string.Concat(raw.Select(ch => invalid.Contains(ch) ? '_' : ch));
    }

    private static void RunView(CellContext ctx)
    {
        var (fileId, fileName) = OdometerFilesCoordinator.GetServerFile(ctx.OdometerId);
        if (fileId is not > 0) return;
        if (!CheckOnline("Source files can only be viewed while online.")) return;

        string path = Path.Combine(CacheDir, $"{fileId}_{SafeFileName(fileName, "source_file")}");
        using (LoadingOverlay.BeginScope("Vehicle Manager — View Source File", $"Downloading '{fileName}'…", operationKey: "Vehicle Manager — Downloading Source File"))
        {
            Task.Run(() => VehicleFileClient.DownloadFileToPathAsync(fileId.Value, path, makeReadOnly: true)).GetAwaiter().GetResult();
        }
        Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
    }

    private static void RunDownload(CellContext ctx)
    {
        var (fileId, fileName) = OdometerFilesCoordinator.GetServerFile(ctx.OdometerId);
        if (fileId is not > 0) return;
        if (!CheckOnline("Source files can only be downloaded while online.")) return;

        SheetOperations.UnfreezeForModal();
        string dest;
        using (var dlg = new SaveFileDialog
        {
            Title = $"Download Source File — Fuel Row {ctx.OdometerId}",
            FileName = SafeFileName(fileName, $"fuel_source_{ctx.OdometerId}"),
            OverwritePrompt = true,
            RestoreDirectory = true
        })
        {
            if (dlg.ShowDialog() != DialogResult.OK) return;
            dest = dlg.FileName;
        }

        using (LoadingOverlay.BeginScope("Vehicle Manager — Download Source File", $"Downloading '{Path.GetFileName(dest)}'…",
            operationKey: "Vehicle Manager — Downloading Source File"))
        {
            Task.Run(() => VehicleFileClient.DownloadFileToPathAsync(fileId.Value, dest, makeReadOnly: false)).GetAwaiter().GetResult();
        }
        SheetOperations.ShowStatusConfirmation($"Downloaded '{Path.GetFileName(dest)}'.");
    }

    private static void RunAttach(CellContext ctx, bool replace)
    {
        SheetOperations.UnfreezeForModal();
        string file;
        using (var dlg = new OpenFileDialog
        {
            Title = replace ? $"Replace Source File — Fuel Row {ctx.OdometerId}" : "Attach Source File",
            Filter = OdometerFilesCoordinator.SourceFileFilter,
            Multiselect = false,
            CheckFileExists = true,
            RestoreDirectory = true
        })
        {
            if (dlg.ShowDialog() != DialogResult.OK) return;
            file = dlg.FileName;
        }

        bool saved = OdometerFilesCoordinator.IsSavedOdometer(ctx.OdometerId);

        if (saved && !ServerEnvironment.IsOffline)
        {
            long? existing = replace ? OdometerFilesCoordinator.GetServerFile(ctx.OdometerId).FileId : null;
            bool ok;
            string error;
            using (LoadingOverlay.BeginScope("Vehicle Manager — Upload Source File", $"Uploading '{Path.GetFileName(file)}'…",
                       operationKey: "Vehicle Manager — Uploading Source File"))
            {
                ok = OdometerFilesCoordinator.TryUploadAndLinkSingle(ctx.OdometerId, ctx.VehiclePlate, ctx.Date,
                    file, OdometerFilesCoordinator.SourceManual, existing, out error);
            }
            if (!ok)
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show($"The source file could not be attached: {error}", "Fuel Source File", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            WriteFileCell(ctx, "▸ " + OdometerFilesCoordinator.GetServerFile(ctx.OdometerId).FileName);
            SheetOperations.ShowStatusConfirmation($"Source file attached to fuel row {ctx.OdometerId}.");
            return;
        }

        if (saved)
        {
            OdometerFilesCoordinator.QueueForSavedOdometer(ctx.OdometerId, file, OdometerFilesCoordinator.SourceManual);
        }
        else
        {
            var probe = new OdometerLog
            {
                Date = ctx.Date,
                Time = ctx.Time,
                ReceiptNumber = ctx.ReceiptNumber,
                Amount = ctx.Amount,
                FuelAmount = ctx.FuelAmount,
                PriceAtFueling = ctx.PriceAtFueling,
                FuelCardNumber = ctx.FuelCardNumber,
                VehiclePlate = ctx.VehiclePlate
            };
            OdometerFilesCoordinator.QueueForNewOdometer(probe, file, OdometerFilesCoordinator.SourceManual);
        }
        WriteFileCell(ctx, OdometerFilesCoordinator.PendingLabel);
        SheetOperations.ShowStatusConfirmation("Source file queued; it will be uploaded when you click 'Save to System'.");
    }

    /// <summary>Single-cell write + button styling (macro thread, frozen, no Select/Activate).</summary>
    private static void WriteFileCell(CellContext ctx, string text)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic ws = xlApp.ActiveWorkbook.Worksheets[ctx.SheetName];
            using var _ = SheetOperations.Freeze();
            dynamic cell = ws.Cells[ctx.SheetRow, ctx.SheetCol];
            cell.Value2 = text;
            FileButtonCellStyler.StyleSingleCell(cell, OdometerFilesCoordinator.ClassifyCellLabel(text));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[OdometerFiles] Source file cell update failed: {ex.Message}");
        }
    }
}
