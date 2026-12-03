namespace SKSB_App.ClaimManager;

using System.Diagnostics;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// FLOATING QUICK ACTION BAR (View / Download / Replace / Attach) OVER ClaimsTable[Receipt File]
// =========================================================================
internal static class ClaimFileActionOverlay
{
    // Pinned COM event delegates (registered and unregistered with the same instances).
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

    private static readonly string CacheDir = Path.Combine(Path.GetTempPath(), "SKSB_ReceiptCache");

    /// <summary>The ClaimsTable row the overlay is attached to (captured on selection; plain values only).</summary>
    private sealed record CellContext(string SheetName, int SheetRow, int SheetCol, long ClaimId, string ProjectId,
        long StaffId, string ClaimType, string Description, DateOnly ReceiptDate, decimal Amount, string ReceiptNo, string Display);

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
    // 2. EVENT HANDLERS (COM reads only; actions are queued as macros)
    // =========================================================================
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (_isBusy) return;
            if (!TryResolveReceiptCell(target, out CellContext? ctx) || ctx == null) { Hide(); return; }
            Show(target, ctx);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Overlay selection failed: {ex.Message}");
            Hide();
        }
    }

    private static void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (_isBusy) return;
            bool isReceiptCell = TryResolveReceiptCell(target, out CellContext? resolved);
            if (!isReceiptCell || resolved == null) return;
            CellContext ctx = resolved;
            cancel = true;
            Hide();
            QueueAction(ctx, PrimaryActionFor(ctx));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    /// <summary>True when <paramref name="target"/> is one data-body cell in ClaimsTable's "Receipt File" column.</summary>
    private static bool TryResolveReceiptCell(dynamic target, out CellContext? ctx)
    {
        ctx = null;
        if ((int)target.Cells.Count != 1) return false;

        dynamic lo;
        try { lo = target.ListObject; } catch { return false; }
        if (lo == null) return false;
        if (!string.Equals((string)lo.Name, SheetMapper.MasterTableName, StringComparison.OrdinalIgnoreCase)) return false;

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
        if (!string.Equals(headers[colIdx - 1], TableMapper.NormalizeHeader(ClaimFilesCoordinator.ReceiptHeader), StringComparison.OrdinalIgnoreCase))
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

        long claimId = TableMapper.ConvertValue(V("Claim ID"), typeof(long)) is long l ? l : 0;
        long staffId = TableMapper.ConvertValue(V("Staff ID"), typeof(long)) is long s ? s : 0;
        DateOnly date = TableMapper.ConvertValue(V("Receipt Date"), typeof(DateOnly)) is DateOnly d ? d : DateOnly.FromDateTime(DateTime.Today);
        decimal amount = TableMapper.ConvertValue(V("Amount (Ex-Tax)"), typeof(decimal)) is decimal m ? m : 0m;

        ctx = new CellContext((string)ws.Name, row, col, claimId, RowDelta.NormUpperKey(S("Project ID")), staffId,
            S("Claim Type"), S("Description"), date, amount, S("Receipt / Inv No"), S(ClaimFilesCoordinator.ReceiptHeader));
        return true;
    }

    private static OverlayAction PrimaryActionFor(CellContext ctx)
    {
        if (ClaimFilesCoordinator.GetServerReceipt(ctx.ClaimId).FileId is > 0) return OverlayAction.View;
        bool pending = ClaimFilesCoordinator.HasPendingFor(ctx.ClaimId)
            && (ctx.ClaimId > 0 || ClaimFilesCoordinator.IsPendingLabel(ctx.Display));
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
                        new ActionBarButton("▸ View", Teal, () => QueueAction(ctx, OverlayAction.View), 50f, "Preview receipt"),
                        new ActionBarButton("↓ Download", SlateDark, () => QueueAction(ctx, OverlayAction.Download), 50f, "Download receipt")
                    }
                    : new[]
                    {
                        new ActionBarButton("▸ View", Teal, () => QueueAction(ctx, OverlayAction.View), 36f, "Preview receipt"),
                        new ActionBarButton("↓ Download", SlateDark, () => QueueAction(ctx, OverlayAction.Download), 34f, "Download receipt"),
                        new ActionBarButton("Replace", Slate, () => QueueAction(ctx, OverlayAction.Replace), 30f, "Replace receipt file")
                    };
                minWidthDip = readOnly ? 160 : 220;
                break;
            case OverlayAction.Pending:
                buttons = new[]
                {
                    new ActionBarButton("◷ Pending", Amber, () => QueueAction(ctx, OverlayAction.Pending), 58f),
                    new ActionBarButton("Change", Slate, () => QueueAction(ctx, OverlayAction.Attach), 42f)
                };
                minWidthDip = 175;
                if (readOnly) { Hide(); return; }
                break;
            default:
                if (readOnly) { Hide(); return; }
                buttons = new[] { new ActionBarButton("↑ Attach Receipt", Blue, () => QueueAction(ctx, OverlayAction.Attach), 100f) };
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
                            "This receipt is queued and will be uploaded automatically when you click 'Save to System'.\n\n" +
                            "Use 'Change' to pick a different file.",
                            ClaimFilesCoordinator.PendingLabel, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        break;
                    default:
                        if (AuthContext.IsCurrentWorkbookReadOnly) break;
                        RunAttach(ctx, replace: action == OverlayAction.Replace); break;
                }
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Error($"[ClaimFiles] Receipt action failed for claim {ctx.ClaimId}", root);
                SheetOperations.UnfreezeForModal();
                MessageBox.Show($"The receipt action failed.\n\n{root.Message}", "Claim Receipt", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally { _isBusy = false; }
        });
    }

    private static bool CheckOnline(string what)
    {
        if (!ServerEnvironment.IsOffline) return true;
        SheetOperations.UnfreezeForModal();
        MessageBox.Show($"The file server is unavailable (Offline Mode). {what}", "Claim Receipt", MessageBoxButtons.OK, MessageBoxIcon.Information);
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
        var (fileId, fileName) = ClaimFilesCoordinator.GetServerReceipt(ctx.ClaimId);
        if (fileId is not > 0) return;
        if (!CheckOnline("Receipts can only be viewed while online.")) return;

        string safe = SafeFileName(fileName, "receipt");
        string path = Path.Combine(CacheDir, $"{fileId}_{safe}");

        using (LoadingOverlay.BeginScope("Claim Manager — View Receipt", $"Downloading '{fileName}'…", operationKey: "Claim Manager — Downloading Receipt"))
        {
            Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(fileId.Value, path, makeReadOnly: true)).GetAwaiter().GetResult();
        }
        Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
    }

    private static void RunDownload(CellContext ctx)
    {
        var (fileId, fileName) = ClaimFilesCoordinator.GetServerReceipt(ctx.ClaimId);
        if (fileId is not > 0) return;
        if (!CheckOnline("Receipts can only be downloaded while online.")) return;

        SheetOperations.UnfreezeForModal();
        string dest;
        using (var dlg = new SaveFileDialog
        {
            Title = $"Download Receipt — Claim {ctx.ClaimId}",
            FileName = SafeFileName(fileName, $"receipt_{ctx.ClaimId}"),
            OverwritePrompt = true,
            RestoreDirectory = true
        })
        {
            if (dlg.ShowDialog() != DialogResult.OK) return;
            dest = dlg.FileName;
        }

        using (LoadingOverlay.BeginScope("Claim Manager — Download Receipt", $"Downloading '{Path.GetFileName(dest)}'…",
            operationKey: "Claim Manager — Downloading Receipt"))
        {
            Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(fileId.Value, dest, makeReadOnly: false)).GetAwaiter().GetResult();
        }
        SheetOperations.ShowStatusConfirmation($"Downloaded '{Path.GetFileName(dest)}'.");
    }

    private static void RunAttach(CellContext ctx, bool replace)
    {
        SheetOperations.UnfreezeForModal();
        string file;
        using (var dlg = new OpenFileDialog
        {
            Title = replace ? $"Replace Receipt — Claim {ctx.ClaimId}" : "Attach Receipt",
            Filter = ClaimFilesCoordinator.ReceiptFileFilter,
            Multiselect = false,
            CheckFileExists = true,
            RestoreDirectory = true
        })
        {
            if (dlg.ShowDialog() != DialogResult.OK) return;
            file = dlg.FileName;
        }

        // Saved claim + online: upload now and link it.
        if (ctx.ClaimId > 0 && !ServerEnvironment.IsOffline)
        {
            long? existing = replace ? ClaimFilesCoordinator.GetServerReceipt(ctx.ClaimId).FileId : null;
            bool ok;
            string error;
            using (LoadingOverlay.BeginScope("Claim Manager — Upload Receipt", $"Uploading '{Path.GetFileName(file)}'…",
                       operationKey: "Claim Manager — Uploading Receipt"))
            {
                ok = ClaimFilesCoordinator.TryUploadAndLink(ctx.ClaimId, ctx.ProjectId, ctx.Description, ctx.ReceiptDate,
                    file, ClaimFilesCoordinator.SourceManual, existing, out error);
            }
            if (!ok)
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show($"The receipt could not be attached: {error}", "Claim Receipt", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            WriteReceiptCell(ctx, "▸ " + ClaimFilesCoordinator.GetServerReceipt(ctx.ClaimId).FileName);
            SheetOperations.ShowStatusConfirmation($"Receipt attached to claim {ctx.ClaimId}.");
            return;
        }

        // New row, or offline: queue for the next 'Save to System'.
        if (ctx.ClaimId > 0)
        {
            ClaimFilesCoordinator.QueueForSavedClaim(ctx.ClaimId, file, ClaimFilesCoordinator.SourceManual);
        }
        else
        {
            var probe = new SKSB_App.Core.Types.ClaimRecord
            {
                ReceiptDate = ctx.ReceiptDate,
                ProjectId = ctx.ProjectId,
                StaffId = ctx.StaffId,
                ClaimType = ctx.ClaimType,
                Amount = ctx.Amount,
                ReceiptNo = ctx.ReceiptNo
            };
            ClaimFilesCoordinator.QueueForNewClaim(probe, file, ClaimFilesCoordinator.SourceManual);
        }
        WriteReceiptCell(ctx, ClaimFilesCoordinator.PendingLabel);
        SheetOperations.ShowStatusConfirmation("Receipt queued; it will be uploaded when you click 'Save to System'.");
    }

    /// <summary>Single-cell write + button styling of the "Receipt File" label (macro thread, frozen, no Select/Activate).</summary>
    private static void WriteReceiptCell(CellContext ctx, string text)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic ws = xlApp.ActiveWorkbook.Worksheets[ctx.SheetName];
            using var _ = SheetOperations.Freeze();
            dynamic cell = ws.Cells[ctx.SheetRow, ctx.SheetCol];
            cell.Value2 = text;
            FileButtonCellStyler.StyleSingleCell(cell, ClaimFilesCoordinator.ClassifyCellLabel(text));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Receipt cell update failed: {ex.Message}");
        }
    }
}
