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
using SKSB_App.Core.Types;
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
        long StaffId, string ClaimType, string Description, DateOnly ReceiptDate, decimal Amount, string ReceiptNo, string Display, string GlCode = "");

    private enum OverlayAction { View, Download, Manage, Add, Attach }

    /// <summary>Plain-value ClaimRecord probe of the row (signature fields + project/description for uploads).</summary>
    private static SKSB_App.Core.Types.ClaimRecord ProbeOf(CellContext ctx) => new()
    {
        ClaimId = ctx.ClaimId,
        ReceiptDate = ctx.ReceiptDate,
        ProjectId = ctx.ProjectId,
        StaffId = ctx.StaffId,
        ClaimType = ctx.ClaimType,
        ResolvedGlCode = ctx.GlCode,
        Description = ctx.Description,
        Amount = ctx.Amount,
        ReceiptNo = ctx.ReceiptNo
    };

    private static (int Server, int Pending) CountsOf(CellContext ctx)
    {
        int s = ctx.ClaimId > 0 ? ClaimFilesCoordinator.GetServerFiles(ctx.ClaimId).Count : 0;
        int p = ClaimFilesCoordinator.GetPendingFor(ctx.ClaimId, ctx.ClaimId > 0 ? null : ClaimFilesCoordinator.SignatureOf(ProbeOf(ctx))).Count;
        return (s, p);
    }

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

    /// <summary>True when <paramref name="target"/> is one data-body cell in ClaimsOutTable / ClaimsInTable's "Receipt File" column.</summary>
    private static bool TryResolveReceiptCell(dynamic target, out CellContext? ctx)
    {
        ctx = null;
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
        string S(string header) => SheetMapperHelper.CleanString(V(header));

        long claimId = TableMapper.ConvertValue(V("Claim ID"), typeof(long)) is long l ? l : 0;
        long staffId = TableMapper.ConvertValue(V("Staff ID"), typeof(long)) is long s ? s : 0;
        DateOnly date = TableMapper.ConvertValue(V("Receipt Date"), typeof(DateOnly)) is DateOnly d ? d : DateOnly.FromDateTime(DateTime.Today);
        decimal amount = TableMapper.ConvertValue(V("Amount (Ex-Tax)"), typeof(decimal)) is decimal m ? m : 0m;

        ctx = new CellContext((string)ws.Name, row, col, claimId, RowDelta.NormUpperKey(S("Project ID")), staffId,
            S("Claim Type"), S("Description"), date, amount, S("Receipt / Inv No"), SheetMapperHelper.CleanString(vals[1, colIdx]), S("GL Code"));
        return true;
    }

    private static OverlayAction PrimaryActionFor(CellContext ctx)
    {
        var (s, p) = CountsOf(ctx);
        if (s == 1 && p == 0) return OverlayAction.View;
        if (s >= 2 || p > 0) return OverlayAction.Manage;
        return OverlayAction.Attach;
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
                        new ActionBarButton("▸ View", Teal, () => QueueAction(ctx, OverlayAction.View), 50f, "Preview file"),
                        new ActionBarButton("↓ Download", SlateDark, () => QueueAction(ctx, OverlayAction.Download), 50f, "Download file")
                    }
                    : new[]
                    {
                        new ActionBarButton("▸ View", Teal, () => QueueAction(ctx, OverlayAction.View), 34f, "Preview file"),
                        new ActionBarButton("+ Add", Blue, () => QueueAction(ctx, OverlayAction.Add), 28f, "Attach more files"),
                        new ActionBarButton("Manage", Slate, () => QueueAction(ctx, OverlayAction.Manage), 38f, "Manage claim files")
                    };
                minWidthDip = readOnly ? 160 : 200;
                break;
            case OverlayAction.Manage:
            {
                var (s, p) = CountsOf(ctx);
                if (readOnly)
                {
                    if (s == 0) { Hide(); return; }
                    buttons = new[] { new ActionBarButton($"▸ View Files ({s})", Teal, () => QueueAction(ctx, OverlayAction.Manage), 100f, "View claim files") };
                    minWidthDip = 130;
                }
                else
                {
                    buttons = new[]
                    {
                        new ActionBarButton($"▸ Manage Files ({s + p})", Teal, () => QueueAction(ctx, OverlayAction.Manage), 72f, "Manage claim files"),
                        new ActionBarButton("+ Add", Blue, () => QueueAction(ctx, OverlayAction.Add), 28f, "Attach more files")
                    };
                    minWidthDip = 190;
                }
                break;
            }
            default:
                if (readOnly) { Hide(); return; }
                buttons = new[] { new ActionBarButton("↑ Attach Files", Blue, () => QueueAction(ctx, OverlayAction.Attach), 100f) };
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
                    case OverlayAction.Manage: RunManage(ctx); break;
                    case OverlayAction.Add:
                        if (AuthContext.IsCurrentWorkbookReadOnly) break;
                        RunAttach(ctx, promptIfEmptyRow: false); break;
                    default:
                        if (AuthContext.IsCurrentWorkbookReadOnly) break;
                        RunAttach(ctx, promptIfEmptyRow: true); break;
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

    /// <summary>Opens the multi-file dialog, then refreshes the cell label/style.</summary>
    private static void RunManage(CellContext ctx)
    {
        SheetOperations.UnfreezeForModal();
        using (var dlg = new ClaimFilesDialog(ProbeOf(ctx)))
            dlg.ShowDialog();
        RefreshCell(ctx);
    }

    private static void RunAttach(CellContext ctx, bool promptIfEmptyRow)
    {
        SheetOperations.UnfreezeForModal();

        bool blankRow = ctx.ClaimId <= 0 && ctx.StaffId <= 0 && ctx.Amount == 0m && string.IsNullOrWhiteSpace(ctx.Description);
        if (promptIfEmptyRow && blankRow)
        {
            var answer = MessageBox.Show(
                "This row is empty. Would you like to use 'Import Claim Files' (AI) to auto-fill it from your receipt/invoice?\n\n" +
                "• Yes — Open Import Claim Files (AI)\n• No — Attach file(s) manually to this row",
                "Claim Files", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Cancel) return;
            if (answer == DialogResult.Yes)
            {
                ClaimReceiptImporter.RunInteractive();
                return;
            }
        }

        string[] files = ClaimFilesDialog.PickFiles(ctx.ClaimId > 0 ? $"Attach Claim Files — Claim {ctx.ClaimId}" : "Attach Claim Files", null);
        if (files.Length == 0) return;

        // Saved claim + online: confirm, upload now and link.
        if (ctx.ClaimId > 0 && !ServerEnvironment.IsOffline)
        {
            if (!ClaimFilesDialog.ConfirmSavedClaimAttach(null, ctx.ClaimId, files)) return;
            bool ok;
            string error;
            using (LoadingOverlay.BeginScope("Claim Manager — Upload Claim Files", $"Uploading {files.Length} file(s)…",
                       operationKey: "Claim Manager — Uploading Claim Files"))
            {
                ok = ClaimFilesCoordinator.TryUploadAndLinkMany(ctx.ClaimId, ctx.ProjectId, ctx.Description, ctx.ReceiptDate,
                    files.Select(f => (f, ClaimDocTypes.Receipt)), ClaimFilesCoordinator.SourceManual, out error);
            }
            RefreshCell(ctx);
            if (!ok)
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show($"Some files could not be attached: {error}", "Claim Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            SheetOperations.ShowStatusConfirmation($"{files.Length} file(s) attached to claim {ctx.ClaimId}.");
            return;
        }

        // New row, or offline: queue for the next 'Save to System'.
        var probe = ProbeOf(ctx);
        foreach (var f in files)
        {
            if (ctx.ClaimId > 0) ClaimFilesCoordinator.QueueForSavedClaim(ctx.ClaimId, f, ClaimFilesCoordinator.SourceManual);
            else ClaimFilesCoordinator.QueueForNewClaim(probe, f, ClaimFilesCoordinator.SourceManual);
        }
        RefreshCell(ctx);
        SheetOperations.ShowStatusConfirmation("Files queued; they will be uploaded when you click 'Save to System'.");
    }

    /// <summary>Recomputes the "Claim Files" cell label from the coordinator state and restyles the button.</summary>
    private static void RefreshCell(CellContext ctx)
    {
        var probe = ProbeOf(ctx);
        probe.ReceiptFileDisplay = ctx.Display;
        ClaimFilesCoordinator.RestoreServerFields(probe);
        WriteReceiptCell(ctx, ClaimFilesCoordinator.DisplayFor(probe));
    }

    /// <summary>Single-cell write + button styling of the "Claim Files" label (macro thread, frozen, no Select/Activate).</summary>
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
