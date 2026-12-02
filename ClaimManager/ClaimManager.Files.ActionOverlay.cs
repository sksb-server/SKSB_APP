namespace SKSB_App.ClaimManager;

using System.Diagnostics;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// FLOATING "View Receipt" / "Replace" / "Attach Receipt" BUTTONS OVER ClaimsTable[Receipt File]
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

    private static OverlayForm? _host;
    private static Button? _primary;
    private static Button? _secondary;
    private static System.Windows.Forms.Timer? _timer;
    private static bool _isVisible;
    private static bool _isBusy;

    private static readonly Color Blue = Color.FromArgb(0x25, 0x63, 0xEB);
    private static readonly Color Teal = Color.FromArgb(0x0F, 0x76, 0x6E);
    private static readonly Color Amber = Color.FromArgb(0xB4, 0x53, 0x09);
    private static readonly Color Slate = Color.FromArgb(0x47, 0x55, 0x69);

    private static readonly string CacheDir = Path.Combine(Path.GetTempPath(), "SKSB_ReceiptCache");

    /// <summary>The ClaimsTable row the overlay is attached to (captured on selection; plain values only).</summary>
    private sealed record CellContext(string SheetName, int SheetRow, int SheetCol, long ClaimId, string ProjectId,
        long StaffId, string ClaimType, string Description, DateOnly ReceiptDate, decimal Amount, string ReceiptNo, string Display);

    private enum OverlayAction { View, Replace, Attach, Pending }

    private static CellContext? _ctx;

    private const int GWL_HWNDPARENT = -8;
    private const uint SWP_NOSIZE = 0x0001, SWP_NOMOVE = 0x0002, SWP_NOZORDER = 0x0004, SWP_NOACTIVATE = 0x0010, SWP_SHOWWINDOW = 0x0040, SWP_HIDEWINDOW = 0x0080;
    private const int WM_MOUSEACTIVATE = 0x0021, MA_NOACTIVATE = 3;
    private static readonly IntPtr HWND_TOP = new(0);

    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hWnd);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")] private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int idx, IntPtr v);
    [DllImport("user32.dll", EntryPoint = "SetWindowLong")] private static extern int SetWindowLong32(IntPtr hWnd, int idx, int v);

    private static IntPtr SetOwner(IntPtr hWnd, IntPtr owner)
        => IntPtr.Size == 8 ? SetWindowLongPtr64(hWnd, GWL_HWNDPARENT, owner) : new IntPtr(SetWindowLong32(hWnd, GWL_HWNDPARENT, owner.ToInt32()));

    private sealed class OverlayForm : Form
    {
        public OverlayForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
        }
        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ExStyle |= 0x00000080; // WS_EX_TOOLWINDOW
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
                return cp;
            }
        }
        protected override bool ShowWithoutActivation => true;
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_MOUSEACTIVATE) { m.Result = new IntPtr(MA_NOACTIVATE); return; }
            base.WndProc(ref m);
        }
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

        try { _timer?.Stop(); _timer?.Dispose(); } catch { }
        _timer = null;
        try { _host?.Dispose(); } catch { }
        _host = null;
        _primary = null;
        _secondary = null;
        _isVisible = false;
        _ctx = null;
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
            && (ctx.ClaimId > 0 || string.Equals(ctx.Display, ClaimFilesCoordinator.PendingLabel, StringComparison.OrdinalIgnoreCase));
        return pending ? OverlayAction.Pending : OverlayAction.Attach;
    }

    // =========================================================================
    // 3. OVERLAY RENDERING
    // =========================================================================
    private static Button NewButton(Action onClick)
    {
        var b = new Button
        {
            Dock = DockStyle.Fill,
            FlatStyle = FlatStyle.Flat,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
            Cursor = Cursors.Hand,
            Margin = Padding.Empty,
            Padding = Padding.Empty,
            UseVisualStyleBackColor = false
        };
        b.FlatAppearance.BorderSize = 0;
        b.Click += (_, _) => onClick();
        return b;
    }

    private static void EnsureHost()
    {
        if (_host != null && !_host.IsDisposed) return;
        _host = new OverlayForm { BackColor = Color.White };
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = Padding.Empty, Padding = Padding.Empty };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60f));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40f));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        _primary = NewButton(() => OnButton(primary: true));
        _secondary = NewButton(() => OnButton(primary: false));
        layout.Controls.Add(_primary, 0, 0);
        layout.Controls.Add(_secondary, 1, 0);
        _host.Controls.Add(layout);
    }

    private static void OnButton(bool primary)
    {
        var ctx = _ctx;
        Hide();
        if (ctx == null) return;
        var action = PrimaryActionFor(ctx);
        if (!primary) action = action == OverlayAction.View ? OverlayAction.Replace : OverlayAction.Attach;
        QueueAction(ctx, action);
    }

    private static void Style(Button b, string text, Color back)
    {
        b.Text = text;
        b.BackColor = back;
        b.FlatAppearance.MouseOverBackColor = ControlPaint.Light(back, 0.15f);
        b.FlatAppearance.MouseDownBackColor = ControlPaint.Dark(back, 0.1f);
    }

    private static void Show(dynamic target, CellContext ctx)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        if (xlApp.WindowState == -4140) { Hide(); return; }

        EnsureHost();
        _ctx = ctx;
        var action = PrimaryActionFor(ctx);
        var layout = (TableLayoutPanel)_host!.Controls[0];
        bool twoButtons = action is OverlayAction.View or OverlayAction.Pending;

        switch (action)
        {
            case OverlayAction.View: Style(_primary!, "View Receipt", Teal); Style(_secondary!, "Replace", Slate); break;
            case OverlayAction.Pending: Style(_primary!, ClaimFilesCoordinator.PendingLabel, Amber); Style(_secondary!, "Change", Slate); break;
            default: Style(_primary!, "Attach Receipt", Blue); break;
        }
        _secondary!.Visible = twoButtons;
        layout.ColumnStyles[0].Width = twoButtons ? 60f : 100f;
        layout.ColumnStyles[1].Width = twoButtons ? 40f : 0f;

        dynamic cell = target.Cells[1, 1];
        dynamic window = xlApp.ActiveWindow;
        dynamic pane = ResolvePane(window, (int)cell.Row, (int)cell.Column);
        int left = pane.PointsToScreenPixelsX((double)cell.Left);
        int right = pane.PointsToScreenPixelsX((double)cell.Left + (double)cell.Width);
        int top = pane.PointsToScreenPixelsY((double)cell.Top);
        int bottom = pane.PointsToScreenPixelsY((double)cell.Top + (double)cell.Height);

        var screen = SystemInformation.VirtualScreen;
        if (right <= screen.Left || bottom <= screen.Top || left >= screen.Right || top >= screen.Bottom) { Hide(); return; }

        IntPtr excelHwnd = Arrow.GetExcelHwnd(xlApp);
        double dpi = 1.0;
        try { uint d = excelHwnd == IntPtr.Zero ? 0 : GetDpiForWindow(excelHwnd); if (d != 0) dpi = d / 96.0; } catch { }
        int inset = Math.Max(1, (int)Math.Round(2 * dpi));
        int minWidth = (int)Math.Round((twoButtons ? 150 : 96) * dpi);
        int x = left + inset, y = top + inset;
        int w = Math.Max(minWidth, right - left - inset * 2), h = Math.Max(14, bottom - top - inset * 2);

        if (!_host.Visible) _host.Show();
        if (excelHwnd != IntPtr.Zero) SetOwner(_host.Handle, excelHwnd);
        SetWindowPos(_host.Handle, HWND_TOP, x, y, w, h, SWP_SHOWWINDOW | SWP_NOACTIVATE);
        _isVisible = true;
        _primary!.Invalidate();
        _secondary.Invalidate();
        EnsureTimer();
    }

    private static dynamic ResolvePane(dynamic window, int row, int col)
    {
        try
        {
            int panes = (int)window.Panes.Count;
            if (panes > 1)
            {
                for (int i = 1; i <= panes; i++)
                {
                    try
                    {
                        dynamic p = window.Panes[i];
                        dynamic vr = p.VisibleRange;
                        int r1 = (int)vr.Row, c1 = (int)vr.Column;
                        if (row >= r1 && row <= r1 + (int)vr.Rows.Count - 1 && col >= c1 && col <= c1 + (int)vr.Columns.Count - 1) return p;
                    }
                    catch { }
                }
            }
        }
        catch { }
        return window.ActivePane;
    }

    private static void EnsureTimer()
    {
        if (_timer == null)
        {
            _timer = new System.Windows.Forms.Timer { Interval = 250 };
            _timer.Tick += (_, _) =>
            {
                if (!_isVisible) { _timer?.Stop(); return; }
                try
                {
                    // Hide when another application owns the foreground.
                    IntPtr fg = GetForegroundWindow();
                    if (fg == IntPtr.Zero) { Hide(); return; }
                    GetWindowThreadProcessId(fg, out uint pid);
                    if (pid != (uint)Environment.ProcessId) Hide();
                }
                catch { Hide(); }
            };
        }
        if (!_timer.Enabled) _timer.Start();
    }

    private static void Hide()
    {
        try { _timer?.Stop(); } catch { }
        if (!_isVisible) return;
        _isVisible = false;
        var host = _host;
        if (host == null || host.IsDisposed || !host.IsHandleCreated) return;
        try
        {
            SetOwner(host.Handle, IntPtr.Zero);
            SetWindowPos(host.Handle, IntPtr.Zero, 0, 0, 0, 0, SWP_HIDEWINDOW | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
            host.Visible = false;
        }
        catch { }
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
                    case OverlayAction.Pending:
                        SheetOperations.UnfreezeForModal();
                        MessageBox.Show(
                            "This receipt is queued and will be uploaded automatically when you click 'Save to System'.\n\n" +
                            "Use 'Change' to pick a different file.",
                            ClaimFilesCoordinator.PendingLabel, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        break;
                    default: RunAttach(ctx, replace: action == OverlayAction.Replace); break;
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

    private static void RunView(CellContext ctx)
    {
        var (fileId, fileName) = ClaimFilesCoordinator.GetServerReceipt(ctx.ClaimId);
        if (fileId is not > 0) return;
        if (!CheckOnline("Receipts can only be viewed while online.")) return;

        string safe = string.Concat((string.IsNullOrWhiteSpace(fileName) ? "receipt" : fileName).Select(ch => Path.GetInvalidFileNameChars().Contains(ch) ? '_' : ch));
        string path = Path.Combine(CacheDir, $"{fileId}_{safe}");

        using (LoadingOverlay.BeginScope("Claim Manager — View Receipt", $"Downloading '{fileName}'…", operationKey: "Claim Manager — Downloading Receipt"))
        {
            Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(fileId.Value, path, makeReadOnly: true)).GetAwaiter().GetResult();
        }
        Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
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
            WriteReceiptCell(ctx, ClaimFilesCoordinator.GetServerReceipt(ctx.ClaimId).FileName);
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

    /// <summary>Single-cell write of the "Receipt File" label (macro thread, frozen, no Select/Activate).</summary>
    private static void WriteReceiptCell(CellContext ctx, string text)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic ws = xlApp.ActiveWorkbook.Worksheets[ctx.SheetName];
            using var _ = SheetOperations.Freeze();
            ws.Cells[ctx.SheetRow, ctx.SheetCol].Value2 = text;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Receipt cell update failed: {ex.Message}");
        }
    }
}
