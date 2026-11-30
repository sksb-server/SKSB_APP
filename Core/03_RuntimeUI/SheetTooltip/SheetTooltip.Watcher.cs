namespace SKSB_App.Core.RuntimeUI.SheetTooltip;

using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using Accessibility;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Localization;

/// <summary>
/// Shows a floating Office-style tooltip above Excel's bottom worksheet tabs describing the hovered sheet
/// (Input vs Read-Only + a short description). Polls on the Excel UI thread; zero COM work unless the mouse
/// is inside the bottom strip of an EXCEL7 window.
/// </summary>
public static class SheetTooltipWatcher
{
    // =========================================================================
    // 1. NATIVE INTEROP
    // =========================================================================
    [StructLayout(LayoutKind.Sequential)]
    private struct POINT { public int X; public int Y; }

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT { public int Left, Top, Right, Bottom; }

    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int vKey);
    [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(POINT pt);
    [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);
    [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder lpClassName, int nMaxCount);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
    [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")] private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);
    [DllImport("user32.dll", EntryPoint = "SetWindowLong")] private static extern int SetWindowLong32(IntPtr hWnd, int nIndex, int dwNewLong);

    [DllImport("oleacc.dll")]
    private static extern int AccessibleObjectFromPoint(POINT ptScreen,
        [MarshalAs(UnmanagedType.Interface)] out IAccessible? ppacc,
        [MarshalAs(UnmanagedType.Struct)] out object? pvarChild);

    private static IntPtr SetWindowLongPtr(IntPtr hWnd, int nIndex, IntPtr dwNewLong)
        => IntPtr.Size == 8
            ? SetWindowLongPtr64(hWnd, nIndex, dwNewLong)
            : new IntPtr(SetWindowLong32(hWnd, nIndex, dwNewLong.ToInt32()));

    private const int GWL_HWNDPARENT = -8;
    private const uint GA_ROOT = 2;
    private static readonly IntPtr HWND_TOP = IntPtr.Zero;
    private const uint SWP_NOSIZE = 0x0001;
    private const uint SWP_NOMOVE = 0x0002;
    private const uint SWP_NOZORDER = 0x0004;
    private const uint SWP_NOACTIVATE = 0x0010;
    private const uint SWP_SHOWWINDOW = 0x0040;
    private const uint SWP_HIDEWINDOW = 0x0080;
    private const int VK_LBUTTON = 0x01;
    private const int VK_RBUTTON = 0x02;
    private const int VK_MBUTTON = 0x04;
    private const int ROLE_SYSTEM_PAGETAB = 37;

    private const int TimerIntervalMs = 100;
    private const long HoverDelayMs = 250;

    // =========================================================================
    // 2. STATE
    // =========================================================================
    private static System.Windows.Forms.Timer? _timer;
    private static SheetTooltipForm? _form;
    private static string? _pendingSheetName;
    private static long _hoverStartTick;
    private static string? _visibleSheetName;
    private static IntPtr _currentOwner = IntPtr.Zero;
    private static bool _isTicking;

    private static double GetDpiScale(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return 1.0;
        try
        {
            uint dpi = GetDpiForWindow(hwnd);
            return dpi == 0 ? 1.0 : dpi / 96.0;
        }
        catch { return 1.0; }
    }

    private static int ScalePx(int px, double dpiScale) => Math.Max(1, (int)Math.Round(px * dpiScale));

    // =========================================================================
    // 3. LIFECYCLE
    // =========================================================================
    public static void Start()
    {
        if (_timer != null) return;
        try
        {
            _timer = new System.Windows.Forms.Timer { Interval = TimerIntervalMs };
            _timer.Tick += OnTick;
            _timer.Start();
        }
        catch (Exception ex)
        {
            AppLogger.Error("SheetTooltipWatcher.Start failed: " + ex.Message);
            _timer?.Dispose();
            _timer = null;
        }
    }

    public static void Teardown()
    {
        try
        {
            if (_timer != null)
            {
                _timer.Stop();
                _timer.Tick -= OnTick;
                _timer.Dispose();
                _timer = null;
            }
        }
        catch { }

        try
        {
            if (_form != null)
            {
                if (!_form.IsDisposed) _form.Dispose();
                _form = null;
            }
        }
        catch { }

        _pendingSheetName = null;
        _visibleSheetName = null;
        _currentOwner = IntPtr.Zero;
    }

    // =========================================================================
    // 4. POLLING
    // =========================================================================
    private static void Hide()
    {
        _pendingSheetName = null;
        if (_visibleSheetName == null) return;
        _visibleSheetName = null;
        try
        {
            if (_form != null && !_form.IsDisposed && _form.IsHandleCreated)
                SetWindowPos(_form.Handle, IntPtr.Zero, 0, 0, 0, 0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_HIDEWINDOW);
        }
        catch { }
    }

    private static bool IsOwnProcess(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return false;
        GetWindowThreadProcessId(hwnd, out uint pid);
        return pid == (uint)Environment.ProcessId;
    }

    private static string GetWindowClass(IntPtr hwnd)
    {
        var sb = new System.Text.StringBuilder(64);
        return GetClassName(hwnd, sb, sb.Capacity) > 0 ? sb.ToString() : string.Empty;
    }

    private static void OnTick(object? sender, EventArgs e)
    {
        if (_isTicking) return;
        _isTicking = true;
        try { Poll(); }
        catch (Exception ex) { AppLogger.Error("SheetTooltipWatcher tick failed: " + ex.Message); Hide(); }
        finally { _isTicking = false; }
    }

    private static void Poll()
    {
        if (!IsOwnProcess(GetForegroundWindow())) { Hide(); return; }

        if ((GetAsyncKeyState(VK_LBUTTON) & 0x8000) != 0 ||
            (GetAsyncKeyState(VK_RBUTTON) & 0x8000) != 0 ||
            (GetAsyncKeyState(VK_MBUTTON) & 0x8000) != 0)
        {
            Hide();
            return;
        }

        Point pt = Cursor.Position;
        var nativePt = new POINT { X = pt.X, Y = pt.Y };
        IntPtr hitHwnd = WindowFromPoint(nativePt);
        if (!IsOwnProcess(hitHwnd) || !string.Equals(GetWindowClass(hitHwnd), "EXCEL7", StringComparison.OrdinalIgnoreCase))
        {
            Hide();
            return;
        }

        if (!GetWindowRect(hitHwnd, out RECT winRect)) { Hide(); return; }
        double dpiScale = GetDpiScale(hitHwnd);
        if (pt.Y < winRect.Bottom - ScalePx(52, dpiScale) || pt.Y > winRect.Bottom) { Hide(); return; }

        if (!TryGetTabUnderPoint(nativePt, out string? name, out int tx, out int ty, out _, out _) ||
            !SheetTooltipCatalog.TryGet(name, out var entry))
        {
            Hide();
            return;
        }

        // Already showing this sheet: nothing to do (avoids flicker).
        if (_visibleSheetName != null && string.Equals(_visibleSheetName, entry.SheetName, StringComparison.OrdinalIgnoreCase))
            return;

        // Switching directly between tabs is instant; a fresh hover waits for the delay.
        if (_visibleSheetName == null)
        {
            long now = Environment.TickCount64;
            if (!string.Equals(_pendingSheetName, entry.SheetName, StringComparison.OrdinalIgnoreCase))
            {
                _pendingSheetName = entry.SheetName;
                _hoverStartTick = now;
                return;
            }
            if (now - _hoverStartTick < HoverDelayMs) return;
        }

        ShowTooltip(entry, hitHwnd, pt, tx, ty, dpiScale);
    }

    /// <summary>Resolves the worksheet tab under the point via MSAA (ROLE_SYSTEM_PAGETAB).</summary>
    private static bool TryGetTabUnderPoint(POINT pt, out string? name, out int tx, out int ty, out int tw, out int th)
    {
        name = null; tx = 0; ty = 0; tw = 0; th = 0;
        IAccessible? acc = null;
        IAccessible? parent = null;
        try
        {
            if (AccessibleObjectFromPoint(pt, out acc, out object? childId) != 0 || acc == null || childId == null) return false;

            IAccessible targetAcc = acc;
            object targetChildId = childId;

            if (!(acc.get_accRole(childId) is int role && role == ROLE_SYSTEM_PAGETAB))
            {
                parent = acc.accParent as IAccessible;
                if (parent == null) return false;
                if (!(parent.get_accRole(0) is int parentRole && parentRole == ROLE_SYSTEM_PAGETAB)) return false;
                targetAcc = parent;
                targetChildId = 0;
            }

            name = targetAcc.get_accName(targetChildId);
            targetAcc.accLocation(out int x, out int y, out int w, out int h, targetChildId);
            tx = x; ty = y; tw = w; th = h;
            return !string.IsNullOrWhiteSpace(name);
        }
        catch
        {
            return false;
        }
        finally
        {
            try { if (parent != null) Marshal.ReleaseComObject(parent); } catch { }
            try { if (acc != null) Marshal.ReleaseComObject(acc); } catch { }
        }
    }

    /// <summary>
    /// Resolves the sheet tooltip entry at a screen point: either the floating tooltip itself (when visible)
    /// or the worksheet tab under the cursor. Used by the Collective Dictionary screen picker.
    /// </summary>
    public static bool TryResolveAtPoint(Point pt, out SheetTooltipEntry entry, out Rectangle bounds)
    {
        entry = default;
        bounds = Rectangle.Empty;
        try
        {
            if (_visibleSheetName != null && _form != null && !_form.IsDisposed && _form.IsHandleCreated
                && IsWindowVisible(_form.Handle) && GetWindowRect(_form.Handle, out RECT formRect)
                && pt.X >= formRect.Left && pt.X <= formRect.Right && pt.Y >= formRect.Top && pt.Y <= formRect.Bottom
                && SheetTooltipCatalog.TryGet(_visibleSheetName, out entry))
            {
                bounds = Rectangle.FromLTRB(formRect.Left, formRect.Top, formRect.Right, formRect.Bottom);
                return true;
            }

            var nativePt = new POINT { X = pt.X, Y = pt.Y };
            IntPtr hitHwnd = WindowFromPoint(nativePt);
            if (!string.Equals(GetWindowClass(hitHwnd), "EXCEL7", StringComparison.OrdinalIgnoreCase))
                return false;
            if (!GetWindowRect(hitHwnd, out RECT winRect)) return false;
            double dpiScale = GetDpiScale(hitHwnd);
            if (pt.Y < winRect.Bottom - ScalePx(64, dpiScale) || pt.Y > winRect.Bottom) return false;

            if (TryGetTabUnderPoint(nativePt, out string? name, out int tx, out int ty, out int tw, out int th)
                && SheetTooltipCatalog.TryGet(name, out entry))
            {
                bounds = tw > 0 && th > 0 ? new Rectangle(tx, ty, tw, th) : Rectangle.Empty;
                return true;
            }
            return false;
        }
        catch
        {
            return false;
        }
    }

    // =========================================================================
    // 5. SHOW / POSITION
    // =========================================================================
    private static void ShowTooltip(SheetTooltipEntry entry, IntPtr hitHwnd, Point cursor, int tx, int ty, double dpiScale)
    {
        string badge = Loc.Tip(entry.Mode == SheetMode.Input ? "sheet.badge.input" : "sheet.badge.readonly");
        string desc = Loc.Tip(entry.DescriptionKey);

        if (_form == null || _form.IsDisposed) _form = new SheetTooltipForm();
        var form = _form;
        Size size = form.Apply(entry, badge, desc, dpiScale);
        _ = form.Handle; // force handle creation (never calls Show/activate)

        int margin = 8;
        Rectangle wa = Screen.FromPoint(cursor).WorkingArea;
        int x = tx;
        int y = ty - size.Height - ScalePx(6, dpiScale);
        x = Math.Max(wa.Left + margin, Math.Min(x, wa.Right - size.Width - margin));
        y = Math.Max(wa.Top + margin, Math.Min(y, wa.Bottom - size.Height - margin));

        IntPtr owner = GetAncestor(hitHwnd, GA_ROOT);
        if (owner != IntPtr.Zero && owner != _currentOwner)
        {
            SetWindowLongPtr(form.Handle, GWL_HWNDPARENT, owner);
            _currentOwner = owner;
        }

        SetWindowPos(form.Handle, HWND_TOP, x, y, size.Width, size.Height, SWP_NOACTIVATE | SWP_SHOWWINDOW);
        form.Invalidate();
        _visibleSheetName = entry.SheetName;
        _pendingSheetName = null;
    }

    // =========================================================================
    // 6. TOOLTIP FORM
    // =========================================================================
    private sealed class SheetTooltipForm : Form
    {
        private static readonly Color Paper = ColorTranslator.FromHtml("#FFFEF4");
        private static readonly Color Border = ColorTranslator.FromHtml("#BFBFBF");
        private static readonly Color TitleColor = ColorTranslator.FromHtml("#000000");
        private static readonly Color BodyColor = ColorTranslator.FromHtml("#222613");

        private const TextFormatFlags MeasureFlags = TextFormatFlags.NoPadding | TextFormatFlags.WordBreak | TextFormatFlags.Left | TextFormatFlags.NoPrefix;
        private const TextFormatFlags LineFlags = TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix;

        private SheetTooltipEntry _entry;
        private string _badge = string.Empty;
        private string _desc = string.Empty;
        private double _dpi = 1.0;
        private Font? _titleFont, _badgeFont, _bodyFont;
        private double _fontDpi = -1;

        private Rectangle _titleRect, _pillRect, _descRect;
        private int _accentWidth;

        public SheetTooltipForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            DoubleBuffered = true;
            BackColor = Paper;
        }

        protected override bool ShowWithoutActivation => true;

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ExStyle |= 0x08000000 /* WS_EX_NOACTIVATE */ | 0x00000080 /* WS_EX_TOOLWINDOW */ | 0x00000020 /* WS_EX_TRANSPARENT */;
                return cp;
            }
        }

        protected override void WndProc(ref Message m)
        {
            const int WM_MOUSEACTIVATE = 0x0021, WM_NCHITTEST = 0x0084, MA_NOACTIVATE = 3, HTTRANSPARENT = -1;
            if (m.Msg == WM_MOUSEACTIVATE) { m.Result = new IntPtr(MA_NOACTIVATE); return; }
            if (m.Msg == WM_NCHITTEST) { m.Result = new IntPtr(HTTRANSPARENT); return; }
            base.WndProc(ref m);
        }

        private void EnsureFonts(double dpi)
        {
            if (_titleFont != null && Math.Abs(_fontDpi - dpi) < 0.001) return;
            _titleFont?.Dispose(); _badgeFont?.Dispose(); _bodyFont?.Dispose();
            float Px(float pt) => (float)(pt * 96.0 / 72.0 * dpi);
            _titleFont = new Font("Segoe UI", Px(9.5f), FontStyle.Bold, GraphicsUnit.Pixel);
            _badgeFont = new Font("Segoe UI", Px(8f), FontStyle.Bold, GraphicsUnit.Pixel);
            _bodyFont = new Font("Segoe UI", Px(9f), FontStyle.Regular, GraphicsUnit.Pixel);
            _fontDpi = dpi;
        }

        /// <summary>Stores content, computes layout, and returns the required window size.</summary>
        public Size Apply(SheetTooltipEntry entry, string badge, string desc, double dpi)
        {
            _entry = entry; _badge = badge; _desc = desc; _dpi = dpi;
            EnsureFonts(dpi);

            int S(int px) => ScalePx(px, dpi);
            int border = 1;
            _accentWidth = S(3);
            int padX = S(10), padY = S(8), gap = S(8), pillPadX = S(8), pillPadY = S(2), rowGap = S(6);

            Size nameSize = TextRenderer.MeasureText(entry.SheetName, _titleFont!, new Size(int.MaxValue, int.MaxValue), LineFlags);
            Size badgeSize = TextRenderer.MeasureText(badge, _badgeFont!, new Size(int.MaxValue, int.MaxValue), LineFlags);
            int pillW = badgeSize.Width + pillPadX * 2;
            int pillH = badgeSize.Height + pillPadY * 2;
            int headerH = Math.Max(nameSize.Height, pillH);
            int headerW = nameSize.Width + gap + pillW;

            int maxTextW = S(310);
            Size descSize = TextRenderer.MeasureText(desc, _bodyFont!, new Size(maxTextW, int.MaxValue), MeasureFlags);

            int contentW = Math.Max(headerW, descSize.Width);
            int left = border + _accentWidth + padX;
            int top = border + padY;

            _titleRect = new Rectangle(left, top + (headerH - nameSize.Height) / 2, nameSize.Width, nameSize.Height);
            _pillRect = new Rectangle(left + nameSize.Width + gap, top + (headerH - pillH) / 2, pillW, pillH);
            _descRect = new Rectangle(left, top + headerH + rowGap, contentW, descSize.Height);

            int w = left + contentW + padX + border;
            int h = _descRect.Bottom + padY + border;
            return new Size(w, h);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Paper);

            using (var borderPen = new Pen(Border))
                g.DrawRectangle(borderPen, 0, 0, Width - 1, Height - 1);

            using (var accent = new SolidBrush(_entry.AccentColor))
                g.FillRectangle(accent, 1, 1, _accentWidth, Height - 2);

            if (_titleFont == null || _badgeFont == null || _bodyFont == null) return;

            TextRenderer.DrawText(g, _entry.SheetName, _titleFont, _titleRect, TitleColor, LineFlags);

            bool input = _entry.Mode == SheetMode.Input;
            Color fill = ColorTranslator.FromHtml(input ? "#E6F4EA" : "#E8EEF5");
            Color pillBorder = ColorTranslator.FromHtml(input ? "#B7DFC3" : "#B3C5DA");
            Color text = ColorTranslator.FromHtml(input ? "#137333" : "#344E6D");

            var oldMode = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var pr = new Rectangle(_pillRect.X, _pillRect.Y, _pillRect.Width - 1, _pillRect.Height - 1);
            using (var path = RoundedRect(pr, pr.Height / 2))
            using (var fillBrush = new SolidBrush(fill))
            using (var pen = new Pen(pillBorder))
            {
                g.FillPath(fillBrush, path);
                g.DrawPath(pen, path);
            }
            g.SmoothingMode = oldMode;

            TextRenderer.DrawText(g, _badge, _badgeFont, _pillRect, text,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);

            TextRenderer.DrawText(g, _desc, _bodyFont, _descRect, BodyColor, MeasureFlags);
        }

        private static GraphicsPath RoundedRect(Rectangle r, int radius)
        {
            int d = Math.Max(1, radius * 2);
            var p = new GraphicsPath();
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _titleFont?.Dispose(); _badgeFont?.Dispose(); _bodyFont?.Dispose();
                _titleFont = _badgeFont = _bodyFont = null;
            }
            base.Dispose(disposing);
        }
    }
}
