namespace SKSB_App.Core.RuntimeUI.FileButton;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using SKSB_App.Core.RuntimeUI.DropDown;

public readonly record struct ActionBarButton(string Text, Color BackColor, Action OnClick, float Weight = 1f, string? ToolTip = null);

// =========================================================================
// SHARED FLOATING MULTI-ACTION QUICK ACTION BAR OVER A FILE-ACTION CELL
// =========================================================================
public sealed class FileActionBarOverlay : IDisposable
{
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

    private static readonly Color BorderColor = Color.FromArgb(0xCB, 0xD5, 0xE1);

    private OverlayForm? _host;
    private TableLayoutPanel? _layout;
    private ToolTip? _tip;
    private System.Windows.Forms.Timer? _timer;
    private readonly List<Button> _buttons = new();
    private bool _isVisible;

    // =========================================================================
    // 1. SHOW
    // =========================================================================
    public void Show(dynamic targetCell, IReadOnlyList<ActionBarButton> buttons, int minWidthDip = 100)
    {
        if (buttons == null || buttons.Count == 0) { Hide(); return; }

        dynamic xlApp = ExcelDnaUtil.Application;
        if (xlApp.WindowState == -4140) { Hide(); return; }

        EnsureHost();
        Rebuild(buttons);

        dynamic cell = targetCell.Cells[1, 1];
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
        int cellWidth = right - left;
        int w = Math.Max((int)Math.Round(minWidthDip * dpi), cellWidth - inset * 2);
        int h = Math.Max(14, bottom - top - inset * 2);
        int x = left + inset, y = top + inset;
        if (x + w > screen.Right) x = screen.Right - w;
        if (x < screen.Left) x = screen.Left;

        if (!_host!.Visible) _host.Show();
        if (excelHwnd != IntPtr.Zero) SetOwner(_host.Handle, excelHwnd);
        SetWindowPos(_host.Handle, HWND_TOP, x, y, w, h, SWP_SHOWWINDOW | SWP_NOACTIVATE);
        _isVisible = true;
        _host.Invalidate(true);
        EnsureTimer();
    }

    private void EnsureHost()
    {
        if (_host != null && !_host.IsDisposed) return;
        _buttons.Clear();
        _host = new OverlayForm { BackColor = BorderColor, Padding = new Padding(1) };
        _layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            RowCount = 1,
            Margin = Padding.Empty,
            Padding = Padding.Empty,
            BackColor = BorderColor
        };
        _layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        _host.Controls.Add(_layout);
        _tip ??= new ToolTip { ShowAlways = true };
    }

    /// <summary>Reuses existing buttons (adding / removing only the difference) and refreshes text, colours, weights and handlers.</summary>
    private void Rebuild(IReadOnlyList<ActionBarButton> specs)
    {
        var layout = _layout!;
        layout.SuspendLayout();
        try
        {
            while (_buttons.Count > specs.Count)
            {
                var extra = _buttons[^1];
                _buttons.RemoveAt(_buttons.Count - 1);
                layout.Controls.Remove(extra);
                _tip?.SetToolTip(extra, null);
                extra.Dispose();
            }
            while (_buttons.Count < specs.Count)
            {
                var b = NewButton();
                _buttons.Add(b);
                layout.Controls.Add(b);
            }

            layout.ColumnStyles.Clear();
            layout.ColumnCount = specs.Count;
            float total = specs.Sum(s => Math.Max(0.01f, s.Weight));
            for (int i = 0; i < specs.Count; i++)
            {
                var s = specs[i];
                layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, Math.Max(0.01f, s.Weight) / total * 100f));
                var b = _buttons[i];
                layout.SetColumn(b, i);
                layout.SetRow(b, 0);
                b.Margin = new Padding(i == 0 ? 0 : 1, 0, 0, 0); // 1px divider shows the border colour
                b.Text = s.Text;
                b.BackColor = s.BackColor;
                b.FlatAppearance.MouseOverBackColor = ControlPaint.Light(s.BackColor, 0.15f);
                b.FlatAppearance.MouseDownBackColor = ControlPaint.Dark(s.BackColor, 0.1f);
                b.Tag = s.OnClick;
                _tip?.SetToolTip(b, s.ToolTip);
            }
        }
        finally { layout.ResumeLayout(true); }
    }

    private Button NewButton()
    {
        var b = new Button
        {
            Dock = DockStyle.Fill,
            FlatStyle = FlatStyle.Flat,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
            Cursor = Cursors.Hand,
            Padding = Padding.Empty,
            UseVisualStyleBackColor = false,
            TextAlign = ContentAlignment.MiddleCenter
        };
        b.FlatAppearance.BorderSize = 0;
        b.Click += (s, _) =>
        {
            var action = (s as Button)?.Tag as Action;
            Hide();
            action?.Invoke();
        };
        return b;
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

    private void EnsureTimer()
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

    // =========================================================================
    // 2. HIDE / DISPOSE
    // =========================================================================
    public void Hide()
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

    public void Dispose()
    {
        try { _timer?.Stop(); _timer?.Dispose(); } catch { }
        _timer = null;
        try { _host?.Dispose(); } catch { }
        _host = null;
        _layout = null;
        _buttons.Clear();
        try { _tip?.Dispose(); } catch { }
        _tip = null;
        _isVisible = false;
    }
}
