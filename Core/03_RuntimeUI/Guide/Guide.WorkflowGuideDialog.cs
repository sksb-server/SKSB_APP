namespace SKSB_App.Core.RuntimeUI.Guide;

using System.Diagnostics;
using System.Drawing.Drawing2D;
using SKSB_App.Core.Localization;

public sealed record WorkflowGuideStep(string Title, string Body);

public sealed record WorkflowGuideRule(string Title, string Body);

public sealed record WorkflowGuideSpec(
    string WindowTitle,
    string Subtitle,
    IReadOnlyList<WorkflowGuideStep> Steps,
    string? RulesHeading = null,
    IReadOnlyList<WorkflowGuideRule>? Rules = null,
    Color? AccentColor = null,
    string? ManagerKey = null);

/// <summary>
/// Shared, DPI-safe step-by-step workflow guide dialog driven by a <see cref="WorkflowGuideSpec"/>.
/// Cards lock their width explicitly and auto-size their height so wrapped text never collapses or clips.
/// When <c>showStartupLoader</c> is true a slim loading strip is docked above the footer (startup mode).
/// </summary>
public sealed class WorkflowGuideDialog : Form
{
    private static readonly Color CardBorder = Color.FromArgb(222, 226, 232);
    private static readonly Color TitleText = Color.FromArgb(15, 23, 42);
    private static readonly Color DoneGreen = Color.FromArgb(22, 163, 74);
    private static readonly Color BodyText = Color.FromArgb(55, 61, 70);

    private sealed class BufferedFlowLayoutPanel : FlowLayoutPanel
    {
        public BufferedFlowLayoutPanel() { DoubleBuffered = true; }
    }

    private sealed class BufferedTableLayoutPanel : TableLayoutPanel
    {
        public BufferedTableLayoutPanel() { DoubleBuffered = true; ResizeRedraw = true; }
    }

    private sealed class BufferedPanel : Panel
    {
        public BufferedPanel() { DoubleBuffered = true; ResizeRedraw = true; }
    }

    private readonly GuideManagerPalette _palette;
    private readonly Panel _header;
    private readonly Label _title;
    private readonly Label _sub;
    private readonly Panel _body;
    private readonly FlowLayoutPanel _flow;
    private readonly List<Action<int>> _cardWidthAppliers = new();

    // ---- Startup loader state (only used when showStartupLoader == true) ----
    private readonly bool _showStartupLoader;
    private readonly object _loadGate = new();
    private readonly object _uiGate = new();
    private readonly List<Action> _pendingUi = new();
    private bool _shown;
    private readonly Stopwatch _loadWatch = new();
    private readonly Stopwatch _animClock = Stopwatch.StartNew();
    private string _loadStep = "Starting…";
    private string? _loadDetail;
    private double? _estLocalMs;
    private double? _estServerMs;
    private bool _loadComplete;
    private string? _readyText;
    private double _completedMs;
    private Panel? _loaderStrip;
    private CheckBox? _autoClose;
    private System.Windows.Forms.Timer? _animTimer;
    private Font? _loaderFont;
    private Button? _closeButton;
    private bool _allowSilentDismiss;

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern IntPtr GetSystemMenu(IntPtr hWnd, bool bRevert);
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern int EnableMenuItem(IntPtr hMenu, uint uIDEnableItem, uint uEnable);
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Bool)]
    private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    [return: System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Bool)]
    private static extern bool SetForegroundWindow(IntPtr hWnd);
    private static readonly IntPtr HWND_TOPMOST = new(-1);
    private const uint SWP_NOSIZE = 0x0001;
    private const uint SWP_NOMOVE = 0x0002;
    private const uint SWP_SHOWWINDOW = 0x0040;

    /// <summary>Raises the guide above Excel as a topmost window (safe from any thread).</summary>
    public void BringToFrontTopMost()
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(BringToFrontTopMost)); } catch { }
            return;
        }
        if (!IsHandleCreated) return;
        bool complete;
        lock (_loadGate) complete = _loadComplete;
        if (complete)
        {
            try
            {
                TopMost = false;
                if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
                BringToFront();
                Activate();
            }
            catch { }
            return;
        }
        try
        {
            if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
            TopMost = true;
            SetWindowPos(Handle, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);
            BringToFront();
            Activate();
            SetForegroundWindow(Handle);
        }
        catch { }
    }

    // ---- Mini-loader mode (Minimize collapses to the loading strip) ----
    private Panel? _footer;
    private bool _isMiniMode;
    private Rectangle _expandedBounds;
    private Size _expandedMinSize;
    private const int WM_SYSCOMMAND = 0x0112;
    private const int SC_MINIMIZE = 0xF020;
    private const int SC_MAXIMIZE = 0xF030;
    private const int SC_RESTORE = 0xF120;

    protected override void WndProc(ref Message m)
    {
        if (_showStartupLoader && m.Msg == WM_SYSCOMMAND)
        {
            int cmd = m.WParam.ToInt32() & 0xFFF0;
            if (cmd == SC_MINIMIZE) { SetMiniMode(!_isMiniMode); return; }
            if (_isMiniMode && (cmd == SC_MAXIMIZE || cmd == SC_RESTORE)) { SetMiniMode(false); return; }
        }
        base.WndProc(ref m);
    }

    private void SetMiniMode(bool mini)
    {
        if (!_showStartupLoader || _loaderStrip == null || _isMiniMode == mini) return;
        SuspendLayout();
        try
        {
            if (mini)
            {
                if (WindowState != FormWindowState.Normal) WindowState = FormWindowState.Normal;
                _expandedBounds = Bounds;
                _expandedMinSize = MinimumSize;
                _header.Visible = false;
                _body.Visible = false;
                int chromeH = Height - ClientSize.Height;
                int footerH = _footer?.Height ?? 0;
                int h = _loaderStrip.Height + footerH + chromeH;
                int minW = LogicalToDeviceUnits(400);
                int w = Math.Max(minW, Math.Min(_expandedBounds.Width, LogicalToDeviceUnits(540)));
                MinimumSize = new Size(minW, h);
                var wa = Screen.FromHandle(Handle).WorkingArea;
                int x = _expandedBounds.Left + (_expandedBounds.Width - w) / 2;
                x = Math.Max(wa.Left, Math.Min(x, wa.Right - w));
                int y = Math.Max(wa.Top, Math.Min(_expandedBounds.Bottom - h, wa.Bottom - h));
                Bounds = new Rectangle(x, y, w, h);
                _loaderStrip.Cursor = Cursors.Hand;
                _isMiniMode = true;
            }
            else
            {
                var wa = Screen.FromHandle(Handle).WorkingArea;
                int bottom = Bounds.Bottom;
                int w = _expandedBounds.Width;
                int h = _expandedBounds.Height;
                _header.Visible = true;
                _body.Visible = true;
                MinimumSize = _expandedMinSize;
                int x = Math.Max(wa.Left, Math.Min(Left + (Width - w) / 2, wa.Right - w));
                int y = Math.Max(wa.Top, Math.Min(bottom - h, wa.Bottom - h));
                Bounds = new Rectangle(x, y, w, h);
                _loaderStrip.Cursor = Cursors.Default;
                _isMiniMode = false;
            }
        }
        finally { ResumeLayout(true); }
    }

    private const uint SC_CLOSE = 0xF060;
    private const uint MF_BYCOMMAND = 0x0000;
    private const uint MF_ENABLED = 0x0000;
    private const uint MF_GRAYED = 0x0001;

    private void SetCloseAllowed(bool allowed)
    {
        if (_closeButton != null) _closeButton.Enabled = allowed;
        AcceptButton = allowed ? _closeButton : null;
        CancelButton = allowed ? _closeButton : null;
        if (IsHandleCreated)
        {
            try
            {
                var menu = GetSystemMenu(Handle, false);
                if (menu != IntPtr.Zero)
                    EnableMenuItem(menu, SC_CLOSE, MF_BYCOMMAND | (allowed ? MF_ENABLED : MF_GRAYED));
            }
            catch { }
        }
    }

    private bool CloseBlocked => _showStartupLoader && !_loadComplete && !_allowSilentDismiss;

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        if (CloseBlocked) SetCloseAllowed(false);
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (CloseBlocked) SetCloseAllowed(false);
        if (_showStartupLoader)
        {
            if (TopMost) BringToFrontTopMost();
            else { BringToFront(); Activate(); }
        }
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if (CloseBlocked && e.CloseReason == CloseReason.UserClosing)
        {
            e.Cancel = true;
            return;
        }
        base.OnFormClosing(e);
    }

    public WorkflowGuideDialog(WorkflowGuideSpec spec, bool showStartupLoader = false, string? initialStatus = null)
    {
        _palette = GuideManagerPalette.ForAccentOrManager(spec.ManagerKey, spec.AccentColor);
        _showStartupLoader = showStartupLoader;
        if (showStartupLoader)
        {
            _loadStep = string.IsNullOrWhiteSpace(initialStatus) ? "Starting…" : initialStatus!;
            _loadWatch.Start();
        }

        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        DoubleBuffered = true;
        Text = spec.WindowTitle;
        ClientSize = new Size(780, 680);
        MinimumSize = new Size(640, 500);
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.Sizable;
        BackColor = Color.FromArgb(248, 250, 252);
        Font = new Font("Segoe UI", 9.5f);
        MaximizeBox = true;
        MinimizeBox = showStartupLoader;
        ShowInTaskbar = false;

        // Footer
        var footer = new Panel { Dock = DockStyle.Bottom, Height = 56, BackColor = Color.White };
        _footer = footer;
        footer.Paint += (_, e) =>
        {
            using var pen = new Pen(CardBorder);
            e.Graphics.DrawLine(pen, 0, 0, footer.Width, 0);
        };
        var close = new Button
        {
            Text = "Close",
            Size = new Size(100, 32),
            DialogResult = DialogResult.OK,
            Anchor = AnchorStyles.Top | AnchorStyles.Right,
            UseMnemonic = false,
            FlatStyle = FlatStyle.System
        };
        close.Location = new Point(footer.Width - close.Width - 20, 12);
        footer.Controls.Add(close);
        close.Click += (_, _) => Close();
        footer.Resize += (_, _) => close.Left = footer.ClientSize.Width - close.Width - LogicalToDeviceUnits(20);
        _closeButton = close;
        if (showStartupLoader) SetCloseAllowed(false);
        else
        {
            AcceptButton = close;
            CancelButton = close;
        }

        if (showStartupLoader)
        {
            _autoClose = new CheckBox
            {
                Text = "Auto-close on startup",
                AutoSize = true,
                UseMnemonic = false,
                ForeColor = Color.FromArgb(71, 85, 105),
                Checked = UserPreferences.GetAutoCloseStartupGuide()
            };
            var cb = _autoClose;
            cb.CheckedChanged += (_, _) => UserPreferences.SetAutoCloseStartupGuide(cb.Checked);
            footer.Controls.Add(cb);
            cb.Location = new Point(20, Math.Max(0, (footer.Height - cb.PreferredSize.Height) / 2));
            cb.Anchor = AnchorStyles.Top | AnchorStyles.Left;

            _loaderFont = new Font("Segoe UI", 8.5f);
            _loaderStrip = new BufferedPanel { Dock = DockStyle.Bottom, Height = 34, BackColor = Color.White };
            _loaderStrip.Paint += PaintLoaderStrip;
            _loaderStrip.MouseClick += (_, _) => { if (_isMiniMode) SetMiniMode(false); };
        }

        // Header: auto-sizing so wrapped subtitles never clip at any DPI.
        _header = new BufferedPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = _palette.Primary60,
            Padding = new Padding(28, 16, 24, 16)
        };
        _header.Paint += (_, e) =>
        {
            using var bar = new SolidBrush(_palette.Base);
            e.Graphics.FillRectangle(bar, 0, 0, 6, _header.Height);
            using var pen = new Pen(_palette.SubTopic40);
            e.Graphics.DrawLine(pen, 0, _header.Height - 1, _header.Width, _header.Height - 1);
        };
        var headerTable = new BufferedTableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = Color.Transparent
        };
        headerTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        headerTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        headerTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _title = new Label
        {
            Text = spec.WindowTitle,
            ForeColor = TitleText,
            Font = new Font("Segoe UI Semibold", 16f),
            AutoSize = true,
            UseMnemonic = false,
            Margin = new Padding(0, 0, 0, 4)
        };
        _sub = new Label
        {
            Text = spec.Subtitle,
            ForeColor = _palette.Dark50,
            AutoSize = true,
            UseMnemonic = false,
            Margin = new Padding(0)
        };
        headerTable.Controls.Add(_title, 0, 0);
        headerTable.Controls.Add(_sub, 0, 1);
        _header.Controls.Add(headerTable);
        _header.Resize += (_, _) => ApplyHeaderWidth();

        // Body
        _body = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(0) };
        _flow = new BufferedFlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Location = new Point(0, 0),
            Padding = new Padding(20, 16, 20, 16)
        };
        _body.Controls.Add(_flow);

        for (int i = 0; i < spec.Steps.Count; i++)
            _flow.Controls.Add(BuildStepCard(i + 1, spec.Steps[i]));

        if (spec.Rules is { Count: > 0 })
            _flow.Controls.Add(BuildRulesCard(spec.RulesHeading, spec.Rules));

        Controls.Add(_body);
        Controls.Add(_header);
        if (_loaderStrip != null) Controls.Add(_loaderStrip); // added before footer => docks right above it
        Controls.Add(footer);

        _body.Resize += (_, _) => ApplyWidth();
        Resize += (_, _) => ApplyHeaderWidth();
        Shown += (_, _) =>
        {
            ApplyHeaderWidth();
            ApplyWidth();
            if (!_showStartupLoader) return;
            _animTimer = new System.Windows.Forms.Timer { Interval = 30 };
            _animTimer.Tick += (_, _) => _loaderStrip?.Invalidate();
            bool done;
            lock (_loadGate) done = _loadComplete;
            if (!done) _animTimer.Start();
            List<Action> pending;
            lock (_uiGate)
            {
                _shown = true;
                pending = new List<Action>(_pendingUi);
                _pendingUi.Clear();
            }
            foreach (var a in pending) { try { a(); } catch { } }
        };
    }

    // =========================================================================
    // STARTUP LOADER API (thread-safe)
    // =========================================================================
    private void RunOnUi(Action action)
    {
        lock (_uiGate)
        {
            if (!_shown) { _pendingUi.Add(action); return; }
        }
        try
        {
            if (IsDisposed || !IsHandleCreated) return;
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed) return;
                try { action(); } catch { }
            }));
        }
        catch { }
    }

    public void UpdateLoadingProgress(string step, string? detail = null, double? estimateLocalMs = null, double? estimateServerMs = null)
    {
        if (!_showStartupLoader) return;
        lock (_loadGate)
        {
            if (_loadComplete) return;
            if (!string.IsNullOrWhiteSpace(step)) _loadStep = step;
            _loadDetail = string.IsNullOrWhiteSpace(detail) ? null : detail;
            if (estimateLocalMs is > 0) _estLocalMs = estimateLocalMs;
            if (estimateServerMs is > 0) _estServerMs = estimateServerMs;
        }
        RunOnUi(() => _loaderStrip?.Invalidate());
    }

    public void SetLoadingSuspended(bool suspended)
    {
        if (!_showStartupLoader) return;
        lock (_loadGate)
        {
            if (_loadComplete) return;
            if (suspended) _loadWatch.Stop();
            else _loadWatch.Start();
        }
        RunOnUi(() =>
        {
            TopMost = !suspended;
            _loaderStrip?.Invalidate();
        });
    }

    public void MarkLoadingComplete(string? readyText = null)
    {
        if (!_showStartupLoader) return;
        lock (_loadGate)
        {
            if (_loadComplete) return;
            _loadComplete = true;
            _loadWatch.Stop();
            _completedMs = _loadWatch.Elapsed.TotalMilliseconds;
            _readyText = readyText;
        }
        RunOnUi(() =>
        {
            _animTimer?.Stop();
            SetCloseAllowed(true);
            _loaderStrip?.Invalidate();
            if (_autoClose is { Checked: true })
            {
                _allowSilentDismiss = true;
                Close();
            }
            else
            {
                TopMost = false;
                if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
                BringToFront();
                Activate();
            }
        });
    }

    public void DismissSilently() => RunOnUi(() =>
    {
        _allowSilentDismiss = true;
        SetCloseAllowed(true);
        Close();
    });

    private void PaintLoaderStrip(object? sender, PaintEventArgs e)
    {
        var strip = _loaderStrip;
        if (strip == null) return;
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        float s = DeviceDpi / 96f;
        int w = strip.ClientSize.Width;
        int barH = Math.Max(2, (int)Math.Round(4 * s));

        string step;
        string? detail, ready;
        double? local, server;
        bool done;
        double doneMs, elapsedMs;
        lock (_loadGate)
        {
            step = _loadStep; detail = _loadDetail; local = _estLocalMs; server = _estServerMs;
            done = _loadComplete; ready = _readyText; doneMs = _completedMs; elapsedMs = _loadWatch.Elapsed.TotalMilliseconds;
        }
        double? est = local is > 0 ? local : server is > 0 ? server : null;

        using (var track = new SolidBrush(Color.FromArgb(226, 232, 240)))
            g.FillRectangle(track, 0, 0, w, barH);
        if (done)
        {
            using var green = new SolidBrush(DoneGreen);
            g.FillRectangle(green, 0, 0, w, barH);
        }
        else if (est is double em)
        {
            double ratio = elapsedMs / em;
            double progress = ratio <= 0.95
                ? Math.Clamp(ratio, 0.0, 0.95)
                : 0.95 + 0.04 * (1.0 - Math.Exp(-(ratio - 0.95) * 2.0));
            using var br = new SolidBrush(_palette.Base);
            g.FillRectangle(br, 0, 0, Math.Max(barH, (int)Math.Round(w * progress)), barH);
        }
        else
        {
            const double period = 1500.0;
            double t = (_animClock.ElapsedMilliseconds % period) / period;
            double eased = t * t * (3 - 2 * t);
            int segW = Math.Max(1, w * 3 / 10);
            int x = (int)Math.Round(-segW + eased * (w + segW));
            using var br = new SolidBrush(_palette.Base);
            var state = g.Save();
            g.SetClip(new Rectangle(0, 0, w, barH));
            g.FillRectangle(br, x, 0, segW, barH);
            g.Restore(state);
        }

        // Compact single line
        int lineTop = barH;
        int lineH = strip.ClientSize.Height - barH;
        int icon = (int)Math.Round(12 * s);
        int ix = (int)Math.Round(14 * s);
        int iy = lineTop + (lineH - icon) / 2;
        float penW = Math.Max(1.5f, 1.8f * s);
        if (done)
        {
            using var pen = new Pen(Color.FromArgb(22, 163, 74), penW) { StartCap = LineCap.Round, EndCap = LineCap.Round };
            g.DrawLines(pen, new[]
            {
                new PointF(ix + icon * 0.12f, iy + icon * 0.55f),
                new PointF(ix + icon * 0.42f, iy + icon * 0.85f),
                new PointF(ix + icon * 0.90f, iy + icon * 0.20f)
            });
        }
        else
        {
            var rect = new Rectangle(ix, iy, icon, icon);
            using var trackPen = new Pen(Color.FromArgb(226, 232, 240), penW);
            g.DrawEllipse(trackPen, rect);
            float start = (float)((_animClock.ElapsedMilliseconds * 0.36) % 360.0);
            using var sweep = new Pen(_palette.Deep25, penW) { StartCap = LineCap.Round, EndCap = LineCap.Round };
            g.DrawArc(sweep, rect, start, 100f);
        }

        const TextFormatFlags common = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding | TextFormatFlags.VerticalCenter;
        string clock = done
            ? $"Loaded in {doneMs / 1000.0:0.0}s"
            : est is double ee ? $"{elapsedMs / 1000.0:0.0}s / ~{ee / 1000.0:0.0}s" : $"{elapsedMs / 1000.0:0.0}s";
        int clockW = TextRenderer.MeasureText(g, clock, _loaderFont, new Size(int.MaxValue, lineH), common).Width + (int)(6 * s);
        int pad = (int)Math.Round(14 * s);
        var clockRect = new Rectangle(w - pad - clockW, lineTop, clockW, lineH);
        TextRenderer.DrawText(g, clock, _loaderFont, clockRect, Color.FromArgb(100, 116, 139), common | TextFormatFlags.Right);

        string text = done && !string.IsNullOrWhiteSpace(ready)
            ? ready!
            : (string.IsNullOrWhiteSpace(detail) ? step : $"{step} — {detail}");
        int tx = ix + icon + (int)Math.Round(8 * s);
        var textRect = new Rectangle(tx, lineTop, Math.Max(10, clockRect.Left - tx - (int)(8 * s)), lineH);
        TextRenderer.DrawText(g, text, _loaderFont, textRect,
            done ? Color.FromArgb(21, 128, 61) : Color.FromArgb(51, 65, 85),
            common | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
    }

    private int CardWidth => Math.Max(
        LogicalToDeviceUnits(300),
        _body.ClientSize.Width - _flow.Padding.Horizontal - SystemInformation.VerticalScrollBarWidth);

    private void ApplyHeaderWidth()
    {
        int w = Math.Max(160, _header.ClientSize.Width - _header.Padding.Horizontal);
        _header.SuspendLayout();
        _title.MaximumSize = new Size(w, 0);
        _sub.MaximumSize = new Size(w, 0);
        _header.ResumeLayout(true);
    }

    private void ApplyWidth()
    {
        int w = CardWidth;
        _body.SuspendLayout();
        _flow.SuspendLayout();
        foreach (var apply in _cardWidthAppliers) apply(w);
        _flow.ResumeLayout(true);
        _body.ResumeLayout(true);
    }

    private static void LockWidth(Control card, int w)
    {
        card.MinimumSize = new Size(w, 0);
        card.MaximumSize = new Size(w, 0);
        card.Width = w;
        card.Invalidate();
    }

    private Label Wrap(string text, Font? font = null, Color? color = null) => new()
    {
        Text = text,
        AutoSize = true,
        UseMnemonic = false,
        Font = font ?? Font,
        ForeColor = color ?? BodyText,
        Margin = new Padding(0)
    };

    private BufferedTableLayoutPanel BuildStepCard(int n, WorkflowGuideStep step)
    {
        var card = new BufferedTableLayoutPanel
        {
            BackColor = Color.White,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(20, 14, 16, 14),
            Margin = new Padding(0, 0, 0, 12),
            ColumnCount = 2,
            RowCount = 1
        };
        card.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        card.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        card.Paint += (_, e) =>
        {
            using (var bar = new SolidBrush(_palette.Base))
                e.Graphics.FillRectangle(bar, 0, 0, 4, card.Height);
            using var pen = new Pen(CardBorder);
            e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
        };

        var badge = new Label
        {
            Text = n.ToString(),
            Size = new Size(30, 30),
            Margin = new Padding(0, 0, 14, 0),
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = _palette.Dark50,
            BackColor = _palette.Primary60,
            UseMnemonic = false,
            Font = new Font("Segoe UI", 10.5f, FontStyle.Bold)
        };
        badge.Paint += (_, e) =>
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using var pen = new Pen(_palette.SubTopic40, 1f);
            e.Graphics.DrawEllipse(pen, 0, 0, badge.Width - 1, badge.Height - 1);
        };
        badge.SizeChanged += (_, _) => RoundBadge(badge);
        RoundBadge(badge);

        var stack = new BufferedTableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0)
        };
        stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var t = Wrap(step.Title, new Font("Segoe UI", 10.5f, FontStyle.Bold), TitleText);
        t.Margin = new Padding(0, 0, 0, 4);
        var b = Wrap(step.Body);
        stack.Controls.Add(t, 0, 0);
        stack.Controls.Add(b, 0, 1);

        card.Controls.Add(badge, 0, 0);
        card.Controls.Add(stack, 1, 0);

        _cardWidthAppliers.Add(w =>
        {
            LockWidth(card, w);
            int badgeOuter = badge.Width + badge.Margin.Horizontal;
            int textWidth = Math.Max(140, w - card.Padding.Horizontal - badgeOuter);
            t.MaximumSize = new Size(textWidth, 0);
            b.MaximumSize = new Size(textWidth, 0);
        });
        return card;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            if (_animTimer != null)
            {
                _animTimer.Stop();
                _animTimer.Dispose();
                _animTimer = null;
            }
            _loaderFont?.Dispose();
            _loaderFont = null;
        }
        base.Dispose(disposing);
    }

    private static void RoundBadge(Control c)
    {
        if (c.Width <= 0 || c.Height <= 0) return;
        using var gp = new GraphicsPath();
        gp.AddEllipse(0, 0, c.Width, c.Height);
        var old = c.Region;
        c.Region = new Region(gp);
        old?.Dispose();
    }

    private BufferedTableLayoutPanel BuildRulesCard(string? heading, IReadOnlyList<WorkflowGuideRule> rules)
    {
        var card = new BufferedTableLayoutPanel
        {
            BackColor = _palette.Tint80,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(20, 14, 16, 14),
            Margin = new Padding(0, 0, 0, 12),
            ColumnCount = 1
        };
        card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        card.Paint += (_, e) =>
        {
            using (var bar = new SolidBrush(_palette.Base))
                e.Graphics.FillRectangle(bar, 0, 0, 4, card.Height);
            using var pen = new Pen(_palette.SubTopic40);
            e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
        };

        var labels = new List<Label>();
        void AddRow(Label l)
        {
            card.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            card.Controls.Add(l, 0, card.RowStyles.Count - 1);
            labels.Add(l);
        }

        if (!string.IsNullOrWhiteSpace(heading))
        {
            var head = Wrap(heading, new Font("Segoe UI", 11f, FontStyle.Bold), _palette.Dark50);
            head.Margin = new Padding(0, 0, 0, 8);
            AddRow(head);
        }

        foreach (var rule in rules)
        {
            var n = Wrap(rule.Title, new Font("Segoe UI", 9.5f, FontStyle.Bold), _palette.Dark50);
            n.Margin = new Padding(0, 4, 0, 2);
            AddRow(n);
            var b = Wrap(rule.Body);
            b.Margin = new Padding(0, 0, 0, 4);
            AddRow(b);
        }

        _cardWidthAppliers.Add(w =>
        {
            LockWidth(card, w);
            int textWidth = Math.Max(140, w - card.Padding.Horizontal);
            foreach (var l in labels) l.MaximumSize = new Size(textWidth, 0);
        });
        return card;
    }
}
