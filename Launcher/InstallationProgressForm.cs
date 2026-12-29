namespace SKSB_App.Launcher;

public enum StartupPromptAction { Retry, ContinueOffline, Close, KillExcel }

public class InstallationProgressForm : Form
{
    private const int ContentWidthLogical = 432;

    private readonly TableLayoutPanel _layout;
    private readonly TableLayoutPanel _header;
    private readonly PictureBox _picIcon;
    private readonly Label _lblTitle;
    private readonly Label _lblSubtitle;
    private readonly Label _lblStatus;
    private readonly ProgressBar _progressBar;
    private readonly TextBox _txtLog;

    private readonly TableLayoutPanel _pnlNotice;
    private readonly Panel _noticeAccent;
    private readonly TableLayoutPanel _noticeContent;
    private readonly Label _lblNoticeTitle;
    private readonly Label _lblNoticeBody;

    private readonly FlowLayoutPanel _pnlActions;
    private readonly Button _btnPrimary;
    private readonly Button _btnSecondary;
    private readonly Button _btnTertiary;

    private readonly List<Font> _fonts = new();
    private Icon? _windowIcon;
    private Bitmap? _headerBitmap;
    private TaskCompletionSource<StartupPromptAction>? _promptTcs;

    private static Icon? LoadThemeAwareIcon()
    {
        try
        {
            object? v = Microsoft.Win32.Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "SystemUsesLightTheme", 1);
            string name = v is int i && i == 0 ? "SKSB_Icon_DarkMode.ico" : "SKSB_Icon_LightMode.ico";
            using var stream = System.Reflection.Assembly.GetExecutingAssembly().GetManifestResourceStream(name);
            return stream == null ? null : new Icon(stream);
        }
        catch
        {
            return null;
        }
    }

    private Font MakeFont(string family, float size, FontStyle style = FontStyle.Regular)
    {
        var f = new Font(family, size, style);
        _fonts.Add(f);
        return f;
    }

    private static Button MakeButton(Font font, Color back, Color fore, Color? border)
    {
        var b = new Button
        {
            Font = font,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlatStyle = FlatStyle.Flat,
            BackColor = back,
            ForeColor = fore,
            UseVisualStyleBackColor = false,
            Cursor = Cursors.Hand,
            Padding = new Padding(10, 3, 10, 3),
            Margin = new Padding(8, 0, 0, 0)
        };
        if (border.HasValue) { b.FlatAppearance.BorderColor = border.Value; b.FlatAppearance.BorderSize = 1; }
        else b.FlatAppearance.BorderSize = 0;
        return b;
    }

    public InstallationProgressForm()
    {
        SuspendLayout();
        Text = "SKSB Operations Hub";
        _windowIcon = LoadThemeAwareIcon();
        if (_windowIcon != null) Icon = _windowIcon;
        Font = new Font("Segoe UI", 9f, FontStyle.Regular);
        _fonts.Add(Font);
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ControlBox = false;
        ShowInTaskbar = true;
        BackColor = Color.White;

        var fTitle = MakeFont("Segoe UI", 11f, FontStyle.Bold);
        var fSub = MakeFont("Segoe UI", 9f);
        var fBold = MakeFont("Segoe UI", 9f, FontStyle.Bold);
        var fLog = MakeFont("Consolas", 8.5f);

        _layout = new TableLayoutPanel
        {
            ColumnCount = 1,
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = Padding.Empty
        };

        // Header: icon + title/subtitle
        _header = new TableLayoutPanel
        {
            ColumnCount = 2,
            RowCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 0, 0, 14)
        };
        _header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        if (_windowIcon != null)
        {
            try { _headerBitmap = _windowIcon.ToBitmap(); } catch { _headerBitmap = null; }
        }
        _picIcon = new PictureBox
        {
            Size = new Size(32, 32),
            SizeMode = PictureBoxSizeMode.Zoom,
            Image = _headerBitmap,
            Margin = new Padding(0, 0, 12, 0),
            Anchor = AnchorStyles.Left
        };

        var titleStack = new TableLayoutPanel
        {
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = Padding.Empty
        };
        _lblTitle = new Label
        {
            Text = "Starting SKSB Operations Hub...",
            Font = fTitle,
            ForeColor = Color.FromArgb(30, 41, 59),
            AutoSize = true,
            Margin = Padding.Empty
        };
        _lblSubtitle = new Label
        {
            Text = "Preparing...",
            Font = fSub,
            ForeColor = Color.FromArgb(100, 116, 139),
            AutoSize = true,
            Margin = new Padding(0, 1, 0, 0)
        };
        titleStack.Controls.Add(_lblTitle);
        titleStack.Controls.Add(_lblSubtitle);
        _header.Controls.Add(_picIcon, 0, 0);
        _header.Controls.Add(titleStack, 1, 0);

        _lblStatus = new Label
        {
            Text = "Initializing...",
            Font = fSub,
            ForeColor = Color.FromArgb(51, 65, 85),
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 6)
        };

        _progressBar = new ProgressBar
        {
            Style = ProgressBarStyle.Marquee,
            MarqueeAnimationSpeed = 30,
            Margin = new Padding(0, 0, 0, 12)
        };

        _txtLog = new TextBox
        {
            ReadOnly = true,
            Multiline = true,
            WordWrap = true,
            ScrollBars = ScrollBars.Vertical,
            TabStop = false,
            BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.FromArgb(248, 250, 252),
            ForeColor = Color.FromArgb(51, 65, 85),
            Font = fLog,
            Margin = new Padding(0, 0, 0, 12)
        };

        // Notice panel (hidden by default)
        _pnlNotice = new TableLayoutPanel
        {
            ColumnCount = 2,
            RowCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = Color.FromArgb(254, 243, 199),
            Margin = new Padding(0, 0, 0, 12),
            Visible = false
        };
        _pnlNotice.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 4));
        _pnlNotice.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _noticeAccent = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(217, 119, 6), Margin = Padding.Empty };
        _noticeContent = new TableLayoutPanel
        {
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = Padding.Empty,
            Padding = new Padding(10, 8, 10, 10)
        };
        _lblNoticeTitle = new Label
        {
            Font = fBold,
            ForeColor = Color.FromArgb(146, 64, 14),
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4)
        };
        _lblNoticeBody = new Label
        {
            Font = fSub,
            ForeColor = Color.FromArgb(120, 53, 15),
            AutoSize = true,
            Margin = Padding.Empty
        };
        _noticeContent.Controls.Add(_lblNoticeTitle);
        _noticeContent.Controls.Add(_lblNoticeBody);
        _pnlNotice.Controls.Add(_noticeAccent, 0, 0);
        _pnlNotice.Controls.Add(_noticeContent, 1, 0);

        // Actions (hidden by default)
        _pnlActions = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = Padding.Empty,
            Visible = false
        };
        _btnPrimary = MakeButton(fBold, Color.FromArgb(29, 78, 216), Color.White, null);
        _btnSecondary = MakeButton(fSub, Color.FromArgb(241, 245, 249), Color.FromArgb(51, 65, 85), Color.FromArgb(203, 213, 225));
        _pnlActions.Controls.Add(_btnPrimary);   // rightmost
        _pnlActions.Controls.Add(_btnSecondary);
        _btnTertiary = MakeButton(fSub, Color.FromArgb(254, 226, 226), Color.FromArgb(153, 27, 27), Color.FromArgb(220, 38, 38));
        _btnTertiary.Visible = false;
        _pnlActions.Controls.Add(_btnTertiary);

        _layout.Controls.Add(_header);
        _layout.Controls.Add(_lblStatus);
        _layout.Controls.Add(_progressBar);
        _layout.Controls.Add(_txtLog);
        _layout.Controls.Add(_pnlNotice);
        _layout.Controls.Add(_pnlActions);
        Controls.Add(_layout);

        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        ResumeLayout(false);
        PerformLayout();
    }

    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        FitClientSizeToLayout();
        CenterToScreen();
        Activate();
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _promptTcs?.TrySetResult(StartupPromptAction.Close);
        _picIcon.Image = null;
        _headerBitmap?.Dispose();
        _headerBitmap = null;
        _windowIcon?.Dispose();
        _windowIcon = null;
        foreach (var f in _fonts) { try { f.Dispose(); } catch { } }
        _fonts.Clear();
        base.OnFormClosed(e);
    }

    protected override void OnDpiChanged(DpiChangedEventArgs e)
    {
        base.OnDpiChanged(e);
        FitClientSizeToLayout();
    }

    private void FitClientSizeToLayout()
    {
        int contentWidth = LogicalToDeviceUnits(ContentWidthLogical);
        Padding = new Padding(LogicalToDeviceUnits(24), LogicalToDeviceUnits(20), LogicalToDeviceUnits(24), LogicalToDeviceUnits(20));

        _picIcon.Size = new Size(LogicalToDeviceUnits(32), LogicalToDeviceUnits(32));
        _lblStatus.MaximumSize = new Size(contentWidth, 0);
        _progressBar.Size = new Size(contentWidth, LogicalToDeviceUnits(14));
        _progressBar.MinimumSize = _progressBar.Size;
        _txtLog.Size = new Size(contentWidth, LogicalToDeviceUnits(145));
        _txtLog.MinimumSize = _txtLog.Size;

        int accent = LogicalToDeviceUnits(4);
        _pnlNotice.ColumnStyles[0].Width = accent;
        _lblNoticeBody.MaximumSize = new Size(contentWidth - accent - _noticeContent.Padding.Horizontal, 0);
        _lblNoticeTitle.MaximumSize = _lblNoticeBody.MaximumSize;
        _pnlNotice.MinimumSize = new Size(contentWidth, 0);
        _pnlNotice.MaximumSize = new Size(contentWidth, 0);

        _pnlActions.MinimumSize = new Size(contentWidth, 0);
        _pnlActions.MaximumSize = new Size(contentWidth, 0);
        _header.MaximumSize = new Size(contentWidth, 0);

        _layout.PerformLayout();
        Size pref = _layout.GetPreferredSize(new Size(contentWidth, 0));
        ClientSize = new Size(contentWidth + Padding.Horizontal, pref.Height + Padding.Vertical);
    }

    private readonly List<Action> _pendingUi = new();

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        Action[] pending;
        lock (_pendingUi) { pending = _pendingUi.ToArray(); _pendingUi.Clear(); }
        if (pending.Length == 0) return;
        try
        {
            BeginInvoke(() =>
            {
                foreach (var a in pending) { try { a(); } catch { } }
            });
        }
        catch (InvalidOperationException) { }
    }

    private bool TryMarshal(Action action)
    {
        if (IsDisposed) return true; // swallow: nothing to update
        if (!IsHandleCreated)
        {
            lock (_pendingUi) _pendingUi.Add(action); // replay in OnHandleCreated so early updates aren't dropped
            return true;
        }
        if (InvokeRequired)
        {
            try { BeginInvoke(action); } catch (InvalidOperationException) { }
            return true;
        }
        return false;
    }

    public void SetTitle(string title)
    {
        if (TryMarshal(() => SetTitle(title))) return;
        _lblTitle.Text = title;
    }

    public void SetSubtitle(string subtitle)
    {
        if (TryMarshal(() => SetSubtitle(subtitle))) return;
        _lblSubtitle.Text = subtitle;
    }

    public void SetIndeterminate()
    {
        if (TryMarshal(SetIndeterminate)) return;
        if (_progressBar.Style != ProgressBarStyle.Marquee)
            _progressBar.Style = ProgressBarStyle.Marquee;
        _progressBar.MarqueeAnimationSpeed = 30;
    }

    public void SetProgress(int percent)
    {
        if (TryMarshal(() => SetProgress(percent))) return;
        int p = Math.Clamp(percent, 0, 100);
        if (_progressBar.Style != ProgressBarStyle.Continuous)
        {
            _progressBar.MarqueeAnimationSpeed = 0;
            _progressBar.Style = ProgressBarStyle.Continuous;
        }
        _progressBar.Value = p;
    }

    public void AppendLog(string message)
    {
        if (TryMarshal(() => AppendLog(message))) return;
        _txtLog.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}{System.Environment.NewLine}");
        _txtLog.SelectionStart = _txtLog.TextLength;
        _txtLog.ScrollToCaret();
    }

    public void UpdateStatus(string message, bool log = true)
    {
        if (TryMarshal(() => UpdateStatus(message, log))) return;
        _lblStatus.Text = message;
        if (log) AppendLog(message);
        FitClientSizeToLayout();
    }

    /// <summary>
    /// Shows the notice + action bar and awaits the user's choice. Must be called from the UI thread
    /// (or it marshals itself). Hides the notice/actions again unless the chosen action is Close.
    /// </summary>
    public Task<StartupPromptAction> ShowPromptAsync(string title, string body, bool isError, bool showRetry,
        string secondaryText, StartupPromptAction secondaryAction, string primaryText = "Retry Connection",
        string? tertiaryText = null, StartupPromptAction tertiaryAction = StartupPromptAction.KillExcel)
    {
        if (IsDisposed) return Task.FromResult(StartupPromptAction.Close);
        if (InvokeRequired)
            return (Task<StartupPromptAction>)Invoke(new Func<Task<StartupPromptAction>>(
                () => ShowPromptAsync(title, body, isError, showRetry, secondaryText, secondaryAction, primaryText, tertiaryText, tertiaryAction)));

        _promptTcs?.TrySetResult(StartupPromptAction.Close);
        var tcs = new TaskCompletionSource<StartupPromptAction>(TaskCreationOptions.RunContinuationsAsynchronously);
        _promptTcs = tcs;

        Color bg = isError ? Color.FromArgb(254, 226, 226) : Color.FromArgb(254, 243, 199);
        Color accent = isError ? Color.FromArgb(220, 38, 38) : Color.FromArgb(217, 119, 6);
        Color titleFore = isError ? Color.FromArgb(153, 27, 27) : Color.FromArgb(146, 64, 14);
        Color bodyFore = isError ? Color.FromArgb(153, 27, 27) : Color.FromArgb(120, 53, 15);
        _pnlNotice.BackColor = bg;
        _noticeAccent.BackColor = accent;
        _lblNoticeTitle.ForeColor = titleFore;
        _lblNoticeBody.ForeColor = bodyFore;
        _lblNoticeTitle.Text = title;
        _lblNoticeBody.Text = body;

        // Primary = Retry (rightmost), secondary = alternative choice.
        _btnPrimary.Text = primaryText;
        _btnPrimary.Visible = showRetry;
        _btnSecondary.Text = secondaryText;

        _btnPrimary.Click -= OnPrimaryClick;
        _btnSecondary.Click -= OnSecondaryClick;
        _btnTertiary.Click -= OnTertiaryClick;
        _secondaryAction = secondaryAction;
        _tertiaryAction = tertiaryAction;
        _btnPrimary.Click += OnPrimaryClick;
        _btnSecondary.Click += OnSecondaryClick;
        if (!string.IsNullOrEmpty(tertiaryText))
        {
            _btnTertiary.Text = tertiaryText;
            _btnTertiary.Visible = true;
            _btnTertiary.Click += OnTertiaryClick;
        }
        else _btnTertiary.Visible = false;

        _progressBar.MarqueeAnimationSpeed = 0;
        SetProgress(0);

        _pnlNotice.Visible = true;
        _pnlActions.Visible = true;
        FitClientSizeToLayout();
        Activate();

        return AwaitPromptAsync(tcs.Task);
    }

    private StartupPromptAction _secondaryAction = StartupPromptAction.Close;

    private void OnPrimaryClick(object? s, EventArgs e) => _promptTcs?.TrySetResult(StartupPromptAction.Retry);
    private void OnSecondaryClick(object? s, EventArgs e) => _promptTcs?.TrySetResult(_secondaryAction);
    private StartupPromptAction _tertiaryAction = StartupPromptAction.KillExcel;
    private void OnTertiaryClick(object? s, EventArgs e) => _promptTcs?.TrySetResult(_tertiaryAction);

    private async Task<StartupPromptAction> AwaitPromptAsync(Task<StartupPromptAction> task)
    {
        var result = await task;
        _btnPrimary.Click -= OnPrimaryClick;
        _btnSecondary.Click -= OnSecondaryClick;
        _btnTertiary.Click -= OnTertiaryClick;
        if (result != StartupPromptAction.Close && !IsDisposed)
        {
            _pnlNotice.Visible = false;
            _pnlActions.Visible = false;
            FitClientSizeToLayout();
        }
        return result;
    }
}
