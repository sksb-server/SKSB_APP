namespace SKSB_App.Portal;

using System.Text;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.Localization;

/// <summary>SKSB Assistant: multi-turn AI chat + file upload window. Never touches Excel; hands off to Managers via pending display intents.</summary>
public sealed class PortalSearchWindow : Form
{
    private static readonly string[] ManagerChoices = { "project", "claim", "vehicle", "staff", "schedule" };

    private static readonly Color Indigo = Color.FromArgb(79, 70, 229);
    private static readonly Color IndigoDark = Color.FromArgb(67, 56, 202);
    private static readonly Color DangerRed = Color.FromArgb(220, 38, 38);
    private static readonly Color DangerRedDark = Color.FromArgb(185, 28, 28);
    private static readonly Color IndigoSoft = Color.FromArgb(238, 242, 255);
    private static readonly Color IndigoBorder = Color.FromArgb(199, 210, 254);
    private static readonly Color BorderGray = Color.FromArgb(226, 232, 240);
    private static readonly Color Canvas = Color.FromArgb(248, 250, 252);
    private static readonly Color Ink = Color.FromArgb(30, 41, 59);
    private static readonly Color Muted = Color.FromArgb(100, 116, 139);

    private static readonly Dictionary<string, Color> ManagerAccent = new()
    {
        ["schedule"] = Color.FromArgb(0xF3, 0xA4, 0x47),
        ["project"] = Color.FromArgb(0xA5, 0xB5, 0x92),
        ["staff"] = Color.FromArgb(0x80, 0x9E, 0xC2),
        ["vehicle"] = Color.FromArgb(0xE7, 0xBC, 0x29),
        ["claim"] = Color.FromArgb(0x9C, 0x85, 0xC0)
    };

    private const TextFormatFlags MeasureFlags =
        TextFormatFlags.WordBreak | TextFormatFlags.NoPadding | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPrefix;

    private readonly int _userId;
    private readonly string? _username;
    private readonly Action<string> _launchManager;
    private CancellationTokenSource? _cts;
    private int _opId;

    private Guid _sessionId = Guid.NewGuid();
    private int _turnIndex;
    private readonly List<AiChatTurn> _history = new();
    private bool _busy;

    private readonly ToolTip _tip = new();
    private readonly Font _fBody = new("Segoe UI", 9.5f);
    private readonly Font _fMeta = new("Segoe UI", 8f);
    private readonly Font _fMetaBold = new("Segoe UI", 8f, FontStyle.Bold);
    private readonly Font _fTitle = new("Segoe UI", 12f, FontStyle.Bold);
    private readonly Font _fInput = new("Segoe UI", 10f);
    private Bitmap? _headerIcon;

    private readonly ThreadPanel _thread = new();
    private readonly BufferedPanel _composerCard = new();
    private readonly TextBox _txtInput = new();
    private readonly Label _lblPlaceholder = new();
    private readonly Button _btnAttach = new();
    private Button _btnSend = null!;
    private Button _btnNewChat = null!;
    private Button _btnUploadHeader = null!;

    private readonly List<ThreadItem> _items = new();
    private ThreadItem? _thinking;
    private Label? _thinkingLabel;
    private ThreadItem? _welcome;
    private UploadCard? _activeUpload;

    public PortalSearchWindow(int userId, Action<string> launchManager, Icon? icon = null, string? username = null)
    {
        _userId = userId;
        _launchManager = launchManager;
        _username = username;

        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9f);
        BackColor = Canvas;
        StartPosition = FormStartPosition.CenterParent;
        ShowInTaskbar = false;
        Text = Loc.T("aiSearch.assistantTitle");
        Size = new Size(720, 720);
        MinimumSize = new Size(480, 480);
        KeyPreview = true;
        if (icon != null) Icon = icon;
        _headerIcon = LoadHeaderIcon(icon);

        BuildUi();
        AddWelcome();
    }

    private int S(int v) => (int)Math.Round(v * DeviceDpi / 96.0);

    private static string Norm(string? s) => (s ?? string.Empty).Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", Environment.NewLine);

    private static string ManagerDisplay(string key)
        => key.Length == 0 ? key : char.ToUpperInvariant(key[0]) + key[1..] + " Manager";

    // =========================================================================
    // Small types
    // =========================================================================
    private sealed class BufferedPanel : Panel
    {
        public BufferedPanel() { DoubleBuffered = true; ResizeRedraw = true; }
    }

    private sealed class ThreadPanel : FlowLayoutPanel
    {
        public ThreadPanel()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.Selectable, true);
            TabStop = true;
        }
    }

    private sealed class ThreadItem
    {
        public ThreadItem(Control root, Func<int, int> layout) { Root = root; Layout = layout; }
        public Control Root { get; }
        public Func<int, int> Layout { get; }
    }

    private sealed class UploadCard
    {
        public string FilePath = string.Empty;
        public ThreadItem Item = null!;
        public TextBox Status = null!;
        public ComboBox Manager = null!;
        public TextBox Folder = null!;
        public Button Upload = null!;
        public readonly StringBuilder Sb = new();
        public string? EntityId;
        public string? TargetDate;

        public void SetEnabled(bool on) { Manager.Enabled = on; Folder.Enabled = on; Upload.Enabled = on; }
    }

    // =========================================================================
    // UI shell
    // =========================================================================
    private Bitmap? LoadHeaderIcon(Icon? icon)
    {
        try
        {
            using var s = typeof(PortalSearchWindow).Assembly.GetManifestResourceStream("SKSB_Icon_LightMode.png");
            if (s != null)
            {
                using var tmp = new Bitmap(s);
                return new Bitmap(tmp);
            }
        }
        catch { }
        try { return icon?.ToBitmap(); } catch { return null; }
    }

    private Button MakeButton(string text, Color back, Color fore, Color border, Color hover, bool bold = false)
    {
        var b = new Button
        {
            Text = text,
            FlatStyle = FlatStyle.Flat,
            BackColor = back,
            ForeColor = fore,
            Cursor = Cursors.Hand,
            UseMnemonic = false,
            Font = bold ? new Font(_fBody, FontStyle.Bold) : _fBody
        };
        b.FlatAppearance.BorderColor = border;
        b.FlatAppearance.BorderSize = border == Color.Empty || border == back ? 0 : 1;
        b.FlatAppearance.MouseOverBackColor = hover;
        int w = TextRenderer.MeasureText(text, b.Font).Width + S(28);
        b.Size = new Size(Math.Max(w, S(72)), S(32));
        return b;
    }

    private void BuildUi()
    {
        // ---- Header ----
        var header = new BufferedPanel { Dock = DockStyle.Top, Height = S(58), BackColor = Color.White };
        header.Paint += (s, e) =>
        {
            using var pen = new Pen(BorderGray);
            e.Graphics.DrawLine(pen, 0, header.Height - 1, header.Width, header.Height - 1);
        };
        var hdrTable = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, BackColor = Color.White, Padding = new Padding(S(14), 0, S(12), 0) };
        hdrTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        hdrTable.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        hdrTable.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        var left = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, FlowDirection = FlowDirection.LeftToRight, BackColor = Color.White, Margin = new Padding(0) };
        if (_headerIcon != null)
            left.Controls.Add(new PictureBox { Image = _headerIcon, SizeMode = PictureBoxSizeMode.Zoom, Size = new Size(S(32), S(32)), Margin = new Padding(0, 0, S(10), 0), Anchor = AnchorStyles.Left });
        left.Controls.Add(new Label { Text = Loc.T("aiSearch.assistantTitle"), Font = _fTitle, ForeColor = Ink, AutoSize = true, UseMnemonic = false, Margin = new Padding(0, 0, S(8), 0), Anchor = AnchorStyles.Left });
        left.Controls.Add(new Label
        {
            Text = Loc.T("aiSearch.assistantBadge"),
            Font = _fMetaBold,
            ForeColor = Indigo,
            BackColor = IndigoSoft,
            AutoSize = true,
            Padding = new Padding(S(6), S(2), S(6), S(2)),
            Margin = new Padding(0),
            Anchor = AnchorStyles.Left
        });

        var right = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = false, FlowDirection = FlowDirection.LeftToRight, BackColor = Color.White, Margin = new Padding(0) };
        _btnUploadHeader = MakeButton(Loc.T("aiSearch.uploadFile"), Color.White, Indigo, BorderGray, IndigoSoft);
        _btnUploadHeader.Margin = new Padding(0, 0, S(8), 0);
        _btnUploadHeader.Anchor = AnchorStyles.Left;
        _btnUploadHeader.Click += (s, e) => PickAndUpload();
        _btnNewChat = MakeButton(Loc.T("aiSearch.newChat"), Color.White, Color.FromArgb(51, 65, 85), BorderGray, IndigoSoft);
        _btnNewChat.Margin = new Padding(0);
        _btnNewChat.Anchor = AnchorStyles.Left;
        _btnNewChat.Click += (s, e) => NewChat();
        right.Controls.Add(_btnUploadHeader);
        right.Controls.Add(_btnNewChat);

        hdrTable.Controls.Add(left, 0, 0);
        hdrTable.Controls.Add(right, 1, 0);
        header.Controls.Add(hdrTable);

        // ---- Thread ----
        _thread.Dock = DockStyle.Fill;
        _thread.BackColor = Canvas;
        _thread.FlowDirection = FlowDirection.TopDown;
        _thread.WrapContents = false;
        _thread.AutoScroll = true;
        _thread.Padding = new Padding(S(12), S(12), S(12), S(4));
        _thread.SizeChanged += (s, e) => RelayoutAll();
        _thread.Click += (s, e) => _thread.Focus();

        // ---- Composer ----
        var composer = new Panel { Dock = DockStyle.Bottom, Height = S(88), BackColor = Canvas, Padding = new Padding(S(12), S(6), S(12), S(12)) };
        _composerCard.Dock = DockStyle.Fill;
        _composerCard.BackColor = Color.White;
        _composerCard.Padding = new Padding(S(6));
        _composerCard.Paint += (s, e) =>
        {
            using var pen = new Pen(_txtInput.Focused ? Indigo : BorderGray, _txtInput.Focused ? 2f : 1f);
            var r = _composerCard.ClientRectangle;
            r.Width -= 1; r.Height -= 1;
            e.Graphics.DrawRectangle(pen, r);
        };

        _txtInput.Dock = DockStyle.Fill;
        _txtInput.Multiline = true;
        _txtInput.AcceptsReturn = true;
        _txtInput.WordWrap = true;
        _txtInput.BorderStyle = BorderStyle.None;
        _txtInput.BackColor = Color.White;
        _txtInput.ForeColor = Ink;
        _txtInput.Font = _fInput;
        _txtInput.ScrollBars = ScrollBars.Vertical;
        _txtInput.Enter += (s, e) => { UpdateInputPlaceholder(); _composerCard.Invalidate(); };
        _txtInput.GotFocus += (s, e) => { UpdateInputPlaceholder(); _composerCard.Invalidate(); };
        _txtInput.Leave += (s, e) => { UpdateInputPlaceholder(); _composerCard.Invalidate(); };
        _txtInput.LostFocus += (s, e) => { UpdateInputPlaceholder(); _composerCard.Invalidate(); };
        _txtInput.TextChanged += (s, e) => UpdateInputPlaceholder();
        _txtInput.KeyDown += (s, e) =>
        {
            if (e.KeyCode != Keys.Enter || e.Shift) return;
            e.Handled = e.SuppressKeyPress = true;
            SendFromComposer();
        };

        _lblPlaceholder.Text = Loc.T("aiSearch.followUpPlaceholder");
        _lblPlaceholder.ForeColor = Color.FromArgb(148, 163, 184);
        _lblPlaceholder.BackColor = Color.White;
        _lblPlaceholder.Font = _fInput;
        _lblPlaceholder.AutoSize = false;
        _lblPlaceholder.AutoEllipsis = true;
        _lblPlaceholder.UseMnemonic = false;
        _lblPlaceholder.Location = new Point(S(2), S(2));
        _lblPlaceholder.Size = new Size(S(300), S(22));
        _lblPlaceholder.Cursor = Cursors.IBeam;
        _composerCard.Cursor = Cursors.IBeam;
        void FocusInput()
        {
            _lblPlaceholder.Visible = false;
            _txtInput.Select();
            _txtInput.Focus();
            _composerCard.Invalidate();
        }
        _lblPlaceholder.MouseDown += (s, e) => FocusInput();
        _composerCard.MouseDown += (s, e) => FocusInput();
        _txtInput.Controls.Add(_lblPlaceholder);
        _txtInput.SizeChanged += (s, e) => _lblPlaceholder.Width = Math.Max(S(40), _txtInput.ClientSize.Width - S(6));

        _btnAttach.Dock = DockStyle.Left;
        _btnAttach.Width = S(38);
        _btnAttach.FlatStyle = FlatStyle.Flat;
        _btnAttach.BackColor = Color.White;
        _btnAttach.FlatAppearance.BorderSize = 0;
        _btnAttach.FlatAppearance.MouseOverBackColor = IndigoSoft;
        _btnAttach.Cursor = Cursors.Hand;
        _btnAttach.Paint += (s, e) => PortalSearchBar.DrawPaperclip(e.Graphics, _btnAttach.ClientRectangle, Muted);
        _btnAttach.Click += (s, e) => PickAndUpload();
        _tip.SetToolTip(_btnAttach, Loc.T("aiSearch.uploadTooltip"));

        _btnSend = MakeButton(Loc.T("aiSearch.send"), Indigo, Color.White, Color.Empty, IndigoDark, bold: true);
        _btnSend.Dock = DockStyle.Right;
        _btnSend.Width = S(84);
        _btnSend.Cursor = Cursors.Hand;
        _btnSend.Click += (s, e) => { if (_busy) CancelActiveRequest(); else SendFromComposer(); };

        _composerCard.Controls.Add(_txtInput);
        _composerCard.Controls.Add(_btnAttach);
        _composerCard.Controls.Add(_btnSend);
        composer.Controls.Add(_composerCard);

        // Fill first, then Bottom, then Top (last added docks first).
        Controls.Add(_thread);
        Controls.Add(composer);
        Controls.Add(header);

        // Drag & drop of files anywhere on the window.
        foreach (var c in new Control[] { this, _thread, header, composer, _composerCard, _txtInput })
        {
            c.AllowDrop = true;
            c.DragEnter += (s, e) => e.Effect = e.Data?.GetDataPresent(DataFormats.FileDrop) == true && !_busy ? DragDropEffects.Copy : DragDropEffects.None;
            c.DragDrop += (s, e) =>
            {
                if (_busy || e.Data?.GetData(DataFormats.FileDrop) is not string[] paths) return;
                string? first = paths.FirstOrDefault(File.Exists);
                if (first != null) StartFileUpload(first);
            };
        }

        KeyDown += (s, e) => { if (e.KeyCode == Keys.Escape) Close(); };
        Shown += (s, e) => _txtInput.Focus();
    }

    // =========================================================================
    // Thread management
    // =========================================================================
    private int ThreadAvail()
        => _thread.Width - _thread.Padding.Horizontal - SystemInformation.GetVerticalScrollBarWidthForDpi(DeviceDpi) - S(2);

    private void RelayoutAll()
    {
        int avail = ThreadAvail();
        if (avail < S(200)) return;
        _thread.SuspendLayout();
        foreach (var it in _items)
        {
            int h = it.Layout(avail);
            it.Root.Size = new Size(avail, h);
        }
        _thread.ResumeLayout(true);
    }

    private void AddItem(ThreadItem it)
    {
        _items.Add(it);
        _thread.Controls.Add(it.Root);
        RelayoutAll();
        ScrollTo(it.Root);
    }

    private void RemoveItem(ThreadItem? it)
    {
        if (it == null) return;
        _items.Remove(it);
        _thread.Controls.Remove(it.Root);
        it.Root.Dispose();
    }

    private void ScrollTo(Control c)
    {
        if (!IsHandleCreated) return;
        BeginInvoke(new Action(() =>
        {
            if (IsDisposed || c.IsDisposed) return;
            try { _thread.PerformLayout(); _thread.ScrollControlIntoView(c); } catch { }
        }));
    }

    private void ScrollThread(int delta)
    {
        int cur = -_thread.AutoScrollPosition.Y;
        _thread.AutoScrollPosition = new Point(0, Math.Max(0, cur - delta));
    }

    private static int MeasureH(string text, Font f, int width)
        => TextRenderer.MeasureText(Norm(text), f, new Size(Math.Max(20, width), int.MaxValue / 4), MeasureFlags).Height;

    private BufferedPanel NewCardRoot()
    {
        var root = new BufferedPanel { BackColor = Color.White, Margin = new Padding(0, 0, 0, S(10)) };
        root.Paint += (s, e) =>
        {
            using var pen = new Pen(BorderGray);
            e.Graphics.DrawRectangle(pen, 0, 0, root.Width - 1, root.Height - 1);
            using var br = new SolidBrush(Indigo);
            e.Graphics.FillRectangle(br, 0, 0, S(4), root.Height);
        };
        return root;
    }

    private TextBox NewSelectableText(string text)
    {
        var tb = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            BorderStyle = BorderStyle.None,
            WordWrap = true,
            BackColor = Color.White,
            ForeColor = Ink,
            Font = _fBody,
            ScrollBars = ScrollBars.None,
            TabStop = false,
            Text = Norm(text)
        };
        tb.MouseWheel += (s, e) => ScrollThread(e.Delta);
        return tb;
    }

    private Label NewHeaderLabel(string text, Color back)
        => new() { Text = text, AutoSize = true, Font = _fMetaBold, ForeColor = Indigo, BackColor = back, UseMnemonic = false };

    // ---- Welcome ----
    private void AddWelcome()
    {
        _welcome = BuildAssistantCard(Loc.T("aiSearch.welcomeMessage"), null, Array.Empty<GatekeeperQuickSearchHit>());
        AddItem(_welcome);
    }

    private void RemoveWelcome()
    {
        if (_welcome == null) return;
        RemoveItem(_welcome);
        _welcome = null;
    }

    // ---- User bubble ----
    private void AddUserBubble(string text)
    {
        var root = new BufferedPanel { BackColor = Canvas, Margin = new Padding(0, 0, 0, S(10)) };
        var hdr = new Label { Text = $"{Loc.T("aiSearch.you")} · {DateTime.Now:HH:mm}", AutoSize = true, Font = _fMeta, ForeColor = Muted, BackColor = Canvas, UseMnemonic = false };
        var bubble = new BufferedPanel { BackColor = IndigoSoft };
        bubble.Paint += (s, e) =>
        {
            using var pen = new Pen(IndigoBorder);
            e.Graphics.DrawRectangle(pen, 0, 0, bubble.Width - 1, bubble.Height - 1);
        };
        var body = new Label { Text = Norm(text), AutoSize = false, Font = _fBody, ForeColor = Ink, BackColor = IndigoSoft, UseMnemonic = false };
        bubble.Controls.Add(body);
        root.Controls.Add(hdr);
        root.Controls.Add(bubble);

        int Layout(int avail)
        {
            int pad = S(12);
            int maxW = Math.Max(S(220), (int)(avail * 0.8));
            var sz = body.GetPreferredSize(new Size(Math.Max(S(20), maxW - 2 * pad), 0));
            body.Location = new Point(pad, pad);
            body.Size = new Size(sz.Width + S(2), sz.Height + S(2));
            bubble.Size = new Size(body.Width + 2 * pad, body.Height + 2 * pad);
            var hs = hdr.PreferredSize;
            hdr.Location = new Point(Math.Max(0, avail - hs.Width), 0);
            bubble.Location = new Point(Math.Max(0, avail - bubble.Width), hs.Height + S(3));
            return bubble.Bottom;
        }
        AddItem(new ThreadItem(root, Layout));
    }

    // ---- Assistant card ----
    private void LaunchAction(AiDisplayAction a)
    {
        try { AiManagerDisplayDispatcher.WritePendingIntent(AttachChatHandoff(a)); } catch { }
        _launchManager(a.ManagerKey);
        try { if (!IsDisposed) Close(); } catch { }
    }

    private AiDisplayAction AttachChatHandoff(AiDisplayAction action)
    {
        if (_history.Count == 0) return action;
        return action with { ChatHandoff = new AiChatHandoff(_sessionId, _turnIndex, _history.ToList()) };
    }

    private ThreadItem BuildAssistantCard(string text, AiDisplayAction? action, IReadOnlyList<GatekeeperQuickSearchHit> related,
        AiPendingAction? pendingAction = null, AiCommandAction? commandAction = null)
    {
        var root = NewCardRoot();
        var hdr = NewHeaderLabel($"{Loc.T("aiSearch.assistantTitle")} · {DateTime.Now:HH:mm}", Color.White);
        var shownText = Norm(text);
        var txt = SKSB_App.Core.RuntimeUI.AiSearch.AiMarkdownText.Create(shownText, _fBody, Ink, Color.White);
        txt.MouseWheel += (s, e) => ScrollThread(e.Delta);
        root.Controls.Add(hdr);
        root.Controls.Add(txt);

        Button? btnAction = null;
        if (action != null && ManagerAccent.TryGetValue(action.ManagerKey, out var accent))
        {
            string label = string.Format(Loc.T("aiSearch.openSpecificManager"), ManagerDisplay(action.ManagerKey));
            btnAction = MakeButton(label, accent, Ink, Color.Empty, ControlPaint.Light(accent, 0.25f), bold: true);
            var captured = action;
            btnAction.Click += (s, e) => LaunchAction(captured);
            root.Controls.Add(btnAction);
        }

        Label? lblPending = null;
        Button? btnConfirm = null, btnCancel = null;
        if (pendingAction != null && string.Equals(pendingAction.ActionType, "post_comment", StringComparison.OrdinalIgnoreCase))
        {
            var captured = pendingAction;
            string mentions = captured.MentionedNames.Count > 0 ? " · @" + string.Join(" @", captured.MentionedNames) : string.Empty;
            lblPending = new Label
            {
                Text = $"Pending comment on {ManagerDisplay(captured.ManagerKey)}{mentions}",
                AutoSize = false, Font = _fBody, ForeColor = Ink, BackColor = Color.White, UseMnemonic = false
            };
            btnConfirm = MakeButton("Confirm & Post Comment", Color.FromArgb(22, 163, 74), Color.White, Color.Empty, Color.FromArgb(21, 128, 61), bold: true);
            btnCancel = MakeButton("Cancel", Color.White, Ink, BorderGray, IndigoSoft);
            var bc = btnConfirm; var bx = btnCancel; var lp = lblPending;
            bc.Click += async (s, e) =>
            {
                bc.Enabled = bx.Enabled = false;
                lp.Text = "Posting…";
                try
                {
                    var (ok, msg) = await AiServiceClient.PostCommentWithFallbackAsync(_userId, captured);
                    if (IsDisposed || Disposing) return;
                    lp.Text = ok ? "✓ Posted — " + msg : msg;
                    if (ok) bc.Text = "✓ Posted";
                    else bc.Enabled = bx.Enabled = true;
                }
                catch (Exception ex) { if (IsDisposed || Disposing) return; lp.Text = ex.Message; bc.Enabled = bx.Enabled = true; }
            };
            bx.Click += (s, e) => { bc.Enabled = bx.Enabled = false; lp.Text = "Cancelled"; };
            root.Controls.Add(lblPending);
            root.Controls.Add(btnConfirm);
            root.Controls.Add(btnCancel);
        }
        else if (pendingAction != null && string.Equals(pendingAction.ActionType, "reevaluate_files", StringComparison.OrdinalIgnoreCase))
        {
            var captured = pendingAction;
            string label = !string.IsNullOrWhiteSpace(captured.Body)
                ? captured.Body
                : $"Re-evaluate unmatched files in {ManagerDisplay(captured.ManagerKey)}"
                  + (captured.FileIds is { Count: > 0 } ? $" ({captured.FileIds.Count} file(s))" : string.Empty);
            lblPending = new Label
            {
                Text = label,
                AutoSize = false, Font = _fBody, ForeColor = Ink, BackColor = Color.White, UseMnemonic = false
            };
            btnConfirm = MakeButton("Confirm & Re-evaluate", Color.FromArgb(22, 163, 74), Color.White, Color.Empty, Color.FromArgb(21, 128, 61), bold: true);
            btnCancel = MakeButton("Cancel", Color.White, Ink, BorderGray, IndigoSoft);
            var bc = btnConfirm; var bx = btnCancel; var lp = lblPending;
            bc.Click += async (s, e) =>
            {
                bc.Enabled = bx.Enabled = false;
                lp.Text = "Queuing re-evaluation…";
                try
                {
                    var (ok, msg) = await AiServiceClient.ReevaluateFilesAsync(_userId, captured);
                    if (IsDisposed || Disposing) return;
                    lp.Text = ok ? "✓ " + msg : msg;
                    if (ok) bc.Text = "✓ Queued";
                    else bc.Enabled = bx.Enabled = true;
                }
                catch (Exception ex) { lp.Text = ex.Message; bc.Enabled = bx.Enabled = true; }
            };
            bx.Click += (s, e) => { bc.Enabled = bx.Enabled = false; lp.Text = "Cancelled"; };
            root.Controls.Add(lblPending);
            root.Controls.Add(btnConfirm);
            root.Controls.Add(btnCancel);
        }
        else if (pendingAction != null && string.Equals(pendingAction.ActionType, "issue_vpn", StringComparison.OrdinalIgnoreCase))
        {
            var captured = pendingAction;
            lblPending = new Label
            {
                Text = !string.IsNullOrWhiteSpace(captured.Body) ? captured.Body : "Generate a temporary 1-day VPN config",
                AutoSize = false, Font = _fBody, ForeColor = Ink, BackColor = Color.White, UseMnemonic = false
            };
            btnConfirm = MakeButton("Confirm & Generate VPN", Color.FromArgb(22, 163, 74), Color.White, Color.Empty, Color.FromArgb(21, 128, 61), bold: true);
            btnCancel = MakeButton("Cancel", Color.White, Ink, BorderGray, IndigoSoft);
            var bc = btnConfirm; var bx = btnCancel; var lp = lblPending;
            bc.Click += async (s, e) =>
            {
                bc.Enabled = bx.Enabled = false;
                lp.Text = "Generating VPN…";
                try
                {
                    var (ok, msg, filename, config) = await AiServiceClient.IssueVpnAsync(_userId);
                    if (IsDisposed || Disposing) return;
                    string? path = ok ? AiServiceClient.SaveVpnConfigToDownloads(filename ?? string.Empty, config ?? string.Empty) : null;
                    if (ok && path == null) { ok = false; msg = "VPN lease was issued, but the config file could not be saved (retrying will replace the lease)."; }
                    lp.Text = ok ? $"✓ {msg} · Saved: {path}" : msg;
                    if (ok) bc.Text = "✓ Generated";
                    else bc.Enabled = bx.Enabled = true;
                }
                catch (Exception ex) { if (!IsDisposed && !Disposing) { lp.Text = ex.Message; bc.Enabled = bx.Enabled = true; } }
            };
            bx.Click += (s, e) => { bc.Enabled = bx.Enabled = false; lp.Text = "Cancelled"; };
            root.Controls.Add(lblPending);
            root.Controls.Add(btnConfirm);
            root.Controls.Add(btnCancel);
        }
        else if (pendingAction != null && string.Equals(pendingAction.ActionType, "revoke_vpn", StringComparison.OrdinalIgnoreCase))
        {
            var captured = pendingAction;
            lblPending = new Label
            {
                Text = !string.IsNullOrWhiteSpace(captured.Body) ? captured.Body : "Revoke your temporary VPN lease",
                AutoSize = false, Font = _fBody, ForeColor = Ink, BackColor = Color.White, UseMnemonic = false
            };
            btnConfirm = MakeButton("Confirm & Revoke VPN", Color.FromArgb(220, 38, 38), Color.White, Color.Empty, Color.FromArgb(185, 28, 28), bold: true);
            btnCancel = MakeButton("Cancel", Color.White, Ink, BorderGray, IndigoSoft);
            var bc = btnConfirm; var bx = btnCancel; var lp = lblPending;
            bc.Click += async (s, e) =>
            {
                bc.Enabled = bx.Enabled = false;
                lp.Text = "Revoking VPN…";
                try
                {
                    var (ok, msg) = await AiServiceClient.RevokeVpnAsync(_userId);
                    if (IsDisposed || Disposing) return;
                    lp.Text = ok ? "✓ " + msg : msg;
                    if (ok) bc.Text = "✓ Revoked";
                    else bc.Enabled = bx.Enabled = true;
                }
                catch (Exception ex) { if (!IsDisposed && !Disposing) { lp.Text = ex.Message; bc.Enabled = bx.Enabled = true; } }
            };
            bx.Click += (s, e) => { bc.Enabled = bx.Enabled = false; lp.Text = "Cancelled"; };
            root.Controls.Add(lblPending);
            root.Controls.Add(btnConfirm);
            root.Controls.Add(btnCancel);
        }

        Label? lblCmd = null;
        Button? btnCmdRun = null, btnCmdCancel = null;
        if (commandAction != null)
        {
            var captured = commandAction;
            bool isPortal = string.Equals(captured.ManagerKey, "portal", StringComparison.OrdinalIgnoreCase);
            bool isHigh = string.Equals(captured.Tier, "high_impact", StringComparison.OrdinalIgnoreCase);
            bool isSafe = string.Equals(captured.Tier, "safe", StringComparison.OrdinalIgnoreCase);

            lblCmd = new Label
            {
                Text = isHigh ? "High-impact action: " + captured.Label : "Action: " + captured.Label,
                AutoSize = false, Font = _fBody, ForeColor = Ink, BackColor = Color.White, UseMnemonic = false
            };

            string runText = isPortal
                ? (isHigh ? "Confirm & Run: " + captured.Label : "Run: " + captured.Label)
                : $"Open {ManagerDisplay(captured.ManagerKey)} & Run: {captured.Label}";

            Color fill = isHigh
                ? Color.FromArgb(217, 119, 6)
                : (!isSafe ? Color.FromArgb(22, 163, 74) : Indigo);
            Color hover = isHigh
                ? Color.FromArgb(180, 83, 9)
                : (!isSafe ? Color.FromArgb(21, 128, 61) : ControlPaint.Dark(Indigo, 0.12f));
            btnCmdRun = MakeButton(runText, fill, Color.White, Color.Empty, hover, bold: true);

            if (!isPortal || !isSafe)
                btnCmdCancel = MakeButton("Cancel", Color.White, Ink, BorderGray, IndigoSoft);

            var br = btnCmdRun; var bcx = btnCmdCancel; var lc = lblCmd;
            br.Click += (s, e) =>
            {
                if (isPortal)
                {
                    bool ok = AiCommandRegistry.TryExecute(captured.CommandId, captured.Args, out string msg);
                    lc.Text = ok ? "✓ Ran: " + msg : "✗ " + msg;
                    lc.ForeColor = ok ? Muted : Color.FromArgb(185, 28, 28);
                    if (ok)
                    {
                        br.Text = "Run again";
                        if (bcx != null) bcx.Enabled = false;
                    }
                }
                else
                {
                    lc.Text = $"Opening {ManagerDisplay(captured.ManagerKey)}…";
                    lc.ForeColor = Muted;
                    br.Enabled = false;
                    if (bcx != null) bcx.Enabled = false;
                    LaunchAction(new AiDisplayAction(captured.ManagerKey, new(), null, null, null, captured));
                }
            };
            if (bcx != null)
                bcx.Click += (s, e) => { br.Enabled = bcx.Enabled = false; lc.Text = "Cancelled"; lc.ForeColor = Muted; };

            root.Controls.Add(lblCmd);
            root.Controls.Add(btnCmdRun);
            if (btnCmdCancel != null) root.Controls.Add(btnCmdCancel);
        }

        Button? btnToggle = null, btnOpen = null;
        ListBox? lst = null;
        bool expanded = false;
        string relatedText = related.Count > 0 ? string.Format(Loc.T("aiSearch.relatedRecords"), related.Count) : string.Empty;
        if (related.Count > 0)
        {
            btnToggle = new Button
            {
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = Indigo,
                Cursor = Cursors.Hand,
                Font = _fBody,
                TextAlign = ContentAlignment.MiddleLeft,
                UseMnemonic = false,
                Text = "▸ " + relatedText
            };
            btnToggle.FlatAppearance.BorderSize = 0;
            btnToggle.FlatAppearance.MouseOverBackColor = IndigoSoft;

            lst = new ListBox { IntegralHeight = false, Visible = false, BorderStyle = BorderStyle.FixedSingle, Font = _fBody };
            foreach (var h in related)
                lst.Items.Add(string.IsNullOrWhiteSpace(h.Subtitle) ? h.Title : $"{h.Title} — {h.Subtitle}");

            btnOpen = MakeButton(Loc.T("aiSearch.openInManager"), Color.White, Indigo, BorderGray, IndigoSoft);
            btnOpen.Visible = false;
            btnOpen.Enabled = false;

            void OpenSelected()
            {
                int i = lst.SelectedIndex;
                if (i < 0 || i >= related.Count) return;
                var h = related[i];
                if (string.IsNullOrWhiteSpace(h.ManagerKey)) return;
                LaunchAction(new AiDisplayAction(h.ManagerKey!, string.IsNullOrWhiteSpace(h.Id) ? new() : new() { h.Id }, h.TargetDate, h.Id));
            }
            lst.DoubleClick += (s, e) => OpenSelected();
            lst.SelectedIndexChanged += (s, e) => btnOpen.Enabled = lst.SelectedIndex >= 0;
            btnOpen.Click += (s, e) => OpenSelected();
            btnToggle.Click += (s, e) =>
            {
                expanded = !expanded;
                btnToggle.Text = (expanded ? "▾ " : "▸ ") + relatedText;
                RelayoutAll();
            };
            root.Controls.Add(btnToggle);
            root.Controls.Add(lst);
            root.Controls.Add(btnOpen);
        }

        int Layout(int avail)
        {
            int pad = S(12);
            int x0 = S(4) + pad;
            int w = Math.Max(S(100), avail - x0 - pad);
            int y = S(8);
            var hs = hdr.PreferredSize;
            hdr.Location = new Point(x0, y);
            y += hs.Height + S(4);

            txt.Location = new Point(x0, y);
            txt.Size = new Size(w, MeasureH(SKSB_App.Core.RuntimeUI.AiSearch.AiMarkdownText.StripForMeasure(shownText), _fBody, w - S(8)) + S(6));
            y += txt.Height + S(6);

            if (btnAction != null)
            {
                btnAction.Location = new Point(x0, y);
                y += btnAction.Height + S(8);
            }
            if (lblPending != null && btnConfirm != null && btnCancel != null)
            {
                lblPending.Location = new Point(x0, y);
                lblPending.Size = new Size(w, MeasureH(lblPending.Text, _fBody, w - S(8)) + S(4));
                y += lblPending.Height + S(4);
                btnConfirm.Size = new Size(TextRenderer.MeasureText(btnConfirm.Text.Length > "Confirm & Post Comment".Length ? btnConfirm.Text : "Confirm & Post Comment", _fBody).Width + S(32), S(28));
                btnCancel.Size = new Size(S(80), S(28));
                btnConfirm.Location = new Point(x0, y);
                btnCancel.Location = new Point(x0 + btnConfirm.Width + S(8), y);
                y += btnConfirm.Height + S(8);
            }
            if (lblCmd != null && btnCmdRun != null)
            {
                lblCmd.Location = new Point(x0, y);
                lblCmd.Size = new Size(w, MeasureH(lblCmd.Text, _fBody, w - S(8)) + S(4));
                y += lblCmd.Height + S(4);
                int runW = Math.Min(w - (btnCmdCancel != null ? S(88) : 0),
                    Math.Max(S(96), TextRenderer.MeasureText(btnCmdRun.Text, btnCmdRun.Font).Width + S(28)));
                btnCmdRun.Size = new Size(Math.Max(S(80), runW), S(28));
                btnCmdRun.Location = new Point(x0, y);
                if (btnCmdCancel != null)
                {
                    btnCmdCancel.Size = new Size(S(80), S(28));
                    btnCmdCancel.Location = new Point(x0 + btnCmdRun.Width + S(8), y);
                }
                y += btnCmdRun.Height + S(8);
            }
            if (btnToggle != null && lst != null && btnOpen != null)
            {
                btnToggle.Size = new Size(Math.Min(w, TextRenderer.MeasureText(btnToggle.Text, _fBody).Width + S(28)), S(26));
                btnToggle.Location = new Point(x0, y);
                y += btnToggle.Height + S(4);
                lst.Visible = btnOpen.Visible = expanded;
                if (expanded)
                {
                    lst.Location = new Point(x0, y);
                    lst.Size = new Size(w, Math.Min(related.Count, 6) * lst.ItemHeight + S(8));
                    y += lst.Height + S(6);
                    btnOpen.Location = new Point(x0, y);
                    y += btnOpen.Height + S(6);
                }
            }
            return y + S(6);
        }
        return new ThreadItem(root, Layout);
    }

    private void AddAssistantCard(string text, AiDisplayAction? action, IReadOnlyList<GatekeeperQuickSearchHit>? related,
        AiPendingAction? pendingAction = null, AiCommandAction? commandAction = null)
        => AddItem(BuildAssistantCard(text, action, related ?? Array.Empty<GatekeeperQuickSearchHit>(), pendingAction, commandAction));

    // ---- Thinking row ----
    private void ShowThinking(string status)
    {
        if (_thinking != null)
        {
            if (_thinkingLabel != null) _thinkingLabel.Text = status;
            return;
        }
        var root = new BufferedPanel { BackColor = Canvas, Margin = new Padding(0, 0, 0, S(10)) };
        var bar = new ProgressBar { Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 30 };
        var lbl = new Label { AutoSize = true, Font = _fMeta, ForeColor = Muted, BackColor = Canvas, Text = status, UseMnemonic = false };
        root.Controls.Add(bar);
        root.Controls.Add(lbl);
        _thinkingLabel = lbl;
        int Layout(int avail)
        {
            bar.SetBounds(S(4), S(7), S(110), S(12));
            lbl.Location = new Point(S(124), S(5));
            return S(26);
        }
        _thinking = new ThreadItem(root, Layout);
        AddItem(_thinking);
    }

    private void HideThinking()
    {
        RemoveItem(_thinking);
        _thinking = null;
        _thinkingLabel = null;
    }

    private void SetBusy(bool busy, string status)
    {
        _busy = busy;
        _txtInput.Enabled = !busy;
        _btnSend.Enabled = true;
        _btnSend.Text = busy ? Loc.T("aiSearch.cancel") : Loc.T("aiSearch.send");
        _btnSend.BackColor = busy ? DangerRed : Indigo;
        _btnSend.FlatAppearance.MouseOverBackColor = busy ? DangerRedDark : IndigoDark;
        _btnAttach.Enabled = !busy;
        _btnUploadHeader.Enabled = !busy;
        _activeUpload?.SetEnabled(!busy);
        if (busy) ShowThinking(status);
        else HideThinking();
    }

    private void UpdateInputPlaceholder() => _lblPlaceholder.Visible = !_txtInput.Focused && _txtInput.TextLength == 0;

    private void CancelActiveRequest()
    {
        if (!_busy) return;
        CancelCurrent();
        SetBusy(false, string.Empty);
        var lbl = new Label { Text = Loc.T("aiSearch.requestCancelled"), AutoSize = true, Font = _fMeta, ForeColor = Muted, BackColor = Canvas, UseMnemonic = false };
        var root = new BufferedPanel { BackColor = Canvas, Margin = new Padding(0, 0, 0, S(10)) };
        root.Controls.Add(lbl);
        AddItem(new ThreadItem(root, avail => { lbl.Location = new Point(0, 0); return lbl.PreferredSize.Height + S(2); }));
        FocusComposer();
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData == Keys.Escape && _busy) { CancelActiveRequest(); return true; }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    private void FocusComposer()
    {
        if (IsDisposed) return;
        try { _txtInput.Focus(); } catch { }
    }

    // =========================================================================
    // Lifecycle
    // =========================================================================
    private CancellationToken BeginOperation()
    {
        CancelCurrent();
        _cts = new CancellationTokenSource();
        return _cts.Token;
    }

    private void CancelCurrent()
    {
        _opId++;
        try { _cts?.Cancel(); _cts?.Dispose(); } catch { }
        _cts = null;
    }

    private bool Stale(int op, CancellationToken ct) => IsDisposed || ct.IsCancellationRequested || op != _opId;

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        try { _cts?.Cancel(); } catch { }
        base.OnFormClosed(e);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            try { _cts?.Cancel(); _cts?.Dispose(); } catch { }
            _cts = null;
            _tip.Dispose();
            _fBody.Dispose(); _fMeta.Dispose(); _fMetaBold.Dispose(); _fTitle.Dispose(); _fInput.Dispose();
            _headerIcon?.Dispose();
        }
        base.Dispose(disposing);
    }

    private void NewChat()
    {
        CancelCurrent();
        _sessionId = Guid.NewGuid();
        _turnIndex = 0;
        _history.Clear();
        _activeUpload = null;
        _thinking = null;
        _thinkingLabel = null;
        _welcome = null;

        _thread.SuspendLayout();
        foreach (var it in _items.ToList())
        {
            _thread.Controls.Remove(it.Root);
            it.Root.Dispose();
        }
        _items.Clear();
        _thread.ResumeLayout(true);

        SetBusy(false, string.Empty);
        _btnAttach.Enabled = true;
        _btnUploadHeader.Enabled = true;
        _txtInput.Clear();
        AddWelcome();
        FocusComposer();
    }

    // =========================================================================
    // AI MODE
    // =========================================================================
    private void SendFromComposer()
    {
        if (_busy) return;
        string q = _txtInput.Text.Trim();
        if (q.Length == 0) return;
        StartAiSearch(q);
    }

    public void StartAiSearch(string query)
    {
        query = (query ?? string.Empty).Trim();
        if (query.Length == 0) return;
        _ = RunAiAsync(query);
    }

    private async Task RunAiAsync(string query)
    {
        var ct = BeginOperation();
        int op = _opId;
        RemoveWelcome();
        _activeUpload = null;
        _txtInput.Clear();
        AddUserBubble(query);
        SetBusy(true, Loc.T("aiSearch.askingAi"));
        try
        {
            if (_userId <= 0)
            {
                if (Stale(op, ct)) return;
                HideThinking();
                AddAssistantCard(Loc.T("aiSearch.noResults"), null, null);
                return;
            }

            var snapshot = _history.ToList();
            var result = await AiSearchOrchestrator.AskAsync(_userId, query, ct, null, snapshot, _sessionId, _turnIndex, "portal", _username);
            if (Stale(op, ct)) return;

            string text = string.IsNullOrWhiteSpace(result.AnswerText) ? (result.ErrorMessage ?? Loc.T("aiSearch.noResults")) : result.AnswerText;
            HideThinking();
            AddAssistantCard(text, result.DisplayAction, result.RelatedHits, result.PendingAction, result.CommandAction);

            if (!string.IsNullOrWhiteSpace(result.AnswerText))
            {
                _history.Add(new AiChatTurn("user", query));
                _history.Add(new AiChatTurn("assistant", result.AnswerText));
            }
            _turnIndex++;
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            if (!Stale(op, ct)) { HideThinking(); AddAssistantCard(ex.Message, null, null); }
        }
        finally
        {
            if (!IsDisposed && op == _opId)
            {
                SetBusy(false, string.Empty);
                FocusComposer();
            }
        }
    }

    // =========================================================================
    // UPLOAD MODE
    // =========================================================================
    public void StartFileUpload(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return;
        RemoveWelcome();
        var card = BuildUploadCard(filePath);
        AddItem(card.Item);
        _ = UploadAsync(card, classify: true);
    }

    private void PickAndUpload()
    {
        if (_busy) return;
        using var dlg = new OpenFileDialog
        {
            Filter = "Supported Documents|*.pdf;*.jpg;*.jpeg;*.png;*.webp;*.xlsx;*.xlsm;*.xls;*.csv;*.zip|All Files|*.*",
            CheckFileExists = true
        };
        if (dlg.ShowDialog(this) == DialogResult.OK) StartFileUpload(dlg.FileName);
    }

    private UploadCard BuildUploadCard(string filePath)
    {
        var card = new UploadCard { FilePath = filePath };
        var root = NewCardRoot();

        var badge = new Label
        {
            Text = "\U0001F4CE " + Path.GetFileName(filePath),
            AutoSize = false,
            AutoEllipsis = true,
            Font = _fBody,
            BackColor = IndigoSoft,
            ForeColor = IndigoDark,
            Padding = new Padding(S(8), S(4), S(8), S(4)),
            UseMnemonic = false
        };
        var status = NewSelectableText(string.Empty);
        status.Visible = false;
        var lblMgr = new Label { Text = Loc.T("aiSearch.targetManager"), AutoSize = true, Font = _fBody, ForeColor = Ink, BackColor = Color.White, UseMnemonic = false };
        var lblFolder = new Label { Text = Loc.T("aiSearch.destinationFolder"), AutoSize = true, Font = _fBody, ForeColor = Ink, BackColor = Color.White, UseMnemonic = false };
        var cbo = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Font = _fBody };
        cbo.Items.AddRange(ManagerChoices);
        cbo.SelectedIndex = 0;
        var folder = new TextBox { Font = _fBody };
        var btn = MakeButton(Loc.T("aiSearch.uploadAndOpen"), Indigo, Color.White, Color.Empty, IndigoDark, bold: true);
        btn.Click += (s, e) => { if (!_busy) _ = UploadAsync(card, classify: false); };

        root.Controls.Add(badge);
        root.Controls.Add(status);
        root.Controls.Add(lblMgr);
        root.Controls.Add(cbo);
        root.Controls.Add(lblFolder);
        root.Controls.Add(folder);
        root.Controls.Add(btn);

        int Layout(int avail)
        {
            int pad = S(12);
            int x0 = S(4) + pad;
            int w = Math.Max(S(100), avail - x0 - pad);
            int y = S(10);

            var bp = badge.PreferredSize;
            badge.SetBounds(x0, y, Math.Min(bp.Width, w), bp.Height);
            y += badge.Height + S(8);

            if (status.Visible)
            {
                status.Location = new Point(x0, y);
                status.Size = new Size(w, MeasureH(status.Text, _fBody, w - S(8)) + S(6));
                y += status.Height + S(8);
            }

            int lblW = Math.Max(lblMgr.PreferredSize.Width, lblFolder.PreferredSize.Width) + S(10);
            cbo.SetBounds(x0 + lblW, y, Math.Min(S(150), Math.Max(S(80), w - lblW)), cbo.PreferredSize.Height);
            lblMgr.Location = new Point(x0, y + Math.Max(0, (cbo.Height - lblMgr.PreferredSize.Height) / 2));
            y += cbo.Height + S(6);

            folder.SetBounds(x0 + lblW, y, Math.Max(S(80), w - lblW), folder.PreferredSize.Height);
            lblFolder.Location = new Point(x0, y + Math.Max(0, (folder.Height - lblFolder.PreferredSize.Height) / 2));
            y += folder.Height + S(10);

            btn.Location = new Point(x0, y);
            y += btn.Height + S(12);
            return y;
        }

        card.Status = status;
        card.Manager = cbo;
        card.Folder = folder;
        card.Upload = btn;
        card.Item = new ThreadItem(root, Layout);
        return card;
    }

    private void SetCardStatus(UploadCard card)
    {
        if (IsDisposed || card.Status.IsDisposed) return;
        string text = card.Sb.ToString().TrimEnd();
        card.Status.Text = Norm(text);
        card.Status.Visible = text.Length > 0;
        RelayoutAll();
        ScrollTo(card.Item.Root);
    }

    private async Task UploadAsync(UploadCard card, bool classify)
    {
        var ct = BeginOperation();
        int op = _opId;
        _activeUpload = card;
        var sb = card.Sb;
        string filePath = card.FilePath;
        try
        {
            if (classify)
            {
                SetBusy(true, Loc.T("aiSearch.evaluatingFile"));
                var cls = await FileUploadClassifier.ClassifyAsync(filePath, ct);
                if (Stale(op, ct)) return;

                int idx = Array.IndexOf(ManagerChoices, cls.ManagerKey);
                card.Manager.SelectedIndex = idx >= 0 ? idx : 0;
                card.Folder.Text = cls.TargetFolder;
                card.EntityId = cls.EntityId;
                card.TargetDate = cls.TargetDate;
                sb.Clear();
                sb.AppendLine(cls.Summary);
                sb.AppendLine($"{Loc.T("aiSearch.targetManager")}: {cls.ManagerKey}{(cls.UsedAi ? " (AI)" : string.Empty)}");
                sb.AppendLine($"{Loc.T("aiSearch.destinationFolder")}: {cls.TargetFolder}");
                SetCardStatus(card);
            }
            else
            {
                SetBusy(true, Loc.T("aiSearch.uploadingFile"));
            }

            string managerKey = card.Manager.SelectedItem as string ?? "project";
            string folder = card.Folder.Text.Trim();

            if (!ServerEnvironment.IsOnline)
            {
                sb.AppendLine().AppendLine(Loc.T("aiSearch.offlineNoUpload"));
                SetCardStatus(card);
                return;
            }
            if (AuthContext.IsCurrentWorkbookReadOnly)
            {
                sb.AppendLine().AppendLine(Loc.T("aiSearch.readOnlyNoUpload"));
                SetCardStatus(card);
                return;
            }
            // In Portal ActiveModuleKey is empty, so check Edit access for the chosen target Manager explicitly.
            if (!AuthContext.CanEdit(managerKey))
            {
                sb.AppendLine().AppendLine(Loc.T("aiSearch.noEditAccess"));
                SetCardStatus(card);
                return;
            }

            SetBusy(true, Loc.T("aiSearch.uploadingFile"));
            var resp = await FileTreeClient.UploadFilesAsync(
                managerKey, new[] { (filePath, Path.GetFileName(filePath)) }, folder, autoEvaluate: true, ct);
            if (Stale(op, ct)) return;

            var item = resp.Items.FirstOrDefault();
            sb.AppendLine().AppendLine(Loc.T("aiSearch.uploadComplete"));
            if (item != null)
            {
                sb.AppendLine($"FileId: {item.FileId}");
                sb.AppendLine($"RelativePath: {item.RelativePath}");
                sb.AppendLine($"QueuedForEvalCount: {resp.QueuedForEvalCount}");
                if (!string.IsNullOrWhiteSpace(item.LinkedEntityId)) sb.AppendLine($"LinkedEntityId: {item.LinkedEntityId}");
            }
            else
            {
                sb.AppendLine($"QueuedForEvalCount: {resp.QueuedForEvalCount}");
            }
            SetCardStatus(card);

            string? linked = !string.IsNullOrWhiteSpace(item?.LinkedEntityId) ? item!.LinkedEntityId : card.EntityId;
            string? searchTerm = !string.IsNullOrWhiteSpace(linked)
                ? linked
                : (item != null ? (item.FileId > 0 ? item.FileId.ToString() : item.RelativePath) : null);
            var ids = !string.IsNullOrWhiteSpace(linked) ? new List<string> { linked! } : new List<string>();
            var action = new AiDisplayAction(managerKey, ids, card.TargetDate, searchTerm);

            try { AiManagerDisplayDispatcher.WritePendingIntent(AttachChatHandoff(action)); } catch { }
            if (AuthContext.GetAccess(managerKey) != ManagerAccessLevel.None)
                _launchManager(managerKey);
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            if (!IsDisposed)
            {
                sb.AppendLine().AppendLine(ex.Message);
                SetCardStatus(card);
            }
        }
        finally
        {
            if (!IsDisposed && op == _opId)
            {
                SetBusy(false, string.Empty);
                _activeUpload = null;
                card.SetEnabled(true);
                FocusComposer();
            }
        }
    }
}
