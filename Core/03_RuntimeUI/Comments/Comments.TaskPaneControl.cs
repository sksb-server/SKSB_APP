namespace SKSB_App.Core.RuntimeUI.Comments;

using System.Globalization;
using System.Runtime.InteropServices;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Comments;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;

[ComVisible(true)]
[Guid("7B3E9A41-5D2C-4F86-A1B7-3C8E6D0F52A9")]
public interface ICommentsTaskPaneControl { }

/// <summary>
/// Content of the right-docked "Comments" Custom Task Pane. Pure WinForms: it never touches Excel COM.
/// Must stay public, [ComVisible(true)] and keep a parameterless constructor (CustomTaskPaneFactory requirement).
/// </summary>
[ComVisible(true)]
[Guid("C5D1E8F2-9A47-4B3E-8D60-1F7A2B94C3E5")]
[ProgId("SKSB_App.CommentsTaskPaneControl")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(ICommentsTaskPaneControl))]
public class CommentsTaskPaneControl : UserControl, ICommentsTaskPaneControl
{
    // =========================================================================
    // 1. THEME
    // =========================================================================
    private static readonly Color PaneBack = Color.FromArgb(248, 249, 251);
    private static readonly Color CardBack = Color.White;
    private static readonly Color CardBorder = Color.FromArgb(222, 226, 232);
    private static readonly Color TextPrimary = Color.FromArgb(32, 33, 36);
    private static readonly Color TextMuted = Color.FromArgb(95, 99, 104);
    private static readonly Color Accent = Color.FromArgb(26, 115, 232);
    private static readonly Color DangerText = Color.FromArgb(197, 34, 31);
    private static readonly Color BannerBack = Color.FromArgb(0xFE, 0xF3, 0xC7);
    private static readonly Color BannerFore = Color.FromArgb(0x92, 0x40, 0x0E);

    private static readonly (Color Back, Color Fore) BadgeOpen = (Color.FromArgb(254, 247, 224), Color.FromArgb(176, 96, 0));
    private static readonly (Color Back, Color Fore) BadgeResolved = (Color.FromArgb(230, 244, 234), Color.FromArgb(19, 115, 51));
    private static readonly (Color Back, Color Fore) BadgeArchived = (Color.FromArgb(241, 243, 244), Color.FromArgb(95, 99, 104));
    private static readonly (Color Back, Color Fore) PillOnline = (Color.FromArgb(230, 244, 234), Color.FromArgb(19, 115, 51));
    private static readonly (Color Back, Color Fore) PillOffline = (BannerBack, BannerFore);

    private enum ScopeFilter { Record, Sheet, All }

    private sealed class ScopeItem
    {
        public string Text = string.Empty;
        public CommentAnchor Anchor = new();
        public override string ToString() => Text;
    }

    // =========================================================================
    // 2. STATE
    // =========================================================================
    private string _managerKey = string.Empty;
    private string _moduleName = string.Empty;
    private CommentAnchor _anchor = new();
    private List<ManagerComment> _all = new();
    private ScopeFilter _scopeFilter = ScopeFilter.All;
    private bool _offline;
    private DateTime? _cachedAtUtc;
    private int _openCount, _unreadCount;
    private bool _busy;
    private ManagerComment? _replyToComment;
    private long _editingId;
    private int _lastFeedWidth;
    private bool _suppressUi;

    private int CurrentUserId => AuthContext.CurrentSession?.UserId ?? 0;
    private bool IsOffline => _offline || ServerEnvironment.IsOffline;

    // =========================================================================
    // 3. CONTROLS
    // =========================================================================
    private readonly TableLayoutPanel _header = new();
    private readonly Label _titleLabel = new();
    private readonly Label _subtitleLabel = new();
    private readonly Label _statusPill = new();
    private readonly Button _refreshButton = new();

    private readonly TableLayoutPanel _filterPanel = new();
    private readonly Button[] _scopeButtons = { new(), new(), new() };
    private readonly ComboBox _statusCombo = new();
    private readonly Label _selectionLabel = new();

    private readonly Label _offlineBanner = new();
    private readonly FlowLayoutPanel _feed = new();
    private readonly Label _emptyLabel = new();

    private readonly TableLayoutPanel _composer = new();
    private readonly FlowLayoutPanel _replyBanner = new();
    private readonly Label _replyLabel = new();
    private readonly LinkLabel _replyCancel = new();
    private readonly TableLayoutPanel _scopeRow = new();
    private readonly Label _scopeCaption = new();
    private readonly ComboBox _scopeCombo = new();
    private readonly Label _errorLabel = new();
    private readonly TextBox _input = new();
    private readonly Button _postButton = new();

    public event Action<ManagerComment>? NavigateRequested;
    public event Action? CountsChanged;

    // =========================================================================
    // 4. CONSTRUCTION
    // =========================================================================
    public CommentsTaskPaneControl()
    {
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoScaleDimensions = new SizeF(96f, 96f);
        Font = new Font("Segoe UI", 9f);
        BackColor = PaneBack;
        ForeColor = TextPrimary;
        MinimumSize = new Size(S(260), S(300));
        BuildLayout();
        RefreshLanguage();
        ApplyComposerState();
    }

    private int S(int v) => (int)Math.Round(v * DeviceDpi / 96.0);

    private static void ConfigureStack(TableLayoutPanel t, DockStyle dock)
    {
        t.Dock = dock;
        t.AutoSize = true;
        t.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        t.ColumnCount = 1;
        t.RowCount = 0;
        t.Margin = new Padding(0);
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
    }

    private static void AddRow(TableLayoutPanel t, Control c)
    {
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        c.Dock = DockStyle.Fill;
        t.Controls.Add(c, 0, t.RowCount);
        t.RowCount++;
    }

    private static string T(string key, string fallback, params object[] args)
    {
        string template = Loc.TryT(key, out string v) && !string.IsNullOrEmpty(v) ? v : fallback;
        if (args == null || args.Length == 0) return template;
        try { return string.Format(CultureInfo.CurrentCulture, template, args); }
        catch (FormatException) { return template; }
    }

    private static string LocalTime(DateTime d)
    {
        DateTime local = d.Kind == DateTimeKind.Local ? d : DateTime.SpecifyKind(d, d.Kind == DateTimeKind.Unspecified ? DateTimeKind.Utc : d.Kind).ToLocalTime();
        return local.ToString("dd MMM yyyy HH:mm", CultureInfo.CurrentCulture);
    }

    private static string AuthorText(string? username, string? display)
    {
        string u = string.IsNullOrWhiteSpace(username) ? "unknown" : username!;
        return string.IsNullOrWhiteSpace(display) ? $"@{u}" : $"{display} (@{u})";
    }

    private static Label MakeLabel(string text, Color fore, FontStyle style = FontStyle.Regular, float size = 9f) => new()
    {
        Text = text,
        AutoSize = true,
        ForeColor = fore,
        BackColor = Color.Transparent,
        Font = new Font("Segoe UI", size, style),
        Margin = new Padding(0)
    };

    private void BuildLayout()
    {
        SuspendLayout();

        // ---- Composer (bottom) ----
        ConfigureStack(_composer, DockStyle.Bottom);
        _composer.BackColor = CardBack;
        _composer.Padding = new Padding(S(8));
        _composer.Paint += (_, e) => { using var pen = new Pen(CardBorder); e.Graphics.DrawLine(pen, 0, 0, _composer.Width, 0); };
        _composer.Resize += (_, _) =>
        {
            int w = Math.Max(S(40), _composer.ClientSize.Width - _composer.Padding.Horizontal);
            _errorLabel.MaximumSize = new Size(w, 0);
        };

        _postButton.Text = "Post";
        _postButton.Dock = DockStyle.Right;
        _postButton.Width = S(64);
        _postButton.FlatStyle = FlatStyle.Flat;
        _postButton.FlatAppearance.BorderSize = 0;
        _postButton.BackColor = Accent;
        _postButton.ForeColor = Color.White;
        _postButton.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _postButton.Cursor = Cursors.Hand;
        _postButton.Click += (_, _) => PostFromComposer();

        _input.Multiline = true;
        _input.MaxLength = 2000;
        _input.Height = S(64);
        _input.Dock = DockStyle.Fill;
        _input.ScrollBars = ScrollBars.Vertical;
        _input.PlaceholderText = "Add a comment... (Ctrl+Enter to post)";
        _input.TextChanged += (_, _) => { if (!_suppressUi) ApplyComposerState(); };
        _input.KeyDown += (_, e) =>
        {
            if (e.Control && e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; PostFromComposer(); }
        };

        var inputRow = new Panel { Height = S(64), Margin = new Padding(0) };
        inputRow.Controls.Add(_input);
        inputRow.Controls.Add(new Panel { Dock = DockStyle.Right, Width = S(6) });
        inputRow.Controls.Add(_postButton);
        // Dock order: Right controls added after Fill so they claim space first.
        _input.BringToFront();

        _errorLabel.AutoSize = true;
        _errorLabel.ForeColor = DangerText;
        _errorLabel.Padding = new Padding(0, S(2), 0, S(4));
        _errorLabel.Margin = new Padding(0);
        _errorLabel.Visible = false;

        _scopeRow.ColumnCount = 2;
        _scopeRow.RowCount = 1;
        _scopeRow.AutoSize = true;
        _scopeRow.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _scopeRow.Padding = new Padding(0, 0, 0, S(4));
        _scopeRow.Margin = new Padding(0);
        _scopeRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _scopeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _scopeRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _scopeCaption.AutoSize = true;
        _scopeCaption.Anchor = AnchorStyles.Left;
        _scopeCaption.Margin = new Padding(0, 0, S(6), 0);
        _scopeCaption.ForeColor = TextMuted;
        _scopeCombo.DropDownStyle = ComboBoxStyle.DropDownList;
        _scopeCombo.Dock = DockStyle.Fill;
        _scopeCombo.Margin = new Padding(0);
        _scopeRow.Controls.Add(_scopeCaption, 0, 0);
        _scopeRow.Controls.Add(_scopeCombo, 1, 0);

        _replyBanner.AutoSize = true;
        _replyBanner.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _replyBanner.WrapContents = true;
        _replyBanner.Margin = new Padding(0, 0, 0, S(4));
        _replyBanner.Visible = false;
        _replyLabel.AutoSize = true;
        _replyLabel.Margin = new Padding(0, 0, S(10), 0);
        _replyLabel.ForeColor = Accent;
        _replyLabel.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _replyCancel.AutoSize = true;
        _replyCancel.Margin = new Padding(0);
        _replyCancel.LinkClicked += (_, _) => { _replyToComment = null; ApplyComposerState(); };
        _replyBanner.Controls.Add(_replyLabel);
        _replyBanner.Controls.Add(_replyCancel);

        AddRow(_composer, _replyBanner);
        AddRow(_composer, _scopeRow);
        AddRow(_composer, _errorLabel);
        AddRow(_composer, inputRow);

        // ---- Feed (fill) ----
        _feed.Dock = DockStyle.Fill;
        _feed.AutoScroll = true;
        _feed.BackColor = PaneBack;
        _feed.FlowDirection = FlowDirection.TopDown;
        _feed.WrapContents = false;
        _feed.Padding = new Padding(S(8), S(6), S(8), S(6));
        _feed.SizeChanged += (_, _) =>
        {
            int w = FeedInnerWidth();
            if (w > 0 && Math.Abs(w - _lastFeedWidth) > 4) RenderFeed();
        };

        _emptyLabel.AutoSize = true;
        _emptyLabel.ForeColor = TextMuted;
        _emptyLabel.Margin = new Padding(S(4), S(12), S(4), 0);

        // ---- Offline banner ----
        _offlineBanner.Dock = DockStyle.Top;
        _offlineBanner.AutoSize = true;
        _offlineBanner.MinimumSize = new Size(0, S(28));
        _offlineBanner.BackColor = BannerBack;
        _offlineBanner.ForeColor = BannerFore;
        _offlineBanner.Padding = new Padding(S(8), S(4), S(8), S(4));
        _offlineBanner.Visible = false;
        _offlineBanner.Resize += (_, _) =>
        {
            var max = new Size(Math.Max(S(40), _offlineBanner.Width), 0);
            if (_offlineBanner.MaximumSize != max) _offlineBanner.MaximumSize = max;
        };

        // ---- Filter panel ----
        ConfigureStack(_filterPanel, DockStyle.Top);
        _filterPanel.BackColor = CardBack;
        _filterPanel.Padding = new Padding(S(8), S(6), S(8), S(6));
        _filterPanel.Paint += (_, e) => { using var pen = new Pen(CardBorder); e.Graphics.DrawLine(pen, 0, _filterPanel.Height - 1, _filterPanel.Width, _filterPanel.Height - 1); };
        _filterPanel.Resize += (_, _) => _filterPanel.Invalidate();

        var scopeFlow = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, FlowDirection = FlowDirection.LeftToRight, Margin = new Padding(0) };
        for (int i = 0; i < _scopeButtons.Length; i++)
        {
            var b = _scopeButtons[i];
            var filter = (ScopeFilter)i;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = CardBorder;
            b.AutoSize = true;
            b.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            b.Margin = new Padding(0, 0, S(4), 0);
            b.Cursor = Cursors.Hand;
            b.Click += (_, _) => { _scopeFilter = filter; UpdateScopeButtons(); RenderFeed(); };
            scopeFlow.Controls.Add(b);
        }

        _statusCombo.DropDownStyle = ComboBoxStyle.DropDownList;
        _statusCombo.Margin = new Padding(0, S(4), 0, S(4));
        _statusCombo.SelectedIndexChanged += (_, _) => { if (_suppressUi) return; UpdateScopeButtons(); RenderFeed(); };

        _selectionLabel.AutoSize = false;
        _selectionLabel.Height = Math.Max(S(20), _selectionLabel.Font.Height + S(4));
        _selectionLabel.Margin = new Padding(0);
        _selectionLabel.ForeColor = TextMuted;
        _selectionLabel.AutoEllipsis = true;
        _selectionLabel.TextAlign = ContentAlignment.MiddleLeft;

        AddRow(_filterPanel, scopeFlow);
        AddRow(_filterPanel, _statusCombo);
        AddRow(_filterPanel, _selectionLabel);

        // ---- Header ----
        _header.Dock = DockStyle.Top;
        _header.AutoSize = true;
        _header.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _header.ColumnCount = 2;
        _header.RowCount = 2;
        _header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _header.BackColor = CardBack;
        _header.Padding = new Padding(S(8), S(6), S(8), S(4));
        _titleLabel.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
        _titleLabel.AutoSize = false;
        _titleLabel.AutoEllipsis = true;
        _titleLabel.Dock = DockStyle.Fill;
        _titleLabel.TextAlign = ContentAlignment.MiddleLeft;
        _titleLabel.Margin = new Padding(0);
        _titleLabel.MinimumSize = new Size(0, _titleLabel.Font.Height + S(6));
        _subtitleLabel.AutoSize = true;
        _subtitleLabel.ForeColor = TextMuted;
        _subtitleLabel.Margin = new Padding(0, S(2), 0, 0);

        _refreshButton.Text = "↻";
        _refreshButton.FlatStyle = FlatStyle.Flat;
        _refreshButton.FlatAppearance.BorderColor = CardBorder;
        _refreshButton.Size = new Size(S(28), S(26));
        _refreshButton.Cursor = Cursors.Hand;
        _refreshButton.Margin = new Padding(S(6), 0, 0, 0);
        _refreshButton.Click += (_, _) => TriggerRefresh();

        _statusPill.AutoSize = true;
        _statusPill.Padding = new Padding(S(6), S(1), S(6), S(1));
        _statusPill.Font = new Font("Segoe UI", 8f, FontStyle.Bold);
        _statusPill.Margin = new Padding(0, S(4), 0, 0);

        var rightFlow = new FlowLayoutPanel
        {
            AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false,
            FlowDirection = FlowDirection.LeftToRight, Margin = new Padding(0), Anchor = AnchorStyles.Right
        };
        rightFlow.Controls.Add(_statusPill);
        rightFlow.Controls.Add(_refreshButton);

        _header.Controls.Add(_titleLabel, 0, 0);
        _header.Controls.Add(rightFlow, 1, 0);
        _header.Controls.Add(_subtitleLabel, 0, 1);
        _header.SetColumnSpan(_subtitleLabel, 2);

        // Add order for docking: Fill first, then Top/Bottom in reverse visual order.
        Controls.Add(_feed);
        Controls.Add(_composer);
        Controls.Add(_offlineBanner);
        Controls.Add(_filterPanel);
        Controls.Add(_header);

        ResumeLayout(true);
    }

    // =========================================================================
    // 5. PUBLIC API (called by CommentsTaskPaneManager on the Excel macro thread)
    // =========================================================================
    public void Configure(string managerKey, string moduleName)
    {
        bool changed = !string.Equals(_managerKey, managerKey, StringComparison.OrdinalIgnoreCase);
        _managerKey = managerKey ?? string.Empty;
        _moduleName = moduleName ?? string.Empty;
        if (changed)
        {
            _all = new List<ManagerComment>();
            _replyToComment = null;
            _editingId = 0;
        }
        RefreshLanguage();
        RenderAll();
    }

    public void UpdateSelectionAnchor(CommentAnchor anchor)
    {
        if (IsDisposed) return;
        _anchor = anchor ?? new CommentAnchor();
        _selectionLabel.Text = T("comments.selected", "Selected: {0}", _anchor.DisplaySummary);

        UpdateScopeButtons();
        if (_replyToComment == null && _input.TextLength == 0) RebuildScopeCombo();
        if (_scopeFilter != ScopeFilter.All) RenderFeed();
    }

    public void TriggerRefresh(bool markRead = true)
    {
        if (IsDisposed || string.IsNullOrEmpty(_managerKey)) return;
        string key = _managerKey;
        int uid = CurrentUserId;

        Task.Run(() =>
        {
            CommentFeedResult result;
            try { result = CommentsRepository.FetchComments(key, uid, markRead); }
            catch (Exception ex)
            {
                result = new CommentFeedResult { IsOffline = ServerEnvironment.IsOffline, ErrorMessage = ex.Message };
            }
            try
            {
                if (IsDisposed || !IsHandleCreated) return;
                BeginInvoke(new Action(() =>
                {
                    if (IsDisposed || !string.Equals(key, _managerKey, StringComparison.OrdinalIgnoreCase)) return;
                    if (result.ErrorMessage != null && !result.IsOffline && result.Comments.Count == 0 && _all.Count > 0)
                    {
                        ShowError(result.ErrorMessage);
                        return;
                    }
                    _all = result.Comments;
                    _offline = result.IsOffline;
                    _cachedAtUtc = result.CachedAtUtc;
                    _openCount = result.OpenCount;
                    _unreadCount = result.UnreadCount;
                    RenderAll();
                    CountsChanged?.Invoke();
                }));
            }
            catch { }
        });
    }

    public void RefreshLanguage()
    {
        if (IsDisposed) return;
        _suppressUi = true;
        try
        {
            int sel = _statusCombo.SelectedIndex < 0 ? 0 : _statusCombo.SelectedIndex;
            _statusCombo.Items.Clear();
            _statusCombo.Items.Add(T("comments.status.open", "Open"));
            _statusCombo.Items.Add(T("comments.status.resolved", "Resolved"));
            _statusCombo.Items.Add(T("comments.status.archived", "Archived"));
            _statusCombo.Items.Add(T("comments.status.active", "Active (Open & Resolved)"));
            _statusCombo.SelectedIndex = sel;

            _input.PlaceholderText = T("comments.placeholder", "Add a comment... (Ctrl+Enter to post)");
            _postButton.Text = T("comments.post", "Post");
            _scopeCaption.Text = T("comments.attachTo", "Attach to:");
            _replyCancel.Text = T("comments.cancel", "Cancel");
            _selectionLabel.Text = T("comments.selected", "Selected: {0}", _anchor.DisplaySummary);
            _refreshButton.Text = "↻";
        }
        finally { _suppressUi = false; }
        RenderAll();
    }

    // =========================================================================
    // 6. HEADER / FILTERS
    // =========================================================================
    private void RenderAll()
    {
        string module = string.IsNullOrEmpty(_moduleName) ? string.Empty : Loc.ModuleDisplayName(_moduleName);
        _titleLabel.Text = string.IsNullOrEmpty(module)
            ? T("comments.title", "Comments")
            : T("comments.titleModule", "Comments — {0}", module);
        _subtitleLabel.Text = T("comments.subtitle", "{0} open · {1} unread", _openCount, _unreadCount);

        bool off = IsOffline;
        var pill = off ? PillOffline : PillOnline;
        _statusPill.Text = off ? T("comments.offline", "Offline") : T("comments.online", "Online");
        _statusPill.BackColor = pill.Back;
        _statusPill.ForeColor = pill.Fore;
        _header.PerformLayout();

        _offlineBanner.Visible = off;
        if (off)
        {
            string cached = _cachedAtUtc.HasValue
                ? T("comments.offline.cached", "Showing cached comments from {0}.", LocalTime(DateTime.SpecifyKind(_cachedAtUtc.Value, DateTimeKind.Utc)))
                : T("comments.offline.none", "No cached comments available.");
            _offlineBanner.Text = cached + "\r\n" + T("comments.offline.disabled", "Posting & moderation disabled while offline.");
        }

        UpdateScopeButtons();
        RebuildScopeCombo();
        RenderFeed();
        ApplyComposerState();
    }

    private bool StatusMatches(string status) => _statusCombo.SelectedIndex switch
    {
        1 => status == CommentStatuses.Resolved,
        2 => status == CommentStatuses.Archived,
        3 => status != CommentStatuses.Archived,
        _ => status == CommentStatuses.Open
    };

    private bool MatchesRecord(ManagerComment c) =>
        _anchor.ScopeType == CommentScopes.Record && c.ScopeType == CommentScopes.Record &&
        string.Equals(c.RecordKey, _anchor.RecordKey, StringComparison.OrdinalIgnoreCase) &&
        string.Equals(c.TableName, _anchor.TableName, StringComparison.OrdinalIgnoreCase);

    private bool MatchesSheet(ManagerComment c) =>
        !string.IsNullOrWhiteSpace(_anchor.SheetName) && c.ScopeType != CommentScopes.Manager &&
        string.Equals(c.SheetName, _anchor.SheetName, StringComparison.OrdinalIgnoreCase);

    private void UpdateScopeButtons()
    {
        var roots = _all.Where(c => !c.IsReply && StatusMatches(c.Status)).ToList();
        int rec = roots.Count(MatchesRecord), sheet = roots.Count(MatchesSheet), all = roots.Count;
        _scopeButtons[0].Text = T("comments.scope.record", "This Record ({0})", rec);
        _scopeButtons[1].Text = T("comments.scope.sheet", "This Sheet ({0})", sheet);
        _scopeButtons[2].Text = T("comments.scope.all", "All ({0})", all);
        for (int i = 0; i < _scopeButtons.Length; i++)
        {
            bool on = (int)_scopeFilter == i;
            _scopeButtons[i].BackColor = on ? Accent : CardBack;
            _scopeButtons[i].ForeColor = on ? Color.White : TextPrimary;
        }
    }

    // =========================================================================
    // 7. FEED
    // =========================================================================
    private int FeedInnerWidth() => Math.Max(0, _feed.ClientSize.Width - _feed.Padding.Horizontal - SystemInformation.VerticalScrollBarWidth);

    private void RenderFeed()
    {
        if (IsDisposed) return;
        int width = FeedInnerWidth();
        if (width <= 0) return;
        _lastFeedWidth = width;

        bool archivedView = _statusCombo.SelectedIndex == 2;
        var roots = _all
            .Where(c => !c.IsReply && StatusMatches(c.Status))
            .Where(c => _scopeFilter switch
            {
                ScopeFilter.Record => MatchesRecord(c),
                ScopeFilter.Sheet => MatchesSheet(c),
                _ => true
            })
            .OrderByDescending(c => c.CreatedAt)
            .ThenByDescending(c => c.CommentId)
            .ToList();
        var repliesByParent = _all.Where(c => c.IsReply)
            .GroupBy(c => c.ParentCommentId!.Value)
            .ToDictionary(g => g.Key, g => g.OrderBy(r => r.CreatedAt).ThenBy(r => r.CommentId).ToList());

        _feed.SuspendLayout();
        try
        {
            foreach (Control old in _feed.Controls.OfType<Control>().ToList())
            {
                _feed.Controls.Remove(old);
                if (!ReferenceEquals(old, _emptyLabel)) old.Dispose();
            }

            if (roots.Count == 0)
            {
                _emptyLabel.Text = T("comments.empty", "No comments match this filter.");
                _feed.Controls.Add(_emptyLabel);
                return;
            }

            foreach (var root in roots)
            {
                repliesByParent.TryGetValue(root.CommentId, out var replies);
                var visibleReplies = (replies ?? new List<ManagerComment>())
                    .Where(r => archivedView || r.Status != CommentStatuses.Archived).ToList();
                _feed.Controls.Add(BuildRootCard(root, visibleReplies, width));
            }
        }
        finally { _feed.ResumeLayout(true); }
    }

    private Control BuildRootCard(ManagerComment root, List<ManagerComment> replies, int width)
    {
        var card = NewCard(width, CardBack);
        int inner = width - 2 - card.Padding.Horizontal;

        // Anchor pill + status badge
        var top = new FlowLayoutPanel { AutoSize = true, WrapContents = true, FlowDirection = FlowDirection.LeftToRight, Margin = new Padding(0, 0, 0, 4), MaximumSize = new Size(inner, 0) };
        string anchorText = root.ScopeType switch
        {
            CommentScopes.Record => $"📍 {(string.IsNullOrWhiteSpace(root.RecordLabel) ? root.RecordKey : root.RecordLabel)}" +
                                    (string.IsNullOrWhiteSpace(root.ColumnHeader) ? "" : $" · {root.ColumnHeader}"),
            CommentScopes.Sheet => $"📄 {root.SheetName}",
            _ => "💬 " + T("comments.general", "General")
        };
        var link = new LinkLabel { Text = anchorText, AutoSize = true, MaximumSize = new Size(Math.Max(S(60), inner - S(80)), 0), Margin = new Padding(0, 0, 6, 0), Enabled = root.ScopeType != CommentScopes.Manager };
        link.LinkClicked += (_, _) => NavigateRequested?.Invoke(root);
        top.Controls.Add(link);
        top.Controls.Add(StatusBadge(root.Status));
        card.Controls.Add(top);

        AddCommentBlock(card, root, inner, isReply: false, parent: root);

        if (root.Status == CommentStatuses.Resolved && root.ResolvedAt.HasValue)
            card.Controls.Add(Wrapped(T("comments.resolvedBy", "Resolved by {0} · {1}", AuthorText(root.ResolvedByUsername, root.ResolvedByDisplayName), LocalTime(root.ResolvedAt.Value)), BadgeResolved.Fore, inner, 8f));
        else if (root.Status == CommentStatuses.Archived && root.ArchivedAt.HasValue)
            card.Controls.Add(Wrapped(T("comments.archivedBy", "Archived by {0} · {1}", AuthorText(root.ArchivedByUsername, root.ArchivedByDisplayName), LocalTime(root.ArchivedAt.Value)), TextMuted, inner, 8f));

        AddRootActions(card, root, inner);

        foreach (var reply in replies)
        {
            var box = new FlowLayoutPanel
            {
                AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false,
                Margin = new Padding(14, 6, 0, 0), Padding = new Padding(6, 2, 0, 2), BackColor = Color.Transparent
            };
            box.Paint += (_, e) => e.Graphics.DrawLine(new Pen(CardBorder, 2), 0, 0, 0, box.Height);
            AddCommentBlock(box, reply, inner - 20, isReply: true, parent: root);
            card.Controls.Add(box);
        }
        return card;
    }

    private FlowLayoutPanel NewCard(int width, Color back) => new()
    {
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        FlowDirection = FlowDirection.TopDown,
        WrapContents = false,
        BackColor = back,
        Padding = new Padding(8),
        Margin = new Padding(0, 0, 0, 8),
        MinimumSize = new Size(width, 0),
        MaximumSize = new Size(width, 0)
    };

    private static Label Wrapped(string text, Color fore, int maxWidth, float size = 9f, FontStyle style = FontStyle.Regular)
    {
        var l = MakeLabel(text, fore, style, size);
        l.MaximumSize = new Size(Math.Max(40, maxWidth), 0);
        l.Margin = new Padding(0, 2, 0, 2);
        return l;
    }

    private static Label StatusBadge(string status)
    {
        var (back, fore, text) = status switch
        {
            CommentStatuses.Resolved => (BadgeResolved.Back, BadgeResolved.Fore, T("comments.status.resolved", "Resolved")),
            CommentStatuses.Archived => (BadgeArchived.Back, BadgeArchived.Fore, T("comments.status.archived", "Archived")),
            _ => (BadgeOpen.Back, BadgeOpen.Fore, T("comments.status.open", "Open"))
        };
        return new Label { Text = text, AutoSize = true, BackColor = back, ForeColor = fore, Padding = new Padding(5, 1, 5, 1), Font = new Font("Segoe UI", 8f, FontStyle.Bold), Margin = new Padding(0, 1, 0, 0) };
    }

    private void AddCommentBlock(Control host, ManagerComment c, int innerWidth, bool isReply, ManagerComment parent)
    {
        string meta = AuthorText(c.AuthorUsername, c.AuthorDisplayName) + " · " + LocalTime(c.CreatedAt) +
                      (c.IsEdited ? " " + T("comments.edited", "(edited)") : "");
        host.Controls.Add(Wrapped(meta, TextMuted, innerWidth, 8.5f, FontStyle.Bold));

        if (_editingId == c.CommentId)
        {
            var edit = new TextBox { Multiline = true, Height = 56, Width = Math.Max(120, innerWidth), MaxLength = 2000, Text = c.Body, ScrollBars = ScrollBars.Vertical, Margin = new Padding(0, 2, 0, 2) };
            var save = new LinkLabel { Text = T("comments.save", "Save"), AutoSize = true, Margin = new Padding(0, 0, 10, 0) };
            var cancel = new LinkLabel { Text = T("comments.cancel", "Cancel"), AutoSize = true };
            save.LinkClicked += (_, _) =>
            {
                string text = edit.Text.Trim();
                if (text.Length == 0) { ShowError(T("comments.err.empty", "Comment cannot be empty.")); return; }
                long id = c.CommentId; _editingId = 0;
                RunMutation(() => CommentsRepository.EditComment(_managerKey, id, CurrentUserId, text));
            };
            cancel.LinkClicked += (_, _) => { _editingId = 0; RenderFeed(); };
            host.Controls.Add(edit);
            host.Controls.Add(new FlowLayoutPanel { AutoSize = true, Controls = { save, cancel }, Margin = new Padding(0) });
            return;
        }

        host.Controls.Add(Wrapped(c.Body, TextPrimary, innerWidth));

        if (isReply) AddReplyActions(host, c, parent);
    }

    private LinkLabel Action(string text, Action onClick, Color? color = null)
    {
        var l = new LinkLabel { Text = text, AutoSize = true, Margin = new Padding(0, 2, 12, 0) };
        if (color.HasValue) { l.LinkColor = color.Value; l.ActiveLinkColor = color.Value; }
        l.LinkClicked += (_, _) => { if (!_busy && !IsOffline) onClick(); };
        return l;
    }

    private void AddRootActions(Control card, ManagerComment root, int inner)
    {
        if (IsOffline) return;
        bool moderate = AuthContext.CanModerateComments(_managerKey);
        bool canComment = AuthContext.CanComment(_managerKey);
        bool own = root.AuthorUserId == CurrentUserId;
        bool open = root.Status == CommentStatuses.Open;

        var row = new FlowLayoutPanel { AutoSize = true, WrapContents = true, MaximumSize = new Size(inner, 0), Margin = new Padding(0, 4, 0, 0) };
        if (canComment && open)
            row.Controls.Add(Action(T("comments.reply", "Reply"), () => { _replyToComment = root; ApplyComposerState(); _input.Focus(); }));
        if (own && open)
            row.Controls.Add(Action(T("comments.edit", "Edit"), () => { _editingId = root.CommentId; RenderFeed(); }));
        if (moderate && root.Status != CommentStatuses.Archived)
        {
            bool resolved = root.Status == CommentStatuses.Resolved;
            row.Controls.Add(Action(resolved ? T("comments.reopen", "Reopen") : T("comments.resolve", "Resolve"),
                () => RunMutation(() => CommentsRepository.SetResolved(_managerKey, root.CommentId, CurrentUserId, !resolved))));
        }
        if (root.Status != CommentStatuses.Archived && (moderate || (own && open)))
            row.Controls.Add(Action(T("comments.archive", "Archive"), () => ConfirmArchive(root.CommentId), DangerText));
        if (root.Status == CommentStatuses.Archived && moderate)
            row.Controls.Add(Action(T("comments.unarchive", "Unarchive"),
                () => RunMutation(() => CommentsRepository.SetArchived(_managerKey, root.CommentId, CurrentUserId, false))));
        if (row.Controls.Count > 0) card.Controls.Add(row);
    }

    private void AddReplyActions(Control host, ManagerComment reply, ManagerComment parent)
    {
        if (IsOffline || reply.Status == CommentStatuses.Archived) return;
        bool own = reply.AuthorUserId == CurrentUserId;
        bool parentOpen = parent.Status == CommentStatuses.Open;
        bool moderate = AuthContext.CanModerateComments(_managerKey);

        var row = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0) };
        if (own && parentOpen)
            row.Controls.Add(Action(T("comments.edit", "Edit"), () => { _editingId = reply.CommentId; RenderFeed(); }));
        if ((own && parentOpen) || moderate)
            row.Controls.Add(Action(T("comments.archive", "Archive"), () => ConfirmArchive(reply.CommentId), DangerText));
        if (row.Controls.Count > 0) host.Controls.Add(row);
    }

    private void ConfirmArchive(long commentId)
    {
        var r = MessageBox.Show(this, T("comments.archive.confirm", "Archive this comment?"), T("comments.title", "Comments"),
            MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (r != DialogResult.Yes) return;
        RunMutation(() => CommentsRepository.SetArchived(_managerKey, commentId, CurrentUserId, true));
    }

    // =========================================================================
    // 8. COMPOSER
    // =========================================================================
    private void RebuildScopeCombo()
    {
        if (IsDisposed) return;
        object? prev = _scopeCombo.SelectedItem;
        string prevText = (prev as ScopeItem)?.Text ?? string.Empty;
        _scopeCombo.Items.Clear();

        if (_anchor.ScopeType == CommentScopes.Record)
            _scopeCombo.Items.Add(new ScopeItem { Text = T("comments.attach.record", "Selected Record: {0}", _anchor.DisplaySummary), Anchor = _anchor });
        if (!string.IsNullOrWhiteSpace(_anchor.SheetName))
            _scopeCombo.Items.Add(new ScopeItem
            {
                Text = T("comments.attach.sheet", "This Sheet: {0}", _anchor.SheetName),
                Anchor = new CommentAnchor { ScopeType = CommentScopes.Sheet, SheetName = _anchor.SheetName, CellAddress = _anchor.CellAddress }
            });
        _scopeCombo.Items.Add(new ScopeItem { Text = T("comments.attach.general", "General (Manager)"), Anchor = new CommentAnchor() });

        int idx = 0;
        if (_input.TextLength > 0 && prevText.Length > 0)
            for (int i = 0; i < _scopeCombo.Items.Count; i++)
                if (((ScopeItem)_scopeCombo.Items[i]).Text == prevText) { idx = i; break; }
        _scopeCombo.SelectedIndex = idx;
    }

    /// <summary>Re-evaluates access-dependent UI (composer / moderation actions) after the access level changed.</summary>
    public void RefreshAccessUi()
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed) return;
                ApplyComposerState();
                RenderFeed();
            }));
        }
        else
        {
            ApplyComposerState();
            RenderFeed();
        }
    }

    private void ApplyComposerState()
    {
        bool replying = _replyToComment != null;
        _replyBanner.Visible = replying;
        _scopeRow.Visible = !replying;
        if (replying)
            _replyLabel.Text = T("comments.replyingTo", "Replying to @{0}", _replyToComment!.AuthorUsername ?? "unknown");

        bool allowed = !string.IsNullOrEmpty(_managerKey) && AuthContext.CanComment(_managerKey) && !IsOffline && !_busy;
        _input.Enabled = allowed;
        _scopeCombo.Enabled = allowed;
        _postButton.Enabled = allowed && _input.Text.Trim().Length > 0;
        _postButton.BackColor = _postButton.Enabled ? Accent : Color.FromArgb(168, 199, 250);
        if (IsOffline) _input.PlaceholderText = T("comments.offline.disabled", "Posting & moderation disabled while offline.");
        else _input.PlaceholderText = T("comments.placeholder", "Add a comment... (Ctrl+Enter to post)");
    }

    private void ShowError(string? message)
    {
        bool has = !string.IsNullOrWhiteSpace(message);
        _errorLabel.Text = message ?? string.Empty;
        _errorLabel.Visible = has;
        _composer.PerformLayout();
    }

    private void PostFromComposer()
    {
        if (_busy || IsOffline || !_postButton.Enabled) return;
        string text = _input.Text.Trim();
        if (text.Length == 0) return;

        CommentAnchor anchor = (_scopeCombo.SelectedItem as ScopeItem)?.Anchor ?? new CommentAnchor();
        long? parentId = _replyToComment?.CommentId;
        string key = _managerKey;
        int uid = CurrentUserId;

        RunMutation(() => CommentsRepository.PostComment(key, anchor, uid, text, parentId), onSuccess: () =>
        {
            _suppressUi = true;
            _input.Clear();
            _suppressUi = false;
            _replyToComment = null;
        });
    }

    // =========================================================================
    // 9. MUTATIONS (Task.Run; never touches Excel COM)
    // =========================================================================
    private void RunMutation(Action work, Action? onSuccess = null)
    {
        if (_busy || IsDisposed) return;
        _busy = true;
        ShowError(null);
        ApplyComposerState();

        Task.Run(() =>
        {
            string? error = null;
            try { work(); }
            catch (Exception ex) { error = ex.Message; }

            try
            {
                if (IsDisposed || !IsHandleCreated) return;
                BeginInvoke(new Action(() =>
                {
                    _busy = false;
                    if (error != null)
                    {
                        ShowError(error);
                        ApplyComposerState();
                        RenderFeed();
                        return;
                    }
                    onSuccess?.Invoke();
                    ApplyComposerState();
                    TriggerRefresh();
                    CountsChanged?.Invoke();
                }));
            }
            catch { }
        });
    }
}
