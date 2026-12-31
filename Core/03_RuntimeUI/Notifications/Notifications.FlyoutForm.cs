namespace SKSB_App.Core.RuntimeUI.Notifications;

using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;

/// <summary>Borderless drop-shadow flyout listing the current user's unresolved notifications.</summary>
public sealed class NotificationFlyoutForm : Form
{
    private const int CS_DROPSHADOW = 0x00020000;
    private const int BaseWidth = 410;
    private const int BaseHeight = 480;
    private const int HeaderHeight = 76;
    private const int DebugFooterHeight = 36;

    private static readonly Color Indigo = Color.FromArgb(0x4F, 0x46, 0xE5);
    private static readonly Color Red = Color.FromArgb(0xDC, 0x26, 0x26);
    private static readonly Color Amber = Color.FromArgb(0xD9, 0x77, 0x06);
    private static readonly Color AmberTint = Color.FromArgb(0xFF, 0xFB, 0xEB);
    private static readonly Color UrgentTint = Color.FromArgb(0xFE, 0xF2, 0xF2);
    private static readonly Color HoverTint = Color.FromArgb(0xF1, 0xF5, 0xF9);
    private static readonly Color BodyText = Color.FromArgb(0x47, 0x55, 0x69);
    private static readonly Color MutedText = Color.FromArgb(0x64, 0x74, 0x8B);
    private static readonly Color LinkBlue = Color.FromArgb(0x25, 0x63, 0xEB);

    private readonly Action<UserNotification> _onActivate;
    private readonly Action<UserNotification> _onDismiss;
    private readonly Action _onClearAll;
    private readonly Action<bool>? _onDebugTest;
    private readonly Action? _onOpenSettings;
    private readonly Func<bool>? _isSoundMutedOverride;
    private readonly Action<bool>? _onToggleMute;
    private readonly Button _btnSettings;
    private readonly Panel _header;
    private readonly ToolTip _toolTip = new();
    private readonly Label _lblTitle;
    private readonly Button _btnAll;
    private readonly Button _btnUrgent;
    private readonly Button _btnExpiries;
    private readonly Button _btnMute;
    private readonly Button _btnClear;
    private readonly FlowLayoutPanel _list;
    private Rectangle _anchorScreen;
    private NotificationSnapshot _snapshot;
    private enum FilterMode { All, Urgent, Expiries }
    private FilterMode _filter = FilterMode.All;
    private bool _loaded;

    public NotificationFlyoutForm(NotificationSnapshot snapshot, Action<UserNotification> onActivate,
        Action<UserNotification> onDismiss, Action onClearAll, Action<bool>? onDebugTest = null,
        Action? onOpenSettings = null, Func<bool>? isSoundMutedOverride = null, Action<bool>? onToggleMute = null)
    {
        _onOpenSettings = onOpenSettings;
        _isSoundMutedOverride = isSoundMutedOverride;
        _onToggleMute = onToggleMute;
        _snapshot = snapshot;
        _onActivate = onActivate;
        _onDismiss = onDismiss;
        _onClearAll = onClearAll;
        _onDebugTest = onDebugTest;

        SuspendLayout();
        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.Manual;
        KeyPreview = true;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9f, FontStyle.Regular);
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(BaseWidth, BaseHeight);

        _list = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoScroll = true,
            BackColor = Color.White,
            Padding = new Padding(0, 4, 0, 4)
        };
        Controls.Add(_list);

#if DEBUG
        var footer = new Panel { Dock = DockStyle.Bottom, Height = DebugFooterHeight, BackColor = Color.FromArgb(0xF8, 0xFA, 0xFC) };
        var btnNormal = MakeButton("+ Test Normal", 8, 6, 110, 24);
        var btnUrgent = MakeButton("+ Test Urgent", 124, 6, 110, 24);
        btnNormal.Click += (_, _) => _onDebugTest?.Invoke(false);
        btnUrgent.Click += (_, _) => _onDebugTest?.Invoke(true);
        footer.Controls.Add(btnNormal);
        footer.Controls.Add(btnUrgent);
        Controls.Add(footer);
#endif

        _header = new Panel { Dock = DockStyle.Top, Height = HeaderHeight, Width = BaseWidth, BackColor = Color.White };
        var header = _header;
        header.Resize += (_, _) => LayoutHeaderButtons();
        _lblTitle = new Label
        {
            AutoSize = true,
            Location = new Point(16, 12),
            Font = new Font("Segoe UI", 11f, FontStyle.Bold),
            ForeColor = Color.FromArgb(0x0F, 0x17, 0x2A)
        };
        _btnClear = MakeButton("", BaseWidth - 16 - 80, 10, 80, 26);
        _btnSettings = MakeButton("⚙", BaseWidth - 16 - 80 - 4 - 30, 10, 30, 26);
        _toolTip.SetToolTip(_btnSettings, Loc.T("notifications.settings.tooltip"));
        _btnSettings.Click += (_, _) =>
        {
            Close();
            _onOpenSettings?.Invoke();
        };
        _btnMute = MakeButton("", BaseWidth - 16 - 80 - 4 - 30 - 4 - 74, 10, 74, 26);
        _btnAll = MakeButton("", 16, 44, 60, 24);
        _btnUrgent = MakeButton("", 82, 44, 76, 24);
        _btnClear.Click += (_, _) =>
        {
            Close();
            _onClearAll();
            // Sticky items stay until resolved at the source.
            _snapshot.Items.RemoveAll(n => !n.IsSticky);
            _snapshot.UnresolvedCount = _snapshot.Items.Count;
            _snapshot.UrgentCount = _snapshot.Items.Count(n => n.IsUrgent);
        };
        _btnMute.Click += (_, _) =>
        {
            bool newMuted = !IsSoundMuted();
            if (_onToggleMute != null) _onToggleMute(newMuted);
            else NotificationAudio.SetMuted(newMuted);
            ApplyHeaderText();
        };
        _btnExpiries = MakeButton("", 164, 44, 80, 24);
        _btnAll.Click += (_, _) => SetFilter(FilterMode.All);
        _btnUrgent.Click += (_, _) => SetFilter(FilterMode.Urgent);
        _btnExpiries.Click += (_, _) => SetFilter(FilterMode.Expiries);
        var divider = new Panel { Dock = DockStyle.Bottom, Height = 1, BackColor = Color.FromArgb(0xE2, 0xE8, 0xF0) };
        header.Controls.AddRange(new Control[] { _lblTitle, _btnClear, _btnSettings, _btnMute, _btnAll, _btnUrgent, _btnExpiries, divider });
        Controls.Add(header);

        ApplyHeaderText();
        ResumeLayout(false);

        Deactivate += (_, _) => { if (!IsDisposed && Visible) Close(); };
        KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Escape) { e.Handled = true; Close(); }
        };
    }

    protected override CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.ClassStyle |= CS_DROPSHADOW;
            return cp;
        }
    }

    protected override bool ShowWithoutActivation => false;

    /// <summary>Shows the flyout right-aligned beneath <paramref name="anchor"/> (screen rectangle of the bell).</summary>
    public void ShowAt(Rectangle anchorScreen, IWin32Window? owner)
    {
        _anchorScreen = anchorScreen;
        if (owner != null) Show(owner); else Show();
        Activate();
    }

    public void UpdateItems(NotificationSnapshot snapshot)
    {
        _snapshot = snapshot;
        ApplyHeaderText();
        if (_loaded && !IsDisposed) Rebuild(reposition: false);
    }

    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        _loaded = true;
        ApplyHeaderText();
        Rebuild(reposition: true);
    }

    private int S(int v) => (int)Math.Round(v * DeviceDpi / 96.0);

    private Button MakeButton(string text, int x, int y, int w, int h)
    {
        var b = new Button
        {
            Text = text,
            Location = new Point(x, y),
            Size = new Size(w, h),
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.White,
            ForeColor = Color.FromArgb(0x33, 0x41, 0x55),
            Cursor = Cursors.Hand,
            TabStop = false,
            UseVisualStyleBackColor = false,
            Font = new Font("Segoe UI", 8.5f, FontStyle.Regular)
        };
        b.FlatAppearance.BorderColor = Color.FromArgb(0xE2, 0xE8, 0xF0);
        b.FlatAppearance.MouseOverBackColor = HoverTint;
        return b;
    }

    private bool IsSoundMuted() => _isSoundMutedOverride?.Invoke() ?? NotificationAudio.IsMuted;

    private void ApplyHeaderText()
    {
        _lblTitle.Text = Loc.T("notifications.title");
        _btnAll.Text = Loc.T("notifications.filter.all");
        _btnUrgent.Text = Loc.T("notifications.filter.urgent");
        _btnClear.Text = Loc.T("notifications.clearAll");
        _btnMute.Text = IsSoundMuted() ? Loc.T("notifications.unmute") : Loc.T("notifications.mute");
        _btnExpiries.Text = Loc.T("notifications.filter.expiries");
        StylePill(_btnAll, _filter == FilterMode.All);
        StylePill(_btnUrgent, _filter == FilterMode.Urgent);
        StylePill(_btnExpiries, _filter == FilterMode.Expiries);

        // Position pills by measured text width so localized labels never clip or overlap.
        int x = S(16), gap = S(6);
        foreach (var b in new[] { _btnAll, _btnUrgent, _btnExpiries })
        {
            int w = TextRenderer.MeasureText(b.Text, b.Font).Width + S(24);
            b.SetBounds(x, S(44), w, S(24));
            x += w + gap;
        }
        LayoutHeaderButtons();
    }

    /// <summary>Right-aligns Clear / Settings / Mute using measured widths against the header's real client width.</summary>
    private void LayoutHeaderButtons()
    {
        if (_header == null || _btnClear == null) return;
        int right = _header.ClientSize.Width - S(16);
        int gap = S(4), y = S(10), h = S(26);
        int wClear = TextRenderer.MeasureText(_btnClear.Text, _btnClear.Font).Width + S(20);
        int wMute = TextRenderer.MeasureText(_btnMute.Text, _btnMute.Font).Width + S(20);
        int wSet = S(30);
        _btnClear.SetBounds(right - wClear, y, wClear, h);
        right -= wClear + gap;
        _btnSettings.SetBounds(right - wSet, y, wSet, h);
        right -= wSet + gap;
        _btnMute.SetBounds(right - wMute, y, wMute, h);
    }

    private static void StylePill(Button b, bool active)
    {
        b.BackColor = active ? Indigo : Color.White;
        b.ForeColor = active ? Color.White : Color.FromArgb(0x33, 0x41, 0x55);
        b.FlatAppearance.BorderColor = active ? Indigo : Color.FromArgb(0xE2, 0xE8, 0xF0);
        b.FlatAppearance.MouseOverBackColor = active ? Indigo : HoverTint;
    }

    private void SetFilter(FilterMode mode)
    {
        if (_filter == mode) return;
        _filter = mode;
        ApplyHeaderText();
        Rebuild(reposition: false);
    }

    // =========================================================================
    // LIST RENDERING
    // =========================================================================
    private void Rebuild(bool reposition)
    {
        _list.SuspendLayout();
        var old = _list.Controls.Cast<Control>().ToList();
        _list.Controls.Clear();
        foreach (var c in old) c.Dispose();

        int scrollbar = SystemInformation.VerticalScrollBarWidth;
        int cardWidth = Math.Max(S(200), _list.ClientSize.Width - S(12) - scrollbar);
        var items = _snapshot.Items.Where(n => _filter switch
        {
            FilterMode.Urgent => n.IsUrgent,
            FilterMode.Expiries => n.IsExpiry,
            _ => true
        }).ToList();
        int contentHeight = _list.Padding.Vertical;

        if (items.Count == 0)
        {
            string msg = _snapshot.IsOffline && _snapshot.Items.Count == 0
                ? Loc.T("notifications.offline")
                : _filter switch
                {
                    FilterMode.Urgent => Loc.T("notifications.empty.urgent"),
                    FilterMode.Expiries => Loc.T("notifications.empty.expiries"),
                    _ => Loc.T("notifications.empty")
                };
            var lbl = new Label
            {
                Text = msg,
                ForeColor = MutedText,
                TextAlign = ContentAlignment.MiddleCenter,
                Margin = new Padding(S(6), S(20), S(6), S(20)),
                Size = new Size(cardWidth, S(60)),
                BackColor = Color.White
            };
            _list.Controls.Add(lbl);
            contentHeight += lbl.Height + lbl.Margin.Vertical;
        }
        else
        {
            foreach (var n in items)
            {
                var card = BuildCard(n, cardWidth);
                _list.Controls.Add(card);
                contentHeight += card.Height + card.Margin.Vertical;
            }
        }
        _list.ResumeLayout(true);

        int chrome = S(HeaderHeight);
#if DEBUG
        chrome += S(DebugFooterHeight);
#endif
        int target = Math.Clamp(chrome + contentHeight, S(200), S(500));
        if (Height != target || reposition)
        {
            Height = target;
            if (reposition) PositionNearAnchor();
        }
    }

    private void PositionNearAnchor()
    {
        if (_anchorScreen.IsEmpty) return;
        var wa = Screen.FromRectangle(_anchorScreen).WorkingArea;
        int x = _anchorScreen.Right - Width;
        int y = _anchorScreen.Bottom + S(6);
        x = Math.Max(wa.Left, Math.Min(x, wa.Right - Width));
        if (y + Height > wa.Bottom) y = Math.Max(wa.Top, _anchorScreen.Top - Height - S(6));
        Location = new Point(x, y);
    }

    private Control BuildCard(UserNotification n, int width)
    {
        bool urgent = n.IsUrgent;
        bool expiryNormal = !urgent && n.IsExpiry;
        Color baseColor = urgent ? UrgentTint : expiryNormal ? AmberTint : Color.White;
        Color accentColor = urgent ? Red : expiryNormal ? Amber : Indigo;
        var card = new Panel
        {
            Width = width,
            BackColor = baseColor,
            Margin = new Padding(S(6), S(3), S(6), S(3)),
            Cursor = Cursors.Hand
        };

        int x0 = S(14);
        var accent = new Panel { Dock = DockStyle.Left, Width = S(4), BackColor = accentColor, Cursor = Cursors.Hand };

        // Only non-urgent, non-sticky items get a Dismiss button; sticky items show a muted lock; other urgent items show nothing.
        bool canDismiss = !n.IsUrgent && !n.IsSticky;
        Control? dismissCtrl = null;
        if (canDismiss)
        {
            string dismissText = Loc.T("notifications.dismiss");
            var dismissFont = new Font("Segoe UI", 8f, FontStyle.Regular);
            int btnW = TextRenderer.MeasureText(dismissText, dismissFont).Width + S(16);
            var btn = new Button
            {
                Text = dismissText,
                Font = dismissFont,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = BodyText,
                Size = new Size(btnW, S(22)),
                Location = new Point(width - S(8) - btnW, S(7)),
                Cursor = Cursors.Hand,
                TabStop = false,
                UseVisualStyleBackColor = false
            };
            btn.FlatAppearance.BorderColor = Color.FromArgb(0xCB, 0xD5, 0xE1);
            btn.FlatAppearance.MouseOverBackColor = HoverTint;
            _toolTip.SetToolTip(btn, dismissText);
            btn.Click += (_, _) =>
            {
                RemoveLocally(n);
                _onDismiss(n);
                Rebuild(reposition: false);
            };
            dismissCtrl = btn;
        }
        else if (n.IsSticky)
        {
            var lockLbl = new Label
            {
                Text = "🔒",
                Font = new Font("Segoe UI Symbol", 8.5f, FontStyle.Regular),
                ForeColor = MutedText,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleCenter,
                Size = new Size(S(26), S(24)),
                Location = new Point(width - S(8) - S(26), S(6)),
                Cursor = Cursors.Default
            };
            _toolTip.SetToolTip(lockLbl, "Stays until resolved");
            dismissCtrl = lockLbl;
        }

        int titleX = x0;
        Label? pill = null;
        if (urgent || expiryNormal)
        {
            var pillFont = new Font("Segoe UI", 7f, FontStyle.Bold);
            string pillText = urgent ? Loc.T("notifications.badge.urgent") : Loc.T("notifications.badge.expiring");
            int pw = TextRenderer.MeasureText(pillText, pillFont).Width + S(8);
            pill = new Label
            {
                Text = pillText,
                Font = pillFont,
                ForeColor = Color.White,
                BackColor = accentColor,
                TextAlign = ContentAlignment.MiddleCenter,
                Size = new Size(pw, S(16)),
                Location = new Point(x0, S(10)),
                Cursor = Cursors.Hand
            };
            titleX = x0 + pw + S(6);
        }

        int titleRight = dismissCtrl != null ? dismissCtrl.Left - S(6) : width - S(12);
        var title = new Label
        {
            Text = n.Title,
            Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
            ForeColor = Color.FromArgb(0x0F, 0x17, 0x2A),
            BackColor = Color.Transparent,
            AutoEllipsis = true,
            Location = new Point(titleX, S(8)),
            Size = new Size(Math.Max(S(40), titleRight - titleX), S(20)),
            Cursor = Cursors.Hand
        };

        var bodyFont = new Font("Segoe UI", 9f, FontStyle.Regular);
        int bodyWidth = width - x0 - S(12);
        int lineH = TextRenderer.MeasureText("Ag", bodyFont).Height;
        int bodyH = 0;
        if (!string.IsNullOrWhiteSpace(n.Body))
        {
            int measured = TextRenderer.MeasureText(n.Body, bodyFont, new Size(bodyWidth, 0), TextFormatFlags.WordBreak).Height;
            bodyH = Math.Min(measured, lineH * (n.IsExpiry ? 6 : 4));
        }
        var body = new Label
        {
            Text = n.Body,
            Font = bodyFont,
            ForeColor = BodyText,
            BackColor = Color.Transparent,
            Location = new Point(x0, S(32)),
            Size = new Size(bodyWidth, bodyH),
            Cursor = Cursors.Hand
        };

        int footerY = S(32) + bodyH + S(4);
        string timeText = FormatRelative(n.UpdatedAt == default ? n.CreatedAt : n.UpdatedAt);
        if (!string.IsNullOrWhiteSpace(n.ManagerKey))
            timeText += $" · {ManagerKeys.DisplayName(n.ManagerKey)}";
        int timeW = S(170);
        var time = new Label
        {
            Text = timeText,
            AutoEllipsis = true,
            Font = new Font("Segoe UI", 8f, FontStyle.Regular),
            ForeColor = MutedText,
            BackColor = Color.Transparent,
            Location = new Point(x0, footerY),
            Size = new Size(timeW, S(16)),
            Cursor = Cursors.Hand
        };
        Label? hint = null;
        string? hintText = n.ActionType switch
        {
            NotificationActions.OpenManager => Loc.T("notifications.action.openManager"),
            NotificationActions.OpenUpdater => Loc.T("notifications.action.updateApp"),
            NotificationActions.OpenBugInbox => "Open Bug Inbox →",
            NotificationActions.OpenOfficeManager => "Open Office Manager →",
            NotificationActions.OpenDictionary => "Open Dictionary →",
            NotificationActions.UpdateOraclePassword => "Update Oracle Password →",
            _ => null
        };
        if (hintText != null)
        {
            hint = new Label
            {
                Text = hintText,
                Font = new Font("Segoe UI", 8f, FontStyle.Regular),
                ForeColor = LinkBlue,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.TopRight,
                Location = new Point(x0 + timeW, footerY),
                Size = new Size(Math.Max(S(40), width - x0 - timeW - S(12)), S(16)),
                Cursor = Cursors.Hand
            };
        }

        card.Height = footerY + S(16) + S(10);
        card.Controls.Add(accent);
        if (pill != null) card.Controls.Add(pill);
        if (dismissCtrl != null) card.Controls.Add(dismissCtrl);
        card.Controls.AddRange(new Control[] { title, body, time });
        if (hint != null) card.Controls.Add(hint);

        void UpdateHover()
        {
            bool inside = card.ClientRectangle.Contains(card.PointToClient(Cursor.Position));
            card.BackColor = inside ? HoverTint : baseColor;
        }
        void Hook(Control c)
        {
            c.MouseEnter += (_, _) => UpdateHover();
            c.MouseLeave += (_, _) => UpdateHover();
        }
        void Activate(object? s, EventArgs e)
        {
            Close();
            _onActivate(n);
        }
        Hook(card);
        foreach (Control c in card.Controls)
        {
            Hook(c);
            if (c != dismissCtrl) c.Click += Activate;
        }
        card.Click += Activate;
        return card;
    }

    private void RemoveLocally(UserNotification n)
    {
        _snapshot.Items.Remove(n);
        _snapshot.UnresolvedCount = Math.Max(0, _snapshot.UnresolvedCount - 1);
        if (n.IsUrgent) _snapshot.UrgentCount = Math.Max(0, _snapshot.UrgentCount - 1);
    }

    private static string FormatRelative(DateTime when)
    {
        DateTime utcWhen = when.Kind == DateTimeKind.Local ? when.ToUniversalTime() : DateTime.SpecifyKind(when, DateTimeKind.Utc);
        var span = DateTime.UtcNow - utcWhen;
        if (span.TotalMinutes < 1) return "Just now";
        if (span.TotalMinutes < 60) return $"{(int)span.TotalMinutes}m ago";
        if (span.TotalHours < 24) return $"{(int)span.TotalHours}h ago";
        return $"{(int)span.TotalDays}d ago";
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _toolTip.Dispose();
        base.Dispose(disposing);
    }
}
