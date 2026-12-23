namespace SKSB_App.Core.RuntimeUI.Notifications;

using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;

/// <summary>Compact per-user notification delivery settings (toast, sound, quiet hours, alert categories).</summary>
public sealed partial class NotificationSettingsDialog : Form
{
    private static readonly Color Indigo = Color.FromArgb(0x4F, 0x46, 0xE5);
    private static readonly Color PageBg = Color.FromArgb(248, 250, 252);
    private static readonly Color CardBorder = Color.FromArgb(0xE2, 0xE8, 0xF0);
    private static readonly Color Muted = Color.FromArgb(0x64, 0x74, 0x8B);
    private static readonly Color HeadText = Color.FromArgb(0x0F, 0x17, 0x2A);

    private readonly UserNotificationPreferences _original;
    private readonly Action<UserNotificationPreferences>? _onSave;
    private readonly CheckBox _chkToast = new();
    private readonly CheckBox _chkSound = new();
    private readonly CheckBox _chkQuiet = new();
    private readonly DateTimePicker _dtpStart = new();
    private readonly DateTimePicker _dtpEnd = new();
    private readonly CheckBox _chkComments = new();
    private readonly CheckBox _chkManagerEdits = new();
    private readonly CheckBox _chkExpiries = new();
    private readonly CheckBox _chkFileErrors = new();
    private readonly CheckBox _chkUpdates = new();

    public UserNotificationPreferences Result { get; private set; }

    public NotificationSettingsDialog(UserNotificationPreferences current, Action<UserNotificationPreferences>? onSave = null)
    {
        _original = current ?? new UserNotificationPreferences();
        _onSave = onSave;
        Result = _original.Clone();

        SuspendLayout();
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9f);
        Text = Loc.T("notifications.settings.title");
        FormBorderStyle = FormBorderStyle.Sizable;
        MinimumSize = new Size(640, 480);
        StartPosition = FormStartPosition.CenterParent;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        BackColor = PageBg;
        ClientSize = new Size(700, 520);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Padding = new Padding(12, 12, 12, 8),
            BackColor = PageBg
        };
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));

        var body = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoScroll = true,
            BackColor = PageBg,
            Padding = new Padding(8)
        };

        // Delivery
        _chkToast.Text = Loc.T("notifications.settings.toastEnabled");
        _chkSound.Text = Loc.T("notifications.settings.soundEnabled");
        body.Controls.Add(MakeCard(Loc.T("notifications.settings.delivery"), card =>
        {
            card.Controls.Add(Wrap(_chkToast));
            card.Controls.Add(Wrap(_chkSound));
        }));

        // Quiet hours
        _chkQuiet.Text = Loc.T("notifications.settings.quietHoursToggle");
        foreach (var dtp in new[] { _dtpStart, _dtpEnd })
        {
            dtp.Format = DateTimePickerFormat.Custom;
            dtp.CustomFormat = "HH:mm";
            dtp.ShowUpDown = true;
            dtp.Width = 64;
            dtp.Margin = new Padding(0, 0, 6, 0);
        }
        _chkQuiet.CheckedChanged += (_, _) => UpdateQuietEnabled();
        body.Controls.Add(MakeCard(Loc.T("notifications.settings.quietHours"), card =>
        {
            card.Controls.Add(Wrap(_chkQuiet));
            var row = new FlowLayoutPanel
            {
                AutoSize = true,
                WrapContents = false,
                Margin = new Padding(20, 2, 0, 2),
                BackColor = Color.White
            };
            row.Controls.Add(_dtpStart);
            row.Controls.Add(new Label
            {
                AutoSize = true,
                Text = Loc.T("notifications.settings.quietHoursTo"),
                Margin = new Padding(0, 4, 6, 0),
                ForeColor = Muted
            });
            row.Controls.Add(_dtpEnd);
            card.Controls.Add(row);
            card.Controls.Add(new Label
            {
                AutoSize = true,
                MaximumSize = new Size(520, 0),
                Text = Loc.T("notifications.settings.quietHoursHint"),
                ForeColor = Muted,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Italic),
                Margin = new Padding(20, 4, 0, 2)
            });
        }));

        // Categories
        _chkComments.Text = Loc.T("notifications.settings.catComments");
        _chkManagerEdits.Text = Loc.T("notifications.settings.catManagerEdits");
        _chkExpiries.Text = Loc.T("notifications.settings.catExpiries");
        _chkFileErrors.Text = Loc.T("notifications.settings.catFileErrors");
        _chkUpdates.Text = Loc.T("notifications.settings.catUpdatesGeneral");
        body.Controls.Add(MakeCard(Loc.T("notifications.settings.categories"), card =>
        {
            foreach (var c in new[] { _chkComments, _chkManagerEdits, _chkExpiries, _chkFileErrors, _chkUpdates })
                card.Controls.Add(Wrap(c));
        }));

        // Footer
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            RowCount = 1,
            BackColor = PageBg
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var lnkReset = new LinkLabel
        {
            AutoSize = true,
            Text = Loc.T("notifications.settings.resetDefaults"),
            Anchor = AnchorStyles.Left,
            LinkColor = Muted,
            ActiveLinkColor = Indigo
        };
        lnkReset.LinkClicked += (_, _) => LoadFrom(new UserNotificationPreferences { UserId = _original.UserId });
        var btnCancel = new Button
        {
            Text = Loc.T("notifications.settings.cancel"),
            DialogResult = DialogResult.Cancel,
            Size = new Size(84, 30),
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.White,
            UseVisualStyleBackColor = false,
            Margin = new Padding(0, 4, 8, 4)
        };
        btnCancel.FlatAppearance.BorderColor = CardBorder;
        var btnSave = new Button
        {
            Text = Loc.T("notifications.settings.save"),
            Size = new Size(84, 30),
            FlatStyle = FlatStyle.Flat,
            BackColor = Indigo,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            UseVisualStyleBackColor = false,
            Margin = new Padding(0, 4, 0, 4)
        };
        btnSave.FlatAppearance.BorderSize = 0;
        btnSave.Click += (_, _) => SaveAndClose();
        footer.Controls.Add(lnkReset, 0, 0);
        footer.Controls.Add(btnCancel, 1, 0);
        footer.Controls.Add(btnSave, 2, 0);

        var tabs = new TabControl { Dock = DockStyle.Fill };
        var tabDesktop = new TabPage(Loc.T("notifications.settings.tabDesktop")) { BackColor = PageBg };
        var tabTelegram = new TabPage(Loc.T("notifications.settings.tabTelegram")) { BackColor = PageBg };
        var tabRules = new TabPage(Loc.T("notifications.settings.tabRules")) { BackColor = PageBg };
        tabDesktop.Controls.Add(body);
        BuildTelegramTab(tabTelegram);
        BuildRulesTab(tabRules);
        tabs.TabPages.AddRange(new[] { tabDesktop, tabTelegram, tabRules });
        root.Controls.Add(tabs, 0, 0);
        root.Controls.Add(footer, 0, 1);
        Controls.Add(root);
        AcceptButton = btnSave;
        CancelButton = btnCancel;

        LoadFrom(_original);
        ResumeLayout(true);
        Shown += (_, _) => LoadBotDataAsync();
    }

    private static Control Wrap(CheckBox cb)
    {
        cb.AutoSize = true;
        cb.Margin = new Padding(0, 3, 0, 3);
        return cb;
    }

    private static Panel MakeCard(string title, Action<FlowLayoutPanel> fill)
    {
        var card = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(12, 8, 12, 8),
            BackColor = Color.White,
            Margin = new Padding(0, 0, 0, 8),
            MinimumSize = new Size(560, 0)
        };
        card.Controls.Add(new Label
        {
            AutoSize = true,
            Text = title,
            Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
            ForeColor = HeadText,
            Margin = new Padding(0, 0, 0, 4)
        });
        fill(card);
        card.Paint += (_, e) =>
        {
            using var pen = new Pen(CardBorder);
            e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
        };
        return card;
    }

    private void UpdateQuietEnabled()
    {
        _dtpStart.Enabled = _chkQuiet.Checked;
        _dtpEnd.Enabled = _chkQuiet.Checked;
    }

    private static DateTime AtTime(TimeSpan t) => DateTime.Today.Add(t);

    private static bool GroupEnabled(UserNotificationPreferences p, string[] group)
        => !group.Any(p.IsCategoryMuted);

    private void LoadFrom(UserNotificationPreferences p)
    {
        _chkToast.Checked = p.ToastEnabled;
        _chkSound.Checked = p.SoundEnabled;
        _chkQuiet.Checked = p.QuietHoursEnabled;
        _dtpStart.Value = AtTime(p.QuietStart);
        _dtpEnd.Value = AtTime(p.QuietEnd);
        _chkComments.Checked = GroupEnabled(p, NotificationCategoryGroups.Comments);
        _chkManagerEdits.Checked = GroupEnabled(p, NotificationCategoryGroups.ManagerEdits);
        _chkExpiries.Checked = GroupEnabled(p, NotificationCategoryGroups.Expiries);
        _chkFileErrors.Checked = GroupEnabled(p, NotificationCategoryGroups.FileErrors);
        _chkUpdates.Checked = GroupEnabled(p, NotificationCategoryGroups.UpdatesGeneral);
        UpdateQuietEnabled();
    }

    private void SaveAndClose()
    {
        var r = _original.Clone();
        r.ToastEnabled = _chkToast.Checked;
        r.SoundEnabled = _chkSound.Checked;
        r.QuietHoursEnabled = _chkQuiet.Checked;
        r.QuietStart = _dtpStart.Value.TimeOfDay;
        r.QuietEnd = _dtpEnd.Value.TimeOfDay;

        var known = NotificationCategoryGroups.Comments
            .Concat(NotificationCategoryGroups.ManagerEdits)
            .Concat(NotificationCategoryGroups.Expiries)
            .Concat(NotificationCategoryGroups.FileErrors)
            .Concat(NotificationCategoryGroups.UpdatesGeneral)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        // Keep any muted keys outside the UX groups untouched.
        var muted = r.MutedCategories.Where(c => !known.Contains(c)).ToList();
        void AddIfOff(CheckBox cb, string[] group) { if (!cb.Checked) muted.AddRange(group); }
        AddIfOff(_chkComments, NotificationCategoryGroups.Comments);
        AddIfOff(_chkManagerEdits, NotificationCategoryGroups.ManagerEdits);
        AddIfOff(_chkExpiries, NotificationCategoryGroups.Expiries);
        AddIfOff(_chkFileErrors, NotificationCategoryGroups.FileErrors);
        AddIfOff(_chkUpdates, NotificationCategoryGroups.UpdatesGeneral);
        r.MutedCategories = muted;

        Result = r;
        _onSave?.Invoke(r);
        DialogResult = DialogResult.OK;
        Close();
    }
}
