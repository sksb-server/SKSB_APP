namespace SKSB_App.Core.RuntimeUI.Auth;

using System.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.Localization;

/// <summary>
/// Self-service My Profile: Telegram reference selfie (shared Portal avatar), editable personal details &amp; preferences,
/// and a read-only employment / expiry summary. Never shows NRIC, passport number, salary, bank or statutory numbers.
/// </summary>
public sealed class MyProfileDialog : Form
{
    private sealed record Item(string Key, string Text)
    {
        public override string ToString() => Text;
    }

    /// <summary>Circular 88x88 avatar painted with <see cref="AvatarHelper.RenderCircularAvatar"/>.</summary>
    private sealed class AvatarBox : Control
    {
        public Image? Photo { get; set; }
        public string DisplayName { get; set; } = string.Empty;

        public AvatarBox()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(Parent?.BackColor ?? Color.White);
            AvatarHelper.RenderCircularAvatar(e.Graphics, ClientRectangle, Photo, DisplayName, IndigoColor, false);
        }
    }

    private static readonly Color SlateBg = Color.FromArgb(248, 250, 252);
    private static readonly Color SlateBorder = Color.FromArgb(226, 232, 240);
    private static readonly Color SlateMuted = Color.FromArgb(100, 116, 139);
    private static readonly Color SlateText = Color.FromArgb(15, 23, 42);
    private static readonly Color IndigoColor = Color.FromArgb(79, 70, 229);

    private readonly AuthSessionSnapshot _session;
    private readonly CancellationTokenSource _cts = new();
    private readonly Font _titleFont = new("Segoe UI Semibold", 10.5f, FontStyle.Regular);
    private readonly Font _boldFont = new("Segoe UI", 9f, FontStyle.Bold);
    private MyProfileSnapshot? _snapshot;

    // Selfie card
    private readonly AvatarBox _avatar = new();
    private readonly Label _lblName = new();
    private readonly Label _lblBadge = new();
    private readonly Label _lblTelegram = new();
    private readonly Button _btnTelegram = new();
    private readonly Button _btnRefresh = new();
    private readonly PictureBox _picQr = new();
    private readonly Label _lblQrCaption = new();
    private string? _telegramUrl;

    // Editable
    private readonly Label _lblNickname = new();
    private readonly TextBox _txtNickname = new();
    private readonly TextBox _txtPhone = new();
    private readonly TextBox _txtEmail = new();
    private readonly ComboBox _cmbLanguage = new();
    private readonly Label _lblLangLocked = new();
    private readonly ComboBox _cmbShift = new();
    private readonly ComboBox _cmbRestDay = new();

    // Read-only
    private readonly Panel _cardEmployment;
    private readonly Panel _cardDuty;
    private readonly Label _lblDutySummary = new();
    private readonly FlowLayoutPanel _flpAssignedManagers = new();
    private readonly TableLayoutPanel _gridInfo = new();
    private readonly ListView _lvCompliance = new();
    private readonly Label _lblJdEmpty = new();
    private readonly FlowLayoutPanel _flpJobDocs = new();

    // Footer
    private readonly Label _lblError = new();
    private readonly Button _btnSave = new();
    private readonly Button _btnCancel = new();

    /// <summary>True when the cached Portal avatar was refreshed (Portal should reload it even if the dialog is cancelled).</summary>
    public bool AvatarChanged { get; private set; }

    /// <summary>Language code saved on OK (null when unchanged/locked).</summary>
    public string? SavedLanguageCode { get; private set; }

    public MyProfileDialog(AuthSessionSnapshot session)
    {
        _session = session ?? throw new ArgumentNullException(nameof(session));
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9f, FontStyle.Regular);
        Text = Loc.T("profile.title");
        BackColor = SlateBg;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(660, 640);

        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(16, 14, 16, 6) };

        // Added in reverse order (Dock.Top stacks last-added on top).
        _cardEmployment = BuildEmploymentCard();
        scroll.Controls.Add(_cardEmployment);
        scroll.Controls.Add(Spacer());
        _cardDuty = BuildDutyCard();
        scroll.Controls.Add(_cardDuty);
        scroll.Controls.Add(Spacer());
        scroll.Controls.Add(BuildDetailsCard());
        scroll.Controls.Add(Spacer());
        scroll.Controls.Add(BuildSelfieCard());

        Controls.Add(scroll);
        Controls.Add(BuildFooter());
        AcceptButton = _btnSave;
        CancelButton = _btnCancel;
        ResumeLayout(true);

        _avatar.DisplayName = string.IsNullOrWhiteSpace(session.DisplayName) ? session.Username : session.DisplayName;
        _avatar.Photo = AvatarHelper.LoadLocalAvatar(session.Username);
        SetEditorsEnabled(false);
        _lblError.ForeColor = SlateMuted;
        _lblError.Text = Loc.T("profile.loading");

        Load += async (_, _) => await LoadProfileAsync(syncAvatar: true, forceDownload: false);
        FormClosed += (_, _) => { try { _cts.Cancel(); } catch { } };
    }

    // =========================================================================
    // 1. LAYOUT
    // =========================================================================
    private static Control Spacer() => new Panel { Dock = DockStyle.Top, Height = 10 };

    private Panel Card(string title, out TableLayoutPanel body)
    {
        var card = new Panel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = Color.White,
            Padding = new Padding(14, 10, 14, 12)
        };
        card.Paint += (s, e) =>
        {
            using var pen = new Pen(SlateBorder);
            e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
        };
        body = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, BackColor = Color.White };
        var header = new Label
        {
            Text = title,
            Font = _titleFont,
            ForeColor = SlateText,
            AutoSize = true,
            Dock = DockStyle.Top,
            Padding = new Padding(0, 0, 0, 8)
        };
        card.Controls.Add(body);
        card.Controls.Add(header);
        return card;
    }

    private Panel BuildSelfieCard()
    {
        var card = Card(Loc.T("profile.card.selfie"), out var body);
        body.ColumnCount = 3;
        body.RowCount = 1;
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 104));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112));

        _avatar.Size = new Size(88, 88);
        _avatar.Margin = new Padding(0, 2, 12, 0);
        body.Controls.Add(_avatar, 0, 0);

        var info = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = new Padding(0)
        };
        _lblName.AutoSize = true;
        _lblName.Font = _boldFont;
        _lblName.ForeColor = SlateText;
        _lblName.Margin = new Padding(0, 0, 0, 4);
        _lblName.Text = _session.DisplayName;
        _lblBadge.AutoSize = true;
        _lblBadge.Padding = new Padding(6, 2, 6, 2);
        _lblBadge.Margin = new Padding(0, 0, 0, 6);
        _lblTelegram.AutoSize = true;
        _lblTelegram.MaximumSize = new Size(300, 0);
        _lblTelegram.ForeColor = SlateMuted;
        _lblTelegram.Margin = new Padding(0, 0, 0, 8);

        var buttons = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true, Margin = new Padding(0), MaximumSize = new Size(320, 0) };
        StylePrimary(_btnTelegram);
        _btnTelegram.Visible = false;
        _btnTelegram.Click += (_, _) => OpenTelegram();
        _btnRefresh.Text = Loc.T("profile.btn.refreshPhoto");
        _btnRefresh.AutoSize = true;
        _btnRefresh.Margin = new Padding(0, 0, 6, 0);
        _btnRefresh.Click += async (_, _) => await LoadProfileAsync(syncAvatar: true, forceDownload: true);
        buttons.Controls.Add(_btnTelegram);
        buttons.Controls.Add(_btnRefresh);

        info.Controls.Add(_lblName);
        info.Controls.Add(_lblBadge);
        info.Controls.Add(_lblTelegram);
        info.Controls.Add(buttons);
        body.Controls.Add(info, 1, 0);

        var qrHost = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, Margin = new Padding(8, 0, 0, 0) };
        _picQr.Size = new Size(96, 96);
        _picQr.SizeMode = PictureBoxSizeMode.Zoom;
        _picQr.BorderStyle = BorderStyle.FixedSingle;
        _picQr.BackColor = Color.White;
        _picQr.Cursor = Cursors.Hand;
        _picQr.Visible = false;
        _picQr.Click += (_, _) => OpenTelegram();
        _lblQrCaption.AutoSize = true;
        _lblQrCaption.ForeColor = SlateMuted;
        _lblQrCaption.Font = new Font("Segoe UI", 8f);
        _lblQrCaption.Text = Loc.T("profile.qr.caption");
        _lblQrCaption.Visible = false;
        qrHost.Controls.Add(_picQr);
        qrHost.Controls.Add(_lblQrCaption);
        body.Controls.Add(qrHost, 2, 0);

        SetBadge("Unset");
        return card;
    }

    private Panel BuildDetailsCard()
    {
        var card = Card(Loc.T("profile.card.details"), out var body);
        body.ColumnCount = 4;
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

        _txtNickname.MaxLength = 60;
        _txtPhone.MaxLength = 32;
        _txtEmail.MaxLength = 200;
        foreach (var cmb in new[] { _cmbLanguage, _cmbShift, _cmbRestDay }) cmb.DropDownStyle = ComboBoxStyle.DropDownList;

        foreach (var lang in AppLanguageInfo.All)
            _cmbLanguage.Items.Add(new Item(AppLanguageInfo.ToCode(lang), AppLanguageInfo.GetDisplayName(lang)));
        foreach (string s in new[] { "None", "Morning", "Afternoon", "Night" })
            _cmbShift.Items.Add(new Item(s, Loc.T("profile.shift." + s)));
        foreach (string d in new[] { "None", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday" })
            _cmbRestDay.Items.Add(new Item(d, Loc.T("profile.day." + d)));
        _cmbShift.SelectedIndex = 0;
        _cmbRestDay.SelectedIndex = 0;

        _lblNickname.Text = Loc.T("profile.field.nickname");
        _lblLangLocked.Text = Loc.T("profile.langLocked");
        _lblLangLocked.AutoSize = true;
        _lblLangLocked.ForeColor = Color.FromArgb(180, 83, 9);
        _lblLangLocked.Visible = false;
        _lblLangLocked.Margin = new Padding(0, 0, 0, 4);

        int r = 0;
        AddField(body, r, 0, _lblNickname, _txtNickname);
        AddField(body, r++, 2, FieldLabel(Loc.T("profile.field.phone")), _txtPhone);
        AddField(body, r, 0, FieldLabel(Loc.T("profile.field.email")), _txtEmail);
        body.SetColumnSpan(_txtEmail, 3);
        r++;
        AddField(body, r, 0, FieldLabel(Loc.T("profile.field.language")), _cmbLanguage);
        AddField(body, r++, 2, FieldLabel(Loc.T("profile.field.shift")), _cmbShift);
        body.Controls.Add(_lblLangLocked, 1, r);
        AddField(body, r, 2, FieldLabel(Loc.T("profile.field.restDay")), _cmbRestDay);
        return card;
    }

    private Panel BuildDutyCard()
    {
        var card = Card(Loc.T("portal.profile.dutyTitle"), out var body);
        body.ColumnCount = 1;
        body.Controls.Add(new Label
        {
            Text = Loc.T("portal.profile.roleSummary"),
            AutoSize = true,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            ForeColor = SlateText,
            Margin = new Padding(0, 0, 0, 4)
        }, 0, 0);
        _lblDutySummary.AutoSize = true;
        _lblDutySummary.MaximumSize = new Size((int)Math.Round(600 * DeviceDpi / 96.0), 0);
        _lblDutySummary.ForeColor = SlateText;
        _lblDutySummary.Margin = new Padding(0, 0, 0, 10);
        body.Controls.Add(_lblDutySummary, 0, 1);
        body.Controls.Add(new Label
        {
            Text = Loc.T("portal.profile.assignedManagers"),
            AutoSize = true,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            ForeColor = SlateText,
            Margin = new Padding(0, 0, 0, 4)
        }, 0, 2);
        _flpAssignedManagers.AutoSize = true;
        _flpAssignedManagers.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _flpAssignedManagers.WrapContents = true;
        _flpAssignedManagers.FlowDirection = FlowDirection.LeftToRight;
        _flpAssignedManagers.MaximumSize = new Size((int)Math.Round(600 * DeviceDpi / 96.0), 0);
        _flpAssignedManagers.Margin = new Padding(0);
        body.Controls.Add(_flpAssignedManagers, 0, 3);
        return card;
    }

    private static string DutyAccessText(string level) => level.Trim().ToLowerInvariant() switch
    {
        "edit_full" => "Edit (Full)",
        "edit" => "Edit",
        "read_full" => "Read-Only (Full)",
        "read_only" => "Read-Only",
        _ => level
    };

    private static Label DutyChip(string text, Color back, Color border, Color fore)
    {
        var chip = new Label
        {
            Text = text,
            AutoSize = true,
            BackColor = back,
            ForeColor = fore,
            Padding = new Padding(8, 3, 8, 3),
            Margin = new Padding(0, 0, 6, 6)
        };
        chip.Paint += (_, e) =>
        {
            using var pen = new Pen(border);
            e.Graphics.DrawRectangle(pen, 0, 0, chip.Width - 1, chip.Height - 1);
        };
        return chip;
    }

    private void PopulateDuty(MyProfileSnapshot s)
    {
        bool hasRole = !string.IsNullOrWhiteSpace(s.RoleDescription);
        _lblDutySummary.Text = hasRole ? s.RoleDescription : Loc.T("portal.profile.dutyEmpty");
        _lblDutySummary.Font = new Font("Segoe UI", 9f, hasRole ? FontStyle.Regular : FontStyle.Italic);
        _lblDutySummary.ForeColor = hasRole ? SlateText : SlateMuted;

        _flpAssignedManagers.SuspendLayout();
        _flpAssignedManagers.Controls.Clear();
        if (s.AssignedPermissions.Count == 0)
        {
            _flpAssignedManagers.Controls.Add(new Label
            {
                Text = Loc.T("portal.profile.noManagers"),
                AutoSize = true,
                ForeColor = SlateMuted,
                Font = new Font("Segoe UI", 9f, FontStyle.Italic)
            });
        }
        foreach (var p in s.AssignedPermissions)
        {
            string key = (p.ManagerKey ?? string.Empty).Trim();
            if (key.Length == 0) continue;
            string name = char.ToUpperInvariant(key[0]) + key[1..] + " Manager";
            string text = $"{name} · {DutyAccessText(p.AccessLevel)}" + (p.CanApprove ? " · Approver" : string.Empty);
            _flpAssignedManagers.Controls.Add(p.CanApprove
                ? DutyChip(text, Color.FromArgb(255, 251, 235), Color.FromArgb(253, 230, 138), Color.FromArgb(146, 64, 14))
                : DutyChip(text, Color.FromArgb(238, 242, 255), Color.FromArgb(199, 210, 254), Color.FromArgb(55, 48, 163)));
        }
        _flpAssignedManagers.ResumeLayout(true);
    }

    private Panel BuildEmploymentCard()
    {
        var card = Card(Loc.T("profile.card.employment"), out var body);
        body.ColumnCount = 1;
        _gridInfo.ColumnCount = 4;
        _gridInfo.AutoSize = true;
        _gridInfo.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _gridInfo.Dock = DockStyle.Fill;
        _gridInfo.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        _gridInfo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        _gridInfo.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        _gridInfo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        body.Controls.Add(_gridInfo, 0, 0);

        _lvCompliance.View = View.Details;
        _lvCompliance.FullRowSelect = true;
        _lvCompliance.HeaderStyle = ColumnHeaderStyle.Nonclickable;
        _lvCompliance.MultiSelect = false;
        _lvCompliance.Dock = DockStyle.Fill;
        _lvCompliance.Height = 120;
        _lvCompliance.Margin = new Padding(0, 8, 0, 0);
        _lvCompliance.Columns.Add(Loc.T("profile.col.type"), 130);
        _lvCompliance.Columns.Add(Loc.T("profile.col.item"), 180);
        _lvCompliance.Columns.Add(Loc.T("profile.col.expiry"), 100);
        _lvCompliance.Columns.Add(Loc.T("profile.col.status"), 150);
        body.Controls.Add(_lvCompliance, 0, 1);

        var jdPanel = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Top,
            Margin = new Padding(0)
        };
        jdPanel.Controls.Add(new Label
        {
            Text = Loc.T("profile.jd.header"),
            AutoSize = true,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            ForeColor = SlateText,
            Margin = new Padding(0, 10, 0, 4)
        });
        _lblJdEmpty.Text = Loc.T("profile.jd.empty");
        _lblJdEmpty.AutoSize = true;
        _lblJdEmpty.ForeColor = SlateMuted;
        jdPanel.Controls.Add(_lblJdEmpty);
        _flpJobDocs.FlowDirection = FlowDirection.TopDown;
        _flpJobDocs.WrapContents = false;
        _flpJobDocs.AutoSize = true;
        _flpJobDocs.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _flpJobDocs.Dock = DockStyle.Top;
        _flpJobDocs.Margin = new Padding(0);
        _flpJobDocs.Visible = false;
        jdPanel.Controls.Add(_flpJobDocs);
        body.Controls.Add(jdPanel, 0, 2);
        card.Visible = false;
        return card;
    }

    private Control BuildFooter()
    {
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 52,
            ColumnCount = 2,
            BackColor = Color.White,
            Padding = new Padding(16, 10, 16, 10)
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.Paint += (s, e) =>
        {
            using var pen = new Pen(SlateBorder);
            e.Graphics.DrawLine(pen, 0, 0, footer.Width, 0);
        };
        _lblError.AutoSize = true;
        _lblError.Anchor = AnchorStyles.Left;
        _lblError.MaximumSize = new Size(380, 0);
        _lblError.ForeColor = Color.FromArgb(220, 38, 38);

        var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, WrapContents = false, Margin = new Padding(0), Anchor = AnchorStyles.Right };
        StylePrimary(_btnSave);
        _btnSave.Text = Loc.T("profile.btn.save");
        _btnSave.Click += (_, _) => OnSave();
        _btnCancel.Text = Loc.T("profile.btn.cancel");
        _btnCancel.AutoSize = true;
        _btnCancel.DialogResult = DialogResult.Cancel;
        _btnCancel.Margin = new Padding(0, 0, 8, 0);
        buttons.Controls.Add(_btnSave);
        buttons.Controls.Add(_btnCancel);
        footer.Controls.Add(_lblError, 0, 0);
        footer.Controls.Add(buttons, 1, 0);
        return footer;
    }

    private static void StylePrimary(Button b)
    {
        b.AutoSize = true;
        b.FlatStyle = FlatStyle.Flat;
        b.FlatAppearance.BorderSize = 0;
        b.BackColor = IndigoColor;
        b.ForeColor = Color.White;
        b.Padding = new Padding(8, 2, 8, 2);
        b.Margin = new Padding(0, 0, 6, 6);
        b.UseVisualStyleBackColor = false;
    }

    private static Label FieldLabel(string text) => new() { Text = text };

    private static void AddField(TableLayoutPanel t, int row, int col, Label label, Control input)
    {
        while (t.RowStyles.Count <= row) t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        label.AutoSize = true;
        label.ForeColor = SlateMuted;
        label.Anchor = AnchorStyles.Left;
        label.Margin = new Padding(0, 6, 6, 6);
        input.Dock = DockStyle.Fill;
        input.Margin = new Padding(0, 3, col == 0 ? 12 : 0, 3);
        t.Controls.Add(label, col, row);
        t.Controls.Add(input, col + 1, row);
    }

    private void AddInfo(int row, int col, string label, string value)
    {
        while (_gridInfo.RowStyles.Count <= row) _gridInfo.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _gridInfo.Controls.Add(new Label { Text = label, AutoSize = true, ForeColor = SlateMuted, Margin = new Padding(0, 4, 6, 4) }, col, row);
        _gridInfo.Controls.Add(new Label
        {
            Text = string.IsNullOrWhiteSpace(value) ? "—" : value,
            AutoSize = true,
            ForeColor = SlateText,
            MaximumSize = new Size(190, 0),
            Margin = new Padding(0, 4, 12, 4)
        }, col + 1, row);
    }

    // =========================================================================
    // 2. DATA
    // =========================================================================
    private async Task LoadProfileAsync(bool syncAvatar, bool forceDownload)
    {
        if (_cts.IsCancellationRequested) return;
        var ct = _cts.Token;
        _btnRefresh.Enabled = false;
        UseWaitCursor = true;
        try
        {
            int userId = _session.UserId;
            string uname = _session.Username;
            var snap = await Task.Run(() => AuthRepository.GetMyProfile(userId), ct);
            if (IsDisposed || ct.IsCancellationRequested) return;
            if (snap == null) { ShowError(Loc.T("profile.loadFailed", "user not found")); return; }

            // Not linked yet: make sure there is a valid 24h link code for the QR / deep link.
            if (!snap.IsTelegramLinked && snap.StaffId is long sid && sid > 0
                && (string.IsNullOrWhiteSpace(snap.ActiveLinkCode) || snap.LinkCodeExpiresAt <= DateTime.UtcNow))
            {
                try
                {
                    var link = await Task.Run(() => AuthRepository.GenerateTelegramLinkCode(sid, userId), ct);
                    snap.ActiveLinkCode = link.LinkCode;
                    snap.LinkCodeExpiresAt = link.LinkCodeExpiresAt?.UtcDateTime;
                }
                catch (Exception ex) when (ex is not OperationCanceledException) { /* QR stays hidden; user can retry via Refresh */ }
            }

            bool firstLoad = _snapshot == null;
            _snapshot = snap;
            if (firstLoad) PopulateEditors(snap);
            ApplySelfieState(snap);
            if (firstLoad) PopulateReadOnly(snap);
            ShowError(string.Empty);
            SetEditorsEnabled(true);

            if (syncAvatar && snap.StaffId.HasValue)
            {
                string? before = AvatarHelper.LoadLocalAvatarStamp(uname);
                bool hadFile = AvatarHelper.HasLocalAvatar(uname);
                bool has;
                try { has = await AvatarHelper.SyncReferenceSelfieAsync(uname, snap.ReferencePhotoKey, forceDownload, ct); }
                catch (Exception ex) when (ex is not OperationCanceledException) { has = hadFile; }
                if (IsDisposed || ct.IsCancellationRequested) return;
                string? after = AvatarHelper.LoadLocalAvatarStamp(uname);
                if (forceDownload || hadFile != has || !string.Equals(before, after, StringComparison.Ordinal)) AvatarChanged = true;
                SetAvatar(has ? AvatarHelper.LoadLocalAvatar(uname) : null);
            }
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            if (!IsDisposed) ShowError(Loc.T("profile.loadFailed", ex.Message));
        }
        finally
        {
            if (!IsDisposed)
            {
                UseWaitCursor = false;
                _btnRefresh.Enabled = _snapshot?.StaffId.HasValue == true;
            }
        }
    }

    private void PopulateEditors(MyProfileSnapshot s)
    {
        bool isStaff = s.StaffId.HasValue;
        _lblNickname.Text = Loc.T(isStaff ? "profile.field.nickname" : "profile.field.displayName");
        _txtNickname.MaxLength = isStaff ? 60 : 120;
        _txtNickname.Text = isStaff ? s.Nickname : s.DisplayName;
        _txtPhone.Text = s.Phone;
        _txtEmail.Text = s.Email;

        string code = !string.IsNullOrWhiteSpace(s.PreferredLanguage)
            ? s.PreferredLanguage.Trim().ToLowerInvariant()
            : AppLanguageInfo.ToCode(Loc.CurrentLanguage);
        int li = _cmbLanguage.Items.Cast<Item>().ToList().FindIndex(i => i.Key == code);
        _cmbLanguage.SelectedIndex = li >= 0 ? li : AppLanguageInfo.IndexOf(Loc.CurrentLanguage);
        _lblLangLocked.Visible = s.LanguageLocked;

        SelectByKey(_cmbShift, s.PreferredShift);
        SelectByKey(_cmbRestDay, s.RestDayPreference);
        _lblName.Text = string.IsNullOrWhiteSpace(s.DisplayName) ? s.Username : $"{s.DisplayName}  (@{s.Username})";
    }

    private static void SelectByKey(ComboBox cmb, string? key)
    {
        int i = cmb.Items.Cast<Item>().ToList().FindIndex(x => string.Equals(x.Key, key?.Trim(), StringComparison.OrdinalIgnoreCase));
        cmb.SelectedIndex = i >= 0 ? i : 0;
    }

    private void PopulateReadOnly(MyProfileSnapshot s)
    {
        PopulateDuty(s);
        _cardEmployment.Visible = s.StaffId.HasValue;
        if (!s.StaffId.HasValue) return;
        _gridInfo.SuspendLayout();
        _gridInfo.Controls.Clear();
        _gridInfo.RowStyles.Clear();
        AddInfo(0, 0, Loc.T("profile.field.staffId"), s.StaffId.Value.ToString("0000"));
        AddInfo(0, 2, Loc.T("profile.field.fullName"), s.StaffName);
        AddInfo(1, 0, Loc.T("profile.field.shortName"), s.ShortName);
        AddInfo(1, 2, Loc.T("profile.field.jobTitle"), s.JobTitle);
        AddInfo(2, 0, Loc.T("profile.field.department"), s.Department);
        AddInfo(2, 2, Loc.T("profile.field.company"), s.Company);
        AddInfo(3, 0, Loc.T("profile.field.joinDate"), s.JoinDate?.ToString("yyyy-MM-dd") ?? string.Empty);
        AddInfo(3, 2, Loc.T("profile.field.contractStatus"), s.ContractStatus);
        _gridInfo.ResumeLayout(true);

        _lvCompliance.BeginUpdate();
        _lvCompliance.Items.Clear();
        _lvCompliance.Items.Add(new ListViewItem(new[]
        {
            Loc.T("profile.cat.Passport"), Loc.T("profile.field.passportExpiry"),
            s.PassportExpiryDate?.ToString("yyyy-MM-dd") ?? "—", ExpiryHint(s.PassportExpiryDate)
        }));
        foreach (var c in s.ComplianceItems)
        {
            _lvCompliance.Items.Add(new ListViewItem(new[]
            {
                Loc.T("profile.cat." + c.Category),
                string.IsNullOrWhiteSpace(c.Label) ? "—" : c.Label,
                c.ExpiryDate?.ToString("yyyy-MM-dd") ?? "—",
                string.IsNullOrWhiteSpace(c.Status) ? ExpiryHint(c.ExpiryDate) : c.Status
            }));
        }
        _lvCompliance.EndUpdate();

        foreach (Control c in _flpJobDocs.Controls.Cast<Control>().ToList()) { _flpJobDocs.Controls.Remove(c); c.Dispose(); }
        bool hasDocs = s.JobDescriptionFiles.Count > 0;
        _lblJdEmpty.Visible = !hasDocs;
        _flpJobDocs.Visible = hasDocs;
        foreach (var doc in s.JobDescriptionFiles)
        {
            var d = doc;
            var link = new LinkLabel
            {
                Text = d.EffectiveName + (d.DocumentDate.HasValue ? $" ({d.DocumentDate.Value:yyyy-MM-dd})" : string.Empty),
                AutoSize = true,
                Margin = new Padding(0, 0, 0, 2)
            };
            link.LinkClicked += async (_, _) => await OpenJobDocumentAsync(d);
            _flpJobDocs.Controls.Add(link);
        }
    }

    private async Task OpenJobDocumentAsync(ProfileJobDocument doc)
    {
        var prev = Cursor;
        try
        {
            Cursor = Cursors.WaitCursor;
            string ext = Path.GetExtension(doc.OriginalName ?? string.Empty);
            if (string.IsNullOrWhiteSpace(ext)) ext = ".pdf";
            string baseName = FileShellHelper.SafeFileName(Path.GetFileNameWithoutExtension(doc.EffectiveName), "job_description");
            string safeName = baseName + ext;
            string destPath = Path.Combine(Path.GetTempPath(), "SKSB_ProfileJD", $"{doc.FileId}_{safeName}");
            Directory.CreateDirectory(Path.GetDirectoryName(destPath)!);
            if (File.Exists(destPath))
            {
                try { File.SetAttributes(destPath, FileAttributes.Normal); File.Delete(destPath); } catch { }
            }
            await StaffFileClient.DownloadFileToPathAsync(doc.FileId, destPath, makeReadOnly: true, _cts.Token);
            FileShellHelper.OpenWithShell(destPath);
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            if (!IsDisposed) ShowError(Loc.T("profile.jd.openFailed", ex.Message));
        }
        finally
        {
            if (!IsDisposed) Cursor = prev;
        }
    }

    private static string ExpiryHint(DateTime? d) => d == null ? "—" : d.Value.Date < DateTime.Today ? "Expired" : "Valid";

    private void ApplySelfieState(MyProfileSnapshot s)
    {
        SetBadge(s.ProfilePhotoStatus);
        _telegramUrl = null;
        if (!s.StaffId.HasValue)
        {
            _lblTelegram.Text = Loc.T("profile.tg.noStaff");
            _btnTelegram.Visible = false;
            SetQr(null);
            return;
        }
        if (s.IsTelegramLinked)
        {
            _lblTelegram.Text = Loc.T("profile.tg.linked");
            _btnTelegram.Text = Loc.T("profile.btn.updateSelfie");
            _telegramUrl = TelegramInviteHelper.BuildSelfieDeepLink();
        }
        else
        {
            _lblTelegram.Text = Loc.T("profile.tg.notLinked");
            _btnTelegram.Text = Loc.T("profile.btn.linkTelegram");
            if (!string.IsNullOrWhiteSpace(s.ActiveLinkCode))
                _telegramUrl = TelegramInviteHelper.BuildDeepLink(s.ActiveLinkCode);
        }
        _btnTelegram.Visible = _telegramUrl != null;
        SetQr(_telegramUrl);
    }

    private void SetBadge(string? status)
    {
        string norm = (status ?? string.Empty).Replace("_", string.Empty).Trim().ToLowerInvariant();
        (string key, Color bg, Color fg) = norm switch
        {
            "active" => ("profile.status.active", Color.FromArgb(209, 250, 229), Color.FromArgb(4, 120, 87)),
            "pendingapproval" or "pending" => ("profile.status.pending", Color.FromArgb(254, 243, 199), Color.FromArgb(180, 83, 9)),
            _ => ("profile.status.unset", Color.FromArgb(241, 245, 249), Color.FromArgb(71, 85, 105))
        };
        _lblBadge.Text = Loc.T(key);
        _lblBadge.BackColor = bg;
        _lblBadge.ForeColor = fg;
    }

    private void SetQr(string? payload)
    {
        var old = _picQr.Image;
        _picQr.Image = null;
        old?.Dispose();
        if (!string.IsNullOrEmpty(payload))
        {
            try { _picQr.Image = TelegramInviteHelper.RenderQrBitmap(payload, 4); }
            catch { /* QR is optional */ }
        }
        _picQr.Visible = _lblQrCaption.Visible = _picQr.Image != null;
    }

    private void SetAvatar(Image? img)
    {
        var old = _avatar.Photo;
        _avatar.Photo = img;
        _avatar.Invalidate();
        if (!ReferenceEquals(old, img)) old?.Dispose();
    }

    private void OpenTelegram()
    {
        if (string.IsNullOrEmpty(_telegramUrl)) return;
        try { Process.Start(new ProcessStartInfo(_telegramUrl) { UseShellExecute = true }); }
        catch (Exception ex) { ShowError(ex.Message); }
    }

    private void SetEditorsEnabled(bool enabled)
    {
        bool isStaff = _snapshot?.StaffId.HasValue == true;
        _txtNickname.Enabled = _txtEmail.Enabled = enabled;
        _txtPhone.Enabled = enabled && isStaff;
        _cmbLanguage.Enabled = enabled && _snapshot?.LanguageLocked != true;
        _cmbShift.Enabled = _cmbRestDay.Enabled = enabled && isStaff;
        _btnSave.Enabled = enabled;
    }

    private void ShowError(string text)
    {
        _lblError.ForeColor = Color.FromArgb(220, 38, 38);
        _lblError.Text = text;
    }

    private void OnSave()
    {
        if (_snapshot == null) return;
        ShowError(string.Empty);
        bool isStaff = _snapshot.StaffId.HasValue;
        string? lang = _cmbLanguage.Enabled && _cmbLanguage.SelectedItem is Item li ? li.Key : _snapshot.PreferredLanguage;
        var req = new MyProfileUpdateRequest
        {
            Nickname = isStaff ? _txtNickname.Text.Trim() : string.Empty,
            NonStaffDisplayName = isStaff ? null : _txtNickname.Text.Trim(),
            Phone = isStaff ? _txtPhone.Text.Trim() : string.Empty,
            Email = _txtEmail.Text.Trim(),
            PreferredLanguage = lang,
            PreferredShift = (_cmbShift.SelectedItem as Item)?.Key ?? "None",
            RestDayPreference = (_cmbRestDay.SelectedItem as Item)?.Key ?? "None"
        };
        try
        {
            UseWaitCursor = true;
            _btnSave.Enabled = false;
            AuthRepository.SaveMyProfile(_session.UserId, req);
            SavedLanguageCode = _cmbLanguage.Enabled && _cmbLanguage.SelectedItem is Item sel ? sel.Key : null;
            DialogResult = DialogResult.OK;
            Close();
        }
        catch (ArgumentException ex)
        {
            ShowError(ex.Message);
        }
        catch (Exception ex)
        {
            ShowError(ServerEnvironment.IsConnectionException(ex)
                ? Loc.T("profile.saveFailed", NetworkDiagnostics.FormatLocalized().Body)
                : Loc.T("profile.saveFailed", ex.Message));
        }
        finally
        {
            UseWaitCursor = false;
            if (!IsDisposed && DialogResult != DialogResult.OK) _btnSave.Enabled = true;
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            try { _cts.Cancel(); } catch { }
            _cts.Dispose();
            _avatar.Photo?.Dispose();
            _avatar.Photo = null;
            _picQr.Image?.Dispose();
            _picQr.Image = null;
            _titleFont.Dispose();
            _boldFont.Dispose();
        }
        base.Dispose(disposing);
    }
}
