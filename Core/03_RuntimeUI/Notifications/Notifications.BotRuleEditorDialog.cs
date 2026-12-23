namespace SKSB_App.Core.RuntimeUI.Notifications;

using System.Globalization;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;

/// <summary>Create/edit dialog for a <c>public.bot_notification_rules</c> row (DMZ_Bots rule_type + params contract).</summary>
public sealed class BotRuleEditorDialog : Form
{
    private static readonly Color Indigo = Color.FromArgb(0x4F, 0x46, 0xE5);
    private static readonly Color PageBg = Color.FromArgb(248, 250, 252);
    private static readonly Color CardBorder = Color.FromArgb(0xE2, 0xE8, 0xF0);
    private static readonly Color Muted = Color.FromArgb(0x64, 0x74, 0x8B);
    private static readonly Color ErrRed = Color.FromArgb(0xDC, 0x26, 0x26);

    private readonly ComboBox _cmbType = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly TextBox _txtLabel = new() { MaxLength = 160 };
    private readonly Panel _params = new();
    private readonly Label _lblExpiry = new() { AutoSize = true, ForeColor = Muted };
    private readonly Label _lblError = new() { AutoSize = false, ForeColor = ErrRed, Height = 18 };
    private readonly DateTimePicker _dtpTrigger = new() { Format = DateTimePickerFormat.Custom, CustomFormat = "yyyy-MM-dd HH:mm" };
    private readonly TextBox _txtMessage = new() { Multiline = true, ScrollBars = ScrollBars.Vertical };
    private readonly DateTimePicker _dtpDate = new() { Format = DateTimePickerFormat.Custom, CustomFormat = "yyyy-MM-dd" };
    private readonly ComboBox _cmbProject = new() { DropDownStyle = ComboBoxStyle.DropDown };
    private readonly ComboBox _cmbStatus = new() { DropDownStyle = ComboBoxStyle.DropDown };
    private readonly ComboBox _cmbStaff = new() { DropDownStyle = ComboBoxStyle.DropDown };
    private readonly bool _editing;

    public string RuleType => (_cmbType.SelectedItem as TypeItem)?.Key ?? "";
    public string RuleLabel => _txtLabel.Text;
    public Dictionary<string, string?> ParamValues { get; private set; } = new();

    private sealed record TypeItem(string Key)
    {
        public override string ToString() => Loc.T("notifications.rules.type." + Key);
    }

    public BotRuleEditorDialog(IEnumerable<string> allowedTypes, BotNotificationRule? existing = null,
        IEnumerable<string>? projects = null, IEnumerable<string>? staffNames = null)
    {
        _editing = existing != null;
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9f);
        Text = Loc.T(_editing ? "notifications.rules.editorEdit" : "notifications.rules.editorNew");
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        MaximizeBox = MinimizeBox = false;
        ShowInTaskbar = false;
        BackColor = PageBg;
        ClientSize = new Size(460, 390);

        _cmbProject.Items.AddRange((projects ?? Array.Empty<string>()).Cast<object>().ToArray());
        _cmbStaff.Items.AddRange((staffNames ?? Array.Empty<string>()).Cast<object>().ToArray());
        _cmbStatus.Items.AddRange(new object[] { "", "active", "on hold", "completed", "closed" });
        _cmbProject.AutoCompleteMode = _cmbStaff.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
        _cmbProject.AutoCompleteSource = _cmbStaff.AutoCompleteSource = AutoCompleteSource.ListItems;

        int y = 14;
        AddRow(Loc.T("notifications.rules.fieldType"), _cmbType, ref y, 24);
        AddRow(Loc.T("notifications.rules.fieldLabel"), _txtLabel, ref y, 24);

        _params.SetBounds(16, y, 428, 150);
        _params.BackColor = Color.White;
        _params.Paint += (_, e) => { using var pen = new Pen(CardBorder); e.Graphics.DrawRectangle(pen, 0, 0, _params.Width - 1, _params.Height - 1); };
        Controls.Add(_params);
        y += 158;

        _lblExpiry.Location = new Point(16, y);
        Controls.Add(_lblExpiry);
        _lblError.SetBounds(16, y + 20, 428, 18);
        Controls.Add(_lblError);

        var btnCancel = new Button { Text = Loc.T("notifications.rules.editorCancel"), DialogResult = DialogResult.Cancel, Size = new Size(84, 30), Location = new Point(460 - 16 - 84 - 8 - 84, 390 - 42), FlatStyle = FlatStyle.Flat, BackColor = Color.White, UseVisualStyleBackColor = false };
        btnCancel.FlatAppearance.BorderColor = CardBorder;
        var btnSave = new Button { Text = Loc.T("notifications.rules.editorSave"), Size = new Size(84, 30), Location = new Point(460 - 16 - 84, 390 - 42), FlatStyle = FlatStyle.Flat, BackColor = Indigo, ForeColor = Color.White, UseVisualStyleBackColor = false, Font = new Font("Segoe UI", 9f, FontStyle.Bold) };
        btnSave.FlatAppearance.BorderSize = 0;
        btnSave.Click += (_, _) => TrySave();
        Controls.AddRange(new Control[] { btnCancel, btnSave });
        AcceptButton = btnSave;
        CancelButton = btnCancel;

        foreach (var t in allowedTypes) _cmbType.Items.Add(new TypeItem(t));
        if (existing != null)
        {
            if (!_cmbType.Items.Cast<TypeItem>().Any(i => i.Key == existing.RuleType)) _cmbType.Items.Add(new TypeItem(existing.RuleType));
            _cmbType.SelectedItem = _cmbType.Items.Cast<TypeItem>().First(i => i.Key == existing.RuleType);
            _cmbType.Enabled = false;
            _txtLabel.Text = existing.Label;
        }
        else if (_cmbType.Items.Count > 0) _cmbType.SelectedIndex = 0;

        _cmbType.SelectedIndexChanged += (_, _) => { BuildParams(); if (existing == null) { } };
        _dtpTrigger.ValueChanged += (_, _) => UpdateExpiry();
        BuildParams();
        if (existing != null) Prefill(existing.GetParams());
        UpdateExpiry();
        ResumeLayout(true);
    }

    private void AddRow(string caption, Control c, ref int y, int h)
    {
        Controls.Add(new Label { Text = caption, AutoSize = true, Location = new Point(16, y), ForeColor = Muted });
        c.SetBounds(16, y + 18, 428, h);
        Controls.Add(c);
        y += 18 + h + 8;
    }

    private void BuildParams()
    {
        _params.Controls.Clear();
        int y = 10;
        void Field(string cap, Control c, int h = 24)
        {
            _params.Controls.Add(new Label { Text = cap, AutoSize = true, Location = new Point(10, y), ForeColor = Muted });
            c.SetBounds(10, y + 18, 406, h);
            _params.Controls.Add(c);
            y += 18 + h + 6;
        }
        switch (RuleType)
        {
            case BotRuleTypes.TimeReminder:
                Field(Loc.T("notifications.rules.fieldTriggerAt"), _dtpTrigger);
                Field(Loc.T("notifications.rules.fieldMessage"), _txtMessage, 54);
                break;
            case BotRuleTypes.OwnScheduleReady:
                Field(Loc.T("notifications.rules.fieldDate"), _dtpDate);
                Field(Loc.T("notifications.rules.fieldProjectOpt"), _cmbProject);
                break;
            case BotRuleTypes.OwnAttendanceApproved:
                Field(Loc.T("notifications.rules.fieldDate"), _dtpDate);
                break;
            case BotRuleTypes.ProfilePhotoApproved:
                _params.Controls.Add(new Label { Text = Loc.T("notifications.rules.hintPhoto"), Location = new Point(10, 10), Size = new Size(406, 60), ForeColor = Muted });
                break;
            case BotRuleTypes.ProjectStatus:
                Field(Loc.T("notifications.rules.fieldProject"), _cmbProject);
                Field(Loc.T("notifications.rules.fieldTargetStatus"), _cmbStatus);
                _params.Controls.Add(new Label { Text = Loc.T("notifications.rules.hintStatus"), Location = new Point(10, y), Size = new Size(406, 30), ForeColor = Muted, Font = new Font("Segoe UI", 8.25f, FontStyle.Italic) });
                break;
            case BotRuleTypes.ProjectScheduleReady:
                Field(Loc.T("notifications.rules.fieldProject"), _cmbProject);
                Field(Loc.T("notifications.rules.fieldDate"), _dtpDate);
                break;
            case BotRuleTypes.StaffCheckin:
                Field(Loc.T("notifications.rules.fieldStaff"), _cmbStaff);
                Field(Loc.T("notifications.rules.fieldDate"), _dtpDate);
                break;
        }
        UpdateExpiry();
    }

    private void Prefill(Dictionary<string, string?> p)
    {
        string V(string k) => p.TryGetValue(k, out var v) ? v ?? "" : "";
        if (DateTimeOffset.TryParse(V("trigger_at"), CultureInfo.InvariantCulture, DateTimeStyles.None, out var t))
            _dtpTrigger.Value = t.ToOffset(TimeSpan.FromHours(8)).DateTime;
        _txtMessage.Text = V("message");
        if (DateTime.TryParseExact(V("target_date"), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d)) _dtpDate.Value = d;
        _cmbProject.Text = V("project_id");
        _cmbStatus.Text = V("target_status");
        _cmbStaff.Text = V("target_staff_name");
    }

    private Dictionary<string, string?> Collect()
    {
        var d = new Dictionary<string, string?>();
        switch (RuleType)
        {
            case BotRuleTypes.TimeReminder:
                d["trigger_at"] = new DateTimeOffset(DateTime.SpecifyKind(_dtpTrigger.Value, DateTimeKind.Unspecified), TimeSpan.FromHours(8))
                    .ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);
                d["message"] = _txtMessage.Text.Trim();
                break;
            case BotRuleTypes.OwnScheduleReady:
                d["target_date"] = _dtpDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                d["project_id"] = _cmbProject.Text.Trim();
                break;
            case BotRuleTypes.OwnAttendanceApproved:
                d["target_date"] = _dtpDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                break;
            case BotRuleTypes.ProjectStatus:
                d["project_id"] = _cmbProject.Text.Trim();
                d["target_status"] = _cmbStatus.Text.Trim();
                break;
            case BotRuleTypes.ProjectScheduleReady:
                d["project_id"] = _cmbProject.Text.Trim();
                d["target_date"] = _dtpDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                break;
            case BotRuleTypes.StaffCheckin:
                d["target_staff_name"] = _cmbStaff.Text.Trim();
                d["target_date"] = _dtpDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                break;
        }
        return d;
    }

    private void UpdateExpiry()
    {
        var exp = string.IsNullOrEmpty(RuleType) ? null : BotRulesRepository.PreviewExpiry(RuleType, Collect());
        _lblExpiry.Text = exp.HasValue
            ? Loc.T("notifications.rules.expiryPreview", exp.Value.ToOffset(TimeSpan.FromHours(8)).ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture) + " MYT")
            : "";
    }

    private void TrySave()
    {
        _lblError.Text = "";
        string key = RuleType;
        if (key.Length == 0) return;
        if (string.IsNullOrWhiteSpace(_txtLabel.Text)) { _lblError.Text = Loc.T("notifications.rules.errLabel"); return; }
        var p = Collect();
        if (key == BotRuleTypes.TimeReminder)
        {
            if (string.IsNullOrWhiteSpace(p["message"])) { _lblError.Text = Loc.T("notifications.rules.errMessage"); return; }
            if (_dtpTrigger.Value <= DateTime.Now.AddMinutes(-1)) { _lblError.Text = Loc.T("notifications.rules.errPast"); return; }
        }
        if (key is BotRuleTypes.ProjectStatus or BotRuleTypes.ProjectScheduleReady && string.IsNullOrWhiteSpace(p["project_id"]))
        { _lblError.Text = Loc.T("notifications.rules.errProject"); return; }
        if (key == BotRuleTypes.StaffCheckin && string.IsNullOrWhiteSpace(p["target_staff_name"]))
        { _lblError.Text = Loc.T("notifications.rules.errStaff"); return; }
        ParamValues = p;
        DialogResult = DialogResult.OK;
        Close();
    }
}
