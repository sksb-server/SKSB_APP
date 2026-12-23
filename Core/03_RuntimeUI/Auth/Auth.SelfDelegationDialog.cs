namespace SKSB_App.Core.RuntimeUI.Auth;

using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;

/// <summary>Self-service delegation: primary Edit owners temporarily hand a manager to a colleague (max 30 days).</summary>
public sealed class SelfDelegationDialog : Form
{
    private sealed record Item(string Key, string Text)
    {
        public override string ToString() => Text;
    }

    private readonly AuthSessionSnapshot _session;
    private readonly ComboBox _cmbManager = new();
    private readonly ComboBox _cmbUser = new();
    private readonly ComboBox _cmbLevel = new();
    private readonly DateTimePicker _dtpStart = new();
    private readonly DateTimePicker _dtpEnd = new();
    private readonly TextBox _txtReason = new();
    private readonly CheckBox _chkApprove = new() { Text = "Can approve", AutoSize = true };
    private readonly Button _btnDelegate = new();
    private readonly Button _btnRevoke = new();
    private readonly Button _btnClose = new();
    private readonly Label _lblInfo = new();
    private readonly DataGridView _grid = new();
    private Dictionary<int, UserAccount> _users = new();

    private static DateTime Clamp(DateTime v, DateTime min, DateTime max) => v < min ? min : v > max ? max : v;

    public SelfDelegationDialog(AuthSessionSnapshot session, DateOnly? prefillStart = null, DateOnly? prefillEnd = null, string? prefillReason = null)
    {
        _session = session;
        SuspendLayout();
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9f, FontStyle.Regular);
        Text = Loc.T("portal.user.delegateAccess").TrimEnd('.');
        BackColor = Color.FromArgb(248, 250, 252);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(760, 560);
        Padding = new Padding(16);

        var top = new GroupBox { Text = "Delegate Duty (Primary Edit Managers Only)", Dock = DockStyle.Top, Height = 300, Padding = new Padding(10) };
        var form = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 8 };
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        _lblInfo.AutoSize = true;
        _lblInfo.ForeColor = Color.FromArgb(180, 83, 9);
        _lblInfo.MaximumSize = new Size(600, 0);
        _lblInfo.Visible = false;

        _cmbLevel.DropDownStyle = ComboBoxStyle.DropDownList;
        _cmbLevel.Items.Add(new Item("edit_full", "Edit (Full)"));
        _cmbLevel.Items.Add(new Item("edit", "Edit (Limited)"));
        _cmbLevel.Items.Add(new Item("read_full", "Read-Only (Full) + Comment"));
        _cmbLevel.Items.Add(new Item("read_only", "Read-Only (Limited) + Comment"));
        _cmbLevel.SelectedIndex = 0;
        _cmbManager.DropDownStyle = ComboBoxStyle.DropDownList;
        _cmbUser.DropDownStyle = ComboBoxStyle.DropDownList;

        _dtpStart.Format = DateTimePickerFormat.Short;
        _dtpEnd.Format = DateTimePickerFormat.Short;
        _dtpStart.MinDate = DateTime.Today;
        _dtpStart.MaxDate = DateTime.Today.AddDays(30);
        _dtpStart.Value = DateTime.Today;
        _dtpEnd.MinDate = DateTime.Today;
        _dtpEnd.MaxDate = DateTime.Today.AddDays(60);
        _dtpEnd.Value = DateTime.Today.AddDays(1);
        _dtpStart.ValueChanged += (_, _) => { if (_dtpEnd.Value.Date < _dtpStart.Value.Date) _dtpEnd.Value = _dtpStart.Value.Date; };

        if (prefillStart.HasValue)
        {
            var s = Clamp(prefillStart.Value.ToDateTime(TimeOnly.MinValue), _dtpStart.MinDate, _dtpStart.MaxDate);
            _dtpStart.Value = s;
            var e = prefillEnd.HasValue ? prefillEnd.Value.ToDateTime(TimeOnly.MinValue) : s;
            if (e < s) e = s;
            _dtpEnd.Value = Clamp(e, _dtpEnd.MinDate, _dtpEnd.MaxDate);
        }

        _txtReason.Multiline = true;
        _txtReason.Height = 50;
        if (!string.IsNullOrWhiteSpace(prefillReason)) _txtReason.Text = prefillReason.Trim();

        _btnDelegate.Text = "Delegate Access";
        _btnDelegate.AutoSize = true;
        _btnDelegate.Click += (_, _) => OnDelegate();

        void Row(int r, string label, Control c)
        {
            form.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            form.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 0, 6) }, 0, r);
            c.Dock = c is DateTimePicker ? DockStyle.None : DockStyle.Fill;
            if (c is DateTimePicker) c.Width = 140;
            c.Margin = new Padding(0, 3, 0, 3);
            form.Controls.Add(c, 1, r);
        }
        form.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        form.Controls.Add(_lblInfo, 0, 0);
        form.SetColumnSpan(_lblInfo, 2);
        Row(1, "Manager", _cmbManager);
        Row(2, "Covering User", _cmbUser);
        Row(3, "Access Level", _cmbLevel);
        Row(4, "Start Date", _dtpStart);
        Row(5, "End Date", _dtpEnd);
        Row(6, "Reason", _txtReason);
        Row(7, "Approval", _chkApprove);
        _cmbManager.SelectedIndexChanged += (_, _) => UpdateApproveState();
        top.Controls.Add(form);

        var bottom = new GroupBox { Text = "My Delegations", Dock = DockStyle.Fill, Padding = new Padding(10) };
        _grid.Dock = DockStyle.Fill;
        _grid.ReadOnly = true;
        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToDeleteRows = false;
        _grid.RowHeadersVisible = false;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.MultiSelect = false;
        _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        _grid.BackgroundColor = Color.White;
        foreach (string h in new[] { "Manager", "Covering User", "Level", "Start", "End", "Status", "Reason" })
            _grid.Columns.Add(h, h);

        var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Height = 40 };
        _btnClose.Text = "Close";
        _btnClose.DialogResult = DialogResult.Cancel;
        _btnClose.AutoSize = true;
        _btnRevoke.Text = "Revoke Selected";
        _btnRevoke.AutoSize = true;
        _btnRevoke.Click += (_, _) => OnRevoke();
        buttons.Controls.Add(_btnClose);
        buttons.Controls.Add(_btnRevoke);
        bottom.Controls.Add(_grid);
        bottom.Controls.Add(buttons);

        Controls.Add(bottom);
        Controls.Add(top);
        CancelButton = _btnClose;
        var btnRow = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 36, FlowDirection = FlowDirection.RightToLeft };
        btnRow.Controls.Add(_btnDelegate);
        top.Controls.Add(btnRow);
        ResumeLayout(true);

        Load += (_, _) => LoadData();
    }

    private void LoadData()
    {
        try
        {
            var managers = AuthRepository.GetPrimaryEditManagers(_session.UserId);
            var users = AuthRepository.GetActiveNonAdminUsersExcept(_session.UserId);
            _users = users.ToDictionary(u => u.UserId);

            _cmbManager.Items.Clear();
            foreach (string m in managers) _cmbManager.Items.Add(new Item(m, ManagerKeys.DisplayName(m)));
            _cmbUser.Items.Clear();
            foreach (var u in users)
                _cmbUser.Items.Add(new Item(u.UserId.ToString(), string.IsNullOrWhiteSpace(u.DisplayName) ? u.Username : $"{u.DisplayName} ({u.Username})"));
            if (_cmbManager.Items.Count > 0) _cmbManager.SelectedIndex = 0;
            if (_cmbUser.Items.Count > 0) _cmbUser.SelectedIndex = 0;

            bool can = managers.Count > 0 && users.Count > 0;
            _cmbManager.Enabled = _cmbUser.Enabled = _cmbLevel.Enabled = _dtpStart.Enabled = _dtpEnd.Enabled =
                _txtReason.Enabled = _btnDelegate.Enabled = can;
            _lblInfo.Visible = !can;
            UpdateApproveState();
            if (!can)
                _lblInfo.Text = managers.Count == 0
                    ? "You hold no primary Edit manager, so there is nothing you can delegate."
                    : "No eligible covering users are available.";
            RefreshGrid();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            _btnDelegate.Enabled = _btnRevoke.Enabled = false;
        }
    }

    private void UpdateApproveState()
    {
        bool allowed = _cmbManager.Enabled && _cmbManager.SelectedItem is Item m
            && (_session.IsAdmin || (_session.ApprovePermissions.TryGetValue(m.Key, out var a) && a));
        _chkApprove.Enabled = allowed;
        if (!allowed) _chkApprove.Checked = false;
    }

    private void RefreshGrid()
    {
        _grid.Rows.Clear();
        var all = AuthRepository.GetAllUsers().ToDictionary(u => u.UserId);
        foreach (var d in AuthRepository.GetDelegationsCreatedByUser(_session.UserId))
        {
            string who = all.TryGetValue(d.ToUserId, out var u) ? (string.IsNullOrWhiteSpace(u.DisplayName) ? u.Username : u.DisplayName) : d.ToUserId.ToString();
            string status = d.RevokedAt.HasValue ? "Revoked"
                : d.EndsOn.Date < DateTime.Today ? "Expired"
                : d.StartsOn.Date > DateTime.Today ? "Scheduled" : "Active";
            int i = _grid.Rows.Add(ManagerKeys.DisplayName(d.ManagerKey ?? string.Empty), who,
                d.GrantedLevel.Trim().ToLowerInvariant() switch
                {
                    "edit_full" => "Edit (Full)",
                    "edit" => "Edit (Limited)",
                    "read_full" => "Read-Only (Full) + Comment",
                    _ => "Read-Only (Limited) + Comment"
                } + (d.CanApprove ? " + Approve" : string.Empty),
                d.StartsOn.ToString("yyyy-MM-dd"), d.EndsOn.ToString("yyyy-MM-dd"), status, d.Reason);
            _grid.Rows[i].Tag = d.DelegationId;
        }
    }

    private void OnDelegate()
    {
        if (_cmbManager.SelectedItem is not Item m || _cmbUser.SelectedItem is not Item u || _cmbLevel.SelectedItem is not Item lv) return;
        var level = lv.Key switch
        {
            "edit_full" => ManagerAccessLevel.EditFull,
            "edit" => ManagerAccessLevel.Edit,
            "read_full" => ManagerAccessLevel.ReadFull,
            _ => ManagerAccessLevel.ReadOnly
        };
        try
        {
            if (!AuthRepository.CreateSelfDelegation(_session.UserId, int.Parse(u.Key), m.Key, level,
                    DateOnly.FromDateTime(_dtpStart.Value.Date), DateOnly.FromDateTime(_dtpEnd.Value.Date),
                    _txtReason.Text.Trim(), out string? err, _chkApprove.Checked))
            {
                MessageBox.Show(this, err ?? "Delegation failed.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            _txtReason.Clear();
            RefreshGrid();
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
        {
            MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void OnRevoke()
    {
        if (_grid.CurrentRow?.Tag is not long id) return;
        try
        {
            if (!AuthRepository.RevokeSelfDelegation(id, _session.UserId))
                MessageBox.Show(this, "Delegation is already revoked or not yours.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            RefreshGrid();
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
        {
            MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
