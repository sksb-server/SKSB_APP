namespace SKSB_App.Core.RuntimeUI.Auth;

#if DEBUG
using SKSB_App.Core.Integration.Auth;

/// <summary>DEBUG-only admin editor for <c>app.users</c>, passwords and the manager access matrix (incl. fallback access).</summary>
public sealed class UsersAdminPanel : UserControl
{
    private static readonly Color Slate800 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color Slate200 = Color.FromArgb(226, 232, 240);
    private static readonly Color Slate50 = Color.FromArgb(248, 250, 252);
    private static readonly Color Indigo600 = Color.FromArgb(79, 70, 229);
    private static readonly Color Red600 = Color.FromArgb(220, 38, 38);
    private static readonly Color Emerald600 = Color.FromArgb(5, 150, 105);

    private static readonly string[] NotifyModes = { "instant", "daily_digest", "in_app_only" };
    private static readonly string[] LevelLabels =
    {
        "None",
        "Fallback Access",
        "Read-Only",
        "Read-Only + Fallback Access",
        "Edit"
    };

    /// <summary>Maps a stored level + fallback flag to a matrix dropdown index. Edit ignores fallback.</summary>
    private static int ToMatrixIndex(ManagerAccessLevel level, bool isFallback) => level switch
    {
        ManagerAccessLevel.Edit => 4,
        ManagerAccessLevel.ReadOnly => isFallback ? 3 : 2,
        _ => isFallback ? 1 : 0
    };

    /// <summary>Decodes a matrix dropdown index into access level + fallback flag.</summary>
    private static (ManagerAccessLevel Level, bool IsFallback) FromMatrixIndex(int index) => index switch
    {
        1 => (ManagerAccessLevel.None, true),
        2 => (ManagerAccessLevel.ReadOnly, false),
        3 => (ManagerAccessLevel.ReadOnly, true),
        4 => (ManagerAccessLevel.Edit, false),
        _ => (ManagerAccessLevel.None, false)
    };

    private DataGridView _grid = null!;
    private Button _btnNew = null!, _btnRefresh = null!, _btnSave = null!, _btnSetPwd = null!;
    private Label _lblStatus = null!;
    private TextBox _txtUsername = null!, _txtDisplay = null!, _txtEmail = null!, _txtStaffId = null!, _txtErp = null!;
    private TextBox _txtNewPwd = null!, _txtConfirmPwd = null!;
    private ComboBox _cboNotify = null!;
    private CheckBox _chkActive = null!, _chkAdmin = null!, _chkMustChange = null!;
    private readonly Dictionary<string, ComboBox> _matrix = new(StringComparer.OrdinalIgnoreCase);

    private ListBox _lstPcs = null!;
    private Button _btnBindPc = null!, _btnUnlinkPc = null!, _btnAddDeleg = null!, _btnRevokeDeleg = null!;
    private DataGridView _delegGrid = null!;
    private CheckBox _chkAllDeleg = null!;
    private Label _lblAutoFallback = null!;
    private readonly ToolTip _tip = new();
    private List<DeviceBinding> _userPcs = new();
    private List<DeviceBinding> _bindings = new();
    private List<AccessDelegation> _delegations = new();
    private List<UserAccount> _users = new();
    private UserAccount? _current;
    private CheckBox _chkAllowSelfSetup = null!;
    private bool _updatingSelfSetup;
    private Dictionary<long, (string ShortName, string Email)> _staffLookup = new();
    private bool _loading;

    public UsersAdminPanel()
    {
        Dock = DockStyle.Fill;
        BackColor = Slate50;
        Font = new Font("Segoe UI", 9f);
        BuildLayout();
        SetEditor(null);
    }

    // =========================================================================
    // LAYOUT
    // =========================================================================
    private void BuildLayout()
    {
        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Vertical,
            BackColor = Slate200,
            SplitterWidth = 5
        };
        split.Panel1.BackColor = Slate50;
        split.Panel2.BackColor = Slate50;

        // --- Left: toolbar + grid ---
        var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3 };
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = new Padding(0, 0, 0, 6) };
        _btnNew = MakeButton("New User", true);
        _btnRefresh = MakeButton("Refresh", false);
        _btnNew.Click += (s, e) => SetEditor(new UserAccount { IsActive = true });
        _btnRefresh.Click += (s, e) => RefreshData();
        bar.Controls.AddRange(new Control[] { _btnNew, _btnRefresh });

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            EnableHeadersVisualStyles = false
        };
        _grid.ColumnHeadersDefaultCellStyle.BackColor = Slate800;
        _grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        _grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _grid.SelectionChanged += (s, e) =>
        {
            if (_loading || _grid.CurrentRow?.Tag is not UserAccount u) return;
            SetEditor(u);
        };

        _lblStatus = new Label { AutoSize = true, ForeColor = Slate500, Margin = new Padding(0, 6, 0, 0) };

        left.Controls.Add(bar, 0, 0);
        left.Controls.Add(_grid, 0, 1);
        left.Controls.Add(_lblStatus, 0, 2);
        split.Panel1.Padding = new Padding(0, 0, 6, 0);
        split.Panel1.Controls.Add(left);

        // --- Right: editor (scrollable) ---
        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Slate50 };
        var editor = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            Padding = new Padding(6, 0, 6, 6)
        };
        editor.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        editor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        _txtUsername = MakeText();
        _txtDisplay = MakeText();
        _txtEmail = MakeText();
        _cboNotify = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        _cboNotify.Items.AddRange(NotifyModes);
        _txtStaffId = MakeText();
        _txtStaffId.TextChanged += (s, e) => ApplyStaffDerivedFields();
        _txtErp = MakeText();
        _chkActive = new CheckBox { Text = "Active", AutoSize = true };
        _chkAdmin = new CheckBox { Text = "Admin", AutoSize = true };
        var adminNote = new Label { Text = "Full Edit access to all managers — requires password", AutoSize = true, ForeColor = Slate500 };
        var adminRow = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
        adminRow.Controls.AddRange(new Control[] { _chkAdmin, adminNote });

        AddRow(editor, "Username", _txtUsername);
        AddRow(editor, "Display Name", _txtDisplay);
        AddRow(editor, "Email", _txtEmail);
        AddRow(editor, "Notification Mode", _cboNotify);
        AddRow(editor, "Staff ID (optional)", _txtStaffId);
        AddRow(editor, "ERP Username (on hold until SQL migration)", _txtErp);
        AddRow(editor, "", _chkActive);
        AddRow(editor, "", adminRow);

        // Password group
        _txtNewPwd = MakeText(); _txtNewPwd.UseSystemPasswordChar = true;
        _txtConfirmPwd = MakeText(); _txtConfirmPwd.UseSystemPasswordChar = true;
        _chkMustChange = new CheckBox { Text = "Require change on next login", AutoSize = true };
        _btnSetPwd = MakeButton("Set Password", false);
        _btnSetPwd.Click += (s, e) => SetPassword();
        var pwdGroup = MakeGroup("Set / Reset Password");
        var pwdTbl = NewInnerTable();
        _chkAllowSelfSetup = new CheckBox { Text = "Allow user to set own password on next login (no password required)", AutoSize = true };
        _chkAllowSelfSetup.CheckedChanged += (s, e) => OnAllowSelfSetupChanged();
        AddRow(pwdTbl, "", _chkAllowSelfSetup);
        AddRow(pwdTbl, "New Password", _txtNewPwd);
        AddRow(pwdTbl, "Confirm Password", _txtConfirmPwd);
        AddRow(pwdTbl, "", _chkMustChange);
        AddRow(pwdTbl, "", _btnSetPwd);
        pwdGroup.Controls.Add(pwdTbl);
        AddSpan(editor, pwdGroup);

        // Matrix group
        var matrixGroup = MakeGroup("Manager Access Matrix");
        var matrixTbl = NewInnerTable();
        foreach (string key in ManagerKeys.All)
        {
            var cbo = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
            cbo.Items.AddRange(LevelLabels);
            cbo.SelectedIndex = 0;
            cbo.MouseWheel += (s, e) =>
            {
                if (cbo.DroppedDown) return;
                if (e is HandledMouseEventArgs h) h.Handled = true;
                int step = e.Delta * 48 / 120;
                if (step == 0 && e.Delta != 0) step = Math.Sign(e.Delta);
                scroll.AutoScrollPosition = new Point(-scroll.AutoScrollPosition.X, Math.Max(0, -scroll.AutoScrollPosition.Y - step));
            };
            _matrix[key] = cbo;
            AddRow(matrixTbl, char.ToUpperInvariant(key[0]) + key[1..], cbo);
        }
        matrixGroup.Controls.Add(matrixTbl);
        AddSpan(editor, matrixGroup);

        // PC binding group
        var pcGroup = MakeGroup("PC Device Binding");
        var pcTbl = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        _lstPcs = new ListBox { Dock = DockStyle.Fill, Height = 64, IntegralHeight = false };
        _lstPcs.MouseMove += (s, e) =>
        {
            int i = _lstPcs.IndexFromPoint(e.Location);
            _tip.SetToolTip(_lstPcs, i >= 0 && i < _userPcs.Count ? "MachineGuid: " + _userPcs[i].MachineGuid : string.Empty);
        };
        _btnBindPc = MakeButton("Bind Office PC…", true);
        _btnUnlinkPc = MakeButton("Unlink PC", false);
        _btnBindPc.Click += (s, e) => BindOfficePc();
        _btnUnlinkPc.Click += (s, e) => UnlinkPc();
        var pcBar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true };
        pcBar.Controls.AddRange(new Control[] { _btnBindPc, _btnUnlinkPc });
        pcTbl.Controls.Add(_lstPcs);
        pcTbl.Controls.Add(pcBar);
        pcGroup.Controls.Add(pcTbl);
        AddSpan(editor, pcGroup);

        // Leave delegation group
        var delGroup = MakeGroup("Leave Delegations");
        var delTbl = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        _chkAllDeleg = new CheckBox { Text = "Show all delegations", AutoSize = true };
        _chkAllDeleg.CheckedChanged += (s, e) => RenderDelegations();
        _delegGrid = new DataGridView
        {
            Dock = DockStyle.Fill,
            Height = 150,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            EnableHeadersVisualStyles = false
        };
        _delegGrid.ColumnHeadersDefaultCellStyle.BackColor = Slate800;
        _delegGrid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        _delegGrid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _btnAddDeleg = MakeButton("Add Leave Delegation", true);
        _btnRevokeDeleg = MakeButton("Revoke Selected", false);
        _btnAddDeleg.Click += (s, e) => AddDelegation();
        _btnRevokeDeleg.Click += (s, e) => RevokeDelegation();
        var delBar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true };
        delBar.Controls.AddRange(new Control[] { _btnAddDeleg, _btnRevokeDeleg, _chkAllDeleg });
        _lblAutoFallback = new Label { AutoSize = true, ForeColor = Slate500, MaximumSize = new Size(520, 0), Margin = new Padding(0, 4, 0, 0) };
        delTbl.Controls.Add(delBar);
        delTbl.Controls.Add(_delegGrid);
        delTbl.Controls.Add(_lblAutoFallback);
        delGroup.Controls.Add(delTbl);
        AddSpan(editor, delGroup);

        _btnSave = MakeButton("Save User & Permissions", true);
        _btnSave.Click += (s, e) => SaveUser();
        AddSpan(editor, _btnSave);

        scroll.Controls.Add(editor);
        split.Panel2.Padding = new Padding(6, 0, 0, 0);
        split.Panel2.Controls.Add(scroll);

        Controls.Add(split);
        Padding = new Padding(2);
        Load += (s, e) =>
        {
            try { split.SplitterDistance = Math.Max(300, (int)(split.Width * 0.5)); } catch { }
        };
    }

    private Button MakeButton(string text, bool primary)
    {
        var b = new Button
        {
            Text = text,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(8, 3, 8, 3),
            FlatStyle = FlatStyle.Flat,
            BackColor = primary ? Indigo600 : Color.White,
            ForeColor = primary ? Color.White : Slate800,
            Margin = new Padding(0, 0, 8, 4),
            UseVisualStyleBackColor = false
        };
        b.FlatAppearance.BorderColor = primary ? Indigo600 : Slate200;
        return b;
    }

    private static TextBox MakeText() => new() { Dock = DockStyle.Fill, MinimumSize = new Size(220, 0) };

    private static GroupBox MakeGroup(string title) => new()
    {
        Text = title,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        Dock = DockStyle.Fill,
        Padding = new Padding(8, 4, 8, 8),
        Margin = new Padding(0, 10, 0, 0)
    };

    private static TableLayoutPanel NewInnerTable()
    {
        var t = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2 };
        t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        return t;
    }

    private static void AddRow(TableLayoutPanel t, string label, Control c)
    {
        int row = t.RowCount++;
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 10, 6) }, 0, row);
        c.Margin = new Padding(0, 3, 0, 3);
        t.Controls.Add(c, 1, row);
    }

    private static void AddSpan(TableLayoutPanel t, Control c)
    {
        int row = t.RowCount++;
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(c, 0, row);
        t.SetColumnSpan(c, 2);
    }

    // =========================================================================
    // DATA
    // =========================================================================
    /// <summary>Reloads users, permissions, PC bindings, delegations and the auto-fallback preview together.</summary>
    public void RefreshData()
    {
        int? keepId = _current?.UserId > 0 ? _current.UserId : null;
        try
        {
            Cursor = Cursors.WaitCursor;
            _users = AuthRepository.GetAllUsers();
            _staffLookup = AuthRepository.GetStaffProfileLookup();
            try
            {
                _bindings = AuthRepository.GetAllDeviceBindings();
                _delegations = AuthRepository.GetAllDelegations();
                var auto = AuthRepository.GetActiveAutoFallbackPreview();
                _lblAutoFallback.Text = auto.Count == 0
                    ? "Auto-Fallback today: none active."
                    : "Auto-Fallback today: " + string.Join("; ", auto.Select(a =>
                        $"{ManagerKeys.DisplayName(a.ManagerKey)} → {a.DisplayName} ({a.PrimaryHoldersOnLeaveCount} primary on leave)"));
            }
            catch (Exception ex)
            {
                _bindings = new();
                _delegations = new();
                _lblAutoFallback.Text = "Devices/delegations unavailable: " + ex.Message;
            }
            _loading = true;
            _grid.Rows.Clear();
            _grid.Columns.Clear();
            foreach (string h in new[] { "Username", "Display Name", "Bound PC", "Email", "Staff ID", "ERP User", "Admin", "Active", "Password Set?", "Last Login" })
                _grid.Columns.Add(h, h);
            foreach (var u in _users)
            {
                string pcs = string.Join(", ", _bindings.Where(b => b.DefaultUserId == u.UserId).Select(b => b.MachineName));
                int i = _grid.Rows.Add(u.Username, u.DisplayName, pcs, u.Email ?? "", u.StaffId?.ToString() ?? "", u.ErpUsername ?? "",
                    u.IsAdmin ? "Yes" : "", u.IsActive ? "Yes" : "No", string.IsNullOrEmpty(u.PasswordHash) ? "No" : "Yes",
                    u.LastLoginAt?.ToString("yyyy-MM-dd HH:mm") ?? "");
                _grid.Rows[i].Tag = u;
            }
            _grid.ClearSelection();
            _loading = false;
            var match = keepId.HasValue ? _users.FirstOrDefault(u => u.UserId == keepId.Value) : null;
            if (match != null)
            {
                foreach (DataGridViewRow r in _grid.Rows)
                    if (r.Tag is UserAccount ru && ru.UserId == match.UserId) { r.Selected = true; break; }
                SetEditor(match);
            }
            else SetEditor(null);
            SetStatus($"{_users.Count} user(s) loaded.", false);
        }
        catch (Exception ex)
        {
            _loading = false;
            SetStatus("Load failed: " + ex.Message, true);
        }
        finally { Cursor = Cursors.Default; }
    }

    private void SetStatus(string msg, bool error)
    {
        _lblStatus.Text = msg;
        _lblStatus.ForeColor = error ? Red600 : Emerald600;
    }

    private void SetEditor(UserAccount? u)
    {
        _current = u;
        bool has = u != null;
        foreach (Control c in new Control[] { _txtUsername, _txtDisplay, _txtEmail, _cboNotify, _txtStaffId, _txtErp,
                     _chkActive, _chkAdmin, _btnSave })
            c.Enabled = has;
        foreach (var cbo in _matrix.Values) cbo.Enabled = has;
        bool saved = has && u!.UserId > 0;
        _btnSetPwd.Enabled = saved;
        _txtNewPwd.Enabled = _txtConfirmPwd.Enabled = _chkMustChange.Enabled = saved;
        _txtNewPwd.Text = _txtConfirmPwd.Text = string.Empty;
        _chkMustChange.Checked = false;

        _updatingSelfSetup = true;
        try
        {
            if (u == null)
            {
                _chkAllowSelfSetup.Checked = false; _chkAllowSelfSetup.Enabled = false;
            }
            else if (u.IsAdmin)
            {
                _chkAllowSelfSetup.Checked = false; _chkAllowSelfSetup.Enabled = false;
                _tip.SetToolTip(_chkAllowSelfSetup, "Admin accounts always require a password.");
            }
            else if (u.UserId <= 0)
            {
                _chkAllowSelfSetup.Checked = true; _chkAllowSelfSetup.Enabled = false;
                _tip.SetToolTip(_chkAllowSelfSetup, "New non-admin users set their own password on first login.");
            }
            else
            {
                bool hasNoPwd = string.IsNullOrEmpty(u.PasswordHash);
                _chkAllowSelfSetup.Checked = hasNoPwd;
                _chkAllowSelfSetup.Enabled = !hasNoPwd;
                _tip.SetToolTip(_chkAllowSelfSetup, hasNoPwd
                    ? "Password is cleared. User can sign in without a password and will be prompted to set a new one."
                    : "Clears the current password so the user can sign in without a password and set a new one on next login.");
            }
        }
        finally { _updatingSelfSetup = false; }

        _txtUsername.Text = u?.Username ?? string.Empty;
        _txtDisplay.Text = u?.DisplayName ?? string.Empty;
        _txtEmail.Text = u?.Email ?? string.Empty;
        int mi = Array.IndexOf(NotifyModes, u?.EmailNotifyMode ?? "daily_digest");
        _cboNotify.SelectedIndex = mi >= 0 ? mi : 1;
        _txtStaffId.Text = u?.StaffId?.ToString() ?? string.Empty;
        _txtErp.Text = u?.ErpUsername ?? string.Empty;
        _chkActive.Checked = u?.IsActive ?? true;
        _chkAdmin.Checked = u?.IsAdmin ?? false;

        foreach (var cbo in _matrix.Values) cbo.SelectedIndex = 0;
        if (saved)
        {
            try
            {
                var perms = AuthRepository.GetUserPermissions(u!.UserId);
                var fallbacks = ManagerKeys.ParseFallbackCsv(u.FallbackManagers).ToHashSet(StringComparer.OrdinalIgnoreCase);
                foreach (string key in ManagerKeys.All)
                {
                    perms.TryGetValue(key, out var level);
                    _matrix[key].SelectedIndex = ToMatrixIndex(level, fallbacks.Contains(key));
                }
            }
            catch (Exception ex) { SetStatus("Permissions load failed: " + ex.Message, true); }
        }
        RenderPcs();
        RenderDelegations();
        ApplyStaffDerivedFields();
    }

    /// <summary>When a Staff ID is present, Display Name (Staff Short Name) and Email (SQL Payroll) are derived and read-only.</summary>
    private void ApplyStaffDerivedFields()
    {
        if (_current == null) return;
        if (long.TryParse(_txtStaffId.Text.Trim(), out long sid) && sid > 0)
        {
            _txtDisplay.ReadOnly = true;
            _txtEmail.ReadOnly = true;
            _txtDisplay.BackColor = _txtEmail.BackColor = Slate50;
            _tip.SetToolTip(_txtDisplay, "Derived from Staff Short Name");
            _tip.SetToolTip(_txtEmail, "Synced from SQL Payroll (HR_EMP.EMAIL)");
            if (_staffLookup.TryGetValue(sid, out var sp))
            {
                if (!string.IsNullOrWhiteSpace(sp.ShortName)) _txtDisplay.Text = sp.ShortName;
                _txtEmail.Text = !string.IsNullOrWhiteSpace(sp.Email)
                    ? sp.Email
                    : (_current.StaffId == sid ? (_current.Email ?? string.Empty) : string.Empty);
            }
        }
        else
        {
            _txtDisplay.ReadOnly = false;
            _txtEmail.ReadOnly = false;
            _txtDisplay.BackColor = _txtEmail.BackColor = SystemColors.Window;
            _tip.SetToolTip(_txtDisplay, string.Empty);
            _tip.SetToolTip(_txtEmail, string.Empty);
        }
    }

    // =========================================================================
    // PC BINDINGS
    // =========================================================================
    private void RenderPcs()
    {
        bool saved = _current is { UserId: > 0 };
        _userPcs = saved ? _bindings.Where(b => b.DefaultUserId == _current!.UserId).ToList() : new();
        _lstPcs.Items.Clear();
        foreach (var b in _userPcs) _lstPcs.Items.Add($"{_current!.Username} ({b.MachineName})");
        if (_lstPcs.Items.Count > 0) _lstPcs.SelectedIndex = 0;
        _lstPcs.Enabled = _btnBindPc.Enabled = saved;
        _btnUnlinkPc.Enabled = saved;
    }

    private void BindOfficePc()
    {
        if (_current is not { UserId: > 0 }) return;
        var target = _current;
        List<KnownDevice> devices;
        try
        {
            AuthRepository.RegisterCurrentDeviceSafe();
            devices = AuthRepository.GetAllKnownDevicesWithBinding();
        }
        catch (Exception ex) { SetStatus("Load PCs failed: " + ex.Message, true); return; }
        if (devices.Count == 0) { SetStatus("No office PCs discovered yet.", true); return; }

        string thisGuid = MachineIdentity.GetMachineGuid();
        using var dlg = NewDialog($"Bind Office PC to {target.Username}", out var table);
        var lv = new ListView
        {
            View = View.Details, FullRowSelect = true, MultiSelect = false, HideSelection = false,
            Dock = DockStyle.Fill, Height = 240, MinimumSize = new Size(640, 240)
        };
        lv.Columns.Add("PC", 170);
        lv.Columns.Add("Status", 170);
        lv.Columns.Add("Windows User", 120);
        lv.Columns.Add("Last Seen", 140);
        foreach (var d in devices)
        {
            string pc = string.IsNullOrWhiteSpace(d.MachineName) ? d.MachineGuid : d.MachineName;
            if (d.MachineGuid.Equals(thisGuid, StringComparison.OrdinalIgnoreCase)) pc += " (This PC)";
            string status = d.BoundUserId == null ? "Unbound" : $"Currently bound to @{d.BoundUsername}";
            var item = new ListViewItem(new[] { pc, status, d.WindowsUser, d.LastSeenAt.ToLocalTime().ToString("yyyy-MM-dd HH:mm") }) { Tag = d };
            lv.Items.Add(item);
        }
        lv.Items[0].Selected = true;
        AddSpan(table, lv);
        if (!ConfirmDialog(dlg, table)) return;
        if (lv.SelectedItems.Count == 0 || lv.SelectedItems[0].Tag is not KnownDevice dev) return;

        if (dev.BoundUserId.HasValue && dev.BoundUserId.Value != target.UserId
            && MessageBox.Show(this, $"'{dev.MachineName}' is bound to @{dev.BoundUsername}. Reassign to @{target.Username}?",
                "Reassign PC", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        try
        {
            AuthRepository.UpsertDeviceBinding(dev.MachineGuid, dev.MachineName, target.UserId, AuthContext.ResolvedUsername);
            RefreshData();
            SetStatus($"Bound '{dev.MachineName}' to {target.Username}.", false);
        }
        catch (Exception ex) { SetStatus("Bind failed: " + ex.Message, true); }
    }

    private void UnlinkPc()
    {
        int i = _lstPcs.SelectedIndex;
        if (i < 0 || i >= _userPcs.Count) { SetStatus("Select a bound PC first.", true); return; }
        var sel = _userPcs[i];
        if (MessageBox.Show(this, $"Unlink '{sel.MachineName}'?", "Unlink PC", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        try
        {
            AuthRepository.DeleteDeviceBinding(sel.MachineGuid);
            RefreshData();
            SetStatus($"Unlinked '{sel.MachineName}'.", false);
        }
        catch (Exception ex) { SetStatus("Unlink failed: " + ex.Message, true); }
    }

    // =========================================================================
    // DELEGATIONS
    // =========================================================================
    private string UserName(int id) => _users.FirstOrDefault(u => u.UserId == id)?.Username ?? $"#{id}";

    private void RenderDelegations()
    {
        _delegGrid.Columns.Clear();
        _delegGrid.Rows.Clear();
        foreach (string h in new[] { "From User", "Covering User", "Scope", "Level", "Start", "End", "Status", "Reason" })
            _delegGrid.Columns.Add(h, h);
        int? uid = _current is { UserId: > 0 } ? _current.UserId : null;
        var today = DateTime.Today;
        foreach (var d in _delegations)
        {
            if (!_chkAllDeleg.Checked && (uid == null || (d.FromUserId != uid && d.ToUserId != uid))) continue;
            string status = d.RevokedAt.HasValue ? "Revoked"
                : today < d.StartsOn.Date ? "Scheduled"
                : today > d.EndsOn.Date ? "Expired" : "Active";
            string scope = string.IsNullOrWhiteSpace(d.ManagerKey) ? "All" : ManagerKeys.DisplayName(d.ManagerKey);
            string level = d.GrantedLevel.Equals("edit", StringComparison.OrdinalIgnoreCase) ? "Edit" : "Read-Only";
            int i = _delegGrid.Rows.Add(UserName(d.FromUserId), UserName(d.ToUserId), scope, level,
                d.StartsOn.ToString("yyyy-MM-dd"), d.EndsOn.ToString("yyyy-MM-dd"), status, d.Reason);
            _delegGrid.Rows[i].Tag = d;
        }
        _delegGrid.ClearSelection();
        _btnAddDeleg.Enabled = _btnRevokeDeleg.Enabled = _chkAllDeleg.Enabled = _users.Count > 0;
    }

    private void AddDelegation()
    {
        var active = _users.Where(u => u.IsActive).ToList();
        if (active.Count < 2) { SetStatus("At least two active users are required.", true); return; }

        using var dlg = NewDialog("Add Leave Delegation", out var table);
        string[] labels = active.Select(u => $"{u.Username} — {u.DisplayName}").ToArray();
        var cboFrom = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        var cboTo = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        cboFrom.Items.AddRange(labels); cboTo.Items.AddRange(labels);
        int fromIdx = _current is { UserId: > 0 } ? active.FindIndex(u => u.UserId == _current.UserId) : -1;
        cboFrom.SelectedIndex = Math.Max(0, fromIdx);
        cboTo.SelectedIndex = cboFrom.SelectedIndex == 0 ? 1 : 0;
        var cboMgr = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        cboMgr.Items.Add("All");
        cboMgr.Items.AddRange(ManagerKeys.All.Select(ManagerKeys.DisplayName).ToArray());
        cboMgr.SelectedIndex = 0;
        var cboLvl = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        cboLvl.Items.AddRange(new object[] { "Read-Only", "Edit" });
        cboLvl.SelectedIndex = 1;
        var dtStart = new DateTimePicker { Format = DateTimePickerFormat.Short, Value = DateTime.Today, Dock = DockStyle.Fill };
        var dtEnd = new DateTimePicker { Format = DateTimePickerFormat.Short, Value = DateTime.Today.AddDays(7), Dock = DockStyle.Fill };
        var txtReason = new TextBox { Dock = DockStyle.Fill };
        AddRow(table, "From User", cboFrom);
        AddRow(table, "Covering User", cboTo);
        AddRow(table, "Manager", cboMgr);
        AddRow(table, "Level", cboLvl);
        AddRow(table, "Start Date", dtStart);
        AddRow(table, "End Date", dtEnd);
        AddRow(table, "Reason", txtReason);
        if (!ConfirmDialog(dlg, table)) return;

        if (cboFrom.SelectedIndex == cboTo.SelectedIndex) { SetStatus("From and Covering user must differ.", true); return; }
        if (dtEnd.Value.Date < dtStart.Value.Date) { SetStatus("End date is before start date.", true); return; }
        try
        {
            string? key = cboMgr.SelectedIndex == 0 ? null : ManagerKeys.All[cboMgr.SelectedIndex - 1];
            AuthRepository.CreateDelegation(active[cboFrom.SelectedIndex].UserId, active[cboTo.SelectedIndex].UserId, key,
                cboLvl.SelectedIndex == 0 ? ManagerAccessLevel.ReadOnly : ManagerAccessLevel.Edit,
                dtStart.Value, dtEnd.Value, txtReason.Text.Trim(), AuthContext.ResolvedUsername);
            RefreshData();
            SetStatus("Delegation added.", false);
        }
        catch (Exception ex) { SetStatus("Add failed: " + ex.Message, true); }
    }

    private void RevokeDelegation()
    {
        if (_delegGrid.CurrentRow?.Tag is not AccessDelegation d) { SetStatus("Select a delegation first.", true); return; }
        if (d.RevokedAt.HasValue) { SetStatus("Already revoked.", true); return; }
        try
        {
            AuthRepository.RevokeDelegation(d.DelegationId);
            RefreshData();
            SetStatus("Delegation revoked.", false);
        }
        catch (Exception ex) { SetStatus("Revoke failed: " + ex.Message, true); }
    }

    private Form NewDialog(string title, out TableLayoutPanel table)
    {
        var f = new Form
        {
            Text = title,
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MinimizeBox = false,
            MaximizeBox = false,
            ShowInTaskbar = false,
            BackColor = Slate50,
            Font = new Font("Segoe UI", 9f),
            Padding = new Padding(12)
        };
        f.SuspendLayout();
        table = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 2, Dock = DockStyle.Fill, Margin = new Padding(0), MinimumSize = new Size(440, 0) };
        table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        return f;
    }

    private bool ConfirmDialog(Form dlg, TableLayoutPanel table)
    {
        var ok = MakeButton("OK", true);
        var cancel = MakeButton("Cancel", false);
        ok.DialogResult = DialogResult.OK;
        cancel.DialogResult = DialogResult.Cancel;
        var bar = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill, Margin = new Padding(0, 10, 0, 0) };
        bar.Controls.AddRange(new Control[] { cancel, ok });
        AddSpan(table, bar);
        dlg.Controls.Add(table);
        dlg.AcceptButton = ok;
        dlg.CancelButton = cancel;
        dlg.AutoScaleDimensions = new SizeF(96f, 96f);
        dlg.AutoScaleMode = AutoScaleMode.Dpi;
        dlg.AutoSize = true;
        dlg.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        dlg.ResumeLayout(true);
        return dlg.ShowDialog(FindForm() ?? (IWin32Window)this) == DialogResult.OK;
    }

    private void SaveUser()
    {
        if (_current == null) return;
        string username = _txtUsername.Text.Trim();
        if (username.Length == 0) { SetStatus("Username is required.", true); return; }

        long? staffId = null;
        if (_txtStaffId.Text.Trim().Length > 0)
        {
            if (!long.TryParse(_txtStaffId.Text.Trim(), out long sid) || sid <= 0) { SetStatus("Staff ID must be a positive number.", true); return; }
            staffId = sid;
        }

        try
        {
            string email = _txtEmail.Text.Trim();
            string erp = _txtErp.Text.Trim();
            var perms = new Dictionary<string, ManagerAccessLevel>(StringComparer.OrdinalIgnoreCase);
            var fallbackKeys = new List<string>();
            foreach (string key in ManagerKeys.All)
            {
                var (level, isFallback) = FromMatrixIndex(_matrix[key].SelectedIndex);
                perms[key] = level;
                if (isFallback) fallbackKeys.Add(key);
            }
            var u = new UserAccount
            {
                UserId = _current.UserId,
                StaffId = staffId,
                Username = username,
                DisplayName = _txtDisplay.Text.Trim(),
                Email = email.Length == 0 ? null : email,
                EmailNotifyMode = _cboNotify.SelectedItem as string ?? "daily_digest",
                FallbackManagers = ManagerKeys.FormatFallbackCsv(fallbackKeys),
                IsAdmin = _chkAdmin.Checked,
                IsActive = _chkActive.Checked,
                ErpUsername = erp.Length == 0 ? null : erp,
                MustChangePassword = _current.MustChangePassword
            };
            int id = AuthRepository.UpsertUser(u);
            AuthRepository.SetUserPermissions(id, perms, AuthContext.ResolvedUsername);

            _current = new UserAccount { UserId = id };
            RefreshData();
            foreach (DataGridViewRow r in _grid.Rows)
                if (r.Tag is UserAccount ru && ru.UserId == id) { r.Selected = true; break; }
            SetStatus($"Saved '{username}'.", false);
        }
        catch (Exception ex)
        {
            SetStatus("Save failed: " + ex.Message, true);
        }
    }

    private void SetPassword()
    {
        if (_current == null || _current.UserId <= 0) return;
        string p = _txtNewPwd.Text;
        if (p.Length < 6) { SetStatus("Password must be at least 6 characters.", true); return; }
        if (p != _txtConfirmPwd.Text) { SetStatus("Passwords do not match.", true); return; }
        try
        {
            AuthRepository.SetPassword(_current.UserId, p, _chkMustChange.Checked);
            _txtNewPwd.Text = _txtConfirmPwd.Text = string.Empty;
            string username = _current.Username;
            RefreshData();
            SetStatus($"Password set for '{username}'.", false);
        }
        catch (Exception ex)
        {
            SetStatus("Set password failed: " + ex.Message, true);
        }
    }

    private void OnAllowSelfSetupChanged()
    {
        if (_updatingSelfSetup || !_chkAllowSelfSetup.Checked) return;
        if (_current == null || _current.UserId <= 0 || _current.IsAdmin || string.IsNullOrEmpty(_current.PasswordHash)) return;
        string username = _current.Username;
        if (MessageBox.Show(this, $"Clear password for '{username}'?\n\nThey will be able to sign in without a password and will be prompted to set a new password on next login.",
                "Reset Password for Self-Setup", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
        {
            _updatingSelfSetup = true; _chkAllowSelfSetup.Checked = false; _updatingSelfSetup = false;
            return;
        }
        try
        {
            if (!AuthRepository.ClearPassword(_current.UserId))
                throw new InvalidOperationException("User not found or is an admin.");
            RefreshData();
            SetStatus($"Password cleared for '{username}'. They will set a new password on next login.", false);
        }
        catch (Exception ex)
        {
            _updatingSelfSetup = true; _chkAllowSelfSetup.Checked = false; _updatingSelfSetup = false;
            SetStatus("Clear password failed: " + ex.Message, true);
        }
    }
}
#endif
