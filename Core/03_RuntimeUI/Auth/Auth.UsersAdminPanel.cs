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
    private static readonly string[] LevelLabels = { "None", "Read-Only (Limited)", "Read-Only (Full)", "Edit (Limited)", "Edit (Full)" };
    private static readonly string[] LangCodes = { "", "en", "id", "ms", "ms-en", "zh" };
    private static readonly string[] LangLabels = { "(Default)", "en", "id", "ms", "ms-en", "zh" };

    private static int ToMatrixIndex(ManagerAccessLevel level) => level switch
    {
        ManagerAccessLevel.EditFull => 4,
        ManagerAccessLevel.Edit => 3,
        ManagerAccessLevel.ReadFull => 2,
        ManagerAccessLevel.ReadOnly => 1,
        _ => 0
    };

    private static ManagerAccessLevel FromMatrixIndex(int index) => index switch
    {
        4 => ManagerAccessLevel.EditFull,
        3 => ManagerAccessLevel.Edit,
        2 => ManagerAccessLevel.ReadFull,
        1 => ManagerAccessLevel.ReadOnly,
        _ => ManagerAccessLevel.None
    };

    private DataGridView _grid = null!;
    private Button _btnNew = null!, _btnRefresh = null!, _btnSave = null!, _btnSetPwd = null!;
    private Label _lblStatus = null!;
    private TextBox _txtUsername = null!, _txtDisplay = null!, _txtEmail = null!, _txtStaffId = null!, _txtErp = null!;
    private TextBox _txtNewPwd = null!, _txtConfirmPwd = null!;
    private ComboBox _cboNotify = null!;
    private CheckBox _chkActive = null!, _chkAdmin = null!, _chkMustChange = null!;
    private readonly Dictionary<string, ComboBox> _matrix = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, CheckBox> _approve = new(StringComparer.OrdinalIgnoreCase);

    private ListBox _lstPcs = null!;
    private Button _btnBindPc = null!, _btnUnlinkPc = null!, _btnAddDeleg = null!, _btnRevokeDeleg = null!;
    private DataGridView _delegGrid = null!;
    private CheckBox _chkAllDeleg = null!;
    private Label _lblAutoFallback = null!;
    private TextBox _txtRole = null!;
    private readonly Dictionary<string, CheckBox> _fallback = new(StringComparer.OrdinalIgnoreCase);
    private ComboBox _cboLang = null!, _cboDefMode = null!, _cboDefLang = null!;
    private DataGridView _botGrid = null!, _upGrid = null!;
    private Button _btnResetBot = null!, _btnUpRefresh = null!, _btnCancelRule = null!, _btnSaveDefaults = null!, _btnApplyDefaults = null!;
    private TextBox _txtDefSchedule = null!, _txtDefCheckin = null!;
    private NumericUpDown _numDefEsc = null!;
    private LinkLabel _lnkTgStaff = null!;
    private List<UpcomingNotifRow> _upcoming = new();

    /// <summary>Raised with the StaffId when the admin clicks "Open in Telegram Staff".</summary>
    public event Action<long>? OpenTelegramStaffRequested;
    private readonly ToolTip _tip = new();
    private List<DeviceBinding> _userPcs = new();
    private List<DeviceBinding> _bindings = new();
    private List<AccessDelegation> _delegations = new();
    private List<UserAccount> _users = new();
    private UserAccount? _current;
    private Label _lblPwdStatus = null!;
    private Button _btnClearPwd = null!, _btnDelete = null!;
    private Dictionary<long, (string ShortName, string Email)> _staffLookup = new();
    private bool _loading;
    private GroupBox _focusGroup = null!;
    private CheckBox _chkFocusHardGate = null!;
    private TreeView _tvFocus = null!;
    private Button _btnClearFocus = null!;
    private bool _updatingFocusTree;
    private Label _lblSigTags = null!, _lblSigFocusMode = null!, _lblSigTelegram = null!;
    private TextBox _txtExtraTags = null!;
    private bool _cachedIsTeamLeader, _cachedTelegramLinked;
    private Dictionary<string, List<string>> _projectCategoryCompanies = new(StringComparer.OrdinalIgnoreCase);

    private Dictionary<long, StaffTelegramLink> _telegramLinks = new();
    private PictureBox _picRef = null!;
    private Label _lblPhotoStatus = null!, _lblTgStatus = null!;
    private Button _btnPhotoRefresh = null!, _btnPhotoView = null!, _btnPhotoApprove = null!, _btnPhotoReject = null!;
    private CancellationTokenSource? _photoCts;

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            try { _photoCts?.Cancel(); } catch { }
            _photoCts?.Dispose();
            _photoCts = null;
            var img = _picRef?.Image;
            if (_picRef != null) _picRef.Image = null;
            img?.Dispose();
        }
        base.Dispose(disposing);
    }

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

        // --- Right: 5 tabs + shared Save bar ---
        var rightHost = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
        rightHost.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        rightHost.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var tabs = new TabControl { Dock = DockStyle.Fill };

        // ===== Tab 1: Role & Access =====
        var tabRole = NewEditorTab("Role & Access", out var scroll, out var editor);

        _txtUsername = MakeText();
        _txtDisplay = MakeText();
        _txtEmail = MakeText();
        _txtStaffId = MakeText();
        _txtStaffId.TextChanged += (s, e) => ApplyStaffDerivedFields();
        _txtErp = MakeText();
        _chkActive = new CheckBox { Text = "Active", AutoSize = true };
        _chkAdmin = new CheckBox { Text = "Admin", AutoSize = true };
        var adminNote = new Label { Text = "Full Edit access to all managers — requires password", AutoSize = true, ForeColor = Slate500 };
        var adminRow = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
        adminRow.Controls.AddRange(new Control[] { _chkAdmin, adminNote });
        _txtRole = new TextBox { Dock = DockStyle.Fill, Multiline = true, Height = 56, MinimumSize = new Size(220, 56), ScrollBars = ScrollBars.Vertical };

        AddRow(editor, "Username", _txtUsername);
        AddRow(editor, "Display Name", _txtDisplay);
        AddRow(editor, "Email", _txtEmail);
        AddRow(editor, "Staff ID (optional)", _txtStaffId);
        AddRow(editor, "ERP Username (on hold until SQL migration)", _txtErp);
        AddRow(editor, "Role Description (AI context)", _txtRole);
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
        _lblPwdStatus = new Label { AutoSize = true, MaximumSize = new Size(460, 0), ForeColor = Slate500 };
        _btnClearPwd = MakeButton("Reset (Temp Password)", false);
        _btnClearPwd.Click += (s, e) => ClearPassword();
        AddRow(pwdTbl, "", _lblPwdStatus);
        AddRow(pwdTbl, "New Password", _txtNewPwd);
        AddRow(pwdTbl, "Confirm Password", _txtConfirmPwd);
        AddRow(pwdTbl, "", _chkMustChange);
        var pwdBtnRow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, FlowDirection = FlowDirection.LeftToRight };
        pwdBtnRow.Controls.Add(_btnSetPwd);
        pwdBtnRow.Controls.Add(_btnClearPwd);
        AddRow(pwdTbl, "", pwdBtnRow);
        pwdGroup.Controls.Add(pwdTbl);
        AddSpan(editor, pwdGroup);

        // Matrix group (None / Read-Only / Edit)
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
            var chkApprove = new CheckBox { Text = "Approve", AutoSize = true, Enabled = false, Anchor = AnchorStyles.Left };
            cbo.SelectedIndexChanged += (s, e) =>
            {
                bool none = FromMatrixIndex(cbo.SelectedIndex) == ManagerAccessLevel.None;
                chkApprove.Enabled = !none;
                if (none) chkApprove.Checked = false;
            };
            _approve[key] = chkApprove;
            var matrixRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
            matrixRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            matrixRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            matrixRow.Controls.Add(cbo, 0, 0);
            matrixRow.Controls.Add(chkApprove, 1, 0);
            AddRow(matrixTbl, char.ToUpperInvariant(key[0]) + key[1..], matrixRow);
        }
        matrixGroup.Controls.Add(matrixTbl);
        AddSpan(editor, matrixGroup);

        // Fallback managers (checkboxes)
        var fbGroup = MakeGroup("Fallback Managers");
        var fbFlow = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, MaximumSize = new Size(460, 0) };
        var fbHint = new Label
        {
            Text = "Checked managers are covered automatically when their primary holders are on leave.",
            AutoSize = true, MaximumSize = new Size(440, 0), ForeColor = Slate500, Margin = new Padding(0, 0, 0, 4)
        };
        var fbTbl = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        foreach (string key in ManagerKeys.All)
        {
            var chk = new CheckBox { Text = ManagerKeys.DisplayName(key), AutoSize = true, Margin = new Padding(0, 0, 12, 2) };
            _fallback[key] = chk;
            fbFlow.Controls.Add(chk);
        }
        fbTbl.Controls.Add(fbHint);
        fbTbl.Controls.Add(fbFlow);
        fbGroup.Controls.Add(fbTbl);
        AddSpan(editor, fbGroup);
        tabs.TabPages.Add(tabRole);

        // ===== Tab 2: Focus & Delegations =====
        var tabFocus = NewEditorTab("Focus & Delegations", out _, out var focusEditor);
        var sigGroup = MakeGroup("Effective Signature");
        var sigTbl = NewInnerTable();
        _lblSigTags = new Label { AutoSize = true, MaximumSize = new Size(440, 0), ForeColor = Slate500 };
        _lblSigFocusMode = new Label { AutoSize = true, ForeColor = Slate500 };
        _lblSigTelegram = new Label { AutoSize = true, ForeColor = Slate500 };
        _txtExtraTags = new TextBox { Dock = DockStyle.Fill };
        AddRow(sigTbl, "Tags", _lblSigTags);
        AddRow(sigTbl, "Focus mode", _lblSigFocusMode);
        AddRow(sigTbl, "Telegram", _lblSigTelegram);
        AddRow(sigTbl, "Extra tags (csv)", _txtExtraTags);
        sigGroup.Controls.Add(sigTbl);
        AddSpan(focusEditor, sigGroup);
        _txtExtraTags.TextChanged += (s, e) => RefreshSignaturePreview();
        _chkAdmin.CheckedChanged += (s, e) => RefreshSignaturePreview();
        _matrix[ManagerKeys.Schedule].SelectedIndexChanged += (s, e) => RefreshSignaturePreview();

        _focusGroup = MakeGroup("Project Manager Focus");
        var focusTbl = NewInnerTable();
        var focusHint = new Label
        {
            Text = "Leave unchecked for All Projects. Checked items auto-filter Project Manager on open & Reset to Default.",
            AutoSize = true, MaximumSize = new Size(440, 0), ForeColor = Slate500, Margin = new Padding(0, 0, 0, 4)
        };
        AddSpan(focusTbl, focusHint);
        _tvFocus = new TreeView
        {
            CheckBoxes = true, Height = 165, Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle,
            ShowLines = true, ShowPlusMinus = true, ShowRootLines = true
        };
        _tvFocus.AfterCheck += OnFocusAfterCheck;
        _tvFocus.AfterCheck += (s, e) => RefreshSignaturePreview();
        AddSpan(focusTbl, _tvFocus);
        _chkFocusHardGate = new CheckBox
        {
            Text = "Soft gate (allow viewing all projects)", AutoSize = true, Margin = new Padding(0, 4, 0, 4)
        };
        AddSpan(focusTbl, _chkFocusHardGate);
        _chkFocusHardGate.CheckedChanged += (s, e) => RefreshSignaturePreview();
        _btnClearFocus = MakeButton("Clear All (All Projects)", false);
        _btnClearFocus.Click += (s, e) =>
        {
            _updatingFocusTree = true;
            try { foreach (TreeNode n in _tvFocus.Nodes) { n.Checked = false; foreach (TreeNode c in n.Nodes) c.Checked = false; } }
            finally { _updatingFocusTree = false; }
            RefreshSignaturePreview();
        };
        AddSpan(focusTbl, _btnClearFocus);
        _focusGroup.Controls.Add(focusTbl);
        AddSpan(focusEditor, _focusGroup);
        _chkAdmin.CheckedChanged += (s, e) => UpdateProjectFocusEnabled();
        _matrix[ManagerKeys.Project].SelectedIndexChanged += (s, e) => UpdateProjectFocusEnabled();

        var delGroup = MakeGroup("Leave Delegations");
        var delTbl = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        _chkAllDeleg = new CheckBox { Text = "Show all delegations", AutoSize = true };
        _chkAllDeleg.CheckedChanged += (s, e) => RenderDelegations();
        _delegGrid = NewGrid(150);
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
        AddSpan(focusEditor, delGroup);
        tabs.TabPages.Add(tabFocus);

        // ===== Tab 3: Notifications =====
        var tabNotif = NewEditorTab("Notifications", out _, out var notifEditor);
        _cboNotify = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        _cboNotify.Items.AddRange(NotifyModes);
        _cboLang = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        _cboLang.Items.AddRange(LangLabels);
        AddRow(notifEditor, "Email Notification Mode", _cboNotify);
        AddRow(notifEditor, "Preferred Language", _cboLang);

        var botGroup = MakeGroup("Telegram Bot Notification Preferences");
        var botTbl = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        _botGrid = NewGrid(170);
        _botGrid.ReadOnly = false;
        _botGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Category", HeaderText = "Category", ReadOnly = true });
        _botGrid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Enabled", HeaderText = "Enabled" });
        _botGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Time", HeaderText = "Custom Time (HH:mm)" });
        _botGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Delay", HeaderText = "Delay (min)" });
        _btnResetBot = MakeButton("Reset to Defaults", false);
        _btnResetBot.Click += (s, e) => ResetBotPrefs();
        var botHint = new Label
        {
            Text = "Saved together with the user (Save User & Permissions). Requires a linked Staff ID.",
            AutoSize = true, MaximumSize = new Size(440, 0), ForeColor = Slate500, Margin = new Padding(0, 4, 0, 0)
        };
        botTbl.Controls.Add(_botGrid);
        botTbl.Controls.Add(_btnResetBot);
        botTbl.Controls.Add(botHint);
        botGroup.Controls.Add(botTbl);
        AddSpan(notifEditor, botGroup);

        var upGroup = MakeGroup("Upcoming Notifications & Rules");
        var upTbl = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        _upGrid = NewGrid(150);
        foreach (string h in new[] { "Source", "Category", "Title", "Priority", "When" })
            _upGrid.Columns.Add(h, h);
        _btnUpRefresh = MakeButton("Refresh", false);
        _btnCancelRule = MakeButton("Cancel Selected Rule", false);
        _btnUpRefresh.Click += (s, e) => RenderUpcoming();
        _btnCancelRule.Click += (s, e) => CancelSelectedRule();
        var upBar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true };
        upBar.Controls.AddRange(new Control[] { _btnUpRefresh, _btnCancelRule });
        upTbl.Controls.Add(upBar);
        upTbl.Controls.Add(_upGrid);
        upGroup.Controls.Add(upTbl);
        AddSpan(notifEditor, upGroup);
        tabs.TabPages.Add(tabNotif);

        // ===== Tab 4: PC & Login =====
        var tabPc = NewEditorTab("PC & Login", out _, out var pcEditor);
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
        AddSpan(pcEditor, pcGroup);

        var tgGroup = MakeGroup("Telegram");
        var tgRow = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = false };
        _lblTgStatus = new Label { AutoSize = true, Margin = new Padding(0, 3, 12, 0) };
        _lnkTgStaff = new LinkLabel { Text = "Open in Telegram Staff", AutoSize = true, Margin = new Padding(0, 3, 0, 0) };
        _lnkTgStaff.LinkClicked += (s, e) =>
        {
            if (_current is { StaffId: > 0 } c) OpenTelegramStaffRequested?.Invoke(c.StaffId!.Value);
        };
        tgRow.Controls.AddRange(new Control[] { _lblTgStatus, _lnkTgStaff });
        tgGroup.Controls.Add(tgRow);
        AddSpan(pcEditor, tgGroup);

        var photoGroup = MakeGroup("Reference Profile Picture");
        var photoRow = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
        _picRef = new PictureBox
        {
            Size = new Size(96, 96), SizeMode = PictureBoxSizeMode.Zoom, BorderStyle = BorderStyle.FixedSingle,
            BackColor = Slate200, Margin = new Padding(0, 0, 10, 0)
        };
        _lblPhotoStatus = new Label { AutoSize = true, MaximumSize = new Size(360, 0), ForeColor = Slate500, Margin = new Padding(0, 0, 0, 6) };
        _btnPhotoRefresh = MakeButton("Refresh", false);
        _btnPhotoView = MakeButton("View Full", false);
        _btnPhotoApprove = MakeButton("Approve", true);
        _btnPhotoReject = MakeButton("Reject", false);
        _btnPhotoRefresh.Click += (s, e) => { _ = LoadReferencePhotoAsync(); RenderPhotoState(); };
        _btnPhotoView.Click += async (s, e) => await ViewFullPhotoAsync();
        _btnPhotoApprove.Click += (s, e) => ApprovePhoto();
        _btnPhotoReject.Click += (s, e) => RejectPhoto();
        var photoBtns = new FlowLayoutPanel { AutoSize = true, WrapContents = true, MaximumSize = new Size(360, 0), Margin = new Padding(0) };
        photoBtns.Controls.AddRange(new Control[] { _btnPhotoRefresh, _btnPhotoView, _btnPhotoApprove, _btnPhotoReject });
        var photoRight = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Margin = new Padding(0) };
        photoRight.Controls.AddRange(new Control[] { _lblPhotoStatus, photoBtns });
        photoRow.Controls.AddRange(new Control[] { _picRef, photoRight });
        photoGroup.Controls.Add(photoRow);
        AddSpan(pcEditor, photoGroup);
        tabs.TabPages.Add(tabPc);

        // ===== Tab 5: Defaults (All Users) =====
        var tabDef = NewEditorTab("Defaults (All Users)", out _, out var defEditor);
        _cboDefMode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        _cboDefMode.Items.AddRange(NotifyModes);
        _cboDefLang = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
        _cboDefLang.Items.AddRange(LangLabels);
        _txtDefSchedule = MakeText();
        _txtDefCheckin = MakeText();
        _numDefEsc = new NumericUpDown { Minimum = 0, Maximum = 1440, Dock = DockStyle.Fill };
        AddRow(defEditor, "Default Email Notification Mode", _cboDefMode);
        AddRow(defEditor, "Default Language", _cboDefLang);
        AddRow(defEditor, "Schedule Push Time (HH:mm)", _txtDefSchedule);
        AddRow(defEditor, "Check-in Reminder Time (HH:mm)", _txtDefCheckin);
        AddRow(defEditor, "Escalation Delay (min)", _numDefEsc);
        _btnSaveDefaults = MakeButton("Save Defaults", true);
        _btnApplyDefaults = MakeButton("Apply to All Active Users", false);
        _btnSaveDefaults.Click += (s, e) => SaveDefaults();
        _btnApplyDefaults.Click += (s, e) => ApplyDefaultsToAll();
        var defBar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true };
        defBar.Controls.AddRange(new Control[] { _btnSaveDefaults, _btnApplyDefaults });
        AddSpan(defEditor, defBar);
        var defNote = new Label
        {
            Text = "Defaults apply to new users. 'Apply to All Active Users' overwrites every active user's email notification mode.",
            AutoSize = true, MaximumSize = new Size(460, 0), ForeColor = Slate500
        };
        AddSpan(defEditor, defNote);
        tabs.TabPages.Add(tabDef);

        _btnSave = MakeButton("Save User & Permissions", true);
        _btnSave.Click += (s, e) => SaveUser();
        _btnSave.Margin = new Padding(6, 6, 0, 0);

        rightHost.Controls.Add(tabs, 0, 0);
        _btnDelete = MakeButton("Delete User", false);
        _btnDelete.ForeColor = Color.FromArgb(185, 28, 28);
        _btnDelete.Margin = new Padding(6, 6, 0, 0);
        _btnDelete.Click += (s, e) => DeleteUser();
        var saveRow = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false, FlowDirection = FlowDirection.LeftToRight };
        saveRow.Controls.Add(_btnSave);
        saveRow.Controls.Add(_btnDelete);
        rightHost.Controls.Add(saveRow, 0, 1);
        split.Panel2.Padding = new Padding(6, 0, 0, 0);
        split.Panel2.Controls.Add(rightHost);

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

    private TabPage NewEditorTab(string title, out Panel scroll, out TableLayoutPanel editor)
    {
        var page = new TabPage(title) { BackColor = Slate50 };
        scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Slate50 };
        editor = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            Padding = new Padding(6, 0, 6, 6)
        };
        editor.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        editor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        scroll.Controls.Add(editor);
        page.Controls.Add(scroll);
        return page;
    }

    private DataGridView NewGrid(int height)
    {
        var g = new DataGridView
        {
            Dock = DockStyle.Fill,
            Height = height,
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
        g.ColumnHeadersDefaultCellStyle.BackColor = Slate800;
        g.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        g.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        return g;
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

    // =========================================================================
    // PROJECT MANAGER FOCUS
    // =========================================================================
    private static readonly string[] FocusCategories = { "iJob", "MWO", "PVT", "Other" };
    private static readonly (string Key, string Text)[] FocusInternalGroups =
    {
        ("Vehicle", "Vehicle"), ("Office", "Office / Admin / IT"), ("Other", "Other")
    };

    private void UpdateProjectFocusEnabled()
    {
        if (_focusGroup == null || _chkAdmin == null) return;
        _focusGroup.Enabled = _current != null && (_chkAdmin.Checked || _matrix[ManagerKeys.Project].SelectedIndex > 0);
    }

    private void OnFocusAfterCheck(object? sender, TreeViewEventArgs e)
    {
        if (_updatingFocusTree) return;
        _updatingFocusTree = true;
        try
        {
            var node = e.Node!;
            if (node.Parent == null)
            {
                foreach (TreeNode c in node.Nodes) c.Checked = node.Checked;
            }
            else
            {
                var parent = node.Parent;
                if (!node.Checked) parent.Checked = false;
                else if (parent.Nodes.Count > 0 && parent.Nodes.Cast<TreeNode>().All(c => c.Checked)) parent.Checked = true;
            }
        }
        finally { _updatingFocusTree = false; }
    }

    private void RebuildProjectFocusTree(ProjectFocusConfig? saved)
    {
        _updatingFocusTree = true;
        _tvFocus.BeginUpdate();
        try
        {
            _chkFocusHardGate.Checked = _current?.PermissionTags?.Any(t =>
                string.Equals(t?.Trim(), PermissionTagNames.SoftProjectFocus, StringComparison.OrdinalIgnoreCase)) == true;
            _tvFocus.Nodes.Clear();
            var general = saved?.General ?? new List<string>();
            foreach (string cat in FocusCategories)
            {
                var companies = new List<string>();
                if (_projectCategoryCompanies.TryGetValue(cat, out var assigned)) companies.AddRange(assigned);
                foreach (string entry in general)
                {
                    string t = entry?.Trim() ?? string.Empty;
                    int i = t.IndexOf(':');
                    if (i <= 0 || !t[..i].Equals(cat, StringComparison.OrdinalIgnoreCase)) continue;
                    string comp = t[(i + 1)..].Trim();
                    if (comp.Length > 0 && comp != "*" && !companies.Contains(comp, StringComparer.OrdinalIgnoreCase)) companies.Add(comp);
                }
                companies = companies.Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(c => c, StringComparer.OrdinalIgnoreCase).ToList();

                var parent = new TreeNode($"{cat} (All)") { Tag = $"G:{cat}:*" };
                bool allChecked = general.Any(g => string.Equals(g?.Trim(), $"{cat}:*", StringComparison.OrdinalIgnoreCase));
                bool anyChild = false;
                foreach (string comp in companies)
                {
                    bool on = allChecked || general.Any(g => string.Equals(g?.Trim(), $"{cat}:{comp}", StringComparison.OrdinalIgnoreCase));
                    parent.Nodes.Add(new TreeNode(comp) { Tag = $"G:{cat}:{comp}", Checked = on });
                    anyChild |= on;
                }
                parent.Checked = allChecked;
                _tvFocus.Nodes.Add(parent);
                if (anyChild) parent.Expand();
            }

            var inner = saved?.Internal ?? new List<string>();
            var iParent = new TreeNode("Internal Projects (All)") { Tag = "I:*" };
            bool iAll = inner.Any(x => x?.Trim() == "*")
                || FocusInternalGroups.All(g => inner.Any(x => string.Equals(x?.Trim(), g.Key, StringComparison.OrdinalIgnoreCase)));
            bool iAny = false;
            foreach (var (key, text) in FocusInternalGroups)
            {
                bool on = iAll || inner.Any(x => string.Equals(x?.Trim(), key, StringComparison.OrdinalIgnoreCase));
                iParent.Nodes.Add(new TreeNode(text) { Tag = $"I:{key}", Checked = on });
                iAny |= on;
            }
            iParent.Checked = iAll;
            _tvFocus.Nodes.Add(iParent);
            if (iAny) iParent.Expand();
        }
        finally
        {
            _tvFocus.EndUpdate();
            _updatingFocusTree = false;
        }
    }

    private string[] BuildPermissionTags()
    {
        var tags = ParseExtraTags();
        if (_chkFocusHardGate.Checked) tags.Add(PermissionTagNames.SoftProjectFocus);
        return tags.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }

    private List<string> ParseExtraTags() =>
        (_txtExtraTags?.Text ?? string.Empty).Split(',')
            .Select(t => t.Trim().ToLowerInvariant())
            .Where(t => t.Length > 0 && t != PermissionTagNames.SoftProjectFocus)
            .Distinct().ToList();

    private void RefreshSignaturePreview()
    {
        if (_loading || _lblSigTags == null || _txtExtraTags == null || _chkAdmin == null || _chkFocusHardGate == null || _tvFocus == null) return;
        if (_current == null)
        {
            _lblSigTags.Text = _lblSigFocusMode.Text = _lblSigTelegram.Text = "—";
            return;
        }
        var tags = new List<string> { PermissionTagNames.OfficeUser };
        if (_chkAdmin.Checked || (_matrix.TryGetValue(ManagerKeys.Schedule, out var sch) && FromMatrixIndex(sch.SelectedIndex) >= ManagerAccessLevel.Edit))
            tags.Add(PermissionTagNames.ScheduleEditor);
        if (_cachedIsTeamLeader) tags.Add(PermissionTagNames.TeamLeader);
        if (_chkFocusHardGate.Checked) tags.Add(PermissionTagNames.SoftProjectFocus);
        tags.AddRange(ParseExtraTags());
        _lblSigTags.Text = string.Join(", ", tags.Distinct(StringComparer.OrdinalIgnoreCase));

        var cfg = ProjectFocusConfig.ParseJson(ReadProjectFocusFromTree());
        _lblSigFocusMode.Text = cfg == null || cfg.IsEmpty ? "ALL (no focus)"
            : _chkAdmin.Checked || _chkFocusHardGate.Checked ? "SOFT (default filter)" : "HARD (enforced)";
        _lblSigTelegram.Text = _current.UserId <= 0 ? "Unknown (new user)" : _cachedTelegramLinked ? "Linked" : "Not linked";
    }

    private string? ReadProjectFocusFromTree()
    {
        var cfg = new ProjectFocusConfig();
        foreach (TreeNode parent in _tvFocus.Nodes)
        {
            string tag = parent.Tag as string ?? string.Empty;
            if (tag.StartsWith("G:", StringComparison.Ordinal))
            {
                string cat = tag.Split(':')[1];
                if (parent.Checked) cfg.General.Add($"{cat}:*");
                else
                    foreach (TreeNode c in parent.Nodes)
                        if (c.Checked && c.Tag is string ct) cfg.General.Add(ct[2..]);
            }
            else if (tag.StartsWith("I:", StringComparison.Ordinal))
            {
                if (parent.Checked || (parent.Nodes.Count > 0 && parent.Nodes.Cast<TreeNode>().All(c => c.Checked))) cfg.Internal.Add("*");
                else
                    foreach (TreeNode c in parent.Nodes)
                        if (c.Checked && c.Tag is string ct) cfg.Internal.Add(ct[2..]);
            }
        }
        cfg.HardGate = !_chkFocusHardGate.Checked && !cfg.IsEmpty;
        return ProjectFocusConfig.ToJson(cfg);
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
            try { _telegramLinks = AuthRepository.GetAllTelegramLinks(); }
            catch { _telegramLinks = new(); }
            try { _projectCategoryCompanies = AuthRepository.GetAssignedProjectCategoryCompanies(); }
            catch { _projectCategoryCompanies = new(StringComparer.OrdinalIgnoreCase); }
            LoadDefaults();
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
            foreach (string h in new[] { "Username", "Display Name", "Bound PC", "Email", "Staff ID", "ERP User", "Admin", "Active", "Password Set?", "Telegram", "Last Login" })
                _grid.Columns.Add(h, h);
            foreach (var u in _users)
            {
                string pcs = string.Join(", ", _bindings.Where(b => b.DefaultUserId == u.UserId).Select(b => b.MachineName));
                int i = _grid.Rows.Add(u.Username, u.DisplayName, pcs, u.Email ?? "", u.StaffId?.ToString() ?? "", u.ErpUsername ?? "",
                    u.IsAdmin ? "Yes" : "", u.IsActive ? "Yes" : "No", string.IsNullOrEmpty(u.PasswordHash) ? "No" : "Yes",
                    TelegramStatusText(u), u.LastLoginAt?.ToString("yyyy-MM-dd HH:mm") ?? "");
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
        foreach (Control c in new Control[] { _txtUsername, _txtDisplay, _txtEmail, _cboNotify, _cboLang, _txtStaffId, _txtErp,
                     _txtRole, _chkActive, _chkAdmin, _btnSave })
            c.Enabled = has;
        foreach (var cbo in _matrix.Values) cbo.Enabled = has;
        foreach (var chk in _fallback.Values) chk.Enabled = has;
        bool saved = has && u!.UserId > 0;
        _btnSetPwd.Enabled = saved;
        _txtNewPwd.Enabled = _txtConfirmPwd.Enabled = _chkMustChange.Enabled = saved;
        _txtNewPwd.Text = _txtConfirmPwd.Text = string.Empty;
        _chkMustChange.Checked = false;

        _btnDelete.Enabled = saved && _current!.UserId != AuthContext.CurrentSession?.UserId;
        bool hasPwd = u != null && !string.IsNullOrEmpty(u.PasswordHash);
        _btnClearPwd.Enabled = saved && !u!.IsAdmin;
        if (u == null) { _lblPwdStatus.Text = string.Empty; }
        else if (u.UserId <= 0)
        {
            _lblPwdStatus.Text = "New user — set a password or issue a temp password after saving.";
            _lblPwdStatus.ForeColor = Slate500;
        }
        else if (u.IsAdmin && !hasPwd)
        {
            _lblPwdStatus.Text = "Status: No password set (admin accounts require a password).";
            _lblPwdStatus.ForeColor = Red600;
        }
        else if (!hasPwd)
        {
            _lblPwdStatus.Text = "Status: No password set — login disabled until a password or temp password is issued.";
            _lblPwdStatus.ForeColor = Color.FromArgb(180, 83, 9);
        }
        else if (u.PasswordExpiresAt.HasValue)
        {
            _lblPwdStatus.Text = $"Status: Temporary password set (expires {u.PasswordExpiresAt.Value.ToLocalTime():yyyy-MM-dd HH:mm}).";
            _lblPwdStatus.ForeColor = Color.FromArgb(180, 83, 9);
        }
        else
        {
            _lblPwdStatus.Text = "Status: Password is set.";
            _lblPwdStatus.ForeColor = Slate500;
        }
        _tip.SetToolTip(_btnClearPwd, u == null ? "" :
            u.IsAdmin ? "Admin accounts always require a password." :
            u.UserId <= 0 ? "Save the user first, then issue a temporary password." :
            "Issues a one-time temporary password valid for 24 hours. The previous password stops working immediately.");

        _txtUsername.Text = u?.Username ?? string.Empty;
        _txtDisplay.Text = u?.DisplayName ?? string.Empty;
        _txtEmail.Text = u?.Email ?? string.Empty;
        int mi = Array.IndexOf(NotifyModes, u?.EmailNotifyMode ?? "daily_digest");
        _cboNotify.SelectedIndex = mi >= 0 ? mi : 1;
        int li = Array.IndexOf(LangCodes, u?.PreferredLanguage ?? "");
        _cboLang.SelectedIndex = li >= 0 ? li : 0;
        _txtRole.Text = saved ? UserSettingsHelper.LoadRoleDescription(u!.Username) : string.Empty;
        _txtStaffId.Text = u?.StaffId?.ToString() ?? string.Empty;
        _txtErp.Text = u?.ErpUsername ?? string.Empty;
        _chkActive.Checked = u?.IsActive ?? true;
        _chkAdmin.Checked = u?.IsAdmin ?? false;

        foreach (var cbo in _matrix.Values) cbo.SelectedIndex = 0;
        foreach (var chk in _approve.Values) chk.Checked = false;
        foreach (var chk in _fallback.Values) chk.Checked = false;
        if (saved)
        {
            try
            {
                var perms = AuthRepository.GetUserPermissions(u!.UserId);
                var approves = AuthRepository.GetUserApprovePermissions(u.UserId);
                var fallbacks = ManagerKeys.ParseFallbackCsv(u.FallbackManagers).ToHashSet(StringComparer.OrdinalIgnoreCase);
                foreach (string key in ManagerKeys.All)
                {
                    perms.TryGetValue(key, out var level);
                    _matrix[key].SelectedIndex = ToMatrixIndex(level);
                    _approve[key].Checked = _approve[key].Enabled && approves.TryGetValue(key, out var ap) && ap;
                    _fallback[key].Checked = fallbacks.Contains(key);
                }
            }
            catch (Exception ex) { SetStatus("Permissions load failed: " + ex.Message, true); }
        }
        RebuildProjectFocusTree(u == null ? null : ProjectFocusConfig.ParseJson(u.ProjectFocusJson));
        _cachedIsTeamLeader = saved && AuthRepository.IsStaffTeamLeader(u!.StaffId);
        _cachedTelegramLinked = saved && AuthRepository.IsTelegramLinked(u!.UserId, u.StaffId);
        _txtExtraTags.Text = string.Join(", ", (u?.PermissionTags ?? Array.Empty<string>())
            .Select(t => (t ?? string.Empty).Trim().ToLowerInvariant())
            .Where(t => t.Length > 0 && t != PermissionTagNames.SoftProjectFocus).Distinct());
        _txtExtraTags.Enabled = has;
        RefreshSignaturePreview();
        UpdateProjectFocusEnabled();
        RenderPcs();
        RenderDelegations();
        ApplyStaffDerivedFields();
        RenderTelegram();
        RenderPhotoState();
        RenderNotifications();
        _ = LoadReferencePhotoAsync();
    }

    // =========================================================================
    // TELEGRAM ENROLLMENT & REFERENCE PHOTO
    // =========================================================================
    private StaffTelegramLink? CurrentLink =>
        _current is { UserId: > 0, StaffId: > 0 } c && _telegramLinks.TryGetValue(c.StaffId!.Value, out var l) ? l : null;

    private bool CanEnroll => _current is { UserId: > 0, StaffId: > 0 };

    private string TelegramStatusText(UserAccount u)
    {
        if (u.StaffId is not > 0) return "—";
        if (!_telegramLinks.TryGetValue(u.StaffId.Value, out var link)) return "Not Linked";
        if (link.ProfilePhotoStatus == "PendingApproval") return "Photo Pending";
        if (link.IsLinked) return "Linked";
        return link.HasActiveLinkCode ? "Code Ready" : "Not Linked";
    }

    private static string NormalizeProfilePath(string key) =>
        key.StartsWith("StaffProfiles/", StringComparison.OrdinalIgnoreCase) ? key : "StaffProfiles/" + key;

    private void RenderTelegram()
    {
        var link = CurrentLink;
        bool ok = CanEnroll;
        _lblTgStatus.Text = !ok ? "Telegram: link a Staff ID and save the user first."
            : link is { IsLinked: true } ? $"Telegram: Linked (ID {link.TelegramUserId})"
            : link?.HasActiveLinkCode == true ? "Telegram: Code ready (not yet linked)"
            : "Telegram: Not linked";
        _lblTgStatus.ForeColor = link is { IsLinked: true } ? Emerald600 : Slate500;
        _lnkTgStaff.Enabled = ok;
    }

    private void RenderPhotoState()
    {
        var link = CurrentLink;
        bool ok = CanEnroll;
        if (!ok)
        {
            _lblPhotoStatus.Text = "Link a Staff ID and save the user first.";
            _lblPhotoStatus.ForeColor = Slate500;
        }
        else
        {
            string st = link?.ProfilePhotoStatus ?? "Unset";
            string label = st == "PendingApproval" ? "Pending Approval" : st;
            string upd = link?.ProfilePhotoUpdatedAt is { } t ? t.ToLocalTime().ToString("yyyy-MM-dd HH:mm") : "—";
            _lblPhotoStatus.Text = $"{label}\nUpdated: {upd}";
            _lblPhotoStatus.ForeColor = st == "PendingApproval" ? Color.FromArgb(217, 119, 6) : st == "Active" ? Emerald600 : Slate500;
        }
        bool has = ok && link?.HasReferencePhoto == true;
        _btnPhotoRefresh.Enabled = ok;
        _btnPhotoView.Enabled = has;
        _btnPhotoApprove.Enabled = has && link!.ProfilePhotoStatus != "Active";
        _btnPhotoReject.Enabled = has;
    }

    private void SetPhotoImage(Image? img)
    {
        var old = _picRef.Image;
        _picRef.Image = img;
        old?.Dispose();
    }

    private async Task LoadReferencePhotoAsync()
    {
        try { _photoCts?.Cancel(); } catch { }
        _photoCts?.Dispose();
        var cts = _photoCts = new CancellationTokenSource();
        SetPhotoImage(null);
        var link = CurrentLink;
        if (link is not { HasReferencePhoto: true }) return;
        int userId = _current!.UserId;
        try
        {
            byte[] bytes = await SKSB_App.Core.Integration.Files.FileTreeClient.DownloadBytesAsync(
                NormalizeProfilePath(link.ReferencePhotoKey), cts.Token);
            if (cts.IsCancellationRequested || IsDisposed || _current?.UserId != userId) return;
            using var ms = new MemoryStream(bytes);
            using var src = Image.FromStream(ms);
            SetPhotoImage(new Bitmap(src));
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            if (!cts.IsCancellationRequested && !IsDisposed) SetStatus("Photo load failed: " + ex.Message, true);
        }
    }

    private async Task ViewFullPhotoAsync()
    {
        var link = CurrentLink;
        if (link is not { HasReferencePhoto: true }) return;
        try
        {
            string path = await SKSB_App.Core.Integration.Files.FileTreeClient.DownloadToTempReadOnlyAsync(
                NormalizeProfilePath(link.ReferencePhotoKey));
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex) { SetStatus("View failed: " + ex.Message, true); }
    }

    private void ReloadLinksAndRender()
    {
        _telegramLinks = AuthRepository.GetAllTelegramLinks();
        RenderTelegram();
        RenderPhotoState();
        if (_current != null)
            foreach (DataGridViewRow r in _grid.Rows)
                if (r.Tag is UserAccount ru && ru.UserId == _current.UserId && _grid.Columns.Contains("Telegram"))
                { r.Cells["Telegram"].Value = TelegramStatusText(ru); break; }
    }

    private void ApprovePhoto()
    {
        if (_current is not { StaffId: > 0 } c) return;
        try { AuthRepository.ApproveProfilePhoto(c.StaffId!.Value); ReloadLinksAndRender(); SetStatus("Profile picture approved.", false); }
        catch (Exception ex) { SetStatus("Approve failed: " + ex.Message, true); }
    }

    private void RejectPhoto()
    {
        if (_current is not { StaffId: > 0 } c) return;
        if (MessageBox.Show(this, "Reject and reset this profile picture to Unset?\n\nThe worker must re-upload via /profile.",
                "Reject Photo", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        try
        {
            AuthRepository.RejectProfilePhoto(c.StaffId!.Value);
            ReloadLinksAndRender();
            _ = LoadReferencePhotoAsync();
            SetStatus("Profile picture rejected.", false);
        }
        catch (Exception ex) { SetStatus("Reject failed: " + ex.Message, true); }
    }

    /// <summary>When a Staff ID is present, Display Name (Staff Short Name) and Email (All Staffs) are derived and read-only.</summary>
    private void ApplyStaffDerivedFields()
    {
        if (_current == null) return;
        if (long.TryParse(_txtStaffId.Text.Trim(), out long sid) && sid > 0)
        {
            _txtDisplay.ReadOnly = true;
            _txtEmail.ReadOnly = true;
            _txtDisplay.BackColor = _txtEmail.BackColor = Slate50;
            _tip.SetToolTip(_txtDisplay, "Derived from Staff Short Name");
            _tip.SetToolTip(_txtEmail, "Derived from All Staffs in Staff Manager");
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
            string level = (d.GrantedLevel.Equals("edit", StringComparison.OrdinalIgnoreCase) ? "Edit" : "Read-Only")
                + (d.CanApprove ? " + Approve" : string.Empty);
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
        cboLvl.Items.AddRange(new object[] { "Read-Only (Limited)", "Read-Only (Full)", "Edit (Limited)", "Edit (Full)" });
        cboLvl.SelectedIndex = 2;
        var dtStart = new DateTimePicker { Format = DateTimePickerFormat.Short, Value = DateTime.Today, Dock = DockStyle.Fill };
        var dtEnd = new DateTimePicker { Format = DateTimePickerFormat.Short, Value = DateTime.Today.AddDays(7), Dock = DockStyle.Fill };
        var txtReason = new TextBox { Dock = DockStyle.Fill };
        var chkCanApprove = new CheckBox { Text = "Can approve", AutoSize = true };
        AddRow(table, "From User", cboFrom);
        AddRow(table, "Covering User", cboTo);
        AddRow(table, "Manager", cboMgr);
        AddRow(table, "Level", cboLvl);
        AddRow(table, "Start Date", dtStart);
        AddRow(table, "End Date", dtEnd);
        AddRow(table, "Reason", txtReason);
        AddRow(table, "Approval", chkCanApprove);
        if (!ConfirmDialog(dlg, table)) return;

        if (cboFrom.SelectedIndex == cboTo.SelectedIndex) { SetStatus("From and Covering user must differ.", true); return; }
        if (dtEnd.Value.Date < dtStart.Value.Date) { SetStatus("End date is before start date.", true); return; }
        try
        {
            string? key = cboMgr.SelectedIndex == 0 ? null : ManagerKeys.All[cboMgr.SelectedIndex - 1];
            AuthRepository.CreateDelegation(active[cboFrom.SelectedIndex].UserId, active[cboTo.SelectedIndex].UserId, key,
                FromMatrixIndex(cboLvl.SelectedIndex + 1),
                dtStart.Value, dtEnd.Value, txtReason.Text.Trim(), AuthContext.ResolvedUsername, chkCanApprove.Checked);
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
            var approvePerms = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            var fallbackKeys = new List<string>();
            foreach (string key in ManagerKeys.All)
            {
                perms[key] = FromMatrixIndex(_matrix[key].SelectedIndex);
                approvePerms[key] = perms[key] != ManagerAccessLevel.None && _approve[key].Checked;
                if (_fallback[key].Checked) fallbackKeys.Add(key);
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
                MustChangePassword = _current.MustChangePassword,
                ProjectFocusJson = ReadProjectFocusFromTree(),
                PermissionTags = BuildPermissionTags()
            };
            int id = AuthRepository.UpsertUser(u);
            AuthRepository.SetUserPermissions(id, perms, AuthContext.ResolvedUsername, approvePerms);
            string? warn = null;
            try
            {
                UserSettingsHelper.SaveUserPreferences(id, u.EmailNotifyMode, LangCodes[Math.Max(0, _cboLang.SelectedIndex)]);
                UserSettingsHelper.SaveRoleDescription(username, _txtRole.Text);
                if (staffId is > 0) UserSettingsHelper.SaveBotNotificationPrefs(staffId.Value, ReadBotPrefs());
            }
            catch (Exception ex) { warn = ex.Message; }

            _current = new UserAccount { UserId = id };
            RefreshData();
            foreach (DataGridViewRow r in _grid.Rows)
                if (r.Tag is UserAccount ru && ru.UserId == id) { r.Selected = true; break; }
            if (warn != null) SetStatus($"Saved '{username}', but settings failed: {warn}", true);
            else SetStatus($"Saved '{username}'.", false);
        }
        catch (Exception ex)
        {
            SetStatus("Save failed: " + ex.Message, true);
        }
    }

    // =========================================================================
    // NOTIFICATIONS TAB
    // =========================================================================
    private void RenderNotifications()
    {
        _botGrid.Rows.Clear();
        long? sid = _current is { UserId: > 0, StaffId: > 0 } c ? c.StaffId : null;
        _botGrid.Enabled = _btnResetBot.Enabled = sid.HasValue;
        if (sid.HasValue)
            foreach (var r in UserSettingsHelper.LoadBotNotificationPrefs(sid.Value))
                _botGrid.Rows.Add(r.Category, r.Enabled, r.CustomTime, r.DelayMinutes?.ToString() ?? "");
        RenderUpcoming();
    }

    private List<BotNotifPrefRow> ReadBotPrefs()
    {
        _botGrid.EndEdit();
        var list = new List<BotNotifPrefRow>();
        foreach (DataGridViewRow r in _botGrid.Rows)
        {
            string time = (r.Cells["Time"].Value as string)?.Trim() ?? "";
            int? delay = int.TryParse((r.Cells["Delay"].Value as string)?.Trim(), out int d) ? d : null;
            list.Add(new BotNotifPrefRow
            {
                Category = (string)r.Cells["Category"].Value!,
                Enabled = r.Cells["Enabled"].Value is bool b && b,
                CustomTime = time,
                DelayMinutes = delay
            });
        }
        return list;
    }

    private void ResetBotPrefs()
    {
        if (_current is not { StaffId: > 0 } c) return;
        try { UserSettingsHelper.ResetBotNotificationPrefs(c.StaffId!.Value); RenderNotifications(); SetStatus("Bot preferences reset to defaults.", false); }
        catch (Exception ex) { SetStatus("Reset failed: " + ex.Message, true); }
    }

    private void RenderUpcoming()
    {
        _upGrid.Rows.Clear();
        _upcoming = _current is { UserId: > 0 } c ? UserSettingsHelper.LoadUpcoming(c.UserId, c.StaffId) : new();
        foreach (var n in _upcoming)
        {
            int i = _upGrid.Rows.Add(n.Source, n.Category, n.Title, n.Priority, n.WhenText);
            _upGrid.Rows[i].Tag = n;
        }
        _upGrid.ClearSelection();
        _btnUpRefresh.Enabled = _btnCancelRule.Enabled = _current is { UserId: > 0 };
    }

    private void CancelSelectedRule()
    {
        if (_upGrid.CurrentRow?.Tag is not UpcomingNotifRow { RuleId: { } id }) { SetStatus("Select a Telegram rule first.", true); return; }
        try { UserSettingsHelper.CancelBotRule(id); RenderUpcoming(); SetStatus("Rule cancelled.", false); }
        catch (Exception ex) { SetStatus("Cancel failed: " + ex.Message, true); }
    }

    // =========================================================================
    // DEFAULTS TAB
    // =========================================================================
    private void LoadDefaults()
    {
        var d = UserSettingsHelper.LoadGlobalDefaults();
        int mi = Array.IndexOf(NotifyModes, d.DefaultEmailNotifyMode);
        _cboDefMode.SelectedIndex = mi >= 0 ? mi : 1;
        int li = Array.IndexOf(LangCodes, d.DefaultLanguage ?? "");
        _cboDefLang.SelectedIndex = li >= 0 ? li : 0;
        _txtDefSchedule.Text = d.SchedulePushTime;
        _txtDefCheckin.Text = d.CheckinReminderTime;
        _numDefEsc.Value = Math.Clamp(d.EscalationDelayMinutes, (int)_numDefEsc.Minimum, (int)_numDefEsc.Maximum);
    }

    private bool TrySaveDefaults()
    {
        if (!TimeSpan.TryParse(_txtDefSchedule.Text.Trim(), out _) || !TimeSpan.TryParse(_txtDefCheckin.Text.Trim(), out _))
        { SetStatus("Times must be HH:mm.", true); return false; }
        try
        {
            UserSettingsHelper.SaveGlobalDefaults(new GlobalUserDefaults
            {
                DefaultEmailNotifyMode = NotifyModes[Math.Max(0, _cboDefMode.SelectedIndex)],
                DefaultLanguage = LangCodes[Math.Max(0, _cboDefLang.SelectedIndex)],
                SchedulePushTime = _txtDefSchedule.Text.Trim(),
                CheckinReminderTime = _txtDefCheckin.Text.Trim(),
                EscalationDelayMinutes = (int)_numDefEsc.Value
            });
            return true;
        }
        catch (Exception ex) { SetStatus("Save defaults failed: " + ex.Message, true); return false; }
    }

    private void SaveDefaults()
    {
        if (TrySaveDefaults()) SetStatus("Defaults saved.", false);
    }

    private void ApplyDefaultsToAll()
    {
        string mode = NotifyModes[Math.Max(0, _cboDefMode.SelectedIndex)];
        if (MessageBox.Show(this, $"Set email notification mode to '{mode}' for ALL active users?", "Apply to All Active Users",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        if (!TrySaveDefaults()) return;
        try
        {
            int n = UserSettingsHelper.ApplyEmailModeToAllActiveUsers(mode);
            RefreshData();
            SetStatus($"Applied '{mode}' to {n} active user(s).", false);
        }
        catch (Exception ex) { SetStatus("Apply failed: " + ex.Message, true); }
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

    private void DeleteUser()
    {
        if (_current == null || _current.UserId <= 0) return;
        string username = _current.Username;
        if (MessageBox.Show(this, $"Permanently delete user '{username}'?\n\nTheir permissions, delegations and device bindings will be removed. This cannot be undone.\n\nIf you only want to disable login, uncheck 'Active' instead.",
                "Delete User", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;
        try
        {
            if (!AuthRepository.DeleteUser(_current.UserId, out string error))
            {
                SetStatus(error, true);
                MessageBox.Show(this, error, "Delete User", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            RefreshData();
            SetStatus($"Deleted user '{username}'.", false);
        }
        catch (Exception ex) { SetStatus("Delete failed: " + ex.Message, true); }
    }

    private void ClearPassword()
    {
        if (_current == null || _current.UserId <= 0 || _current.IsAdmin) return;
        string username = _current.Username;
        if (MessageBox.Show(this, $"Issue a 24-hour temporary password for '{username}'?\n\nTheir previous password will stop working immediately, and they must choose a new password on next login.",
                "Reset (Temp Password)", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;
        try
        {
            if (!AuthRepository.IssueTemporaryPassword(_current.UserId, out string tempPwd))
                throw new InvalidOperationException("User not found or is an admin.");
            ShowTempPasswordDialog(username, tempPwd);
            RefreshData();
            SetStatus($"Temporary password issued for '{username}' (valid for 24h).", false);
        }
        catch (Exception ex)
        {
            SetStatus("Temp password failed: " + ex.Message, true);
        }
    }

    private void ShowTempPasswordDialog(string username, string tempPwd)
    {
        using var dlg = new Form
        {
            Text = "Temporary Password", StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false,
            ShowInTaskbar = false, ClientSize = new Size(380, 170)
        };
        var lblUser = new Label { Text = $"User: {username}", AutoSize = true, Location = new Point(16, 16) };
        var txt = new TextBox { Text = tempPwd, ReadOnly = true, Location = new Point(16, 44), Width = 348, Font = new Font("Consolas", 12f) };
        var lblNote = new Label { Text = "Expires in 24 hours. Shown once.", AutoSize = true, Location = new Point(16, 82), ForeColor = Color.FromArgb(180, 83, 9) };
        var btnCopy = new Button { Text = "Copy Password", Location = new Point(16, 120), Size = new Size(120, 30) };
        var btnOk = new Button { Text = "OK", Location = new Point(264, 120), Size = new Size(100, 30), DialogResult = DialogResult.OK };
        btnCopy.Click += (s, e) => { try { Clipboard.SetText(tempPwd); } catch { } };
        dlg.Controls.AddRange(new Control[] { lblUser, txt, lblNote, btnCopy, btnOk });
        dlg.AcceptButton = btnOk;
        dlg.ShowDialog(this);
    }
}
#endif
