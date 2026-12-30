namespace SKSB_App.Core.RuntimeUI.BugReport;

#if DEBUG
using System.Diagnostics;
using SKSB_App.Core.Diagnostics;

/// <summary>
/// DEBUG-only Auto-Fix review window for <c>public.bug_reports</c>: review drafted fixes (diff / merge / reject),
/// browse attachments and the runtime log tail, resolve or delete reports.
/// </summary>
public sealed class BugReportInboxDialog : Form
{
    // =========================================================================
    // 1. PALETTE, STATE & CONTROLS
    // =========================================================================
    private static readonly Color Slate900 = Color.FromArgb(15, 23, 42);
    private static readonly Color Slate800 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color Slate400 = Color.FromArgb(148, 163, 184);
    private static readonly Color Slate200 = Color.FromArgb(226, 232, 240);
    private static readonly Color Slate50 = Color.FromArgb(248, 250, 252);
    private static readonly Color Indigo600 = Color.FromArgb(79, 70, 229);

    private const string ViewActive = "Active";
    private const string ViewDrafted = "Needs Review (Drafted)";
    private const string ViewSkipped = "Skipped";
    private const string ViewMerged = "Merged / Resolved";
    private const string ViewAll = "All";

    private static readonly string[] ViewOptions = { ViewActive, ViewDrafted, ViewSkipped, ViewMerged, ViewAll };

    private static readonly Color AmberSkipped = Color.FromArgb(180, 83, 9);
    private static readonly Color GreenMerged = Color.FromArgb(22, 163, 74);
    private static readonly Color RedRejected = Color.FromArgb(185, 28, 28);

    /// <summary>Priority used to pick a group's representative auto-fix state (higher = more important).</summary>
    private static int AutoFixRank(string? s) => s switch
    {
        BugReportAutoFixStatus.Drafted => 4,
        BugReportAutoFixStatus.Merged => 3,
        BugReportAutoFixStatus.Rejected => 2,
        BugReportAutoFixStatus.Skipped => 1,
        _ => 0
    };

    private sealed class BugReportGroup
    {
        public string Key { get; }
        public List<BugReportSummary> Reports { get; } = new();
        public BugReportGroup(string key) => Key = key;

        public BugReportSummary Latest => Reports[0];
        public int Count => Reports.Count;

        /// <summary>Report carrying the highest-priority auto-fix state (null when none has one).</summary>
        public BugReportSummary? AutoFixSource => Reports
            .Where(r => AutoFixRank(r.AutoFixStatus) > 0 || !string.IsNullOrWhiteSpace(r.FixBranch))
            .OrderByDescending(r => AutoFixRank(r.AutoFixStatus))
            .FirstOrDefault();
        public string DisplayAutoFix => AutoFixSource?.AutoFixStatus ?? string.Empty;

        public string StatusBreakdown
        {
            get
            {
                var parts = Reports.GroupBy(r => r.Status)
                    .OrderBy(g => { int i = Array.IndexOf(BugReportStatus.AllStatuses, g.Key); return i < 0 ? int.MaxValue : i; })
                    .Select(g => $"{g.Count()} {g.Key}");
                return string.Join(", ", parts);
            }
        }
    }

    private sealed record GridRowTag(BugReportSummary Report, BugReportGroup? Group, bool IsGroupHeader);

    private readonly HashSet<string> _expandedGroupKeys = new(StringComparer.Ordinal);
    private List<BugReportGroup> _groups = new();
    private BugReportGroup? _currentGroup;
    private bool _suppressSelection;

    private CheckBox _chkGroupErrors = null!;

    private readonly Dictionary<long, byte[]> _dataCache = new();
    private readonly Dictionary<long, Image> _imageCache = new();
    private List<BugReportSummary> _reports = new();
    private BugReportSummary? _current;
    private int _selectionVersion;
    private bool _busy;
    private Font? _statusFont;

    private ComboBox _cmbFilter = null!;
    private Panel _autoFixPanel = null!;
    private Label _lblAutoFixStatus = null!;
    private Label _lblBranchCaption = null!;
    private TextBox _txtFixBranch = null!;
    private TextBox _txtAutoFixNote = null!;
    private TextBox _txtEvalNotes = null!;
    private long? _lastEvalBugId;
    private Button _btnViewDiff = null!;
    private Button _btnMergeFix = null!;
    private Button _btnRejectFix = null!;
    private Button _btnEvaluate = null!;
    private BugReportSummary? _autoFixSource;
    private Button _btnRefresh = null!;
    private Label _lblSummary = null!;
    private SplitContainer _split = null!;
    private DataGridView _grid = null!;
    private Label _lblBugTitle = null!;
    private Label _lblBugMeta = null!;
    private TextBox _txtDescription = null!;
    private ListBox _lstAttachments = null!;
    private Button _btnOpen = null!;
    private Button _btnSaveAs = null!;
    private PictureBox _picPreview = null!;
    private Label _lblPreviewInfo = null!;
    private TextBox _txtLog = null!;
    private Button _btnResolve = null!;
    private Button _btnDelete = null!;
    private TableLayoutPanel _detailRoot = null!;

    public BugReportInboxDialog()
    {
        SuspendLayout();
        Text = "SKSB Bug Reports — Auto-Fix Review (Debug)";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.Sizable;
        MinimizeBox = true;
        MaximizeBox = true;
        ShowInTaskbar = false;
        BackColor = Slate50;
        Font = new Font("Segoe UI", 9f, FontStyle.Regular);
        Padding = new Padding(12);
        ClientSize = new Size(1100, 700);
        MinimumSize = new Size(820, 520);

        InitializeLayout();

        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        ResumeLayout(false);
        PerformLayout();
    }

    // =========================================================================
    // 2. LAYOUT
    // =========================================================================
    private void InitializeLayout()
    {
        // --- Top bar (table layout: summary lives in the stretch column so it is never clipped) ---
        var topBar = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 6,
            RowCount = 1,
            Padding = new Padding(0, 0, 0, 8)
        };
        for (int i = 0; i < 5; i++) topBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        topBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        topBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var lblInbox = new Label
        {
            Text = "Bug Reports",
            Font = new Font("Segoe UI", 13f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 0, 16, 0)
        };
        var lblView = new Label { Text = "View:", AutoSize = true, ForeColor = Slate800, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 4, 0) };
        _cmbFilter = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 175, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 12, 0) };
        _cmbFilter.Items.AddRange(ViewOptions);
        _cmbFilter.SelectedIndex = 0;
        _cmbFilter.SelectedIndexChanged += async (s, e) => await ReloadAsync(_current?.BugId);
        _chkGroupErrors = new CheckBox { Text = "Group same errors", Checked = true, AutoSize = true, ForeColor = Slate800, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 12, 0) };
        _chkGroupErrors.CheckedChanged += (s, e) =>
        {
            RebuildGridRows(_current?.BugId);
            UpdateSummaryLabel();
        };
        _btnRefresh = CreateButton("Refresh", primary: false);
        _btnRefresh.Anchor = AnchorStyles.Left;
        _btnRefresh.Margin = new Padding(0, 0, 12, 0);
        _btnRefresh.Click += async (s, e) => await ReloadAsync(_current?.BugId);
        _lblSummary = new Label
        {
            AutoSize = true,
            ForeColor = Slate500,
            Anchor = AnchorStyles.Right,
            TextAlign = ContentAlignment.MiddleRight,
            Margin = new Padding(8, 0, 8, 0)
        };
        topBar.Controls.Add(lblInbox, 0, 0);
        topBar.Controls.Add(lblView, 1, 0);
        topBar.Controls.Add(_cmbFilter, 2, 0);
        topBar.Controls.Add(_chkGroupErrors, 3, 0);
        topBar.Controls.Add(_btnRefresh, 4, 0);
        topBar.Controls.Add(_lblSummary, 5, 0);

        // --- Split ---
        _split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Vertical,
            BackColor = Slate200,
            SplitterWidth = 5
        };
        _split.Panel1.BackColor = Color.White;
        _split.Panel2.BackColor = Slate50;

        _grid = BuildGrid();
        _split.Panel1.Controls.Add(_grid);
        _split.Panel2.Padding = new Padding(10, 0, 0, 0);
        _split.Panel2.Controls.Add(BuildDetailPane());

        Controls.Add(_split);
        Controls.Add(topBar);
    }

    private DataGridView BuildGrid()
    {
        var grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            RowHeadersVisible = false,
            AutoGenerateColumns = false,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.None,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            GridColor = Slate200,
            EnableHeadersVisualStyles = false,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
        };
        grid.ColumnHeadersDefaultCellStyle.BackColor = Slate50;
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Slate800;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(224, 231, 255);
        grid.DefaultCellStyle.SelectionForeColor = Slate900;
        grid.DefaultCellStyle.Padding = new Padding(2, 3, 6, 3);

        DataGridViewTextBoxColumn Col(string name, string header, DataGridViewAutoSizeColumnMode mode)
            => new() { Name = name, HeaderText = header, AutoSizeMode = mode, SortMode = DataGridViewColumnSortMode.NotSortable };

        var idCol = Col("colId", "#", DataGridViewAutoSizeColumnMode.AllCells);
        idCol.MinimumWidth = 92; // room for bold group headers like "▸ #205 ×4"
        grid.Columns.Add(idCol);
        grid.Columns.Add(Col("colAutoFix", "Auto-Fix", DataGridViewAutoSizeColumnMode.AllCells));
        var title = Col("colTitle", "Title", DataGridViewAutoSizeColumnMode.Fill);
        title.MinimumWidth = 180;
        grid.Columns.Add(title);
        grid.Columns.Add(Col("colCreated", "Date", DataGridViewAutoSizeColumnMode.AllCells));

        grid.CellFormatting += OnGridCellFormatting;
        grid.SelectionChanged += async (s, e) => await OnGridSelectionChangedAsync();
        grid.CellClick += OnGridCellClick;
        grid.CellDoubleClick += OnGridCellDoubleClick;
        return grid;
    }

    private Control BuildDetailPane()
    {
        _detailRoot = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Margin = new Padding(0) };
        _detailRoot.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _detailRoot.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _detailRoot.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _detailRoot.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        _detailRoot.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // --- Header ---
        var header = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 6) };
        _lblBugTitle = new Label
        {
            Text = "Select a bug report",
            Font = new Font("Segoe UI", 12f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            MaximumSize = new Size(560, 0),
            Margin = new Padding(0, 0, 0, 2)
        };
        _lblBugMeta = new Label { Text = string.Empty, ForeColor = Slate500, AutoSize = true, MaximumSize = new Size(560, 0), Margin = new Padding(0) };
        header.Controls.Add(_lblBugTitle);
        header.Controls.Add(_lblBugMeta);
        header.SizeChanged += (s, e) =>
        {
            int w = Math.Max(100, header.ClientSize.Width - 4);
            _lblBugTitle.MaximumSize = new Size(w, 0);
            _lblBugMeta.MaximumSize = new Size(w, 0);
        };

        // --- Tabs ---
        var tabs = new TabControl { Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 6) };
        var tabDetails = new TabPage("Details & Attachments") { BackColor = Color.White, Padding = new Padding(8) };
        var tabLog = new TabPage("Runtime Trace Log") { BackColor = Color.White, Padding = new Padding(8) };

        var details = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4 };
        details.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        details.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        details.RowStyles.Add(new RowStyle(SizeType.Percent, 35f));
        details.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        details.RowStyles.Add(new RowStyle(SizeType.Percent, 65f));

        _txtDescription = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            BackColor = Slate50,
            Margin = new Padding(0, 0, 0, 8)
        };

        var attachArea = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2, Margin = new Padding(0) };
        attachArea.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40f));
        attachArea.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60f));
        attachArea.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        attachArea.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        _lstAttachments = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false, BorderStyle = BorderStyle.FixedSingle, Margin = new Padding(0, 0, 8, 0) };
        _lstAttachments.SelectedIndexChanged += async (s, e) => await UpdatePreviewAsync();
        _lstAttachments.DoubleClick += async (s, e) => await OpenSelectedAttachmentAsync();

        var attachButtons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true, Margin = new Padding(0, 6, 0, 0) };
        _btnOpen = CreateButton("Open in Default App", primary: false);
        _btnSaveAs = CreateButton("Save As...", primary: false);
        _btnOpen.Margin = new Padding(0, 0, 6, 4);
        _btnSaveAs.Margin = new Padding(0, 0, 6, 4);
        _btnOpen.Click += async (s, e) => await OpenSelectedAttachmentAsync();
        _btnSaveAs.Click += async (s, e) => await SaveSelectedAttachmentAsync();
        attachButtons.Controls.Add(_btnOpen);
        attachButtons.Controls.Add(_btnSaveAs);

        var previewHost = new Panel { Dock = DockStyle.Fill, BackColor = Slate50, BorderStyle = BorderStyle.FixedSingle, Margin = new Padding(0) };
        _picPreview = new PictureBox { Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom, BackColor = Slate50 };
        _lblPreviewInfo = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, ForeColor = Slate400, Text = "No attachment selected" };
        previewHost.Controls.Add(_picPreview);
        previewHost.Controls.Add(_lblPreviewInfo);
        _lblPreviewInfo.BringToFront();

        attachArea.Controls.Add(_lstAttachments, 0, 0);
        attachArea.Controls.Add(previewHost, 1, 0);
        attachArea.SetRowSpan(previewHost, 2);
        attachArea.Controls.Add(attachButtons, 0, 1);

        details.Controls.Add(CreateSectionLabel("Description"), 0, 0);
        details.Controls.Add(_txtDescription, 0, 1);
        details.Controls.Add(CreateSectionLabel("Attachments"), 0, 2);
        details.Controls.Add(attachArea, 0, 3);
        tabDetails.Controls.Add(details);

        _txtLog = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            WordWrap = false,
            ScrollBars = ScrollBars.Both,
            Font = new Font("Consolas", 9f, FontStyle.Regular),
            BackColor = Slate50
        };
        tabLog.Controls.Add(_txtLog);

        tabs.TabPages.Add(tabDetails);
        tabs.TabPages.Add(tabLog);

        // --- Footer (minimal) ---
        var footer = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = false, FlowDirection = FlowDirection.LeftToRight, Margin = new Padding(0) };
        _btnResolve = CreateButton("Mark Resolved", primary: true);
        _btnResolve.Click += async (s, e) => await ToggleResolvedAsync();
        _btnDelete = CreateButton("Delete", primary: false);
        _btnDelete.ForeColor = RedRejected;
        _btnDelete.Click += async (s, e) => await DeleteCurrentAsync();
        footer.Controls.Add(_btnResolve);
        footer.Controls.Add(_btnDelete);

        _detailRoot.Controls.Add(header, 0, 0);
        _detailRoot.Controls.Add(BuildAutoFixPanel(), 0, 1);
        _detailRoot.Controls.Add(tabs, 0, 2);
        _detailRoot.Controls.Add(footer, 0, 3);
        _detailRoot.Enabled = false;
        return _detailRoot;
    }

    private Control BuildAutoFixPanel()
    {
        _autoFixPanel = new Panel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            Padding = new Padding(8, 6, 8, 6),
            Margin = new Padding(0, 0, 0, 6)
        };
        var layout = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, RowCount = 4, Margin = new Padding(0) };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var row1 = new FlowLayoutPanel { AutoSize = true, WrapContents = false, FlowDirection = FlowDirection.LeftToRight, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 4) };
        var lblTitle = new Label { Text = "Auto-Fix:", Font = new Font("Segoe UI", 9f, FontStyle.Bold), ForeColor = Slate800, AutoSize = true, Margin = new Padding(0, 3, 4, 0) };
        _lblAutoFixStatus = new Label { AutoSize = true, Font = new Font("Segoe UI", 9f, FontStyle.Bold), ForeColor = Slate500, Margin = new Padding(0, 3, 12, 0) };
        _lblBranchCaption = new Label { Text = "Branch:", ForeColor = Slate800, AutoSize = true, Margin = new Padding(0, 3, 4, 0) };
        _txtFixBranch = new TextBox { ReadOnly = true, Width = 260, BackColor = Slate50, BorderStyle = BorderStyle.FixedSingle, Margin = new Padding(0) };
        row1.Controls.AddRange(new Control[] { lblTitle, _lblAutoFixStatus, _lblBranchCaption, _txtFixBranch });

        _txtAutoFixNote = new TextBox
        {
            ReadOnly = true,
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
            Dock = DockStyle.Fill,
            Height = 52,
            BackColor = Slate50,
            Margin = new Padding(0, 0, 0, 4)
        };

        var row3 = new FlowLayoutPanel { AutoSize = true, WrapContents = false, FlowDirection = FlowDirection.LeftToRight, Dock = DockStyle.Fill, Margin = new Padding(0) };
        _btnViewDiff = CreateButton("View Diff", primary: false);
        _btnMergeFix = CreateButton("Merge to main", primary: true);
        _btnRejectFix = CreateButton("Reject Fix", primary: false);
        _btnRejectFix.ForeColor = RedRejected;
        _btnViewDiff.Click += async (s, e) => await ViewDiffAsync();
        _btnMergeFix.Click += async (s, e) => await MergeFixAsync();
        _btnRejectFix.Click += async (s, e) => await RejectFixAsync();
        _btnEvaluate = CreateButton("Evaluate Now", primary: false);
        _btnEvaluate.Click += async (s, e) => await OnEvaluateClickAsync();
        row3.Controls.AddRange(new Control[] { _btnEvaluate, _btnViewDiff, _btnMergeFix, _btnRejectFix });

        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var lblNotes = new Label { Text = "Guidance for AI (optional):", ForeColor = Slate500, AutoSize = true, Margin = new Padding(0, 0, 0, 2) };
        _txtEvalNotes = new TextBox
        {
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
            Dock = DockStyle.Fill,
            Height = 46,
            BackColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            PlaceholderText = "Optional hints, repro steps, or instructions to send to the AI...",
            Margin = new Padding(0, 0, 0, 4)
        };
        var rowNotes = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, RowCount = 2, Dock = DockStyle.Fill, Margin = new Padding(0) };
        rowNotes.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        rowNotes.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rowNotes.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rowNotes.Controls.Add(lblNotes, 0, 0);
        rowNotes.Controls.Add(_txtEvalNotes, 0, 1);

        layout.Controls.Add(row1, 0, 0);
        layout.Controls.Add(_txtAutoFixNote, 0, 1);
        layout.Controls.Add(rowNotes, 0, 2);
        layout.Controls.Add(row3, 0, 3);
        _autoFixPanel.Controls.Add(layout);
        return _autoFixPanel;
    }

    private static Label CreateSectionLabel(string text) => new()
    {
        Text = text,
        Font = new Font("Segoe UI", 9f, FontStyle.Bold),
        ForeColor = Slate800,
        AutoSize = true,
        Margin = new Padding(0, 0, 0, 3)
    };

    private static Button CreateButton(string text, bool primary)
    {
        var btn = new Button
        {
            Text = text,
            AutoSize = true,
            MinimumSize = new Size(0, 28),
            FlatStyle = FlatStyle.Flat,
            BackColor = primary ? Indigo600 : Color.White,
            ForeColor = primary ? Color.White : Slate800,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 0, 6, 0)
        };
        if (primary) btn.FlatAppearance.BorderSize = 0;
        else btn.FlatAppearance.BorderColor = Slate200;
        return btn;
    }

    protected override async void OnShown(EventArgs e)
    {
        base.OnShown(e);
        try { _split.SplitterDistance = (int)(_split.ClientSize.Width * 0.43); } catch { }
        await ReloadAsync(null);
    }

    // =========================================================================
    // 3. LIST LOADING & GRID
    // =========================================================================
    private static bool MatchesView(BugReportSummary r, string view)
    {
        static bool Is(string? a, string b) => string.Equals(a ?? string.Empty, b, StringComparison.OrdinalIgnoreCase);
        return view switch
        {
            ViewDrafted => Is(r.AutoFixStatus, BugReportAutoFixStatus.Drafted),
            ViewSkipped => Is(r.AutoFixStatus, BugReportAutoFixStatus.Skipped),
            ViewMerged => Is(r.Status, BugReportStatus.Resolved) || Is(r.AutoFixStatus, BugReportAutoFixStatus.Merged),
            _ => true
        };
    }

    private async Task ReloadAsync(long? reselectBugId)
    {
        if (_busy) return;
        string view = _cmbFilter.SelectedItem?.ToString() ?? ViewActive;
        string repoFilter = view == ViewActive ? "Active" : "All";
        SetBusy(true, "Loading...");
        try
        {
            var loaded = await Task.Run(() => BugReportRepository.ListBugReports(repoFilter));
            _reports = loaded
                .Where(r => MatchesView(r, view))
                .OrderByDescending(r => r.BugId)
                .ToList();
            PopulateGrid(reselectBugId);
            UpdateSummaryLabel();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[BugReport] Inbox load failed: {ex.Message}");
            _lblSummary.Text = "Failed to load — server unreachable?";
            MessageBox.Show(this, $"Failed to load bug reports:\n\n{ex.Message}", "Bug Inbox", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusy(false, null);
        }
    }

    private static string BuildGroupKey(BugReportSummary r)
    {
        string module = (r.SourceModule ?? string.Empty).Trim().ToUpperInvariant();
        string title = string.Join(' ', (r.Title ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)).ToUpperInvariant();
        return module + "\0" + title;
    }

    private void BuildGroups()
    {
        var map = new Dictionary<string, BugReportGroup>(StringComparer.Ordinal);
        var list = new List<BugReportGroup>();
        foreach (var r in _reports)
        {
            string key = BuildGroupKey(r);
            if (!map.TryGetValue(key, out var g))
            {
                g = new BugReportGroup(key);
                map[key] = g;
                list.Add(g);
            }
            g.Reports.Add(r);
        }
        _groups = list
            .OrderByDescending(g => g.Latest.BugId)
            .ToList();
        _expandedGroupKeys.IntersectWith(map.Keys);
    }

    private void PopulateGrid(long? reselectBugId)
    {
        BuildGroups();
        RebuildGridRows(reselectBugId);
    }

    private int AddReportRow(BugReportSummary r, string idText, GridRowTag tag, Color? back = null)
    {
        int idx = _grid.Rows.Add(idText, r.AutoFixStatus, r.Title, ToLocal(r.CreatedAt).ToString("MM-dd"));
        var row = _grid.Rows[idx];
        row.Tag = tag;
        row.Cells["colCreated"].ToolTipText = ToLocal(r.CreatedAt).ToString("yyyy-MM-dd HH:mm");
        if (back.HasValue) row.DefaultCellStyle.BackColor = back.Value;
        return idx;
    }

    private void RebuildGridRows(long? reselectBugId)
    {
        bool grouped = _chkGroupErrors.Checked;

        _suppressSelection = true;
        int reselectIndex = -1;
        try
        {
            _grid.SuspendLayout();
            _grid.Rows.Clear();

            void Track(int idx, BugReportSummary r)
            {
                if (reselectIndex < 0 && reselectBugId.HasValue && r.BugId == reselectBugId.Value) reselectIndex = idx;
            }

            if (grouped)
            {
                foreach (var g in _groups)
                {
                    if (g.Count == 1)
                    {
                        var r = g.Latest;
                        Track(AddReportRow(r, $"#{r.BugId}", new GridRowTag(r, g, false)), r);
                        continue;
                    }

                    bool expanded = _expandedGroupKeys.Contains(g.Key);
                    var latest = g.Latest;
                    string arrow = expanded ? "▾" : "▸";
                    int h = _grid.Rows.Add(
                        $"{arrow} #{latest.BugId} ×{g.Count}",
                        g.DisplayAutoFix,
                        latest.Title,
                        ToLocal(latest.CreatedAt).ToString("MM-dd"));
                    var hr = _grid.Rows[h];
                    hr.Tag = new GridRowTag(latest, g, true);
                    hr.Cells["colId"].ToolTipText = $"{g.StatusBreakdown} — click to expand/collapse group";
                    Track(h, latest);

                    if (!expanded) continue;
                    foreach (var r in g.Reports)
                        Track(AddReportRow(r, $"  ↳ #{r.BugId}", new GridRowTag(r, g, false), Slate50), r);
                }
            }
            else
            {
                foreach (var r in _reports)
                    Track(AddReportRow(r, $"#{r.BugId}", new GridRowTag(r, null, false)), r);
            }
        }
        finally
        {
            _grid.ResumeLayout();
            _suppressSelection = false;
        }

        _grid.ClearSelection();
        if (_grid.Rows.Count == 0)
        {
            ShowDetails(null, null);
            return;
        }
        int target = reselectIndex >= 0 ? reselectIndex : 0;
        _grid.Rows[target].Selected = true;
        _grid.CurrentCell = _grid.Rows[target].Cells["colId"];
    }

    private static bool IsMultiHeader(GridRowTag? tag) => tag is { IsGroupHeader: true, Group.Count: > 1 };

    private void ToggleGroupExpanded(GridRowTag tag)
    {
        string key = tag.Group!.Key;
        if (!_expandedGroupKeys.Remove(key)) _expandedGroupKeys.Add(key);
        RebuildGridRows(tag.Report.BugId);
    }

    private void OnGridCellClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex >= 0 && e.ColumnIndex == _grid.Columns["colId"]!.Index
            && _grid.Rows[e.RowIndex].Tag is GridRowTag t && IsMultiHeader(t))
            ToggleGroupExpanded(t);
    }

    private void OnGridCellDoubleClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex == _grid.Columns["colId"]!.Index) return;
        if (_grid.Rows[e.RowIndex].Tag is GridRowTag t && IsMultiHeader(t)) ToggleGroupExpanded(t);
    }

    private void UpdateSummaryLabel()
    {
        int n = _reports.Count;
        _lblSummary.Text = _chkGroupErrors.Checked && _groups.Count != n
            ? $"{n} reports · {_groups.Count} groups"
            : $"{n} report{(n == 1 ? string.Empty : "s")}";
    }

    private void OnGridCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || e.CellStyle == null) return;
        string colName = _grid.Columns[e.ColumnIndex].Name;
        _statusFont ??= new Font(_grid.Font, FontStyle.Bold);

        if (colName == "colId")
        {
            if (_grid.Rows[e.RowIndex].Tag is GridRowTag t && IsMultiHeader(t))
            {
                e.CellStyle.Font = _statusFont;
                e.CellStyle.ForeColor = Indigo600;
                e.CellStyle.SelectionForeColor = Indigo600;
            }
            return;
        }
        if (colName != "colAutoFix") return;

        string af = e.Value?.ToString() ?? string.Empty;
        if (af.Length == 0)
        {
            e.Value = "Pending";
            e.FormattingApplied = true;
        }
        Color fc = af switch
        {
            BugReportAutoFixStatus.Drafted => Indigo600,
            BugReportAutoFixStatus.Skipped => AmberSkipped,
            BugReportAutoFixStatus.Merged => GreenMerged,
            BugReportAutoFixStatus.Rejected => RedRejected,
            _ => Slate400
        };
        e.CellStyle.ForeColor = fc;
        e.CellStyle.SelectionForeColor = fc;
        if (af == BugReportAutoFixStatus.Drafted || af == BugReportAutoFixStatus.Merged)
            e.CellStyle.Font = _statusFont;
    }

    private async Task OnGridSelectionChangedAsync()
    {
        if (_suppressSelection) return;
        var tag = _grid.SelectedRows.Count > 0 ? _grid.SelectedRows[0].Tag as GridRowTag : null;
        var summary = tag?.Report;
        var group = IsMultiHeader(tag) ? tag!.Group : null;
        if (ReferenceEquals(summary, _current) && ReferenceEquals(group, _currentGroup)) return;
        ShowDetails(summary, group);
        if (summary == null) return;

        int version = ++_selectionVersion;
        _lstAttachments.Items.Clear();
        if (summary.AttachmentCount == 0)
        {
            ShowPreviewMessage("No attachments");
            return;
        }

        ShowPreviewMessage("Loading attachments...");
        try
        {
            var metas = await Task.Run(() => BugReportRepository.GetAttachmentsMeta(summary.BugId));
            if (version != _selectionVersion) return;
            foreach (var m in metas) _lstAttachments.Items.Add(m);
            if (_lstAttachments.Items.Count > 0) _lstAttachments.SelectedIndex = 0;
            else ShowPreviewMessage("No attachments");
        }
        catch (Exception ex)
        {
            if (version == _selectionVersion) ShowPreviewMessage($"Failed to load attachments:\n{ex.Message}");
        }
    }

    // =========================================================================
    // 4. DETAIL PANE
    // =========================================================================
    private void ShowDetails(BugReportSummary? r, BugReportGroup? group)
    {
        _current = r;
        if (_lastEvalBugId != r?.BugId) _txtEvalNotes.Text = string.Empty;
        _lastEvalBugId = r?.BugId;
        _currentGroup = r != null && group is { Count: > 1 } ? group : null;
        _lstAttachments.Items.Clear();
        _picPreview.Image = null; // cached images are disposed on close, not here
        _autoFixSource = r == null ? null : (_currentGroup?.AutoFixSource ?? (HasAutoFix(r) ? r : null));
        UpdateAutoFixPanel();

        if (r == null)
        {
            _detailRoot.Enabled = false;
            _lblBugTitle.Text = "Select a bug report";
            _lblBugMeta.Text = string.Empty;
            _txtDescription.Text = string.Empty;
            _txtLog.Text = string.Empty;
            ShowPreviewMessage("No attachment selected");
            return;
        }

        _detailRoot.Enabled = true;
        _lblBugTitle.Text = $"#{r.BugId} — {r.Title}";
        var meta = new List<string> { string.IsNullOrWhiteSpace(r.SourceModule) ? "Unknown module" : r.SourceModule };
        meta.Add($"v{r.AppVersion}");
        if (!string.IsNullOrWhiteSpace(r.ReportedBy)) meta.Add(r.ReportedBy);
        meta.Add(ToLocal(r.CreatedAt).ToString("yyyy-MM-dd HH:mm"));
        if (_currentGroup != null) meta.Add($"×{_currentGroup.Count}");
        _lblBugMeta.Text = string.Join(" · ", meta);

        _txtDescription.Text = string.IsNullOrWhiteSpace(r.Description) ? "(No description)" : NormalizeNewLines(r.Description);
        _txtLog.Text = string.IsNullOrWhiteSpace(r.RuntimeLogTail) ? "(No runtime log attached)" : NormalizeNewLines(r.RuntimeLogTail);

        bool allResolved = TargetReports().All(x => x.Status == BugReportStatus.Resolved);
        string suffix = _currentGroup != null ? $" ({_currentGroup.Count})" : string.Empty;
        _btnResolve.Text = (allResolved ? "Reopen" : "Mark Resolved") + suffix;
        _btnDelete.Text = "Delete" + suffix;
    }

    private static bool HasAutoFix(BugReportSummary r) =>
        !string.IsNullOrEmpty(r.AutoFixStatus) || !string.IsNullOrWhiteSpace(r.FixBranch);

    private void UpdateAutoFixPanel()
    {
        var src = _autoFixSource;
        _autoFixPanel.Visible = _current != null;
        if (src == null)
        {
            _lblAutoFixStatus.Text = "Pending auto-evaluation";
            _lblAutoFixStatus.ForeColor = Slate400;
            _lblBranchCaption.Visible = false;
            _txtFixBranch.Visible = false;
            _txtAutoFixNote.Visible = false;
        }
        else
        {
            _lblAutoFixStatus.Text = string.IsNullOrEmpty(src.AutoFixStatus) ? "Pending" : src.AutoFixStatus;
            _lblAutoFixStatus.ForeColor = src.AutoFixStatus switch
            {
                BugReportAutoFixStatus.Drafted => Indigo600,
                BugReportAutoFixStatus.Skipped => AmberSkipped,
                BugReportAutoFixStatus.Merged => GreenMerged,
                BugReportAutoFixStatus.Rejected => RedRejected,
                _ => Slate500
            };
            bool hasBranch = !string.IsNullOrWhiteSpace(src.FixBranch);
            _lblBranchCaption.Visible = hasBranch;
            _txtFixBranch.Visible = hasBranch;
            _txtFixBranch.Text = src.FixBranch ?? string.Empty;
            bool hasNote = !string.IsNullOrWhiteSpace(src.AutoFixNote);
            _txtAutoFixNote.Visible = hasNote;
            _txtAutoFixNote.Text = hasNote ? NormalizeNewLines(src.AutoFixNote!) : string.Empty;
        }
        UpdateAutoFixButtons();
    }

    private void UpdateAutoFixButtons()
    {
        var src = _autoFixSource;
        bool validBranch = src != null && BugReportGitFixHelper.IsValidBranch(src.FixBranch);
        bool drafted = src?.AutoFixStatus == BugReportAutoFixStatus.Drafted;
        _btnViewDiff.Enabled = !_busy && validBranch;
        _btnMergeFix.Enabled = !_busy && validBranch && drafted;
        _btnRejectFix.Enabled = !_busy && validBranch && drafted;

        // FlatStyle.Flat keeps BackColor when disabled, so grey the buttons out explicitly.
        if (_btnMergeFix.Enabled)
        {
            _btnMergeFix.BackColor = Indigo600;
            _btnMergeFix.ForeColor = Color.White;
        }
        else
        {
            _btnMergeFix.BackColor = Slate200;
            _btnMergeFix.ForeColor = Slate500;
        }
        _btnViewDiff.ForeColor = _btnViewDiff.Enabled ? Slate800 : Slate500;
        _btnRejectFix.ForeColor = _btnRejectFix.Enabled ? RedRejected : Slate500;

        var evalSrc = EvaluateTarget();
        bool canEval = evalSrc != null && evalSrc.Status != BugReportStatus.Resolved && evalSrc.Status != BugReportStatus.Closed;
        bool isReeval = evalSrc != null && !string.IsNullOrEmpty(evalSrc.AutoFixStatus);
        _btnEvaluate.Enabled = !_busy && canEval;
        _txtEvalNotes.Enabled = !_busy && canEval;
        if (!_busy) _btnEvaluate.Text = isReeval ? "Re-evaluate" : "Evaluate Now";
        _btnEvaluate.ForeColor = _btnEvaluate.Enabled ? Indigo600 : Slate500;
    }

    // Pending bugs have no auto-fix state yet (_autoFixSource is null), so fall back to the selected row.
    private BugReportSummary? EvaluateTarget() => _autoFixSource ?? _current;

    private async Task OnEvaluateClickAsync()
    {
        var src = EvaluateTarget();
        if (src == null || _busy) return;
        bool isReeval = !string.IsNullOrEmpty(src.AutoFixStatus);
        string actionTitle = isReeval ? "Re-evaluate" : "Evaluate Now";
        string confirmText = $"Run auto-debugger on #{src.BugId} on sksb-server?\n\nThis may take 1-2 minutes if Claude drafts a fix branch.";
        if (isReeval && src.AutoFixStatus == BugReportAutoFixStatus.Drafted && BugReportGitFixHelper.IsValidBranch(src.FixBranch))
        {
            confirmText += "\n\nNote: This will force-update the existing fix branch on origin (" + src.FixBranch + ").";
        }
        string userNotes = _txtEvalNotes.Text.Trim();
        if (userNotes.Length > 0) confirmText += "\n\nYour typed guidance will be included in the AI prompt.";
        var answer = MessageBox.Show(this, confirmText,
            actionTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
        if (answer != DialogResult.Yes) return;

        long reselect = src.BugId;
        bool ok;
        string message;
        SetBusy(true, isReeval ? "Re-evaluating bug on sksb-server..." : "Evaluating bug on sksb-server...");
        _btnEvaluate.Text = isReeval ? "Re-evaluating..." : "Evaluating...";
        try
        {
            (ok, message) = await Task.Run(() => BugReportGitFixHelper.EvaluateBugAsync(reselect, force: isReeval, userNotes: userNotes));
        }
        catch (Exception ex)
        {
            (ok, message) = (false, ex.Message);
        }
        finally
        {
            SetBusy(false, null);
            UpdateAutoFixButtons();
        }

        if (ok) _txtEvalNotes.Text = string.Empty;
        MessageBox.Show(this, message, actionTitle, MessageBoxButtons.OK,
            ok ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        _current = null;
        _currentGroup = null;
        await ReloadAsync(reselect);
    }

    private async Task UpdatePreviewAsync()
    {
        if (_lstAttachments.SelectedItem is not BugReportAttachmentMeta meta)
        {
            _picPreview.Image = null;
            ShowPreviewMessage(_lstAttachments.Items.Count == 0 ? "No attachments" : "Select an attachment to preview");
            return;
        }

        if (!meta.IsImage)
        {
            _picPreview.Image = null;
            string kind = meta.ContentType.StartsWith("video/", StringComparison.OrdinalIgnoreCase) ? "Video" : "File";
            ShowPreviewMessage($"{kind}: {meta.FileName}\n{BugReportFormat.FormatSize(meta.FileSize)}\n\nDouble-click or use 'Open in Default App' to view.");
            return;
        }

        if (_imageCache.TryGetValue(meta.AttachmentId, out var cached))
        {
            ShowPreviewImage(cached);
            return;
        }

        int version = _selectionVersion;
        _picPreview.Image = null;
        ShowPreviewMessage("Loading preview...");
        try
        {
            byte[]? data = await GetDataAsync(meta.AttachmentId);
            if (version != _selectionVersion || !ReferenceEquals(_lstAttachments.SelectedItem, meta)) return;
            if (data == null)
            {
                ShowPreviewMessage("Attachment data not found.");
                return;
            }
            Image img;
            using (var ms = new MemoryStream(data))
            using (var decoded = Image.FromStream(ms))
            {
                img = new Bitmap(decoded);
            }
            _imageCache[meta.AttachmentId] = img;
            ShowPreviewImage(img);
        }
        catch (Exception ex)
        {
            ShowPreviewMessage($"Preview unavailable:\n{ex.Message}");
        }
    }

    private void ShowPreviewImage(Image img)
    {
        _picPreview.Image = img;
        _lblPreviewInfo.Visible = false;
    }

    private void ShowPreviewMessage(string text)
    {
        _lblPreviewInfo.Text = text;
        _lblPreviewInfo.Visible = true;
        _lblPreviewInfo.BringToFront();
    }

    // =========================================================================
    // 5. ATTACHMENT ACTIONS
    // =========================================================================
    private async Task<byte[]?> GetDataAsync(long attachmentId)
    {
        if (_dataCache.TryGetValue(attachmentId, out var data)) return data;
        data = await Task.Run(() => BugReportRepository.GetAttachmentData(attachmentId));
        if (data != null) _dataCache[attachmentId] = data;
        return data;
    }

    private async Task OpenSelectedAttachmentAsync()
    {
        if (_lstAttachments.SelectedItem is not BugReportAttachmentMeta meta) return;
        try
        {
            UseWaitCursor = true;
            byte[]? data = await GetDataAsync(meta.AttachmentId);
            if (data == null)
            {
                MessageBox.Show(this, "Attachment data not found.", "Open Attachment", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string dir = Path.Combine(Path.GetTempPath(), "SKSB_BugAttachments");
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, $"Bug_{meta.BugId}_{meta.AttachmentId}_{SanitizeFileName(meta.FileName)}");
            await File.WriteAllBytesAsync(path, data);
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Could not open attachment:\n{ex.Message}", "Open Attachment", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            UseWaitCursor = false;
        }
    }

    private async Task SaveSelectedAttachmentAsync()
    {
        if (_lstAttachments.SelectedItem is not BugReportAttachmentMeta meta) return;
        using var sfd = new SaveFileDialog
        {
            FileName = SanitizeFileName(meta.FileName),
            Filter = "All Files|*.*",
            OverwritePrompt = true
        };
        if (sfd.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            UseWaitCursor = true;
            byte[]? data = await GetDataAsync(meta.AttachmentId);
            if (data == null)
            {
                MessageBox.Show(this, "Attachment data not found.", "Save Attachment", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            await File.WriteAllBytesAsync(sfd.FileName, data);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Could not save attachment:\n{ex.Message}", "Save Attachment", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            UseWaitCursor = false;
        }
    }

    // =========================================================================
    // 6. RESOLVE & DELETE
    // =========================================================================
    private IReadOnlyList<BugReportSummary> TargetReports() =>
        _currentGroup?.Reports ?? (_current != null ? new List<BugReportSummary> { _current } : new List<BugReportSummary>());

    private async Task ToggleResolvedAsync()
    {
        if (_current == null || _busy) return;
        var targets = TargetReports();
        var ids = targets.Select(x => x.BugId).ToList();
        string status = targets.All(x => x.Status == BugReportStatus.Resolved) ? BugReportStatus.Open : BugReportStatus.Resolved;
        long reselect = _current.BugId;

        SetBusy(true, "Updating status...");
        try
        {
            await Task.Run(() => BugReportRepository.BatchUpdateBugStatus(ids, status));
        }
        catch (Exception ex)
        {
            SetBusy(false, null);
            MessageBox.Show(this, $"Failed to update status:\n\n{ex.Message}", "Bug Report", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        SetBusy(false, null);
        _current = null;
        _currentGroup = null;
        await ReloadAsync(reselect);
    }

    private async Task DeleteCurrentAsync()
    {
        if (_current == null || _busy) return;
        var targets = TargetReports().ToList();
        string what = targets.Count > 1
            ? $"all {targets.Count} reports in this group (latest #{_current.BugId} — \"{_current.Title}\")"
            : $"Bug Report #{_current.BugId} — \"{_current.Title}\"";
        var answer = MessageBox.Show(this,
            $"Permanently delete {what} and all attachments?\n\nThis cannot be undone.",
            "Delete Bug Report", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
        if (answer != DialogResult.Yes) return;

        SetBusy(true, "Deleting...");
        try
        {
            await Task.Run(() =>
            {
                foreach (var t in targets) BugReportRepository.DeleteBugReport(t.BugId);
            });
        }
        catch (Exception ex)
        {
            SetBusy(false, null);
            MessageBox.Show(this, $"Failed to delete bug report:\n\n{ex.Message}", "Delete Bug Report", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        SetBusy(false, null);
        _current = null;
        _currentGroup = null;
        await ReloadAsync(null);
    }

    // =========================================================================
    // 6b. AUTO-FIX (git review / merge / reject)
    // =========================================================================
    private bool TryGetFixContext(out BugReportSummary src, out string branch, out string repoRoot)
    {
        src = _autoFixSource!;
        branch = src?.FixBranch ?? string.Empty;
        repoRoot = string.Empty;
        if (src == null || _busy) return false;
        if (!BugReportGitFixHelper.IsValidBranch(branch))
        {
            MessageBox.Show(this, $"Branch '{branch}' is not a valid auto-fix branch (expected fix/bug-<id>-<slug>).",
                "Auto-Fix", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
        string? root = BugReportGitFixHelper.FindRepoRoot();
        if (root == null)
        {
            MessageBox.Show(this, "The local git repository was not found (no .git folder above the app or working directory).\n\nRun the Debug build from inside the SKSB_App checkout.",
                "Auto-Fix", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
        repoRoot = root;
        return true;
    }

    private async Task ViewDiffAsync()
    {
        if (!TryGetFixContext(out var src, out string branch, out string repoRoot)) return;
        bool ok;
        string output;
        SetBusy(true, "Fetching diff...");
        try
        {
            (ok, output) = await Task.Run(() => BugReportGitFixHelper.FetchAndGetDiffAsync(repoRoot, branch));
        }
        catch (Exception ex)
        {
            (ok, output) = (false, ex.Message);
        }
        finally
        {
            SetBusy(false, null);
            UpdateSummaryLabel();
        }

        if (!ok)
        {
            MessageBox.Show(this, $"Could not get the diff:\n\n{output}", "View Diff", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        ShowTextDialog($"Diff — {branch}", string.IsNullOrWhiteSpace(output) ? "(No differences)" : output);
    }

    private async Task MergeFixAsync()
    {
        if (!TryGetFixContext(out var src, out string branch, out string repoRoot)) return;
        var answer = MessageBox.Show(this,
            $"Merge '{branch}' into main?\n\nThis will:\n • merge it with --no-ff into the local main branch\n • push main to origin\n • delete the remote branch\n • mark the linked bug report(s) Resolved",
            "Merge to main", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
        if (answer != DialogResult.Yes) return;

        long reselect = src.BugId;
        bool ok;
        string message;
        string? sha;
        SetBusy(true, "Merging fix branch...");
        try
        {
            (ok, message, sha) = await Task.Run(() => BugReportGitFixHelper.MergeFixBranchAsync(repoRoot, branch));
            // Main was pushed even if only the remote-branch delete failed — record that in the DB.
            if (sha != null)
            {
                string note = $"Merged into main as {sha}.";
                await Task.Run(() => BugReportRepository.UpdateAutoFixStateByBranch(
                    branch, BugReportAutoFixStatus.Merged, note, BugReportStatus.Resolved, $"Auto-fix {branch} merged ({sha})."));
            }
        }
        catch (Exception ex)
        {
            (ok, message, sha) = (false, ex.Message, null);
        }
        finally
        {
            SetBusy(false, null);
        }

        if (!ok)
            MessageBox.Show(this, $"Merge did not complete:\n\n{message}", "Merge to main",
                MessageBoxButtons.OK, sha != null ? MessageBoxIcon.Warning : MessageBoxIcon.Error);
        else
            MessageBox.Show(this, message, "Merge to main", MessageBoxButtons.OK, MessageBoxIcon.Information);

        _current = null;
        _currentGroup = null;
        await ReloadAsync(reselect);
    }

    private async Task RejectFixAsync()
    {
        if (!TryGetFixContext(out var src, out string branch, out string repoRoot)) return;
        var answer = MessageBox.Show(this,
            $"Reject auto-fix '{branch}'?\n\nThe remote branch will be deleted and the auto-fix marked Rejected. The bug report(s) stay Open for manual work.",
            "Reject Fix", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
        if (answer != DialogResult.Yes) return;

        long reselect = src.BugId;
        bool ok;
        string message;
        SetBusy(true, "Rejecting fix branch...");
        try
        {
            (ok, message) = await Task.Run(() => BugReportGitFixHelper.RejectFixBranchAsync(repoRoot, branch));
            if (ok)
                await Task.Run(() => BugReportRepository.UpdateAutoFixStateByBranch(
                    branch, BugReportAutoFixStatus.Rejected, "Rejected by developer; remote branch deleted.",
                    BugReportStatus.Open, $"Auto-fix {branch} rejected."));
        }
        catch (Exception ex)
        {
            (ok, message) = (false, ex.Message);
        }
        finally
        {
            SetBusy(false, null);
        }

        if (!ok)
        {
            MessageBox.Show(this, $"Could not reject the fix:\n\n{message}", "Reject Fix", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        _current = null;
        _currentGroup = null;
        await ReloadAsync(reselect);
    }

    private void ShowTextDialog(string title, string text)
    {
        using var dlg = new Form
        {
            Text = title,
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.Sizable,
            ShowInTaskbar = false,
            MinimizeBox = false,
            ClientSize = new Size(960, 640),
            BackColor = Slate50,
            Font = Font
        };
        var box = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            WordWrap = false,
            ScrollBars = ScrollBars.Both,
            Font = new Font("Consolas", 9f, FontStyle.Regular),
            BackColor = Color.White,
            Text = NormalizeNewLines(text)
        };
        dlg.Controls.Add(box);
        dlg.Shown += (s, e) => box.Select(0, 0);
        dlg.ShowDialog(this);
    }

    // =========================================================================
    // 7. HELPERS & CLEANUP
    // =========================================================================
    private void SetBusy(bool busy, string? status)
    {
        _busy = busy;
        UseWaitCursor = busy;
        _cmbFilter.Enabled = !busy;
        _btnRefresh.Enabled = !busy;
        _btnResolve.Enabled = !busy;
        _btnDelete.Enabled = !busy;
        _chkGroupErrors.Enabled = !busy;
        UpdateAutoFixButtons();
        if (busy && status != null) _lblSummary.Text = status;
    }

    private static DateTime ToLocal(DateTime dt) => dt.Kind == DateTimeKind.Utc ? dt.ToLocalTime() : dt;

    private static string NormalizeNewLines(string text) => text.Replace("\r\n", "\n").Replace("\n", Environment.NewLine);

    private static string SanitizeFileName(string name)
    {
        if (string.IsNullOrWhiteSpace(name)) return "attachment.bin";
        var invalid = Path.GetInvalidFileNameChars();
        var chars = name.Select(c => invalid.Contains(c) ? '_' : c).ToArray();
        string clean = new string(chars).Trim();
        return clean.Length == 0 ? "attachment.bin" : clean;
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _picPreview.Image = null;
        foreach (var img in _imageCache.Values)
        {
            try { img.Dispose(); } catch { }
        }
        _imageCache.Clear();
        _dataCache.Clear();
        _statusFont?.Dispose();
        _statusFont = null;
        base.OnFormClosed(e);
    }
}
#endif
