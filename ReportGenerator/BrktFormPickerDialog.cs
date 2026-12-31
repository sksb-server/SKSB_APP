namespace SKSB_App.ReportGenerator;

using System.Diagnostics;
using System.Text;
using ExcelDna.Integration;
using Timer = System.Windows.Forms.Timer;

public sealed class BrktFormPickerDialog : Form
{
    private static readonly Color Slate50 = Color.FromArgb(248, 250, 252);
    private static readonly Color Slate200 = Color.FromArgb(226, 232, 240);
    private static readonly Color Slate300 = Color.FromArgb(203, 213, 225);
    private static readonly Color Slate600 = Color.FromArgb(71, 85, 105);
    private static readonly Color Slate900 = Color.FromArgb(15, 23, 42);
    private static readonly Color Indigo50 = Color.FromArgb(238, 242, 255);
    private static readonly Color Indigo600 = Color.FromArgb(79, 70, 229);
    private static readonly Color Indigo700 = Color.FromArgb(67, 56, 202);

    private const string AllTeams = "All Teams";
    private const string Dash = "—";

    private static string CurrentUser => Environment.UserName;
    private static string CurrentMachine => Environment.MachineName;

    private readonly Func<List<BrktFormRecord>>? _reloadFunc;
    private List<BrktFormRecord> _all;
    private List<BrktFormRecord> _filtered = new();

    private Label _lblSubtitle = null!;
    private TextBox _txtSearch = null!;
    private ComboBox _cmbTeam = null!;
    private Button _btnRefresh = null!;
    private DataGridView _grid = null!;
    private Panel _viewer = null!;
    private Label _lblEmpty = null!;
    private Panel _detail = null!;
    private Label _lblId = null!;
    private Label _lblUsedTag = null!;
    private Label _lblRujukan = null!;
    private TableLayoutPanel _fields = null!;
    private Button _btnCopy = null!;
    private Button _btnExport = null!;
    private Button _btnCancel = null!;
    private Button _btnFill = null!;
    private Button _btnExportPenyata = null!;
    private Timer? _copyTimer;
    private bool _suppressFilter;

    public BrktFormRecord? SelectedRecord { get; private set; }

    public BrktFormPickerDialog(IReadOnlyList<BrktFormRecord> records, Func<List<BrktFormRecord>>? reloadFunc = null)
    {
        _all = (records ?? throw new ArgumentNullException(nameof(records))).ToList();
        _reloadFunc = reloadFunc;

        Text = "BRKT Forms — Picker & Viewer";
        AutoScaleMode = AutoScaleMode.None; // single scaling path: S(...) via DeviceDpi
        StartPosition = FormStartPosition.CenterParent;
        KeyPreview = true;
        ShowInTaskbar = false;
        BackColor = Slate50;
        ForeColor = Slate900;
        Font = new Font("Segoe UI", 9.5f, FontStyle.Regular, GraphicsUnit.Point);

        _ = Handle; // ensure DeviceDpi reflects the active monitor before calling S(...)
        var wa = GetWorkingArea();
        MinimumSize = new Size(Math.Min(S(800), wa.Width), Math.Min(S(500), wa.Height));
        ClientSize = new Size(
            Math.Min(S(1000), Math.Max(S(320), wa.Width - S(40))),
            Math.Min(S(620), Math.Max(S(240), wa.Height - S(60))));

        BuildLayout();
        PopulateTeams();
        ApplyFilter();
    }

    private int S(int px) => Math.Max(1, (int)Math.Round(px * DeviceDpi / 96f));

    private static Rectangle GetWorkingArea()
    {
        try { return Screen.FromPoint(Cursor.Position).WorkingArea; }
        catch { return Screen.PrimaryScreen?.WorkingArea ?? new Rectangle(0, 0, 1280, 720); }
    }

    private void BuildLayout()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3,
            Padding = new Padding(S(16), S(14), S(16), S(14)), BackColor = Slate50
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // Toolbar
        var toolbar = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 4, RowCount = 2,
            Margin = new Padding(0, 0, 0, S(10))
        };
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        toolbar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var title = new Label
        {
            Text = "Telegram BRKT Forms", AutoSize = true, ForeColor = Slate900,
            Font = new Font(Font.FontFamily, 13f, FontStyle.Bold, GraphicsUnit.Point)
        };
        _lblSubtitle = new Label { AutoSize = true, ForeColor = Slate600, Margin = new Padding(3, 0, 3, S(8)) };
        toolbar.Controls.Add(title, 0, 0);
        toolbar.SetColumnSpan(title, 4);
        toolbar.Controls.Add(_lblSubtitle, 0, 1);

        _txtSearch = new TextBox { Width = S(240), Margin = new Padding(3, 0, S(8), 0), BorderStyle = BorderStyle.FixedSingle };
        _txtSearch.TextChanged += (_, _) => ApplyFilter();
        _cmbTeam = new ComboBox { Width = S(140), DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, 0, S(8), 0) };
        _cmbTeam.SelectedIndexChanged += (_, _) => ApplyFilter();
        _btnRefresh = MakeButton("Refresh", false);
        _btnRefresh.Enabled = _reloadFunc != null;
        _btnRefresh.Click += (_, _) => DoRefresh();
        toolbar.Controls.Add(_txtSearch, 1, 1);
        toolbar.Controls.Add(_cmbTeam, 2, 1);
        toolbar.Controls.Add(_btnRefresh, 3, 1);
        root.Controls.Add(toolbar, 0, 0);

        // Split (defer Panel1MinSize/Panel2MinSize/SplitterDistance until laid out; default Width is 150px)
        var split = new SplitContainer
        {
            Dock = DockStyle.Fill, BackColor = Slate200, SplitterWidth = S(6),
            Panel1MinSize = 0, Panel2MinSize = 0
        };
        split.Panel1.BackColor = Slate50;
        split.Panel2.BackColor = Slate50;
        Shown += (_, _) =>
        {
            int min1 = S(300), min2 = S(300);
            if (split.Width >= min1 + min2 + split.SplitterWidth)
            {
                split.Panel1MinSize = min1;
                split.Panel2MinSize = min2;
                int max = split.Width - min2 - split.SplitterWidth;
                split.SplitterDistance = Math.Max(min1, Math.Min((int)(split.Width * 0.5), max));
            }
            OnSelectionChanged(); // recompute multiline field heights using laid-out width
        };

        _grid = BuildGrid();
        split.Panel1.Controls.Add(_grid);
        BuildViewer();
        split.Panel2.Padding = new Padding(S(8), 0, 0, 0);
        split.Panel2.Controls.Add(_viewer);
        root.Controls.Add(split, 0, 1);

        // Footer
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 5, RowCount = 1,
            Margin = new Padding(0, S(10), 0, 0)
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // Copy
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // Export Penyata
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f)); // spacer
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // Cancel
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // Fill
        _btnCopy = MakeButton("Copy Details", false);
        _btnCopy.Click += (_, _) => CopyDetails();
        // Archived: Export BRKT Form button hidden from UI (BRKT form is included inside Export Penyata).
        _btnExport = MakeButton("Export BRKT Form", false);
        _btnExport.Visible = false;
        _btnExport.Click += (_, _) => ExportSelectedForm();
        _btnExportPenyata = MakeButton("Export Penyata", false);
        _btnExportPenyata.Margin = new Padding(S(8), 0, 0, 0);
        _btnExportPenyata.Click += (_, _) => ExportSelectedPenyata();
        _btnCancel = MakeButton("Cancel", false);
        _btnCancel.DialogResult = DialogResult.Cancel;
        _btnFill = MakeButton("Fill Active Sheet", true);
        _btnFill.Click += (_, _) => ConfirmAndAccept(CurrentRecord());
        footer.Controls.Add(_btnCopy, 0, 0);
        footer.Controls.Add(_btnExportPenyata, 1, 0);
        footer.Controls.Add(_btnCancel, 3, 0);
        footer.Controls.Add(_btnFill, 4, 0);
        root.Controls.Add(footer, 0, 2);

        Controls.Add(root);
        CancelButton = _btnCancel;
        KeyDown += OnFormKeyDown;
    }

    private DataGridView BuildGrid()
    {
        var g = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoGenerateColumns = false,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            GridColor = Slate200,
            EnableHeadersVisualStyles = false,
            ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            ColumnHeadersHeight = S(34),
            RowTemplate = { Height = S(32) },
            ShowCellToolTips = true
        };
        g.ColumnHeadersDefaultCellStyle.BackColor = Slate200;
        g.ColumnHeadersDefaultCellStyle.ForeColor = Slate600;
        g.ColumnHeadersDefaultCellStyle.SelectionBackColor = Slate200;
        g.ColumnHeadersDefaultCellStyle.SelectionForeColor = Slate600;
        g.ColumnHeadersDefaultCellStyle.Font = new Font(Font, FontStyle.Bold);
        g.DefaultCellStyle.BackColor = Color.White;
        g.DefaultCellStyle.ForeColor = Slate900;
        g.DefaultCellStyle.SelectionBackColor = Indigo50;
        g.DefaultCellStyle.SelectionForeColor = Indigo700;
        g.DefaultCellStyle.Padding = new Padding(S(4), 0, S(4), 0);
        g.AlternatingRowsDefaultCellStyle.BackColor = Slate50;
        g.AlternatingRowsDefaultCellStyle.SelectionBackColor = Indigo50;
        g.AlternatingRowsDefaultCellStyle.SelectionForeColor = Indigo700;

        g.Columns.Add(new DataGridViewTextBoxColumn { Name = "colAktiviti", HeaderText = "Aktiviti ID", MinimumWidth = S(60), Width = S(140), SortMode = DataGridViewColumnSortMode.NotSortable });
        g.Columns.Add(new DataGridViewTextBoxColumn { Name = "colTeam", HeaderText = "Team", MinimumWidth = S(60), Width = S(90), SortMode = DataGridViewColumnSortMode.NotSortable });
        g.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDate", HeaderText = "Date", MinimumWidth = S(60), Width = S(105), SortMode = DataGridViewColumnSortMode.NotSortable });
        g.Columns.Add(new DataGridViewTextBoxColumn { Name = "colStatus", HeaderText = "Status", MinimumWidth = S(60), Width = S(120), SortMode = DataGridViewColumnSortMode.NotSortable });
        g.Columns.Add(new DataGridViewTextBoxColumn { Name = "colLokasi", HeaderText = "Lokasi", MinimumWidth = S(80), AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, SortMode = DataGridViewColumnSortMode.NotSortable });

        g.SelectionChanged += (_, _) => OnSelectionChanged();
        g.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0) ConfirmAndAccept(CurrentRecord());
        };
        return g;
    }

    private void BuildViewer()
    {
        _viewer = new Panel { Dock = DockStyle.Fill, BackColor = Slate50 };
        _lblEmpty = new Label
        {
            Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, ForeColor = Slate600,
            Text = "No BRKT forms match your filter.", Visible = false
        };

        _detail = new Panel
        {
            Dock = DockStyle.Fill, BackColor = Color.White, AutoScroll = true,
            BorderStyle = BorderStyle.FixedSingle,
            Padding = new Padding(S(14), S(14), S(14) + SystemInformation.VerticalScrollBarWidth, S(14))
        };

        var content = new TableLayoutPanel
        {
            Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, BackColor = Color.White
        };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var head = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0), BackColor = Color.White };
        _lblId = new Label
        {
            AutoSize = true, ForeColor = Slate900, Margin = new Padding(0, 0, 8, 0),
            Font = new Font(Font.FontFamily, 13f, FontStyle.Bold, GraphicsUnit.Point)
        };
        _lblUsedTag = new Label
        {
            AutoSize = true, BackColor = Slate200, ForeColor = Slate600, Padding = new Padding(6, 2, 6, 2),
            Margin = new Padding(0, 4, 0, 0), Font = new Font(Font, FontStyle.Bold), Visible = false
        };
        head.Controls.Add(_lblId);
        head.Controls.Add(_lblUsedTag);
        content.Controls.Add(head);

        _lblRujukan = new Label { AutoSize = true, ForeColor = Slate600, Margin = new Padding(0, S(2), 0, S(10)) };
        content.Controls.Add(_lblRujukan);

        _fields = new TableLayoutPanel
        {
            Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, BackColor = Color.White,
            Margin = new Padding(0)
        };
        _fields.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(135)));
        _fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        content.Controls.Add(_fields);

        var note = new Label
        {
            AutoSize = true, ForeColor = Slate600, Margin = new Padding(0, S(12), 0, 0),
            Font = new Font(Font.FontFamily, 8.5f, FontStyle.Italic, GraphicsUnit.Point),
            Text = "Highlighted cell badges (e.g. B1) will be auto-filled on the active sheet."
        };
        content.Controls.Add(note);

        _detail.Controls.Add(content);
        _viewer.Controls.Add(_detail);
        _viewer.Controls.Add(_lblEmpty);
    }

    private Button MakeButton(string text, bool primary)
    {
        var b = new Button
        {
            Text = text, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            MinimumSize = new Size(S(88), S(34)), Padding = new Padding(S(10), S(2), S(10), S(2)),
            FlatStyle = FlatStyle.Flat, UseVisualStyleBackColor = false,
            Margin = new Padding(S(4), 0, 0, 0), Cursor = Cursors.Hand
        };
        if (primary)
        {
            b.BackColor = Indigo600; b.ForeColor = Color.White;
            b.FlatAppearance.BorderColor = Indigo700;
            b.FlatAppearance.MouseOverBackColor = Indigo700;
        }
        else
        {
            b.BackColor = Color.White; b.ForeColor = Slate900;
            b.FlatAppearance.BorderColor = Slate300;
            b.FlatAppearance.MouseOverBackColor = Slate200;
        }
        return b;
    }

    // ----- Data -----

    private void PopulateTeams()
    {
        var previous = _cmbTeam.SelectedItem as string;
        _suppressFilter = true;
        try
        {
            _cmbTeam.Items.Clear();
            _cmbTeam.Items.Add(AllTeams);
            foreach (var t in _all.Select(r => r.Team?.Trim() ?? string.Empty)
                         .Where(t => t.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase)
                         .OrderBy(t => t, StringComparer.OrdinalIgnoreCase))
                _cmbTeam.Items.Add(t);
            int idx = previous != null ? _cmbTeam.Items.IndexOf(previous) : 0;
            _cmbTeam.SelectedIndex = idx >= 0 ? idx : 0;
        }
        finally { _suppressFilter = false; }
    }

    private static bool Contains(string? hay, string needle) =>
        hay != null && hay.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0;

    private void ApplyFilter()
    {
        if (_suppressFilter || _grid == null) return;
        var q = _txtSearch.Text.Trim();
        var team = _cmbTeam.SelectedItem as string;
        bool teamFilter = !string.IsNullOrEmpty(team) && team != AllTeams;
        var keep = CurrentRecord()?.Id;

        _filtered = _all.Where(r =>
        {
            if (teamFilter && !string.Equals(r.Team?.Trim(), team, StringComparison.OrdinalIgnoreCase)) return false;
            if (q.Length == 0) return true;
            return Contains(r.AktivitiId, q) || Contains(r.ProjectId, q) || Contains(r.Rujukan, q)
                || Contains(r.Team, q) || Contains(r.Lokasi, q) || Contains(r.NamaPengisi, q)
                || Contains(r.TarikhKerja?.ToString("yyyy-MM-dd"), q)
                || Contains(r.UsedByStatusTag(CurrentUser, CurrentMachine), q);
        }).ToList();

        _grid.SuspendLayout();
        try
        {
            _grid.Rows.Clear();
            foreach (var r in _filtered)
            {
                int i = _grid.Rows.Add(r.AktivitiId, r.Team,
                    r.TarikhKerja?.ToString("yyyy-MM-dd") ?? Dash,
                    r.UsedByStatusTag(CurrentUser, CurrentMachine), r.Lokasi);
                _grid.Rows[i].Cells[4].ToolTipText = r.Lokasi;
                var sc = _grid.Rows[i].Cells[3];
                if (r.IsUsedByOtherUser(CurrentUser, CurrentMachine))
                {
                    sc.Style.BackColor = Color.FromArgb(254, 243, 199);
                    sc.Style.ForeColor = Color.FromArgb(146, 64, 14);
                    sc.Style.SelectionBackColor = Color.FromArgb(253, 230, 138);
                    sc.Style.SelectionForeColor = Color.FromArgb(120, 53, 15);
                    sc.Style.Font = new Font(_grid.Font, FontStyle.Bold);
                    sc.ToolTipText = "Already used by:\n" + FormatUsagesForWarning(r);
                }
                else if (r.IsUsedByCurrentUser(CurrentUser, CurrentMachine))
                {
                    sc.Style.ForeColor = Slate600;
                    sc.ToolTipText = "Used by you";
                }
            }
            int sel = keep.HasValue ? _filtered.FindIndex(r => r.Id == keep.Value) : -1;
            if (sel < 0 && _filtered.Count > 0) sel = 0;
            _grid.ClearSelection();
            if (sel >= 0)
            {
                _grid.Rows[sel].Selected = true;
                _grid.CurrentCell = _grid.Rows[sel].Cells[0];
            }
        }
        finally { _grid.ResumeLayout(); }

        _lblSubtitle.Text = $"Showing {_filtered.Count} of {_all.Count} form(s)";
        OnSelectionChanged();
    }

    private BrktFormRecord? CurrentRecord()
    {
        if (_grid == null || _grid.SelectedRows.Count == 0) return null;
        int i = _grid.SelectedRows[0].Index;
        return i >= 0 && i < _filtered.Count ? _filtered[i] : null;
    }

    private void DoRefresh()
    {
        if (_reloadFunc == null) return;
        var old = Cursor;
        Cursor = Cursors.WaitCursor;
        try
        {
            var fresh = _reloadFunc();
            if (fresh != null && fresh.Count == 0 && !string.IsNullOrWhiteSpace(BrktFormRepository.LastError))
            {
                MessageBox.Show(this, "Could not load BRKT form submissions:\n\n" + BrktFormRepository.LastError,
                    "BRKT Forms", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (fresh != null) _all = fresh;
            PopulateTeams();
            ApplyFilter();
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormPickerDialog.Refresh", ex);
            MessageBox.Show(this, "Could not refresh: " + ex.Message, "BRKT Forms",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally { Cursor = old; }
    }

    // ----- Viewer -----

    private void OnSelectionChanged()
    {
        var r = CurrentRecord();
        SelectedRecord = r;
        _btnFill.Enabled = r != null;
        _btnCopy.Enabled = r != null;
        if (_btnExport.Text == "Export BRKT Form") _btnExport.Enabled = r != null;
        if (_btnExportPenyata.Text == "Export Penyata") _btnExportPenyata.Enabled = r != null;
        AcceptButton = r != null ? _btnFill : null;
        _detail.Visible = r != null;
        _lblEmpty.Visible = r == null;
        if (r != null) RenderDetails(r);
    }

    private void RenderDetails(BrktFormRecord r)
    {
        _lblId.Text = string.IsNullOrWhiteSpace(r.AktivitiId) ? Dash : r.AktivitiId;
        _lblUsedTag.Visible = r.Usages.Count > 0;
        if (r.IsUsedByOtherUser(CurrentUser, CurrentMachine))
        {
            _lblUsedTag.BackColor = Color.FromArgb(254, 243, 199);
            _lblUsedTag.ForeColor = Color.FromArgb(146, 64, 14);
            _lblUsedTag.Text = "Used by " + r.OtherUsersSummary(CurrentUser, CurrentMachine);
        }
        else
        {
            _lblUsedTag.BackColor = Slate200;
            _lblUsedTag.ForeColor = Slate600;
            _lblUsedTag.Text = "Used (you)";
        }
        _lblRujukan.Text = string.IsNullOrWhiteSpace(r.Rujukan) ? string.Empty : r.Rujukan;
        _lblRujukan.Visible = _lblRujukan.Text.Length > 0;

        _fields.SuspendLayout();
        try
        {
            foreach (Control c in _fields.Controls.Cast<Control>().ToList()) { _fields.Controls.Remove(c); c.Dispose(); }
            _fields.RowStyles.Clear();
            _fields.RowCount = 0;
            foreach (var f in BuildFields(r)) AddRow(f.Label, f.Value, f.Badge, f.Multiline);
        }
        finally { _fields.ResumeLayout(); }
    }

    private static string Or(string? s) => string.IsNullOrWhiteSpace(s) ? Dash : s.Trim();

    private static List<(string Label, string Value, string? Badge, bool Multiline)> BuildFields(BrktFormRecord r) => new()
    {
        ("Aktiviti ID", Or(r.AktivitiId), BrktAutoFiller.CellAktivitiId, false),
        ("Project ID", Or(r.ProjectId), null, false),
        ("Rujukan", Or(r.Rujukan), null, false),
        ("Team", Or(r.Team), BrktAutoFiller.CellTeam, false),
        ("Tarikh Kerja", r.TarikhKerja?.ToString("yyyy-MM-dd") ?? Dash, BrktAutoFiller.CellTarikh, false),
        ("Masa Tiba", Or(r.MasaTiba), null, false),
        ("Masa Mula Kerja", Or(r.MasaMulaKerja), BrktAutoFiller.CellMasaMula, false),
        ("Masa Siap Kerja", Or(r.MasaSiapKerja), BrktAutoFiller.CellMasaSiap, false),
        ("Lokasi", Or(r.Lokasi), BrktAutoFiller.CellLokasi, true),
        ("Nama Pengisi", Or(r.NamaPengisi), null, false),
        ("Used By", r.Usages.Count == 0 ? Dash
            : string.Join(", ", r.Usages.Select(u => $"{u.FormatDisplay(CurrentUser)} ({u.UsedAt:yyyy-MM-dd HH:mm})")), null, false),
        ("Submitted At", r.CreatedAt != default ? r.CreatedAt.ToString("yyyy-MM-dd HH:mm") : Dash, null, false)
    };

    private void AddRow(string label, string value, string? badge, bool multiline)
    {
        int row = _fields.RowCount;
        _fields.RowCount = row + 1;
        _fields.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        _fields.Controls.Add(new Label
        {
            Text = label, AutoSize = true, ForeColor = Slate600, Margin = new Padding(0, S(6), S(6), S(6))
        }, 0, row);

        Control valueCtl;
        if (multiline)
        {
            int colW = Math.Max(S(120), _detail.ClientSize.Width - _detail.Padding.Horizontal - S(135) - S(70));
            int textH = TextRenderer.MeasureText(value, Font, new Size(colW, int.MaxValue),
                TextFormatFlags.WordBreak | TextFormatFlags.NoPadding).Height;
            int maxH = Font.Height * 4;
            valueCtl = new TextBox
            {
                Text = value, ReadOnly = true, Multiline = true, WordWrap = true, BorderStyle = BorderStyle.None,
                BackColor = Color.White, ForeColor = Slate900,
                ScrollBars = textH > maxH ? ScrollBars.Vertical : ScrollBars.None,
                Dock = DockStyle.Fill, Height = Math.Min(Math.Max(textH, Font.Height), maxH) + S(8),
                Margin = new Padding(0, S(6), S(6), S(6)), TabStop = false
            };
        }
        else
        {
            valueCtl = new Label
            {
                Text = value, AutoSize = true, ForeColor = Slate900, Margin = new Padding(0, S(6), S(6), S(6)),
                MaximumSize = new Size(2000, 0)
            };
        }
        _fields.Controls.Add(valueCtl, 1, row);

        if (badge != null)
        {
            _fields.Controls.Add(new Label
            {
                Text = badge, AutoSize = true, BackColor = Indigo50, ForeColor = Indigo700,
                Padding = new Padding(S(5), S(1), S(5), S(1)), Margin = new Padding(0, S(6), 0, S(6)),
                Font = new Font(Font.FontFamily, 8.5f, FontStyle.Bold, GraphicsUnit.Point)
            }, 2, row);
        }
    }

    // ----- Actions -----

    private void CopyDetails()
    {
        var r = CurrentRecord();
        if (r == null) return;
        var sb = new StringBuilder();
        sb.AppendLine(Or(r.AktivitiId));
        foreach (var f in BuildFields(r)) sb.AppendLine($"{f.Label}: {f.Value}");
        try
        {
            Clipboard.SetText(sb.ToString());
            _btnCopy.Text = "Copied";
            _copyTimer ??= new Timer { Interval = 1500 };
            _copyTimer.Tick -= ResetCopyText;
            _copyTimer.Tick += ResetCopyText;
            _copyTimer.Stop();
            _copyTimer.Start();
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormPickerDialog.Copy", ex);
            _btnCopy.Text = "Copy failed";
        }
    }

    private async void ExportSelectedForm()
    {
        var r = CurrentRecord();
        if (r == null) return;

        const string Title = "Export BRKT Form";
        using var sfd = new SaveFileDialog
        {
            Title = Title, Filter = "PDF Document (*.pdf)|*.pdf", DefaultExt = "pdf", AddExtension = true,
            FileName = BrktFormPdfExporter.BuildDefaultFileName(r) + ".pdf"
        };
        if (sfd.ShowDialog(this) != DialogResult.OK) return;

        string? tempDir = null;
        bool handedOff = false;
        SetExporting(true);
        try
        {
            var full = await Task.Run(() => BrktFormRepository.LoadFullSubmission(r.Id));
            if (IsDisposed) return;
            if (full == null)
            {
                MessageBox.Show(this, BrktFormRepository.LastError ?? "Could not load full BRKT form details.",
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            tempDir = Path.Combine(Path.GetTempPath(), "SKSB_Brkt_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            var tempPdf = Path.Combine(tempDir, BrktFormPdfExporter.BuildDefaultFileName(r) + ".pdf");
            await BrktFormPdfExporter.ExportToPdfAsync(BrktFormHtmlRenderer.Render(full), tempPdf, this);
            if (IsDisposed) return;

            File.Copy(tempPdf, sfd.FileName, true);
            string uploadDir = tempDir;
            handedOff = true; // background task now owns tempDir
            _ = Task.Run(() => SilentUploadToOneDriveAsync(r, uploadDir, tempPdf, "03_Reports"));

            var open = MessageBox.Show(this, $"BRKT form exported to:\n{sfd.FileName}\n\nOpen it now?",
                Title, MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (open == DialogResult.Yes)
                TryOpenExportedFile(sfd.FileName, Title);
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormPickerDialog.Export", ex);
            if (!IsDisposed)
                MessageBox.Show(this, "Could not export BRKT form:\n" + ex.Message, Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            if (!handedOff) TryDeleteDir(tempDir);
            SetExporting(false);
        }
    }

    private async void ExportSelectedPenyata()
    {
        var r = CurrentRecord();
        if (r == null) return;
        const string Title = "Export Penyata";
        var template = PenyataExporter.TryMatchTemplateForTeam(r.Team) ?? PromptPenyataTemplate(r.Team);
        if (template == null) return;
        using var sfd = new SaveFileDialog
        {
            Title = Title, Filter = "Excel Macro-Enabled Workbook (*.xlsm)|*.xlsm", DefaultExt = "xlsm", AddExtension = true,
            FileName = PenyataExporter.BuildDefaultFileName(r, template)
        };
        if (sfd.ShowDialog(this) != DialogResult.OK) return;

        string? tempDir = null;
        bool handedOff = false;
        SetExporting(true);
        try
        {
            var full = await Task.Run(() => BrktFormRepository.LoadFullSubmission(r.Id));
            if (IsDisposed) return;
            if (full == null)
            {
                MessageBox.Show(this, BrktFormRepository.LastError ?? "Could not load full BRKT form details.",
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            tempDir = Path.Combine(Path.GetTempPath(), "SKSB_Penyata_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            var tempXlsm = Path.Combine(tempDir, PenyataExporter.BuildDefaultFileName(r, template));
            PenyataExporter.ExportToXlsm(full, template, tempXlsm); // Excel COM on the UI (STA) thread
            if (IsDisposed) return;

            File.Copy(tempXlsm, sfd.FileName, true);
            string uploadDir = tempDir;
            handedOff = true; // background task now owns tempDir
            _ = Task.Run(() => SilentUploadToOneDriveAsync(r, uploadDir, tempXlsm, "05_Claims"));

            var open = MessageBox.Show(this, $"Penyata exported to:\n{sfd.FileName}\n\nOpen it now?",
                Title, MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (open == DialogResult.Yes)
            {
                string pathToOpen = sfd.FileName;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { ((dynamic)ExcelDnaUtil.Application).Workbooks.Open(pathToOpen); }
                    catch (Exception ex)
                    {
                        Logger.LogException("BrktFormPickerDialog.OpenPenyata", ex);
                        MessageBox.Show(new ExcelWindowOwner(), $"File was saved to:\n{pathToOpen}\n\nCould not open it automatically:\n{ex.Message}",
                            Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                });
                DialogResult = DialogResult.Cancel;
                Close();
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormPickerDialog.ExportPenyata", ex);
            if (!IsDisposed)
                MessageBox.Show(this, "Could not export Penyata:\n" + ex.Message, Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            if (!handedOff) TryDeleteDir(tempDir);
            SetExporting(false);
        }
    }

    private PenyataTemplateOption? PromptPenyataTemplate(string? team)
    {
        using var dlg = new Form
        {
            Text = "Select Penyata Template", StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog, MinimizeBox = false, MaximizeBox = false,
            ShowInTaskbar = false, AutoScaleMode = AutoScaleMode.None, BackColor = Slate50, ForeColor = Slate900,
            Font = Font
        };
        var lbl = new Label
        {
            Left = S(16), Top = S(14), AutoSize = true, MaximumSize = new Size(S(348), 0), Font = Font,
            Text = $"The form's team (\"{(string.IsNullOrWhiteSpace(team) ? "(blank)" : team.Trim())}\") did not match a known Penyata template.\nChoose the template to use:"
        };
        var cmb = new ComboBox
        {
            Left = S(16), Width = S(348), DropDownStyle = ComboBoxStyle.DropDownList, Font = Font
        };
        foreach (var t in PenyataExporter.Templates) cmb.Items.Add(t);
        cmb.SelectedIndex = 0;
        var btnExport = MakeButton("Export", true);
        btnExport.DialogResult = DialogResult.OK;
        var btnCancel = MakeButton("Cancel", false);
        btnCancel.DialogResult = DialogResult.Cancel;
        dlg.Controls.AddRange(new Control[] { lbl, cmb, btnCancel, btnExport });
        cmb.Top = lbl.Top + lbl.PreferredSize.Height + S(10);
        var buttonTop = cmb.Top + cmb.PreferredSize.Height + S(14);
        btnExport.Location = new Point(S(364) - btnExport.PreferredSize.Width, buttonTop);
        btnCancel.Location = new Point(btnExport.Left - S(8) - btnCancel.PreferredSize.Width, buttonTop);
        dlg.ClientSize = new Size(S(380), btnExport.Bottom + S(14));
        dlg.AcceptButton = btnExport;
        dlg.CancelButton = btnCancel;
        return dlg.ShowDialog(this) == DialogResult.OK ? cmb.SelectedItem as PenyataTemplateOption : null;
    }

    private void SetExporting(bool busy)
    {
        if (IsDisposed) return;
        bool has = CurrentRecord() != null;
        _btnExport.Enabled = !busy && has;
        _btnExportPenyata.Enabled = !busy && has;
        Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
    }

    private void TryOpenExportedFile(string path, string title)
    {
        try
        {
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormPickerDialog.OpenExportedFile", ex);
            if (!IsDisposed)
                MessageBox.Show(this, $"File was saved to:\n{path}\n\nCould not open it automatically:\n{ex.Message}",
                    title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    /// <summary>Silently uploads a copy of the export to OneDrive in the background. Never shows UI, never throws; owns and deletes tempDir.</summary>
    private static async Task SilentUploadToOneDriveAsync(BrktFormRecord r, string tempDir, string tempFile, string subFolder)
    {
        try
        {
            var (ok, rel, err) = await BrktOneDriveUploader.UploadExportAsync(r, tempFile, subFolder);
            if (ok) Logger.Log($"Background OneDrive upload succeeded: {rel}");
            else Logger.Log($"Background OneDrive upload failed ({err ?? "unknown error"}): {tempFile}");
        }
        catch (Exception ex)
        {
            try { Logger.LogException("BrktFormPickerDialog.SilentUpload", ex); } catch { }
        }
        finally
        {
            TryDeleteDir(tempDir);
        }
    }

    private static void TryDeleteDir(string? dir)
    {
        try { if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) Directory.Delete(dir, true); } catch { }
    }

    private static string FormatUsagesForWarning(BrktFormRecord r) =>
        string.Join("\n", r.Usages
            .Where(u => !(string.Equals(u.UsedBy, CurrentUser, StringComparison.OrdinalIgnoreCase)
                          && string.Equals(u.MachineName, CurrentMachine, StringComparison.OrdinalIgnoreCase)))
            .Select(u => $"• {u.UsedBy}" + (string.IsNullOrEmpty(u.MachineName) ? "" : $" ({u.MachineName})")
                         + $" — {u.UsedAt:yyyy-MM-dd HH:mm}"));

    private void ConfirmAndAccept(BrktFormRecord? record)
    {
        if (record == null) return;
        if (record.IsUsedByOtherUser(CurrentUser, CurrentMachine))
        {
            var res = MessageBox.Show(this,
                $"This BRKT form ({Or(record.AktivitiId)}) has already been used by:\n\n{FormatUsagesForWarning(record)}\n\nDo you still want to fill the active sheet with it?",
                "BRKT Form Already Used", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (res != DialogResult.Yes) return;
        }
        SelectedRecord = record;
        DialogResult = DialogResult.OK;
        Close();
    }

    private void ResetCopyText(object? sender, EventArgs e)
    {
        _copyTimer?.Stop();
        _btnCopy.Text = "Copy Details";
    }

    private void OnFormKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Control && e.KeyCode == Keys.F)
        {
            _txtSearch.Focus();
            _txtSearch.SelectAll();
            e.Handled = true;
            e.SuppressKeyPress = true;
        }
        else if (e.KeyCode == Keys.Escape)
        {
            DialogResult = DialogResult.Cancel;
            e.Handled = true;
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _copyTimer?.Dispose();
        base.Dispose(disposing);
    }
}
