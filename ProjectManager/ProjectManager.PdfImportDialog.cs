namespace SKSB_App.ProjectManager;

using System.Diagnostics;
using System.Globalization;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.Types;

/// <summary>
/// Review / edit one grouped project bundle (N of M) before it is inserted into General / Internal Projects.
/// OK = accept, Ignore = skip this project, Cancel = cancel the remaining projects.
/// A duplicate conflict (existing project or earlier accepted project of this session) blocks Accept.
/// </summary>
internal sealed class ProjectPdfImportDialog : Form
{
    private static readonly Color Slate900 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate600 = Color.FromArgb(71, 85, 105);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color AmberText = Color.FromArgb(146, 64, 14);
    private static readonly Color AmberBack = Color.FromArgb(254, 243, 199);
    private static readonly Color RedText = Color.FromArgb(153, 27, 27);
    private static readonly Color RedBack = Color.FromArgb(254, 226, 226);

    private const int ContentWidth = 660;
    private const int LabelWidth = 150;

    private static readonly ProjectCategory[] Categories =
        { ProjectCategory.iJob, ProjectCategory.MWO, ProjectCategory.PVT, ProjectCategory.Other, ProjectCategory.Internal };

    private static readonly FolderItem[] Folders =
    {
        new("Award / PO", ProjectFileCategory.Letter),
        new("Project Report", ProjectFileCategory.Report),
        new("Technical & HSE", ProjectFileCategory.TechnicalHse),
        new("Other Files", ProjectFileCategory.Other)
    };

    private readonly ProjectPdfImportResult _result;
    private readonly WorkbookImportContext _ctx;
    private readonly IReadOnlyList<ProjectRecord> _batchAccepted;
    private readonly Action<ProjectImportFileItem>? _onSplitFile;

    private readonly Label _subtitle;
    private readonly ComboBox _category;
    private readonly TextBox _code;
    private readonly TextBox _name;
    private readonly TextBox _reference;
    private readonly string _initialReferenceNo = string.Empty;
    private readonly string _initialReferenceNoSource = string.Empty;
    private readonly CheckedListBox _types;
    private readonly ComboBox _priority;
    private readonly TextBox _status;
    private readonly ComboBox _company;
    private readonly ComboBox _sqlProject;
    private readonly ComboBox _pic;
    private readonly ComboBox _district;
    private readonly TextBox _address;
    private readonly DateTimePicker _start;
    private readonly DateTimePicker _end;
    private readonly TextBox _promised;
    private readonly TextBox _estimated;
    private readonly TextBox _remarks;

    private readonly ListView _files;
    private readonly ComboBox _fileFolder;
    private readonly Button _btnPreview;
    private readonly Button _btnRemove;
    private readonly Button _btnSplit;
    private readonly Button _btnOk;

    private readonly Panel _conflictPanel;
    private readonly Label _conflictHeader;
    private readonly TableLayoutPanel _conflictGrid;
    private readonly Label _conflictHint;

    private bool _hasConflict;
    private bool _loading = true;
    private bool _settingCode;
    private bool _codeManual;
    private string _autoCode;
    private readonly HashSet<string> _checkedTypes = new(StringComparer.OrdinalIgnoreCase);

    public ProjectPdfImportDialog(ProjectPdfImportResult result, WorkbookImportContext ctx,
        IReadOnlyList<ProjectRecord> batchAccepted, int index, int totalCount, Action<ProjectImportFileItem>? onSplitFile = null)
    {
        _result = result;
        _ctx = ctx;
        _batchAccepted = batchAccepted;
        _onSplitFile = onSplitFile;
        var rec = result.Record;
        var d = rec.ProjectDetails;
        _autoCode = (rec.ProjectCode ?? string.Empty).Trim();

        SuspendLayout();
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = totalCount > 1 ? $"Import Project Files ({index} of {totalCount})" : "Import Project Files";
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9f);
        ClientSize = new Size(ContentWidth + 70, 860);

        // ---- Scrollable body + fixed bottom button bar ----
        var body = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(20, 16, 20, 8) };
        var stack = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Location = new Point(20, 16),
            Margin = Padding.Empty
        };
        body.Controls.Add(stack);

        var bar = new Panel { Dock = DockStyle.Bottom, Height = 56, Padding = new Padding(20, 10, 20, 10), BackColor = Color.FromArgb(248, 250, 252) };
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
        _btnOk = new Button { Text = index >= totalCount ? "Accept & Finish" : "Accept & Next", AutoSize = true, MinimumSize = new Size(120, 30) };
        var btnSkip = new Button { Text = "Skip", AutoSize = true, MinimumSize = new Size(90, 30), DialogResult = DialogResult.Ignore };
        buttons.Controls.Add(_btnOk);
        buttons.Controls.Add(btnSkip);
        if (totalCount > 1)
            buttons.Controls.Add(new Button { Text = "Cancel Remaining", AutoSize = true, MinimumSize = new Size(120, 30), DialogResult = DialogResult.Cancel });
        bar.Controls.Add(buttons);

        // ---- Header ----
        stack.Controls.Add(new Label
        {
            Text = totalCount > 1 ? $"Review Project {index} of {totalCount}" : "Review Project",
            Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4)
        });
        _subtitle = new Label { ForeColor = Slate500, AutoSize = true, MaximumSize = new Size(ContentWidth, 0), Margin = new Padding(0, 0, 0, 12) };
        stack.Controls.Add(_subtitle);

        if (result.GroupingNotes.Count > 0)
        {
            stack.Controls.Add(MakeBanner("Grouped automatically:\n" + string.Join("\n", result.GroupingNotes.Select(w => "•  " + w)),
                Slate600, Color.FromArgb(241, 245, 249)));
        }
        if (result.Warnings.Count > 0)
        {
            stack.Controls.Add(MakeBanner("Please review:\n" + string.Join("\n", result.Warnings.Select(w => "•  " + w)), AmberText, AmberBack));
        }

        // ---- Attached files ----
        stack.Controls.Add(new Label
        {
            Text = "Attached Files",
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4)
        });
        _files = new ListView
        {
            View = View.Details,
            FullRowSelect = true,
            MultiSelect = false,
            HideSelection = false,
            Width = ContentWidth,
            Height = 96,
            Margin = new Padding(0, 0, 0, 6)
        };
        _files.Columns.Add("File Name", 250);
        _files.Columns.Add("Folder", 120);
        _files.Columns.Add("Note", ContentWidth - 250 - 120 - 24);
        stack.Controls.Add(_files);

        var fileButtons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            MaximumSize = new Size(ContentWidth, 0),
            Margin = new Padding(0, 0, 0, 12)
        };
        _btnPreview = MakeButton("Preview");
        var btnAdd = MakeButton("+ Add File…");
        _btnRemove = MakeButton("Remove");
        _btnSplit = MakeButton("Split to New Project");
        _fileFolder = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 130, Margin = new Padding(8, 3, 0, 0) };
        _fileFolder.Items.AddRange(Folders.Cast<object>().ToArray());
        fileButtons.Controls.AddRange(new Control[] { _btnPreview, btnAdd, _btnRemove, _btnSplit, _fileFolder });
        stack.Controls.Add(fileButtons);

        // ---- Conflict panel (hidden until a duplicate is found) ----
        _conflictPanel = new Panel
        {
            Width = ContentWidth,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = RedBack,
            BorderStyle = BorderStyle.FixedSingle,
            Padding = new Padding(10, 8, 10, 8),
            Margin = new Padding(0, 0, 0, 12),
            Visible = false
        };
        _conflictGrid = new TableLayoutPanel { ColumnCount = 3, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Top };
        _conflictGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        _conflictGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 240));
        _conflictGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 240));
        _conflictHeader = new Label
        {
            ForeColor = RedText,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            AutoSize = true,
            MaximumSize = new Size(ContentWidth - 30, 0),
            Dock = DockStyle.Top,
            Padding = new Padding(0, 0, 0, 6)
        };
        _conflictPanel.Controls.Add(_conflictGrid);
        _conflictPanel.Controls.Add(_conflictHeader);
        stack.Controls.Add(_conflictPanel);

        // ---- Editable fields ----
        var grid = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 0, 0, 12) };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, LabelWidth));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, ContentWidth - LabelWidth));
        const int fieldWidth = ContentWidth - LabelWidth - 10;

        void AddRow(string label, Control field)
        {
            var lbl = new Label { Text = label, ForeColor = Slate600, AutoSize = true, Anchor = AnchorStyles.Left | AnchorStyles.Top, Margin = new Padding(0, 9, 8, 6) };
            if (ReferenceEquals(field, _company)) _companyLabel = lbl;
            else if (ReferenceEquals(field, _sqlProject)) _sqlProjectLabel = lbl;
            grid.Controls.Add(lbl);
            field.Width = fieldWidth;
            field.Margin = new Padding(0, 3, 0, 3);
            grid.Controls.Add(field);
        }
        static ComboBox EnumCombo<TEnum>(TEnum selected, bool blankForNone = false) where TEnum : struct, Enum
        {
            var cb = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            if (blankForNone) cb.Items.Add(string.Empty);
            foreach (string n in Enum.GetNames<TEnum>().Where(n => n != "None")) cb.Items.Add(n);
            string sel = selected.ToString();
            cb.SelectedItem = cb.Items.Cast<string>().FirstOrDefault(i => i == sel) ?? (blankForNone ? string.Empty : null);
            if (cb.SelectedIndex < 0 && cb.Items.Count > 0) cb.SelectedIndex = 0;
            return cb;
        }

        _category = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        foreach (var c in Categories) _category.Items.Add(c.ToString());
        _category.SelectedItem = Categories.Contains(rec.Category) ? rec.Category.ToString() : ProjectCategory.Other.ToString();
        AddRow("Category *", _category);

        _code = new TextBox { Text = _autoCode };
        AddRow("Project Code *", _code);
        _name = new TextBox { Text = d.ProjectName };
        AddRow("Project Name *", _name);
        _initialReferenceNo = d.ReferenceNo ?? string.Empty;
        _initialReferenceNoSource = d.ReferenceNoSource ?? string.Empty;
        _reference = new TextBox { Text = d.ReferenceNo };
        AddRow("Reference No", _reference);

        _types = new CheckedListBox { CheckOnClick = true, IntegralHeight = false, Height = 116, MultiColumn = false };
        foreach (var t in d.ProjectType) _checkedTypes.Add(t.ToString());
        AddRow("Project Type *", _types);

        _priority = EnumCombo(d.Priority);
        AddRow("Priority", _priority);
        _status = new TextBox { ReadOnly = true, TabStop = false, Text = "Auto-evaluated on upload" };
        AddRow("Status", _status);

        _company = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
        foreach (var c in ctx.Companies.Where(c => c.CompanyID > 0).OrderBy(c => c.CompanyID))
            _company.Items.Add(new CompanyItem(c.CompanyID, string.IsNullOrWhiteSpace(c.ShortCompanyName) ? c.LegalCompanyName : c.ShortCompanyName, c.DefaultSqlAccountProject ?? string.Empty));
        var companyItem = _company.Items.Cast<CompanyItem>().FirstOrDefault(c => c.Id == d.CompanyID);
        if (companyItem != null) _company.SelectedItem = companyItem; else _company.Text = d.CompanyName;
        AddRow("Company", _company);

        _sqlProject = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
        _sqlProject.Items.AddRange(ctx.SqlAccountProjectCodes.Cast<object>().ToArray());
        _sqlProject.Text = d.SqlAccountProjectCode;
        AddRow("SQL Account Project", _sqlProject);

        _pic = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        _pic.Items.Add(new StaffItem(0, string.Empty));
        foreach (var s in ctx.Staff.Where(s => s.StaffID > 0).OrderBy(s => s.StaffID))
            _pic.Items.Add(new StaffItem(s.StaffID, s.StaffDetails.StaffShortName));
        _pic.SelectedItem = _pic.Items.Cast<StaffItem>().FirstOrDefault(s => s.Id == (d.StaffID ?? 0)) ?? _pic.Items[0];
        AddRow("PIC", _pic);

        _district = EnumCombo(d.District, blankForNone: true);
        AddRow("District", _district);
        _address = new TextBox { Text = d.Address };
        AddRow("Address", _address);

        _start = MakePicker(d.StartDate);
        AddRow("Start Date *", _start);
        _end = MakePicker(d.TargetEndDate);
        AddRow("Target End Date *", _end);

        _promised = new TextBox { Text = Money(d.PromisedReturn), TextAlign = HorizontalAlignment.Right };
        AddRow("Promised Return", _promised);
        _estimated = new TextBox { Text = Money(d.EstimatedCost), TextAlign = HorizontalAlignment.Right };
        AddRow("Estimated Cost", _estimated);
        _remarks = new TextBox { Text = d.Remarks };
        AddRow("Remarks", _remarks);
        stack.Controls.Add(grid);

        _conflictHint = new Label
        {
            Text = "Resolve the conflict (edit conflicting fields) or click Skip to continue.",
            ForeColor = RedText,
            AutoSize = true,
            MaximumSize = new Size(ContentWidth, 0),
            Margin = new Padding(0, 0, 0, 8),
            Visible = false
        };
        stack.Controls.Add(_conflictHint);

        // Dock order: Fill first, then the bottom bar.
        Controls.Add(body);
        Controls.Add(bar);
        AcceptButton = _btnOk;
        CancelButton = btnSkip;
        _btnOk.Click += (_, _) => OnOk();

        // ---- Wiring ----
        RefreshFiles();
        _files.SelectedIndexChanged += (_, _) => UpdateFileButtons();
        _files.DoubleClick += (_, _) => PreviewSelected();
        _btnPreview.Click += (_, _) => PreviewSelected();
        btnAdd.Click += (_, _) => AddFiles();
        _btnRemove.Click += (_, _) => RemoveSelected();
        _btnSplit.Click += (_, _) => SplitSelected();
        _fileFolder.SelectionChangeCommitted += (_, _) =>
        {
            if (SelectedFile() is { } f && _fileFolder.SelectedItem is FolderItem fi)
            {
                f.FileCategory = fi.Value;
                RefreshFiles(_result.Files.IndexOf(f));
            }
        };

        _code.TextChanged += (_, _) => { if (!_settingCode) _codeManual = true; CheckConflict(); };
        _name.TextChanged += (_, _) => CheckConflict();
        _reference.TextChanged += (_, _) => CheckConflict();
        _start.ValueChanged += (_, _) => CheckConflict();
        _category.SelectedIndexChanged += (_, _) => OnCategoryChanged();
        _company.SelectedIndexChanged += (_, _) => OnCompanyChanged();
        _company.TextChanged += (_, _) => CheckConflict();
        _types.ItemCheck += (_, e) =>
        {
            if (_loading || e.Index < 0 || e.Index >= _types.Items.Count) return;
            string n = (string)_types.Items[e.Index];
            if (e.NewValue == CheckState.Checked) _checkedTypes.Add(n); else _checkedTypes.Remove(n);
        };

        RefreshTypeList();
        ApplyCategoryState(initial: true);
        _loading = false;
        CheckConflict();

        Load += (_, _) =>
        {
            // Never clip on small screens: cap the height to the working area; the body panel scrolls.
            var wa = Screen.FromControl(this).WorkingArea;
            if (Height > wa.Height - 20) Height = wa.Height - 20;
            if (Width > wa.Width - 20) Width = wa.Width - 20;
            CenterToScreen();
        };

        ResumeLayout(true);
    }

    internal sealed record FolderItem(string Label, string Value)
    {
        public override string ToString() => Label;
    }

    internal sealed record CompanyItem(long Id, string Name, string DefaultSql)
    {
        public override string ToString() => $"{Id} - {Name}";
    }

    internal sealed record StaffItem(long Id, string Name)
    {
        public override string ToString() => Id > 0 ? $"{Id} - {Name}" : string.Empty;
    }

    // -------------------------------------------------------------------------
    // Small helpers
    // -------------------------------------------------------------------------
    private static Label MakeBanner(string text, Color fore, Color back) => new()
    {
        Text = text,
        ForeColor = fore,
        BackColor = back,
        BorderStyle = BorderStyle.FixedSingle,
        AutoSize = true,
        MinimumSize = new Size(ContentWidth, 0),
        MaximumSize = new Size(ContentWidth, 0),
        Padding = new Padding(10, 8, 10, 8),
        Margin = new Padding(0, 0, 0, 12)
    };

    private static Button MakeButton(string text) =>
        new() { Text = text, AutoSize = true, MinimumSize = new Size(80, 28), Margin = new Padding(0, 0, 8, 4) };

    private static DateTimePicker MakePicker(DateOnly value)
    {
        var p = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd MMM yyyy" };
        var dt = value.ToDateTime(TimeOnly.MinValue);
        if (dt >= p.MinDate && dt <= p.MaxDate) p.Value = dt;
        return p;
    }

    private static string Money(decimal v) => v.ToString("0.00", CultureInfo.InvariantCulture);

    private static bool TryMoney(string text, out decimal value)
    {
        string s = (text ?? string.Empty).Replace(",", string.Empty).Replace("RM", string.Empty, StringComparison.OrdinalIgnoreCase).Trim();
        if (s.Length == 0) { value = 0m; return true; }
        return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out value);
    }

    private ProjectCategory SelectedCategory =>
        Enum.TryParse<ProjectCategory>(_category.SelectedItem as string, ignoreCase: true, out var c) ? c : ProjectCategory.Other;

    private bool IsInternal => SelectedCategory == ProjectCategory.Internal;

    private CompanyItem? ResolveCompany()
    {
        string text = _company.Text.Trim();
        if (text.Length == 0) return null;
        var items = _company.Items.Cast<CompanyItem>().ToList();
        return items.FirstOrDefault(c => string.Equals(c.ToString(), text, StringComparison.OrdinalIgnoreCase))
            ?? items.FirstOrDefault(c => string.Equals(c.Name, text, StringComparison.OrdinalIgnoreCase))
            ?? (long.TryParse(text, out long id) ? items.FirstOrDefault(c => c.Id == id) : null);
    }

    // -------------------------------------------------------------------------
    // Category / company behaviour
    // -------------------------------------------------------------------------
    private void RefreshTypeList()
    {
        var names = IsInternal
            ? Enum.GetNames<InternalProjectType>()
            : Enum.GetNames<GeneralProjectType>();
        bool wasLoading = _loading;
        _loading = true;
        _types.BeginUpdate();
        _types.Items.Clear();
        foreach (string n in names.Where(n => n != "None"))
            _types.Items.Add(n, _checkedTypes.Contains(n));
        _types.EndUpdate();
        _loading = wasLoading;
    }

    private void OnCategoryChanged()
    {
        if (_loading) return;
        ApplyCategoryState(initial: false);
        CheckConflict();
    }

    private Label? _companyLabel;
    private Label? _sqlProjectLabel;

    private void ApplyCategoryState(bool initial)
    {
        var cat = SelectedCategory;
        bool internalCat = cat == ProjectCategory.Internal;

        _subtitle.Text = $"Target: {(internalCat ? SheetMapper.InternalSheet.DefaultSheetName : SheetMapper.GeneralSheet.DefaultSheetName)}"
                         + $"  •  {(string.IsNullOrWhiteSpace(_result.DocumentType) ? "Unknown document" : _result.DocumentType)}";

        if (!initial)
        {
            RefreshTypeList();

            RegenerateAutoCode();
        }

        _company.Enabled = !internalCat;
        _promised.Enabled = !internalCat;
        _sqlProject.Enabled = !internalCat;
        if (_companyLabel != null) _companyLabel.Text = internalCat ? "Company" : "Company *";
        if (_sqlProjectLabel != null) _sqlProjectLabel.Text = internalCat ? "SQL Account Project" : "SQL Account Project *";
        if (internalCat)
        {
            _company.SelectedIndex = -1;
            _company.Text = string.Empty;
            _promised.Text = Money(0m);
        }
        if (!initial) UpdateDefaultSql();
        else if (internalCat) _sqlProject.Text = "----";
    }

    /// <summary>Regenerate the auto Project Code unless the user typed a custom one.</summary>
    private void RegenerateAutoCode()
    {
        if (_codeManual) return;
        _ctx.KnownProjectCodes.Remove(_autoCode.ToUpperInvariant());
        string next = SheetMapper.NextProjectCodeFor(SelectedCategory, _ctx.KnownProjectCodes, _name.Text.Trim(),
            DateOnly.FromDateTime(_start.Value.Date), ResolveCompany()?.Name);
        _ctx.KnownProjectCodes.Add(next.ToUpperInvariant());
        _autoCode = next;
        _settingCode = true;
        _code.Text = next;
        _settingCode = false;
    }

    private void OnCompanyChanged()
    {
        if (_loading) return;
        if (SheetMapper.UsesCompanyInCode(SelectedCategory)) RegenerateAutoCode();
        if (SelectedCategory == ProjectCategory.iJob) UpdateDefaultSql();
        CheckConflict();
    }

    private void UpdateDefaultSql()
    {
        var company = ResolveCompany();
        var probe = company == null ? null : new CompanyRecord { CompanyID = company.Id, DefaultSqlAccountProject = company.DefaultSql };
        string sql = SheetMapper.DefaultSqlAccountProjectFor(SelectedCategory, probe);
        if (sql.Length > 0 || SelectedCategory != ProjectCategory.iJob) _sqlProject.Text = sql;
    }

    // -------------------------------------------------------------------------
    // Attached files
    // -------------------------------------------------------------------------
    private ProjectImportFileItem? SelectedFile() =>
        _files.SelectedIndices.Count == 1 && _files.SelectedIndices[0] < _result.Files.Count ? _result.Files[_files.SelectedIndices[0]] : null;

    private static string FolderLabel(string category) =>
        Folders.FirstOrDefault(f => f.Value == category)?.Label ?? "Other Files";

    private void RefreshFiles(int select = -1)
    {
        _files.BeginUpdate();
        _files.Items.Clear();
        for (int i = 0; i < _result.Files.Count; i++)
        {
            var f = _result.Files[i];
            string note = i == 0 ? "Primary (supplies project fields)" : f.GroupReason;
            _files.Items.Add(new ListViewItem(new[] { f.FileName, FolderLabel(f.FileCategory), note }));
        }
        _files.EndUpdate();
        if (select >= 0 && select < _files.Items.Count) _files.Items[select].Selected = true;
        UpdateFileButtons();
    }

    private void UpdateFileButtons()
    {
        var f = SelectedFile();
        _btnPreview.Enabled = f != null;
        _btnRemove.Enabled = f != null && _result.Files.Count > 1;
        _btnSplit.Enabled = f != null && _result.Files.Count > 1 && _onSplitFile != null;
        _fileFolder.Enabled = f != null;
        _fileFolder.SelectedItem = f == null ? null : Folders.FirstOrDefault(x => x.Value == f.FileCategory);
    }

    private void PreviewSelected()
    {
        var f = SelectedFile();
        if (f == null) return;
        try { Process.Start(new ProcessStartInfo(f.FilePath) { UseShellExecute = true }); }
        catch (Exception ex) { MessageBox.Show(this, $"Could not open '{f.FileName}'.\n\n{ex.Message}", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
    }

    private void AddFiles()
    {
        using var dlg = new OpenFileDialog
        {
            Title = "Add Project File(s)",
            Filter = ProjectPdfImporter.FileFilter,
            Multiselect = true,
            CheckFileExists = true,
            RestoreDirectory = true
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        foreach (string path in dlg.FileNames)
        {
            if (_result.Files.Any(x => string.Equals(x.FilePath, path, StringComparison.OrdinalIgnoreCase))) continue;
            _result.Files.Add(new ProjectImportFileItem
            {
                FilePath = path,
                FileName = Path.GetFileName(path),
                FileCategory = ProjectFileCategory.Other,
                IsPrimary = false,
                GroupReason = "Added manually"
            });
        }
        RefreshFiles(_result.Files.Count - 1);
    }

    private void RemoveSelected()
    {
        var f = SelectedFile();
        if (f == null || _result.Files.Count <= 1) return;
        if (MessageBox.Show(this, $"Remove '{f.FileName}' from this project?\n\nThe file will not be uploaded.", Text,
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        _result.Files.Remove(f);
        RefreshFiles();
    }

    private void SplitSelected()
    {
        var f = SelectedFile();
        if (f == null || _result.Files.Count <= 1 || _onSplitFile == null) return;
        _result.Files.Remove(f);
        _onSplitFile(f);
        RefreshFiles();
    }

    // -------------------------------------------------------------------------
    // Duplicate conflict gate
    // -------------------------------------------------------------------------
    private ProjectRecord BuildProbe()
    {
        var company = ResolveCompany();
        return new ProjectRecord
        {
            ProjectCode = _code.Text.Trim().ToUpperInvariant(),
            Category = SelectedCategory,
            ProjectDetails =
            {
                ProjectName = _name.Text.Trim(),
                ReferenceNo = _reference.Text.Trim(),
                CompanyID = IsInternal ? 0 : company?.Id ?? 0,
                CompanyName = IsInternal ? string.Empty : company?.Name ?? string.Empty,
                StartDate = DateOnly.FromDateTime(_start.Value.Date)
            }
        };
    }

    private void CheckConflict()
    {
        if (_loading) return;
        var probe = BuildProbe();
        var (match, reason) = ProjectPdfImporter.FindDuplicateConflict(probe, _ctx.ExistingProjects, _batchAccepted);
        _hasConflict = match != null;
        _btnOk.Enabled = !_hasConflict;
        _conflictHint.Visible = _hasConflict;
        _conflictPanel.Visible = _hasConflict;
        if (match == null) return;

        _conflictHeader.Text = $"⚠ Conflict: This project already exists ({reason})";
        _conflictGrid.SuspendLayout();
        _conflictGrid.Controls.Clear();
        _conflictGrid.RowStyles.Clear();
        _conflictGrid.RowCount = 0;
        void Row(string label, string existing, string incoming, bool bold = false)
        {
            var font = new Font("Segoe UI", 9f, bold ? FontStyle.Bold : FontStyle.Regular);
            _conflictGrid.Controls.Add(new Label { Text = label, ForeColor = RedText, Font = font, AutoSize = true, Margin = new Padding(0, 2, 6, 2) });
            _conflictGrid.Controls.Add(new Label { Text = existing, ForeColor = Slate900, Font = font, AutoSize = true, MaximumSize = new Size(230, 0), Margin = new Padding(0, 2, 6, 2) });
            _conflictGrid.Controls.Add(new Label { Text = incoming, ForeColor = Slate900, Font = font, AutoSize = true, MaximumSize = new Size(230, 0), Margin = new Padding(0, 2, 0, 2) });
        }
        static string D(DateOnly d) => d.ToString("dd MMM yyyy", CultureInfo.InvariantCulture);
        static string Dash(string? s) => string.IsNullOrWhiteSpace(s) ? "—" : s;

        var md = match.ProjectDetails;
        var pd = probe.ProjectDetails;
        Row(string.Empty, "Existing Project", "New Imported Project", bold: true);
        Row("Project Code", Dash(match.ProjectCode), Dash(probe.ProjectCode));
        Row("Category", match.Category.ToString(), probe.Category.ToString());
        Row("Project Name", Dash(md.ProjectName), Dash(pd.ProjectName));
        Row("Reference No", Dash(md.ReferenceNo), Dash(pd.ReferenceNo));
        Row("Company", Dash(md.CompanyName), Dash(pd.CompanyName));
        Row("Start Date", D(md.StartDate), D(pd.StartDate));
        Row("Status", md.Status.ToString(), "New (unsaved)");
        _conflictGrid.ResumeLayout(true);
    }

    // -------------------------------------------------------------------------
    // Accept
    // -------------------------------------------------------------------------
    private void OnOk()
    {
        if (_hasConflict) return;

        var errors = new List<string>();
        string code = _code.Text.Trim().ToUpperInvariant();
        string name = _name.Text.Trim();
        var checkedTypes = _types.CheckedItems.Cast<string>().ToList();
        var company = IsInternal ? null : ResolveCompany();

        if (_result.Files.Count == 0) errors.Add("At least one file must be attached.");
        if (code.Length == 0) errors.Add("Project Code is required.");
        if (name.Length == 0) errors.Add("Project Name is required.");
        if (checkedTypes.Count == 0) errors.Add("Select at least one Project Type.");
        var start = DateOnly.FromDateTime(_start.Value.Date);
        var end = DateOnly.FromDateTime(_end.Value.Date);
        if (end < start) errors.Add("Target End Date must be on or after the Start Date.");
        if (!IsInternal && company == null)
            errors.Add(_company.Text.Trim().Length == 0
                ? "Company is required for General projects."
                : $"Company '{_company.Text.Trim()}' is not in the Companies list.");
        string sqlProject = _sqlProject.Text.Trim();
        if (!IsInternal)
        {
            if (sqlProject.Length == 0) errors.Add("SQL Account Project is required for General projects.");
            else if (_ctx.SqlAccountProjectCodes.Count > 0)
            {
                string? canon = _ctx.SqlAccountProjectCodes.FirstOrDefault(c => string.Equals(c, sqlProject, StringComparison.OrdinalIgnoreCase));
                if (canon == null) errors.Add($"SQL Account Project '{sqlProject}' is not in the SQL Account Project list.");
                else sqlProject = canon;
            }
        }
        if (!TryMoney(_promised.Text, out decimal promised) || promised < 0m) errors.Add("Promised Return is not a valid amount.");
        if (!TryMoney(_estimated.Text, out decimal estimated) || estimated < 0m) errors.Add("Estimated Cost is not a valid amount.");

        if (errors.Count > 0)
        {
            MessageBox.Show(this, string.Join("\n", errors.Select(e => "•  " + e)), "Please complete the project",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var rec = _result.Record;
        var d = rec.ProjectDetails;
        rec.Category = SelectedCategory;
        rec.ProjectCode = code;
        d.ProjectName = name;
        d.ReferenceNo = _reference.Text.Trim();
        d.ReferenceNoSource = d.ReferenceNo.Length == 0 ? string.Empty
            : !string.Equals(d.ReferenceNo, _initialReferenceNo.Trim(), StringComparison.OrdinalIgnoreCase) ? "Manual (Import Dialog)"
            : _initialReferenceNoSource;
        d.ProjectType = checkedTypes
            .Select(t => Enum.TryParse<ProjectType>(t, ignoreCase: true, out var pt) ? pt : ProjectType.Other)
            .Distinct().ToList();
        d.Priority = Enum.TryParse<ProjectPriority>(_priority.SelectedItem as string, ignoreCase: true, out var pr) ? pr : ProjectPriority.Standard;
        d.Status = ProjectStatus.Pending_Proof; // server evaluates the real status once the queued PDF is uploaded

        if (IsInternal)
        {
            d.CompanyID = 0;
            d.CompanyName = string.Empty;
            d.SqlAccountProjectCode = "----";
            d.PromisedReturn = 0m;
        }
        else
        {
            d.CompanyID = company?.Id ?? 0;
            d.CompanyName = company?.Name ?? string.Empty;
            d.SqlAccountProjectCode = sqlProject;
            d.PromisedReturn = Math.Round(promised, 2);
        }

        if (_pic.SelectedItem is StaffItem { Id: > 0 } staff) { d.StaffID = staff.Id; d.PIC = staff.Name; }
        else { d.StaffID = null; d.PIC = string.Empty; }

        d.District = Enum.TryParse<ProjectDistrict>(_district.SelectedItem as string, ignoreCase: true, out var dist) ? dist : ProjectDistrict.None;
        d.Address = _address.Text.Trim();
        d.StartDate = start;
        d.TargetEndDate = end;
        d.EstimatedCost = Math.Round(estimated, 2);
        d.Remarks = _remarks.Text.Trim();

        _ctx.KnownProjectCodes.Add(code);
        DialogResult = DialogResult.OK;
        Close();
    }
}
