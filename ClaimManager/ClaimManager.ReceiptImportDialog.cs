namespace SKSB_App.ClaimManager;

using System.Diagnostics;
using System.Globalization;
using SKSB_App.Core.Types;

/// <summary>
/// Review / edit one grouped claim bundle (N of M) before it is inserted into ClaimsTable.
/// OK = accept, Ignore = skip this claim, Cancel = cancel the remaining claims.
/// A duplicate conflict (existing claim or earlier accepted claim of this session) blocks Accept.
/// </summary>
internal sealed class ClaimReceiptImportDialog : Form
{
    private static readonly Color Slate900 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate600 = Color.FromArgb(71, 85, 105);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color AmberText = Color.FromArgb(146, 64, 14);
    private static readonly Color AmberBack = Color.FromArgb(254, 243, 199);
    private static readonly Color RedText = Color.FromArgb(153, 27, 27);
    private static readonly Color RedBack = Color.FromArgb(254, 226, 226);

    private const int ContentWidth = 640;

    // Project / staff picked on the previous claim (batches usually share them).
    internal static string _lastProjectId = string.Empty;
    internal static long _lastStaffId;

    private readonly ClaimReceiptImportResult _result;
    private readonly ClaimReceiptImportContext _ctx;
    private readonly IReadOnlyList<ClaimRecord> _batchAccepted;
    private readonly Action<ClaimImportFileItem>? _onSplitFile;

    private readonly DateTimePicker _date;
    private DateOnly? PickedDate() => _date.Checked ? DateOnly.FromDateTime(_date.Value.Date) : null;
    private readonly ComboBox _project;
    private readonly ComboBox _staff;
    private readonly ComboBox _claimType;
    private readonly Label _plate;
    private readonly TextBox _vendor;
    private readonly TextBox _receiptNo;
    private readonly TextBox _description;
    private readonly TextBox _amount;
    private readonly ComboBox _taxCode;
    private readonly TextBox _taxAmount;
    private readonly Label _total;
    private readonly Label _resolvedGl;

    private readonly ListView _files;
    private readonly ComboBox _fileDocType;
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
    private readonly Label _header;
    private readonly Button _btnSplitLine;
    private readonly int _index;
    private int _totalCount;

    public ClaimReceiptImportDialog(ClaimReceiptImportResult result, ClaimReceiptImportContext ctx,
        IReadOnlyList<ClaimRecord> batchAccepted, int index, int totalCount, Action<ClaimImportFileItem>? onSplitFile = null)
    {
        _result = result;
        _ctx = ctx;
        _batchAccepted = batchAccepted;
        _onSplitFile = onSplitFile;
        var c = result.Record;

        SuspendLayout();
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = totalCount > 1 ? $"Import Claim Files ({index} of {totalCount})" : "Import Claim Files";
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(24, 20, 24, 20);
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9f);

        var stack = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = Padding.Empty
        };

        _index = index;
        _totalCount = totalCount;
        _header = new Label
        {
            Text = totalCount > 1 ? $"Review Claim {index} of {totalCount}" : "Review Claim",
            Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4)
        };
        stack.Controls.Add(_header);
        stack.Controls.Add(new Label
        {
            Text = $"Will be added as Pending Approval (Source: {ClaimSources.SksbApp})",
            ForeColor = Slate500,
            AutoSize = true,
            MaximumSize = new Size(ContentWidth, 0),
            Margin = new Padding(0, 0, 0, 12)
        });

        if (result.GroupingNotes.Count > 0)
        {
            stack.Controls.Add(new Label
            {
                Text = "Grouped automatically:\n" + string.Join("\n", result.GroupingNotes.Select(w => "•  " + w)),
                ForeColor = Slate600,
                BackColor = Color.FromArgb(241, 245, 249),
                BorderStyle = BorderStyle.FixedSingle,
                AutoSize = true,
                MinimumSize = new Size(ContentWidth, 0),
                MaximumSize = new Size(ContentWidth, 0),
                Padding = new Padding(10, 8, 10, 8),
                Margin = new Padding(0, 0, 0, 12)
            });
        }

        if (result.Warnings.Count > 0)
        {
            stack.Controls.Add(new Label
            {
                Text = "Please review:\n" + string.Join("\n", result.Warnings.Select(w => "•  " + w)),
                ForeColor = AmberText,
                BackColor = AmberBack,
                BorderStyle = BorderStyle.FixedSingle,
                AutoSize = true,
                MinimumSize = new Size(ContentWidth, 0),
                MaximumSize = new Size(ContentWidth, 0),
                Padding = new Padding(10, 8, 10, 8),
                Margin = new Padding(0, 0, 0, 12)
            });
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
        _files.Columns.Add("Doc Type", 110);
        _files.Columns.Add("Note", ContentWidth - 250 - 110 - 24);
        stack.Controls.Add(_files);

        var fileButtons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 0, 0, 12)
        };
        _btnPreview = MakeButton("Preview");
        var btnAdd = MakeButton("+ Add File…");
        _btnRemove = MakeButton("Remove");
        _btnSplit = MakeButton("Split to New Claim");
        _btnSplitLine = MakeButton("Split Line");
        _fileDocType = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 120, Margin = new Padding(8, 5, 0, 0) };
        _fileDocType.Items.AddRange(ClaimDocTypes.All.Cast<object>().ToArray());
        fileButtons.Controls.AddRange(new Control[] { _btnPreview, btnAdd, _btnRemove, _btnSplit, _btnSplitLine, _fileDocType });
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
        _conflictGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        _conflictGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 250));
        _conflictGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 250));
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

        var grid = new TableLayoutPanel
        {
            ColumnCount = 2,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 0, 0, 12)
        };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, ContentWidth - 150));
        const int fieldWidth = ContentWidth - 160;

        void AddRow(string label, Control field)
        {
            grid.Controls.Add(new Label { Text = label, ForeColor = Slate600, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 8, 6) });
            field.Width = fieldWidth;
            field.Margin = new Padding(0, 3, 0, 3);
            grid.Controls.Add(field);
        }

        _date = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd MMM yyyy", ShowCheckBox = true };
        var dt = (c.ReceiptDate ?? DateOnly.FromDateTime(DateTime.Today)).ToDateTime(TimeOnly.MinValue);
        if (dt >= _date.MinDate && dt <= _date.MaxDate) _date.Value = dt;
        _date.Checked = c.ReceiptDate.HasValue;
        AddRow("Receipt Date", _date);

        _project = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
        _project.Items.AddRange(ctx.ProjectIds.Cast<object>().ToArray());
        _project.Text = !string.IsNullOrWhiteSpace(c.ProjectId) ? c.ProjectId : _lastProjectId;
        AddRow("Project ID *", _project);

        _staff = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        foreach (var (id, name) in ctx.Staffs) _staff.Items.Add(new StaffItem(id, name));
        long staffId = c.StaffId > 0 ? c.StaffId : _lastStaffId;
        _staff.SelectedItem = _staff.Items.Cast<StaffItem>().FirstOrDefault(s => s.Id == staffId);
        AddRow("Main Staff *", _staff);

        _claimType = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, DropDownWidth = 520 };
        var blankType = new ClaimTypeItem(string.Empty, string.Empty, string.Empty);
        _claimType.Items.Add(blankType);
        var typeLabels = ClaimTypeRecord.BuildDropdownLabels(ctx.ClaimTypes);
        foreach (var t in ctx.ClaimTypes.Where(t => t.GlCode.Length > 0))
            _claimType.Items.Add(new ClaimTypeItem(t.GlCode.Trim(), t.Description,
                typeLabels.TryGetValue(t.GlCode.Trim(), out string? lbl) ? lbl : t.DisplayLabel));
        string initParent = ServerSyncCommands.ResolveParentGlCode(c);
        _claimType.SelectedItem = _claimType.Items.Cast<ClaimTypeItem>()
            .FirstOrDefault(i => i.GlCode.Length > 0 && string.Equals(i.GlCode, initParent, StringComparison.OrdinalIgnoreCase)) ?? blankType;
        AddRow("Claim Type *", _claimType);

        _plate = new Label { AutoSize = true, ForeColor = Slate500 };
        AddRow("Vehicle Plate (from Project)", _plate);

        _resolvedGl = new Label { AutoSize = true, ForeColor = Slate500 };
        AddRow("GL Code", _resolvedGl);

        _vendor = new TextBox { Text = c.VendorName };
        AddRow("Vendor / Merchant *", _vendor);
        _receiptNo = new TextBox { Text = c.ReceiptNo };
        AddRow("Receipt / Inv No", _receiptNo);
        _description = new TextBox { Text = c.Description };
        AddRow("Description", _description);

        _amount = new TextBox { Text = Money(c.Amount), TextAlign = HorizontalAlignment.Right };
        AddRow("Amount (Ex-Tax) *", _amount);

        _taxCode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        foreach (string t in ClaimTaxCodes.All) _taxCode.Items.Add(t);
        _taxCode.SelectedItem = ClaimTaxCodes.All.Contains(c.TaxCode) ? c.TaxCode : string.Empty;
        AddRow("Tax Code", _taxCode);

        _taxAmount = new TextBox { Text = Money(c.TaxAmount), TextAlign = HorizontalAlignment.Right };
        AddRow("Tax Amount", _taxAmount);

        _total = new Label { AutoSize = true, Font = new Font("Segoe UI", 9f, FontStyle.Bold), ForeColor = Slate900 };
        AddRow("Total Amount", _total);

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

        // ---- Buttons ----
        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            MinimumSize = new Size(ContentWidth, 0),
            Margin = Padding.Empty
        };
        _btnOk = new Button { Text = index >= totalCount ? "Accept & Finish" : "Accept & Next", AutoSize = true, MinimumSize = new Size(120, 30) };
        var btnSkip = new Button { Text = "Skip", AutoSize = true, MinimumSize = new Size(90, 30), DialogResult = DialogResult.Ignore };
        buttons.Controls.Add(_btnOk);
        buttons.Controls.Add(btnSkip);
        if (totalCount > 1)
            buttons.Controls.Add(new Button { Text = "Cancel Remaining", AutoSize = true, MinimumSize = new Size(120, 30), DialogResult = DialogResult.Cancel });
        stack.Controls.Add(buttons);

        Controls.Add(stack);
        AcceptButton = _btnOk;
        CancelButton = btnSkip;
        _btnOk.Click += (_, _) => OnOk();

        // ---- File panel wiring ----
        RefreshFiles();
        _files.SelectedIndexChanged += (_, _) => UpdateFileButtons();
        _files.DoubleClick += (_, _) => PreviewSelected();
        _btnPreview.Click += (_, _) => PreviewSelected();
        btnAdd.Click += (_, _) => AddFiles();
        _btnRemove.Click += (_, _) => RemoveSelected();
        _btnSplit.Click += (_, _) => SplitSelected();
        _btnSplitLine.Click += (_, _) => SplitLine();
        _fileDocType.SelectionChangeCommitted += (_, _) =>
        {
            if (SelectedFile() is { } f && _fileDocType.SelectedItem is string t)
            {
                f.DocType = t;
                RefreshFiles(_result.Files.IndexOf(f));
            }
        };

        // ---- Live recalculation + conflict re-check ----
        _amount.TextChanged += (_, _) => { ApplySst8(); UpdateTotal(); CheckConflict(); };
        _taxCode.SelectedIndexChanged += (_, _) => { ApplySst8(); UpdateTotal(); CheckConflict(); };
        _taxAmount.TextChanged += (_, _) => { UpdateTotal(); CheckConflict(); };
        _receiptNo.TextChanged += (_, _) => CheckConflict();
        _vendor.TextChanged += (_, _) => CheckConflict();
        _date.ValueChanged += (_, _) => CheckConflict();
        _claimType.SelectedIndexChanged += (_, _) => UpdateResolvedGl();
        _project.TextChanged += (_, _) => UpdateResolvedGl();
        UpdateTotal();
        UpdateResolvedGl();

        _loading = false;
        CheckConflict();

        ResumeLayout(true);
    }

    internal sealed record ClaimTypeItem(string GlCode, string Description, string Label)
{
    public override string ToString() => Label;
}

internal sealed record StaffItem(long Id, string Name)
    {
        public override string ToString() => $"{Id} - {Name}";
    }

    private static Button MakeButton(string text) =>
        new() { Text = text, AutoSize = true, MinimumSize = new Size(80, 28), Margin = new Padding(0, 0, 8, 0) };

    private static string Money(decimal v) => v.ToString("0.00", CultureInfo.InvariantCulture);

    private static bool TryMoney(string text, out decimal value)
    {
        string s = (text ?? string.Empty).Replace(",", string.Empty).Replace("RM", string.Empty, StringComparison.OrdinalIgnoreCase).Trim();
        if (s.Length == 0) { value = 0m; return true; }
        return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out value);
    }

    // -------------------------------------------------------------------------
    // Attached files
    // -------------------------------------------------------------------------
    private ClaimImportFileItem? SelectedFile() =>
        _files.SelectedIndices.Count == 1 && _files.SelectedIndices[0] < _result.Files.Count ? _result.Files[_files.SelectedIndices[0]] : null;

    private void RefreshFiles(int select = -1)
    {
        _files.BeginUpdate();
        _files.Items.Clear();
        for (int i = 0; i < _result.Files.Count; i++)
        {
            var f = _result.Files[i];
            string note = i == 0 ? "Primary (supplies claim fields)" : f.GroupReason;
            _files.Items.Add(new ListViewItem(new[] { f.FileName, f.DocType, note }));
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
        _btnSplitLine.Enabled = _onSplitFile != null && _result.Files.Any(x => x.IsFinancialPrimary);
        _fileDocType.Enabled = f != null;
        _fileDocType.SelectedItem = f?.DocType;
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
            Title = "Add Supporting File(s)",
            Filter = ClaimReceiptImporter.FileFilter,
            Multiselect = true,
            CheckFileExists = true,
            RestoreDirectory = true
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        foreach (string path in dlg.FileNames)
        {
            if (_result.Files.Any(x => string.Equals(x.FilePath, path, StringComparison.OrdinalIgnoreCase))) continue;
            _result.Files.Add(new ClaimImportFileItem
            {
                FilePath = path,
                FileName = Path.GetFileName(path),
                DocType = ClaimDocTypes.Supporting,
                IsFinancialPrimary = false,
                GroupReason = "Added manually"
            });
        }
        RefreshFiles(_result.Files.Count - 1);
    }

    private void RemoveSelected()
    {
        var f = SelectedFile();
        if (f == null || _result.Files.Count <= 1) return;
        if (MessageBox.Show(this, $"Remove '{f.FileName}' from this claim?\n\nThe file will not be uploaded.", Text,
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

    /// <summary>Clones the primary receipt into a new queued claim (same file) so it can be split across projects.</summary>
    private void SplitLine()
    {
        var src = _result.Files.FirstOrDefault(x => x.IsFinancialPrimary) ?? SelectedFile();
        if (src == null || _onSplitFile == null) return;
        var r = _result.Record;
        var clone = new ClaimImportFileItem
        {
            FilePath = src.FilePath,
            FileName = src.FileName,
            DocType = src.DocType,
            IsFinancialPrimary = true,
            ReferenceNumbers = src.ReferenceNumbers.ToList(),
            ExtractedRecord = r with
            {
                ProjectId = string.Empty,
                Amount = 0m,
                TaxAmount = 0m,
                ReceiptDate = PickedDate(),
                VendorName = _vendor.Text.Trim(),
                ReceiptNo = _receiptNo.Text.Trim(),
                Description = _description.Text.Trim(),
                StaffId = _staff.SelectedItem is StaffItem si ? si.Id : r.StaffId,
                StaffName = _staff.SelectedItem is StaffItem si2 ? si2.Name : r.StaffName
            },
            Warnings = new List<string> { "Split from combined invoice: select Project ID, Claim Type and Amount." },
            InitialClaimTypeGl = (_claimType.SelectedItem as ClaimTypeItem)?.GlCode ?? src.InitialClaimTypeGl,
            InitialTaxCode = _taxCode.SelectedItem as string ?? src.InitialTaxCode,
            GroupReason = "Manual split line"
        };
        _onSplitFile(clone);
        _totalCount++;
        _header.Text = $"Review Claim {_index} of {_totalCount}";
        Text = $"Import Claim Files ({_index} of {_totalCount})";
        string when = _index + 1 == _totalCount ? "on the next step" : "later in this review queue";
        MessageBox.Show(this, $"A new split claim was added to the review queue ({_totalCount} total).\n\nSet its Project ID, Claim Type and Amount {when}.",
            Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    // -------------------------------------------------------------------------
    // Duplicate conflict gate
    // -------------------------------------------------------------------------
    private void CheckConflict()
    {
        if (_loading) return;
        TryMoney(_amount.Text, out decimal a);
        TryMoney(_taxAmount.Text, out decimal t);
        var probe = new ClaimRecord
        {
            ReceiptNo = _receiptNo.Text.Trim(),
            VendorName = _vendor.Text.Trim(),
            ReceiptDate = PickedDate(),
            Amount = a,
            TaxAmount = t,
            TotalAmount = a + t
        };
        var (match, reason) = ClaimReceiptImporter.FindDuplicateConflict(probe, _ctx.ExistingClaims, _batchAccepted);
        _hasConflict = match != null;
        _btnOk.Enabled = !_hasConflict;
        _conflictHint.Visible = _hasConflict;
        _conflictPanel.Visible = _hasConflict;
        if (match == null) return;

        _conflictHeader.Text = $"⚠ Conflict: This claim already exists ({reason})";
        _conflictGrid.SuspendLayout();
        _conflictGrid.Controls.Clear();
        _conflictGrid.RowStyles.Clear();
        _conflictGrid.RowCount = 0;
        void Row(string label, string existing, string incoming, bool bold = false)
        {
            var font = new Font("Segoe UI", 9f, bold ? FontStyle.Bold : FontStyle.Regular);
            _conflictGrid.Controls.Add(new Label { Text = label, ForeColor = RedText, Font = font, AutoSize = true, Margin = new Padding(0, 2, 6, 2) });
            _conflictGrid.Controls.Add(new Label { Text = existing, ForeColor = Slate900, Font = font, AutoSize = true, MaximumSize = new Size(240, 0), Margin = new Padding(0, 2, 6, 2) });
            _conflictGrid.Controls.Add(new Label { Text = incoming, ForeColor = Slate900, Font = font, AutoSize = true, MaximumSize = new Size(240, 0), Margin = new Padding(0, 2, 0, 2) });
        }
        static string D(DateOnly? d) => d.HasValue ? d.Value.ToString("dd MMM yyyy", CultureInfo.InvariantCulture) : "—";
        static string Dash(string s) => string.IsNullOrWhiteSpace(s) ? "—" : s;

        string staffText = _staff.SelectedItem is StaffItem si ? si.Name : "—";
        Row(string.Empty, "Existing Claim", "New Imported Claim", bold: true);
        Row("Claim ID", match.ClaimId > 0 ? $"#{match.ClaimId}" : "Accepted in this batch", "(new)");
        Row("Date", D(match.ReceiptDate), D(probe.ReceiptDate));
        Row("Project", Dash(match.ProjectId), Dash(_project.Text.Trim().ToUpperInvariant()));
        Row("Staff", Dash(match.StaffName), staffText);
        Row("Vendor", Dash(match.VendorName), Dash(probe.VendorName));
        Row("Receipt No", Dash(match.ReceiptNo), Dash(probe.ReceiptNo));
        Row("Total", $"RM {match.TotalAmount:N2}", $"RM {probe.TotalAmount:N2}");
        Row("Status", match.ClaimId > 0 ? match.Status.ToString() : "Pending Approval (pending)", "Pending Approval");
        Row("PV No", Dash(match.PvNo), "—");
        _conflictGrid.ResumeLayout(true);
    }

    // -------------------------------------------------------------------------
    // Field helpers
    // -------------------------------------------------------------------------
    private void ApplySst8()
    {
        string code = _taxCode.SelectedItem as string ?? string.Empty;
        if (code.Length == 0) { _taxAmount.Text = Money(0m); return; }
        if (code == SheetMapper.Sst8TaxCode && TryMoney(_amount.Text, out decimal amt))
            _taxAmount.Text = Money(Math.Round(amt * SheetMapper.Sst8Rate, 2, MidpointRounding.AwayFromZero));
    }

    private void UpdateTotal()
    {
        bool ok = TryMoney(_amount.Text, out decimal a) & TryMoney(_taxAmount.Text, out decimal t);
        _total.Text = ok ? $"RM {a + t:N2}" : "—";
    }

    private void UpdateResolvedGl()
    {
        var selType = _claimType.SelectedItem as ClaimTypeItem;
        var probe = new ClaimRecord
        {
            ClaimType = selType?.Description ?? string.Empty,
            ResolvedGlCode = selType?.GlCode ?? string.Empty,
            ProjectId = _project.Text.Trim().ToUpperInvariant(),
            VehiclePlate = ServerSyncCommands.VehiclePlateOf(_project.Text)
        };
        ClaimReceiptImporter.RefreshResolvedGl(probe, _ctx, null);
        _plate.Text = probe.VehiclePlate.Length == 0 ? "—" : probe.VehiclePlate;
        bool needsPlate = ServerSyncCommands.RequiresVehiclePlate(selType?.GlCode);
        _resolvedGl.Text = probe.ResolvedGlCode.Length == 0 ? "—"
            : needsPlate && probe.VehiclePlate.Length == 0 ? $"{probe.ResolvedGlCode}  (vehicle-linked Project ID required)"
            : probe.ResolvedGlCode;
    }

    private void OnOk()
    {
        if (_hasConflict) return;

        var errors = new List<string>();
        string project = _project.Text.Trim().ToUpperInvariant();
        var staff = _staff.SelectedItem as StaffItem;
        var selectedType = _claimType.SelectedItem as ClaimTypeItem;
        string type = selectedType?.GlCode ?? string.Empty;

        if (_result.Files.Count == 0) errors.Add("At least one file must be attached.");
        if (project.Length == 0) errors.Add("Project ID is required.");
        else if (_ctx.ProjectIds.Count > 0)
        {
            string? canonProject = _ctx.ProjectIds.FirstOrDefault(p => string.Equals(p, project, StringComparison.OrdinalIgnoreCase));
            if (canonProject == null) errors.Add($"Project ID '{project}' is not in the project list.");
            else project = canonProject;
        }
        string vendor = _vendor.Text.Trim();
        if (vendor.Length == 0) errors.Add("Vendor / Merchant is required.");
        string plate = ServerSyncCommands.VehiclePlateOf(project);
        if (staff == null) errors.Add("Main Staff is required.");
        if (type.Length == 0) errors.Add("Claim Type is required.");
        else if (ServerSyncCommands.RequiresVehiclePlate(type) && plate.Length == 0)
            errors.Add("This vehicle-linked Claim Type requires a Project ID that has a Vehicle Plate.");
        if (!TryMoney(_amount.Text, out decimal amount)) errors.Add("Amount (Ex-Tax) is not a valid number.");
        else if (amount == 0m) errors.Add("Amount (Ex-Tax) must not be zero.");
        if (!TryMoney(_taxAmount.Text, out decimal tax)) errors.Add("Tax Amount is not a valid number.");

        if (errors.Count > 0)
        {
            MessageBox.Show(this, string.Join("\n", errors.Select(e => "•  " + e)), "Please complete the claim",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var c = _result.Record;
        c.ReceiptDate = PickedDate();
        c.ProjectId = project;
        c.ProjectName = ServerSyncCommands.ProjectNameOf(project);
        c.StaffId = staff!.Id;
        c.StaffName = staff.Name;
        c.ClaimType = selectedType!.Description.Trim();
        c.ResolvedGlCode = selectedType.GlCode;
        c.VehiclePlate = plate;
        c.VendorName = vendor;
        c.ReceiptNo = _receiptNo.Text.Trim();
        c.Description = _description.Text.Trim();
        c.Amount = Math.Round(amount, 2);
        c.TaxCode = _taxCode.SelectedItem as string ?? string.Empty;
        c.TaxAmount = Math.Round(tax, 2);
        c.TotalAmount = c.Amount + c.TaxAmount;
        ClaimReceiptImporter.RefreshResolvedGl(c, _ctx, null);

        _lastProjectId = project;
        _lastStaffId = staff.Id;
        DialogResult = DialogResult.OK;
        Close();
    }
}
