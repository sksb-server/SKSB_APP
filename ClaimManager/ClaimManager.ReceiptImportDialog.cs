namespace SKSB_App.ClaimManager;

using System.Globalization;
using SKSB_App.Core.Types;

/// <summary>
/// Review / edit one extracted receipt before it is inserted into ClaimsTable.
/// OK = insert, Cancel = skip this receipt, Abort = skip the rest of the batch.
/// </summary>
internal sealed class ClaimReceiptImportDialog : Form
{
    private static readonly Color Slate900 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate600 = Color.FromArgb(71, 85, 105);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color AmberText = Color.FromArgb(146, 64, 14);
    private static readonly Color AmberBack = Color.FromArgb(254, 243, 199);

    private const int ContentWidth = 560;

    // Project / staff picked on the previous receipt (batches usually share them).
    internal static string _lastProjectId = string.Empty;
    internal static long _lastStaffId;

    private readonly ClaimReceiptImportResult _result;
    private readonly ClaimReceiptImportContext _ctx;

    private readonly DateTimePicker _date;
    private readonly ComboBox _project;
    private readonly ComboBox _staff;
    private readonly ComboBox _claimType;
    private readonly ComboBox _plate;
    private readonly TextBox _vendor;
    private readonly TextBox _receiptNo;
    private readonly TextBox _description;
    private readonly TextBox _amount;
    private readonly ComboBox _taxCode;
    private readonly TextBox _taxAmount;
    private readonly Label _total;
    private readonly Label _resolvedGl;

    public ClaimReceiptImportDialog(ClaimReceiptImportResult result, ClaimReceiptImportContext ctx, int index, int count, bool editMode = false)
    {
        _result = result;
        _ctx = ctx;
        var c = result.Record;

        SuspendLayout();
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = editMode ? "Edit Imported Receipt" : count > 1 ? $"Import Claim Receipt ({index} of {count})" : "Import Claim Receipt";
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

        stack.Controls.Add(new Label
        {
            Text = "Review Imported Receipt",
            Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4)
        });
        stack.Controls.Add(new Label
        {
            Text = $"{result.FileName}  •  will be added as Draft (Source: {ClaimSources.ReceiptImport})",
            ForeColor = Slate500,
            AutoSize = true,
            MaximumSize = new Size(ContentWidth, 0),
            Margin = new Padding(0, 0, 0, 12)
        });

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

        // ---- Receipt Date ----
        _date = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd MMM yyyy" };
        var dt = c.ReceiptDate.ToDateTime(TimeOnly.MinValue);
        if (dt >= _date.MinDate && dt <= _date.MaxDate) _date.Value = dt;
        AddRow("Receipt Date *", _date);

        // ---- Project ID ----
        _project = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
        _project.Items.AddRange(ctx.ProjectIds.Cast<object>().ToArray());
        string project = !string.IsNullOrWhiteSpace(c.ProjectId) ? c.ProjectId : _lastProjectId;
        _project.Text = project;
        AddRow("Project ID *", _project);

        // ---- Main Staff ----
        _staff = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        foreach (var (id, name) in ctx.Staffs) _staff.Items.Add(new StaffItem(id, name));
        long staffId = c.StaffId > 0 ? c.StaffId : _lastStaffId;
        _staff.SelectedItem = _staff.Items.Cast<StaffItem>().FirstOrDefault(s => s.Id == staffId);
        AddRow("Main Staff *", _staff);

        // ---- Claim Type ----
        _claimType = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, DropDownWidth = 520 };
        _claimType.Items.Add(string.Empty);
        foreach (var t in ctx.ClaimTypes.Where(t => t.DisplayLabel.Length > 0)) _claimType.Items.Add(t.DisplayLabel);
        _claimType.SelectedItem = _claimType.Items.Contains(c.ClaimType) ? c.ClaimType : string.Empty;
        AddRow("Claim Type *", _claimType);

        // ---- Vehicle Plate ----
        _plate = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
        _plate.Items.AddRange(ctx.VehiclePlates.Cast<object>().ToArray());
        _plate.Text = c.VehiclePlate;
        AddRow("Vehicle Plate", _plate);

        _resolvedGl = new Label { AutoSize = true, ForeColor = Slate500 };
        AddRow("Resolved GL Code", _resolvedGl);

        _vendor = new TextBox { Text = c.VendorName };
        AddRow("Vendor / Merchant", _vendor);
        _receiptNo = new TextBox { Text = c.ReceiptNo };
        AddRow("Receipt / Inv No", _receiptNo);
        _description = new TextBox { Text = c.Description };
        AddRow("Description *", _description);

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

        // ---- Buttons ----
        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            MinimumSize = new Size(ContentWidth, 0),
            Margin = Padding.Empty
        };
        var btnOk = new Button { Text = editMode ? "Save Changes" : "Insert Claim", AutoSize = true, MinimumSize = new Size(110, 30) };
        var btnSkip = new Button { Text = count > 1 && !editMode ? "Skip" : "Cancel", AutoSize = true, MinimumSize = new Size(90, 30), DialogResult = DialogResult.Cancel };
        buttons.Controls.Add(btnOk);
        buttons.Controls.Add(btnSkip);
        if (!editMode && count > 1 && index < count)
            buttons.Controls.Add(new Button { Text = "Cancel Remaining", AutoSize = true, MinimumSize = new Size(120, 30), DialogResult = DialogResult.Abort });
        stack.Controls.Add(buttons);

        Controls.Add(stack);
        AcceptButton = btnOk;
        CancelButton = btnSkip;
        btnOk.Click += (_, _) => OnOk();

        // ---- Live recalculation ----
        _amount.TextChanged += (_, _) => { ApplySst8(); UpdateTotal(); };
        _taxCode.SelectedIndexChanged += (_, _) => { ApplySst8(); UpdateTotal(); };
        _taxAmount.TextChanged += (_, _) => UpdateTotal();
        _claimType.SelectedIndexChanged += (_, _) => UpdateResolvedGl();
        _plate.TextChanged += (_, _) => UpdateResolvedGl();
        UpdateTotal();
        UpdateResolvedGl();

        ResumeLayout(true);
    }

    internal sealed record StaffItem(long Id, string Name)
    {
        public override string ToString() => $"{Id} - {Name}";
    }

    private static string Money(decimal v) => v.ToString("0.00", CultureInfo.InvariantCulture);

    private static bool TryMoney(string text, out decimal value)
    {
        string s = (text ?? string.Empty).Replace(",", string.Empty).Replace("RM", string.Empty, StringComparison.OrdinalIgnoreCase).Trim();
        if (s.Length == 0) { value = 0m; return true; }
        return decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out value);
    }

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
        var probe = new ClaimRecord { ClaimType = _claimType.SelectedItem as string ?? string.Empty, VehiclePlate = _plate.Text.Trim().ToUpperInvariant() };
        ClaimReceiptImporter.RefreshResolvedGl(probe, _ctx, null);
        bool needsPlate = ServerSyncCommands.RequiresVehiclePlate(probe.ClaimType);
        _resolvedGl.Text = probe.ResolvedGlCode.Length == 0 ? "—"
            : needsPlate && probe.VehiclePlate.Length == 0 ? $"{probe.ResolvedGlCode}  (vehicle plate required)"
            : probe.ResolvedGlCode;
    }

    private void OnOk()
    {
        var errors = new List<string>();
        string project = _project.Text.Trim().ToUpperInvariant();
        var staff = _staff.SelectedItem as StaffItem;
        string type = _claimType.SelectedItem as string ?? string.Empty;
        string plate = _plate.Text.Trim().ToUpperInvariant();

        if (project.Length == 0) errors.Add("Project ID is required.");
        else if (_ctx.ProjectIds.Count > 0 && !_ctx.ProjectIds.Contains(project, StringComparer.OrdinalIgnoreCase))
            errors.Add($"Project ID '{project}' is not in the project list.");
        if (staff == null) errors.Add("Main Staff is required.");
        if (type.Length == 0) errors.Add("Claim Type is required.");
        else if (ServerSyncCommands.RequiresVehiclePlate(type) && plate.Length == 0)
            errors.Add("Vehicle Plate is required for this vehicle-linked Claim Type.");
        if (_description.Text.Trim().Length == 0) errors.Add("Description is required.");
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
        c.ReceiptDate = DateOnly.FromDateTime(_date.Value.Date);
        c.ProjectId = project;
        c.SqlAccountProject = ServerSyncCommands.SqlProjectOf(project);
        c.StaffId = staff!.Id;
        c.StaffName = staff.Name;
        c.ClaimType = type;
        c.VehiclePlate = plate;
        c.VendorName = _vendor.Text.Trim();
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

/// <summary>Review grid for all extracted receipts; OK = insert the checked, complete rows, Cancel = discard all.</summary>
internal sealed class ClaimReceiptBulkImportDialog : Form
{
    private static readonly Color Slate900 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate600 = Color.FromArgb(71, 85, 105);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color GreenText = Color.FromArgb(21, 128, 61);
    private static readonly Color AmberText = Color.FromArgb(180, 83, 9);
    private static readonly Color RedText = Color.FromArgb(185, 28, 28);
    private static readonly Color RowAlt = Color.FromArgb(248, 250, 252);
    private static readonly Color FailedBack = Color.FromArgb(254, 242, 242);

    private const string ColImport = "colImport";
    private const string ColStatus = "colStatus";
    private const string GenericSelectWarning = "Select the Project ID and Main Staff";

    private readonly IReadOnlyList<ClaimReceiptBatchItem> _items;
    private readonly ClaimReceiptImportContext _ctx;
    private readonly DataGridView _grid;
    private readonly TextBox _details;
    private readonly Button _btnInsert;
    private readonly ComboBox _defProject;
    private readonly ComboBox _defStaff;

    public ClaimReceiptBulkImportDialog(IReadOnlyList<ClaimReceiptBatchItem> items, ClaimReceiptImportContext ctx)
    {
        _items = items;
        _ctx = ctx;

        SuspendLayout();
        Text = "Import Claim Receipts";
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = true;
        MinimizeBox = false;
        ShowInTaskbar = false;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9f);
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        MinimumSize = new Size(980, 600);
        Size = new Size(1100, 700);
        Padding = new Padding(16, 12, 16, 12);

        // Remembered project / staff pre-fill empty rows.
        foreach (var it in items.Where(i => i.Succeeded))
        {
            var rec = it.Result!.Record;
            if (rec.ProjectId.Length == 0 && ClaimReceiptImportDialog._lastProjectId.Length > 0) SetProject(rec, ClaimReceiptImportDialog._lastProjectId);
            if (rec.StaffId <= 0 && ClaimReceiptImportDialog._lastStaffId > 0) SetStaff(rec, ClaimReceiptImportDialog._lastStaffId);
        }

        int okCount = items.Count(i => i.Succeeded);
        int failCount = items.Count - okCount;
        int fileCount = items.Select(i => i.Result?.FileName ?? i.FileName).Distinct(StringComparer.OrdinalIgnoreCase).Count();

        // ---- Header ----
        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 2,
            Margin = Padding.Empty,
            Padding = new Padding(0, 0, 0, 8)
        };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        header.Controls.Add(new Label
        {
            Text = "Review Imported Receipts",
            Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 2)
        }, 0, 0);
        string summary = $"{items.Count} receipt{(items.Count == 1 ? string.Empty : "s")} found from {fileCount} file(s) — {okCount} ready";
        if (failCount > 0) summary += $", {failCount} failed";
        header.Controls.Add(new Label
        {
            Text = summary,
            ForeColor = failCount > 0 ? AmberText : Slate500,
            AutoSize = true,
            Margin = Padding.Empty
        }, 0, 1);

        var toggles = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
            Margin = Padding.Empty
        };
        var btnSelectAll = MakeSecondaryButton("Select All");
        var btnDeselectAll = MakeSecondaryButton("Deselect All");
        btnSelectAll.Enabled = btnDeselectAll.Enabled = okCount > 0;
        btnSelectAll.Click += (_, _) => SetAllChecked(true);
        btnDeselectAll.Click += (_, _) => SetAllChecked(false);
        toggles.Controls.Add(btnSelectAll);
        toggles.Controls.Add(btnDeselectAll);
        header.Controls.Add(toggles, 1, 0);
        header.SetRowSpan(toggles, 2);

        // ---- Batch defaults bar ----
        var defaults = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            BackColor = RowAlt,
            Padding = new Padding(8, 6, 8, 6),
            Margin = Padding.Empty
        };
        defaults.Controls.Add(new Label { Text = "Batch defaults:", Font = new Font("Segoe UI", 9f, FontStyle.Bold), ForeColor = Slate600, AutoSize = true, Margin = new Padding(0, 8, 8, 0) });
        defaults.Controls.Add(new Label { Text = "Project ID", ForeColor = Slate600, AutoSize = true, Margin = new Padding(0, 8, 4, 0) });
        _defProject = new ComboBox { DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems, Width = 170, Margin = new Padding(0, 4, 12, 0) };
        _defProject.Items.AddRange(ctx.ProjectIds.Cast<object>().ToArray());
        _defProject.Text = ClaimReceiptImportDialog._lastProjectId;
        defaults.Controls.Add(_defProject);
        defaults.Controls.Add(new Label { Text = "Main Staff", ForeColor = Slate600, AutoSize = true, Margin = new Padding(0, 8, 4, 0) });
        _defStaff = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 220, Margin = new Padding(0, 4, 12, 0) };
        foreach (var (id, name) in ctx.Staffs) _defStaff.Items.Add(new ClaimReceiptImportDialog.StaffItem(id, name));
        _defStaff.SelectedItem = _defStaff.Items.Cast<ClaimReceiptImportDialog.StaffItem>().FirstOrDefault(s => s.Id == ClaimReceiptImportDialog._lastStaffId);
        defaults.Controls.Add(_defStaff);
        var btnApply = MakeSecondaryButton("Apply to All");
        btnApply.Click += (_, _) => ApplyDefaultsToAll();
        var btnEdit = MakeSecondaryButton("Edit Selected…");
        btnEdit.Click += (_, _) => EditSelected();
        defaults.Controls.Add(btnApply);
        defaults.Controls.Add(btnEdit);

        // ---- Grid ----
        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            EnableHeadersVisualStyles = false,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            EditMode = DataGridViewEditMode.EditOnEnter
        };
        _grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _grid.ColumnHeadersDefaultCellStyle.ForeColor = Slate600;
        _grid.ColumnHeadersDefaultCellStyle.BackColor = RowAlt;
        _grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(224, 242, 254);
        _grid.DefaultCellStyle.SelectionForeColor = Slate900;
        _grid.AlternatingRowsDefaultCellStyle.BackColor = RowAlt;

        _grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = ColImport, HeaderText = "Import", FillWeight = 40, MinimumWidth = 50 });
        AddTextColumn("colFile", "File", 130);
        AddTextColumn("colDate", "Date", 75);
        AddTextColumn("colProject", "Project ID", 85);
        AddTextColumn("colStaff", "Main Staff", 100);
        AddTextColumn("colType", "Claim Type", 130);
        AddTextColumn("colVendor", "Vendor", 110);
        AddTextColumn("colDesc", "Description", 150);
        AddTextColumn("colTotal", "Total (RM)", 70);
        AddTextColumn(ColStatus, "Status", 95);
        _grid.Columns["colTotal"]!.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;

        foreach (var item in items)
        {
            int idx = _grid.Rows.Add();
            _grid.Rows[idx].Cells[ColImport].Value = item.Succeeded;
            RefreshRow(idx);
        }

        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty && _grid.CurrentCell is DataGridViewCheckBoxCell)
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _grid.CellValueChanged += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex == _grid.Columns[ColImport].Index) UpdateInsertButton();
        };
        _grid.SelectionChanged += (_, _) => UpdateDetails();
        _grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex != _grid.Columns[ColImport].Index) EditSelected();
        };

        // ---- Details ----
        _details = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            WordWrap = true,
            BackColor = RowAlt,
            ForeColor = Slate900,
            BorderStyle = BorderStyle.FixedSingle,
            Font = new Font("Consolas", 9f)
        };

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            BackColor = Color.White,
            SplitterWidth = 6
        };
        split.Panel1.Controls.Add(_grid);
        split.Panel2.Controls.Add(_details);

        // ---- Footer ----
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            Padding = new Padding(0, 10, 0, 0)
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.Controls.Add(new Label
        {
            Text = "Checked receipts are added to Claims as Draft. Double-click a row (or 'Edit Selected…') to change any field.",
            ForeColor = Slate600,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 6, 12, 0)
        }, 0, 0);

        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = Padding.Empty
        };
        var btnCancel = MakeSecondaryButton("Cancel");
        btnCancel.DialogResult = DialogResult.Cancel;
        _btnInsert = new Button
        {
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            AutoSize = true,
            Padding = new Padding(16, 6, 16, 6),
            ForeColor = Color.White,
            BackColor = Color.FromArgb(16, 149, 193),
            FlatStyle = FlatStyle.Flat,
            Margin = new Padding(8, 3, 0, 3)
        };
        _btnInsert.FlatAppearance.BorderColor = Color.FromArgb(3, 105, 161);
        _btnInsert.EnabledChanged += (_, _) =>
            _btnInsert.BackColor = _btnInsert.Enabled ? Color.FromArgb(16, 149, 193) : Color.FromArgb(148, 163, 184);
        _btnInsert.Click += (_, _) => OnInsert();
        buttons.Controls.Add(btnCancel);
        buttons.Controls.Add(_btnInsert);
        footer.Controls.Add(buttons, 1, 0);

        AcceptButton = _btnInsert;
        CancelButton = btnCancel;

        // Dock order: Fill first, then edges (last-added docks first).
        Controls.Add(split);
        Controls.Add(footer);
        Controls.Add(defaults);
        Controls.Add(header);

        ResumeLayout(false);
        PerformLayout();

        Load += (_, _) =>
        {
            try { split.SplitterDistance = (int)(split.Height * 0.62); } catch (InvalidOperationException) { }
            if (_grid.Rows.Count > 0)
            {
                int first = items.ToList().FindIndex(i => i.Succeeded);
                _grid.CurrentCell = _grid.Rows[Math.Max(first, 0)].Cells["colFile"];
            }
            UpdateDetails();
        };

        UpdateInsertButton();
    }

    /// <summary>Results for all checked, succeeded rows in display order.</summary>
    public List<ClaimReceiptImportResult> SelectedResults
    {
        get
        {
            var list = new List<ClaimReceiptImportResult>();
            for (int i = 0; i < _items.Count && i < _grid.Rows.Count; i++)
                if (_items[i].Succeeded && IsChecked(_grid.Rows[i])) list.Add(_items[i].Result!);
            return list;
        }
    }

    // -------------------------------------------------------------------------
    // Record helpers
    // -------------------------------------------------------------------------
    private void SetProject(ClaimRecord rec, string project)
    {
        string p = project.Trim().ToUpperInvariant();
        rec.ProjectId = p;
        rec.SqlAccountProject = ServerSyncCommands.SqlProjectOf(p);
    }

    private void SetStaff(ClaimRecord rec, long staffId)
    {
        var s = _ctx.Staffs.FirstOrDefault(x => x.Id == staffId);
        if (s.Id == 0) return;
        rec.StaffId = s.Id;
        rec.StaffName = s.Name;
    }

    private List<string> Missing(ClaimRecord c)
    {
        var m = new List<string>();
        if (string.IsNullOrWhiteSpace(c.ProjectId)) m.Add("Project ID");
        else if (_ctx.ProjectIds.Count > 0 && !_ctx.ProjectIds.Contains(c.ProjectId, StringComparer.OrdinalIgnoreCase)) m.Add("Project ID (not in project list)");
        if (c.StaffId <= 0) m.Add("Main Staff");
        if (string.IsNullOrWhiteSpace(c.ClaimType)) m.Add("Claim Type");
        else if (ServerSyncCommands.RequiresVehiclePlate(c.ClaimType) && string.IsNullOrWhiteSpace(c.VehiclePlate)) m.Add("Vehicle Plate");
        if (string.IsNullOrWhiteSpace(c.Description)) m.Add("Description");
        if (c.Amount == 0m) m.Add("Amount");
        return m;
    }

    private static List<string> VisibleWarnings(ClaimReceiptImportResult r) =>
        r.Warnings.Where(w => !w.StartsWith(GenericSelectWarning, StringComparison.OrdinalIgnoreCase)).ToList();

    // -------------------------------------------------------------------------
    // Grid
    // -------------------------------------------------------------------------
    private void RefreshRow(int idx)
    {
        var item = _items[idx];
        var row = _grid.Rows[idx];
        var r = item.Result;
        var c = r?.Record;
        row.Cells["colFile"].Value = item.FileName;
        row.Cells["colDate"].Value = c?.ReceiptDate.ToString("dd MMM yyyy", CultureInfo.InvariantCulture) ?? string.Empty;
        row.Cells["colProject"].Value = c?.ProjectId ?? string.Empty;
        row.Cells["colStaff"].Value = c == null ? string.Empty : c.StaffName;
        row.Cells["colType"].Value = c?.ClaimType ?? string.Empty;
        row.Cells["colVendor"].Value = c?.VendorName ?? string.Empty;
        row.Cells["colDesc"].Value = c?.Description ?? string.Empty;
        row.Cells["colTotal"].Value = c == null ? string.Empty : (c.Amount + c.TaxAmount).ToString("N2", CultureInfo.InvariantCulture);

        var statusCell = row.Cells[ColStatus];
        string text;
        Color color;
        if (!item.Succeeded) { text = "✕ Failed"; color = RedText; }
        else if (Missing(c!).Count > 0) { text = "⚠ Incomplete"; color = AmberText; }
        else
        {
            int n = VisibleWarnings(r!).Count;
            text = n == 0 ? "Ready" : $"⚠ {n} warning{(n == 1 ? string.Empty : "s")}";
            color = n == 0 ? GreenText : AmberText;
        }
        statusCell.Value = text;
        statusCell.Style.ForeColor = color;
        statusCell.Style.SelectionForeColor = color;
        statusCell.Style.Font = new Font("Segoe UI", 9f, FontStyle.Bold);

        if (!item.Succeeded)
        {
            row.Cells[ColImport].ReadOnly = true;
            row.DefaultCellStyle.BackColor = FailedBack;
            row.DefaultCellStyle.ForeColor = Slate500;
        }
    }

    private void AddTextColumn(string name, string header, float fillWeight)
    {
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = name,
            HeaderText = header,
            ReadOnly = true,
            FillWeight = fillWeight,
            SortMode = DataGridViewColumnSortMode.NotSortable
        });
    }

    private static Button MakeSecondaryButton(string text)
    {
        var b = new Button
        {
            Text = text,
            Font = new Font("Segoe UI", 9f),
            AutoSize = true,
            Padding = new Padding(12, 4, 12, 4),
            BackColor = Color.FromArgb(241, 245, 249),
            FlatStyle = FlatStyle.Flat,
            Margin = new Padding(6, 3, 0, 3)
        };
        b.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
        return b;
    }

    private static bool IsChecked(DataGridViewRow row) => row.Cells[ColImport].Value is true;

    private void SetAllChecked(bool value)
    {
        _grid.EndEdit();
        for (int i = 0; i < _items.Count && i < _grid.Rows.Count; i++)
            if (_items[i].Succeeded) _grid.Rows[i].Cells[ColImport].Value = value;
        _grid.RefreshEdit();
        UpdateInsertButton();
    }

    private void UpdateInsertButton()
    {
        int n = SelectedResults.Count;
        _btnInsert.Text = $"Insert {n} Claim{(n == 1 ? string.Empty : "s")}";
        _btnInsert.Enabled = n > 0;
    }

    private void RefreshAll()
    {
        for (int i = 0; i < _items.Count && i < _grid.Rows.Count; i++) RefreshRow(i);
        UpdateDetails();
        UpdateInsertButton();
    }

    // -------------------------------------------------------------------------
    // Actions
    // -------------------------------------------------------------------------
    private void ApplyDefaultsToAll()
    {
        string project = _defProject.Text.Trim().ToUpperInvariant();
        var staff = _defStaff.SelectedItem as ClaimReceiptImportDialog.StaffItem;
        if (project.Length == 0 && staff == null)
        {
            MessageBox.Show(this, "Select a Project ID and/or Main Staff first.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (project.Length > 0 && _ctx.ProjectIds.Count > 0 && !_ctx.ProjectIds.Contains(project, StringComparer.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, $"Project ID '{project}' is not in the project list.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        foreach (var it in _items.Where(i => i.Succeeded))
        {
            if (project.Length > 0) SetProject(it.Result!.Record, project);
            if (staff != null) SetStaff(it.Result!.Record, staff.Id);
        }
        RefreshAll();
    }

    private void EditSelected()
    {
        var row = _grid.CurrentRow;
        if (row == null || row.Index < 0 || row.Index >= _items.Count) return;
        var item = _items[row.Index];
        if (!item.Succeeded) return;

        _grid.EndEdit();
        using var dlg = new ClaimReceiptImportDialog(item.Result!, _ctx, 1, 1, editMode: true);
        dlg.ShowDialog(this);
        RefreshAll();
    }

    private void OnInsert()
    {
        _grid.EndEdit();
        var bad = new List<string>();
        ClaimRecord? last = null;
        for (int i = 0; i < _items.Count && i < _grid.Rows.Count; i++)
        {
            if (!_items[i].Succeeded || !IsChecked(_grid.Rows[i])) continue;
            var missing = Missing(_items[i].Result!.Record);
            if (missing.Count > 0) bad.Add($"•  Row {i + 1} ({_items[i].FileName}): {string.Join(", ", missing)}");
            else last = _items[i].Result!.Record;
        }

        if (bad.Count > 0)
        {
            MessageBox.Show(this,
                "These receipts still need to be completed:\n\n" + string.Join("\n", bad) +
                "\n\nUse the Batch defaults bar (Apply to All) or double-click a row to edit it.",
                "Please complete the claims", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        string project = last?.ProjectId ?? _defProject.Text.Trim().ToUpperInvariant();
        long staffId = last?.StaffId ?? (_defStaff.SelectedItem as ClaimReceiptImportDialog.StaffItem)?.Id ?? 0;
        if (project.Length > 0) ClaimReceiptImportDialog._lastProjectId = project;
        if (staffId > 0) ClaimReceiptImportDialog._lastStaffId = staffId;
        DialogResult = DialogResult.OK;
        Close();
    }

    // -------------------------------------------------------------------------
    // Details
    // -------------------------------------------------------------------------
    private void UpdateDetails()
    {
        var row = _grid.CurrentRow;
        if (row == null || row.Index < 0 || row.Index >= _items.Count)
        {
            _details.Text = string.Empty;
            return;
        }
        _details.Text = BuildDetailsText(_items[row.Index]);
        _details.SelectionStart = 0;
        _details.ScrollToCaret();
    }

    private string BuildDetailsText(ClaimReceiptBatchItem item)
    {
        var nl = Environment.NewLine;
        if (!item.Succeeded)
            return $"File:  {item.FileName}{nl}{nl}EXTRACTION FAILED{nl}{nl}{item.ErrorMessage ?? "Unknown error."}";

        var r = item.Result!;
        var c = r.Record;
        var lines = new List<(string Label, string Value)>
        {
            ("File", r.FileName),
            ("Receipt Date", c.ReceiptDate.ToString("dd MMM yyyy", CultureInfo.InvariantCulture)),
            ("Project ID", c.ProjectId),
            ("Main Staff", c.StaffId > 0 ? $"{c.StaffId} - {c.StaffName}" : string.Empty),
            ("Claim Type", c.ClaimType),
            ("Resolved GL", c.ResolvedGlCode),
            ("Vehicle Plate", c.VehiclePlate),
            ("Vendor", c.VendorName),
            ("Receipt No", c.ReceiptNo),
            ("Description", c.Description),
            ("Amount (Ex-Tax)", c.Amount.ToString("N2", CultureInfo.InvariantCulture)),
            ("Tax Code", c.TaxCode),
            ("Tax Amount", c.TaxAmount.ToString("N2", CultureInfo.InvariantCulture)),
            ("Total", (c.Amount + c.TaxAmount).ToString("N2", CultureInfo.InvariantCulture)),
            ("Remarks", c.Remarks)
        };
        int pad = lines.Max(l => l.Label.Length) + 2;
        var sb = new System.Text.StringBuilder();
        foreach (var (label, value) in lines)
            sb.Append((label + ":").PadRight(pad)).Append(string.IsNullOrWhiteSpace(value) ? "—" : value).Append(nl);

        sb.Append(nl);
        var missing = Missing(c);
        if (missing.Count > 0) sb.Append($"INCOMPLETE: {string.Join(", ", missing)}").Append(nl).Append(nl);
        var warnings = VisibleWarnings(r);
        if (warnings.Count == 0) sb.Append("No warnings.");
        else
        {
            sb.Append($"PLEASE REVIEW ({warnings.Count}):").Append(nl);
            foreach (string w in warnings) sb.Append("  •  ").Append(w).Append(nl);
        }
        return sb.ToString();
    }
}
