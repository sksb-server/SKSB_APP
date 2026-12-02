namespace SKSB_App.ClaimManager;

using System.Globalization;
using SKSB_App.Core.Types;

/// <summary>
/// Review / edit one AI-extracted receipt before it is inserted into ClaimsTable.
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
    private static string _lastProjectId = string.Empty;
    private static long _lastStaffId;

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

    public ClaimReceiptImportDialog(ClaimReceiptImportResult result, ClaimReceiptImportContext ctx, int index, int count)
    {
        _result = result;
        _ctx = ctx;
        var c = result.Record;

        SuspendLayout();
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = count > 1 ? $"Import Claim Receipt ({index} of {count})" : "Import Claim Receipt";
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
        var btnOk = new Button { Text = "Insert Claim", AutoSize = true, MinimumSize = new Size(110, 30) };
        var btnSkip = new Button { Text = count > 1 ? "Skip" : "Cancel", AutoSize = true, MinimumSize = new Size(90, 30), DialogResult = DialogResult.Cancel };
        buttons.Controls.Add(btnOk);
        buttons.Controls.Add(btnSkip);
        if (count > 1 && index < count)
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

    private sealed record StaffItem(long Id, string Name)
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
