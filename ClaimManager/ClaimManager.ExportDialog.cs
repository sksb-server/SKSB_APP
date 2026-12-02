namespace SKSB_App.ClaimManager;

internal enum ClaimExportScope
{
    ApprovedUnpaid,
    SpecificPvNo,
    DateRange
}

internal sealed record ClaimExportOptions(
    ClaimExportScope Scope,
    string PvNo,
    DateOnly PayoutDate,
    string PaymentMethod,
    DateOnly RangeFrom,
    DateOnly RangeTo,
    bool ExportCsv,
    bool ExportSummaryXlsx,
    bool MarkAsPaid,
    string OutputFolder);

/// <summary>Export options for the SQL Accounting PV CSV + printable weekly PV summary (DPI-aware WinForms dialog).</summary>
internal sealed class ClaimExportDialog : Form
{
    internal const string DefaultPaymentMethod = "310-002";

    private readonly RadioButton _rbApproved;
    private readonly RadioButton _rbPvNo;
    private readonly RadioButton _rbDateRange;
    private readonly DateTimePicker _dtFrom;
    private readonly DateTimePicker _dtTo;
    private readonly TextBox _txtPvNo;
    private readonly DateTimePicker _dtPayout;
    private readonly TextBox _txtPaymentMethod;
    private readonly CheckBox _chkCsv;
    private readonly CheckBox _chkXlsx;
    private readonly CheckBox _chkMarkPaid;
    private readonly TextBox _txtFolder;
    private bool _markPaidTouched;

    public ClaimExportOptions? Options { get; private set; }

    public ClaimExportDialog(string? lastFolder = null)
    {
        Text = "Export Payment Voucher";
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9F);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(14);

        var root = new TableLayoutPanel
        {
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill
        };

        // ---- Scope ----
        var scopeGroup = NewGroup("Claims to export");
        var scopeGrid = NewGrid(3);
        _rbApproved = new RadioButton { Text = "Approved (unpaid) claims", AutoSize = true, Checked = true };
        _rbPvNo = new RadioButton { Text = "Re-export a specific PV No (uses the PV No below)", AutoSize = true };
        _rbDateRange = new RadioButton { Text = "Approved / Paid claims by receipt date:", AutoSize = true };
        _dtFrom = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", Width = 110, Enabled = false };
        _dtTo = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", Width = 110, Enabled = false };
        var today = DateTime.Today;
        int offset = ((int)today.DayOfWeek + 6) % 7;
        _dtFrom.Value = today.AddDays(-offset - 7);
        _dtTo.Value = today.AddDays(-offset - 1);

        scopeGrid.Controls.Add(_rbApproved, 0, 0);
        scopeGrid.SetColumnSpan(_rbApproved, 3);
        scopeGrid.Controls.Add(_rbPvNo, 0, 1);
        scopeGrid.SetColumnSpan(_rbPvNo, 3);
        scopeGrid.Controls.Add(_rbDateRange, 0, 2);
        var rangePanel = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
        rangePanel.Controls.Add(_dtFrom);
        rangePanel.Controls.Add(new Label { Text = "to", AutoSize = true, Margin = new Padding(6, 6, 6, 0) });
        rangePanel.Controls.Add(_dtTo);
        scopeGrid.Controls.Add(rangePanel, 1, 2);
        scopeGrid.SetColumnSpan(rangePanel, 2);
        scopeGroup.Controls.Add(scopeGrid);

        // ---- Voucher ----
        var pvGroup = NewGroup("Payment voucher");
        var pvGrid = NewGrid(2);
        _txtPvNo = new TextBox { Width = 200, CharacterCasing = CharacterCasing.Upper };
        _dtPayout = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", Width = 120, Value = today };
        _txtPaymentMethod = new TextBox { Width = 120, Text = DefaultPaymentMethod };
        AddRow(pvGrid, 0, "PV No:", _txtPvNo);
        AddRow(pvGrid, 1, "Payout Date:", _dtPayout);
        AddRow(pvGrid, 2, "Payment Method (GL):", _txtPaymentMethod);
        pvGroup.Controls.Add(pvGrid);

        // ---- Outputs ----
        var outGroup = NewGroup("Outputs");
        var outGrid = NewGrid(3);
        _chkCsv = new CheckBox { Text = "Export SQL Accounting PV CSV (Cash Book import)", AutoSize = true, Checked = true };
        _chkXlsx = new CheckBox { Text = "Export printable weekly PV summary (.xlsx)", AutoSize = true, Checked = true };
        _chkMarkPaid = new CheckBox { Text = "Mark exported claims as Paid and stamp PV No / Payout Date", AutoSize = true, Checked = true };
        _chkMarkPaid.CheckedChanged += (_, _) => _markPaidTouched = true;
        outGrid.Controls.Add(_chkCsv, 0, 0); outGrid.SetColumnSpan(_chkCsv, 3);
        outGrid.Controls.Add(_chkXlsx, 0, 1); outGrid.SetColumnSpan(_chkXlsx, 3);
        outGrid.Controls.Add(_chkMarkPaid, 0, 2); outGrid.SetColumnSpan(_chkMarkPaid, 3);

        _txtFolder = new TextBox
        {
            Width = 320,
            Text = !string.IsNullOrWhiteSpace(lastFolder) ? lastFolder : DefaultOutputFolder()
        };
        var btnBrowse = new Button { Text = "Browse…", AutoSize = true };
        btnBrowse.Click += (_, _) => BrowseFolder();
        outGrid.Controls.Add(new Label { Text = "Save to:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 8, 6, 0) }, 0, 3);
        outGrid.Controls.Add(_txtFolder, 1, 3);
        outGrid.Controls.Add(btnBrowse, 2, 3);
        outGroup.Controls.Add(outGrid);

        // ---- Buttons ----
        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 8, 0, 0)
        };
        var btnCancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(88, 0) };
        var btnOk = new Button { Text = "Export", AutoSize = true, MinimumSize = new Size(88, 0) };
        btnOk.Click += (_, _) => Confirm();
        buttons.Controls.Add(btnCancel);
        buttons.Controls.Add(btnOk);
        AcceptButton = btnOk;
        CancelButton = btnCancel;

        root.Controls.Add(scopeGroup);
        root.Controls.Add(pvGroup);
        root.Controls.Add(outGroup);
        root.Controls.Add(buttons);
        Controls.Add(root);

        _rbApproved.CheckedChanged += (_, _) => OnScopeChanged();
        _rbPvNo.CheckedChanged += (_, _) => OnScopeChanged();
        _rbDateRange.CheckedChanged += (_, _) => OnScopeChanged();
        OnScopeChanged();
    }

    internal static string DefaultOutputFolder() =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SKSB Claim PV");

    private void OnScopeChanged()
    {
        _dtFrom.Enabled = _dtTo.Enabled = _rbDateRange.Checked;
        // Marking Paid defaults on only for the Approved scope (unless the user chose explicitly).
        if (!_markPaidTouched)
        {
            _chkMarkPaid.Checked = _rbApproved.Checked;
            _markPaidTouched = false;
        }
    }

    private void BrowseFolder()
    {
        using var dlg = new FolderBrowserDialog
        {
            Description = "Choose where to save the PV CSV and summary",
            UseDescriptionForTitle = true,
            SelectedPath = Directory.Exists(_txtFolder.Text) ? _txtFolder.Text : DefaultOutputFolder()
        };
        if (dlg.ShowDialog(this) == DialogResult.OK) _txtFolder.Text = dlg.SelectedPath;
    }

    private void Confirm()
    {
        string pvNo = _txtPvNo.Text.Trim();
        string folder = _txtFolder.Text.Trim();
        string method = _txtPaymentMethod.Text.Trim();

        string? error = null;
        if (!_chkCsv.Checked && !_chkXlsx.Checked && !_chkMarkPaid.Checked) error = "Select at least one output.";
        else if (pvNo.Length == 0 && (_rbPvNo.Checked || _chkCsv.Checked || _chkMarkPaid.Checked)) error = "Enter the PV No.";
        else if (method.Length == 0 && _chkCsv.Checked) error = "Enter the payment method GL code.";
        else if (folder.Length == 0 && (_chkCsv.Checked || _chkXlsx.Checked)) error = "Choose an output folder.";
        else if (_rbDateRange.Checked && _dtFrom.Value.Date > _dtTo.Value.Date) error = "The 'From' date is after the 'To' date.";
        if (error != null)
        {
            MessageBox.Show(this, error, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var scope = _rbPvNo.Checked ? ClaimExportScope.SpecificPvNo
            : _rbDateRange.Checked ? ClaimExportScope.DateRange
            : ClaimExportScope.ApprovedUnpaid;

        Options = new ClaimExportOptions(
            scope,
            pvNo,
            DateOnly.FromDateTime(_dtPayout.Value.Date),
            method,
            DateOnly.FromDateTime(_dtFrom.Value.Date),
            DateOnly.FromDateTime(_dtTo.Value.Date),
            _chkCsv.Checked,
            _chkXlsx.Checked,
            _chkMarkPaid.Checked,
            folder);
        DialogResult = DialogResult.OK;
        Close();
    }

    // ---- Layout helpers ----
    private static GroupBox NewGroup(string title) => new()
    {
        Text = title,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        Dock = DockStyle.Fill,
        Padding = new Padding(10, 6, 10, 8),
        Margin = new Padding(0, 0, 0, 8)
    };

    private static TableLayoutPanel NewGrid(int columns) => new()
    {
        ColumnCount = columns,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        Dock = DockStyle.Fill
    };

    private static void AddRow(TableLayoutPanel grid, int row, string label, Control control)
    {
        grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 8, 0) }, 0, row);
        grid.Controls.Add(control, 1, row);
    }
}
