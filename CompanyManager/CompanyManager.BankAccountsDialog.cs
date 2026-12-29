namespace SKSB_App.CompanyManager;

using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.Localization;
using System.Globalization;
using System.Windows.Forms;
using SKSB_App.Core.Types;

/// <summary>
/// Modal editor for one company's bank accounts. Works on an in-memory copy; the caller persists <see cref="Accounts"/>
/// only when <c>ShowDialog()</c> returns <see cref="DialogResult.OK"/>.
/// </summary>
internal sealed class CompanyBankAccountsDialog : Form
{
    private readonly long _companyId;
    private readonly bool _canEdit;
    private readonly bool _canApprove;
    private readonly string _user;
    private readonly List<CompanyBankAccountRecord> _accounts;
    private readonly DataGridView _grid = new();
    private readonly List<Button> _editButtons = new();
    private readonly List<Button> _approveButtons = new();

    public List<CompanyBankAccountRecord> Accounts => _accounts;

    public CompanyBankAccountsDialog(long companyId, string companyName, IEnumerable<CompanyBankAccountRecord> accounts,
        bool canEdit, bool canApprove, string currentUser)
    {
        _companyId = companyId;
        _canEdit = canEdit;
        _canApprove = canApprove;
        _user = currentUser ?? string.Empty;
        _accounts = accounts.Where(a => a.CompanyID == companyId).Select(a => a with { }).ToList();

        Text = Loc.T("company.bankAccounts.title", companyName, companyId.ToString(CultureInfo.InvariantCulture));
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.Sizable;
        MinimizeBox = false;
        MaximizeBox = true;
        ShowInTaskbar = false;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9F);
        ClientSize = new Size(1040, 440);
        MinimumSize = new Size(820, 340);

        BuildGrid();
        var bar = BuildButtonBar();
        Controls.Add(_grid);
        Controls.Add(bar);
        RefreshGrid();
    }

    // =========================================================================
    // UI
    // =========================================================================
    private void BuildGrid()
    {
        _grid.Dock = DockStyle.Fill;
        _grid.ReadOnly = true;
        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToDeleteRows = false;
        _grid.AllowUserToResizeRows = false;
        _grid.RowHeadersVisible = false;
        _grid.MultiSelect = false;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
        _grid.BackgroundColor = SystemColors.Window;
        _grid.BorderStyle = BorderStyle.None;
        foreach (var (name, key) in new[] { ("Source", "source"), ("ERP Code", "erpCode"), ("Bank", "bank"), ("Account No", "accountNo"), ("Account Name", "accountName"), ("Primary", "primary"), ("Review Status", "reviewStatus"), ("Proof File", "proofFile"), ("Active", "active") })
            _grid.Columns.Add(name, Loc.T("company.bankAccounts.col." + key));
        _grid.Columns["Proof File"]!.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        _grid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0) EditSelected(); };
    }

    private Control BuildButtonBar()
    {
        var bar = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom, Height = 46, FlowDirection = FlowDirection.LeftToRight,
            Padding = new Padding(8, 8, 8, 6), WrapContents = false, AutoScroll = true
        };

        Button Add(string text, EventHandler onClick, List<Button>? group = null)
        {
            var b = new Button { Text = text, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 0, 6, 0), MinimumSize = new Size(80, 28) };
            b.Click += onClick;
            group?.Add(b);
            bar.Controls.Add(b);
            return b;
        }

        Add(Loc.T("company.bankAccounts.btn.add"), (_, _) => AddAccount(), _editButtons);
        Add(Loc.T("company.bankAccounts.btn.edit"), (_, _) => EditSelected(), _editButtons);
        Add(Loc.T("company.bankAccounts.btn.setPrimary"), (_, _) => SetPrimary(), _editButtons);
        Add(Loc.T("company.bankAccounts.btn.toggleActive"), (_, _) => ToggleActive(), _editButtons);
        Add(Loc.T("company.bankAccounts.btn.attachProof"), (_, _) => AttachProof(), _editButtons);
        Add(Loc.T("company.bankAccounts.btn.approve"), (_, _) => Review("Approved"), _approveButtons);
        Add(Loc.T("company.bankAccounts.btn.reject"), (_, _) => Review("Rejected"), _approveButtons);

        var cancel = new Button { Text = _canEdit ? Loc.T("common.cancel") : Loc.T("company.bankAccounts.btn.close"), AutoSize = true, MinimumSize = new Size(80, 28), DialogResult = DialogResult.Cancel, Margin = new Padding(24, 0, 6, 0) };
        var ok = new Button { Text = Loc.T("company.bankAccounts.btn.save"), AutoSize = true, MinimumSize = new Size(80, 28), DialogResult = DialogResult.OK, Margin = new Padding(0, 0, 6, 0) };
        if (_canEdit || _canApprove) bar.Controls.Add(ok);
        bar.Controls.Add(cancel);
        CancelButton = cancel;
        if (_canEdit || _canApprove) AcceptButton = ok;

        foreach (var b in _editButtons) b.Enabled = _canEdit;
        foreach (var b in _approveButtons) b.Enabled = _canApprove;
        return bar;
    }

    private void RefreshGrid()
    {
        int sel = _grid.CurrentRow?.Index ?? -1;
        _grid.Rows.Clear();
        foreach (var a in _accounts)
        {
            int i = _grid.Rows.Add(a.SourceRole, a.ErpCode, a.BankName, a.AccountNo, a.AccountName, a.IsPrimary ? Loc.T("company.bankAccounts.yes") : "",
                a.ReviewStatus, a.ProofFilePath, a.IsActive ? Loc.T("company.bankAccounts.yes") : Loc.T("company.bankAccounts.no"));
            _grid.Rows[i].Tag = a;
            if (!a.IsActive) _grid.Rows[i].DefaultCellStyle.ForeColor = SystemColors.GrayText;
            else if (a.IsPrimary) _grid.Rows[i].DefaultCellStyle.Font = new Font(Font, FontStyle.Bold);
        }
        if (_grid.Rows.Count > 0) _grid.CurrentCell = _grid.Rows[Math.Clamp(sel, 0, _grid.Rows.Count - 1)].Cells[0];
    }

    private CompanyBankAccountRecord? Selected() => _grid.CurrentRow?.Tag as CompanyBankAccountRecord;

    // =========================================================================
    // ACTIONS
    // =========================================================================
    /// <summary>Non-approvers can never self-approve: any change returns the row to Pending_Review.</summary>
    private void Touch(CompanyBankAccountRecord a)
    {
        if (_canApprove) return;
        a.ReviewStatus = "Pending_Review"; a.ReviewedBy = string.Empty; a.ReviewedAt = null;
    }

    private void AddAccount()
    {
        if (!_canEdit) return;
        var rec = new CompanyBankAccountRecord { CompanyID = _companyId, SourceRole = "AP", IsActive = true };
        if (!ShowEditor(rec, isNew: true)) return;
        if (_accounts.Any(a => a.SourceRole == rec.SourceRole && string.Equals(a.AccountNo, rec.AccountNo, StringComparison.OrdinalIgnoreCase)))
        {
            MessageBox.Show(this, Loc.T("company.bankAccounts.msg.duplicate"), Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        rec.ReviewStatus = "Pending_Review";
        rec.IsPrimary = !_accounts.Any(a => a.IsActive && a.IsPrimary); // first account becomes the primary
        _accounts.Add(rec);
        RefreshGrid();
    }

    private void EditSelected()
    {
        if (!_canEdit || Selected() is not { } a) return;
        var copy = a with { };
        if (!ShowEditor(copy, isNew: false)) return;
        a.ErpCode = copy.ErpCode; a.BankName = copy.BankName; a.AccountName = copy.AccountName;
        Touch(a);
        RefreshGrid();
    }

    private void SetPrimary()
    {
        if (!_canEdit || Selected() is not { } a) return;
        if (!a.IsActive)
        {
            MessageBox.Show(this, Loc.T("company.bankAccounts.msg.inactivePrimary"), Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        foreach (var other in _accounts.Where(x => !ReferenceEquals(x, a) && x.IsPrimary)) other.IsPrimary = false;
        a.IsPrimary = true;
        Touch(a);
        RefreshGrid();
    }

    private void ToggleActive()
    {
        if (!_canEdit || Selected() is not { } a) return;
        a.IsActive = !a.IsActive;
        if (!a.IsActive) a.IsPrimary = false;
        Touch(a);
        RefreshGrid();
    }

    private async void AttachProof()
    {
        if (!_canEdit || Selected() is not { } a) return;
        using var ofd = new OpenFileDialog { Title = Loc.T("company.bankAccounts.proofDialogTitle"), CheckFileExists = true };
        if (ofd.ShowDialog(this) != DialogResult.OK) return;

        string localPath = ofd.FileName;
        string fileName = Path.GetFileName(localPath);
        string targetFolder = $"Companies/{_companyId}/BankProofs";
        Cursor oldCursor = Cursor;
        Cursor = Cursors.WaitCursor;
        Enabled = false;
        try
        {
            var resp = await FileTreeClient.UploadFilesAsync(
                "company",
                new[] { (localPath, fileName) },
                targetFolder: targetFolder,
                autoEvaluate: false);
            if (IsDisposed) return;

            var uploaded = resp.Items.FirstOrDefault();
            if (uploaded != null && !string.IsNullOrWhiteSpace(uploaded.RelativePath))
            {
                a.ProofFilePath = uploaded.RelativePath;
                Touch(a);
                RefreshGrid();
            }
            else
            {
                string reason = resp.Failures.FirstOrDefault()?.Reason ?? "Upload failed.";
                MessageBox.Show(this, reason, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            if (!IsDisposed)
                MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            if (!IsDisposed) { Enabled = true; Cursor = oldCursor; }
        }
    }

    private void Review(string status)
    {
        if (!_canApprove || Selected() is not { } a) return;
        a.ReviewStatus = status; a.ReviewedBy = _user; a.ReviewedAt = DateTime.UtcNow;
        RefreshGrid();
    }

    private bool ShowEditor(CompanyBankAccountRecord rec, bool isNew)
    {
        using var f = new Form
        {
            Text = isNew ? Loc.T("company.bankAccounts.editor.addTitle") : Loc.T("company.bankAccounts.editor.editTitle"), StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false,
            AutoScaleMode = AutoScaleMode.Dpi, Font = Font, ClientSize = new Size(420, 220)
        };
        var source = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Enabled = isNew };
        source.Items.AddRange(new object[] { "AP", "AR" });
        source.SelectedItem = string.IsNullOrEmpty(rec.SourceRole) ? "AP" : rec.SourceRole;
        var erp = new TextBox { Text = rec.ErpCode };
        var bank = new TextBox { Text = rec.BankName };
        var no = new TextBox { Text = rec.AccountNo, Enabled = isNew };
        var name = new TextBox { Text = rec.AccountName };

        var table = new TableLayoutPanel { Dock = DockStyle.Top, Height = 160, ColumnCount = 2, Padding = new Padding(10) };
        table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Row(string label, Control c)
        {
            table.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 0, 6) });
            c.Dock = DockStyle.Fill;
            table.Controls.Add(c);
        }
        Row(Loc.T("company.bankAccounts.col.source"), source); Row(Loc.T("company.bankAccounts.col.erpCode"), erp); Row(Loc.T("company.bankAccounts.col.bank"), bank); Row(Loc.T("company.bankAccounts.col.accountNo"), no); Row(Loc.T("company.bankAccounts.col.accountName"), name);

        var ok = new Button { Text = Loc.T("common.ok"), DialogResult = DialogResult.OK, Location = new Point(240, 180), Size = new Size(80, 28) };
        var cancel = new Button { Text = Loc.T("common.cancel"), DialogResult = DialogResult.Cancel, Location = new Point(326, 180), Size = new Size(80, 28) };
        f.Controls.AddRange(new Control[] { table, ok, cancel });
        f.AcceptButton = ok; f.CancelButton = cancel;

        while (f.ShowDialog(this) == DialogResult.OK)
        {
            if (no.Text.Trim().Length == 0)
            {
                MessageBox.Show(f, Loc.T("company.bankAccounts.msg.accountNoRequired"), Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                continue;
            }
            rec.SourceRole = (source.SelectedItem as string) ?? "AP";
            rec.ErpCode = erp.Text.Trim();
            rec.BankName = bank.Text.Trim();
            rec.AccountNo = no.Text.Trim();
            rec.AccountName = name.Text.Trim();
            return true;
        }
        return false;
    }
}
