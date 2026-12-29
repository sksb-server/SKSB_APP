namespace SKSB_App.ClaimManager;

using System.Globalization;
using SKSB_App.Core.Localization;
using SKSB_App.Core.Types;

/// <summary>Splits one claim into 2..N editable lines that share the original's receipt file(s).</summary>
internal sealed class ClaimSplitDialog : Form
{
    private const string ColProject = "Project";
    private const string ColGl = "Gl";
    private const string ColDesc = "Desc";
    private const string ColAmount = "Amount";
    private const string ColTaxCode = "TaxCode";
    private const string ColTax = "Tax";
    private const string ColTotal = "Total";
    private const string Psv8 = "PSV 8%";

    private readonly ClaimRecord _orig;
    private readonly decimal _origTotal;
    private readonly DataGridView _grid = new();
    private readonly Label _summary = new();
    private readonly Button _remove = new();
    private bool _updating;

    public List<ClaimRecord> SplitRecords { get; private set; } = new();

    public ClaimSplitDialog(ClaimRecord original)
    {
        _orig = original;
        _origTotal = original.Amount + original.TaxAmount;

        AutoScaleMode = AutoScaleMode.Dpi;
        Text = Loc.T("claim.split.title");
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.Sizable;
        MinimumSize = new Size(900, 480);
        Size = new Size(1020, 520);
        Font = new Font("Segoe UI", 9f);
        ShowInTaskbar = false;

        var header = new Label
        {
            Dock = DockStyle.Top,
            AutoSize = false,
            Height = 58,
            Padding = new Padding(10, 8, 10, 4),
            Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
            Text = Loc.T("claim.split.headerLine1", original.ClaimId > 0 ? Loc.T("claim.split.claimNo", original.ClaimId) : Loc.T("claim.split.newClaim"), Dash(original.VendorName), Dash(original.ReceiptNo), original.ReceiptDate?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "-")
                 + "\n" + Loc.T("claim.split.headerLine2", original.Amount, original.TaxAmount, _origTotal)
        };

        BuildGrid();

        var addBtn = new Button { Text = Loc.T("claim.split.btnAddLine"), AutoSize = true };
        addBtn.Click += (_, _) => { AddRow(null); UpdateSummary(); };
        _remove.Text = Loc.T("claim.split.btnRemoveLine");
        _remove.AutoSize = true;
        _remove.Click += (_, _) => RemoveSelected();
        var lineBar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 38, Padding = new Padding(6, 4, 6, 0) };
        lineBar.Controls.AddRange(new Control[] { addBtn, _remove });

        _summary.Dock = DockStyle.Bottom;
        _summary.Height = 30;
        _summary.TextAlign = ContentAlignment.MiddleLeft;
        _summary.Padding = new Padding(10, 0, 0, 0);
        _summary.Font = new Font("Segoe UI", 10f, FontStyle.Bold);

        var ok = new Button { Text = Loc.T("claim.split.btnApply"), AutoSize = true, MinimumSize = new Size(110, 30) };
        ok.Click += (_, _) => Apply();
        var cancel = new Button { Text = Loc.T("claim.split.btnCancel"), AutoSize = true, MinimumSize = new Size(90, 30), DialogResult = DialogResult.Cancel };
        var btnBar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 46, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(8) };
        btnBar.Controls.AddRange(new Control[] { cancel, ok });
        CancelButton = cancel;

        // Dock order: last added docks first at the edge.
        Controls.Add(_grid);
        Controls.Add(lineBar);
        Controls.Add(_summary);
        Controls.Add(btnBar);
        Controls.Add(header);
        _grid.BringToFront();

        AddRow(original);
        AddRow(original with { Amount = 0m, TaxAmount = 0m });
        UpdateSummary();
    }

    private static string Dash(string? s) => string.IsNullOrWhiteSpace(s) ? "-" : s.Trim();

    private void BuildGrid()
    {
        _grid.Dock = DockStyle.Fill;
        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToDeleteRows = false;
        _grid.AllowUserToResizeRows = false;
        _grid.RowHeadersVisible = false;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.MultiSelect = false;
        _grid.EditMode = DataGridViewEditMode.EditOnEnter;
        _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        _grid.BackgroundColor = SystemColors.Window;
        _grid.BorderStyle = BorderStyle.FixedSingle;
        _grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;

        var projects = ServerSyncCommands.ProjectSqlMap.Keys.OrderBy(k => k, StringComparer.OrdinalIgnoreCase).ToList();
        if (!string.IsNullOrWhiteSpace(_orig.ProjectId) && !projects.Contains(_orig.ProjectId, StringComparer.OrdinalIgnoreCase))
            projects.Insert(0, _orig.ProjectId);
        var gls = ServerSyncCommands.CurrentClaimTypes.Select(t => t.GlCode.Trim()).Where(g => g.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(g => g, StringComparer.OrdinalIgnoreCase).ToList();
        string origGl = ServerSyncCommands.ResolveParentGlCode(_orig);
        if (origGl.Length > 0 && !gls.Contains(origGl, StringComparer.OrdinalIgnoreCase)) gls.Insert(0, origGl);

        _grid.Columns.Add(Combo(ColProject, Loc.T("claim.split.colProject"), projects, 15));
        _grid.Columns.Add(Combo(ColGl, Loc.T("claim.split.colGl"), gls, 13));
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = ColDesc, HeaderText = Loc.T("claim.split.colDesc"), FillWeight = 30 });
        _grid.Columns.Add(Num(ColAmount, Loc.T("claim.split.colAmount"), false));
        _grid.Columns.Add(Combo(ColTaxCode, Loc.T("claim.split.colTaxCode"), ClaimTaxCodes.All, 10));
        _grid.Columns.Add(Num(ColTax, Loc.T("claim.split.colTaxAmount"), false));
        _grid.Columns.Add(Num(ColTotal, Loc.T("claim.split.colTotal"), true));

        _grid.CellValueChanged += OnCellValueChanged;
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty && _grid.CurrentCell is DataGridViewComboBoxCell) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _grid.DataError += (_, e) => e.ThrowException = false;
        _grid.SelectionChanged += (_, _) => UpdateRemoveState();
    }

    private static DataGridViewComboBoxColumn Combo(string name, string header, IEnumerable<string> items, float weight) => new()
    {
        Name = name,
        HeaderText = header,
        FillWeight = weight,
        FlatStyle = FlatStyle.Flat,
        DisplayStyle = DataGridViewComboBoxDisplayStyle.ComboBox,
        DataSource = items.ToList()
    };

    private static DataGridViewTextBoxColumn Num(string name, string header, bool readOnly) => new()
    {
        Name = name,
        HeaderText = header,
        FillWeight = 14,
        ReadOnly = readOnly,
        DefaultCellStyle = new DataGridViewCellStyle
        {
            Alignment = DataGridViewContentAlignment.MiddleRight,
            BackColor = readOnly ? SystemColors.Control : SystemColors.Window
        }
    };

    private void AddRow(ClaimRecord? src)
    {
        _updating = true;
        try
        {
            int i = _grid.Rows.Add();
            var r = _grid.Rows[i];
            var seed = src ?? _orig with { Amount = 0m, TaxAmount = 0m };
            r.Cells[ColProject].Value = FindItem(r.Cells[ColProject], seed.ProjectId);
            r.Cells[ColGl].Value = FindItem(r.Cells[ColGl], ServerSyncCommands.ResolveParentGlCode(seed));
            r.Cells[ColDesc].Value = seed.Description;
            r.Cells[ColAmount].Value = seed.Amount.ToString("0.00", CultureInfo.InvariantCulture);
            r.Cells[ColTaxCode].Value = FindItem(r.Cells[ColTaxCode], seed.TaxCode ?? string.Empty);
            r.Cells[ColTax].Value = seed.TaxAmount.ToString("0.00", CultureInfo.InvariantCulture);
            RefreshTotal(r);
        }
        finally { _updating = false; }
        UpdateRemoveState();
    }

    private static object? FindItem(DataGridViewCell cell, string? value)
    {
        if (cell is not DataGridViewComboBoxCell cc) return value;
        string v = (value ?? string.Empty).Trim();
        foreach (var o in cc.Items)
            if (string.Equals(Convert.ToString(o), v, StringComparison.OrdinalIgnoreCase)) return o;
        return null;
    }

    private static decimal Parse(object? v) =>
        decimal.TryParse(Convert.ToString(v, CultureInfo.InvariantCulture)?.Replace(",", string.Empty).Trim(),
            NumberStyles.Number | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var d) ? d : 0m;

    private void RefreshTotal(DataGridViewRow r) =>
        r.Cells[ColTotal].Value = (Parse(r.Cells[ColAmount].Value) + Parse(r.Cells[ColTax].Value)).ToString("0.00", CultureInfo.InvariantCulture);

    private void OnCellValueChanged(object? sender, DataGridViewCellEventArgs e)
    {
        if (_updating || e.RowIndex < 0) return;
        var r = _grid.Rows[e.RowIndex];
        string col = _grid.Columns[e.ColumnIndex].Name;
        _updating = true;
        try
        {
            if (col is ColAmount or ColTaxCode)
            {
                if (string.Equals(Convert.ToString(r.Cells[ColTaxCode].Value), Psv8, StringComparison.OrdinalIgnoreCase))
                    r.Cells[ColTax].Value = Math.Round(Parse(r.Cells[ColAmount].Value) * 0.08m, 2, MidpointRounding.AwayFromZero)
                        .ToString("0.00", CultureInfo.InvariantCulture);
            }
            if (col is ColAmount or ColTax or ColTaxCode) RefreshTotal(r);
        }
        finally { _updating = false; }
        UpdateSummary();
    }

    private void UpdateRemoveState() => _remove.Enabled = _grid.Rows.Count > 2 && _grid.CurrentRow != null;

    private void RemoveSelected()
    {
        if (_grid.Rows.Count <= 2 || _grid.CurrentRow == null) return;
        _grid.Rows.Remove(_grid.CurrentRow);
        UpdateSummary();
        UpdateRemoveState();
    }

    private decimal SplitTotal() => _grid.Rows.Cast<DataGridViewRow>().Sum(r => Parse(r.Cells[ColAmount].Value) + Parse(r.Cells[ColTax].Value));

    private void UpdateSummary()
    {
        decimal split = SplitTotal(), remaining = _origTotal - split;
        _summary.Text = Loc.T("claim.split.summary", _origTotal, split, remaining);
        _summary.ForeColor = Math.Abs(remaining) < 0.005m ? Color.FromArgb(22, 128, 61) : Color.FromArgb(185, 28, 28);
    }

    private void Apply()
    {
        _grid.EndEdit();
        if (_grid.Rows.Count < 2)
        {
            MessageBox.Show(this, Loc.T("claim.split.minLines"), Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        for (int i = 0; i < _grid.Rows.Count; i++)
        {
            if (Parse(_grid.Rows[i].Cells[ColAmount].Value) == 0m)
            {
                MessageBox.Show(this, Loc.T("claim.split.zeroAmount", i + 1), Text,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
        }
        decimal remaining = _origTotal - SplitTotal();
        if (Math.Abs(remaining) >= 0.005m &&
            MessageBox.Show(this, Loc.T("claim.split.totalDiffers", Math.Abs(remaining)), Text,
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            return;

        var list = new List<ClaimRecord>();
        for (int i = 0; i < _grid.Rows.Count; i++)
        {
            var r = _grid.Rows[i];
            ClaimRecord c;
            if (i == 0)
            {
                c = _orig with { };
            }
            else
            {
                c = new ClaimRecord
                {
                    ClaimId = 0,
                    Status = ClaimStatus.Pending_Approval,
                    ReviewStatus = ReviewStatus.Pending_Review,
                    ReviewReason = string.Empty,
                    ReviewedBy = string.Empty,
                    ReviewedAt = null,
                    PvNo = string.Empty,
                    Direction = _orig.Direction,
                    FlowType = _orig.FlowType,
                    ReceiptDate = _orig.ReceiptDate,
                    DueDate = _orig.DueDate,
                    StaffId = _orig.StaffId,
                    StaffName = _orig.StaffName,
                    OtherStaffs = _orig.OtherStaffs,
                    VendorName = _orig.VendorName,
                    ReceiptNo = _orig.ReceiptNo,
                    PaymentAccount = _orig.PaymentAccount,
                    PaymentMethodGl = _orig.PaymentMethodGl,
                    SubmittedVia = _orig.SubmittedVia
                };
            }
            c.ProjectId = (Convert.ToString(r.Cells[ColProject].Value) ?? string.Empty).Trim().ToUpperInvariant();
            c.ResolvedGlCode = (Convert.ToString(r.Cells[ColGl].Value) ?? string.Empty).Trim();
            c.Description = Convert.ToString(r.Cells[ColDesc].Value) ?? string.Empty;
            c.Amount = Parse(r.Cells[ColAmount].Value);
            c.TaxCode = Convert.ToString(r.Cells[ColTaxCode].Value) ?? string.Empty;
            c.TaxAmount = Parse(r.Cells[ColTax].Value);
            c.TotalAmount = c.Amount + c.TaxAmount;
            list.Add(c);
        }
        SplitRecords = list;
        DialogResult = DialogResult.OK;
        Close();
    }
}
