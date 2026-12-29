namespace SKSB_App.StaffManager;

using System.Diagnostics;
using System.Drawing;
using System.Text;
using Npgsql;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll;

/// <summary>Admin review/approval dialog for statutory regulation proposals (EPF, SOCSO, EIS, HRDF, PCB).</summary>
internal static class StatutoryReview
{
    private const string Title = "Statutory Regulation Proposals";
    private const string SchemaFile = "Core/Integration/Database/Schema/payroll_statutory_governance.sql";

    private static PayrollStatutoryProposalService NewService() => new(new PostgreSqlService());

    private static bool IsMissingTable(Exception ex)
    {
        for (var e = ex; e != null; e = e.InnerException!)
            if (e is PostgresException { SqlState: "42P01" }) return true;
        return false;
    }

    private static string Rm(decimal v) => v.ToString("#,##0.00");

    private static DataGridView NewGrid(params string[] columns)
    {
        var g = new DataGridView
        {
            Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false, RowHeadersVisible = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, BackgroundColor = SystemColors.Window,
        };
        foreach (var c in columns) g.Columns.Add(c, c);
        return g;
    }

    // =========================================================================
    // Entry point
    // =========================================================================
    public static void ShowDialog()
    {
        if (!AuthContext.IsAdmin)
        {
            MessageBox.Show("Reviewing statutory proposals is restricted to administrators.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show("Statutory proposals require a server connection. Please go online and try again.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var svc = NewService();
        IReadOnlyList<StatutoryProposalRecord> rows;
        int pending;
        try { rows = svc.ListProposals("PENDING"); pending = svc.GetPendingCount(); }
        catch (Exception ex) when (IsMissingTable(ex))
        {
            MessageBox.Show($"The statutory proposals table does not exist yet.\n\nApply '{SchemaFile}' to the database first, then reopen this dialog.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Failed to load proposals: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        using var form = new Form
        {
            Text = Title, ClientSize = new Size(1060, 680), StartPosition = FormStartPosition.CenterScreen,
            MinimizeBox = false, MinimumSize = new Size(900, 560), Font = SystemFonts.MessageBoxFont,
            AutoScaleMode = AutoScaleMode.Font, Padding = new Padding(8),
        };

        // ---- Top bar ----
        var top = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Padding = new Padding(0, 0, 0, 6) };
        var cmbStatus = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 120, Margin = new Padding(4, 2, 8, 2) };
        cmbStatus.Items.AddRange(new object[] { "PENDING", "APPLIED", "REJECTED", "ALL" });
        cmbStatus.SelectedIndex = 0;
        var btnRefresh = new Button { Text = "Refresh", AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(8, 1, 8, 1), Margin = new Padding(0, 1, 8, 1) };
        var lblPending = new Label { AutoSize = true, Padding = new Padding(4, 5, 0, 0) };
        top.Controls.AddRange(new Control[] { new Label { Text = "Status:", AutoSize = true, Padding = new Padding(0, 5, 0, 0) }, cmbStatus, btnRefresh, lblPending });

        // ---- Bottom buttons ----
        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, FlowDirection = FlowDirection.RightToLeft, WrapContents = false, Padding = new Padding(0, 8, 0, 0) };
        var btnClose = new Button { Text = "Close", AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, MinimumSize = new Size(90, 32), Padding = new Padding(10, 0, 10, 0), Margin = new Padding(8, 0, 0, 0), DialogResult = DialogResult.Cancel };
        var btnCopy = new Button { Text = "Copy Issue Brief", AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, MinimumSize = new Size(120, 32), Padding = new Padding(10, 0, 10, 0), Margin = new Padding(8, 0, 0, 0) };
        var btnReject = new Button { Text = "Reject", AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, MinimumSize = new Size(90, 32), Padding = new Padding(10, 0, 10, 0), Margin = new Padding(8, 0, 0, 0), Enabled = false };
        var btnApprove = new Button { Text = "Approve && Schedule", AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, MinimumSize = new Size(140, 32), Padding = new Padding(10, 0, 10, 0), Margin = new Padding(8, 0, 0, 0), Enabled = false };
        bottom.Controls.AddRange(new Control[] { btnClose, btnCopy, btnReject, btnApprove });
        form.CancelButton = btnClose;

        // ---- Main split ----
        var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal };
        var gridList = NewGrid("ID", "Status", "Scheme", "Residency", "Effective", "Type", "Diff Summary", "Created");
        split.Panel1.Controls.Add(gridList);

        var lblMeta = new Label { Dock = DockStyle.Top, Height = 38, Padding = new Padding(2, 4, 2, 0), ForeColor = SystemColors.ControlText };
        var lnkSource = new LinkLabel { Dock = DockStyle.Top, Height = 20, Padding = new Padding(2, 0, 0, 0), AutoEllipsis = true };
        var gridDiff = NewGrid("Key", "Current", "Proposed");
        var lblDiffHeader = new Label { Text = "Config Diff", Dock = DockStyle.Top, Height = 36, Padding = new Padding(2, 4, 2, 4), TextAlign = ContentAlignment.BottomLeft };
        var gridParity = NewGrid("Wage", "Cur EE", "Prop EE", "Delta EE", "Cur ER", "Prop ER", "Delta ER");
        var lblParity = new Label { Dock = DockStyle.Top, Height = 36, Padding = new Padding(2, 4, 2, 4), TextAlign = ContentAlignment.BottomLeft };
        var txtRemarks = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical };
        var grpRemarks = new GroupBox { Text = "Remarks", Dock = DockStyle.Bottom, Height = 70, Padding = new Padding(6, 4, 6, 6) };
        grpRemarks.Controls.Add(txtRemarks);

        var inner = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Vertical };
        var diffHost = new Panel { Dock = DockStyle.Fill };
        diffHost.Controls.Add(gridDiff);
        diffHost.Controls.Add(lblDiffHeader);
        inner.Panel1.Controls.Add(diffHost);
        var parityHost = new Panel { Dock = DockStyle.Fill };
        parityHost.Controls.Add(gridParity);
        parityHost.Controls.Add(lblParity);
        inner.Panel2.Controls.Add(parityHost);

        split.Panel2.Controls.Add(inner);
        split.Panel2.Controls.Add(grpRemarks);
        split.Panel2.Controls.Add(lnkSource);
        split.Panel2.Controls.Add(lblMeta);

        form.Controls.Add(split);
        form.Controls.Add(top);
        form.Controls.Add(bottom);
        form.Shown += (_, _) => { split.SplitterDistance = Math.Max(120, split.Height * 35 / 100); inner.SplitterDistance = inner.Width / 2; };

        // ---- State ----
        StatutoryProposalRecord? selected = null;
        var loading = false;

        void ClearDetail()
        {
            selected = null;
            lblMeta.Text = "Select a proposal above to inspect its details.";
            lnkSource.Text = ""; lnkSource.Links.Clear(); lblParity.Text = "RM Impact Parity";
            gridDiff.Rows.Clear(); gridParity.Rows.Clear(); txtRemarks.Text = ""; txtRemarks.ReadOnly = true;
            btnApprove.Enabled = btnReject.Enabled = false;
        }

        void ShowDetail(long id)
        {
            ClearDetail();
            StatutoryProposalDetail? d;
            try { d = svc.GetProposalDetail(id); }
            catch (Exception ex) { lblMeta.Text = "Failed to load detail: " + ex.Message; return; }
            if (d == null) { lblMeta.Text = $"Proposal #{id} not found."; return; }

            var p = d.Proposal;
            selected = p;
            lblMeta.Text = $"#{p.ProposalId}  {p.Scheme} / {p.ResidencyGroup}  Effective {p.EffectiveFrom:yyyy-MM-dd}  Status {p.Status}  Type {p.ChangeType}\n" +
                           $"Reviewer: {p.ReviewedBy ?? "-"}   Applied config ID: {(p.AppliedConfigId?.ToString() ?? "-")}   Current rule from {(d.CurrentEffectiveFrom?.ToString("yyyy-MM-dd") ?? "none")}";
            lnkSource.Text = "Source: " + (string.IsNullOrWhiteSpace(p.SourceUrl) ? "-" : p.SourceUrl);
            if (!string.IsNullOrWhiteSpace(p.SourceUrl)) lnkSource.Links.Add(8, p.SourceUrl.Length, p.SourceUrl);

            foreach (var x in d.ConfigDiffs) gridDiff.Rows.Add(x.Key, x.CurrentValue ?? "(absent)", x.ProposedValue ?? "(absent)");

            if (d.ParityReport is { } r)
            {
                foreach (var row in r.Rows)
                    gridParity.Rows.Add(Rm(row.MonthlyWage), Rm(row.CurrentEe), Rm(row.ProposedEe), Rm(row.DeltaEe), Rm(row.CurrentEr), Rm(row.ProposedEr), Rm(row.DeltaEr));
                lblParity.Text = $"{(r.HasImpact ? "Impact detected" : "No RM impact")}. Max |delta| EE RM {Rm(r.MaxAbsDeltaEe)}, ER RM {Rm(r.MaxAbsDeltaEr)}. {r.DiffSummary}";
            }
            else if (d.ParityError != null) lblParity.Text = "Parity check failed: " + d.ParityError;
            else if (string.Equals(p.ChangeType, "CODE_OR_FORMAT_CHANGE", StringComparison.OrdinalIgnoreCase))
                lblParity.Text = "CODE_OR_FORMAT_CHANGE: requires a code deployment; it cannot be applied as data.";

            var isPending = string.Equals(p.Status, "PENDING", StringComparison.OrdinalIgnoreCase);
            txtRemarks.Text = p.Remarks ?? "";
            txtRemarks.ReadOnly = !isPending;
            btnReject.Enabled = isPending;
            btnApprove.Enabled = isPending && string.Equals(p.ChangeType, "DATA_ONLY", StringComparison.OrdinalIgnoreCase);
        }

        bool Reload()
        {
            loading = true;
            try
            {
                var list = svc.ListProposals(cmbStatus.SelectedItem?.ToString());
                pending = svc.GetPendingCount();
                gridList.Rows.Clear();
                foreach (var p in list)
                    gridList.Rows.Add(p.ProposalId, p.Status, p.Scheme, p.ResidencyGroup, p.EffectiveFrom.ToString("yyyy-MM-dd"), p.ChangeType, p.DiffSummary, p.CreatedAt.ToLocalTime().ToString("yyyy-MM-dd HH:mm"));
                lblPending.Text = $"Pending: {pending}";
                ClearDetail();
                gridList.ClearSelection();
                return true;
            }
            catch (Exception ex) when (IsMissingTable(ex))
            {
                MessageBox.Show($"The statutory proposals table does not exist yet.\n\nApply '{SchemaFile}' to the database first.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to load proposals: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            finally { loading = false; }
        }

        // ---- Events ----
        gridList.SelectionChanged += (_, _) =>
        {
            if (loading || gridList.CurrentRow is not { } row || row.Cells[0].Value is not long id) return;
            ShowDetail(id);
        };
        cmbStatus.SelectedIndexChanged += (_, _) => Reload();
        btnRefresh.Click += (_, _) => Reload();

        lnkSource.LinkClicked += (_, e) =>
        {
            var url = e.Link?.LinkData as string;
            if (Uri.TryCreate(url, UriKind.Absolute, out var uri) && (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps))
            {
                try { Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true }); }
                catch (Exception ex) { MessageBox.Show("Could not open link: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            }
            else MessageBox.Show("Only http/https source links can be opened.", Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        };

        btnApprove.Click += (_, _) =>
        {
            if (selected is not { } p) return;
            var msg = $"Approve and schedule this rule change?\n\nScheme: {p.Scheme}\nResidency: {p.ResidencyGroup}\nEffective: {p.EffectiveFrom:yyyy-MM-dd}\nSummary: {p.DiffSummary}";
            if (MessageBox.Show(msg, "Approve & Schedule", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            try
            {
                var cfgId = svc.ApproveAndApplyProposal(p.ProposalId, AuthContext.ResolvedUsername);
                MessageBox.Show($"Proposal #{p.ProposalId} applied as config #{cfgId}.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Reload();
            }
            catch (Exception ex) { MessageBox.Show("Approve failed: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error); }
        };

        btnReject.Click += (_, _) =>
        {
            if (selected is not { } p) return;
            if (MessageBox.Show($"Reject proposal #{p.ProposalId} ({p.Scheme} / {p.ResidencyGroup})?", "Reject", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            try
            {
                if (!svc.RejectProposal(p.ProposalId, AuthContext.ResolvedUsername, txtRemarks.Text))
                    MessageBox.Show("The proposal is no longer pending.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Reload();
            }
            catch (Exception ex) { MessageBox.Show("Reject failed: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error); }
        };

        btnCopy.Click += (_, _) =>
        {
            if (selected is not { } p) return;
            var sb = new StringBuilder();
            sb.AppendLine($"Proposal #{p.ProposalId}");
            sb.AppendLine($"Scheme: {p.Scheme}");
            sb.AppendLine($"Residency: {p.ResidencyGroup}");
            sb.AppendLine($"Effective: {p.EffectiveFrom:yyyy-MM-dd}");
            sb.AppendLine($"Change Type: {p.ChangeType}");
            sb.AppendLine($"Source URL: {p.SourceUrl}");
            sb.AppendLine($"Source Hash: {p.SourceHash}");
            sb.AppendLine($"Remarks: {txtRemarks.Text}");
            try { Clipboard.SetText(sb.ToString()); }
            catch (Exception ex) { MessageBox.Show("Could not copy: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        };

        lblPending.Text = $"Pending: {pending}";
        loading = true;
        foreach (var p in rows)
            gridList.Rows.Add(p.ProposalId, p.Status, p.Scheme, p.ResidencyGroup, p.EffectiveFrom.ToString("yyyy-MM-dd"), p.ChangeType, p.DiffSummary, p.CreatedAt.ToLocalTime().ToString("yyyy-MM-dd HH:mm"));
        gridList.ClearSelection();
        loading = false;
        ClearDetail();

        form.ShowDialog();
    }
}
