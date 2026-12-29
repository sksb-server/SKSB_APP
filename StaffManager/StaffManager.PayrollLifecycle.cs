namespace SKSB_App.StaffManager;

using System.Drawing;
using System.Text;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll;

/// <summary>Payroll run lifecycle UI: review, approve, finalize/lock, and void runs with a full audit trail.</summary>
internal static class PayrollLifecycle
{
    private const string Title = "Payroll Lifecycle";
    private const string AllCompanies = "(All Companies)";
    private const int MaxIssuesShown = 15;

    private static string Rm(decimal v) => "RM " + v.ToString("#,##0.00");

    // =========================================================================
    // Guards
    // =========================================================================
    private static bool CheckAccess()
    {
        if (!AuthContext.CanEdit(ManagerKeys.Staff) || !AuthContext.CanViewSensitive(ManagerKeys.Staff))
        {
            MessageBox.Show("You do not have access to manage payroll runs.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return false;
        }
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show("Payroll lifecycle actions require a server connection. Please go online and try again.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return false;
        }
        return true;
    }

    private static PayrollRunLifecycleService NewService() => new(new PostgreSqlService());

    internal static string FormatRunSummary(PayrollRunRecord r) =>
        $"Run ID: {r.RunId}{Environment.NewLine}Company: {r.Company}{Environment.NewLine}Period: {r.PayYear:0000}-{r.PayMonth:00}{Environment.NewLine}" +
        $"Run Type: {r.RunType}{Environment.NewLine}Status: {r.RunStatus}{Environment.NewLine}Headcount: {r.Headcount}{Environment.NewLine}" +
        $"Gross: {Rm(r.TotalGross)}{Environment.NewLine}Deductions: {Rm(r.TotalDeductions)}{Environment.NewLine}Net Pay: {Rm(r.TotalNet)}";

    // =========================================================================
    // Confirm-and-act helpers (return true when the action was performed)
    // =========================================================================
    public static bool ConfirmAndApprove(long runId)
    {
        if (!CheckAccess()) return false;
        try
        {
            var svc = NewService();
            var run = svc.GetRun(runId);
            if (run == null) { MessageBox.Show($"Payroll run #{runId} was not found.", Title, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false; }
            var msg = FormatRunSummary(run) + Environment.NewLine + Environment.NewLine + "Approve this run?";
            if (MessageBox.Show(msg, "Approve Payroll Run", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return false;
            svc.ApproveRun(runId, AuthContext.ResolvedUsername);
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Approve failed: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
    }

    public static bool ConfirmAndFinalize(long runId)
    {
        if (!CheckAccess()) return false;
        try
        {
            var svc = NewService();
            var run = svc.GetRun(runId);
            if (run == null) { MessageBox.Show($"Payroll run #{runId} was not found.", Title, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false; }

            var issues = svc.GetBlockingValidationIssues(runId);
            if (issues.Count > 0)
            {
                var sb = new StringBuilder();
                sb.AppendLine($"Run #{runId} has {issues.Count} blocking issue(s) and cannot be finalized:");
                sb.AppendLine();
                foreach (var i in issues.Take(MaxIssuesShown)) sb.AppendLine($"  - {i.StaffName}: {i.Issue}");
                if (issues.Count > MaxIssuesShown)
                {
                    sb.AppendLine($"  ... and {issues.Count - MaxIssuesShown} more (full list copied to clipboard).");
                    var full = string.Join(Environment.NewLine, issues.Select(i => $"{i.StaffName}: {i.Issue}"));
                    try { Clipboard.SetText(full); } catch { }
                }
                MessageBox.Show(sb.ToString(), "Finalize Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            var msg = FormatRunSummary(run) + Environment.NewLine + Environment.NewLine +
                "Finalizing will LOCK this run. Locked runs cannot be edited and can only be voided with a reason." + Environment.NewLine + Environment.NewLine + "Finalize && lock this run?";
            if (MessageBox.Show(msg.Replace("&&", "&"), "Finalize Payroll Run", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return false;
            svc.FinalizeRun(runId, AuthContext.ResolvedUsername);
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Finalize failed: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
    }

    public static bool ConfirmAndVoid(long runId)
    {
        if (!CheckAccess()) return false;
        try
        {
            var svc = NewService();
            var run = svc.GetRun(runId);
            if (run == null) { MessageBox.Show($"Payroll run #{runId} was not found.", Title, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false; }
            bool exportLocked = svc.CheckStatutoryExportLocked(runId);

            if (!PromptVoid(run, exportLocked, out string reason, out bool adminOverride)) return false;

            var confirm = FormatRunSummary(run) + Environment.NewLine + Environment.NewLine + $"Reason: {reason}" + Environment.NewLine + Environment.NewLine +
                "Voiding is permanent and cannot be undone. Void this run?";
            if (MessageBox.Show(confirm, "Confirm Void", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return false;
            svc.VoidRun(runId, AuthContext.ResolvedUsername, reason, adminOverride);
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Void failed: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
    }

    private static bool PromptVoid(PayrollRunRecord run, bool exportLocked, out string reason, out bool adminOverride)
    {
        reason = ""; adminOverride = false;
        bool isAdmin = AuthContext.IsAdmin;

        using var form = new Form
        {
            Text = "Void Payroll Run",
            StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            AutoScaleMode = AutoScaleMode.None,
            Font = new Font("Segoe UI", 9F)
        };
        var lblSummary = new Label { Text = FormatRunSummary(run), AutoSize = false, TextAlign = ContentAlignment.TopLeft };
        var lblWarn = new Label
        {
            Text = "Downstream statutory export is locked. An administrator override is required to void this run.",
            AutoSize = false, ForeColor = Color.Firebrick, Visible = exportLocked && !isAdmin
        };
        var chkOverride = new CheckBox
        {
            Text = "Admin override: void despite locked statutory export",
            AutoSize = false, Visible = exportLocked && isAdmin
        };
        var lblReason = new Label { Text = "Void reason (required):", AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var txtReason = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, AcceptsReturn = true };
        var btnCancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = false };
        var btnOk = new Button { Text = "Void Run", DialogResult = DialogResult.OK, AutoSize = false, Enabled = false };

        void UpdateOk() => btnOk.Enabled = txtReason.Text.Trim().Length > 0 && (!exportLocked || (isAdmin && chkOverride.Checked));
        txtReason.TextChanged += (_, _) => UpdateOk();
        chkOverride.CheckedChanged += (_, _) => UpdateOk();

        form.Controls.AddRange(new Control[] { lblSummary, lblWarn, chkOverride, lblReason, txtReason, btnCancel, btnOk });
        form.CancelButton = btnCancel;

        float scale = 1f;
        int S(int px) => (int)Math.Round(px * scale);
        void LayoutControls()
        {
            scale = form.DeviceDpi / 96f;
            int pad = S(16), gap = S(10), contentW = S(460);
            int y = pad;
            int sumH = TextRenderer.MeasureText(lblSummary.Text, form.Font, new Size(contentW, int.MaxValue), TextFormatFlags.WordBreak).Height + S(6);
            lblSummary.SetBounds(pad, y, contentW, sumH); y += sumH + gap;
            if (lblWarn.Visible)
            {
                int h = TextRenderer.MeasureText(lblWarn.Text, form.Font, new Size(contentW, int.MaxValue), TextFormatFlags.WordBreak).Height + S(6);
                lblWarn.SetBounds(pad, y, contentW, h); y += h + gap;
            }
            if (chkOverride.Visible) { chkOverride.SetBounds(pad, y, contentW, S(24)); y += S(24) + gap; }
            lblReason.SetBounds(pad, y, contentW, S(22)); y += S(22);
            txtReason.SetBounds(pad, y, contentW, S(80)); y += S(80) + gap;
            int btnW = S(100), btnH = S(30);
            btnOk.SetBounds(pad + contentW - btnW, y, btnW, btnH);
            btnCancel.SetBounds(btnOk.Left - S(8) - btnW, y, btnW, btnH);
            y += btnH;
            form.ClientSize = new Size(pad * 2 + contentW, y + pad);
        }
        LayoutControls();
        form.Load += (_, _) => LayoutControls();
        form.DpiChanged += (_, _) => LayoutControls();

        if (form.ShowDialog() != DialogResult.OK) return false;
        reason = txtReason.Text.Trim();
        adminOverride = exportLocked && isAdmin && chkOverride.Checked;
        return reason.Length > 0;
    }

    // =========================================================================
    // Manager dialog
    // =========================================================================
    public static void ManageRuns(long? preselectedRunId = null)
    {
        if (!CheckAccess()) return;

        PayrollRunLifecycleService svc;
        try
        {
            svc = NewService();
            svc.EnsureLifecycleSchema();
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        using var form = new Form
        {
            Text = Title,
            StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.Sizable,
            MaximizeBox = false,
            MinimizeBox = false,
            AutoScaleMode = AutoScaleMode.None,
            Font = new Font("Segoe UI", 9F)
        };
        var lblCompany = new Label { Text = "Company:", AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var cboCompany = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        var btnRefresh = new Button { Text = "Refresh", AutoSize = false };
        var list = new ListView { View = View.Details, FullRowSelect = true, HideSelection = false, MultiSelect = false, GridLines = true };
        foreach (var h in new[] { "Run ID", "Period", "Company", "Type", "Status", "Locked", "Headcount", "Gross", "Net Pay" })
            list.Columns.Add(h);
        var txtDetail = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Font = new Font("Consolas", 9F) };
        var btnApprove = new Button { Text = "Approve Run...", AutoSize = false, Enabled = false };
        var btnFinalize = new Button { Text = "Finalize && Lock...", AutoSize = false, Enabled = false };
        var btnVoid = new Button { Text = "Void Run...", AutoSize = false, Enabled = false };
        var btnClose = new Button { Text = "Close", DialogResult = DialogResult.Cancel, AutoSize = false };

        form.Controls.AddRange(new Control[] { lblCompany, cboCompany, btnRefresh, list, txtDetail, btnApprove, btnFinalize, btnVoid, btnClose });
        form.CancelButton = btnClose;

        List<PayrollRunRecord> runs = new();
        bool loading = false;

        PayrollRunRecord? Selected() => list.SelectedItems.Count > 0 ? list.SelectedItems[0].Tag as PayrollRunRecord : null;

        void ShowDetail()
        {
            var r = Selected();
            if (r == null)
            {
                txtDetail.Text = "";
                btnApprove.Enabled = btnFinalize.Enabled = btnVoid.Enabled = false;
                return;
            }
            var sb = new StringBuilder();
            sb.AppendLine($"Run ID:                   {r.RunId}");
            sb.AppendLine($"Company:                  {r.Company}");
            sb.AppendLine($"Period:                   {r.PayYear:0000}-{r.PayMonth:00}");
            sb.AppendLine($"Run Type:                 {r.RunType}");
            sb.AppendLine($"Status:                   {r.RunStatus}");
            sb.AppendLine($"Locked:                   {(r.IsLocked ? "Yes" : "No")}");
            sb.AppendLine($"Statutory Export Locked:  {(r.StatutoryExportLocked ? "Yes" : "No")}");
            if (r.ReplacesRunId.HasValue) sb.AppendLine($"Replaces Run ID:          {r.ReplacesRunId}");
            sb.AppendLine();
            sb.AppendLine($"Headcount:                {r.Headcount}");
            sb.AppendLine($"Gross:                    {Rm(r.TotalGross)}");
            sb.AppendLine($"Deductions:               {Rm(r.TotalDeductions)}");
            sb.AppendLine($"Net Pay:                  {Rm(r.TotalNet)}");
            sb.AppendLine($"EPF (EE / ER):            {Rm(r.TotalEpfEmp)} / {Rm(r.TotalEpfEmpr)}");
            sb.AppendLine($"SOCSO (EE / ER):          {Rm(r.TotalSocsoEmp)} / {Rm(r.TotalSocsoEmpr)}");
            sb.AppendLine($"EIS (EE / ER):            {Rm(r.TotalEisEmp)} / {Rm(r.TotalEisEmpr)}");
            sb.AppendLine($"HRDF (ER):                {Rm(r.TotalHrdf)}");
            sb.AppendLine($"PCB:                      {Rm(r.TotalPcb)}");
            sb.AppendLine();
            sb.AppendLine($"Created By / At:          {r.CreatedBy} / {r.CreatedAt:yyyy-MM-dd HH:mm}");
            if (!string.IsNullOrWhiteSpace(r.FinalizedBy)) sb.AppendLine($"Finalized By / At:        {r.FinalizedBy} / {r.FinalizedAt:yyyy-MM-dd HH:mm}");
            if (!string.IsNullOrWhiteSpace(r.VoidedBy))
            {
                sb.AppendLine($"Voided By / At:           {r.VoidedBy} / {r.VoidedAt:yyyy-MM-dd HH:mm}");
                sb.AppendLine($"Void Reason:              {r.VoidReason}");
            }
            txtDetail.Text = sb.ToString();

            btnApprove.Enabled = !r.IsLocked && r.RunStatus is PayrollRunStatuses.Shadow or PayrollRunStatuses.Draft;
            btnFinalize.Enabled = !r.IsLocked && r.RunStatus == PayrollRunStatuses.Approved;
            btnVoid.Enabled = r.RunStatus != PayrollRunStatuses.Voided;
        }

        void Reload(long? keepRunId)
        {
            loading = true;
            try
            {
                try { runs = svc.ListRuns(limit: 200).ToList(); }
                catch (Exception ex)
                {
                    MessageBox.Show("Failed to load payroll runs: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    runs = new();
                }

                string? current = cboCompany.SelectedItem?.ToString();
                cboCompany.Items.Clear();
                cboCompany.Items.Add(AllCompanies);
                foreach (var c in runs.Select(r => r.Company).Distinct().OrderBy(c => c)) cboCompany.Items.Add(c);
                int idx = current != null ? cboCompany.Items.IndexOf(current) : 0;
                cboCompany.SelectedIndex = idx >= 0 ? idx : 0;

                string? filter = cboCompany.SelectedIndex > 0 ? cboCompany.SelectedItem?.ToString() : null;
                list.BeginUpdate();
                list.Items.Clear();
                foreach (var r in runs.Where(r => filter == null || r.Company == filter))
                {
                    var item = new ListViewItem(new[]
                    {
                        r.RunId.ToString(), $"{r.PayYear:0000}-{r.PayMonth:00}", r.Company, r.RunType, r.RunStatus, r.IsLocked ? "Yes" : "No",
                        r.Headcount.ToString(), r.TotalGross.ToString("#,##0.00"), r.TotalNet.ToString("#,##0.00")
                    }) { Tag = r };
                    list.Items.Add(item);
                    if (keepRunId.HasValue && r.RunId == keepRunId.Value) { item.Selected = true; item.EnsureVisible(); }
                }
                list.EndUpdate();
            }
            finally { loading = false; }
            ShowDetail();
        }

        cboCompany.SelectedIndexChanged += (_, _) => { if (!loading) Reload(Selected()?.RunId); };
        btnRefresh.Click += (_, _) => Reload(Selected()?.RunId);
        list.SelectedIndexChanged += (_, _) => { if (!loading) ShowDetail(); };

        void Act(Func<long, bool> action)
        {
            var r = Selected();
            if (r == null) return;
            long id = r.RunId;
            action(id);
            Reload(id);
        }
        btnApprove.Click += (_, _) => Act(ConfirmAndApprove);
        btnFinalize.Click += (_, _) => Act(ConfirmAndFinalize);
        btnVoid.Click += (_, _) => Act(ConfirmAndVoid);

        float scale = 1f;
        int S(int px) => (int)Math.Round(px * scale);
        void LayoutControls()
        {
            scale = form.DeviceDpi / 96f;
            int pad = S(12), gap = S(8);
            int cw = form.ClientSize.Width - pad * 2;
            int y = pad;
            int rowH = S(26);
            int lblW = TextRenderer.MeasureText(lblCompany.Text, form.Font).Width + S(8);
            lblCompany.SetBounds(pad, y, lblW, rowH);
            cboCompany.SetBounds(pad + lblW + gap, y, S(260), rowH);
            btnRefresh.SetBounds(cboCompany.Right + gap, y, S(90), rowH);
            y += rowH + gap;

            int btnH = S(30);
            int bottomY = form.ClientSize.Height - pad - btnH;
            int detailH = S(210);
            int listH = Math.Max(S(120), bottomY - gap - detailH - gap - y);
            list.SetBounds(pad, y, cw, listH);
            int[] widths = { 60, 70, 200, 70, 80, 55, 80, 100, 100 };
            for (int i = 0; i < list.Columns.Count; i++) list.Columns[i].Width = S(widths[i]);
            y += listH + gap;
            txtDetail.SetBounds(pad, y, cw, detailH);

            int bw = S(140);
            btnClose.SetBounds(pad + cw - S(90), bottomY, S(90), btnH);
            btnVoid.SetBounds(btnClose.Left - gap - S(110), bottomY, S(110), btnH);
            btnFinalize.SetBounds(btnVoid.Left - gap - bw, bottomY, bw, btnH);
            btnApprove.SetBounds(btnFinalize.Left - gap - bw, bottomY, bw, btnH);
        }

        form.Load += (_, _) =>
        {
            scale = form.DeviceDpi / 96f;
            form.ClientSize = new Size(S(820), S(620));
            LayoutControls();
            Reload(preselectedRunId);
        };
        form.DpiChanged += (_, _) => LayoutControls();
        form.Resize += (_, _) => LayoutControls();

        form.ShowDialog();
    }
}
