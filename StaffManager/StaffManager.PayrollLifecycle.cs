namespace SKSB_App.StaffManager;

using System.Drawing;
using System.Text;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll;
using SKSB_App.Core.Localization;

/// <summary>Payroll run lifecycle UI: review, approve, finalize/lock, and void runs with a full audit trail.</summary>
internal static class PayrollLifecycle
{
    private const int MaxIssuesShown = 15;

    private static string L(string key) => Loc.T("staff.payroll." + key);
    private static string L(string key, params object[] args) => Loc.T("staff.payroll." + key, args);
    private static string Title => L("title");
    private static string YesNo(bool v) => L(v ? "yes" : "no");
    private static string Row(string labelKey, string value) => (L(labelKey) + ":").PadRight(26) + value;

    private static string Rm(decimal v) => "RM " + v.ToString("#,##0.00");

    // =========================================================================
    // Guards
    // =========================================================================
    private static bool CheckAccess()
    {
        if (!AuthContext.CanEdit(ManagerKeys.Staff) || !AuthContext.CanViewSensitive(ManagerKeys.Staff))
        {
            MessageBox.Show(L("noAccess"), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return false;
        }
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show(L("offline"), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return false;
        }
        return true;
    }

    private static PayrollRunLifecycleService NewService() => new(new PostgreSqlService());

    internal static string FormatRunSummary(PayrollRunRecord r) =>
        $"{L("lblRunId")}: {r.RunId}{Environment.NewLine}{L("lblCompany")}: {r.Company}{Environment.NewLine}{L("lblPeriod")}: {r.PayYear:0000}-{r.PayMonth:00}{Environment.NewLine}" +
        $"{L("lblRunType")}: {r.RunType}{Environment.NewLine}{L("lblStatus")}: {r.RunStatus}{Environment.NewLine}{L("lblHeadcount")}: {r.Headcount}{Environment.NewLine}" +
        $"{L("lblGross")}: {Rm(r.TotalGross)}{Environment.NewLine}{L("lblDeductions")}: {Rm(r.TotalDeductions)}{Environment.NewLine}{L("lblNetPay")}: {Rm(r.TotalNet)}";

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
            if (run == null) { MessageBox.Show(L("notFound", runId), Title, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false; }
            var msg = FormatRunSummary(run) + Environment.NewLine + Environment.NewLine + L("approvePrompt");
            if (MessageBox.Show(msg, L("approveTitle"), MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return false;
            svc.ApproveRun(runId, AuthContext.ResolvedUsername);
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(L("approveFailed", ex.Message), Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
            if (run == null) { MessageBox.Show(L("notFound", runId), Title, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false; }

            var issues = svc.GetBlockingValidationIssues(runId);
            if (issues.Count > 0)
            {
                var sb = new StringBuilder();
                sb.AppendLine(L("finalizeBlocked", runId, issues.Count));
                sb.AppendLine();
                foreach (var i in issues.Take(MaxIssuesShown)) sb.AppendLine($"  - {i.StaffName}: {i.Issue}");
                if (issues.Count > MaxIssuesShown)
                {
                    sb.AppendLine(L("moreIssues", issues.Count - MaxIssuesShown));
                    var full = string.Join(Environment.NewLine, issues.Select(i => $"{i.StaffName}: {i.Issue}"));
                    try { Clipboard.SetText(full); } catch { }
                }
                MessageBox.Show(sb.ToString(), L("finalizeBlockedTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            var msg = FormatRunSummary(run) + Environment.NewLine + Environment.NewLine +
                L("finalizeWarn") + Environment.NewLine + Environment.NewLine + L("finalizePrompt");
            if (MessageBox.Show(msg, L("finalizeTitle"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return false;
            svc.FinalizeRun(runId, AuthContext.ResolvedUsername);
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(L("finalizeFailed", ex.Message), Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
            if (run == null) { MessageBox.Show(L("notFound", runId), Title, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false; }
            bool exportLocked = svc.CheckStatutoryExportLocked(runId);

            if (!PromptVoid(run, exportLocked, out string reason, out bool adminOverride)) return false;

            var confirm = FormatRunSummary(run) + Environment.NewLine + Environment.NewLine + L("reasonLine", reason) + Environment.NewLine + Environment.NewLine +
                L("voidConfirm");
            if (MessageBox.Show(confirm, L("confirmVoidTitle"), MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return false;
            svc.VoidRun(runId, AuthContext.ResolvedUsername, reason, adminOverride);
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(L("voidFailed", ex.Message), Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
    }

    private static bool PromptVoid(PayrollRunRecord run, bool exportLocked, out string reason, out bool adminOverride)
    {
        reason = ""; adminOverride = false;
        bool isAdmin = AuthContext.IsAdmin;

        using var form = new Form
        {
            Text = L("voidDlgTitle"),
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
            Text = L("voidExportLocked"),
            AutoSize = false, ForeColor = Color.Firebrick, Visible = exportLocked && !isAdmin
        };
        var chkOverride = new CheckBox
        {
            Text = L("voidOverride"),
            AutoSize = false, Visible = exportLocked && isAdmin
        };
        var lblReason = new Label { Text = L("voidReasonLbl"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var txtReason = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, AcceptsReturn = true };
        var btnCancel = new Button { Text = L("btnCancel"), DialogResult = DialogResult.Cancel, AutoSize = false };
        var btnOk = new Button { Text = L("btnVoidOk"), DialogResult = DialogResult.OK, AutoSize = false, Enabled = false };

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
        var lblCompany = new Label { Text = L("lblCompanyColon"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var cboCompany = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        var btnRefresh = new Button { Text = L("btnRefresh"), AutoSize = false };
        var list = new ListView { View = View.Details, FullRowSelect = true, HideSelection = false, MultiSelect = false, GridLines = true };
        foreach (var h in new[] { "colRunId", "colPeriod", "colCompany", "colType", "colStatus", "colLocked", "colHeadcount", "colGross", "colNet" })
            list.Columns.Add(L(h));
        var txtDetail = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Font = new Font("Consolas", 9F) };
        var btnApprove = new Button { Text = L("btnApprove"), AutoSize = false, Enabled = false };
        var btnFinalize = new Button { Text = L("btnFinalize"), AutoSize = false, Enabled = false };
        var btnVoid = new Button { Text = L("btnVoid"), AutoSize = false, Enabled = false };
        var btnClose = new Button { Text = L("btnClose"), DialogResult = DialogResult.Cancel, AutoSize = false };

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
            sb.AppendLine(Row("lblRunId", r.RunId.ToString()));
            sb.AppendLine(Row("lblCompany", r.Company));
            sb.AppendLine(Row("lblPeriod", $"{r.PayYear:0000}-{r.PayMonth:00}"));
            sb.AppendLine(Row("lblRunType", r.RunType));
            sb.AppendLine(Row("lblStatus", r.RunStatus));
            sb.AppendLine(Row("lblLocked", YesNo(r.IsLocked)));
            sb.AppendLine(Row("lblStatExportLocked", YesNo(r.StatutoryExportLocked)));
            if (r.ReplacesRunId.HasValue) sb.AppendLine(Row("lblReplaces", r.ReplacesRunId.ToString()!));
            sb.AppendLine();
            sb.AppendLine(Row("lblHeadcount", r.Headcount.ToString()));
            sb.AppendLine(Row("lblGross", Rm(r.TotalGross)));
            sb.AppendLine(Row("lblDeductions", Rm(r.TotalDeductions)));
            sb.AppendLine(Row("lblNetPay", Rm(r.TotalNet)));
            sb.AppendLine(Row("lblEpf", $"{Rm(r.TotalEpfEmp)} / {Rm(r.TotalEpfEmpr)}"));
            sb.AppendLine(Row("lblSocso", $"{Rm(r.TotalSocsoEmp)} / {Rm(r.TotalSocsoEmpr)}"));
            sb.AppendLine(Row("lblEis", $"{Rm(r.TotalEisEmp)} / {Rm(r.TotalEisEmpr)}"));
            sb.AppendLine(Row("lblHrdf", Rm(r.TotalHrdf)));
            sb.AppendLine(Row("lblPcb", Rm(r.TotalPcb)));
            sb.AppendLine();
            sb.AppendLine(Row("lblCreated", $"{r.CreatedBy} / {r.CreatedAt:yyyy-MM-dd HH:mm}"));
            if (!string.IsNullOrWhiteSpace(r.FinalizedBy)) sb.AppendLine(Row("lblFinalized", $"{r.FinalizedBy} / {r.FinalizedAt:yyyy-MM-dd HH:mm}"));
            if (!string.IsNullOrWhiteSpace(r.VoidedBy))
            {
                sb.AppendLine(Row("lblVoided", $"{r.VoidedBy} / {r.VoidedAt:yyyy-MM-dd HH:mm}"));
                sb.AppendLine(Row("lblVoidReason", r.VoidReason ?? ""));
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
                    MessageBox.Show(L("loadFailed", ex.Message), Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    runs = new();
                }

                string? current = cboCompany.SelectedItem?.ToString();
                cboCompany.Items.Clear();
                cboCompany.Items.Add(L("allCompanies"));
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
                        r.RunId.ToString(), $"{r.PayYear:0000}-{r.PayMonth:00}", r.Company, r.RunType, r.RunStatus, YesNo(r.IsLocked),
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
