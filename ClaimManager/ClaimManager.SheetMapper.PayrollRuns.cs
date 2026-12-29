namespace SKSB_App.ClaimManager;

using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Text;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll;
using SKSB_App.Core.Integration.Payroll.Exports;
using SKSB_App.Core.Localization;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Validation;

/// <summary>"Payroll Runs" sheet: lifecycle view of payroll_runs (Pending Review -> Approved -> Finalized -> Voided) driven from the Status column.</summary>
internal static partial class SheetMapper
{
    // =========================================================================
    // 1. BASELINE + PENDING TRANSITIONS
    // =========================================================================
    private static Dictionary<long, PayrollRunRecord> _payrollRunBaseline = new();
    private static List<PendingPayrollTransition> _pendingPayrollTransitions = new();

    internal sealed record PendingPayrollTransition(long RunId, string FromStatus, string ToStatus, string Reason);

    internal static bool HasPendingPayrollTransitions => _pendingPayrollTransitions.Count > 0;

    private static bool CanUsePayroll() => AuthContext.CanViewSensitive(ManagerKeys.Staff) || AuthContext.IsAdmin;

    private static string CanonStatus(string? s)
    {
        string t = (s ?? string.Empty).Trim();
        return string.Equals(t, PayrollRunStatuses.Draft, StringComparison.OrdinalIgnoreCase)
            || string.Equals(t, PayrollRunStatuses.Shadow, StringComparison.OrdinalIgnoreCase)
            ? PayrollRunStatuses.PendingReview : t;
    }

    // =========================================================================
    // 2. POPULATE
    // =========================================================================
    internal static void PopulatePayrollRunsTable(object wbObj)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, PayrollRunsSheetAliases, PayrollRunsSheetName);
            if (ws == null)
            {
                AppLogger.Warn($"[ClaimManager] Worksheet '{PayrollRunsSheetName}' was not found; payroll runs were not written.");
                return;
            }
            if (ServerEnvironment.IsOffline || !CanUsePayroll())
            {
                AppLogger.Warn("[ClaimManager] Payroll Runs not refreshed (offline or no payroll access).");
                return;
            }

            var svc = new PayrollRunLifecycleService(new PostgreSqlService());
            var runs = svc.ListRuns(limit: 100);
            var totals = svc.GetRunPayoutTotals(runs.Select(r => r.RunId));

            var baseline = new Dictionary<long, PayrollRunRecord>();
            var rows = new List<PayrollRunSheetRow>();
            foreach (var r in runs)
            {
                baseline[r.RunId] = r with { RunStatus = CanonStatus(r.RunStatus) };
                totals.TryGetValue(r.RunId, out var t);
                rows.Add(new PayrollRunSheetRow
                {
                    RunId = r.RunId,
                    Company = r.Company,
                    PayYear = r.PayYear,
                    PayMonth = r.PayMonth,
                    PeriodStart = DateOnly.FromDateTime(r.PeriodStart),
                    PeriodEnd = DateOnly.FromDateTime(r.PeriodEnd),
                    Headcount = r.Headcount,
                    TotalGross = r.TotalGross,
                    TotalDeductions = r.TotalDeductions,
                    TotalNet = r.TotalNet,
                    TotalEpfEmpr = r.TotalEpfEmpr,
                    TotalSocsoEisEmpr = r.TotalSocsoEmpr + r.TotalEisEmpr,
                    TotalPcb = r.TotalPcb,
                    TotalHrdf = r.TotalHrdf,
                    TotalCompanyCashOut = r.TotalNet + r.TotalEpfEmp + r.TotalEpfEmpr + r.TotalSocsoEmp + r.TotalSocsoEmpr
                        + r.TotalEisEmp + r.TotalEisEmpr + r.TotalPcb + r.TotalHrdf,
                    PaidAmount = t.Paid,
                    UnpaidAmount = t.Unpaid,
                    RunStatus = CanonStatus(r.RunStatus),
                    Remarks = string.Equals(r.RunStatus, PayrollRunStatuses.Voided, StringComparison.OrdinalIgnoreCase) ? r.VoidReason ?? r.Remarks : r.Remarks,
                    FinalizedBy = r.FinalizedBy ?? string.Empty,
                    FinalizedAt = r.FinalizedAt
                });
            }

            _payrollRunBaseline = baseline;
            _pendingPayrollTransitions = new List<PendingPayrollTransition>();
            TableMapper.PopulateTableSafe<PayrollRunSheetRow>((object)ws, PayrollRunsTableName, rows);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Payroll Runs populate skipped: {ex.Message}");
        }
    }

    /// <summary>Post-save (macro thread): repopulates Payroll Runs and reports a payroll lifecycle failure, if any.</summary>
    internal static void FinishPayrollSave()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            object? wb = xlApp.ActiveWorkbook;
            if (wb != null) PopulatePayrollRunsTable(wb);
        }
        catch (Exception ex) { AppLogger.Warn($"[ClaimManager] Payroll Runs refresh failed: {ex.Message}"); }

        string? err = ServerSyncCommands.TakePayrollApplyError();
        if (string.IsNullOrWhiteSpace(err)) return;
        try { SheetOperations.UnfreezeForModal(); } catch { }
        MessageBox.Show(err, "Payroll Runs", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    // =========================================================================
    // 3. EXTRACT + VALIDATE STATUS TRANSITIONS
    // =========================================================================
    internal static List<PendingPayrollTransition> ExtractAndValidatePayrollRunChanges(List<ValidationIssue> errors, List<ValidationIssue> warnings)
    {
        var pending = new List<PendingPayrollTransition>();
        _pendingPayrollTransitions = pending;
        try
        {
            if (_payrollRunBaseline.Count == 0 || ServerEnvironment.IsOffline || !CanUsePayroll()) return pending;

            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return pending;
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, PayrollRunsSheetAliases, PayrollRunsSheetName);
            if (ws == null) return pending;

            List<PayrollRunSheetRow> rows;
            SheetTableGrid? grid = null;
            using (SheetOperations.Freeze((object)xlApp))
            {
                rows = TableMapper.ExtractFromTable<PayrollRunSheetRow>((object)ws, PayrollRunsTableName);
                try { grid = SheetTableGrid.Read((object)ws.ListObjects[PayrollRunsTableName]); } catch { }
            }

            int idCol = grid?.Col("Run ID") ?? 0, statusCol = grid?.Col("Run Status") ?? 0;
            var excelRows = new Dictionary<long, int>();
            if (grid != null && idCol > 0)
                for (int r = 1; r <= grid.RowCount; r++)
                    if (long.TryParse(grid.Text(r, idCol), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) && id > 0)
                        excelRows.TryAdd(id, grid.FirstRow + r - 1);

            void Issue(ValidationSeverity sev, long runId, string msg)
            {
                excelRows.TryGetValue(runId, out int row);
                int col = grid != null && statusCol > 0 ? grid.FirstCol + statusCol - 1 : 0;
                (sev == ValidationSeverity.Error ? errors : warnings).Add(
                    new ValidationIssue(sev, PayrollRunsSheetName, PayrollRunsTableName, row, col, "Run Status", msg));
            }

            var svc = new PayrollRunLifecycleService(new PostgreSqlService());
            foreach (var row in rows)
            {
                if (!_payrollRunBaseline.TryGetValue(row.RunId, out var bl)) continue;
                string from = CanonStatus(bl.RunStatus), to = CanonStatus(row.RunStatus);
                if (to.Length == 0 || string.Equals(from, to, StringComparison.OrdinalIgnoreCase)) continue;
                long id = row.RunId;
                string reason = (row.Remarks ?? string.Empty).Trim();

                bool IsStatus(string s, string v) => string.Equals(s, v, StringComparison.OrdinalIgnoreCase);
                if (IsStatus(from, PayrollRunStatuses.Voided))
                {
                    Issue(ValidationSeverity.Error, id, $"Voided run #{id} cannot be reopened; calculate a new run instead.");
                    continue;
                }
                if (IsStatus(from, PayrollRunStatuses.Finalized) && !IsStatus(to, PayrollRunStatuses.Voided))
                {
                    Issue(ValidationSeverity.Error, id, $"Finalized run #{id} is locked; it can only be Voided with a reason.");
                    continue;
                }
                if (IsStatus(from, PayrollRunStatuses.Approved) && PayrollRunStatuses.IsPendingReview(to))
                {
                    Issue(ValidationSeverity.Error, id, $"Approved run #{id} cannot go back to Pending Review; Finalize or Void it.");
                    continue;
                }
                if (IsStatus(to, PayrollRunStatuses.Voided))
                {
                    if (reason.Length == 0)
                    {
                        Issue(ValidationSeverity.Error, id, $"A Reason / Remarks is required to void Payroll Run #{id}.");
                        continue;
                    }
                    if (IsStatus(from, PayrollRunStatuses.Finalized) && svc.CheckStatutoryExportLocked(id) && !AuthContext.IsAdmin)
                    {
                        Issue(ValidationSeverity.Error, id, $"Run #{id}: downstream statutory export is locked; only an administrator can void it.");
                        continue;
                    }
                }
                else if (IsStatus(to, PayrollRunStatuses.Finalized))
                {
                    var dup = _payrollRunBaseline.Values.FirstOrDefault(o => o.RunId != id && IsStatus(CanonStatus(o.RunStatus), PayrollRunStatuses.Finalized)
                        && string.Equals(o.Company, bl.Company, StringComparison.OrdinalIgnoreCase) && o.PayYear == bl.PayYear && o.PayMonth == bl.PayMonth);
                    if (dup != null)
                    {
                        Issue(ValidationSeverity.Error, id, $"Cannot finalize run #{id}: finalized run #{dup.RunId} already exists for {bl.Company} {bl.PayYear:0000}-{bl.PayMonth:00}. Void it first.");
                        continue;
                    }
                    var blocking = svc.GetBlockingValidationIssues(id);
                    if (blocking.Count > 0)
                    {
                        Issue(ValidationSeverity.Error, id, $"Run #{id} has {blocking.Count} blocking issue(s): " +
                            string.Join("; ", blocking.Take(3).Select(b => $"{b.StaffName}: {b.Issue}")) + (blocking.Count > 3 ? "; ..." : string.Empty));
                        continue;
                    }
                }
                else if (!IsStatus(to, PayrollRunStatuses.Approved))
                {
                    Issue(ValidationSeverity.Error, id, $"Run #{id}: unsupported status '{row.RunStatus}'.");
                    continue;
                }
                pending.Add(new PendingPayrollTransition(id, from, to, reason));
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Payroll Runs validation skipped: {ex.Message}");
        }
        return pending;
    }

    // =========================================================================
    // 4. APPLY (save thread; runs after the claims commit)
    // =========================================================================
    internal static bool ApplyPendingPayrollTransitions(out bool anyFinalizedOrVoided, out string? error)
    {
        anyFinalizedOrVoided = false;
        error = null;
        var list = _pendingPayrollTransitions;
        _pendingPayrollTransitions = new List<PendingPayrollTransition>();
        if (list.Count == 0) return true;

        var svc = new PayrollRunLifecycleService(new PostgreSqlService());
        string actor = AuthContext.ResolvedUsername;
        foreach (var t in list)
        {
            try
            {
                bool Is(string s, string v) => string.Equals(s, v, StringComparison.OrdinalIgnoreCase);
                if (Is(t.ToStatus, PayrollRunStatuses.Approved))
                {
                    svc.ApproveRun(t.RunId, actor, t.Reason);
                }
                else if (Is(t.ToStatus, PayrollRunStatuses.Finalized))
                {
                    if (!Is(t.FromStatus, PayrollRunStatuses.Approved)) svc.ApproveRun(t.RunId, actor, t.Reason);
                    anyFinalizedOrVoided = true;
                    svc.FinalizeRun(t.RunId, actor, t.Reason);
                }
                else if (Is(t.ToStatus, PayrollRunStatuses.Voided))
                {
                    anyFinalizedOrVoided = true;
                    svc.VoidRun(t.RunId, actor, t.Reason, adminOverride: AuthContext.IsAdmin);
                }
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[ClaimManager] Payroll run #{t.RunId} {t.FromStatus} -> {t.ToStatus} failed", ex);
                error = $"Payroll Run #{t.RunId} could not be changed from {t.FromStatus} to {t.ToStatus}:\n\n{ex.Message}\n\nYour claim edits were saved. Fix the issue and change the Run Status again.";
                return false;
            }
        }
        return true;
    }

    // =========================================================================
    // 5. CALCULATE PAYROLL (ribbon)
    // =========================================================================
    private static readonly string[] FallbackPayrollCompanies =
        { "Seleksi Kekal Sdn. Bhd.", "Pipesmore Sdn. Bhd.", "Call Times Engineering Sdn. Bhd." };

    private const int MaxPayrollWarningsShown = 15;

    internal static void RunCalculatePayroll()
    {
        string title = Loc.T("staff.payrollShadow.title");
        if (!CanUsePayroll())
        {
            MessageBox.Show(Loc.T("staff.payrollShadow.noAccess"), title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show(Loc.T("staff.payrollShadow.offline"), title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        try
        {
            SheetOperations.UnfreezeForModal();
            if (!TryPromptPayrollPeriod(LoadPayrollCompanies(), out string company, out int year, out int month)) return;

            PayrollShadowRunSummary summary;
            var previous = Cursor.Current;
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                summary = new PayrollShadowRunService(new PostgreSqlService())
                    .GenerateAndSaveShadowRun(new PayrollShadowRunRequest(company, year, month, CreatedBy: AuthContext.ResolvedUsername));
            }
            finally { Cursor.Current = previous; }

            dynamic xlApp = ExcelDnaUtil.Application;
            object? wb = xlApp.ActiveWorkbook;
            if (wb != null)
            {
                try
                {
                    // Refreshes claims + baseline (also repopulates Payroll Runs) so Staff Claims show In_Payroll and the run tag in Remarks.
                    var freshClaims = ServerSyncCommands.FetchClaimRecords();
                    PopulateWorksheet(freshClaims);
                }
                catch (Exception rx)
                {
                    AppLogger.Warn($"[ClaimManager] Post-calculate claims refresh failed, refreshing Payroll Runs only: {rx.Message}");
                    PopulatePayrollRunsTable(wb);
                }
                SelectPayrollRun(wb, summary.RunId);
            }

            ShowCalculatedPayrollSummary(summary);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Calculate payroll failed", ex);
            MessageBox.Show(Loc.T("staff.payrollShadow.failed", ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static void ShowCalculatedPayrollSummary(PayrollShadowRunSummary s)
    {
        static string Rm(decimal v) => "RM " + v.ToString("#,##0.00");

        var warnings = s.Warnings
            .OrderBy(w => w.StartsWith("ERROR:", StringComparison.OrdinalIgnoreCase) ? 0 : 1)
            .ToList();

        var sb = new StringBuilder();
        sb.AppendLine(Loc.T("staff.payrollShadow.sumRunId", s.RunId));
        sb.AppendLine(Loc.T("staff.payrollShadow.sumCompany", s.Company));
        sb.AppendLine(Loc.T("staff.payrollShadow.sumPeriod", $"{s.PayYear:0000}-{s.PayMonth:00}"));
        sb.AppendLine(Loc.T("staff.payrollShadow.sumHeadcount", s.Headcount));
        sb.AppendLine();
        sb.AppendLine(Loc.T("staff.payrollShadow.sumGross", Rm(s.TotalGross)));
        sb.AppendLine(Loc.T("staff.payrollShadow.sumDeductions", Rm(s.TotalDeductions)));
        sb.AppendLine(Loc.T("staff.payrollShadow.sumNet", Rm(s.TotalNet)));
        sb.AppendLine();
        sb.AppendLine($"EPF (EE / ER): {Rm(s.TotalEpfEmp)} / {Rm(s.TotalEpfEmpr)}");
        sb.AppendLine($"SOCSO (EE / ER): {Rm(s.TotalSocsoEmp)} / {Rm(s.TotalSocsoEmpr)}");
        sb.AppendLine($"EIS (EE / ER): {Rm(s.TotalEisEmp)} / {Rm(s.TotalEisEmpr)}");
        sb.AppendLine($"HRDF (ER): {Rm(s.TotalHrdf)}");
        sb.AppendLine($"PCB: {Rm(s.TotalPcb)}");
        sb.AppendLine();
        sb.AppendLine(Loc.T("staff.payrollShadow.sumWarnings", warnings.Count));
        foreach (var w in warnings.Take(MaxPayrollWarningsShown))
            sb.AppendLine("  - " + w);

        if (warnings.Count > MaxPayrollWarningsShown)
        {
            sb.AppendLine(Loc.T("staff.payrollShadow.sumMore", warnings.Count - MaxPayrollWarningsShown));
            var full = new StringBuilder(sb.ToString());
            foreach (var w in warnings.Skip(MaxPayrollWarningsShown))
                full.AppendLine("  - " + w);
            try { Clipboard.SetText(full.ToString()); } catch { }
        }

        bool hasError = warnings.Any(w => w.StartsWith("ERROR:", StringComparison.OrdinalIgnoreCase));
        sb.AppendLine();
        sb.AppendLine("Approved staff claims included in this run are now marked 'In_Payroll' on Staff Claims.");
        sb.AppendLine("Review it on the Payroll Runs sheet, change 'Run Status' to Approved / Finalized, then press Save (Ctrl+S).");

        MessageBox.Show(sb.ToString(), Loc.T("staff.payrollShadow.completeTitle"), MessageBoxButtons.OK,
            hasError ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
    }

    private static string[] LoadPayrollCompanies()
    {
        try
        {
            var list = new PostgreSqlService()
                .Query<string>("SELECT DISTINCT company FROM staff_employment_history WHERE company IS NOT NULL AND TRIM(company) <> '' ORDER BY company")
                .Where(c => !string.IsNullOrWhiteSpace(c)).ToArray();
            if (list.Length > 0) return list;
        }
        catch (Exception ex) { AppLogger.Warn($"[ClaimManager] Payroll company list failed: {ex.Message}"); }
        return FallbackPayrollCompanies;
    }

    private static void SelectPayrollRun(object wb, long runId)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wb, PayrollRunsSheetAliases, PayrollRunsSheetName);
            if (ws == null) return;
            SheetTableGrid? grid = SheetTableGrid.Read((object)ws.ListObjects[PayrollRunsTableName]);
            int idCol = grid?.Col("Run ID") ?? 0;
            if (grid == null || idCol <= 0) return;
            for (int r = 1; r <= grid.RowCount; r++)
            {
                if (!long.TryParse(grid.Text(r, idCol), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) || id != runId) continue;
                ws.Activate();
                ((dynamic)grid.Cell(r, idCol)).Select();
                return;
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ClaimManager] Select payroll run failed: {ex.Message}"); }
    }

    private static Form NewPayrollDialog(string title) => new()
    {
        Text = title,
        StartPosition = FormStartPosition.CenterScreen,
        FormBorderStyle = FormBorderStyle.FixedDialog,
        MaximizeBox = false,
        MinimizeBox = false,
        ShowInTaskbar = false,
        AutoScaleMode = AutoScaleMode.Dpi,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        Font = new Font("Segoe UI", 9F),
        Padding = new Padding(12)
    };

    private static TableLayoutPanel NewPayrollLayout() => new()
    {
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        ColumnCount = 2,
        Dock = DockStyle.Fill
    };

    private static void AddPayrollRow(TableLayoutPanel layout, string label, Control input)
    {
        input.Margin = new Padding(3, 3, 3, 8);
        input.Dock = DockStyle.Fill;
        layout.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 12, 8) });
        layout.Controls.Add(input);
    }

    private static void AddPayrollButtons(Form form, TableLayoutPanel layout, string okText)
    {
        var ok = new Button { Text = okText, DialogResult = DialogResult.OK, AutoSize = true, MinimumSize = new Size(90, 28) };
        var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(90, 28) };
        var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill };
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(ok);
        layout.Controls.Add(new Label());
        layout.Controls.Add(buttons);
        form.AcceptButton = ok;
        form.CancelButton = cancel;
    }

    private static bool TryPromptPayrollPeriod(string[] companies, out string company, out int year, out int month)
    {
        company = string.Empty; year = 0; month = 0;
        using var form = NewPayrollDialog("Calculate Payroll");
        var layout = NewPayrollLayout();
        var cboCompany = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, MinimumSize = new Size(280, 0) };
        cboCompany.Items.AddRange(companies);
        cboCompany.SelectedIndex = 0;

        var prev = DateTime.Today.AddMonths(-1);
        var numYear = new NumericUpDown { Minimum = 2020, Maximum = 2100, Value = prev.Year };
        var cboMonth = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        for (int m = 1; m <= 12; m++) cboMonth.Items.Add($"{m:00} - {CultureInfo.InvariantCulture.DateTimeFormat.GetMonthName(m)}");
        cboMonth.SelectedIndex = prev.Month - 1;

        AddPayrollRow(layout, "Company:", cboCompany);
        AddPayrollRow(layout, "Year:", numYear);
        AddPayrollRow(layout, "Month:", cboMonth);
        AddPayrollButtons(form, layout, "Calculate");
        form.Controls.Add(layout);

        if (form.ShowDialog() != DialogResult.OK) return false;
        company = Convert.ToString(cboCompany.SelectedItem) ?? string.Empty;
        year = (int)numYear.Value;
        month = cboMonth.SelectedIndex + 1;
        return company.Length > 0;
    }

    // =========================================================================
    // 6. EXPORT STATUTORY / BANK FILES (ribbon; reuses Core payroll exporters)
    // =========================================================================
    internal static void RunExportPayrollFiles()
    {
        const string title = "Export Payroll Files";
        if (!CanUsePayroll())
        {
            MessageBox.Show("You do not have permission to export payroll files.", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show("Payroll export requires a server connection. Please go online and try again.", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var previous = Cursor.Current;
        try
        {
            SheetOperations.UnfreezeForModal();
            var db = new PostgreSqlService();
            Cursor.Current = Cursors.WaitCursor;
            var runs = PayrollExportLoader.ListRuns(db, limit: 50);
            Cursor.Current = previous;
            if (runs.Count == 0)
            {
                MessageBox.Show("No payroll runs found. Calculate a payroll run first.", title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using var form = NewPayrollDialog(title);
            var layout = NewPayrollLayout();
            var cboRun = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, MinimumSize = new Size(480, 0) };
            foreach (var r in runs)
                cboRun.Items.Add($"#{r.RunId} | {r.PayYear:0000}-{r.PayMonth:00} | {r.Company} | {r.Status}{(r.IsShadowRun && !string.Equals(r.Status, PayrollRunStatuses.Finalized, StringComparison.OrdinalIgnoreCase) ? " [Draft]" : string.Empty)} | {r.Headcount} staff, net RM {r.TotalNet:N2}");
            cboRun.SelectedIndex = 0;
            var formats = new[] { BankIbgFormatConfig.HongLeongBank, BankIbgFormatConfig.GenericIbg };
            var cboBank = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            foreach (var f in formats) cboBank.Items.Add(f.DisplayName);
            cboBank.SelectedIndex = 0;
            var chkTxt = new CheckBox { Text = "Include portal .txt variants (PERKESO Assist & LHDN e-PCB)", Checked = true, AutoSize = true };

            AddPayrollRow(layout, "Payroll run:", cboRun);
            AddPayrollRow(layout, "Bank format:", cboBank);
            AddPayrollRow(layout, string.Empty, chkTxt);
            AddPayrollButtons(form, layout, "Choose Folder && Export...");
            form.Controls.Add(layout);
            if (form.ShowDialog() != DialogResult.OK) return;

            var selected = runs[cboRun.SelectedIndex];
            string defaultRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SKSB_Payroll_Exports");
            using var folder = new FolderBrowserDialog
            {
                Description = "Choose the folder to save the payroll export files into.",
                UseDescriptionForTitle = true,
                SelectedPath = Directory.Exists(defaultRoot) ? defaultRoot : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
            };
            if (folder.ShowDialog() != DialogResult.OK) return;

            Cursor.Current = Cursors.WaitCursor;
            var run = PayrollExportLoader.LoadRun(db, selected.RunId);
            var outputs = PayrollExportSuite.GenerateAll(run, formats[cboBank.SelectedIndex], chkTxt.Checked);
            string targetDir = Path.Combine(folder.SelectedPath, $"{run.CompanySlug}_{run.PayYear:0000}-{run.PayMonth:00}_Run{run.RunId}");
            PayrollExportWriter.WriteAllToDirectory(outputs, targetDir);
            Cursor.Current = previous;

            if (MessageBox.Show($"{outputs.Count} file(s) written to:\n{targetDir}\n\nOpen the folder?", title, MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
            {
                try { Process.Start(new ProcessStartInfo { FileName = targetDir, UseShellExecute = true }); } catch { }
            }
        }
        catch (Exception ex)
        {
            Cursor.Current = previous;
            AppLogger.Error("[ClaimManager] Payroll export failed", ex);
            MessageBox.Show($"Payroll export failed: {ex.Message}", title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
