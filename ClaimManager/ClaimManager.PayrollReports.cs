namespace SKSB_App.ClaimManager;

using System.Diagnostics;
using System.Drawing;
using System.Text;
using Dapper;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll.Exports;
using SKSB_App.Core.Integration.Payroll.Reports;
using SKSB_App.Core.Localization;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>Payslips, annual LHDN tax exports (EA/CP8D/Borang E) and SQL Accounting GL journal export.</summary>
internal static class PayrollReports
{
    private enum Mode { Payslips, AnnualTax, GlJournal }

    private sealed record Selection(Mode Mode, PayrollRunListItem? Run, string Company, int Year, bool Mask, bool Ytd, bool DraftYtd, bool Edge, bool Preview, string DocNo);

    private static string T(string key, string fallback) => Loc.TryT($"staff.payrollReports.{key}", out var s) ? s : fallback;
    private static string F(string key, params object[] args) => Loc.T($"staff.payrollReports.{key}", args);
    private static string Title => T("title", "Payroll Reports & GL Export");

    public static void Run()
    {
        if (!(AuthContext.CanViewSensitive(ManagerKeys.Staff) || AuthContext.IsAdmin))
        {
            MessageBox.Show(T("noAccess", "You do not have permission to export payroll reports."), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show(T("offline", "Payroll reports require a server connection. Please go online and try again."), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        try { SheetOperations.UnfreezeForModal(); } catch { }

        var previous = Cursor.Current;
        try
        {
            var db = new PostgreSqlService();
            Cursor.Current = Cursors.WaitCursor;
            var runs = PayrollExportLoader.ListRuns(db, limit: 100);
            var companies = new SortedSet<string>(runs.Select(r => r.Company).Where(c => !string.IsNullOrWhiteSpace(c)), StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (var c in db.Query<string>("SELECT DISTINCT company FROM staff_employment_history WHERE company IS NOT NULL AND company <> ''"))
                    companies.Add(c);
            }
            catch { }
            Cursor.Current = previous;

            if (runs.Count == 0)
            {
                MessageBox.Show(T("noRuns", "No payroll runs found. Calculate a payroll run first."), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (!TryPrompt(runs, companies.ToList(), out var sel)) return;

            string defaultRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SKSB_Payroll_Exports");
            using var folder = new FolderBrowserDialog
            {
                Description = T("chooseFolder", "Choose the folder to save the report files into."),
                UseDescriptionForTitle = true,
                SelectedPath = Directory.Exists(defaultRoot) ? defaultRoot : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
            };
            if (folder.ShowDialog() != DialogResult.OK) return;

            Cursor.Current = Cursors.WaitCursor;
            switch (sel.Mode)
            {
                case Mode.Payslips: RunPayslips(db, sel, folder.SelectedPath); break;
                case Mode.AnnualTax: RunAnnual(db, sel, folder.SelectedPath); break;
                default: RunGl(db, sel, folder.SelectedPath); break;
            }
            Cursor.Current = previous;
        }
        catch (Exception ex)
        {
            Cursor.Current = previous;
            MessageBox.Show(T("failed", "Payroll report failed: ") + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // =========================================================================
    // ACTIONS
    // =========================================================================
    private static void RunPayslips(PostgreSqlService db, Selection sel, string root)
    {
        var batch = PayslipGenerator.GenerateForRun(db, sel.Run!.RunId, new PayslipGenerationOptions(sel.Mask, sel.Ytd, true, sel.DraftYtd));
        string dir = Path.Combine(root, $"Payslips_{PayrollExportWriter.SanitizeFileSlug(batch.Company)}_{batch.PayYear:0000}-{batch.PayMonth:00}_Run{batch.RunId}");
        var write = PayslipGenerator.WriteToDirectory(batch, dir, sel.Edge);
        Cursor.Current = Cursors.Default;

        var rows = new List<(string File, string Detail)>();
        if (write.CombinedHtmlPath != null) rows.Add((write.CombinedHtmlPath, F("combinedHtml", batch.EmployeePayslips.Count)));
        rows.Add((Path.Combine(dir, "Individual"), F("individualHtml", write.IndividualHtmlPaths.Count)));
        foreach (var p in write.PdfPaths) rows.Add((p, F("pdf")));
        var warnings = batch.Warnings.Concat(write.Warnings).ToList();
        string header = string.Join(Environment.NewLine,
            F("hdrPayslips", batch.RunId, batch.Company, $"{batch.PayYear:0000}-{batch.PayMonth:00}", batch.RunStatus, batch.IsShadowRun && !string.Equals(batch.RunStatus, SKSB_App.Core.Integration.Payroll.PayrollRunStatuses.Finalized, StringComparison.OrdinalIgnoreCase) ? F("shadowTag") : ""),
            F("outFolder", dir));
        ShowSummary(header, rows, warnings, dir);
    }

    private static void RunAnnual(PostgreSqlService db, Selection sel, string root)
    {
        AnnualTaxExportResult result;
        try
        {
            result = AnnualTaxExportGenerator.Generate(db, sel.Company, sel.Year, new AnnualTaxExportOptions(IncludeDraftOrShadowFallback: sel.Preview));
        }
        catch (InvalidOperationException ex) when (!sel.Preview)
        {
            Cursor.Current = Cursors.Default;
            var answer = MessageBox.Show(ex.Message + Environment.NewLine + Environment.NewLine +
                T("previewPrompt", "Re-run in Preview Mode using Pending Review / Draft data? (Output will be marked DRAFT — do not submit to LHDN.)"),
                Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (answer != DialogResult.Yes) return;
            Cursor.Current = Cursors.WaitCursor;
            result = AnnualTaxExportGenerator.Generate(db, sel.Company, sel.Year, new AnnualTaxExportOptions(IncludeDraftOrShadowFallback: true));
        }

        string dir = Path.Combine(root, $"AnnualTax_{PayrollExportWriter.SanitizeFileSlug(sel.Company)}_{sel.Year}");
        var write = AnnualTaxExportGenerator.WriteToDirectory(result, dir);
        Cursor.Current = Cursors.Default;

        var rows = new List<(string File, string Detail)>
        {
            (write.CombinedEaHtmlPath, F("annualCombined", result.Employees.Count)),
            (Path.Combine(dir, "Individual"), F("annualIndividual", write.IndividualEaHtmlPaths.Count)),
            (write.Cp8dCsvPath, F("cp8dCsv", result.Cp8dCsv.RecordCount)),
            (write.Cp8dPipeTxtPath, F("cp8dPipe", result.Cp8dPipeTxt.RecordCount)),
            (write.BorangESummaryCsvPath, F("borangE"))
        };
        string header = string.Join(Environment.NewLine,
            F("hdrAnnual", result.Company, result.TaxYear, result.IncludedRunIds.Count, result.UsedDraftOrShadowFallback ? F("previewTag") : ""),
            F("outFolder", dir));
        ShowSummary(header, rows, result.Warnings.Concat(write.Warnings).ToList(), dir);
    }

    private static void RunGl(PostgreSqlService db, Selection sel, string root)
    {
        var result = SqlAccountingGlExporter.GenerateForRun(db, sel.Run!.RunId, throwOnImbalance: true, string.IsNullOrWhiteSpace(sel.DocNo) ? null : sel.DocNo);
        var doc = result.Document;
        string dir = Path.Combine(root, $"GL_Journal_{PayrollExportWriter.SanitizeFileSlug(doc.Company)}_{doc.PayYear:0000}-{doc.PayMonth:00}_Run{doc.RunId}");
        var paths = SqlAccountingGlExporter.WriteToDirectory(result, dir);
        Cursor.Current = Cursors.Default;

        var rows = paths.Select(p => (p, F("glLines", doc.Lines.Count))).ToList();
        string header = string.Join(Environment.NewLine,
            F("hdrGl", doc.DocNo, doc.Company, $"{doc.PayYear:0000}-{doc.PayMonth:00}", doc.MappingSource),
            F("glBalance", doc.TotalDebit.ToString("#,##0.00"), doc.IsBalanced ? "==" : "!=", doc.TotalCredit.ToString("#,##0.00"), F(doc.IsBalanced ? "balanced" : "outOfBalance")),
            F("outFolder", dir));
        ShowSummary(header, rows, doc.Warnings.ToList(), dir);
    }

    // =========================================================================
    // SELECTION DIALOG
    // =========================================================================
    private static bool TryPrompt(IReadOnlyList<PayrollRunListItem> runs, IReadOnlyList<string> companies, out Selection selection)
    {
        selection = null!;
        using var form = new Form
        {
            Text = Title,
            StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            AutoScaleMode = AutoScaleMode.None,
            Font = new Font("Segoe UI", 9F)
        };

        var rbPay = new RadioButton { Text = T("rbPayslips", "Monthly Payslips (HTML / Printable PDF)"), Checked = true, AutoSize = false };
        var rbTax = new RadioButton { Text = T("rbAnnual", "Annual Tax Exports — Borang EA (CP8A), CP8D && Borang E"), AutoSize = false };
        var rbGl = new RadioButton { Text = T("rbGl", "Monthly SQL Accounting GL Journal (CSV + JSON)"), AutoSize = false };

        var lblRun = new Label { Text = T("lblRun", "Payroll run:"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var cboRun = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        foreach (var r in runs)
            cboRun.Items.Add($"#{r.RunId} | {r.PayYear:0000}-{r.PayMonth:00} | {r.Company} | {r.RunType}{(r.IsShadowRun && !string.Equals(r.Status, SKSB_App.Core.Integration.Payroll.PayrollRunStatuses.Finalized, StringComparison.OrdinalIgnoreCase) ? F("shadowTag") : "")} | {r.Status} {F("runItem", r.Headcount, r.TotalNet.ToString("#,##0.00"))}");
        cboRun.SelectedIndex = 0;

        var chkMask = new CheckBox { Text = T("chkMask", "Mask bank account numbers (****1234)"), Checked = true, AutoSize = false };
        var chkYtd = new CheckBox { Text = T("chkYtd", "Include YTD summary"), Checked = true, AutoSize = false };
        var chkDraftYtd = new CheckBox { Text = T("chkDraftYtd", "Include Pending Review / Draft prior months in YTD"), AutoSize = false };
        var chkEdge = new CheckBox { Text = T("chkEdge", "Also render PDF via Microsoft Edge headless (if installed)"), Checked = true, AutoSize = false };

        var lblCompany = new Label { Text = T("lblCompany", "Company:"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var cboCompany = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        foreach (var c in companies) cboCompany.Items.Add(c);
        if (cboCompany.Items.Count > 0) cboCompany.SelectedIndex = Math.Max(0, cboCompany.Items.IndexOf(runs[0].Company));
        var lblYear = new Label { Text = T("lblYear", "Tax year:"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var nudYear = new NumericUpDown { Minimum = 2010, Maximum = 2100, Value = Math.Clamp(runs[0].PayYear, 2010, 2100) };
        var chkPreview = new CheckBox { Text = T("chkPreview", "Preview Mode: include Pending Review / Draft runs if no Finalized/Approved runs exist"), AutoSize = false };

        var lblDocNo = new Label { Text = T("lblDocNo", "DocNo override (optional):"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var txtDocNo = new TextBox();

        var btnCancel = new Button { Text = T("btnCancel", "Cancel"), DialogResult = DialogResult.Cancel, AutoSize = false };
        var btnOk = new Button { Text = T("btnExport", "Choose Folder & Generate..."), DialogResult = DialogResult.OK, AutoSize = false };

        form.Controls.AddRange(new Control[] { rbPay, rbTax, rbGl, lblRun, cboRun, chkMask, chkYtd, chkDraftYtd, chkEdge, lblCompany, cboCompany, lblYear, nudYear, chkPreview, lblDocNo, txtDocNo, btnCancel, btnOk });
        form.AcceptButton = btnOk;
        form.CancelButton = btnCancel;

        void UpdateEnabled()
        {
            bool pay = rbPay.Checked, tax = rbTax.Checked, gl = rbGl.Checked;
            lblRun.Enabled = cboRun.Enabled = pay || gl;
            chkMask.Enabled = chkYtd.Enabled = chkEdge.Enabled = pay;
            chkDraftYtd.Enabled = pay && chkYtd.Checked;
            lblCompany.Enabled = cboCompany.Enabled = lblYear.Enabled = nudYear.Enabled = chkPreview.Enabled = tax;
            lblDocNo.Enabled = txtDocNo.Enabled = gl;
        }
        rbPay.CheckedChanged += (_, _) => UpdateEnabled();
        rbTax.CheckedChanged += (_, _) => UpdateEnabled();
        rbGl.CheckedChanged += (_, _) => UpdateEnabled();
        chkYtd.CheckedChanged += (_, _) => UpdateEnabled();
        UpdateEnabled();

        float scale = 1f;
        int S(int px) => (int)Math.Round(px * scale);

        void LayoutControls()
        {
            scale = form.DeviceDpi / 96f;
            int pad = S(16), gapY = S(8), indent = S(22), contentW = S(660);
            int y = pad;
            int textH = TextRenderer.MeasureText("Ag", form.Font).Height + S(8);

            void Check(Control c, int x) { c.SetBounds(pad + x, y, contentW - x, textH); y += textH + S(2); }
            void LabeledRow(Label l, Control c, int x)
            {
                int h = Math.Max(textH, c is ComboBox cb ? cb.PreferredHeight : c.PreferredSize.Height);
                int lw = TextRenderer.MeasureText(l.Text, form.Font).Width + S(8);
                l.SetBounds(pad + x, y, lw, h);
                c.SetBounds(pad + x + lw + S(8), y, contentW - x - lw - S(8), h);
                y += h + gapY;
            }

            Check(rbPay, 0);
            LabeledRow(lblRun, cboRun, indent);
            Check(chkMask, indent); Check(chkYtd, indent); Check(chkDraftYtd, indent * 2); Check(chkEdge, indent);
            y += gapY;
            Check(rbTax, 0);
            LabeledRow(lblCompany, cboCompany, indent);
            // Year row is narrow.
            int lwY = TextRenderer.MeasureText(lblYear.Text, form.Font).Width + S(8);
            int hY = Math.Max(textH, nudYear.PreferredSize.Height);
            lblYear.SetBounds(pad + indent, y, lwY, hY);
            nudYear.SetBounds(pad + indent + lwY + S(8), y, S(90), hY);
            y += hY + gapY;
            Check(chkPreview, indent);
            y += gapY;
            Check(rbGl, 0);
            LabeledRow(lblDocNo, txtDocNo, indent);
            y += gapY;

            Size Btn(Button b)
            {
                var t = TextRenderer.MeasureText(b.Text, form.Font);
                return new Size(Math.Max(S(88), t.Width + S(28)), Math.Max(S(30), t.Height + S(12)));
            }
            var okS = Btn(btnOk); var caS = Btn(btnCancel);
            int bh = Math.Max(okS.Height, caS.Height);
            btnOk.SetBounds(pad + contentW - okS.Width, y, okS.Width, bh);
            btnCancel.SetBounds(btnOk.Left - S(8) - caS.Width, y, caS.Width, bh);
            y += bh;
            form.ClientSize = new Size(pad * 2 + contentW, y + pad);
        }

        LayoutControls();
        form.Load += (_, _) => LayoutControls();
        form.DpiChanged += (_, _) => LayoutControls();

        if (form.ShowDialog() != DialogResult.OK) return false;

        var mode = rbTax.Checked ? Mode.AnnualTax : rbGl.Checked ? Mode.GlJournal : Mode.Payslips;
        if (mode == Mode.AnnualTax && cboCompany.SelectedItem == null)
        {
            MessageBox.Show(T("noCompany", "No company is available for the annual tax export."), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return false;
        }
        selection = new Selection(mode, runs[Math.Max(0, cboRun.SelectedIndex)], cboCompany.SelectedItem?.ToString() ?? "", (int)nudYear.Value,
            chkMask.Checked, chkYtd.Checked, chkDraftYtd.Checked && chkYtd.Checked, chkEdge.Checked, chkPreview.Checked, txtDocNo.Text.Trim());
        return true;
    }

    // =========================================================================
    // SUMMARY DIALOG
    // =========================================================================
    private static void ShowSummary(string header, IReadOnlyList<(string File, string Detail)> rows, IReadOnlyList<string> warningsIn, string targetDir)
    {
        var warnings = warningsIn.OrderBy(w => w.Contains("ERROR:", StringComparison.OrdinalIgnoreCase) ? 0 : 1).ToList();
        var copy = new StringBuilder(header).AppendLine().AppendLine();
        foreach (var r in rows) copy.AppendLine($"{r.File} | {r.Detail}");
        copy.AppendLine().AppendLine($"{T("sumWarnings", "Warnings")} ({warnings.Count}):");
        foreach (var w in warnings) copy.AppendLine("  - " + w);

        using var form = new Form
        {
            Text = T("sumTitle", "Payroll Report Summary"),
            StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.Sizable,
            MaximizeBox = true,
            MinimizeBox = false,
            ShowInTaskbar = false,
            AutoScaleMode = AutoScaleMode.None,
            Font = new Font("Segoe UI", 9F)
        };

        var lblHeader = new Label { Text = header, AutoSize = false };
        var grid = new DataGridView
        {
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            BackgroundColor = SystemColors.Window
        };
        grid.Columns.Add("File", T("colFile", "File / Output"));
        grid.Columns.Add("Detail", T("colDetail", "Details"));
        grid.Columns["File"]!.FillWeight = 300;
        foreach (var r in rows) grid.Rows.Add(r.File, r.Detail);

        var txtWarn = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            Text = warnings.Count == 0 ? T("noWarnings", "No warnings.") : string.Join(Environment.NewLine, warnings.Select(w => "- " + w))
        };

        var btnOpen = new Button { Text = T("btnOpen", "Open Folder"), AutoSize = false };
        var btnCopy = new Button { Text = T("btnCopy", "Copy Summary"), AutoSize = false };
        var btnClose = new Button { Text = T("btnClose", "Close"), DialogResult = DialogResult.OK, AutoSize = false };
        btnOpen.Click += (_, _) =>
        {
            try { Process.Start(new ProcessStartInfo { FileName = targetDir, UseShellExecute = true }); } catch { }
        };
        btnCopy.Click += (_, _) =>
        {
            try { Clipboard.SetText(copy.ToString()); } catch { }
        };

        form.Controls.AddRange(new Control[] { lblHeader, grid, txtWarn, btnOpen, btnCopy, btnClose });
        form.AcceptButton = btnClose;
        form.CancelButton = btnClose;

        float scale = 1f;
        int S(int px) => (int)Math.Round(px * scale);
        bool sized = false;

        void LayoutControls()
        {
            scale = form.DeviceDpi / 96f;
            if (!sized) { form.ClientSize = new Size(S(860), S(580)); sized = true; }
            int pad = S(12), gap = S(8);
            int w = form.ClientSize.Width - pad * 2;
            int hdrH = TextRenderer.MeasureText(header, form.Font, new Size(w, int.MaxValue), TextFormatFlags.WordBreak).Height + S(6);
            lblHeader.SetBounds(pad, pad, w, hdrH);

            Size Btn(Button b)
            {
                var t = TextRenderer.MeasureText(b.Text, form.Font);
                return new Size(Math.Max(S(88), t.Width + S(28)), Math.Max(S(30), t.Height + S(12)));
            }
            var s = Btn(btnOpen); var sc = Btn(btnCopy); var so = Btn(btnClose);
            int bh = Math.Max(s.Height, Math.Max(sc.Height, so.Height));
            int by = form.ClientSize.Height - pad - bh;
            btnClose.SetBounds(pad + w - so.Width, by, so.Width, bh);
            btnCopy.SetBounds(btnClose.Left - gap - sc.Width, by, sc.Width, bh);
            btnOpen.SetBounds(btnCopy.Left - gap - s.Width, by, s.Width, bh);

            int top = pad + hdrH + gap;
            int avail = by - gap - top;
            int gridH = Math.Max(S(80), avail * 2 / 5);
            grid.SetBounds(pad, top, w, gridH);
            txtWarn.SetBounds(pad, top + gridH + gap, w, Math.Max(S(60), avail - gridH - gap));
        }

        LayoutControls();
        form.Load += (_, _) => LayoutControls();
        form.DpiChanged += (_, _) => LayoutControls();
        form.Resize += (_, _) => LayoutControls();
        form.ShowDialog();
    }
}
