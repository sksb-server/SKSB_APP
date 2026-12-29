namespace SKSB_App.StaffManager;

using System.Drawing;
using SKSB_App.Core.Localization;
using System.Text;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll;

/// <summary>Runs a non-authoritative Phase 3 shadow payroll for a company and month and shows the totals and warnings.</summary>
internal static class PayrollShadowRun
{
    private static string Title => Loc.T("staff.payrollShadow.title");
    private const string DefaultCompany = "Seleksi Kekal Sdn. Bhd.";
    private const int MaxWarningsShown = 15;
    private static readonly string[] FallbackCompanies =
        { "Seleksi Kekal Sdn. Bhd.", "Pipesmore Sdn. Bhd.", "Call Times Engineering Sdn. Bhd." };

    public static void Run()
    {
        if (!AuthContext.CanViewSensitive(ManagerKeys.Staff))
        {
            MessageBox.Show(Loc.T("staff.payrollShadow.noAccess"), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show(Loc.T("staff.payrollShadow.offline"), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        if (!TryPrompt(LoadCompanies(), out string company, out int year, out int month)) return;

        var previous = Cursor.Current;
        try
        {
            Cursor.Current = Cursors.WaitCursor;
            var request = new PayrollShadowRunRequest(company, year, month, CreatedBy: AuthContext.ResolvedUsername);
            var summary = new PayrollShadowRunService(new PostgreSqlService()).GenerateAndSaveShadowRun(request);
            ShowSummary(summary);
        }
        catch (Exception ex)
        {
            MessageBox.Show(Loc.T("staff.payrollShadow.failed", ex.Message), Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            Cursor.Current = previous;
        }
    }

    private static string[] LoadCompanies()
    {
        try
        {
            var list = new PostgreSqlService()
                .Query<string>("SELECT DISTINCT company FROM public.staff_employment_history WHERE company IS NOT NULL AND TRIM(company) <> '' ORDER BY company")
                .Where(c => !string.IsNullOrWhiteSpace(c))
                .ToArray();
            return list.Length > 0 ? list : FallbackCompanies;
        }
        catch
        {
            return FallbackCompanies;
        }
    }

    private static bool TryPrompt(string[] companies, out string company, out int year, out int month)
    {
        company = ""; year = 0; month = 0;

        using var form = new Form
        {
            Text = Loc.T("staff.payrollShadow.dlgTitle"),
            StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            AutoSize = false,
            AutoScaleMode = AutoScaleMode.None,
            Font = new Font("Segoe UI", 9F)
        };

        var note = new Label
        {
            Text = Loc.T("staff.payrollShadow.note"),
            AutoSize = false,
            TextAlign = ContentAlignment.TopLeft
        };

        var lblCompany = new Label { Text = Loc.T("staff.payrollShadow.lblCompany"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var cboCompany = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        cboCompany.Items.AddRange(companies);
        int defaultIdx = Array.IndexOf(companies, DefaultCompany);
        cboCompany.SelectedIndex = defaultIdx >= 0 ? defaultIdx : 0;

        var lblYear = new Label { Text = Loc.T("staff.payrollShadow.lblYear"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var numYear = new NumericUpDown { Minimum = 2020, Maximum = 2035 };
        numYear.Value = Math.Clamp(DateTime.Today.Year, (int)numYear.Minimum, (int)numYear.Maximum);

        var lblMonth = new Label { Text = Loc.T("staff.payrollShadow.lblMonth"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var cboMonth = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        for (int m = 1; m <= 12; m++)
            cboMonth.Items.Add($"{m:00} - {new DateTime(2000, m, 1):MMM}");
        cboMonth.SelectedIndex = DateTime.Today.Month - 1;

        var btnCancel = new Button { Text = Loc.T("staff.payrollShadow.btnCancel"), DialogResult = DialogResult.Cancel, AutoSize = false };
        var btnOk = new Button { Text = Loc.T("staff.payrollShadow.btnRun"), DialogResult = DialogResult.OK, AutoSize = false };

        form.Controls.AddRange(new Control[] { note, lblCompany, cboCompany, lblYear, numYear, lblMonth, cboMonth, btnCancel, btnOk });
        form.AcceptButton = btnOk;
        form.CancelButton = btnCancel;

        // Manual, DPI-aware layout: all sizes are scaled from the form's current DeviceDpi.
        float scale = 1f;
        int S(int px) => (int)Math.Round(px * scale);

        Size SizeButton(Button b)
        {
            var t = TextRenderer.MeasureText(b.Text, form.Font);
            return new Size(Math.Max(S(88), t.Width + S(28)), Math.Max(S(30), t.Height + S(12)));
        }

        void LayoutControls()
        {
            scale = form.DeviceDpi / 96f;
            int pad = S(16), gapX = S(12), gapY = S(10), minRowH = S(24);

            int labelColW = new[] { lblCompany, lblYear, lblMonth }
                .Max(l => TextRenderer.MeasureText(l.Text, form.Font).Width) + S(4);
            int contentW = Math.Max(S(440), labelColW + gapX + S(280));
            int inputX = pad + labelColW + gapX;
            int inputW = contentW - labelColW - gapX;

            int y = pad;
            int noteH = TextRenderer.MeasureText(note.Text, form.Font, new Size(contentW, int.MaxValue), TextFormatFlags.WordBreak).Height + S(6);
            note.Location = new Point(pad, y);
            note.Size = new Size(contentW, noteH);
            y += noteH + gapY;

            void PlaceRow(Label lbl, Control input, int inputWidth)
            {
                int inputH = input switch
                {
                    ComboBox c => c.PreferredHeight,
                    NumericUpDown u => u.PreferredHeight,
                    _ => input.Height
                };
                int rowH = Math.Max(Math.Max(inputH, minRowH), TextRenderer.MeasureText(lbl.Text, form.Font).Height);
                lbl.Location = new Point(pad, y);
                lbl.Size = new Size(labelColW, rowH);
                input.Size = new Size(inputWidth, inputH);
                input.Location = new Point(inputX, y + (rowH - input.Height) / 2);
                y += rowH + gapY;
            }

            PlaceRow(lblCompany, cboCompany, Math.Max(inputW, S(280)));
            PlaceRow(lblYear, numYear, S(100));
            PlaceRow(lblMonth, cboMonth, S(150));

            var okSize = SizeButton(btnOk);
            var cancelSize = SizeButton(btnCancel);
            int btnH = Math.Max(okSize.Height, cancelSize.Height);
            int right = pad + contentW;
            btnOk.Size = new Size(okSize.Width, btnH);
            btnOk.Location = new Point(right - btnOk.Width, y);
            btnCancel.Size = new Size(cancelSize.Width, btnH);
            btnCancel.Location = new Point(btnOk.Left - S(8) - btnCancel.Width, y);
            y += btnH;

            form.ClientSize = new Size(pad * 2 + contentW, y + pad);
        }

        LayoutControls();
        form.Load += (_, _) => LayoutControls();
        form.DpiChanged += (_, _) => LayoutControls();

        if (form.ShowDialog() != DialogResult.OK) return false;

        company = cboCompany.SelectedItem?.ToString() ?? "";
        year = (int)numYear.Value;
        month = cboMonth.SelectedIndex + 1;
        return !string.IsNullOrWhiteSpace(company);
    }

    private static void ShowSummary(PayrollShadowRunSummary s)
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
        foreach (var w in warnings.Take(MaxWarningsShown))
            sb.AppendLine("  - " + w);

        if (warnings.Count > MaxWarningsShown)
        {
            sb.AppendLine(Loc.T("staff.payrollShadow.sumMore", warnings.Count - MaxWarningsShown));
            var full = new StringBuilder(sb.ToString());
            foreach (var w in warnings.Skip(MaxWarningsShown))
                full.AppendLine("  - " + w);
            try { Clipboard.SetText(full.ToString()); } catch { }
        }

        bool hasError = warnings.Any(w => w.StartsWith("ERROR:", StringComparison.OrdinalIgnoreCase));
        sb.AppendLine();
        sb.AppendLine("Open Payroll Lifecycle Manager to Approve / Finalize / Void this run?");

        var result = MessageBox.Show(sb.ToString(), Loc.T("staff.payrollShadow.completeTitle"), MessageBoxButtons.YesNo,
            hasError ? MessageBoxIcon.Warning : MessageBoxIcon.Information, MessageBoxDefaultButton.Button2);
        if (result == DialogResult.Yes) PayrollLifecycle.ManageRuns(s.RunId);
    }
}
