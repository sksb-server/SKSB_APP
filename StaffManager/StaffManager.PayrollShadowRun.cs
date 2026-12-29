namespace SKSB_App.StaffManager;

using System.Drawing;
using System.Text;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll;

/// <summary>Runs a non-authoritative Phase 3 shadow payroll for a company and month and shows the totals and warnings.</summary>
internal static class PayrollShadowRun
{
    private const string Title = "Shadow Payroll";
    private const string DefaultCompany = "Seleksi Kekal Sdn. Bhd.";
    private const int MaxWarningsShown = 15;
    private static readonly string[] FallbackCompanies =
        { "Seleksi Kekal Sdn. Bhd.", "Pipesmore Sdn. Bhd.", "Call Times Engineering Sdn. Bhd." };

    public static void Run()
    {
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show("You are offline. Shadow payroll runs require a server connection.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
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
            MessageBox.Show("Failed to run shadow payroll: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
            Text = "Run Shadow Payroll",
            StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            AutoScaleMode = AutoScaleMode.Font,
            Padding = new Padding(12),
            Font = new Font("Segoe UI", 9F)
        };

        var layout = new TableLayoutPanel
        {
            ColumnCount = 2,
            RowCount = 5,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        var note = new Label
        {
            Text = "Saves a DRAFT shadow run (is_shadow_run = true, Pending / No Source) to public.payroll_runs. Re-running the same company & month replaces the previous shadow run.",
            AutoSize = true,
            MaximumSize = new Size(440, 0),
            Margin = new Padding(0, 0, 0, 12)
        };
        layout.Controls.Add(note, 0, 0);
        layout.SetColumnSpan(note, 2);

        var lblCompany = new Label { Text = "Company", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 12, 8) };
        var cboCompany = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Anchor = AnchorStyles.Left | AnchorStyles.Right, MinimumSize = new Size(280, 0), Margin = new Padding(0, 0, 0, 8) };
        cboCompany.Items.AddRange(companies);
        int defaultIdx = Array.IndexOf(companies, DefaultCompany);
        cboCompany.SelectedIndex = defaultIdx >= 0 ? defaultIdx : 0;
        layout.Controls.Add(lblCompany, 0, 1);
        layout.Controls.Add(cboCompany, 1, 1);

        var lblYear = new Label { Text = "Year", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 12, 8) };
        var numYear = new NumericUpDown { Minimum = 2020, Maximum = 2035, Value = 2026, Width = 96, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 0, 8) };
        layout.Controls.Add(lblYear, 0, 2);
        layout.Controls.Add(numYear, 1, 2);

        var lblMonth = new Label { Text = "Month", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 12, 12) };
        var cboMonth = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 140, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 0, 12) };
        for (int m = 1; m <= 12; m++)
            cboMonth.Items.Add($"{m:00} - {new DateTime(2000, m, 1):MMM}");
        cboMonth.SelectedIndex = 10;
        layout.Controls.Add(lblMonth, 0, 3);
        layout.Controls.Add(cboMonth, 1, 3);

        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Anchor = AnchorStyles.Right,
            WrapContents = false,
            Margin = new Padding(0, 4, 0, 0)
        };
        var btnCancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(12, 3, 12, 3), Margin = new Padding(6, 0, 0, 0) };
        var btnOk = new Button { Text = "Run Shadow", DialogResult = DialogResult.OK, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(12, 3, 12, 3), Margin = new Padding(0) };
        buttons.Controls.Add(btnCancel);
        buttons.Controls.Add(btnOk);
        layout.Controls.Add(buttons, 0, 4);
        layout.SetColumnSpan(buttons, 2);

        form.Controls.Add(layout);
        form.AcceptButton = btnOk;
        form.CancelButton = btnCancel;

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
        sb.AppendLine($"Run ID: {s.RunId}");
        sb.AppendLine($"Company: {s.Company}");
        sb.AppendLine($"Period: {s.PayYear:0000}-{s.PayMonth:00}");
        sb.AppendLine($"Headcount: {s.Headcount}");
        sb.AppendLine();
        sb.AppendLine($"Gross: {Rm(s.TotalGross)}");
        sb.AppendLine($"Deductions: {Rm(s.TotalDeductions)}");
        sb.AppendLine($"Net: {Rm(s.TotalNet)}");
        sb.AppendLine();
        sb.AppendLine($"EPF (EE / ER): {Rm(s.TotalEpfEmp)} / {Rm(s.TotalEpfEmpr)}");
        sb.AppendLine($"SOCSO (EE / ER): {Rm(s.TotalSocsoEmp)} / {Rm(s.TotalSocsoEmpr)}");
        sb.AppendLine($"EIS (EE / ER): {Rm(s.TotalEisEmp)} / {Rm(s.TotalEisEmpr)}");
        sb.AppendLine($"PCB: {Rm(s.TotalPcb)}");
        sb.AppendLine();
        sb.AppendLine($"Warnings: {warnings.Count}");
        foreach (var w in warnings.Take(MaxWarningsShown))
            sb.AppendLine("  - " + w);

        if (warnings.Count > MaxWarningsShown)
        {
            sb.AppendLine($"  ... and {warnings.Count - MaxWarningsShown} more (full list copied to clipboard)");
            var full = new StringBuilder(sb.ToString());
            foreach (var w in warnings.Skip(MaxWarningsShown))
                full.AppendLine("  - " + w);
            try { Clipboard.SetText(full.ToString()); } catch { }
        }

        bool hasError = warnings.Any(w => w.StartsWith("ERROR:", StringComparison.OrdinalIgnoreCase));
        MessageBox.Show(sb.ToString(), "Shadow Payroll Complete", MessageBoxButtons.OK,
            hasError ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
    }
}
