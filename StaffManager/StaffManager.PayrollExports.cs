namespace SKSB_App.StaffManager;

using System.Diagnostics;
using System.Drawing;
using System.Text;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll.Exports;
using SKSB_App.Core.Localization;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>Exports statutory (EPF, SOCSO, EIS, HRDF, LHDN) and bank IBG files for a saved payroll run.</summary>
internal static class PayrollExports
{
    private static string T(string key, string fallback) => Loc.TryT($"staff.payrollExport.{key}", out var s) ? s : fallback;
    private static string Title => T("title", "Export Payroll Files");

    public static void Run()
    {
        if (!AuthContext.CanViewSensitive(ManagerKeys.Staff))
        {
            MessageBox.Show(T("noAccess", "You do not have permission to export payroll files."), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show(T("offline", "Payroll export requires a server connection. Please go online and try again."), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        try { SheetOperations.UnfreezeForModal(); } catch { }

        var previous = Cursor.Current;
        try
        {
            var db = new PostgreSqlService();
            Cursor.Current = Cursors.WaitCursor;
            var runs = PayrollExportLoader.ListRuns(db, limit: 50);
            Cursor.Current = previous;
            if (runs.Count == 0)
            {
                MessageBox.Show(T("noRuns", "No payroll runs found. Calculate a payroll run first."), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (!TryPrompt(runs, out var selected, out var bankFormat, out bool includeTxt)) return;

            string defaultRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SKSB_Payroll_Exports");
            using var folder = new FolderBrowserDialog
            {
                Description = T("chooseFolder", "Choose the folder to save the payroll export files into."),
                UseDescriptionForTitle = true,
                SelectedPath = Directory.Exists(defaultRoot) ? defaultRoot : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
            };
            if (folder.ShowDialog() != DialogResult.OK) return;

            Cursor.Current = Cursors.WaitCursor;
            var run = PayrollExportLoader.LoadRun(db, selected.RunId);
            var outputs = PayrollExportSuite.GenerateAll(run, bankFormat, includeTxt);
            string targetDir = Path.Combine(folder.SelectedPath, $"{run.CompanySlug}_{run.PayYear:0000}-{run.PayMonth:00}_Run{run.RunId}");
            PayrollExportWriter.WriteAllToDirectory(outputs, targetDir);
            Cursor.Current = previous;

            ShowExportSummary(run, outputs, targetDir);
        }
        catch (Exception ex)
        {
            Cursor.Current = previous;
            MessageBox.Show(T("failed", "Payroll export failed: ") + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // =========================================================================
    // SELECTION DIALOG
    // =========================================================================
    private static bool TryPrompt(IReadOnlyList<PayrollRunListItem> runs, out PayrollRunListItem selected, out BankIbgFormatConfig bankFormat, out bool includeTxt)
    {
        selected = runs[0]; bankFormat = BankIbgFormatConfig.HongLeongBank; includeTxt = true;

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

        var lblRun = new Label { Text = T("lblRun", "Payroll run:"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var cboRun = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        foreach (var r in runs)
            cboRun.Items.Add($"#{r.RunId} | {r.PayYear:0000}-{r.PayMonth:00} | {r.Company} | {r.RunType}{(r.IsShadowRun && !string.Equals(r.Status, SKSB_App.Core.Integration.Payroll.PayrollRunStatuses.Finalized, StringComparison.OrdinalIgnoreCase) ? Loc.T("staff.payrollExport.shadowTag") : "")} {Loc.T("staff.payrollExport.runStaffNet", r.Headcount, r.TotalNet.ToString("#,##0.00"))}");
        cboRun.SelectedIndex = 0;

        var lblBank = new Label { Text = T("lblBank", "Bank format:"), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        var cboBank = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        var formats = new[] { BankIbgFormatConfig.HongLeongBank, BankIbgFormatConfig.GenericIbg };
        foreach (var f in formats) cboBank.Items.Add(f.DisplayName);
        cboBank.SelectedIndex = 0;

        var chkTxt = new CheckBox
        {
            Text = T("chkTxt", "Include portal .txt variants (PERKESO Assist & LHDN e-PCB)"),
            Checked = true,
            AutoSize = false
        };
        var btnCancel = new Button { Text = T("btnCancel", "Cancel"), DialogResult = DialogResult.Cancel, AutoSize = false };
        var btnOk = new Button { Text = T("btnExport", "Choose Folder & Export..."), DialogResult = DialogResult.OK, AutoSize = false };

        form.Controls.AddRange(new Control[] { lblRun, cboRun, lblBank, cboBank, chkTxt, btnCancel, btnOk });
        form.AcceptButton = btnOk;
        form.CancelButton = btnCancel;

        float scale = 1f;
        int S(int px) => (int)Math.Round(px * scale);

        void LayoutControls()
        {
            scale = form.DeviceDpi / 96f;
            int pad = S(16), gapX = S(12), gapY = S(10);
            int labelW = Math.Max(TextRenderer.MeasureText(lblRun.Text, form.Font).Width, TextRenderer.MeasureText(lblBank.Text, form.Font).Width) + S(4);
            int contentW = S(620);
            int inputX = pad + labelW + gapX;
            int inputW = contentW - labelW - gapX;
            int y = pad;

            void Row(Label l, ComboBox c)
            {
                int h = c.PreferredHeight;
                l.Location = new Point(pad, y); l.Size = new Size(labelW, h);
                c.Location = new Point(inputX, y); c.Size = new Size(inputW, h);
                y += h + gapY;
            }
            Row(lblRun, cboRun);
            Row(lblBank, cboBank);

            int chkH = TextRenderer.MeasureText(chkTxt.Text, form.Font).Height + S(8);
            chkTxt.Location = new Point(pad, y); chkTxt.Size = new Size(contentW, chkH);
            y += chkH + gapY;

            Size Btn(Button b)
            {
                var t = TextRenderer.MeasureText(b.Text, form.Font);
                return new Size(Math.Max(S(88), t.Width + S(28)), Math.Max(S(30), t.Height + S(12)));
            }
            var okS = Btn(btnOk); var caS = Btn(btnCancel);
            int bh = Math.Max(okS.Height, caS.Height);
            btnOk.Size = new Size(okS.Width, bh);
            btnOk.Location = new Point(pad + contentW - okS.Width, y);
            btnCancel.Size = new Size(caS.Width, bh);
            btnCancel.Location = new Point(btnOk.Left - S(8) - caS.Width, y);
            y += bh;
            form.ClientSize = new Size(pad * 2 + contentW, y + pad);
        }

        LayoutControls();
        form.Load += (_, _) => LayoutControls();
        form.DpiChanged += (_, _) => LayoutControls();

        if (form.ShowDialog() != DialogResult.OK) return false;

        selected = runs[Math.Max(0, cboRun.SelectedIndex)];
        bankFormat = formats[Math.Max(0, cboBank.SelectedIndex)];
        includeTxt = chkTxt.Checked;
        return true;
    }

    // =========================================================================
    // SUMMARY DIALOG
    // =========================================================================
    private static void ShowExportSummary(PayrollExportRun run, IReadOnlyList<PayrollExportOutput> outputs, string targetDir)
    {
        var warnings = new List<string>();
        if (run.LoadWarnings != null) warnings.AddRange(run.LoadWarnings);
        foreach (var o in outputs)
            foreach (var w in o.Warnings)
                warnings.Add($"[{o.FileName}] {w}");
        warnings = warnings.OrderBy(w => w.Contains("ERROR:", StringComparison.OrdinalIgnoreCase) ? 0 : 1).ToList();

        string header = string.Join(Environment.NewLine,
            $"{T("sumRun", "Run #")}: {run.RunId}",
            $"{T("sumCompany", "Company")}: {run.Company}",
            $"{T("sumPeriod", "Period")}: {run.PayYear:0000}-{run.PayMonth:00}",
            $"{T("sumFolder", "Output Folder")}: {targetDir}");

        var copy = new StringBuilder(header).AppendLine().AppendLine();
        foreach (var o in outputs)
            copy.AppendLine($"{o.FileName} | {T("colRows", "Rows")} {o.RecordCount} | RM {o.TotalAmount:#,##0.00} | {T("colWarnings", "Warnings")} {o.Warnings.Count}");
        copy.AppendLine().AppendLine($"{T("sumWarnings", "Warnings")} ({warnings.Count}):");
        foreach (var w in warnings) copy.AppendLine("  - " + w);

        using var form = new Form
        {
            Text = T("sumTitle", "Payroll Export Summary"),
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
        grid.Columns.Add("File", T("colFile", "File"));
        grid.Columns.Add("Rows", T("colRows", "Rows"));
        grid.Columns.Add("TotalRm", T("colTotalRm", "Total RM"));
        grid.Columns.Add("Warnings", T("colWarnings", "Warnings"));
        grid.Columns["File"]!.FillWeight = 300;
        foreach (var o in outputs)
            grid.Rows.Add(o.FileName, o.RecordCount, o.TotalAmount.ToString("#,##0.00"), o.Warnings.Count);

        var txtWarn = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            Text = warnings.Count == 0 ? T("noWarnings", "No warnings.") : string.Join(Environment.NewLine, warnings.Select(w => "- " + w))
        };

        var btnOpen = new Button { Text = T("btnOpen", "Open Folder"), AutoSize = false };
        var btnCopy = new Button { Text = T("btnCopy", "Copy Summary"), AutoSize = false };
        var btnOk = new Button { Text = T("btnOk", "OK"), DialogResult = DialogResult.OK, AutoSize = false };
        btnOpen.Click += (_, _) =>
        {
            try { Process.Start(new ProcessStartInfo { FileName = targetDir, UseShellExecute = true }); } catch { }
        };
        btnCopy.Click += (_, _) =>
        {
            try { Clipboard.SetText(copy.ToString()); } catch { }
        };

        form.Controls.AddRange(new Control[] { lblHeader, grid, txtWarn, btnOpen, btnCopy, btnOk });
        form.AcceptButton = btnOk;
        form.CancelButton = btnOk;

        float scale = 1f;
        int S(int px) => (int)Math.Round(px * scale);
        bool sized = false;

        void LayoutControls()
        {
            scale = form.DeviceDpi / 96f;
            if (!sized) { form.ClientSize = new Size(S(820), S(560)); sized = true; }
            int pad = S(12), gap = S(8);
            int w = form.ClientSize.Width - pad * 2;
            int hdrH = TextRenderer.MeasureText(header, form.Font, new Size(w, int.MaxValue), TextFormatFlags.WordBreak).Height + S(6);
            lblHeader.SetBounds(pad, pad, w, hdrH);

            Size Btn(Button b)
            {
                var t = TextRenderer.MeasureText(b.Text, form.Font);
                return new Size(Math.Max(S(88), t.Width + S(28)), Math.Max(S(30), t.Height + S(12)));
            }
            var s = Btn(btnOpen); var sc = Btn(btnCopy); var so = Btn(btnOk);
            int bh = Math.Max(s.Height, Math.Max(sc.Height, so.Height));
            int by = form.ClientSize.Height - pad - bh;
            btnOk.SetBounds(pad + w - so.Width, by, so.Width, bh);
            btnCopy.SetBounds(btnOk.Left - gap - sc.Width, by, sc.Width, bh);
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
