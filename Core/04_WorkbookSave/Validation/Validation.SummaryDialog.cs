namespace SKSB_App.Core.WorkbookSave.Validation;

using System.Drawing.Drawing2D;
using System.Text;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Localization;

public enum ValidationDialogAction
{
    Cancel,
    ProceedAnyway,
    DebugQuitAnyway
}

public class SummaryDialog : Form
{
    public ValidationDialogAction Action { get; private set; } = ValidationDialogAction.Cancel;

    public SummaryDialog(string moduleName, List<string> errors, List<string> warnings, bool allowDebugQuit = false)
    {
        SuspendLayout();
        Text = Loc.T("validation.windowTitle", Loc.ModuleDisplayName(moduleName));
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(24, 20, 24, 20);
        BackColor = Color.White;

        bool hasErrors = errors.Count > 0;
        bool hasWarnings = warnings.Count > 0;

        if (hasErrors || hasWarnings)
        {
            try
            {
                AiErrorContextBuffer.RecordValidationIssues(
                    moduleName,
                    errors.Select(m => new ValidationIssue(ValidationSeverity.Error, string.Empty, string.Empty, 0, 0, string.Empty, m)).ToList(),
                    warnings.Select(m => new ValidationIssue(ValidationSeverity.Warning, string.Empty, string.Empty, 0, 0, string.Empty, m)).ToList());
            }
            catch { }
        }

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var pnlIndicator = new Panel
        {
            Size = new Size(38, 38),
            Margin = new Padding(0, 2, 16, 0)
        };

        pnlIndicator.Paint += (s, e) =>
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            e.Graphics.ScaleTransform(pnlIndicator.ClientSize.Width / 38f, pnlIndicator.ClientSize.Height / 38f);
            Color iconColor = hasErrors ? Color.FromArgb(220, 38, 38) : Color.FromArgb(217, 119, 6);
            using var brush = new SolidBrush(iconColor);
            e.Graphics.FillEllipse(brush, 2, 2, 34, 34);

            using var pen = new Pen(Color.White, 2.5f);
            e.Graphics.DrawLine(pen, 19, 10, 19, 21);
            e.Graphics.FillEllipse(Brushes.White, 17.5f, 25f, 3, 3);
        };

        var pnlContent = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink
        };

        var lblTitle = new Label
        {
            Text = hasErrors ? Loc.T("validation.titleErrors") : Loc.T("validation.titleWarnings"),
            Font = new Font("Segoe UI", 12f, FontStyle.Bold),
            ForeColor = Color.FromArgb(30, 41, 59),
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 6)
        };

        var sbMessage = new StringBuilder();
        if (hasErrors)
        {
            sbMessage.AppendLine(Loc.T("validation.msgErrors"));
            sbMessage.AppendLine();
            sbMessage.AppendLine(Loc.T("validation.errorCount", errors.Count));
        }
        else
        {
            sbMessage.AppendLine(Loc.T("validation.msgWarningsOnly"));
            sbMessage.AppendLine();
        }

        if (hasWarnings)
        {
            sbMessage.AppendLine(Loc.T("validation.warningCount", warnings.Count));
        }

        var lblMessage = new Label
        {
            Text = sbMessage.ToString(),
            Font = new Font("Segoe UI", 9.5f),
            ForeColor = Color.FromArgb(71, 85, 105),
            AutoSize = true,
            MaximumSize = new Size(440, 0),
            Margin = new Padding(0, 0, 0, 16)
        };

        var flowDrillDown = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 18)
        };

        if (hasErrors)
        {
            var btnViewErrors = new Button
            {
                Text = Loc.T("validation.viewErrors", errors.Count),
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Color.FromArgb(185, 28, 28),
                BackColor = Color.FromArgb(254, 242, 242),
                FlatStyle = FlatStyle.Flat,
                AutoSize = true,
                Padding = new Padding(10, 5, 10, 5),
                Margin = new Padding(0, 0, 8, 0)
            };
            btnViewErrors.FlatAppearance.BorderColor = Color.FromArgb(252, 165, 165);
            btnViewErrors.Click += (_, _) => ShowDetailsModal(Loc.T("validation.detailsErrorsTitle"), errors);
            flowDrillDown.Controls.Add(btnViewErrors);
        }

        if (hasWarnings)
        {
            var btnViewWarnings = new Button
            {
                Text = Loc.T("validation.viewWarnings", warnings.Count),
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                ForeColor = Color.FromArgb(180, 83, 9),
                BackColor = Color.FromArgb(254, 252, 232),
                FlatStyle = FlatStyle.Flat,
                AutoSize = true,
                Padding = new Padding(10, 5, 10, 5),
                Margin = new Padding(0, 0, 8, 0)
            };
            btnViewWarnings.FlatAppearance.BorderColor = Color.FromArgb(253, 224, 71);
            btnViewWarnings.Click += (_, _) => ShowDetailsModal(Loc.T("validation.detailsWarningsTitle"), warnings);
            flowDrillDown.Controls.Add(btnViewWarnings);
        }

        var flowActions = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Dock = DockStyle.Fill,
            Margin = Padding.Empty
        };

        var btnCancel = new Button
        {
            Text = hasErrors ? Loc.T("validation.returnToSheet") : Loc.T("common.cancel"),
            Font = new Font("Segoe UI", 9.5f, hasErrors ? FontStyle.Bold : FontStyle.Regular),
            AutoSize = true,
            Padding = new Padding(14, 6, 14, 6),
            DialogResult = DialogResult.Cancel
        };
        btnCancel.Click += (_, _) => { Action = ValidationDialogAction.Cancel; Close(); };
        flowActions.Controls.Add(btnCancel);

        if (!hasErrors && hasWarnings)
        {
            var btnProceed = new Button
            {
                Text = Loc.T("validation.proceed"),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                AutoSize = true,
                Padding = new Padding(14, 6, 14, 6),
                BackColor = Color.FromArgb(241, 245, 249)
            };
            btnProceed.Click += (_, _) => { Action = ValidationDialogAction.ProceedAnyway; Close(); };
            flowActions.Controls.Add(btnProceed);
        }

#if DEBUG
        if (allowDebugQuit)
        {
            var btnDebugQuit = new Button
            {
                Text = Loc.T("validation.debugQuit"),
                Font = new Font("Segoe UI", 9f, FontStyle.Italic),
                ForeColor = Color.FromArgb(185, 28, 28),
                BackColor = Color.FromArgb(254, 242, 242),
                FlatStyle = FlatStyle.Flat,
                AutoSize = true,
                Padding = new Padding(12, 6, 12, 6),
                Margin = new Padding(8, 0, 0, 0)
            };
            btnDebugQuit.FlatAppearance.BorderColor = Color.FromArgb(252, 165, 165);
            btnDebugQuit.Click += (_, _) =>
            {
                Action = ValidationDialogAction.DebugQuitAnyway;
                Close();
            };
            flowActions.Controls.Add(btnDebugQuit);
        }
#endif

        pnlContent.Controls.Add(lblTitle);
        pnlContent.Controls.Add(lblMessage);
        pnlContent.Controls.Add(flowDrillDown);
        pnlContent.Controls.Add(flowActions);

        layout.Controls.Add(pnlIndicator, 0, 0);
        layout.Controls.Add(pnlContent, 1, 0);
        Controls.Add(layout);

        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        ResumeLayout(false);
        PerformLayout();
    }

    private void ShowDetailsModal(string title, List<string> items)
    {
        using var detailsForm = new Form
        {
            Text = title,
            Size = new Size(650, 420),
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.Sizable,
            MinimizeBox = false,
            MaximizeBox = true
        };
        detailsForm.SuspendLayout();

        var txtLog = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Both,
            Dock = DockStyle.Fill,
            Font = new Font("Consolas", 9.5f),
            BackColor = Color.White
        };

        var sb = new StringBuilder();
        sb.AppendLine("==========================================================================");
        sb.AppendLine(" " + Loc.T("validation.detailsCount", title.ToUpper(System.Globalization.CultureInfo.CurrentCulture), items.Count));
        sb.AppendLine("==========================================================================");
        sb.AppendLine();

        foreach (var item in items)
        {
            sb.AppendLine(item);
        }

        txtLog.Text = sb.ToString();
        detailsForm.Controls.Add(txtLog);
        detailsForm.AutoScaleDimensions = new SizeF(96f, 96f);
        detailsForm.AutoScaleMode = AutoScaleMode.Dpi;
        detailsForm.ResumeLayout(false);
        detailsForm.PerformLayout();
        detailsForm.ShowDialog(this);
    }
}