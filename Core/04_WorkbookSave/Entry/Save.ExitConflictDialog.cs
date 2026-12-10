namespace SKSB_App.Core.WorkbookSave.Entry;

using System.Drawing.Drawing2D;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;

public enum ExitResolution
{
    Retry,
    SaveLocallyAndQuit,
    Cancel,
    QuitAnyway
}

public class ExitConflictDialog : Form
{
    public ExitResolution Resolution { get; private set; } = ExitResolution.Cancel;

    public ExitConflictDialog(
        string moduleName,
        string errorMessage,
        bool isClosing = true,
        bool isDebugPrompt = false)
    {
        SuspendLayout();
        string displayName = Loc.ModuleDisplayName(moduleName);
        Text = isDebugPrompt
            ? Loc.T("exitConflict.windowTitleDebug", displayName)
            : Loc.T("exitConflict.windowTitle", displayName);

        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(24, 20, 24, 20);
        BackColor = Color.White;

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
            Size = new Size(36, 36),
            Margin = new Padding(0, 2, 16, 0)
        };

        pnlIndicator.Paint += (s, e) =>
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            e.Graphics.ScaleTransform(pnlIndicator.ClientSize.Width / 36f, pnlIndicator.ClientSize.Height / 36f);
            Color iconColor = isDebugPrompt ? Color.FromArgb(79, 70, 229) : Color.FromArgb(217, 119, 6);
            using var brush = new SolidBrush(iconColor);
            e.Graphics.FillEllipse(brush, 2, 2, 32, 32);

            using var pen = new Pen(Color.White, 2.5f);
            if (isDebugPrompt)
            {
                e.Graphics.DrawArc(pen, 12, 9, 12, 10, 180, 200);
                e.Graphics.DrawLine(pen, 18, 19, 18, 22);
                e.Graphics.FillEllipse(Brushes.White, 16.5f, 25f, 3, 3);
            }
            else
            {
                e.Graphics.DrawLine(pen, 18, 10, 18, 20);
                e.Graphics.FillEllipse(Brushes.White, 16.5f, 23.5f, 3, 3);
            }
        };

        var pnlContent = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink
        };

        string titleText = isDebugPrompt ? Loc.T("exitConflict.titleDebug") : Loc.T("exitConflict.title");
        string bodyError = errorMessage;
        if (!isDebugPrompt && !ServerEnvironment.SimulateOffline)
        {
            var diag = NetworkDiagnostics.Diagnose();
            if (ServerEnvironment.IsOffline || diag.Cause != OfflineCause.ServiceUnavailable)
            {
                var (diagTitle, diagBody) = NetworkDiagnostics.FormatLocalized(diag);
                titleText = diagTitle;
                bodyError = diagBody;
            }
            else if (ServerEnvironment.IsOnline && !string.IsNullOrWhiteSpace(errorMessage))
            {
                titleText = Loc.T("exitConflict.titleServerError");
            }
        }

        var lblTitle = new Label
        {
            Text = titleText,
            Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
            ForeColor = Color.FromArgb(30, 41, 59),
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 6)
        };

        string actionPrompt = isClosing
            ? Loc.T("exitConflict.promptClosing")
            : Loc.T("exitConflict.promptSaving");

        var lblMessage = new Label
        {
            Text = isDebugPrompt
                ? Loc.T("exitConflict.bodyDebug")
                : Loc.T("exitConflict.body", bodyError, actionPrompt),
            Font = new Font("Segoe UI", 9.5f),
            ForeColor = Color.FromArgb(71, 85, 105),
            AutoSize = true,
            MaximumSize = new Size(480, 0),
            Margin = new Padding(0, 0, 0, 18)
        };

        var flowButtons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Dock = DockStyle.Fill,
            Margin = Padding.Empty
        };

        var btnCancel = new Button
        {
            Text = isClosing ? Loc.T("exitConflict.cancelClosing") : Loc.T("common.cancel"),
            Font = new Font("Segoe UI", 9f),
            AutoSize = true,
            Padding = new Padding(14, 6, 14, 6),
            BackColor = Color.FromArgb(241, 245, 249),
            FlatStyle = FlatStyle.Flat,
            DialogResult = DialogResult.Cancel
        };
        btnCancel.FlatAppearance.BorderSize = 1;
        btnCancel.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
        btnCancel.Click += (_, _) => { Resolution = ExitResolution.Cancel; Close(); };
        flowButtons.Controls.Add(btnCancel);

#if DEBUG
        // Non-closing saves have nothing to discard: Cancel already aborts without saving.
        if (isClosing)
        {
            var btnQuitAnyway = new Button
            {
                Text = Loc.T("exitConflict.quitAnyway"),
                Font = new Font("Segoe UI", 9f, FontStyle.Italic),
                ForeColor = Color.FromArgb(185, 28, 28),
                BackColor = Color.FromArgb(254, 242, 242),
                FlatStyle = FlatStyle.Flat,
                AutoSize = true,
                Padding = new Padding(12, 6, 12, 6)
            };
            btnQuitAnyway.FlatAppearance.BorderColor = Color.FromArgb(252, 165, 165);
            btnQuitAnyway.Click += (_, _) => { Resolution = ExitResolution.QuitAnyway; Close(); };
            flowButtons.Controls.Add(btnQuitAnyway);
        }
#endif

        var btnSaveLocal = new Button
        {
            Text = isClosing ? Loc.T("exitConflict.saveOfflineQuit") : Loc.T("exitConflict.saveOffline"),
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            AutoSize = true,
            Padding = new Padding(14, 6, 14, 6),
            BackColor = Color.FromArgb(79, 70, 229),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        btnSaveLocal.FlatAppearance.BorderSize = 0;
        btnSaveLocal.Click += (_, _) => { Resolution = ExitResolution.SaveLocallyAndQuit; Close(); };
        flowButtons.Controls.Add(btnSaveLocal);

        var btnRetry = new Button
        {
            Text = isDebugPrompt ? Loc.T("exitConflict.saveToServer") : Loc.T("exitConflict.retry"),
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            AutoSize = true,
            Padding = new Padding(14, 6, 14, 6),
            BackColor = Color.FromArgb(241, 245, 249),
            FlatStyle = FlatStyle.Flat
        };
        btnRetry.FlatAppearance.BorderSize = 1;
        btnRetry.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
        btnRetry.Click += (_, _) => { Resolution = ExitResolution.Retry; Close(); };
        flowButtons.Controls.Add(btnRetry);

        pnlContent.Controls.Add(lblTitle);
        pnlContent.Controls.Add(lblMessage);
        pnlContent.Controls.Add(flowButtons);

        layout.Controls.Add(pnlIndicator, 0, 0);
        layout.Controls.Add(pnlContent, 1, 0);
        Controls.Add(layout);

        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        ResumeLayout(false);
        PerformLayout();
    }
}