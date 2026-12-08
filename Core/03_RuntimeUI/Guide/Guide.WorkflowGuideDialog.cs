namespace SKSB_App.Core.RuntimeUI.Guide;

using System.Drawing.Drawing2D;

public sealed record WorkflowGuideStep(string Title, string Body);

public sealed record WorkflowGuideRule(string Title, string Body);

public sealed record WorkflowGuideSpec(
    string WindowTitle,
    string Subtitle,
    IReadOnlyList<WorkflowGuideStep> Steps,
    string? RulesHeading = null,
    IReadOnlyList<WorkflowGuideRule>? Rules = null,
    Color? AccentColor = null);

/// <summary>
/// Shared, DPI-safe step-by-step workflow guide dialog driven by a <see cref="WorkflowGuideSpec"/>.
/// Cards lock their width explicitly and auto-size their height so wrapped text never collapses or clips.
/// </summary>
public sealed class WorkflowGuideDialog : Form
{
    private static readonly Color DefaultAccent = Color.FromArgb(26, 115, 232);
    private static readonly Color CardBorder = Color.FromArgb(222, 226, 232);
    private static readonly Color RulesTint = Color.FromArgb(254, 249, 231);
    private static readonly Color RulesBorder = Color.FromArgb(245, 224, 163);
    private static readonly Color RulesText = Color.FromArgb(146, 94, 0);
    private static readonly Color BodyText = Color.FromArgb(55, 61, 70);

    private sealed class BufferedFlowLayoutPanel : FlowLayoutPanel
    {
        public BufferedFlowLayoutPanel() { DoubleBuffered = true; }
    }

    private sealed class BufferedTableLayoutPanel : TableLayoutPanel
    {
        public BufferedTableLayoutPanel() { DoubleBuffered = true; ResizeRedraw = true; }
    }

    private readonly Color _accent;
    private readonly Panel _header;
    private readonly Label _title;
    private readonly Label _sub;
    private readonly Panel _body;
    private readonly FlowLayoutPanel _flow;
    private readonly List<Action<int>> _cardWidthAppliers = new();

    private int _remainingLockSeconds;
    private System.Windows.Forms.Timer? _lockTimer;

    /// <summary>True when no close-lock was requested or the countdown finished.</summary>
    public bool CompletedLock => _remainingLockSeconds <= 0;

    public WorkflowGuideDialog(WorkflowGuideSpec spec, int lockCloseSeconds = 0)
    {
        _accent = spec.AccentColor ?? DefaultAccent;

        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        DoubleBuffered = true;
        Text = spec.WindowTitle;
        ClientSize = new Size(780, 680);
        MinimumSize = new Size(640, 500);
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.Sizable;
        BackColor = Color.FromArgb(248, 249, 251);
        Font = new Font("Segoe UI", 9.5f);
        MaximizeBox = true;
        MinimizeBox = false;
        ShowInTaskbar = false;

        // Footer
        var footer = new Panel { Dock = DockStyle.Bottom, Height = 56, BackColor = Color.White };
        footer.Paint += (_, e) =>
        {
            using var pen = new Pen(CardBorder);
            e.Graphics.DrawLine(pen, 0, 0, footer.Width, 0);
        };
        var close = new Button
        {
            Text = "Close",
            Size = new Size(100, 32),
            DialogResult = DialogResult.OK,
            Anchor = AnchorStyles.Top | AnchorStyles.Right,
            UseMnemonic = false,
            FlatStyle = FlatStyle.System
        };
        close.Location = new Point(footer.Width - close.Width - 20, 12);
        footer.Controls.Add(close);
        footer.Resize += (_, _) => close.Left = footer.ClientSize.Width - close.Width - LogicalToDeviceUnits(20);

        if (lockCloseSeconds > 0)
        {
            _remainingLockSeconds = lockCloseSeconds;
            close.Enabled = false;
            close.Size = new Size(124, 32);
            close.Text = $"Close ({_remainingLockSeconds}s)";
            var hint = new Label
            {
                ForeColor = Color.FromArgb(100, 110, 124),
                AutoSize = true,
                UseMnemonic = false,
                Text = $"Please review this guide — Close unlocks in {_remainingLockSeconds}s"
            };
            footer.Controls.Add(hint);
            hint.Left = 20;
            hint.Top = Math.Max(0, (footer.Height - hint.PreferredHeight) / 2);
            Shown += (_, _) =>
            {
                if (_lockTimer != null || _remainingLockSeconds <= 0) return;
                _lockTimer = new System.Windows.Forms.Timer { Interval = 1000 };
                _lockTimer.Tick += (_, _) =>
                {
                    _remainingLockSeconds--;
                    if (_remainingLockSeconds > 0)
                    {
                        close.Text = $"Close ({_remainingLockSeconds}s)";
                        hint.Text = $"Please review this guide — Close unlocks in {_remainingLockSeconds}s";
                        return;
                    }
                    _lockTimer?.Stop();
                    _lockTimer?.Dispose();
                    _lockTimer = null;
                    close.Text = "Close";
                    close.Enabled = true;
                    hint.Visible = false;
                    AcceptButton = close;
                    CancelButton = close;
                };
                _lockTimer.Start();
            };
        }
        else
        {
            AcceptButton = close;
            CancelButton = close;
        }

        // Header: auto-sizing so wrapped subtitles never clip at any DPI.
        _header = new Panel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = _accent,
            Padding = new Padding(24, 16, 24, 16)
        };
        var headerTable = new BufferedTableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = Color.Transparent
        };
        headerTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        headerTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        headerTable.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _title = new Label
        {
            Text = spec.WindowTitle,
            ForeColor = Color.White,
            Font = new Font("Segoe UI Semibold", 16f),
            AutoSize = true,
            UseMnemonic = false,
            Margin = new Padding(0, 0, 0, 4)
        };
        _sub = new Label
        {
            Text = spec.Subtitle,
            ForeColor = Color.FromArgb(235, 242, 252),
            AutoSize = true,
            UseMnemonic = false,
            Margin = new Padding(0)
        };
        headerTable.Controls.Add(_title, 0, 0);
        headerTable.Controls.Add(_sub, 0, 1);
        _header.Controls.Add(headerTable);
        _header.Resize += (_, _) => ApplyHeaderWidth();

        // Body
        _body = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(0) };
        _flow = new BufferedFlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Location = new Point(0, 0),
            Padding = new Padding(20, 16, 20, 16)
        };
        _body.Controls.Add(_flow);

        for (int i = 0; i < spec.Steps.Count; i++)
            _flow.Controls.Add(BuildStepCard(i + 1, spec.Steps[i]));

        if (spec.Rules is { Count: > 0 })
            _flow.Controls.Add(BuildRulesCard(spec.RulesHeading, spec.Rules));

        Controls.Add(_body);
        Controls.Add(_header);
        Controls.Add(footer);

        _body.Resize += (_, _) => ApplyWidth();
        Resize += (_, _) => ApplyHeaderWidth();
        Shown += (_, _) => { ApplyHeaderWidth(); ApplyWidth(); };
    }

    private int CardWidth => Math.Max(
        LogicalToDeviceUnits(300),
        _body.ClientSize.Width - _flow.Padding.Horizontal - SystemInformation.VerticalScrollBarWidth);

    private void ApplyHeaderWidth()
    {
        int w = Math.Max(160, _header.ClientSize.Width - _header.Padding.Horizontal);
        _header.SuspendLayout();
        _title.MaximumSize = new Size(w, 0);
        _sub.MaximumSize = new Size(w, 0);
        _header.ResumeLayout(true);
    }

    private void ApplyWidth()
    {
        int w = CardWidth;
        _body.SuspendLayout();
        _flow.SuspendLayout();
        foreach (var apply in _cardWidthAppliers) apply(w);
        _flow.ResumeLayout(true);
        _body.ResumeLayout(true);
    }

    private static void LockWidth(Control card, int w)
    {
        card.MinimumSize = new Size(w, 0);
        card.MaximumSize = new Size(w, 0);
        card.Width = w;
        card.Invalidate();
    }

    private Label Wrap(string text, Font? font = null, Color? color = null) => new()
    {
        Text = text,
        AutoSize = true,
        UseMnemonic = false,
        Font = font ?? Font,
        ForeColor = color ?? BodyText,
        Margin = new Padding(0)
    };

    private BufferedTableLayoutPanel BuildStepCard(int n, WorkflowGuideStep step)
    {
        var card = new BufferedTableLayoutPanel
        {
            BackColor = Color.White,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(16, 14, 16, 14),
            Margin = new Padding(0, 0, 0, 12),
            ColumnCount = 2,
            RowCount = 1
        };
        card.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        card.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        card.Paint += (_, e) =>
        {
            using var pen = new Pen(CardBorder);
            e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
        };

        var badge = new Label
        {
            Text = n.ToString(),
            Size = new Size(30, 30),
            Margin = new Padding(0, 0, 14, 0),
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = Color.White,
            BackColor = _accent,
            UseMnemonic = false,
            Font = new Font("Segoe UI", 10.5f, FontStyle.Bold)
        };
        badge.SizeChanged += (_, _) => RoundBadge(badge);
        RoundBadge(badge);

        var stack = new BufferedTableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0)
        };
        stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var t = Wrap(step.Title, new Font("Segoe UI", 10.5f, FontStyle.Bold), Color.FromArgb(32, 33, 36));
        t.Margin = new Padding(0, 0, 0, 4);
        var b = Wrap(step.Body);
        stack.Controls.Add(t, 0, 0);
        stack.Controls.Add(b, 0, 1);

        card.Controls.Add(badge, 0, 0);
        card.Controls.Add(stack, 1, 0);

        _cardWidthAppliers.Add(w =>
        {
            LockWidth(card, w);
            int badgeOuter = badge.Width + badge.Margin.Horizontal;
            int textWidth = Math.Max(140, w - card.Padding.Horizontal - badgeOuter);
            t.MaximumSize = new Size(textWidth, 0);
            b.MaximumSize = new Size(textWidth, 0);
        });
        return card;
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if (_remainingLockSeconds > 0 && e.CloseReason == CloseReason.UserClosing)
            e.Cancel = true;
        base.OnFormClosing(e);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && _lockTimer != null)
        {
            _lockTimer.Stop();
            _lockTimer.Dispose();
            _lockTimer = null;
        }
        base.Dispose(disposing);
    }

    private static void RoundBadge(Control c)
    {
        if (c.Width <= 0 || c.Height <= 0) return;
        using var gp = new GraphicsPath();
        gp.AddEllipse(0, 0, c.Width, c.Height);
        var old = c.Region;
        c.Region = new Region(gp);
        old?.Dispose();
    }

    private BufferedTableLayoutPanel BuildRulesCard(string? heading, IReadOnlyList<WorkflowGuideRule> rules)
    {
        var card = new BufferedTableLayoutPanel
        {
            BackColor = RulesTint,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(18, 14, 16, 14),
            Margin = new Padding(0, 0, 0, 12),
            ColumnCount = 1
        };
        card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        card.Paint += (_, e) =>
        {
            using var pen = new Pen(RulesBorder);
            e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
        };

        var labels = new List<Label>();
        void AddRow(Label l)
        {
            card.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            card.Controls.Add(l, 0, card.RowStyles.Count - 1);
            labels.Add(l);
        }

        if (!string.IsNullOrWhiteSpace(heading))
        {
            var head = Wrap(heading, new Font("Segoe UI", 11f, FontStyle.Bold), RulesText);
            head.Margin = new Padding(0, 0, 0, 8);
            AddRow(head);
        }

        foreach (var rule in rules)
        {
            var n = Wrap(rule.Title, new Font("Segoe UI", 9.5f, FontStyle.Bold), RulesText);
            n.Margin = new Padding(0, 4, 0, 2);
            AddRow(n);
            var b = Wrap(rule.Body);
            b.Margin = new Padding(0, 0, 0, 4);
            AddRow(b);
        }

        _cardWidthAppliers.Add(w =>
        {
            LockWidth(card, w);
            int textWidth = Math.Max(140, w - card.Padding.Horizontal);
            foreach (var l in labels) l.MaximumSize = new Size(textWidth, 0);
        });
        return card;
    }
}
