namespace SKSB_App.Core.Integration.Erp;

using System.Drawing.Drawing2D;
using System.Text;
using ExcelDna.Integration;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.AiSearch;

public record ImportSkippedRecord
{
    public int ExcelRowNumber { get; init; }
    public string Identifier { get; init; } = string.Empty;
    public string NameOrTitle { get; init; } = string.Empty;
    public string Reason { get; init; } = string.Empty;

    /// <summary>Optional grouping label (e.g. "Department", "Wages", "Thumbprint") shown when there is no Excel row.</summary>
    public string Category { get; init; } = string.Empty;

    /// <summary>Optional key used to group repetitive items into one issue type.</summary>
    public string GroupKey { get; init; } = string.Empty;

    /// <summary>Calm one-line title of the issue type (shown once per group).</summary>
    public string SummaryTitle { get; init; } = string.Empty;

    /// <summary>What to fix (shown once per group).</summary>
    public string FixGuidance { get; init; } = string.Empty;
}

public class ImportSummaryReport
{
    public string SourceSystemName { get; init; } = "ERP";
    public string EntityLabel { get; init; } = "Record";
    public int SuccessfullyImportedCount { get; init; } = 0;
    public int FilteredExclusionCount { get; init; } = 0;
    public string FilterRuleDescription { get; init; } = string.Empty;
    public List<ImportSkippedRecord> SkippedErrors { get; init; } = new();

    /// <summary>
    /// Optional prominent banner (e.g. "fix these in SQL Payroll, otherwise the data shown is incomplete"). When set,
    /// the dialog switches to advisory wording ("View Advisories...").
    /// </summary>
    public string? AdvisoryBanner { get; init; }

    /// <summary>Label of the issue count line / detail report; defaults to "Skipped Entries (Errors)".</summary>
    public string? SkippedSectionTitle { get; init; }

    /// <summary>Optional dialog title override (defaults to "Import Completed ...").</summary>
    public string? Title { get; init; }

    /// <summary>Optional closing line (defaults to the "Review ... click 'Save to System'" hint).</summary>
    public string? FooterHint { get; init; }

    internal bool IsAdvisoryMode => !string.IsNullOrWhiteSpace(AdvisoryBanner);
    internal string EffectiveSkippedSectionTitle =>
        !string.IsNullOrWhiteSpace(SkippedSectionTitle)
            ? SkippedSectionTitle!
            : (IsAdvisoryMode ? Loc.T("import.advisoriesTitle") : Loc.T("import.skippedTitle"));
}

public class ImportResultDialog : Form
{
    private readonly ImportSummaryReport _report;

    public ImportResultDialog(ImportSummaryReport report, string fileName)
    {
        SuspendLayout();
        _report = report;
        Text = Loc.T("import.windowTitle", report.SourceSystemName);
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(24, 20, 24, 20);
        BackColor = Color.White;

        bool hasErrors = _report.SkippedErrors.Count > 0;
        if (hasErrors)
        {
            try { AiErrorContextBuffer.RecordImportReport(report, fileName); } catch { }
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
            Size = new Size(36, 36),
            Margin = new Padding(0, 2, 16, 0)
        };

        pnlIndicator.Paint += (s, e) =>
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            e.Graphics.ScaleTransform(pnlIndicator.ClientSize.Width / 36f, pnlIndicator.ClientSize.Height / 36f);
            Color iconColor = hasErrors ? Color.FromArgb(217, 119, 6) : Color.FromArgb(16, 149, 193);
            using var brush = new SolidBrush(iconColor);
            e.Graphics.FillEllipse(brush, 2, 2, 32, 32);

            using var pen = new Pen(Color.White, 2.5f);
            if (!hasErrors)
            {
                e.Graphics.DrawLines(pen, new Point[] { new(10, 18), new(16, 24), new(26, 12) });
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

        var lblTitle = new Label
        {
            Text = !string.IsNullOrWhiteSpace(_report.Title)
                ? _report.Title!
                : (hasErrors ? Loc.T("import.completedAdvisories") : Loc.T("import.completedSuccess")),
            Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
            ForeColor = Color.FromArgb(30, 41, 59),
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 8)
        };

        var sbMessage = new StringBuilder();
        if (!string.IsNullOrWhiteSpace(fileName))
        {
            sbMessage.AppendLine(Loc.T("import.source", fileName));
            sbMessage.AppendLine();
        }

        if (!string.IsNullOrWhiteSpace(_report.FilterRuleDescription))
        {
            sbMessage.AppendLine(Loc.T("import.filterRule", _report.FilterRuleDescription));
        }

        if (_report.FilteredExclusionCount > 0)
        {
            sbMessage.AppendLine(Loc.T("import.excludedCount", _report.FilteredExclusionCount));
        }

        sbMessage.AppendLine(Loc.T("import.importedCount", _report.SuccessfullyImportedCount, _report.EntityLabel));
        var groups = BuildIssueGroups();
        if (hasErrors && groups.Count > 0 && (_report.IsAdvisoryMode || groups.Count < _report.SkippedErrors.Count))
        {
            sbMessage.AppendLine(Loc.T("import.advisoryGroupCount", _report.EffectiveSkippedSectionTitle, groups.Count, _report.SkippedErrors.Count));
            foreach (var g in groups.Take(6))
            {
                string cat = string.IsNullOrWhiteSpace(g.Category) ? string.Empty : $"[{g.Category}] ";
                sbMessage.AppendLine($"  • {cat}{g.Title} ({g.Items.Count})");
            }
            if (groups.Count > 6)
                sbMessage.AppendLine(Loc.T("import.moreIssueTypes", groups.Count - 6));
        }
        else
        {
            sbMessage.AppendLine(Loc.T(
                _report.IsAdvisoryMode ? "import.advisoryCount" : "import.skippedCount",
                _report.EffectiveSkippedSectionTitle,
                _report.SkippedErrors.Count));
        }
        sbMessage.AppendLine();
        sbMessage.AppendLine(!string.IsNullOrWhiteSpace(_report.FooterHint)
            ? _report.FooterHint
            : Loc.T("import.defaultFooterHint"));

        Label? lblBanner = null;
        if (_report.IsAdvisoryMode)
        {
            lblBanner = new Label
            {
                Text = _report.AdvisoryBanner,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(146, 64, 14),
                BackColor = Color.FromArgb(254, 243, 199),
                BorderStyle = BorderStyle.FixedSingle,
                AutoSize = true,
                MaximumSize = new Size(460, 0),
                Padding = new Padding(10, 8, 10, 8),
                Margin = new Padding(0, 0, 0, 12)
            };
        }

        var lblMessage = new Label
        {
            Text = sbMessage.ToString(),
            Font = new Font("Segoe UI", 9.5f),
            ForeColor = Color.FromArgb(71, 85, 105),
            AutoSize = true,
            MaximumSize = new Size(460, 0),
            Margin = new Padding(0, 0, 0, 18)
        };

        var flowButtons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Dock = DockStyle.Fill,
            Margin = Padding.Empty
        };

        var btnOk = new Button
        {
            Text = Loc.T("common.ok"),
            Font = new Font("Segoe UI", 9f),
            AutoSize = true,
            Padding = new Padding(16, 6, 16, 6),
            BackColor = Color.FromArgb(241, 245, 249),
            FlatStyle = FlatStyle.Flat,
            DialogResult = DialogResult.OK
        };
        btnOk.FlatAppearance.BorderSize = 1;
        btnOk.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
        btnOk.Click += (_, _) => Close();
        flowButtons.Controls.Add(btnOk);

        if (hasErrors)
        {
            var btnViewErrors = new Button
            {
                Text = _report.IsAdvisoryMode
                    ? Loc.T("import.reviewIssues", groups.Count)
                    : Loc.T("import.viewSkipped", _report.SkippedErrors.Count),
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                AutoSize = true,
                Padding = new Padding(14, 6, 14, 6),
                ForeColor = _report.IsAdvisoryMode ? Color.FromArgb(146, 64, 14) : Color.FromArgb(185, 28, 28),
                BackColor = _report.IsAdvisoryMode ? Color.FromArgb(254, 243, 199) : Color.FromArgb(254, 242, 242),
                FlatStyle = FlatStyle.Flat
            };
            btnViewErrors.FlatAppearance.BorderColor = _report.IsAdvisoryMode
                ? Color.FromArgb(252, 211, 77)
                : Color.FromArgb(252, 165, 165);
            btnViewErrors.Click += (_, _) => ShowDetailedErrors();
            flowButtons.Controls.Add(btnViewErrors);

            var btnAskAi = MakeAskAiButton();
            btnAskAi.Click += (_, _) => AskSksbAi(null);
            flowButtons.Controls.Add(btnAskAi);
        }

        pnlContent.Controls.Add(lblTitle);
        if (lblBanner != null) pnlContent.Controls.Add(lblBanner);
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

    private void ShowDetailedErrors()
    {
        ShowGroupedDetails();
    }

    private static Button MakeAskAiButton()
    {
        var b = new Button
        {
            Text = Loc.T("aiSearch.askAiToFix"),
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            AutoSize = true,
            Padding = new Padding(14, 6, 14, 6),
            ForeColor = Color.FromArgb(3, 105, 161),
            BackColor = Color.FromArgb(240, 249, 255),
            FlatStyle = FlatStyle.Flat
        };
        b.FlatAppearance.BorderColor = Color.FromArgb(125, 211, 252);
        return b;
    }

    /// <summary>Closes the dialog(s) and asks SKSB AI (queued on Excel's macro thread; no COM in the click handler).</summary>
    private void AskSksbAi(Form? detailForm)
    {
        try
        {
            string source = _report.SourceSystemName;
            string question = Loc.T("aiSearch.prompt.fixImportErrors", source);
            try { detailForm?.Close(); } catch { }
            try { Close(); } catch { }
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { AiSearchTaskPaneManager.AskInActiveWorkbook(null, question); }
                catch { }
            });
        }
        catch { }
    }

    // =========================================================================
    // GROUPING
    // =========================================================================
    internal sealed class IssueGroup
    {
        public string Category { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public string FixGuidance { get; set; } = string.Empty;
        public List<ImportSkippedRecord> Items { get; } = new();
    }

    internal List<IssueGroup> BuildIssueGroups()
    {
        var order = new List<IssueGroup>();
        var map = new Dictionary<string, IssueGroup>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in _report.SkippedErrors)
        {
            string key = !string.IsNullOrWhiteSpace(r.GroupKey) ? r.GroupKey
                : (!string.IsNullOrWhiteSpace(r.Category) ? r.Category : "general");
            if (!map.TryGetValue(key, out var g))
            {
                g = new IssueGroup();
                map[key] = g;
                order.Add(g);
            }
            if (g.Category.Length == 0 && !string.IsNullOrWhiteSpace(r.Category)) g.Category = r.Category;
            if (g.Title.Length == 0 && !string.IsNullOrWhiteSpace(r.SummaryTitle)) g.Title = r.SummaryTitle;
            if (g.FixGuidance.Length == 0 && !string.IsNullOrWhiteSpace(r.FixGuidance)) g.FixGuidance = r.FixGuidance;
            g.Items.Add(r);
        }
        foreach (var g in order)
        {
            if (g.Title.Length == 0) g.Title = g.Category.Length > 0 ? g.Category : "Issue";
        }
        return order;
    }

    private static string FormatItemLine(ImportSkippedRecord r)
    {
        var parts = new List<string>();
        if (r.ExcelRowNumber > 0) parts.Add($"Row {r.ExcelRowNumber}");
        if (!string.IsNullOrWhiteSpace(r.Identifier)) parts.Add(r.Identifier.Trim());
        if (!string.IsNullOrWhiteSpace(r.NameOrTitle)) parts.Add(r.NameOrTitle.Trim());
        string head = string.Join(" | ", parts);
        string reason = (r.Reason ?? string.Empty).Trim();
        if (head.Length == 0) return reason;
        return reason.Length == 0 ? head : $"{head} — {reason}";
    }

    private string BuildGuideText(List<IssueGroup> groups)
    {
        var sb = new StringBuilder();
        sb.AppendLine(Loc.T("import.details.overviewHeader", _report.EffectiveSkippedSectionTitle, groups.Count, _report.SkippedErrors.Count));
        sb.AppendLine();
        if (_report.IsAdvisoryMode)
        {
            sb.AppendLine(_report.AdvisoryBanner);
            sb.AppendLine();
        }
        foreach (var g in groups)
        {
            string cat = g.Category.Length > 0 ? $"[{g.Category}] " : string.Empty;
            sb.AppendLine($"{cat}{g.Title} ({g.Items.Count})");
            if (g.FixGuidance.Length > 0) sb.AppendLine($"  {g.FixGuidance}");
            foreach (var it in g.Items) sb.AppendLine($"    - {FormatItemLine(it)}");
            sb.AppendLine();
        }
        return sb.ToString();
    }

    // =========================================================================
    // GROUPED DETAIL WINDOW
    // =========================================================================
    private void ShowGroupedDetails()
    {
        var groups = BuildIssueGroups();
        var border = Color.FromArgb(226, 232, 240);

        using var errForm = new Form
        {
            Text = Loc.T(
                _report.IsAdvisoryMode ? "import.details.advisoriesWindowTitle" : "import.details.skippedWindowTitle",
                _report.SourceSystemName),
            Size = new Size(760, 560),
            MinimumSize = new Size(560, 400),
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.Sizable,
            MinimizeBox = false,
            MaximizeBox = true,
            BackColor = Color.FromArgb(248, 250, 252)
        };
        errForm.SuspendLayout();

        // ---- Header ----
        var header = new Panel { Dock = DockStyle.Top, BackColor = Color.White, AutoSize = true, Padding = new Padding(16, 12, 16, 12) };
        header.Paint += (_, e) => { using var p = new Pen(border); e.Graphics.DrawLine(p, 0, header.Height - 1, header.Width, header.Height - 1); };
        var headerFlow = new FlowLayoutPanel
        {
            Dock = DockStyle.Top, FlowDirection = FlowDirection.TopDown, WrapContents = false,
            AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = Padding.Empty
        };
        headerFlow.Controls.Add(new Label
        {
            Text = Loc.T("import.details.overviewHeader", _report.EffectiveSkippedSectionTitle, groups.Count, _report.SkippedErrors.Count),
            Font = new Font("Segoe UI", 11f, FontStyle.Bold),
            ForeColor = Color.FromArgb(30, 41, 59),
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4)
        });
        Label? lblBannerNote = null;
        if (_report.IsAdvisoryMode)
        {
            lblBannerNote = new Label
            {
                Text = _report.AdvisoryBanner,
                Font = new Font("Segoe UI", 9f),
                ForeColor = Color.FromArgb(100, 116, 139),
                AutoSize = true,
                Margin = Padding.Empty
            };
            headerFlow.Controls.Add(lblBannerNote);
        }
        header.Controls.Add(headerFlow);

        // ---- Footer ----
        var footer = new Panel { Dock = DockStyle.Bottom, Height = 52, BackColor = Color.White, Padding = new Padding(16, 10, 16, 10) };
        footer.Paint += (_, e) => { using var p = new Pen(border); e.Graphics.DrawLine(p, 0, 0, footer.Width, 0); };

        Button MakeButton(string text)
        {
            var b = new Button
            {
                Text = text,
                Font = new Font("Segoe UI", 9f),
                AutoSize = true,
                Padding = new Padding(12, 3, 12, 3),
                BackColor = Color.FromArgb(241, 245, 249),
                FlatStyle = FlatStyle.Flat
            };
            b.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            return b;
        }

        var btnClose = MakeButton(Loc.T("import.details.close"));
        btnClose.DialogResult = DialogResult.OK;
        btnClose.Dock = DockStyle.Right;

        var leftFlow = new FlowLayoutPanel { Dock = DockStyle.Left, AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Margin = Padding.Empty };
        var btnToggleAll = MakeButton(Loc.T("import.details.expandAll"));
        var btnCopy = MakeButton(Loc.T("import.details.copyGuide"));
        leftFlow.Controls.Add(btnToggleAll);
        leftFlow.Controls.Add(btnCopy);
        var btnAskAiDetail = MakeAskAiButton();
        btnAskAiDetail.Padding = new Padding(12, 3, 12, 3);
        btnAskAiDetail.Font = new Font("Segoe UI", 9f);
        btnAskAiDetail.Click += (_, _) => AskSksbAi(errForm);
        leftFlow.Controls.Add(btnAskAiDetail);
        footer.Controls.Add(leftFlow);
        footer.Controls.Add(btnClose);
        errForm.AcceptButton = btnClose;

        // ---- Scroll area with cards ----
        var scrollPanel = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(16, 12, 16, 12), BackColor = errForm.BackColor };
        var cards = new List<(Panel Card, Label Body, TextBox Detail, Action<bool> SetExpanded)>();

        foreach (var group in groups)
        {
            var g = group;
            var card = new Panel { BackColor = Color.White, Padding = new Padding(14, 12, 14, 12), AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 0, 0, 10) };
            card.Paint += (_, e) => { using var p = new Pen(border); e.Graphics.DrawRectangle(p, 0, 0, card.Width - 1, card.Height - 1); };

            var flow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false,
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = Padding.Empty
            };

            var top = new FlowLayoutPanel { FlowDirection = FlowDirection.LeftToRight, WrapContents = false, AutoSize = true, Margin = new Padding(0, 0, 0, 6) };
            if (g.Category.Length > 0)
            {
                top.Controls.Add(new Label
                {
                    Text = $"[{g.Category}]", AutoSize = true, Font = new Font("Segoe UI", 8.5f),
                    ForeColor = Color.FromArgb(100, 116, 139), BackColor = Color.FromArgb(241, 245, 249),
                    Padding = new Padding(4, 2, 4, 2), Margin = new Padding(0, 0, 8, 0)
                });
            }
            top.Controls.Add(new Label
            {
                Text = g.Title, AutoSize = true, Font = new Font("Segoe UI", 10f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59), Margin = new Padding(0, 0, 10, 0)
            });
            top.Controls.Add(new Label
            {
                Text = Loc.T("import.details.affectedCount", g.Items.Count), AutoSize = true, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(146, 64, 14), BackColor = Color.FromArgb(254, 243, 199),
                Padding = new Padding(6, 2, 6, 2), Margin = new Padding(0, 1, 0, 0)
            });
            flow.Controls.Add(top);

            string bodyText = g.FixGuidance.Length > 0 ? g.FixGuidance
                : (g.Items.Count == 1 ? (g.Items[0].Reason ?? string.Empty) : string.Empty);
            var body = new Label
            {
                Text = bodyText, AutoSize = true, Font = new Font("Segoe UI", 9.5f),
                ForeColor = Color.FromArgb(71, 85, 105), Margin = new Padding(0, 0, 0, 8),
                MaximumSize = new Size(300, 0), Visible = bodyText.Length > 0
            };
            flow.Controls.Add(body);

            var btn = new Button
            {
                Text = Loc.T("import.details.showExactList", g.Items.Count), AutoSize = true, FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9f), ForeColor = Color.FromArgb(3, 105, 161), BackColor = Color.White,
                Margin = new Padding(0, 0, 0, 4), Padding = new Padding(8, 2, 8, 2)
            };
            btn.FlatAppearance.BorderColor = border;

            var txt = new TextBox
            {
                Visible = false, Multiline = true, ReadOnly = true, WordWrap = false, ScrollBars = ScrollBars.Both,
                Font = new Font("Consolas", 9f), BackColor = Color.FromArgb(248, 250, 252), BorderStyle = BorderStyle.FixedSingle,
                Height = Math.Min(220, Math.Max(68, g.Items.Count * 18 + 20)), Width = 300, Margin = new Padding(0, 4, 0, 0)
            };
            bool populated = false;

            void SetExpanded(bool expand)
            {
                if (txt.Visible == expand) return;
                scrollPanel.SuspendLayout();
                if (expand && !populated)
                {
                    txt.Text = string.Join(Environment.NewLine, g.Items.Select(FormatItemLine));
                    populated = true;
                }
                txt.Visible = expand;
                btn.Text = expand ? Loc.T("import.details.hideExactList") : Loc.T("import.details.showExactList", g.Items.Count);
                scrollPanel.ResumeLayout(true);
            }
            btn.Click += (_, _) => SetExpanded(!txt.Visible);

            flow.Controls.Add(btn);
            flow.Controls.Add(txt);
            card.Controls.Add(flow);
            cards.Add((card, body, txt, SetExpanded));
        }

        var stack = new FlowLayoutPanel
        {
            Dock = DockStyle.Top, FlowDirection = FlowDirection.TopDown, WrapContents = false,
            AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = Padding.Empty
        };
        foreach (var c in cards) stack.Controls.Add(c.Card);
        scrollPanel.Controls.Add(stack);

        void ResizeCards()
        {
            int w = Math.Max(300, scrollPanel.ClientSize.Width - 36);
            if (lblBannerNote != null) lblBannerNote.MaximumSize = new Size(Math.Max(300, header.ClientSize.Width - 36), 0);
            foreach (var c in cards)
            {
                c.Card.MinimumSize = new Size(w, 0);
                c.Card.MaximumSize = new Size(w, 0);
                c.Card.Width = w;
                c.Body.MaximumSize = new Size(Math.Max(200, w - 32), 0);
                c.Detail.Width = Math.Max(200, w - 32);
            }
        }
        scrollPanel.SizeChanged += (_, _) => ResizeCards();
        header.SizeChanged += (_, _) =>
        {
            if (lblBannerNote != null) lblBannerNote.MaximumSize = new Size(Math.Max(300, header.ClientSize.Width - 36), 0);
        };

        // ---- Footer actions ----
        bool allExpanded = false;
        btnToggleAll.Click += (_, _) =>
        {
            allExpanded = !allExpanded;
            scrollPanel.SuspendLayout();
            foreach (var c in cards) c.SetExpanded(allExpanded);
            scrollPanel.ResumeLayout(true);
            btnToggleAll.Text = allExpanded ? Loc.T("import.details.collapseAll") : Loc.T("import.details.expandAll");
        };

        var copyTimer = new System.Windows.Forms.Timer { Interval = 1500 };
        errForm.Disposed += (_, _) => copyTimer.Dispose();
        copyTimer.Tick += (_, _) =>
        {
            copyTimer.Stop();
            btnCopy.Text = Loc.T("import.details.copyGuide");
        };
        btnCopy.Click += (_, _) =>
        {
            try { Clipboard.SetText(BuildGuideText(groups)); }
            catch (Exception) { return; }
            btnCopy.Text = Loc.T("import.details.copied");
            copyTimer.Stop();
            copyTimer.Start();
        };

        errForm.Controls.Add(scrollPanel);
        errForm.Controls.Add(footer);
        errForm.Controls.Add(header);
        errForm.AutoScaleDimensions = new SizeF(96f, 96f);
        errForm.AutoScaleMode = AutoScaleMode.Dpi;
        errForm.ResumeLayout(false);
        errForm.PerformLayout();
        ResizeCards();
        errForm.ShowDialog(this);
    }
}