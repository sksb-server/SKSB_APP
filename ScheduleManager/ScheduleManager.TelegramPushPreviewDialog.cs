namespace SKSB_App.ScheduleManager;

using System.Drawing;
using SKSB_App.Core.Localization;
using System.Net;
using System.Text.RegularExpressions;

/// <summary>Pre-send preview for the Telegram schedule push.</summary>
internal sealed class TelegramPushPreviewDialog : Form
{
    private readonly List<(string Name, string Title, string Body)> _willSend;
    private readonly List<(string Name, string Title, string Body)> _already;
    private readonly CheckedListBox _lbSend = new(), _lbDone = new();
    private readonly ListBox _lbUnlinked = new();
    private readonly Button _btnSend = new();
    private readonly Label _lblPreviewHdr = new();
    private readonly RichTextBox _rtb = new();

    public TelegramPushPreviewDialog(DateOnly targetDate, List<(string Name, string Title, string Body)> willSend,
        List<(string Name, string Title, string Body)> already, List<string> unlinked, bool isEarlyFuturePush)
    {
        _already = already;
        string dateStr = targetDate.ToString("yyyy-MM-dd");
        var date = targetDate.ToDateTime(TimeOnly.MinValue);
        _willSend = willSend;
        Text = Loc.T("schedule.telegramPush.previewTitle");
        Size = new Size(860, 580);
        MinimumSize = new Size(700, 460);
        StartPosition = FormStartPosition.CenterParent;
        Font = new Font("Segoe UI", 9F);
        ShowInTaskbar = false;

        // Header
        var header = new Panel { Dock = DockStyle.Top, Height = isEarlyFuturePush ? 120 : 70, Padding = new Padding(12, 8, 12, 4) };
        var warn = new Label
        {
            Dock = DockStyle.Bottom, Height = 40, Visible = isEarlyFuturePush, Padding = new Padding(8, 4, 8, 4),
            BackColor = Color.FromArgb(255, 243, 205), ForeColor = Color.FromArgb(102, 77, 3),
            Text = Loc.T("schedule.telegramPush.earlyWarn")
        };
        var stats = new Label
        {
            Dock = DockStyle.Top, Height = 22, ForeColor = Color.DimGray,
            Text = Loc.T("schedule.telegramPush.stats", willSend.Count, already.Count, unlinked.Count)
        };
        var title = new Label
        {
            Dock = DockStyle.Top, Height = 30, Font = new Font("Segoe UI Semibold", 13F),
            Text = Loc.T("schedule.telegramPush.header", dateStr, date.ToString("ddd"))
        };
        header.Controls.Add(warn);
        header.Controls.Add(stats);
        header.Controls.Add(title);

        // Buttons
        var bar = new Panel { Dock = DockStyle.Bottom, Height = 52, Padding = new Padding(12) };
        var send = _btnSend;
        send.DialogResult = DialogResult.OK;
        send.Dock = DockStyle.Right;
        send.Width = 190;
        send.BackColor = Color.FromArgb(0, 136, 204);
        send.ForeColor = Color.White;
        send.FlatStyle = FlatStyle.Flat;
        send.FlatAppearance.BorderSize = 0;
        var cancel = new Button { Text = Loc.T("schedule.telegramPush.btnCancel"), DialogResult = DialogResult.Cancel, Dock = DockStyle.Right, Width = 100 };
        var gap = new Panel { Dock = DockStyle.Right, Width = 8 };
        bar.Controls.Add(cancel);
        bar.Controls.Add(gap);
        bar.Controls.Add(send);
        CancelButton = cancel;
        AcceptButton = send;

        // Left tabs
        var tabs = new TabControl { Dock = DockStyle.Fill };
        void AddTab(string text, ListBox lb, IEnumerable<string> items, string? note = null, bool checkedDefault = false)
        {
            var tp = new TabPage(text);
            lb.Dock = DockStyle.Fill;
            lb.IntegralHeight = false;
            if (lb is CheckedListBox clb)
            {
                clb.CheckOnClick = false;
                foreach (var it in items) clb.Items.Add(it, checkedDefault);
                clb.ItemCheck += (_, _) => BeginInvoke(UpdateSendButton);
                clb.MouseDown += (_, e) =>
                {
                    int i = clb.IndexFromPoint(e.Location);
                    if (i >= 0 && e.X < 20) clb.SetItemChecked(i, !clb.GetItemChecked(i));
                };
                tp.Controls.Add(clb);
                var top = new Panel { Dock = DockStyle.Top, Height = note != null ? 44 : 28 };
                var all = new Button { Text = Loc.T("schedule.telegramPush.btnAll"), Dock = DockStyle.Left, Width = 50 };
                var none = new Button { Text = Loc.T("schedule.telegramPush.btnNone"), Dock = DockStyle.Left, Width = 50 };
                all.Click += (_, _) => SetAll(clb, true);
                none.Click += (_, _) => SetAll(clb, false);
                if (note != null)
                    top.Controls.Add(new Label { Dock = DockStyle.Fill, Text = note, ForeColor = Color.DarkOrange, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(6, 0, 0, 0) });
                top.Controls.Add(none);
                top.Controls.Add(all);
                tp.Controls.Add(top);
            }
            else
            {
                lb.Items.AddRange(items.Cast<object>().ToArray());
                tp.Controls.Add(lb);
                if (note != null)
                    tp.Controls.Add(new Label { Dock = DockStyle.Top, Height = 44, Text = note, ForeColor = Color.DarkOrange, Padding = new Padding(4) });
            }
            tabs.TabPages.Add(tp);
        }
        AddTab(Loc.T("schedule.telegramPush.tabWillSend", willSend.Count), _lbSend, willSend.Select(w => w.Name), null, true);
        AddTab(Loc.T("schedule.telegramPush.tabAlreadySent", already.Count), _lbDone, already.Select(w => w.Name),
            Loc.T("schedule.telegramPush.tabAlreadyHint"));
        AddTab(Loc.T("schedule.telegramPush.tabNotLinked", unlinked.Count), _lbUnlinked, unlinked,
            Loc.T("schedule.telegramPush.tabUnlinkedHint"));

        // Right preview
        var right = new Panel { Dock = DockStyle.Fill };
        _lblPreviewHdr.Dock = DockStyle.Top;
        _lblPreviewHdr.Height = 32;
        _lblPreviewHdr.AutoEllipsis = true;
        _lblPreviewHdr.TextAlign = ContentAlignment.MiddleLeft;
        _lblPreviewHdr.Font = new Font("Segoe UI Semibold", 10F);
        _lblPreviewHdr.Padding = new Padding(10, 0, 8, 0);
        var hint = new Label
        {
            Dock = DockStyle.Bottom, Height = 26, ForeColor = Color.DimGray, Padding = new Padding(10, 4, 8, 4),
            Text = Loc.T("schedule.telegramPush.htmlHint")
        };
        var rtbWrap = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(232, 241, 250), Padding = new Padding(10, 8, 10, 8) };
        _rtb.Dock = DockStyle.Fill;
        _rtb.ReadOnly = true;
        _rtb.BorderStyle = BorderStyle.None;
        _rtb.BackColor = Color.FromArgb(232, 241, 250);
        _rtb.Font = new Font("Segoe UI", 10F);
        rtbWrap.Controls.Add(_rtb);
        right.Controls.Add(rtbWrap);
        right.Controls.Add(hint);
        right.Controls.Add(_lblPreviewHdr);

        var split = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel1 };
        split.Panel1.Controls.Add(tabs);
        split.Panel2.Controls.Add(right);

        Controls.Add(split);
        Controls.Add(bar);
        Controls.Add(header);

        // Set SplitterDistance only after the form has its final laid-out width
        // (setting it before Controls.Add scales it proportionally against the default 150px width).
        Load += (_, _) =>
        {
            int target = 260;
            int max = Math.Max(180, split.Width - 320);
            split.SplitterDistance = Math.Min(target, max);
        };

        _lbSend.SelectedIndexChanged += (_, _) => ShowSelected(_lbSend, Loc.T("schedule.telegramPush.statusReady"));
        _lbDone.SelectedIndexChanged += (_, _) => ShowSelected(_lbDone, Loc.T("schedule.telegramPush.statusAlready"));
        _lbUnlinked.SelectedIndexChanged += (_, _) => NotLinked();
        tabs.SelectedIndexChanged += (_, _) =>
        {
            if (tabs.SelectedIndex == 0) ShowSelected(_lbSend, Loc.T("schedule.telegramPush.statusReady"));
            else if (tabs.SelectedIndex == 1) ShowSelected(_lbDone, Loc.T("schedule.telegramPush.statusAlready"));
            else NotLinked();
        };

        UpdateSendButton();
        if (_lbSend.Items.Count > 0) _lbSend.SelectedIndex = 0;
        else _lblPreviewHdr.Text = Loc.T("schedule.telegramPush.nothingToSend");
    }

    public IReadOnlyList<int> SelectedSendIndices => _lbSend.CheckedIndices.Cast<int>().ToList();
    public IReadOnlyList<int> SelectedResendIndices => _lbDone.CheckedIndices.Cast<int>().ToList();

    private static void SetAll(CheckedListBox clb, bool value)
    {
        for (int i = 0; i < clb.Items.Count; i++) clb.SetItemChecked(i, value);
    }

    private void UpdateSendButton()
    {
        int s = _lbSend.CheckedIndices.Count, r = _lbDone.CheckedIndices.Count;
        _btnSend.Text = s > 0 && r > 0 ? Loc.T("schedule.telegramPush.btnSendBoth", s, r)
            : r > 0 ? Loc.T("schedule.telegramPush.btnResend", r)
            : Loc.T("schedule.telegramPush.btnSend", s);
        _btnSend.Enabled = s + r > 0;
    }

    private void NotLinked()
    {
        _lblPreviewHdr.Text = Loc.T("schedule.telegramPush.notLinkedHdr");
        _rtb.Clear();
    }

    private void ShowSelected(ListBox lb, string status)
    {
        if (lb.SelectedIndex < 0) { _rtb.Clear(); return; }
        _lblPreviewHdr.Text = Loc.T("schedule.telegramPush.previewFor", lb.SelectedItem, status);
        var (_, title, body) = lb == _lbSend ? _willSend[lb.SelectedIndex] : _already[lb.SelectedIndex];
        Render(title + "\n\n" + body);
    }

    private void Render(string html)
    {
        _rtb.SuspendLayout();
        _rtb.Clear();
        bool bold = false, italic = false;
        int pos = 0;
        foreach (Match m in Regex.Matches(html, "</?(b|i)>", RegexOptions.IgnoreCase))
        {
            Append(html[pos..m.Index], bold, italic);
            bool close = m.Value[1] == '/';
            if (char.ToLowerInvariant(m.Groups[1].Value[0]) == 'b') bold = !close; else italic = !close;
            pos = m.Index + m.Length;
        }
        Append(html[pos..], bold, italic);
        _rtb.SelectionStart = 0;
        _rtb.ResumeLayout();
    }

    private void Append(string text, bool bold, bool italic)
    {
        if (text.Length == 0) return;
        var style = (bold ? FontStyle.Bold : FontStyle.Regular) | (italic ? FontStyle.Italic : FontStyle.Regular);
        _rtb.SelectionStart = _rtb.TextLength;
        _rtb.SelectionLength = 0;
        _rtb.SelectionFont = new Font("Segoe UI", 10F, style);
        _rtb.AppendText(WebUtility.HtmlDecode(text));
    }
}
