namespace SKSB_App.ScheduleManager;

using System.Drawing;
using System.Net;
using System.Text.RegularExpressions;

/// <summary>Pre-send preview for the Telegram schedule push.</summary>
internal sealed class TelegramPushPreviewDialog : Form
{
    private readonly List<(string Name, string Title, string Body)> _willSend;
    private readonly ListBox _lbSend = new(), _lbDone = new(), _lbUnlinked = new();
    private readonly Label _lblPreviewHdr = new();
    private readonly RichTextBox _rtb = new();

    public TelegramPushPreviewDialog(DateOnly targetDate, List<(string Name, string Title, string Body)> willSend,
        List<string> already, List<string> unlinked, bool isEarlyFuturePush)
    {
        string dateStr = targetDate.ToString("yyyy-MM-dd");
        var date = targetDate.ToDateTime(TimeOnly.MinValue);
        _willSend = willSend;
        Text = "Telegram Schedule Preview";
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
            Text = "⚠ It's before 7:00 PM — schedules may still change. Better to Save and let auto-push send at 7:00 PM (or 30 min after your last save), or click Send below to push now."
        };
        var stats = new Label
        {
            Dock = DockStyle.Top, Height = 22, ForeColor = Color.DimGray,
            Text = $"Will send: {willSend.Count}   •   Already sent (unchanged): {already.Count}   •   Not linked: {unlinked.Count}"
        };
        var title = new Label
        {
            Dock = DockStyle.Top, Height = 30, Font = new Font("Segoe UI Semibold", 13F),
            Text = $"Telegram Schedule Preview — {dateStr} ({date:ddd})"
        };
        header.Controls.Add(warn);
        header.Controls.Add(stats);
        header.Controls.Add(title);

        // Buttons
        var bar = new Panel { Dock = DockStyle.Bottom, Height = 52, Padding = new Padding(12) };
        var send = new Button
        {
            Text = $"Send to {willSend.Count} Worker(s)", DialogResult = DialogResult.OK, Enabled = willSend.Count > 0,
            Dock = DockStyle.Right, Width = 190, BackColor = Color.FromArgb(0, 136, 204), ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        send.FlatAppearance.BorderSize = 0;
        var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Dock = DockStyle.Right, Width = 100 };
        var gap = new Panel { Dock = DockStyle.Right, Width = 8 };
        bar.Controls.Add(cancel);
        bar.Controls.Add(gap);
        bar.Controls.Add(send);
        CancelButton = cancel;
        if (send.Enabled) AcceptButton = send;

        // Left tabs
        var tabs = new TabControl { Dock = DockStyle.Fill };
        void AddTab(string text, ListBox lb, IEnumerable<string> items, string? note = null)
        {
            var tp = new TabPage(text);
            lb.Dock = DockStyle.Fill;
            lb.IntegralHeight = false;
            lb.Items.AddRange(items.Cast<object>().ToArray());
            tp.Controls.Add(lb);
            if (note != null)
                tp.Controls.Add(new Label { Dock = DockStyle.Top, Height = 44, Text = note, ForeColor = Color.DarkOrange, Padding = new Padding(4) });
            tabs.TabPages.Add(tp);
        }
        AddTab($"Will Send ({willSend.Count})", _lbSend, willSend.Select(w => w.Name));
        AddTab($"Already Sent ({already.Count})", _lbDone, already);
        AddTab($"Not Linked ({unlinked.Count})", _lbUnlinked, unlinked,
            "These workers are on the board but haven't linked Telegram yet.");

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
            Text = "HTML preview — workers will receive this formatted message in Telegram within ~1 minute."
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

        _lbSend.SelectedIndexChanged += (_, _) => ShowSelected(_lbSend, "Ready to send");
        _lbDone.SelectedIndexChanged += (_, _) => ShowSelected(_lbDone, "Already sent");
        _lbUnlinked.SelectedIndexChanged += (_, _) => ShowSelected(_lbUnlinked, "Not linked on Telegram");
        tabs.SelectedIndexChanged += (_, _) =>
        {
            if (tabs.SelectedIndex == 0) ShowSelected(_lbSend, "Ready to send");
            else
            {
                _lblPreviewHdr.Text = tabs.SelectedIndex == 1 ? "Already sent — no change" : "Not linked — will not be notified";
                _rtb.Clear();
            }
        };

        if (_lbSend.Items.Count > 0) _lbSend.SelectedIndex = 0;
        else _lblPreviewHdr.Text = "Nothing to send";
    }

    private void ShowSelected(ListBox lb, string status)
    {
        if (lb.SelectedIndex < 0) return;
        _lblPreviewHdr.Text = $"Preview for {lb.SelectedItem} — {status}";
        _rtb.Clear();
        if (lb != _lbSend) return;
        var (_, title, body) = _willSend[lb.SelectedIndex];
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
