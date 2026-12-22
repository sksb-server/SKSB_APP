namespace SKSB_App.Core.RuntimeUI.AiSearch;

/// <summary>Renders minimal inline Markdown (<c>**bold**</c>, <c>`code`</c>) in a read-only, selectable RichTextBox.</summary>
public static class AiMarkdownText
{
    private static readonly Color CodeBack = Color.FromArgb(0xF1, 0xF5, 0xF9);
    private static readonly Color CodeInk = Color.FromArgb(0x33, 0x41, 0x55);

    private readonly record struct Span(string Text, bool Bold, bool Code);

    public static RichTextBox Create(string markdown, Font bodyFont, Color ink, Color backColor)
    {
        var rtb = new RichTextBox
        {
            ReadOnly = true,
            BorderStyle = BorderStyle.None,
            ScrollBars = RichTextBoxScrollBars.None,
            TabStop = false,
            WordWrap = true,
            DetectUrls = false,
            Multiline = true,
            BackColor = backColor,
            ForeColor = ink,
            Font = bodyFont
        };

        using var boldFont = new Font(bodyFont, bodyFont.Style | FontStyle.Bold);
        using var codeFont = new Font("Consolas", Math.Max(6f, bodyFont.Size - 0.5f), bodyFont.Style, bodyFont.Unit);

        foreach (var sp in Parse(markdown ?? string.Empty))
        {
            int start = rtb.TextLength;
            rtb.AppendText(sp.Text);
            rtb.Select(start, sp.Text.Length);
            rtb.SelectionFont = sp.Code ? codeFont : sp.Bold ? boldFont : bodyFont;
            rtb.SelectionColor = sp.Code ? CodeInk : ink;
            rtb.SelectionBackColor = sp.Code ? CodeBack : backColor;
        }
        rtb.Select(0, 0);
        return rtb;
    }

    /// <summary>Plain text with markers removed, for layout measurement.</summary>
    public static string StripForMeasure(string markdown)
    {
        var sb = new System.Text.StringBuilder();
        foreach (var sp in Parse(markdown ?? string.Empty)) sb.Append(sp.Text);
        return sb.ToString();
    }

    private static List<Span> Parse(string s)
    {
        var res = new List<Span>();
        var cur = new System.Text.StringBuilder();
        void Flush(bool bold, bool code)
        {
            if (cur.Length == 0) return;
            res.Add(new Span(cur.ToString(), bold, code));
            cur.Clear();
        }

        int i = 0;
        while (i < s.Length)
        {
            if (s[i] == '`')
            {
                int end = s.IndexOf('`', i + 1);
                int nl = s.IndexOf('\n', i + 1);
                if (end > i + 1 && (nl < 0 || end < nl))
                {
                    Flush(false, false);
                    res.Add(new Span(s.Substring(i + 1, end - i - 1), false, true));
                    i = end + 1;
                    continue;
                }
            }
            else if (s[i] == '*' && i + 1 < s.Length && s[i + 1] == '*')
            {
                int end = s.IndexOf("**", i + 2, StringComparison.Ordinal);
                if (end > i + 2)
                {
                    Flush(false, false);
                    res.Add(new Span(s.Substring(i + 2, end - i - 2), true, false));
                    i = end + 2;
                    continue;
                }
            }
            cur.Append(s[i]);
            i++;
        }
        Flush(false, false);
        return res;
    }
}
