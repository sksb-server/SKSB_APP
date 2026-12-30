namespace SKSB_App.ReportGenerator;

using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

public static class BrktFormPdfExporter
{
    public static string BuildDefaultFileName(BrktFormRecord record)
    {
        var id = string.IsNullOrWhiteSpace(record.AktivitiId) ? record.Rujukan : record.AktivitiId;
        return SanitizeFileName("BRKT - " + (id ?? string.Empty).Trim());
    }

    public static string SanitizeFileName(string name)
    {
        var invalid = Path.GetInvalidFileNameChars();
        var s = new string((name ?? string.Empty).Select(c => Array.IndexOf(invalid, c) >= 0 ? '_' : c).ToArray()).Trim();
        return s.Length == 0 ? "BRKT" : s;
    }

    public static async Task ExportToPdfAsync(string html, string outputPath, Form? owner = null)
    {
        _ = owner; // host form is always an offscreen window; owner kept for API symmetry.
        var userData = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "SKSB_App", "ReportGenerator", "WebView2");

        using var host = new HiddenHostForm
        {
            ShowInTaskbar = false,
            FormBorderStyle = FormBorderStyle.None,
            StartPosition = FormStartPosition.Manual,
            Location = new Point(-20000, -20000),
            Size = new Size(1024, 1200),
            Opacity = 0
        };
        using var web = new WebView2 { Dock = DockStyle.Fill };
        host.Controls.Add(web);
        try
        {
            host.Show();
            var env = await CoreWebView2Environment.CreateAsync(null, userData);
            await web.EnsureCoreWebView2Async(env);

            var nav = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            web.CoreWebView2.NavigationCompleted += (_, e) => nav.TrySetResult(e.IsSuccess);
            web.CoreWebView2.NavigateToString(html);
            bool rendered;
            try { rendered = await nav.Task.WaitAsync(TimeSpan.FromSeconds(20)); }
            catch (TimeoutException) { throw new IOException("Timed out rendering the BRKT form for printing."); }
            if (!rendered) throw new IOException("Could not render the BRKT form for printing.");

            var ps = web.CoreWebView2.Environment.CreatePrintSettings();
            ps.Orientation = CoreWebView2PrintOrientation.Portrait;
            ps.PageWidth = 8.27;
            ps.PageHeight = 11.69;
            ps.MarginTop = 0; ps.MarginBottom = 0; ps.MarginLeft = 0; ps.MarginRight = 0;
            ps.ShouldPrintBackgrounds = true;
            ps.ShouldPrintHeaderAndFooter = false;

            bool ok = await web.CoreWebView2.PrintToPdfAsync(outputPath, ps);
            if (!ok) throw new IOException("WebView2 failed to write the PDF file. If the file is already open in a PDF viewer, close it and try again.");
        }
        finally
        {
            try { host.Close(); } catch { }
        }
    }

    private sealed class HiddenHostForm : Form
    {
        protected override bool ShowWithoutActivation => true;
    }
}
