namespace SKSB_App.ReportGenerator;

using System.Reflection;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

public sealed class BrktFormEntryDialog : Form
{
    private const string Title = "BRKT Form — New Submission";
    private const string ResourceName = "SKSB_App.ReportGenerator.Resources.brkt_form.html";
    private const string VirtualHost = "sksb-brkt.local";

    private readonly WebView2 _web = new() { Dock = DockStyle.Fill };

    private BrktFormEntryDialog()
    {
        Text = Title;
        AutoScaleMode = AutoScaleMode.Dpi;
        Size = new Size(1020, 780);
        MinimumSize = new Size(760, 540);
        StartPosition = FormStartPosition.CenterParent;
        Controls.Add(_web);
        Load += async (_, _) => await InitAsync();
    }

    public static void ShowEntryDialog()
    {
        try
        {
            using var dlg = new BrktFormEntryDialog();
            dlg.ShowDialog(new ExcelWindowOwner());
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormEntryDialog.Show", ex);
            MessageBox.Show(new ExcelWindowOwner(), "Could not open the BRKT form: " + ex.Message, Title,
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task InitAsync()
    {
        try
        {
            string root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "SKSB_App", "ReportGenerator");
            string siteDir = Path.Combine(root, "brkt");
            Directory.CreateDirectory(siteDir);
            ExtractHtml(Path.Combine(siteDir, "index.html"));

            var env = await CoreWebView2Environment.CreateAsync(null, Path.Combine(root, "WebView2"));
            await _web.EnsureCoreWebView2Async(env);
            _web.CoreWebView2.SetVirtualHostNameToFolderMapping(VirtualHost, siteDir,
                CoreWebView2HostResourceAccessKind.Allow);
            _web.CoreWebView2.WebMessageReceived += OnWebMessage;
            _web.CoreWebView2.Navigate($"https://{VirtualHost}/index.html?lang=ms");
        }
        catch (WebView2RuntimeNotFoundException)
        {
            MessageBox.Show(this, "The Microsoft WebView2 Runtime is not installed. Install it from Microsoft (Evergreen Runtime) and try again.",
                Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            Close();
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormEntryDialog.Init", ex);
            MessageBox.Show(this, "Could not start the BRKT form: " + ex.Message, Title,
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            Close();
        }
    }

    private static void ExtractHtml(string target)
    {
        using var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(ResourceName)
            ?? throw new FileNotFoundException("Embedded resource missing: " + ResourceName);
        using var f = File.Create(target);
        s.CopyTo(f);
    }

    private async void OnWebMessage(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        try
        {
            using var doc = JsonDocument.Parse(e.WebMessageAsJson);
            var root = doc.RootElement;
            if (root.ValueKind == JsonValueKind.String)
            {
                // Message posted as a JSON string; unwrap.
                using var inner = JsonDocument.Parse(root.GetString() ?? "{}");
                await HandleAsync(inner.RootElement);
            }
            else await HandleAsync(root);
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktFormEntryDialog.WebMessage", ex);
            await ReplyAsync(false, "Error: " + ex.Message);
        }
    }

    private async Task HandleAsync(JsonElement root)
    {
        if (!root.TryGetProperty("type", out var t) || t.GetString() != "submit") return;
        string rawText = root.TryGetProperty("raw_text", out var r) ? r.GetString() ?? string.Empty : string.Empty;

        BrktFormRecord? saved = null;
        bool duplicate = false;
        string err = string.Empty;
        bool ok = await Task.Run(() => BrktFormRepository.SaveSubmission(rawText, out saved, out duplicate, out err));
        string savedKind = BrktFormRepository.SavedKind;

        string msg = !ok ? err
            : duplicate ? $"Already submitted ({saved?.Rujukan} v{saved?.Versi})."
            : $"Saved ({saved?.Rujukan} v{saved?.Versi}).";
        await ReplyAsync(ok, msg);

        if (ok && saved != null && string.Equals(savedKind, "form", StringComparison.OrdinalIgnoreCase))
        {
            var ans = MessageBox.Show(this,
                $"BRKT form saved ({saved.Rujukan} v{saved.Versi}). Fill the active worksheet now?",
                Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (ans == DialogResult.Yes) BrktAutoFiller.FillRecordWithPrompt(saved);
        }
    }

    private async Task ReplyAsync(bool ok, string msg)
    {
        if (_web.CoreWebView2 == null) return;
        await _web.CoreWebView2.ExecuteScriptAsync(
            $"window.__sksbBrktSubmitDone && window.__sksbBrktSubmitDone({(ok ? "true" : "false")}, {JsonSerializer.Serialize(msg)})");
    }
}
