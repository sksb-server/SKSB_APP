namespace SKSB_App.Core.Integration.Database;

using SKSB_App.Core.Localization;
using System.Drawing;
using System.Text.Json;
using System.Windows.Forms;

/// <summary>Compact "Update Available" prompt with on-demand (lazy) remote release notes.</summary>
public sealed class UpdateAvailableDialog : Form
{
    private const int CompactHeight = 234;
    private const int NotesExtra = 190;
    private const int AnimStep = 28;

    private readonly string _installedVersion;
    private readonly string _latestVersion;
    private readonly LinkLabel _toggle;
    private readonly TextBox _notesBox;
    private readonly CheckBox _chkAutoUpdate;
    private readonly System.Windows.Forms.Timer _anim;
    private bool _expanded;
    private bool _fetched;
    private bool _fetching;
    private int _targetHeight;
    private string? _cachedNotes;

    public UpdateAvailableDialog(string installedVersion, string latestVersion, bool isRequired, bool ownerVisible = true)
    {
        _installedVersion = installedVersion;
        _latestVersion = latestVersion;

        SuspendLayout();
        Font = new Font("Segoe UI", 9.5f);
        BackColor = Color.White;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = !ownerVisible;
        TopMost = !ownerVisible;
        StartPosition = ownerVisible ? FormStartPosition.CenterParent : FormStartPosition.CenterScreen;
        Text = Loc.T(isRequired ? "portal.update.dlgTitleRequired" : "portal.update.dlgTitle");
        ClientSize = new Size(430, CompactHeight);

        var heading = new Label
        {
            Text = Loc.T(isRequired ? "portal.update.requiredHeading" : "portal.update.heading", latestVersion),
            Font = new Font("Segoe UI Semibold", 12.5f),
            ForeColor = Color.FromArgb(30, 41, 59),
            Location = new Point(20, 14),
            Size = new Size(390, 30),
            AutoEllipsis = true
        };
        var body = new Label
        {
            Text = Loc.T(isRequired ? "portal.update.requiredBody" : "portal.update.body", installedVersion, latestVersion),
            Font = new Font("Segoe UI", 9f),
            ForeColor = Color.FromArgb(71, 85, 105),
            Location = new Point(20, 48),
            Size = new Size(390, 60)
        };

        _toggle = new LinkLabel
        {
            Text = Loc.T("portal.update.whatsNewShow"),
            Location = new Point(20, 112),
            AutoSize = true,
            MinimumSize = new Size(0, 24),
            LinkColor = Color.FromArgb(37, 99, 235),
            ActiveLinkColor = Color.FromArgb(29, 78, 216),
            LinkBehavior = LinkBehavior.HoverUnderline
        };
        _toggle.LinkClicked += (_, _) => ToggleDetails();

        _notesBox = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            WordWrap = true,
            ScrollBars = ScrollBars.Vertical,
            BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.FromArgb(248, 250, 252),
            Location = new Point(20, 140),
            Size = new Size(390, NotesExtra - 6),
            Visible = false,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
        };

        // Sits just above the buttons; bottom-anchored so it follows them when the notes expand.
        _chkAutoUpdate = new CheckBox
        {
            Text = Loc.T("portal.update.autoUpdateSilently"),
            Checked = ClientVersionGuard.IsAutoUpdateSilentlyEnabled(),
            AutoSize = false,
            Size = new Size(390, 24),
            Location = new Point(20, CompactHeight - 36 - 14 - 32),
            ForeColor = Color.FromArgb(51, 65, 85),
            Anchor = AnchorStyles.Bottom | AnchorStyles.Left
        };
        _chkAutoUpdate.CheckedChanged += (_, _) => ClientVersionGuard.SetAutoUpdateSilentlyEnabled(_chkAutoUpdate.Checked);

        var btnUpdate = new Button
        {
            Text = Loc.T("portal.update.updateNow"),
            DialogResult = DialogResult.OK,
            Size = new Size(120, 36),
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(37, 99, 235),
            ForeColor = Color.White,
            UseVisualStyleBackColor = false,
            UseCompatibleTextRendering = false,
            TextAlign = ContentAlignment.MiddleCenter,
            Padding = new Padding(10, 0, 10, 0),
            AutoSize = false,
            Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        };
        btnUpdate.FlatAppearance.BorderSize = 0;
        var btnLater = new Button
        {
            Text = Loc.T("portal.update.later"),
            DialogResult = DialogResult.Cancel,
            Size = new Size(100, 36),
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(241, 245, 249),
            ForeColor = Color.FromArgb(51, 65, 85),
            UseVisualStyleBackColor = false,
            UseCompatibleTextRendering = false,
            TextAlign = ContentAlignment.MiddleCenter,
            Padding = new Padding(10, 0, 10, 0),
            AutoSize = false,
            Anchor = AnchorStyles.Bottom | AnchorStyles.Right
        };
        btnLater.FlatAppearance.BorderSize = 1;
        btnLater.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);

        int y = CompactHeight - 36 - 14;
        btnUpdate.Location = new Point(430 - 20 - btnUpdate.Width, y);
        btnLater.Location = new Point(btnUpdate.Left - 10 - btnLater.Width, y);

        Controls.AddRange(new Control[] { heading, body, _toggle, _notesBox, _chkAutoUpdate, btnUpdate, btnLater });
        AcceptButton = btnUpdate;
        CancelButton = btnLater;

        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        ResumeLayout(false);
        PerformLayout();
        _targetHeight = ClientSize.Height;

        _anim = new System.Windows.Forms.Timer { Interval = 15 };
        _anim.Tick += (_, _) => AnimateHeight();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _anim.Dispose();
        base.Dispose(disposing);
    }

    private void ToggleDetails()
    {
        _expanded = !_expanded;
        _toggle.Text = Loc.T(_expanded ? "portal.update.whatsNewHide" : "portal.update.whatsNewShow");
        _targetHeight = LogicalToDeviceUnits(CompactHeight + (_expanded ? NotesExtra : 0));
        if (_expanded) _notesBox.Visible = true;
        _anim.Start();

        // Lazy: only hit the server the first time the user opens the details.
        if (_expanded && !_fetched && !_fetching) _ = LoadNotesAsync();
    }

    private void AnimateHeight()
    {
        int cur = ClientSize.Height;
        int step = LogicalToDeviceUnits(AnimStep);
        int next = cur < _targetHeight ? Math.Min(cur + step, _targetHeight) : Math.Max(cur - step, _targetHeight);
        ClientSize = new Size(ClientSize.Width, next);
        if (next != _targetHeight) return;
        _anim.Stop();
        if (!_expanded) _notesBox.Visible = false;
    }

    private async Task LoadNotesAsync()
    {
        _fetching = true;
        _notesBox.Text = Loc.T("portal.update.loadingNotes");
        string installed = _installedVersion, latest = _latestVersion;
        string? notes = null;
        try
        {
            notes = await Task.Run(() =>
            {
                string? json = ClientVersionGuard.FetchRemoteReleaseNotesJson();
                return string.IsNullOrWhiteSpace(json) ? null : ReleaseNotesFormatter.FormatDiff(json, latest, installed);
            });
        }
        catch { /* fall through to "no notes" */ }

        _cachedNotes = string.IsNullOrWhiteSpace(notes) ? Loc.T("portal.update.noNotes") : notes;
        _fetching = false;
        _fetched = true;
        if (IsDisposed || !IsHandleCreated) return;
        _notesBox.Text = _cachedNotes;
        _notesBox.SelectionStart = 0;
        _notesBox.SelectionLength = 0;
    }
}

/// <summary>Parses <c>release_notes.json</c> and formats bullet notes for a version range.</summary>
internal static class ReleaseNotesFormatter
{
    private sealed record Entry(string Version, string Date, List<string> Notes);

    /// <summary>
    /// Notes for versions greater than <paramref name="installedVersion"/> and up to <paramref name="latestVersion"/>.
    /// Falls back to the latest matching/highest entry when versions do not parse or nothing matches.
    /// </summary>
    public static string? FormatDiff(string json, string latestVersion, string? installedVersion)
    {
        try
        {
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return null;

            var entries = new List<Entry>();
            if (root.TryGetProperty("releases", out var rel))
            {
                if (rel.ValueKind == JsonValueKind.Array)
                {
                    foreach (var el in rel.EnumerateArray()) AddEntry(entries, el);
                }
                else if (rel.ValueKind == JsonValueKind.Object) AddEntry(entries, rel);
            }
            else AddEntry(entries, root);

            entries = entries.Where(e => e.Notes.Count > 0).ToList();
            if (entries.Count == 0) return null;

            string latestStr = Clean(latestVersion);
            string instStr = Clean(installedVersion);
            var selected = new List<Entry>();

            if (Version.TryParse(latestStr, out var latest) && Version.TryParse(instStr, out var installed))
            {
                selected = entries
                    .Where(e => Version.TryParse(e.Version, out var ev) && ev > installed && ev <= latest)
                    .OrderByDescending(e => Version.Parse(e.Version))
                    .ToList();
            }
            if (selected.Count == 0)
            {
                var match = entries.FirstOrDefault(e => string.Equals(e.Version, latestStr, StringComparison.OrdinalIgnoreCase))
                            ?? entries.OrderByDescending(e => Version.TryParse(e.Version, out var v) ? v : new Version(0, 0)).First();
                selected.Add(match);
            }

            if (selected.Count == 1)
                return string.Join(Environment.NewLine, selected[0].Notes.Select(s => "• " + s));

            var blocks = selected.Select(e =>
            {
                string header = e.Date.Length > 0 ? $"v{e.Version} ({e.Date})" : $"v{e.Version}";
                return header + Environment.NewLine + string.Join(Environment.NewLine, e.Notes.Select(s => "• " + s));
            });
            return string.Join(Environment.NewLine + Environment.NewLine, blocks);
        }
        catch { return null; }
    }

    private static string Clean(string? v) => (v ?? "").Trim().TrimStart('v', 'V');

    private static void AddEntry(List<Entry> list, JsonElement el)
    {
        if (el.ValueKind != JsonValueKind.Object) return;
        string version = el.TryGetProperty("version", out var v) && v.ValueKind == JsonValueKind.String ? Clean(v.GetString()) : "";
        string date = el.TryGetProperty("date", out var d) && d.ValueKind == JsonValueKind.String ? (d.GetString() ?? "").Trim() : "";
        var notes = new List<string>();
        if (el.TryGetProperty("notes", out var n))
        {
            if (n.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in n.EnumerateArray())
                {
                    if (item.ValueKind != JsonValueKind.String) continue;
                    string? s = item.GetString();
                    if (!string.IsNullOrWhiteSpace(s)) notes.Add(s.Trim());
                }
            }
            else if (n.ValueKind == JsonValueKind.String)
            {
                string s = (n.GetString() ?? "").Trim();
                if (s.Length > 0) notes.Add(s);
            }
        }
        if (version.Length > 0) list.Add(new Entry(version, date, notes));
    }
}
