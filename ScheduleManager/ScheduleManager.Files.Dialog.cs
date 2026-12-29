namespace SKSB_App.ScheduleManager;

using System.Diagnostics;
using SKSB_App.Core.Localization;
using System.Globalization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.Types;

/// <summary>Modal viewer for one attendance entry's proof photo + Telegram AI verification details, with manual upload / approval.</summary>
internal sealed class AttendanceProofDialog : Form
{
    private AttendanceEntry _entry;
    private readonly Action<string> _onProofUploaded;
    private readonly Action<ReviewStatus, string?> _onApprovalToggled;

    private readonly Button _prevPhoto = new() { Text = Loc.T("schedule.files.btnPrev"), AutoSize = true };
    private readonly Button _nextPhoto = new() { Text = Loc.T("schedule.files.btnNext"), AutoSize = true };
    private readonly Label _photoCounter = new() { AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(8, 8, 8, 0) };
    private readonly Label _photoCaption = new() { AutoSize = true, ForeColor = Color.DimGray, Anchor = AnchorStyles.Left, Margin = new Padding(8, 8, 8, 0) };
    private readonly FlowLayoutPanel _photoBar = new() { Dock = DockStyle.Fill, AutoSize = true, FlowDirection = FlowDirection.LeftToRight, Visible = false };
    private List<AttendanceProofPhoto> _photos = new();
    private int _photoIndex;

    private readonly PictureBox _picture = new() { Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.FromArgb(0x1E, 0x1E, 0x1E) };
    private readonly Label _status = new()
    {
        Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, ForeColor = Color.Gainsboro,
        BackColor = Color.FromArgb(0x1E, 0x1E, 0x1E)
    };
    private readonly Button _openExternal = new() { Text = Loc.T("schedule.files.btnOpenExternal"), AutoSize = true, Enabled = false };
    private readonly Button _saveCopy = new() { Text = Loc.T("schedule.files.btnSaveCopy"), AutoSize = true, Enabled = false };
    private readonly Button _upload = new() { Text = Loc.T("schedule.files.btnUpload"), AutoSize = true };
    private readonly Button _toggleApproval = new() { AutoSize = true };
    private readonly Button _reject = new() { Text = Loc.T("schedule.files.btnReject"), AutoSize = true };
    private readonly Button _close = new() { Text = Loc.T("schedule.files.btnClose"), AutoSize = true, DialogResult = DialogResult.Cancel };
    private readonly Label _approvalBadge = new() { AutoSize = true, Padding = new Padding(8, 2, 8, 2) };
    private readonly Label _proofKeyValue = new() { AutoSize = true };
    private readonly TableLayoutPanel _details = new()
    {
        Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Padding = new Padding(8)
    };

    private string _relativePath = string.Empty;
    private int _loadVersion;

    public AttendanceProofDialog(AttendanceEntry entry, Action<string> onProofUploaded, Action<ReviewStatus, string?> onApprovalToggled)
    {
        _entry = entry;
        _onProofUploaded = onProofUploaded;
        _onApprovalToggled = onApprovalToggled;

        AutoScaleMode = AutoScaleMode.Dpi;
        Text = Loc.T("schedule.files.title");
        StartPosition = FormStartPosition.CenterParent;
        MinimumSize = new Size(780, 540);
        Size = new Size(960, 640);
        ShowInTaskbar = false;
        CancelButton = _close;

        BuildLayout();
        RefreshDetails();
        Shown += async (_, _) => await LoadPreviewAsync().ConfigureAwait(true);
    }

    // =========================================================================
    // LAYOUT
    // =========================================================================
    private void BuildLayout()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2 };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // Left pane: preview + buttons
        var left = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 3, ColumnCount = 1, Padding = new Padding(8) };
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _photoBar.Controls.AddRange(new Control[] { _prevPhoto, _photoCounter, _nextPhoto, _photoCaption });
        left.Controls.Add(_photoBar, 0, 2);
        _prevPhoto.Click += async (_, _) => await SwitchPhotoAsync(-1).ConfigureAwait(true);
        _nextPhoto.Click += async (_, _) => await SwitchPhotoAsync(1).ConfigureAwait(true);
        var previewHost = new Panel { Dock = DockStyle.Fill, BackColor = _picture.BackColor };
        previewHost.Controls.Add(_status);   // overlay on top of the picture
        previewHost.Controls.Add(_picture);
        _status.BringToFront();
        left.Controls.Add(previewHost, 0, 0);
        var leftButtons = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, FlowDirection = FlowDirection.LeftToRight };
        leftButtons.Controls.AddRange(new Control[] { _openExternal, _saveCopy });
        left.Controls.Add(leftButtons, 0, 1);

        // Right pane: scrollable details
        var right = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
        _details.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
        _details.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        right.Controls.Add(_details);

        // Bottom action bar
        var bar = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(8)
        };
        bar.Controls.AddRange(new Control[] { _close, _reject, _toggleApproval, _upload });

        root.Controls.Add(left, 0, 0);
        root.Controls.Add(right, 1, 0);
        root.Controls.Add(bar, 0, 1);
        root.SetColumnSpan(bar, 2);
        Controls.Add(root);

        bool locked = AuthContext.IsCurrentWorkbookReadOnly;
        _upload.Enabled = CanUpload;
        _toggleApproval.Enabled = !locked;
        _reject.Enabled = !locked;

        _upload.Click += async (_, _) => await UploadAsync().ConfigureAwait(true);
        _toggleApproval.Click += (_, _) =>
        {
            // Approved -> back to Pending Review; Pending Review / Rejected -> Approved.
            bool approve = _entry.ReviewStatus != ReviewStatus.Approved;
            string? reason = null;
            var gpsEval = ScheduleFilesCoordinator.TryGetMetadata(_entry)?.Eval;
            if (approve && gpsEval?.HasGpsException() == true)
            {
                reason = PromptOverrideReason(gpsEval);
                if (reason == null) return;   // cancelled
                _entry = _entry with { OverrideReason = reason };
            }
            ApplyReview(approve ? ReviewStatus.Approved : ReviewStatus.Pending_Review, reason);
        };
        _reject.Click += (_, _) =>
        {
            string? reason = PromptRejectReason();
            if (reason == null) return;   // cancelled
            ApplyReview(ReviewStatus.Rejected, reason);
        };
        _openExternal.Click += async (_, _) => await OpenExternalAsync().ConfigureAwait(true);
        _saveCopy.Click += async (_, _) => await SaveCopyAsync().ConfigureAwait(true);
    }

    private void ApplyReview(ReviewStatus status, string? reason)
    {
        _entry = _entry with
        {
            ReviewStatus = status,
            ReviewReason = reason ?? string.Empty,
            ReviewedBy = AuthContext.ResolvedUsername,
            ReviewedAt = DateTime.Now,
            OverrideReason = status == ReviewStatus.Rejected && reason != null ? reason : _entry.OverrideReason
        };
        try { _onApprovalToggled(status, reason); }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Approval callback failed: {ex.Message}"); }
        RefreshDetails();
    }

    private string? PromptRejectReason()
    {
        using var dlg = new Form
        {
            AutoScaleMode = AutoScaleMode.Dpi, Text = Loc.T("schedule.files.rejectTitle"), StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false,
            ClientSize = new Size(440, 190)
        };
        var lbl = new Label { Text = Loc.T("schedule.files.rejectPrompt"), Left = 12, Top = 12, Width = 416, Height = 36 };
        var txt = new TextBox { Left = 12, Top = 52, Width = 416, Height = 80, Multiline = true, ScrollBars = ScrollBars.Vertical };
        var ok = new Button { Text = Loc.T("schedule.files.btnReject2"), Left = 256, Top = 148, Width = 84, DialogResult = DialogResult.OK };
        var cancel = new Button { Text = Loc.T("schedule.files.btnCancel"), Left = 346, Top = 148, Width = 82, DialogResult = DialogResult.Cancel };
        dlg.Controls.AddRange(new Control[] { lbl, txt, ok, cancel });
        dlg.AcceptButton = null;
        dlg.CancelButton = cancel;
        return dlg.ShowDialog(this) == DialogResult.OK ? txt.Text.Trim() : null;
    }

    // =========================================================================
    // DETAILS
    // =========================================================================
    private void RefreshDetails()
    {
        SuspendLayout();
        _details.Controls.Clear();
        _details.RowStyles.Clear();
        _details.RowCount = 0;

        AddHeading("Attendance Entry");
        AddRow("Staff", $"{_entry.StaffID:0000} — {_entry.StaffName}");
        AddRow("Date & Time", $"{_entry.Date:dd/MM/yyyy} {_entry.Time:HH:mm:ss}");
        AddRow("Entry Type", _entry.EntryType.ToString());
        AddRow("Source", $"{SourceIcon(_entry.Source)} {_entry.Source}");
        AddRow("Project ID", string.IsNullOrWhiteSpace(_entry.ProjectID) ? "—" : _entry.ProjectID);

        bool auto = ReviewPolicy.IsAutoApprovedSource(_entry.Source);
        (_approvalBadge.Text, _approvalBadge.BackColor, _approvalBadge.ForeColor) = _entry.ReviewStatus switch
        {
            ReviewStatus.Approved => (auto ? "Approved (Auto)" : "Approved", Color.FromArgb(0xD1, 0xFA, 0xE5), Color.FromArgb(0x06, 0x5F, 0x46)),
            ReviewStatus.Rejected => ("Rejected", Color.FromArgb(0xFE, 0xE2, 0xE2), Color.FromArgb(0x99, 0x1B, 0x1B)),
            _ => ("Pending Review", Color.FromArgb(0xFE, 0xF3, 0xC7), Color.FromArgb(0x92, 0x40, 0x0E))
        };
        AddRow("Review", _approvalBadge);
        if (!string.IsNullOrWhiteSpace(_entry.ReviewReason)) AddRow("Review Reason", _entry.ReviewReason);
        if (!string.IsNullOrWhiteSpace(_entry.ReviewedBy))
            AddRow("Reviewed By", _entry.ReviewedAt is DateTime ra ? $"{_entry.ReviewedBy} ({ra:dd/MM/yyyy HH:mm})" : _entry.ReviewedBy);
        AddRow("Override / Summary", string.IsNullOrWhiteSpace(_entry.OverrideReason) ? "—" : _entry.OverrideReason);

        ResolvePhotos();
        _proofKeyValue.Text = string.IsNullOrWhiteSpace(_entry.WhatsAppPicture) ? "—" : _entry.WhatsAppPicture;
        _proofKeyValue.MaximumSize = new Size(300, 0);
        AddRow("Proof Key", _proofKeyValue);

        _toggleApproval.Text = _entry.ReviewStatus == ReviewStatus.Approved ? "↺ Back to Pending Review" : "✓ Approve Entry";
        bool lockedNow = AuthContext.IsCurrentWorkbookReadOnly;
        _toggleApproval.Enabled = !lockedNow && !auto;
        _reject.Enabled = !lockedNow && !auto;
        _toggleApproval.Visible = !auto;
        _reject.Visible = !auto;

        AddHeading("AI & Verification Details");
        var eval = ScheduleFilesCoordinator.TryGetMetadata(_entry)?.Eval;
        if (eval == null)
        {
            AddNote("No Telegram AI verification metadata on this entry (manual / legacy proof).");
        }
        else
        {
            AddRow("Face Match", eval.FaceMatchScore?.ToString("0.00", CultureInfo.InvariantCulture) ?? "N/A");
            AddRow("Quality", eval.QualityOk == null ? "N/A" : eval.QualityOk.Value ? "OK" : "Low Quality");
            AddRow("Spoof Check", eval.SpoofPassed == null ? "N/A" : eval.SpoofPassed.Value ? "Passed" : "Failed");
            string scene = string.IsNullOrWhiteSpace(eval.SceneLabel) ? "unclear" : eval.SceneLabel!;
            AddRow("Scene", string.IsNullOrWhiteSpace(eval.SceneReason) ? scene : $"{scene} — {eval.SceneReason}");

            var flags = eval.SoftFlags ?? new List<string>();
            var issues = eval.DetectedIssues ?? new List<string>();
            bool insufficient = eval.EnoughData == false && issues.Count > 0;
            bool warn = flags.Count > 0 || eval.QualityOk == false || eval.SpoofPassed == false || insufficient;
            if (warn)
            {
                var parts = new List<string>(flags);
                if (eval.QualityOk == false) parts.Add("low_quality");
                if (eval.SpoofPassed == false) parts.Add("spoof_check_failed");
                if (insufficient)
                {
                    parts.Add("insufficient_data");
                    parts.AddRange(issues.Where(i => !string.IsNullOrWhiteSpace(i)));
                }
                bool severe = eval.SpoofPassed == false;
                AddFullWidth(new Label
                {
                    AutoSize = true, Padding = new Padding(8), Text = "⚠ " + string.Join(", ", parts.Distinct()),
                    BackColor = severe ? Color.FromArgb(0xFE, 0xE2, 0xE2) : Color.FromArgb(0xFE, 0xF3, 0xC7),
                    ForeColor = severe ? Color.FromArgb(0x99, 0x1B, 0x1B) : Color.FromArgb(0x92, 0x40, 0x0E)
                });
            }

            string gps = (eval.GpsStatus ?? string.Empty).Trim();
            Color gBack, gFore;
            if (gps.Length > 0 && (gps.Equals("ok", StringComparison.OrdinalIgnoreCase) || gps.Equals("inside_geofence", StringComparison.OrdinalIgnoreCase) || gps.Equals("passed", StringComparison.OrdinalIgnoreCase) || gps.Equals("GPS: Verified", StringComparison.OrdinalIgnoreCase)))
            { gBack = Color.FromArgb(0xD1, 0xFA, 0xE5); gFore = Color.FromArgb(0x06, 0x5F, 0x46); }
            else if (gps.Equals("outside_geofence", StringComparison.OrdinalIgnoreCase) || gps.Equals("mismatch", StringComparison.OrdinalIgnoreCase) || gps.Contains("outside", StringComparison.OrdinalIgnoreCase))
            { gBack = Color.FromArgb(0xFE, 0xE2, 0xE2); gFore = Color.FromArgb(0x99, 0x1B, 0x1B); }
            else
            { gBack = Color.FromArgb(0xFE, 0xF3, 0xC7); gFore = Color.FromArgb(0x92, 0x40, 0x0E); }
            AddRow("GPS Status", new Label
            {
                AutoSize = true, Padding = new Padding(6, 2, 6, 2), BackColor = gBack, ForeColor = gFore,
                Text = gps.Length == 0 ? "N/A" : gps
            });
            if (!string.IsNullOrWhiteSpace(eval.NearestSiteName) && eval.DistanceMeters is double dist)
            {
                string limit = eval.AllowedRadiusMeters is int r ? $" (limit {r} m)" : string.Empty;
                AddRow("Distance", string.Create(CultureInfo.InvariantCulture, $"{dist:0} m from {eval.NearestSiteName}{limit}"));
            }
            if (eval.GpsAccuracyMeters is double acc)
                AddRow("GPS Accuracy", string.Create(CultureInfo.InvariantCulture, $"±{acc:0} m"));
            if (!string.IsNullOrWhiteSpace(eval.ProjectAddress)) AddRow("Project Address", eval.ProjectAddress!);
            if (!string.IsNullOrWhiteSpace(eval.ExceptionReason)) AddRow("Worker Reason", eval.ExceptionReason!);
            if (eval.GpsLat is double lat && eval.GpsLng is double lng)
            {
                string url = string.Create(CultureInfo.InvariantCulture, $"https://www.google.com/maps?q={lat},{lng}");
                var link = new LinkLabel
                {
                    AutoSize = true,
                    Text = string.Create(CultureInfo.InvariantCulture, $"Open GPS Pin in Google Maps ({lat:F5}, {lng:F5})")
                };
                link.LinkClicked += (_, _) =>
                {
                    try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
                    catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Open maps failed: {ex.Message}"); }
                };
                AddFullWidth(link);
            }
        }
        ResumeLayout(true);
    }

    private static string SourceIcon(AttendanceSource source)
    {
        string s = source.ToString();
        if (s.Contains("Telegram", StringComparison.OrdinalIgnoreCase)) return "✈";
        if (s.Contains("WhatsApp", StringComparison.OrdinalIgnoreCase)) return "💬";
        if (s.Contains("Thumb", StringComparison.OrdinalIgnoreCase)) return "🖐";
        if (s.Contains("Manual", StringComparison.OrdinalIgnoreCase)) return "✎";
        if (s.Contains("Admin", StringComparison.OrdinalIgnoreCase)) return "🛡";
        return "•";
    }

    private void AddHeading(string text) => AddFullWidth(new Label
    {
        Text = text, AutoSize = true, Font = new Font(Font, FontStyle.Bold), Margin = new Padding(3, 10, 3, 4)
    });

    private void AddNote(string text) => AddFullWidth(new Label { Text = text, AutoSize = true, ForeColor = Color.DimGray, MaximumSize = new Size(360, 0) });

    private void AddRow(string label, string value) =>
        AddRow(label, new Label { Text = value, AutoSize = true, MaximumSize = new Size(300, 0) });

    private void AddRow(string label, Control value)
    {
        int r = _details.RowCount++;
        _details.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _details.Controls.Add(new Label { Text = label, AutoSize = true, ForeColor = Color.DimGray, Margin = new Padding(3, 3, 3, 3) }, 0, r);
        value.Margin = new Padding(3);
        _details.Controls.Add(value, 1, r);
    }

    private void AddFullWidth(Control c)
    {
        int r = _details.RowCount++;
        _details.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _details.Controls.Add(c, 0, r);
        _details.SetColumnSpan(c, 2);
    }

    // =========================================================================
    // PREVIEW / DOWNLOAD
    // =========================================================================
    private void ResolvePhotos()
    {
        var meta = ScheduleFilesCoordinator.TryGetMetadata(_entry);
        var all = meta != null
            ? meta.GetAllPhotos(_entry.WhatsAppPicture)
            : new AttendanceProofMetadata { PhotoKey = _entry.WhatsAppPicture }.GetAllPhotos(null);

        var list = new List<AttendanceProofPhoto>();
        foreach (var p in all)
        {
            string rel = ScheduleFilesCoordinator.NormalizeProofRelativePath(p.PhotoKey);
            if (rel.Length == 0) continue;
            list.Add(new AttendanceProofPhoto { PhotoKey = rel, Caption = p.Caption, QualityOk = p.QualityOk, Reason = p.Reason });
        }

        string previous = _relativePath;
        _photos = list;
        int idx = string.IsNullOrEmpty(previous) ? 0 : _photos.FindIndex(p => string.Equals(p.PhotoKey, previous, StringComparison.OrdinalIgnoreCase));
        _photoIndex = idx >= 0 ? idx : 0;
        ApplyPhotoSelection();
    }

    private void ApplyPhotoSelection()
    {
        var cur = _photos.Count > 0 ? _photos[_photoIndex] : null;
        _relativePath = cur?.PhotoKey ?? string.Empty;

        string note = string.Join(" — ", new[] { cur?.Caption, cur?.Reason }.Where(s => !string.IsNullOrWhiteSpace(s)));
        _photoCaption.Text = note;
        _photoCounter.Text = Loc.T("schedule.files.photoCounter", _photoIndex + 1, _photos.Count);
        _prevPhoto.Enabled = _photoIndex > 0;
        _nextPhoto.Enabled = _photoIndex < _photos.Count - 1;
        _photoBar.Visible = _photos.Count > 1 || note.Length > 0;
    }

    private async Task SwitchPhotoAsync(int delta)
    {
        int next = _photoIndex + delta;
        if (next < 0 || next >= _photos.Count) return;
        _photoIndex = next;
        ApplyPhotoSelection();
        await LoadPreviewAsync().ConfigureAwait(true);
    }

    /// <summary>Compact modal prompt requiring a non-empty override reason; returns null when cancelled.</summary>
    private string? PromptOverrideReason(AttendanceProofEval eval)
    {
        string initial = _entry.OverrideReason;
        if (string.IsNullOrWhiteSpace(initial))
        {
            var parts = new List<string>();
            if (!string.IsNullOrWhiteSpace(eval.GpsStatus)) parts.Add(Loc.T("schedule.files.overrideGps", eval.GpsStatus));
            if (eval.DistanceMeters is double d && !string.IsNullOrWhiteSpace(eval.NearestSiteName))
                parts.Add(Loc.T("schedule.files.overrideDistance", d.ToString("0", CultureInfo.InvariantCulture), eval.NearestSiteName));
            if (!string.IsNullOrWhiteSpace(eval.ExceptionReason)) parts.Add(Loc.T("schedule.files.overrideWorker", eval.ExceptionReason));
            initial = string.Join("; ", parts);
        }

        using var dlg = new Form
        {
            AutoScaleMode = AutoScaleMode.Dpi, Text = Loc.T("schedule.files.overrideTitle"), StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false, ShowInTaskbar = false,
            ClientSize = new Size(440, 190)
        };
        var lbl = new Label { Text = Loc.T("schedule.files.overridePrompt"), Left = 12, Top = 12, Width = 416, Height = 36 };
        var txt = new TextBox { Left = 12, Top = 52, Width = 416, Height = 80, Multiline = true, ScrollBars = ScrollBars.Vertical, Text = initial };
        var ok = new Button { Text = Loc.T("schedule.files.btnApprove"), Left = 256, Top = 148, Width = 84 };
        var cancel = new Button { Text = Loc.T("schedule.files.btnCancel"), Left = 346, Top = 148, Width = 82, DialogResult = DialogResult.Cancel };
        ok.Click += (_, _) =>
        {
            if (string.IsNullOrWhiteSpace(txt.Text))
            {
                MessageBox.Show(dlg, Loc.T("schedule.files.overrideRequired"), Loc.T("schedule.files.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            dlg.DialogResult = DialogResult.OK;
        };
        dlg.Controls.AddRange(new Control[] { lbl, txt, ok, cancel });
        dlg.AcceptButton = null;
        dlg.CancelButton = cancel;
        return dlg.ShowDialog(this) == DialogResult.OK ? txt.Text.Trim() : null;
    }

    private void SetStatus(string? text)
    {
        _status.Text = text ?? string.Empty;
        _status.Visible = !string.IsNullOrEmpty(text);
    }

    private void SetImage(Image? img)
    {
        var old = _picture.Image;
        _picture.Image = img;
        old?.Dispose();
    }

    private async Task LoadPreviewAsync()
    {
        int version = ++_loadVersion;
        SetImage(null);
        bool has = _relativePath.Length > 0;
        _openExternal.Enabled = _saveCopy.Enabled = has && !ServerEnvironment.IsOffline;

        if (!has) { SetStatus("No proof photo attached to this entry."); return; }
        if (_relativePath.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
        {
            SetStatus("PDF attachment — click Open External to view");
            return;
        }
        if (ServerEnvironment.IsOffline) { SetStatus("Offline — proof photo unavailable."); return; }

        SetStatus("Loading proof photo...");
        try
        {
            string path = _relativePath;
            byte[] bytes = await Task.Run(() => FileTreeClient.DownloadBytesAsync(path)).ConfigureAwait(true);
            if (version != _loadVersion || IsDisposed) return;
            using var ms = new MemoryStream(bytes);
            using var tmp = Image.FromStream(ms);
            SetImage(new Bitmap(tmp));   // detached copy: the stream can be disposed
            SetStatus(null);
        }
        catch (Exception ex)
        {
            if (version != _loadVersion || IsDisposed) return;
            AppLogger.Warn($"[ScheduleFiles] Proof preview failed for '{_relativePath}': {ex.Message}");
            SetStatus("Could not load the proof (not an image, missing or no access).");
        }
    }

    private async Task OpenExternalAsync()
    {
        if (_relativePath.Length == 0) return;
        try
        {
            string path = _relativePath;
            string local = await Task.Run(() => FileTreeClient.DownloadToTempReadOnlyAsync(path)).ConfigureAwait(true);
            FileShellHelper.OpenWithShell(local);
        }
        catch (Exception ex) { ShowError(Loc.T("schedule.files.errOpen"), ex); }
    }

    private async Task SaveCopyAsync()
    {
        if (_relativePath.Length == 0) return;
        using var dlg = new SaveFileDialog { FileName = Path.GetFileName(_relativePath), Title = Loc.T("schedule.files.saveCopyTitle") };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            string rel = _relativePath, dest = dlg.FileName;
            await Task.Run(() => FileTreeClient.DownloadToPathAsync(rel, dest)).ConfigureAwait(true);
        }
        catch (Exception ex) { ShowError(Loc.T("schedule.files.errSave"), ex); }
    }

    private async Task UploadAsync()
    {
        string file;
        using (var dlg = new OpenFileDialog { Title = Loc.T("schedule.files.pickTitle"), Filter = ScheduleFilesCoordinator.ProofFileFilter, CheckFileExists = true })
        {
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            file = dlg.FileName;
        }

        _upload.Enabled = false;
        SetStatus("Uploading...");
        try
        {
            DateOnly date = _entry.Date;
            long staff = _entry.StaffID;
            string key = await Task.Run(() => ScheduleFilesCoordinator.UploadManualProofAsync(date, staff, file)).ConfigureAwait(true);
            _entry = _entry with { WhatsAppPicture = key };
            try { _onProofUploaded(key); }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Upload callback failed: {ex.Message}"); }
            RefreshDetails();
            await LoadPreviewAsync().ConfigureAwait(true);
        }
        catch (Exception ex)
        {
            ShowError(Loc.T("schedule.files.errUpload"), ex);
            await LoadPreviewAsync().ConfigureAwait(true);
        }
        finally
        {
            _upload.Enabled = CanUpload;
        }
    }

    /// <summary>No-replace rule: upload is only offered while the row has no proof photo yet.</summary>
    private bool CanUpload => !AuthContext.IsCurrentWorkbookReadOnly && !ServerEnvironment.IsOffline && !ScheduleFilesCoordinator.HasProof(_entry);

    private void ShowError(string title, Exception ex)
    {
        AppLogger.Warn($"[ScheduleFiles] {title}: {ex.Message}");
        MessageBox.Show(this, Loc.T("schedule.files.errBody", title, ex.Message), Loc.T("schedule.files.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) SetImage(null);
        base.Dispose(disposing);
    }
}
