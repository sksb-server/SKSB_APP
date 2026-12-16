namespace SKSB_App.Core.RuntimeUI.Auth;

#if DEBUG
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Files;

/// <summary>DEBUG-only Telegram enrollment for every <c>staff_master</c> worker (not limited to <c>app.users</c>).</summary>
public sealed class TelegramEnrollmentPanel : UserControl
{
    private static readonly Color Slate800 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color Slate200 = Color.FromArgb(226, 232, 240);
    private static readonly Color Slate50 = Color.FromArgb(248, 250, 252);
    private static readonly Color Indigo600 = Color.FromArgb(79, 70, 229);
    private static readonly Color Red600 = Color.FromArgb(220, 38, 38);
    private static readonly Color Emerald600 = Color.FromArgb(5, 150, 105);

    private DataGridView _grid = null!;
    private TextBox _txtSearch = null!, _txtLinkCode = null!, _txtTgId = null!, _txtDeepLink = null!;
    private CheckBox _chkActive = null!;
    private ComboBox _cboFilter = null!;
    private Label _lblStatus = null!, _lblHeader = null!, _lblTgStatus = null!, _lblTgHint = null!, _lblCodeExpiry = null!, _lblPhotoStatus = null!;
    private Button _btnRefresh = null!, _btnGenCode = null!, _btnCopyInvite = null!, _btnWhatsApp = null!, _btnCopyCode = null!, _btnCopyQr = null!;
    private Button _btnBindTg = null!, _btnUnlinkTg = null!, _btnBulkCopyGroup = null!, _btnNextWa = null!;
    private List<StaffTelegramDirectoryRow> _waQueue = new();
    private int _waIndex;
    private Button _btnPhotoRefresh = null!, _btnPhotoView = null!, _btnPhotoApprove = null!, _btnPhotoReject = null!;
    private PictureBox _picQr = null!, _picRef = null!;
    private CancellationTokenSource? _photoCts;

    private List<StaffTelegramDirectoryRow> _staff = new();
    private Dictionary<long, StaffTelegramLink> _links = new();
    private StaffTelegramDirectoryRow? _current;
    private bool _loading;

    public TelegramEnrollmentPanel()
    {
        Dock = DockStyle.Fill;
        BackColor = Slate50;
        Font = new Font("Segoe UI", 9f);
        BuildLayout();
        RenderCurrent();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            try { _photoCts?.Cancel(); } catch { }
            _photoCts?.Dispose();
            _photoCts = null;
            var img = _picRef?.Image;
            if (_picRef != null) _picRef.Image = null;
            img?.Dispose();
            var qr = _picQr?.Image;
            if (_picQr != null) _picQr.Image = null;
            qr?.Dispose();
        }
        base.Dispose(disposing);
    }

    // =========================================================================
    // LAYOUT
    // =========================================================================
    private void BuildLayout()
    {
        var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Vertical, BackColor = Slate200, SplitterWidth = 5 };
        split.Panel1.BackColor = Slate50;
        split.Panel2.BackColor = Slate50;

        // --- Left ---
        var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3 };
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = new Padding(0, 0, 0, 6) };
        _txtSearch = new TextBox { Width = 200, PlaceholderText = "Search name, ID, phone...", Margin = new Padding(0, 2, 8, 4) };
        _txtSearch.TextChanged += (s, e) => ApplyFilter();
        _chkActive = new CheckBox { Text = "Active only", AutoSize = true, Checked = true, Margin = new Padding(0, 5, 8, 4) };
        _chkActive.CheckedChanged += (s, e) => ApplyFilter();
        _cboFilter = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 120, Margin = new Padding(0, 2, 8, 4) };
        _cboFilter.Items.AddRange(new object[] { "All", "Not Linked", "Code Ready", "Linked", "Photo Pending" });
        _cboFilter.SelectedIndex = 0;
        _cboFilter.SelectedIndexChanged += (s, e) => ApplyFilter();
        _btnRefresh = MakeButton("Refresh", false);
        _btnRefresh.Click += (s, e) => RefreshData();
        _btnBulkCopyGroup = MakeButton("Generate All & Copy Group List", true);
        _btnBulkCopyGroup.Click += (s, e) => BulkCopyGroup();
        _btnNextWa = MakeButton("Next WhatsApp Invite", false);
        _btnNextWa.Click += (s, e) => NextWhatsAppInvite();
        bar.Controls.AddRange(new Control[] { _txtSearch, _chkActive, _cboFilter, _btnRefresh, _btnBulkCopyGroup, _btnNextWa });

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false, RowHeadersVisible = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells,
            BackgroundColor = Color.White, BorderStyle = BorderStyle.FixedSingle, EnableHeadersVisualStyles = false
        };
        _grid.ColumnHeadersDefaultCellStyle.BackColor = Slate800;
        _grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        _grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _grid.SelectionChanged += (s, e) =>
        {
            if (_loading || _grid.CurrentRow?.Tag is not StaffTelegramDirectoryRow r) return;
            SelectRow(r);
        };

        _lblStatus = new Label { AutoSize = true, ForeColor = Slate500, Margin = new Padding(0, 6, 0, 0) };
        left.Controls.Add(bar, 0, 0);
        left.Controls.Add(_grid, 0, 1);
        left.Controls.Add(_lblStatus, 0, 2);
        split.Panel1.Padding = new Padding(0, 0, 6, 0);
        split.Panel1.Controls.Add(left);

        // --- Right ---
        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Slate50 };
        var editor = new TableLayoutPanel
        {
            Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1, Padding = new Padding(6, 0, 6, 6)
        };
        editor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        _lblHeader = new Label
        {
            AutoSize = true, MaximumSize = new Size(460, 0), ForeColor = Slate800,
            Font = new Font("Segoe UI", 10f, FontStyle.Bold), Margin = new Padding(0, 4, 0, 4)
        };
        AddSpan(editor, _lblHeader);

        // Telegram group
        var tgGroup = MakeGroup("Telegram Enrollment");
        var tgTbl = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 1 };
        _lblTgStatus = new Label { AutoSize = true, Margin = new Padding(0, 0, 0, 4) };
        _lblTgHint = new Label { AutoSize = true, ForeColor = Slate500, MaximumSize = new Size(420, 0), Margin = new Padding(0, 0, 0, 4) };
        _txtLinkCode = new TextBox { ReadOnly = true, Width = 120 };
        _lblCodeExpiry = new Label { AutoSize = true, ForeColor = Slate500, Anchor = AnchorStyles.Left, Margin = new Padding(6, 6, 0, 0) };
        _btnGenCode = MakeButton("Generate Code", true);
        _btnCopyInvite = MakeButton("Copy Invite", false);
        _btnWhatsApp = MakeButton("Send WhatsApp", false);
        _btnCopyCode = MakeButton("Copy Code", false);
        _btnGenCode.Click += (s, e) => GenerateCode();
        _btnCopyInvite.Click += (s, e) =>
        {
            if (ActiveLink is not { } l || _current == null) return;
            CopyText(TelegramInviteHelper.BuildWhatsAppInviteMessage(_current.DisplayName, l.LinkCode!), "Invite copied.");
        };
        _btnWhatsApp.Click += (s, e) =>
        {
            if (ActiveLink is not { } l || _current == null) return;
            try { TelegramInviteHelper.OpenWhatsAppInvite(_current.Phone, _current.DisplayName, l.LinkCode!); }
            catch (Exception ex) { SetStatus("WhatsApp failed: " + ex.Message, true); }
        };
        _btnCopyCode.Click += (s, e) =>
        {
            if (_txtLinkCode.Text.Length > 0) CopyText(_txtLinkCode.Text, $"Copied. Worker sends: /start {_txtLinkCode.Text}");
        };
        var codeRow = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Margin = new Padding(0) };
        codeRow.Controls.AddRange(new Control[] { _txtLinkCode, _btnGenCode, _btnCopyInvite, _btnWhatsApp, _btnCopyCode, _lblCodeExpiry });

        _picQr = new PictureBox
        {
            Size = new Size(160, 160), SizeMode = PictureBoxSizeMode.Zoom, BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.White, Margin = new Padding(0, 4, 10, 4)
        };
        _btnCopyQr = MakeButton("Copy QR Image", false);
        _btnCopyQr.Click += (s, e) =>
        {
            if (_picQr.Image == null) return;
            try { Clipboard.SetImage(_picQr.Image); SetStatus("QR copied.", false); }
            catch (Exception ex) { SetStatus("Copy failed: " + ex.Message, true); }
        };
        _txtDeepLink = new TextBox { ReadOnly = true, Width = 300 };
        var qrRight = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Margin = new Padding(0) };
        qrRight.Controls.AddRange(new Control[] { _btnCopyQr, _txtDeepLink });
        var qrRow = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Margin = new Padding(0) };
        qrRow.Controls.AddRange(new Control[] { _picQr, qrRight });

        _txtTgId = new TextBox { Width = 140 };
        _btnBindTg = MakeButton("Bind ID", false);
        _btnUnlinkTg = MakeButton("Unlink", false);
        _btnBindTg.Click += (s, e) => BindTelegramId();
        _btnUnlinkTg.Click += (s, e) => UnlinkTelegram();
        var bindRow = new FlowLayoutPanel { AutoSize = true, WrapContents = true, Margin = new Padding(0) };
        bindRow.Controls.AddRange(new Control[] { new Label { Text = "Telegram User ID", AutoSize = true, Margin = new Padding(0, 6, 6, 0) }, _txtTgId, _btnBindTg, _btnUnlinkTg });

        tgTbl.Controls.Add(_lblTgStatus);
        tgTbl.Controls.Add(_lblTgHint);
        tgTbl.Controls.Add(codeRow);
        tgTbl.Controls.Add(qrRow);
        tgTbl.Controls.Add(bindRow);
        tgGroup.Controls.Add(tgTbl);
        AddSpan(editor, tgGroup);

        // Photo group
        var photoGroup = MakeGroup("Reference Profile Picture");
        var photoRow = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
        _picRef = new PictureBox
        {
            Size = new Size(96, 96), SizeMode = PictureBoxSizeMode.Zoom, BorderStyle = BorderStyle.FixedSingle,
            BackColor = Slate200, Margin = new Padding(0, 0, 10, 0)
        };
        _lblPhotoStatus = new Label { AutoSize = true, MaximumSize = new Size(360, 0), ForeColor = Slate500, Margin = new Padding(0, 0, 0, 6) };
        _btnPhotoRefresh = MakeButton("Refresh", false);
        _btnPhotoView = MakeButton("View Full", false);
        _btnPhotoApprove = MakeButton("Approve", true);
        _btnPhotoReject = MakeButton("Reject", false);
        _btnPhotoRefresh.Click += (s, e) => { ReloadLinks(); _ = LoadReferencePhotoAsync(); };
        _btnPhotoView.Click += async (s, e) => await ViewFullPhotoAsync();
        _btnPhotoApprove.Click += (s, e) => ApprovePhoto();
        _btnPhotoReject.Click += (s, e) => RejectPhoto();
        var photoBtns = new FlowLayoutPanel { AutoSize = true, WrapContents = true, MaximumSize = new Size(360, 0), Margin = new Padding(0) };
        photoBtns.Controls.AddRange(new Control[] { _btnPhotoRefresh, _btnPhotoView, _btnPhotoApprove, _btnPhotoReject });
        var photoRight = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Margin = new Padding(0) };
        photoRight.Controls.AddRange(new Control[] { _lblPhotoStatus, photoBtns });
        photoRow.Controls.AddRange(new Control[] { _picRef, photoRight });
        photoGroup.Controls.Add(photoRow);
        AddSpan(editor, photoGroup);

        scroll.Controls.Add(editor);
        split.Panel2.Padding = new Padding(6, 0, 0, 0);
        split.Panel2.Controls.Add(scroll);

        Controls.Add(split);
        Padding = new Padding(2);
        Load += (s, e) =>
        {
            try { split.SplitterDistance = Math.Max(300, (int)(split.Width * 0.55)); } catch { }
        };
    }

    private static Button MakeButton(string text, bool primary)
    {
        var b = new Button
        {
            Text = text, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(8, 3, 8, 3), FlatStyle = FlatStyle.Flat,
            BackColor = primary ? Indigo600 : Color.White, ForeColor = primary ? Color.White : Slate800,
            Margin = new Padding(0, 0, 8, 4), UseVisualStyleBackColor = false
        };
        b.FlatAppearance.BorderColor = primary ? Indigo600 : Slate200;
        return b;
    }

    private static GroupBox MakeGroup(string title) => new()
    {
        Text = title, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill,
        Padding = new Padding(8, 4, 8, 8), Margin = new Padding(0, 10, 0, 0)
    };

    private static void AddSpan(TableLayoutPanel t, Control c)
    {
        int row = t.RowCount++;
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(c, 0, row);
    }

    // =========================================================================
    // DATA
    // =========================================================================
    public void RefreshData()
    {
        try
        {
            Cursor = Cursors.WaitCursor;
            ResetWaQueue();
            _staff = AuthRepository.GetStaffTelegramDirectory();
            try { _links = AuthRepository.GetAllTelegramLinks(); } catch { _links = new(); }
            ApplyFilter();
        }
        catch (Exception ex) { SetStatus("Load failed: " + ex.Message, true); }
        finally { Cursor = Cursors.Default; }
    }

    private void ReloadLinks()
    {
        try { _links = AuthRepository.GetAllTelegramLinks(); }
        catch (Exception ex) { SetStatus("Reload failed: " + ex.Message, true); return; }
        UpdateGridStatusCell();
        RenderCurrent();
    }

    private StaffTelegramLink? LinkFor(StaffTelegramDirectoryRow r) => _links.TryGetValue(r.StaffId, out var l) ? l : null;
    private StaffTelegramLink? CurrentLink => _current == null ? null : LinkFor(_current);
    private StaffTelegramLink? ActiveLink => CurrentLink is { HasActiveLinkCode: true } l ? l : null;

    private string StatusText(StaffTelegramDirectoryRow r)
    {
        var link = LinkFor(r);
        if (link == null) return "Not Linked";
        if (link.ProfilePhotoStatus == "PendingApproval") return "Photo Pending";
        if (link.IsLinked) return "Linked";
        return link.HasActiveLinkCode ? "Code Ready" : "Not Linked";
    }

    private static string NormalizeProfilePath(string key) =>
        key.StartsWith("StaffProfiles/", StringComparison.OrdinalIgnoreCase) ? key : "StaffProfiles/" + key;

    private void ApplyFilter()
    {
        if (_grid == null) return;
        long? keep = _current?.StaffId;
        string q = _txtSearch.Text.Trim();
        string f = _cboFilter.SelectedItem as string ?? "All";
        var rows = _staff.Where(r =>
            (!_chkActive.Checked || r.IsActiveContract)
            && (f == "All" || StatusText(r) == f)
            && (q.Length == 0
                || r.StaffId.ToString().Contains(q, StringComparison.OrdinalIgnoreCase)
                || r.StaffName.Contains(q, StringComparison.OrdinalIgnoreCase)
                || r.ShortName.Contains(q, StringComparison.OrdinalIgnoreCase)
                || r.Phone.Contains(q, StringComparison.OrdinalIgnoreCase))).ToList();

        _loading = true;
        try
        {
            _grid.Rows.Clear();
            _grid.Columns.Clear();
            foreach (string h in new[] { "Staff ID", "Short Name", "Full Name", "Dept", "Phone", "App User", "Telegram", "Photo" })
                _grid.Columns.Add(h, h);
            foreach (var r in rows)
            {
                var link = LinkFor(r);
                int i = _grid.Rows.Add(r.StaffId, r.ShortName, r.StaffName, r.Department, r.Phone, r.Username,
                    StatusText(r), link?.ProfilePhotoStatus ?? "Unset");
                _grid.Rows[i].Tag = r;
            }
            _grid.ClearSelection();
            if (keep.HasValue)
                foreach (DataGridViewRow gr in _grid.Rows)
                    if (gr.Tag is StaffTelegramDirectoryRow rr && rr.StaffId == keep.Value) { gr.Selected = true; break; }
        }
        finally { _loading = false; }
        if (keep.HasValue && !rows.Any(r => r.StaffId == keep.Value)) { _current = null; RenderCurrent(); }
        SetStatus($"{rows.Count} of {_staff.Count} staff shown.", false);
    }

    private void UpdateGridStatusCell()
    {
        if (_current == null || !_grid.Columns.Contains("Telegram")) return;
        foreach (DataGridViewRow r in _grid.Rows)
            if (r.Tag is StaffTelegramDirectoryRow rr && rr.StaffId == _current.StaffId)
            {
                r.Cells["Telegram"].Value = StatusText(rr);
                r.Cells["Photo"].Value = LinkFor(rr)?.ProfilePhotoStatus ?? "Unset";
                break;
            }
    }

    private void SetStatus(string msg, bool error)
    {
        _lblStatus.Text = msg;
        _lblStatus.ForeColor = error ? Red600 : Emerald600;
    }

    private void CopyText(string text, string okMsg)
    {
        try { Clipboard.SetText(text); SetStatus(okMsg, false); }
        catch (Exception ex) { SetStatus("Copy failed: " + ex.Message, true); }
    }

    // =========================================================================
    // RENDER
    // =========================================================================
    private void SelectRow(StaffTelegramDirectoryRow r)
    {
        _current = r;
        RenderCurrent();
    }

    private void RenderCurrent()
    {
        var r = _current;
        bool ok = r != null;
        var link = CurrentLink;
        _lblHeader.Text = r == null ? "Select a staff member."
            : $"{r.DisplayName} — {r.StaffName}\nStaff ID {r.StaffId} · {r.Department} · {(string.IsNullOrWhiteSpace(r.Phone) ? "no phone" : r.Phone)}";
        _lblTgHint.Text = ok ? "Generate a 24h code to share via WhatsApp link or QR code." : string.Empty;
        _lblTgStatus.Text = link is { IsLinked: true } ? $"Linked (Telegram ID: {link.TelegramUserId})" : "Not linked";
        _lblTgStatus.ForeColor = link is { IsLinked: true } ? Emerald600 : Slate500;
        bool code = link?.HasActiveLinkCode == true;
        _txtLinkCode.Text = code ? link!.LinkCode : string.Empty;
        _lblCodeExpiry.Text = code && link!.LinkCodeExpiresAt.HasValue
            ? "Expires " + link.LinkCodeExpiresAt.Value.ToLocalTime().ToString("yyyy-MM-dd HH:mm") : string.Empty;
        _txtDeepLink.Text = code ? TelegramInviteHelper.BuildDeepLink(link!.LinkCode!) : string.Empty;
        _txtTgId.Text = string.Empty;
        _btnGenCode.Enabled = _txtTgId.Enabled = _btnBindTg.Enabled = ok;
        _btnCopyCode.Enabled = _btnCopyInvite.Enabled = _btnWhatsApp.Enabled = _btnCopyQr.Enabled = ok && code;
        _btnUnlinkTg.Enabled = ok && (link?.IsLinked == true || code);

        var oldQr = _picQr.Image;
        _picQr.Image = code ? TelegramInviteHelper.RenderQrBitmap(TelegramInviteHelper.BuildDeepLink(link!.LinkCode!)) : null;
        oldQr?.Dispose();

        RenderPhotoState();
        _ = LoadReferencePhotoAsync();
    }

    private void RenderPhotoState()
    {
        var link = CurrentLink;
        bool ok = _current != null;
        if (!ok)
        {
            _lblPhotoStatus.Text = string.Empty;
        }
        else
        {
            string st = link?.ProfilePhotoStatus ?? "Unset";
            string label = st == "PendingApproval" ? "Pending Approval" : st;
            string upd = link?.ProfilePhotoUpdatedAt is { } t ? t.ToLocalTime().ToString("yyyy-MM-dd HH:mm") : "—";
            _lblPhotoStatus.Text = $"{label}\nUpdated: {upd}";
            _lblPhotoStatus.ForeColor = st == "PendingApproval" ? Color.FromArgb(217, 119, 6) : st == "Active" ? Emerald600 : Slate500;
        }
        bool has = ok && link?.HasReferencePhoto == true;
        _btnPhotoRefresh.Enabled = ok;
        _btnPhotoView.Enabled = has;
        _btnPhotoApprove.Enabled = has && link!.ProfilePhotoStatus != "Active";
        _btnPhotoReject.Enabled = has;
    }

    private void SetPhotoImage(Image? img)
    {
        var old = _picRef.Image;
        _picRef.Image = img;
        old?.Dispose();
    }

    private async Task LoadReferencePhotoAsync()
    {
        try { _photoCts?.Cancel(); } catch { }
        _photoCts?.Dispose();
        var cts = _photoCts = new CancellationTokenSource();
        SetPhotoImage(null);
        var link = CurrentLink;
        if (link is not { HasReferencePhoto: true } || _current == null) return;
        long staffId = _current.StaffId;
        try
        {
            byte[] bytes = await FileTreeClient.DownloadBytesAsync(NormalizeProfilePath(link.ReferencePhotoKey), cts.Token);
            if (cts.IsCancellationRequested || IsDisposed || _current?.StaffId != staffId) return;
            using var ms = new MemoryStream(bytes);
            using var src = Image.FromStream(ms);
            SetPhotoImage(new Bitmap(src));
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            if (!cts.IsCancellationRequested && !IsDisposed) SetStatus("Photo load failed: " + ex.Message, true);
        }
    }

    private async Task ViewFullPhotoAsync()
    {
        var link = CurrentLink;
        if (link is not { HasReferencePhoto: true }) return;
        try
        {
            string path = await FileTreeClient.DownloadToTempReadOnlyAsync(NormalizeProfilePath(link.ReferencePhotoKey));
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex) { SetStatus("View failed: " + ex.Message, true); }
    }

    // =========================================================================
    // ACTIONS
    // =========================================================================
    private void GenerateCode()
    {
        if (_current is not { } row) return;
        try
        {
            var link = AuthRepository.GenerateTelegramLinkCode(row.StaffId, row.UserId);
            ReloadLinks();
            try { Clipboard.SetText(TelegramInviteHelper.BuildWhatsAppInviteMessage(row.DisplayName, link.LinkCode!)); } catch { }
            SetStatus($"Code {link.LinkCode} ready. WhatsApp invite copied (or scan QR).", false);
        }
        catch (Exception ex) { SetStatus("Generate failed: " + ex.Message, true); }
    }

    private void ResetWaQueue()
    {
        _waQueue = new();
        _waIndex = 0;
        if (_btnNextWa != null) _btnNextWa.Text = "Next WhatsApp Invite";
    }

    private bool IsUnlinked(StaffTelegramDirectoryRow r) =>
        r.IsActiveContract && !(_links.TryGetValue(r.StaffId, out var l) && l.IsLinked);

    private StaffTelegramLink EnsureCode(StaffTelegramDirectoryRow r, ref int generated)
    {
        if (_links.TryGetValue(r.StaffId, out var l) && l.HasActiveLinkCode) return l;
        var nl = AuthRepository.GenerateTelegramLinkCode(r.StaffId, r.UserId);
        _links[r.StaffId] = nl;
        generated++;
        return nl;
    }

    private void BulkCopyGroup()
    {
        try
        {
            Cursor = Cursors.WaitCursor;
            var targets = _staff.Where(IsUnlinked).ToList();
            if (targets.Count == 0) { SetStatus("No unlinked active staff.", false); return; }
            int generated = 0;
            var entries = new List<(string, string)>();
            foreach (var r in targets)
                entries.Add((r.DisplayName, EnsureCode(r, ref generated).LinkCode!));
            Clipboard.SetText(TelegramInviteHelper.BuildGroupWhatsAppInviteMessage(entries));
            try { _links = AuthRepository.GetAllTelegramLinks(); } catch { }
            ApplyFilter();
            RenderCurrent();
            SetStatus($"Copied {targets.Count} unlinked invites to clipboard ({generated} newly generated).", false);
        }
        catch (Exception ex) { SetStatus("Bulk copy failed: " + ex.Message, true); }
        finally { Cursor = Cursors.Default; }
    }

    private void NextWhatsAppInvite()
    {
        try
        {
            if (_waQueue.Count == 0 || _waIndex >= _waQueue.Count)
            {
                var q = _staff.Where(r => IsUnlinked(r) && TelegramInviteHelper.NormalizeWhatsAppPhone(r.Phone) != null).ToList();
                if (q.Count == 0) { ResetWaQueue(); SetStatus("No unlinked active staff with a valid phone.", false); return; }
                if (MessageBox.Show(this, $"Ready to step through {q.Count} WhatsApp invites? Click Next WhatsApp Invite for each person.",
                        "WhatsApp Invites", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return;
                _waQueue = q;
                _waIndex = 0;
            }
            var row = _waQueue[_waIndex];
            int generated = 0;
            var link = EnsureCode(row, ref generated);
            TelegramInviteHelper.OpenWhatsAppInvite(row.Phone, row.DisplayName, link.LinkCode!);
            _waIndex++;
            foreach (DataGridViewRow gr in _grid.Rows)
                if (gr.Tag is StaffTelegramDirectoryRow rr && rr.StaffId == row.StaffId)
                {
                    _grid.ClearSelection();
                    gr.Selected = true;
                    _grid.CurrentCell = gr.Cells[0];
                    break;
                }
            UpdateGridStatusCell();
            SetStatus($"Opened WhatsApp for {row.DisplayName} ({_waIndex}/{_waQueue.Count}).", false);
            if (_waIndex >= _waQueue.Count) ResetWaQueue();
            else _btnNextWa.Text = $"Next WhatsApp ({_waIndex + 1}/{_waQueue.Count})";
        }
        catch (Exception ex) { SetStatus("WhatsApp invite failed: " + ex.Message, true); }
    }

    private void BindTelegramId()
    {
        if (_current is not { } row) return;
        if (!long.TryParse(_txtTgId.Text.Trim(), out long tg) || tg <= 0) { SetStatus("Telegram User ID must be a positive number.", true); return; }
        try
        {
            AuthRepository.BindTelegramUserId(row.StaffId, row.UserId, tg);
            ReloadLinks();
            SetStatus($"Bound Telegram ID {tg}.", false);
        }
        catch (Exception ex) { SetStatus("Bind failed: " + ex.Message, true); }
    }

    private void UnlinkTelegram()
    {
        if (_current is not { } row) return;
        if (MessageBox.Show(this, "Unlink this worker's Telegram account?", "Unlink Telegram",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        try { AuthRepository.UnlinkTelegramAccount(row.StaffId); ReloadLinks(); SetStatus("Telegram unlinked.", false); }
        catch (Exception ex) { SetStatus("Unlink failed: " + ex.Message, true); }
    }

    private void ApprovePhoto()
    {
        if (_current is not { } row) return;
        try { AuthRepository.ApproveProfilePhoto(row.StaffId); ReloadLinks(); SetStatus("Profile picture approved.", false); }
        catch (Exception ex) { SetStatus("Approve failed: " + ex.Message, true); }
    }

    private void RejectPhoto()
    {
        if (_current is not { } row) return;
        if (MessageBox.Show(this, "Reject and reset this profile picture to Unset?\n\nThe worker must re-upload via /profile.",
                "Reject Photo", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        try
        {
            AuthRepository.RejectProfilePhoto(row.StaffId);
            ReloadLinks();
            SetStatus("Profile picture rejected.", false);
        }
        catch (Exception ex) { SetStatus("Reject failed: " + ex.Message, true); }
    }
}
#endif
