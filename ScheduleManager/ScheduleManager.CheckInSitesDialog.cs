namespace SKSB_App.ScheduleManager;

using System.Diagnostics;
using SKSB_App.Core.Localization;
using System.Globalization;
using System.Text.RegularExpressions;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>Allowed Check-In Sites &amp; Geofence Policy editor used by the Telegram attendance bot.</summary>
internal sealed class CheckInSitesDialog : Form
{
    private readonly DataGridView _grid = new()
    {
        Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
        SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false, RowHeadersVisible = false,
        AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, BackgroundColor = SystemColors.Window
    };

    private readonly TextBox _quickPaste = new() { Dock = DockStyle.Fill, PlaceholderText = Loc.T("schedule.checkInSites.quickPastePlaceholder") };
    private readonly Button _parse = new() { Text = Loc.T("schedule.checkInSites.btnParse"), AutoSize = true };
    private readonly TextBox _name = new() { Dock = DockStyle.Fill, MaxLength = 128 };
    private readonly ComboBox _type = new() { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly TextBox _lat = new() { Dock = DockStyle.Fill };
    private readonly TextBox _lng = new() { Dock = DockStyle.Fill };
    private readonly NumericUpDown _radius = new() { Minimum = 25, Maximum = 5000, Value = 150, Dock = DockStyle.Left, Width = 100 };
    private readonly CheckBox _active = new() { Text = Loc.T("schedule.checkInSites.chkActive"), Checked = true, AutoSize = true };
    private readonly TextBox _remarks = new() { Dock = DockStyle.Fill };
    private readonly LinkLabel _mapLink = new() { Text = Loc.T("schedule.checkInSites.mapLink"), AutoSize = true };
    private readonly Button _new = new() { Text = Loc.T("schedule.checkInSites.btnNew"), AutoSize = true };
    private readonly Button _save = new() { Text = Loc.T("schedule.checkInSites.btnSave"), AutoSize = true };
    private readonly Button _delete = new() { Text = Loc.T("schedule.checkInSites.btnDelete"), AutoSize = true };

    private readonly NumericUpDown _defaultProjectRadius = new() { Minimum = 25, Maximum = 5000, Value = 250, Width = 100 };
    private readonly NumericUpDown _maxAccuracy = new() { Minimum = 10, Maximum = 2000, Value = 100, Width = 100 };
    private readonly Button _savePolicy = new() { Text = Loc.T("schedule.checkInSites.btnSavePolicy"), AutoSize = true };
    private readonly Button _close = new() { Text = Loc.T("schedule.checkInSites.btnClose"), AutoSize = true, DialogResult = DialogResult.Cancel };
    private readonly Label _note = new() { AutoSize = true, ForeColor = Color.DimGray, MaximumSize = new Size(700, 0) };

    private List<CheckInSite> _sites = new();
    private long _editingId;
    private bool _loadingEditor;
    private readonly bool _readOnly = AuthContext.IsCurrentWorkbookReadOnly;

    private CheckInSitesDialog()
    {
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = Loc.T("schedule.checkInSites.title");
        StartPosition = FormStartPosition.CenterParent;
        MinimumSize = new Size(820, 640);
        Size = new Size(900, 700);
        ShowInTaskbar = false;
        CancelButton = _close;

        _type.DataSource = Enum.GetValues<CheckInSiteType>();
        BuildLayout();
        WireEvents();
        ApplyReadOnly();
        Shown += (_, _) => LoadAll();
    }

    // =========================================================================
    // ENTRY POINT
    // =========================================================================
    internal static void ShowInteractive()
    {
        SheetOperations.UnfreezeForModal();
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show(Loc.T("schedule.checkInSites.offline"),
                Loc.T("schedule.checkInSites.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        using var dlg = new CheckInSitesDialog();
        dlg.ShowDialog(ExcelOwnerWindow.TryCreate());
    }

    // =========================================================================
    // LAYOUT
    // =========================================================================
    private void BuildLayout()
    {
        _grid.Columns.Add("SiteName", Loc.T("schedule.checkInSites.colSiteName"));
        _grid.Columns.Add("Type", Loc.T("schedule.checkInSites.colType"));
        _grid.Columns.Add("Lat", Loc.T("schedule.checkInSites.colLat"));
        _grid.Columns.Add("Lng", Loc.T("schedule.checkInSites.colLng"));
        _grid.Columns.Add("Radius", Loc.T("schedule.checkInSites.colRadius"));
        _grid.Columns.Add("Active", Loc.T("schedule.checkInSites.colActive"));
        _grid.Columns.Add("Remarks", Loc.T("schedule.checkInSites.colRemarks"));

        var editor = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, AutoSize = true, Padding = new Padding(8) };
        editor.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        editor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        editor.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        void Row(string label, Control c, Control? extra = null)
        {
            int r = editor.RowCount++;
            editor.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            editor.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 8, 3) }, 0, r);
            editor.Controls.Add(c, 1, r);
            if (extra != null) editor.Controls.Add(extra, 2, r);
        }

        Row(Loc.T("schedule.checkInSites.rowQuickPaste"), _quickPaste, _parse);
        Row(Loc.T("schedule.checkInSites.colSiteName"), _name);
        Row(Loc.T("schedule.checkInSites.colType"), _type);
        Row(Loc.T("schedule.checkInSites.colLat"), _lat);
        Row(Loc.T("schedule.checkInSites.colLng"), _lng);
        Row(Loc.T("schedule.checkInSites.colRadius"), _radius);
        Row(Loc.T("schedule.checkInSites.rowStatus"), _active);
        Row(Loc.T("schedule.checkInSites.colRemarks"), _remarks);
        Row(Loc.T("schedule.checkInSites.rowMap"), _mapLink);

        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, FlowDirection = FlowDirection.LeftToRight, Padding = new Padding(8, 0, 8, 0) };
        buttons.Controls.AddRange(new Control[] { _new, _save, _delete });

        var policy = new GroupBox { Text = Loc.T("schedule.checkInSites.grpPolicy"), Dock = DockStyle.Fill, AutoSize = true, Padding = new Padding(8) };
        var pl = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, AutoSize = true };
        pl.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        pl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        pl.Controls.Add(new Label { Text = Loc.T("schedule.checkInSites.lblDefaultRadius"), AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 8, 3) }, 0, 0);
        pl.Controls.Add(_defaultProjectRadius, 1, 0);
        pl.Controls.Add(new Label
        {
            Text = Loc.T("schedule.checkInSites.radiusHint"),
            AutoSize = true, ForeColor = Color.DimGray, MaximumSize = new Size(700, 0), Margin = new Padding(3, 0, 3, 6)
        }, 0, 1);
        pl.SetColumnSpan(pl.GetControlFromPosition(0, 1)!, 2);
        pl.Controls.Add(new Label { Text = Loc.T("schedule.checkInSites.lblMaxAccuracy"), AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 8, 3) }, 0, 2);
        pl.Controls.Add(_maxAccuracy, 1, 2);
        policy.Controls.Add(pl);

        var bottom = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(8) };
        bottom.Controls.AddRange(new Control[] { _close, _savePolicy });

        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 6 };
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 45));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(_grid, 0, 0);
        root.Controls.Add(editor, 0, 1);
        root.Controls.Add(buttons, 0, 2);
        root.Controls.Add(policy, 0, 3);
        root.Controls.Add(_note, 0, 4);
        root.Controls.Add(bottom, 0, 5);
        Controls.Add(root);
    }

    private void ApplyReadOnly()
    {
        if (!_readOnly) return;
        foreach (Control c in new Control[] { _quickPaste, _parse, _name, _type, _lat, _lng, _radius, _active, _remarks, _new, _save, _delete, _defaultProjectRadius, _maxAccuracy, _savePolicy })
            c.Enabled = false;
        _note.Text = Loc.T("schedule.checkInSites.readOnlyNote");
    }

    private void WireEvents()
    {
        _grid.SelectionChanged += (_, _) =>
        {
            if (_loadingEditor || _grid.CurrentRow == null) return;
            int i = _grid.CurrentRow.Index;
            if (i >= 0 && i < _sites.Count) LoadEditor(_sites[i]);
        };
        _parse.Click += (_, _) =>
        {
            if (TryParseCoordinates(_quickPaste.Text, out double la, out double lo))
            {
                _lat.Text = la.ToString("0.######", CultureInfo.InvariantCulture);
                _lng.Text = lo.ToString("0.######", CultureInfo.InvariantCulture);
                UpdateMapLink();
            }
            else MessageBox.Show(this, Loc.T("schedule.checkInSites.noCoords"), Loc.T("schedule.checkInSites.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information);
        };
        _lat.TextChanged += (_, _) => UpdateMapLink();
        _lng.TextChanged += (_, _) => UpdateMapLink();
        _mapLink.LinkClicked += (_, _) =>
        {
            if (!TryReadCoords(out double la, out double lo)) return;
            try
            {
                string url = string.Create(CultureInfo.InvariantCulture, $"https://www.google.com/maps?q={la},{lo}");
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
            }
            catch (Exception ex) { AppLogger.Warn($"[CheckInSites] Open maps failed: {ex.Message}"); }
        };
        _new.Click += (_, _) => { _grid.ClearSelection(); LoadEditor(new CheckInSite()); };
        _save.Click += (_, _) => SaveSite();
        _delete.Click += (_, _) => DeleteSite();
        _savePolicy.Click += (_, _) => SavePolicy();
    }

    // =========================================================================
    // DATA
    // =========================================================================
    private void LoadAll()
    {
        try
        {
            var policy = ServerDispatcher.FetchCheckInGeofenceSettings();
            _defaultProjectRadius.Value = Clamp(policy.DefaultProjectRadiusMeters, _defaultProjectRadius);
            _maxAccuracy.Value = Clamp(policy.MaxGpsAccuracyMeters, _maxAccuracy);
            ReloadSites(null);
        }
        catch (Exception ex) { ShowError(Loc.T("schedule.checkInSites.errLoad"), ex); }
    }

    private static decimal Clamp(int v, NumericUpDown n) => Math.Min(n.Maximum, Math.Max(n.Minimum, v));

    private void ReloadSites(long? selectId)
    {
        _sites = ServerDispatcher.FetchCheckInSites();
        _loadingEditor = true;
        try
        {
            _grid.Rows.Clear();
            foreach (var s in _sites)
                _grid.Rows.Add(s.SiteName, s.SiteType.ToString(),
                    s.Latitude.ToString("0.######", CultureInfo.InvariantCulture),
                    s.Longitude.ToString("0.######", CultureInfo.InvariantCulture),
                    s.RadiusMeters, s.IsActive ? "Yes" : "No", s.Remarks);
            _grid.ClearSelection();
        }
        finally { _loadingEditor = false; }

        int idx = selectId == null ? (_sites.Count > 0 ? 0 : -1) : _sites.FindIndex(s => s.SiteId == selectId.Value);
        if (idx >= 0)
        {
            _grid.CurrentCell = _grid.Rows[idx].Cells[0];
            _grid.Rows[idx].Selected = true;
            LoadEditor(_sites[idx]);
        }
        else LoadEditor(new CheckInSite());
    }

    private void LoadEditor(CheckInSite s)
    {
        _loadingEditor = true;
        try
        {
            _editingId = s.SiteId;
            _name.Text = s.SiteName;
            _type.SelectedItem = s.SiteType;
            bool blank = s.SiteId == 0 && string.IsNullOrEmpty(s.SiteName);
            _lat.Text = blank ? string.Empty : s.Latitude.ToString("0.######", CultureInfo.InvariantCulture);
            _lng.Text = blank ? string.Empty : s.Longitude.ToString("0.######", CultureInfo.InvariantCulture);
            _radius.Value = Clamp(s.RadiusMeters, _radius);
            _active.Checked = s.IsActive;
            _remarks.Text = s.Remarks;
            _quickPaste.Text = string.Empty;
            _delete.Enabled = !_readOnly && s.SiteId > 0;
            UpdateMapLink();
        }
        finally { _loadingEditor = false; }
    }

    private bool TryReadCoords(out double lat, out double lng)
    {
        lat = lng = 0;
        return double.TryParse(_lat.Text.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out lat)
            && double.TryParse(_lng.Text.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out lng);
    }

    private void UpdateMapLink() => _mapLink.Enabled = TryReadCoords(out _, out _);

    private void SaveSite()
    {
        if (!TryReadCoords(out double la, out double lo))
        {
            MessageBox.Show(this, Loc.T("schedule.checkInSites.badCoords"), Loc.T("schedule.checkInSites.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var site = new CheckInSite
        {
            SiteId = _editingId,
            SiteName = _name.Text.Trim(),
            SiteType = _type.SelectedItem is CheckInSiteType t ? t : CheckInSiteType.Office,
            Latitude = la,
            Longitude = lo,
            RadiusMeters = (int)_radius.Value,
            IsActive = _active.Checked,
            Remarks = _remarks.Text.Trim()
        };
        try
        {
            var saved = ServerDispatcher.UpsertCheckInSite(site);
            ReloadSites(saved.SiteId);
        }
        catch (ArgumentException ex) { MessageBox.Show(this, ex.Message, Loc.T("schedule.checkInSites.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        catch (Exception ex) { ShowError(Loc.T("schedule.checkInSites.errSaveSite"), ex); }
    }

    private void DeleteSite()
    {
        if (_editingId <= 0) return;
        if (MessageBox.Show(this, Loc.T("schedule.checkInSites.confirmDelete", _name.Text.Trim()), Loc.T("schedule.checkInSites.msgTitle"),
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        try
        {
            ServerDispatcher.DeleteCheckInSite(_editingId);
            ReloadSites(null);
        }
        catch (Exception ex) { ShowError(Loc.T("schedule.checkInSites.errDeleteSite"), ex); }
    }

    private void SavePolicy()
    {
        try
        {
            ServerDispatcher.SaveCheckInGeofenceSettings(new CheckInGeofenceSettings
            {
                DefaultProjectRadiusMeters = (int)_defaultProjectRadius.Value,
                MaxGpsAccuracyMeters = (int)_maxAccuracy.Value
            });
            MessageBox.Show(this, Loc.T("schedule.checkInSites.policySaved"), Loc.T("schedule.checkInSites.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) { ShowError(Loc.T("schedule.checkInSites.errSavePolicy"), ex); }
    }

    private void ShowError(string title, Exception ex)
    {
        AppLogger.Warn($"[CheckInSites] {title}: {ex.Message}");
        MessageBox.Show(this, Loc.T("schedule.checkInSites.errBody", title, ex.Message), Loc.T("schedule.checkInSites.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    // =========================================================================
    // COORDINATE PARSING
    // =========================================================================
    private const string Num = @"(-?\d{1,3}(?:\.\d+)?)";
    private static readonly Regex[] CoordPatterns =
    {
        new(@"!3d" + Num + @"!4d" + Num, RegexOptions.Compiled),
        new(@"@" + Num + @"\s*,\s*" + Num, RegexOptions.Compiled),
        new(@"[?&](?:q|ll|query|center)=" + Num + @"(?:,|%2C)\s*" + Num, RegexOptions.Compiled | RegexOptions.IgnoreCase),
        new(@"^\s*" + Num + @"\s*[,;\s]\s*" + Num + @"\s*$", RegexOptions.Compiled)
    };

    internal static bool TryParseCoordinates(string input, out double lat, out double lng)
    {
        lat = lng = 0;
        if (string.IsNullOrWhiteSpace(input)) return false;
        string text = Uri.UnescapeDataString(input.Trim());
        foreach (var rx in CoordPatterns)
        {
            var m = rx.Match(text);
            if (!m.Success) continue;
            if (double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out lat)
                && double.TryParse(m.Groups[2].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out lng)
                && lat >= -90 && lat <= 90 && lng >= -180 && lng <= 180)
                return true;
        }
        lat = lng = 0;
        return false;
    }
}
