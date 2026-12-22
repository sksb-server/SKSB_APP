namespace SKSB_App.Core.RuntimeUI.TableSort;

using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Localization;

/// <summary>Unified Sort &amp; Filter dialog (up to 5 sort levels, 6 filter conditions). Never shown while Excel is frozen.</summary>
public sealed class TableSortDialog : Form
{
    private const int MaxLevels = 5;
    private const int MaxFilters = 6;

    private readonly IReadOnlyList<SheetTableInfo> _tables;
    private readonly Func<string, List<TableSortCriterion>> _currentSortProvider;
    private readonly Func<string, TableFilterSpec?> _currentFilterProvider;
    private readonly Func<string, bool>? _isFilteredProvider;
    private readonly Func<string, Dictionary<string, List<string>>>? _distinctValuesProvider;
    private readonly Dictionary<string, Dictionary<string, List<string>>> _distinctCache = new(StringComparer.OrdinalIgnoreCase);

    private readonly Func<string, List<string>>? _currentHiddenProvider;
    private readonly Label _lblHideSection = new();
    private readonly Button _btnUnhideAll = new();
    private readonly CheckedListBox _chkHideColumns = new();
    private readonly ComboBox _cmbTable = new();
    private readonly Label _lblActive = new();
    private readonly Label _lblSortSection = new();
    private readonly Panel _pnlSortRows = new();
    private readonly Button _btnAddSort = new();
    private readonly Label _lblFilterSection = new();
    private readonly Label _lblPresets = new();
    private readonly FlowLayoutPanel _pnlPresets = new();
    private readonly Panel _pnlFilterRows = new();
    private readonly Button _btnAddFilter = new();
    private readonly Button _btnReset = new();
    private readonly Button _btnShowAll = new();
    private readonly Button _btnApply = new();
    private readonly Button _btnCancel = new();
    private readonly List<SortRow> _sortRows = new();
    private readonly List<FilterRow> _filterRows = new();
    private readonly List<(CheckBox Button, TableFilterPreset Preset, bool IsExclusive)> _presetButtons = new();
    private bool _suppressPresetEvents;
    private bool _loading;

    public string? SelectedTableName { get; private set; }
    public List<TableSortCriterion> SelectedCriteria { get; private set; } = new();
    public TableFilterSpec? SelectedFilter { get; private set; }
    public List<string> SelectedHiddenColumns { get; private set; } = new();
    public bool IsResetRequested { get; private set; }
    public bool IsShowAllRequested { get; private set; }

    private sealed class SortRow
    {
        public Label Priority = new();
        public ComboBox Column = new();
        public ComboBox Direction = new();
        public Button Up = new();
        public Button Down = new();
        public Button Remove = new();
        public Control[] All => new Control[] { Priority, Column, Direction, Up, Down, Remove };
    }

    private sealed class FilterRow
    {
        public Label Where = new();
        public ComboBox Conjunction = new();
        public ComboBox Column = new();
        public ComboBox Mode = new();
        public ComboBox Value = new();
        public Button Remove = new();
        public Control[] All => new Control[] { Where, Conjunction, Column, Mode, Value, Remove };
    }

    public TableSortDialog(IReadOnlyList<SheetTableInfo> sheetTables, string? initialTableName,
        Func<string, List<TableSortCriterion>> currentSortProvider,
        Func<string, TableFilterSpec?> currentFilterProvider,
        Func<string, bool>? isFilteredProvider = null,
        Func<string, Dictionary<string, List<string>>>? distinctValuesProvider = null,
        Func<string, List<string>>? currentHiddenProvider = null)
    {
        _currentHiddenProvider = currentHiddenProvider;
        _tables = sheetTables ?? Array.Empty<SheetTableInfo>();
        _currentSortProvider = currentSortProvider ?? (_ => new List<TableSortCriterion>());
        _currentFilterProvider = currentFilterProvider ?? (_ => null);
        _isFilteredProvider = isFilteredProvider;
        _distinctValuesProvider = distinctValuesProvider;

        SuspendLayout();
        Font = new Font("Segoe UI", 9f);
        Text = Loc.T("sortDialog.title");
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(640, 708);

        var lblTable = new Label { Text = Loc.T("sortDialog.table"), Location = new Point(12, 16), AutoSize = true };
        _cmbTable.DropDownStyle = ComboBoxStyle.DropDownList;
        _cmbTable.Location = new Point(132, 12);
        _cmbTable.Size = new Size(496, 24);
        foreach (var t in _tables) _cmbTable.Items.Add($"{t.SheetName}  ›  {t.TableName}");
        _cmbTable.Enabled = _tables.Count > 1;
        _cmbTable.SelectedIndexChanged += (_, _) => { if (!_loading) LoadSelectedTable(); };

        _lblActive.Location = new Point(12, 44);
        _lblPresets.Text = Loc.T("sortDialog.presets");
        _lblPresets.AutoSize = true;
        _lblPresets.ForeColor = SystemColors.GrayText;
        _lblPresets.Location = new Point(110, 292);
        _lblPresets.Visible = false;
        _pnlPresets.WrapContents = true;
        _pnlPresets.AutoSize = false;
        _pnlPresets.Location = new Point(176, 286);
        _pnlPresets.Size = new Size(452, 30);
        _pnlPresets.Visible = false;
        _lblActive.Size = new Size(616, 24);
        _lblActive.ForeColor = SystemColors.GrayText;
        _lblActive.AutoEllipsis = true;

        // --- Section 1: Sort ---
        _lblSortSection.Text = Loc.T("sortDialog.sortSection");
        _lblSortSection.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _lblSortSection.Location = new Point(12, 74);
        _lblSortSection.AutoSize = true;

        _pnlSortRows.Location = new Point(12, 94);
        _pnlSortRows.Size = new Size(616, 150);
        _pnlSortRows.AutoScroll = true;
        _pnlSortRows.BorderStyle = BorderStyle.FixedSingle;

        _btnAddSort.Text = "+ " + Loc.T("sortDialog.addLevel");
        _btnAddSort.Location = new Point(12, 250);
        _btnAddSort.Size = new Size(170, 28);
        _btnAddSort.Click += (_, _) => { AddSortRow(null); RelayoutSortRows(); };

        // --- Section 2: Filter ---
        _lblFilterSection.Text = Loc.T("sortDialog.filterSection");
        _lblFilterSection.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _lblFilterSection.Location = new Point(12, 292);
        _lblFilterSection.AutoSize = true;

        _pnlFilterRows.Location = new Point(12, 324);
        _pnlFilterRows.Size = new Size(616, 150);
        _pnlFilterRows.AutoScroll = true;
        _pnlFilterRows.BorderStyle = BorderStyle.FixedSingle;

        _btnAddFilter.Text = "+ " + Loc.T("sortDialog.addFilter");
        _btnAddFilter.Location = new Point(12, 480);
        _btnAddFilter.Size = new Size(170, 28);
        _btnAddFilter.Click += (_, _) => { AddFilterRow(null, false, null); RelayoutFilterRows(); };

        // --- Bottom buttons ---
        _btnReset.Text = Loc.T("sortDialog.reset");
        // --- Section 3: Hide Columns ---
        _lblHideSection.Text = Loc.T("sortDialog.hideSection");
        _lblHideSection.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _lblHideSection.Location = new Point(12, 518);
        _lblHideSection.AutoSize = true;

        _btnUnhideAll.Text = Loc.T("sortDialog.unhideAll");
        _btnUnhideAll.Size = new Size(110, 24);
        _btnUnhideAll.Location = new Point(628 - 110, 514);
        _btnUnhideAll.Click += (_, _) =>
        {
            for (int i = 0; i < _chkHideColumns.Items.Count; i++)
                if (!IsLockedItem(i)) _chkHideColumns.SetItemChecked(i, false);
        };

        _chkHideColumns.ItemCheck += (_, e) =>
        {
            if (e.NewValue != CheckState.Checked && IsLockedItem(e.Index)) e.NewValue = CheckState.Checked;
        };
        _chkHideColumns.CheckOnClick = true;
        _chkHideColumns.MultiColumn = true;
        _chkHideColumns.ColumnWidth = 190;
        _chkHideColumns.IntegralHeight = false;
        _chkHideColumns.Location = new Point(12, 542);
        _chkHideColumns.Size = new Size(616, 120);

        _btnReset.Location = new Point(170, 672);
        _btnReset.Size = new Size(160, 28);
        _btnReset.Click += (_, _) =>
        {
            SelectedTableName = CurrentTableName();
            IsResetRequested = true;
            DialogResult = DialogResult.OK;
            Close();
        };

        _btnShowAll.Text = Loc.T("sortDialog.showAll");
        _btnShowAll.Location = new Point(336, 672);
        _btnShowAll.Size = new Size(110, 28);
        _btnShowAll.Click += (_, _) =>
        {
            SelectedTableName = CurrentTableName();
            IsShowAllRequested = true;
            DialogResult = DialogResult.OK;
            Close();
        };

        _btnApply.Text = Loc.T("sortDialog.apply");
        _btnApply.Location = new Point(458, 672);
        _btnApply.Size = new Size(84, 28);
        _btnApply.Click += (_, _) => ApplyAndClose();

        _btnCancel.Text = Loc.T("sortDialog.cancel");
        _btnCancel.Location = new Point(548, 672);
        _btnCancel.Size = new Size(80, 28);
        _btnCancel.DialogResult = DialogResult.Cancel;

        AcceptButton = _btnApply;
        CancelButton = _btnCancel;
        Controls.AddRange(new Control[]
        {
            lblTable, _cmbTable, _lblActive,
            _lblSortSection, _pnlSortRows, _btnAddSort,
            _lblFilterSection, _lblPresets, _pnlPresets, _pnlFilterRows, _btnAddFilter,
            _lblHideSection, _btnUnhideAll, _chkHideColumns,
            _btnReset, _btnShowAll, _btnApply, _btnCancel
        });

        int initial = 0;
        if (!string.IsNullOrWhiteSpace(initialTableName))
        {
            int idx = _tables.ToList().FindIndex(t => string.Equals(t.TableName, initialTableName, StringComparison.OrdinalIgnoreCase));
            if (idx >= 0) initial = idx;
        }
        if (_tables.Count > 0)
        {
            _loading = true;
            _cmbTable.SelectedIndex = initial;
            _loading = false;
            LoadSelectedTable();
        }
        else
        {
            _btnApply.Enabled = _btnReset.Enabled = _btnShowAll.Enabled = _btnAddSort.Enabled = _btnAddFilter.Enabled = false;
        }

        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        ResumeLayout(true);
    }

    private const string LockedSuffix = " [Locked]";

    private bool IsLockedItem(int index) =>
        index >= 0 && index < _chkHideColumns.Items.Count
        && (Convert.ToString(_chkHideColumns.Items[index]) ?? string.Empty).EndsWith(LockedSuffix, StringComparison.Ordinal);

    private SheetTableInfo? CurrentTable() =>
        _cmbTable.SelectedIndex >= 0 && _cmbTable.SelectedIndex < _tables.Count ? _tables[_cmbTable.SelectedIndex] : null;

    private string? CurrentTableName() => CurrentTable()?.TableName;

    // =========================================================================
    // LOAD
    // =========================================================================
    private void LoadSelectedTable()
    {
        var table = CurrentTable();
        if (table == null) return;
        foreach (var r in _sortRows) RemoveControls(_pnlSortRows, r.All);
        _sortRows.Clear();
        foreach (var r in _filterRows) RemoveControls(_pnlFilterRows, r.All);
        _filterRows.Clear();

        List<TableSortCriterion> current;
        try { current = _currentSortProvider(table.TableName) ?? new List<TableSortCriterion>(); }
        catch { current = new List<TableSortCriterion>(); }

        TableFilterSpec? filter = null;
        try { filter = _currentFilterProvider(table.TableName); } catch { }

        bool isFiltered = false;
        try { isFiltered = _isFilteredProvider?.Invoke(table.TableName) ?? (filter is { IsEmpty: false }); } catch { }
        _btnShowAll.Enabled = isFiltered
            && !(AuthContext.IsProjectFocusHardGated && TableSortEngine.HasDefaultFilter(table.TableName));

        string status = Loc.T("sortDialog.activeSort", TableSortEngine.FormatSortSummary(current, 3));
        string filterSummary = TableSortEngine.FormatFilterSummary(filter);
        if (filterSummary.Length > 0)
            status += "  •  " + Loc.T("ribbon.sort.filterActive", filterSummary);
        else if (isFiltered)
            status += "  •  " + Loc.T("ribbon.sort.filterActive", "…");
        else if (TableSortEngine.HasDefaultFilter(table.TableName))
            status += "  •  " + Loc.T("sortDialog.showAll");

        List<string> hidden;
        try { hidden = _currentHiddenProvider?.Invoke(table.TableName) ?? new List<string>(); }
        catch { hidden = new List<string>(); }
        if (hidden.Count > 0)
            status += "  •  " + Loc.T("ribbon.sort.hiddenCount", hidden.Count);
        _lblActive.Text = status;

        _chkHideColumns.BeginUpdate();
        try
        {
            _chkHideColumns.Items.Clear();
            foreach (var col in table.Columns)
            {
                if (TableColumnPolicy.IsColumnRestricted(table.TableName, col.HeaderName))
{
                    _chkHideColumns.Items.Add(col.HeaderName + LockedSuffix, true);
                    continue;
                }
                bool isHidden = hidden.Any(h => string.Equals(h, col.HeaderName, StringComparison.OrdinalIgnoreCase));
                _chkHideColumns.Items.Add(col.HeaderName, isHidden);
            }
        }
        finally { _chkHideColumns.EndUpdate(); }

        foreach (var c in current.Take(MaxLevels)) AddSortRow(c);
        if (_sortRows.Count == 0) AddSortRow(null);
        RelayoutSortRows();

        if (filter is { IsEmpty: false })
        {
            for (int g = 0; g < filter.Groups.Count; g++)
            {
                var conds = filter.Groups[g]?.Conditions;
                if (conds == null) continue;
                for (int c = 0; c < conds.Count; c++)
                    AddFilterRow(conds[c], g > 0 && c == 0, table);
            }
        }
        RelayoutFilterRows();
        LoadPresets(table);
    }

    private void LoadPresets(SheetTableInfo table)
    {
        _presetButtons.Clear();
        foreach (Control c in _pnlPresets.Controls.Cast<Control>().ToList()) { _pnlPresets.Controls.Remove(c); c.Dispose(); }
        var presets = TableSortEngine.GetFilterPresets(table.TableName);
        bool show = presets.Count > 0;
        _lblPresets.Visible = _pnlPresets.Visible = show;
        if (!show) return;

        bool gated = AuthContext.IsProjectFocusHardGated && TableSortEngine.HasDefaultFilter(table.TableName);
        for (int i = 0; i < presets.Count; i++)
        {
            var preset = presets[i];
            bool isExclusive = IsExclusivePreset(preset);
            var sz = TextRenderer.MeasureText(preset.Label, Font);
            var btn = new CheckBox
            {
                Appearance = Appearance.Button,
                FlatStyle = FlatStyle.Standard,
                UseVisualStyleBackColor = true,
                Text = preset.Label,
                AutoSize = false,
                Size = new Size(sz.Width + 20, Math.Max(24, sz.Height + 8)),
                Margin = new Padding(0, 0, 6, 2),
                TextAlign = ContentAlignment.MiddleCenter,
                Enabled = !gated || i == 0
            };
            _presetButtons.Add((btn, preset, isExclusive));
            btn.CheckedChanged += (_, _) => OnPresetToggled(btn, preset, isExclusive, table);
            _pnlPresets.Controls.Add(btn);
        }

        // Sync initial check-state with the current filter (single group, single condition only)
        var cur = BuildFilter();
        if (cur is { Groups.Count: 1 } && cur.Groups[0]?.Conditions is { Count: 1 } curConds)
        {
            var cc = curConds[0];
            _suppressPresetEvents = true;
            try
            {
                foreach (var (button, preset, exclusive) in _presetButtons)
                {
                    if (exclusive) continue;
                    var pc = preset.Filter!.Groups[0].Conditions[0];
                    if (string.Equals(pc.ColumnHeader, cc.ColumnHeader, StringComparison.OrdinalIgnoreCase)
                        && pc.Mode == cc.Mode
                        && pc.Values.All(v => cc.Values.Contains(v, StringComparer.OrdinalIgnoreCase)))
                        button.Checked = true;
                }
            }
            finally { _suppressPresetEvents = false; }
        }
    }

    private static bool IsExclusivePreset(TableFilterPreset preset)
    {
        if (string.Equals(preset.Label, Loc.T("sortDialog.myFocus"), StringComparison.Ordinal)) return true;
        if (preset.Filter is not { IsEmpty: false } f) return true;
        if (f.Groups.Count != 1) return true;
        return f.Groups[0]?.Conditions?.Count != 1;
    }

    private void ClearFilterRows()
    {
        foreach (var r in _filterRows) RemoveControls(_pnlFilterRows, r.All);
        _filterRows.Clear();
    }

    private void OnPresetToggled(CheckBox sender, TableFilterPreset preset, bool isExclusive, SheetTableInfo table)
    {
        if (_suppressPresetEvents) return;

        if (isExclusive)
        {
            if (sender.Checked)
            {
                _suppressPresetEvents = true;
                try { foreach (var p in _presetButtons) if (p.Button != sender) p.Button.Checked = false; }
                finally { _suppressPresetEvents = false; }
                ApplyPreset(preset, table);
            }
            else if (!_presetButtons.Any(p => p.Button.Checked))
            {
                ClearFilterRows();
                RelayoutFilterRows();
            }
            return;
        }

        _suppressPresetEvents = true;
        try { foreach (var p in _presetButtons) if (p.IsExclusive) p.Button.Checked = false; }
        finally { _suppressPresetEvents = false; }

        var conds = _presetButtons
            .Where(p => !p.IsExclusive && p.Button.Checked)
            .Select(p => p.Preset.Filter!.Groups[0].Conditions[0])
            .ToList();
        ClearFilterRows();
        if (conds.Count > 0)
        {
            var merged = conds
                .GroupBy(c => (Header: c.ColumnHeader.ToUpperInvariant(), c.Mode))
                .Select(g => new TableFilterCondition(g.First().ColumnHeader,
                    g.SelectMany(c => c.Values).Distinct(StringComparer.OrdinalIgnoreCase).ToList(), g.Key.Mode));
            foreach (var m in merged)
            {
                if (_filterRows.Count >= MaxFilters) break;
                AddFilterRow(m, false, table);
            }
        }
        RelayoutFilterRows();
    }

    private void ApplyPreset(TableFilterPreset preset, SheetTableInfo table)
    {
        foreach (var r in _filterRows) RemoveControls(_pnlFilterRows, r.All);
        _filterRows.Clear();
        if (preset.Filter is { IsEmpty: false } f)
        {
            for (int g = 0; g < f.Groups.Count; g++)
            {
                var conds = f.Groups[g]?.Conditions;
                if (conds == null) continue;
                for (int c = 0; c < conds.Count; c++)
                    AddFilterRow(conds[c], g > 0 && c == 0, table);
            }
        }
        RelayoutFilterRows();
    }

    // =========================================================================
    // SORT ROWS
    // =========================================================================
    private void AddSortRow(TableSortCriterion? preset)
    {
        var table = CurrentTable();
        if (table == null || _sortRows.Count >= MaxLevels) return;
        var row = new SortRow();

        row.Priority.AutoSize = false;
        row.Priority.Size = new Size(24, 24);
        row.Priority.TextAlign = ContentAlignment.MiddleRight;

        row.Column.DropDownStyle = ComboBoxStyle.DropDownList;
        row.Column.Size = new Size(220, 24);
        foreach (var col in table.Columns)
            if (!TableColumnPolicy.IsColumnRestricted(table.TableName, col.HeaderName)) row.Column.Items.Add(col.HeaderName);
        int ci = preset == null ? -1 : row.Column.FindStringExact(preset.ColumnHeader);
        if (ci < 0 && preset == null && row.Column.Items.Count > 0)
            ci = Math.Min(_sortRows.Count, row.Column.Items.Count - 1);
        row.Column.SelectedIndex = ci;

        row.Direction.DropDownStyle = ComboBoxStyle.DropDownList;
        row.Direction.Size = new Size(178, 24);
        row.Direction.Items.Add(Loc.T("sortDialog.asc"));
        row.Direction.Items.Add(Loc.T("sortDialog.desc"));
        row.Direction.SelectedIndex = preset?.Direction == SortDirection.Descending ? 1 : 0;

        SetupSmall(row.Up, "▲", () => MoveSortRow(row, -1));
        SetupSmall(row.Down, "▼", () => MoveSortRow(row, 1));
        SetupSmall(row.Remove, "✕", () =>
        {
            RemoveControls(_pnlSortRows, row.All);
            _sortRows.Remove(row);
            RelayoutSortRows();
        });

        _sortRows.Add(row);
        _pnlSortRows.Controls.AddRange(row.All);
    }

    private void MoveSortRow(SortRow row, int delta)
    {
        int i = _sortRows.IndexOf(row), j = i + delta;
        if (i < 0 || j < 0 || j >= _sortRows.Count) return;
        (_sortRows[i], _sortRows[j]) = (_sortRows[j], _sortRows[i]);
        RelayoutSortRows();
    }

    private void RelayoutSortRows()
    {
        int y = 8;
        for (int i = 0; i < _sortRows.Count; i++)
        {
            var r = _sortRows[i];
            r.Priority.Text = $"{i + 1}.";
            r.Priority.Location = new Point(6, y);
            r.Column.Location = new Point(34, y);
            r.Direction.Location = new Point(260, y);
            r.Up.Location = new Point(444, y);
            r.Down.Location = new Point(474, y);
            r.Remove.Location = new Point(504, y);
            r.Up.Enabled = i > 0;
            r.Down.Enabled = i < _sortRows.Count - 1;
            r.Remove.Enabled = true;
            y += 32;
        }
        _btnAddSort.Enabled = _sortRows.Count < MaxLevels && CurrentTable() != null;
    }

    // =========================================================================
    // FILTER ROWS
    // =========================================================================
    private void AddFilterRow(TableFilterCondition? preset, bool isOr, SheetTableInfo? tableInfo)
    {
        var table = tableInfo ?? CurrentTable();
        if (table == null || _filterRows.Count >= MaxFilters) return;
        var row = new FilterRow();

        row.Where.Text = Loc.T("sortDialog.where");
        row.Where.AutoSize = false;
        row.Where.Size = new Size(60, 24);
        row.Where.TextAlign = ContentAlignment.MiddleLeft;

        row.Conjunction.DropDownStyle = ComboBoxStyle.DropDownList;
        row.Conjunction.Size = new Size(60, 24);
        row.Conjunction.Items.Add("AND");
        row.Conjunction.Items.Add("OR");
        row.Conjunction.SelectedIndex = isOr ? 1 : 0;

        row.Column.DropDownStyle = ComboBoxStyle.DropDownList;
        row.Column.Size = new Size(150, 24);
        foreach (var col in table.Columns)
            if (!TableColumnPolicy.IsColumnRestricted(table.TableName, col.HeaderName)) row.Column.Items.Add(col.HeaderName);

        row.Mode.DropDownStyle = ComboBoxStyle.DropDownList;
        row.Mode.Size = new Size(100, 24);
        row.Mode.Items.Add(Loc.T("sortDialog.filterEquals"));
        row.Mode.Items.Add(Loc.T("sortDialog.filterContains"));
        row.Mode.SelectedIndex = preset?.Mode == FilterMatchMode.Contains ? 1 : 0;

        row.Value.DropDownStyle = ComboBoxStyle.DropDown;
        row.Value.Size = new Size(220, 24);
        row.Value.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
        row.Value.AutoCompleteSource = AutoCompleteSource.ListItems;

        row.Column.SelectedIndexChanged += (_, _) => PopulateValueItems(row);
        int ci = preset == null ? -1 : row.Column.FindStringExact(preset.ColumnHeader);
        row.Column.SelectedIndex = ci;
        if (preset?.Values != null) row.Value.Text = string.Join(", ", preset.Values);

        SetupSmall(row.Remove, "✕", () =>
        {
            RemoveControls(_pnlFilterRows, row.All);
            _filterRows.Remove(row);
            RelayoutFilterRows();
        });

        _filterRows.Add(row);
        _pnlFilterRows.Controls.AddRange(row.All);
    }

    private void PopulateValueItems(FilterRow row)
    {
        string keepText = row.Value.Text;
        row.Value.BeginUpdate();
        try
        {
            row.Value.Items.Clear();
            string? tableName = CurrentTableName();
            if (row.Column.SelectedItem is not string header || string.IsNullOrWhiteSpace(tableName) || _distinctValuesProvider == null) return;
            if (!_distinctCache.TryGetValue(tableName, out var map))
            {
                try { map = _distinctValuesProvider(tableName) ?? new Dictionary<string, List<string>>(); }
                catch { map = new Dictionary<string, List<string>>(); }
                map = new Dictionary<string, List<string>>(map, StringComparer.OrdinalIgnoreCase);
                _distinctCache[tableName] = map;
            }
            if (map.TryGetValue(header, out var values) && values != null)
                foreach (var v in values) row.Value.Items.Add(v);
        }
        finally
        {
            row.Value.EndUpdate();
            row.Value.Text = keepText;
        }
    }

    private void RelayoutFilterRows()
    {
        int y = 8;
        for (int i = 0; i < _filterRows.Count; i++)
        {
            var r = _filterRows[i];
            r.Where.Visible = i == 0;
            r.Conjunction.Visible = i > 0;
            r.Where.Location = new Point(6, y);
            r.Conjunction.Location = new Point(6, y);
            r.Column.Location = new Point(72, y);
            r.Mode.Location = new Point(228, y);
            r.Value.Location = new Point(334, y);
            r.Remove.Location = new Point(560, y);
            y += 32;
        }
        _btnAddFilter.Enabled = _filterRows.Count < MaxFilters && CurrentTable() != null;
    }

    // =========================================================================
    // HELPERS / APPLY
    // =========================================================================
    private static void SetupSmall(Button b, string text, Action onClick)
    {
        b.Text = text;
        b.Size = new Size(28, 24);
        b.Font = new Font("Segoe UI", 8f);
        b.Click += (_, _) => onClick();
    }

    private static void RemoveControls(Panel panel, IEnumerable<Control> controls)
    {
        foreach (var c in controls)
        {
            panel.Controls.Remove(c);
            c.Dispose();
        }
    }

    private TableFilterSpec? BuildFilter()
    {
        var groups = new List<TableFilterGroup>();
        var current = new List<TableFilterCondition>();
        for (int i = 0; i < _filterRows.Count; i++)
        {
            var r = _filterRows[i];
            if (r.Column.SelectedItem is not string header || string.IsNullOrWhiteSpace(header)) continue;
            var values = (r.Value.Text ?? string.Empty)
                .Split(',')
                .Select(v => v.Trim())
                .Where(v => v.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (values.Count == 0) continue;

            bool isOr = i > 0 && r.Conjunction.SelectedIndex == 1;
            if (isOr && current.Count > 0)
            {
                groups.Add(new TableFilterGroup(current));
                current = new List<TableFilterCondition>();
            }
            current.Add(new TableFilterCondition(header, values,
                r.Mode.SelectedIndex == 1 ? FilterMatchMode.Contains : FilterMatchMode.Equals));
        }
        if (current.Count > 0) groups.Add(new TableFilterGroup(current));
        return groups.Count == 0 ? null : new TableFilterSpec(groups);
    }

    private void ApplyAndClose()
    {
        var criteria = new List<TableSortCriterion>();
        foreach (var r in _sortRows)
        {
            if (r.Column.SelectedItem is not string header || string.IsNullOrWhiteSpace(header)) continue;
            if (criteria.Any(c => string.Equals(c.ColumnHeader, header, StringComparison.OrdinalIgnoreCase))) continue;
            criteria.Add(new TableSortCriterion(header, r.Direction.SelectedIndex == 1 ? SortDirection.Descending : SortDirection.Ascending));
        }
        SelectedTableName = CurrentTableName();
        SelectedCriteria = criteria;
        SelectedFilter = BuildFilter();
        SelectedHiddenColumns = _chkHideColumns.CheckedItems.Cast<object>()
            .Select(o => Convert.ToString(o) ?? string.Empty)
            .Select(s => s.EndsWith(LockedSuffix, StringComparison.Ordinal) ? s[..^LockedSuffix.Length] : s)
            .Where(s => s.Length > 0)
            .ToList();
        DialogResult = DialogResult.OK;
        Close();
    }
}
