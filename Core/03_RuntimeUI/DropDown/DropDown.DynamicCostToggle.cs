namespace SKSB_App.Core.RuntimeUI.DropDown;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>Declarative settings for one manager's dynamic-cost tally dropdown.</summary>
public sealed class DynamicCostConfig
{
    /// <summary>Canonical table name -> ordered component headers.</summary>
    public required IReadOnlyDictionary<string, string[]> ComponentsByTable { get; init; }

    /// <summary>Alias table name -> canonical table name (canonical names resolve to themselves).</summary>
    public IReadOnlyDictionary<string, string>? Aliases { get; init; }

    /// <summary>Header of the column that is tallied and recalculated (e.g. "Total Cost").</summary>
    public required string CostHeader { get; init; }

    /// <summary>Other columns re-evaluated after the cost column (e.g. "Profit / Margin").</summary>
    public string[] DependentHeaders { get; init; } = Array.Empty<string>();

    /// <summary>Row-presence key column header for a canonical table (null = no key column).</summary>
    public Func<string, string?>? KeyHeaderFor { get; init; }

    /// <summary>Custom expression for a component (null = default "[Component]").</summary>
    public Func<string, string?>? ComponentExpression { get; init; }

    /// <summary>Formats the status-bar summary from the active components (default: joined by " + ").</summary>
    public Func<IReadOnlyList<string>, string>? SummaryFormatter { get; init; }

    /// <summary>True when the workbook belongs to the owning module.</summary>
    public required Func<dynamic, bool> IsModuleWorkbook { get; init; }

    /// <summary>When true, Unregister() also calls <see cref="CustomDropdowns.Clear"/>.</summary>
    public bool ClearAllDropdownsOnUnregister { get; init; }
}

/// <summary>Shared dynamic-cost tally dropdown: toggle state, dropdown builder, expression builder and bulk recalculator.</summary>
public sealed class DynamicCostToggleController
{
    // =========================================================================
    // 1. CONSTANTS & STATE
    // =========================================================================
    private const string NullDash = "\u2014";

    private readonly DynamicCostConfig _cfg;
    private readonly Dictionary<string, string> _canonical = new(StringComparer.OrdinalIgnoreCase);
    private readonly object _stateLock = new();
    private readonly Dictionary<string, HashSet<string>> _selectedByTable = new(StringComparer.OrdinalIgnoreCase);

    public DynamicCostToggleController(DynamicCostConfig cfg)
    {
        _cfg = cfg;
        foreach (var name in cfg.ComponentsByTable.Keys) _canonical[name] = name;
        if (cfg.Aliases != null)
            foreach (var kv in cfg.Aliases) _canonical[kv.Key] = kv.Value;
    }

    private string? Canonicalize(string tableName) =>
        _canonical.TryGetValue(tableName, out var c) ? c : null;

    /// <summary>Copy of the currently selected components for a table, or null when none were registered.</summary>
    public HashSet<string>? GetSelectedSnapshot(string canonicalTable)
    {
        lock (_stateLock)
        {
            return _selectedByTable.TryGetValue(canonicalTable, out var s)
                ? new HashSet<string>(s, StringComparer.OrdinalIgnoreCase)
                : null;
        }
    }

    // =========================================================================
    // 2. LIFECYCLE REGISTRATION
    // =========================================================================
    public void Register()
    {
        lock (_stateLock)
        {
            foreach (var kv in _cfg.ComponentsByTable)
                _selectedByTable[kv.Key] = new HashSet<string>(kv.Value, StringComparer.OrdinalIgnoreCase);
        }

        foreach (var table in _cfg.ComponentsByTable.Keys)
            RuleCalculator.ClearColumnExpressionOverrides(table);
        CustomDropdowns.Register(AppliesTo, Build, allowOnLockedCell: true);
    }

    public void Unregister()
    {
        if (_cfg.ClearAllDropdownsOnUnregister) CustomDropdowns.Clear();
        foreach (var table in _cfg.ComponentsByTable.Keys)
            RuleCalculator.ClearColumnExpressionOverrides(table);
    }

    // =========================================================================
    // 3. CUSTOM DROPDOWN PROVIDER
    // =========================================================================
    private bool AppliesTo(dynamic singleCell)
    {
        if (SheetOperations.IsTemplateEditMode) return false;

        try
        {
            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }
            if (table == null) return false;

            string tableName = table.Name?.ToString() ?? string.Empty;
            if (Canonicalize(tableName) == null) return false;

            if (!Commands.IsInsideTableDataBody(singleCell, table)) return false;

            dynamic ws = singleCell.Worksheet;
            int headerRow = (int)table.HeaderRowRange.Row;
            int col = (int)singleCell.Column;
            string header = ws.Cells[headerRow, col].Value2?.ToString()?.Trim() ?? string.Empty;
            if (!string.Equals(header, _cfg.CostHeader, StringComparison.OrdinalIgnoreCase))
                return false;

            dynamic wb = ws.Parent;
            if (SheetOperations.IsMasterTemplateFile(wb)) return false;

            return _cfg.IsModuleWorkbook(wb);
        }
        catch
        {
            return false;
        }
    }

    private CustomDropdownResult? Build(dynamic singleCell)
    {
        try
        {
            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }
            if (table == null) return null;

            string? canonical = Canonicalize(table.Name?.ToString() ?? string.Empty);
            if (canonical == null) return null;
            string[] components = _cfg.ComponentsByTable[canonical];

            string[] activeSnapshot;
            lock (_stateLock)
            {
                var selected = GetOrCreateSelected(canonical, components);
                activeSnapshot = components.Where(selected.Contains).ToArray();
            }

            var options = new List<DropdownOption>(components.Length);
            for (int i = 0; i < components.Length; i++)
            {
                options.Add(new DropdownOption
                {
                    Display = components[i],
                    Raw = components[i],
                    Section = i,
                    IsValid = true
                });
            }

            return new CustomDropdownResult(
                options,
                (cell, opt) => OnToggle(cell, canonical, opt.Raw),
                IsMultiSelect: true,
                InitialChecked: activeSnapshot,
                AllowOnLockedCell: true);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[DynamicCostToggle] Build failed", ex);
            return null;
        }
    }

    private HashSet<string> GetOrCreateSelected(string canonical, string[] components)
    {
        if (!_selectedByTable.TryGetValue(canonical, out var selected))
        {
            selected = new HashSet<string>(components, StringComparer.OrdinalIgnoreCase);
            _selectedByTable[canonical] = selected;
        }
        return selected;
    }

    // =========================================================================
    // 4. TOGGLE & BULK TABLE RECALCULATION
    // =========================================================================
    private void OnToggle(dynamic cell, string canonical, string component)
    {
        if (string.IsNullOrWhiteSpace(component)) return;
        string[] components = _cfg.ComponentsByTable[canonical];

        List<string> active;
        lock (_stateLock)
        {
            var selected = GetOrCreateSelected(canonical, components);
            if (!selected.Remove(component)) selected.Add(component);
            active = components.Where(selected.Contains).ToList();
        }

        string? expr = active.Count == components.Length
            ? null
            : active.Count == 0
                ? "0"
                : string.Join(" + ", active.Select(c => _cfg.ComponentExpression?.Invoke(c) ?? $"[{c}]"));

        RuleCalculator.SetColumnExpressionOverride(canonical, _cfg.CostHeader, expr);
        RecalculateTable(cell, canonical);

        string summary = active.Count == 0
            ? "None (0)"
            : _cfg.SummaryFormatter?.Invoke(active) ?? string.Join(" + ", active);
        SheetOperations.ShowStatusConfirmation($"{_cfg.CostHeader} tally ({canonical}): {summary}");
    }

    private void RecalculateTable(dynamic cell, string canonical)
    {
        try
        {
            using var _ = SheetOperations.Freeze();

            dynamic? table = null;
            try { table = cell.ListObject; } catch { }
            if (table == null) return;

            dynamic? body = null;
            try { body = table.DataBodyRange; } catch { }
            if (body == null) return;

            int rowCount = (int)body.Rows.Count;
            int colCount = (int)table.ListColumns.Count;
            if (rowCount <= 0 || colCount <= 0) return;

            object[,] hdrRaw = TableMapper.GetRange2DValues(table.HeaderRowRange, 1, colCount);
            int hdrRowLb = hdrRaw.GetLowerBound(0);
            int hdrColLb = hdrRaw.GetLowerBound(1);
            var colHeaders = new string[colCount + 1];
            for (int c = 1; c <= colCount; c++)
                colHeaders[c] = hdrRaw[hdrRowLb, hdrColLb + c - 1]?.ToString()?.Trim() ?? string.Empty;

            int costCol = FindColumnByHeader(colHeaders, _cfg.CostHeader);
            if (costCol < 1) return;

            PropertyRuleDescriptor? costRule = RuleRegistry.GetRule(canonical, _cfg.CostHeader);
            if (costRule == null) return;

            // Dependent columns (e.g. Profit / Margin): found by header; written only when a rule exists.
            var excluded = new HashSet<int> { costCol };
            var depCols = new List<(int Col, PropertyRuleDescriptor Rule)>();
            foreach (var depHeader in _cfg.DependentHeaders)
            {
                int depCol = FindColumnByHeader(colHeaders, depHeader);
                if (depCol < 1) continue;
                excluded.Add(depCol);
                PropertyRuleDescriptor? depRule = RuleRegistry.GetRule(canonical, depHeader);
                if (depRule != null) depCols.Add((depCol, depRule));
            }

            string? keyHeader = _cfg.KeyHeaderFor?.Invoke(canonical);
            int keyCol = keyHeader == null ? -1 : FindColumnByHeader(colHeaders, keyHeader);

            object[,] bodyData = TableMapper.GetRange2DValues(body, rowCount, colCount);
            int rowLb = bodyData.GetLowerBound(0);
            int colLb = bodyData.GetLowerBound(1);

            var costOut = new object?[rowCount, 1];
            var depOut = depCols.Select(_ => new object?[rowCount, 1]).ToArray();
            var rawObjects = new object?[colCount + 1];

            for (int r = 1; r <= rowCount; r++)
            {
                int srcR = rowLb + r - 1;
                for (int c = 1; c <= colCount; c++)
                    rawObjects[c] = bodyData[srcR, colLb + c - 1];

                bool isPopulated = (keyCol >= 1 && HasNonBlankText(rawObjects[keyCol]))
                    || HasAnyUserData(rawObjects, colCount, excluded);

                if (!isPopulated)
                {
                    costOut[r - 1, 0] = rawObjects[costCol];
                    for (int d = 0; d < depCols.Count; d++)
                        depOut[d][r - 1, 0] = rawObjects[depCols[d].Col];
                    continue;
                }

                decimal? costVal = RuleCalculator.EvaluateColumnRule(costRule, colHeaders, rawObjects, _ => 0m);
                object costCellVal = costVal.HasValue ? (double)costVal.Value : NullDash;
                rawObjects[costCol] = costCellVal;
                costOut[r - 1, 0] = costCellVal;

                for (int d = 0; d < depCols.Count; d++)
                {
                    decimal? v = RuleCalculator.EvaluateColumnRule(depCols[d].Rule, colHeaders, rawObjects, _ => 0m);
                    depOut[d][r - 1, 0] = v.HasValue ? (double)v.Value : NullDash;
                }
            }

            table.ListColumns[costCol].DataBodyRange.Value2 = costOut;
            for (int d = 0; d < depCols.Count; d++)
                table.ListColumns[depCols[d].Col].DataBodyRange.Value2 = depOut[d];
            try { RuleRegistry.ApplyColumnHeaderNote(table.HeaderRowRange.Cells[1, costCol], costRule); } catch { }
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[DynamicCostToggle] RecalculateTable({canonical}) failed", ex);
        }
    }

    // =========================================================================
    // 5. HELPERS
    // =========================================================================
    private static int FindColumnByHeader(string[] headers, string target)
    {
        string normTarget = TableMapper.NormalizeHeader(target);
        for (int c = 1; c < headers.Length; c++)
        {
            if (string.Equals(headers[c], target, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(TableMapper.NormalizeHeader(headers[c]), normTarget, StringComparison.OrdinalIgnoreCase))
                return c;
        }
        return -1;
    }

    private static bool HasNonBlankText(object? value)
    {
        if (value == null) return false;
        string s = value.ToString()?.Trim() ?? string.Empty;
        return s.Length > 0 && s != NullDash;
    }

    private static bool HasAnyUserData(object?[] rawObjects, int colCount, HashSet<int> excluded)
    {
        for (int c = 1; c <= colCount; c++)
        {
            if (excluded.Contains(c)) continue;
            if (HasNonBlankText(rawObjects[c])) return true;
        }
        return false;
    }
}
