namespace SKSB_App.VehicleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

internal static class DynamicCostToggle
{
    // =========================================================================
    // 1. CONSTANTS & STATE
    // =========================================================================
    private const string TotalCostHeader = "Total Cost";
    private const string InsuranceClaimHeader = "Insurance Claim";
    private const string VehiclePlateHeader = "Vehicle Plate";
    private const string DateHeader = "Date";
    private const string SummaryTableName = "VehicleSummaryTable";
    private const string SummaryTableLegacyName = "AllVehiclesTable12";
    private const string NullDash = "—";
    private const string ClaimExpr = "IF([Insurance Claim] > 0, -[Insurance Claim], null)";

    private static readonly string[] Components =
    {
        "Fuel Cost", "Service Cost", "Maintenance Cost", "Insurance Cost",
        "Permit Cost", "Road Tax and Inspection Cost", OtherClaimHeader, InsuranceClaimHeader
    };

    private const string OtherClaimHeader = "Other Claim Cost";

    private static readonly object StateLock = new();
    private static readonly Dictionary<string, HashSet<string>> SelectedByTable = new(StringComparer.OrdinalIgnoreCase);

    private static string? Canonicalize(string tableName)
    {
        if (string.Equals(tableName, SheetMapper.MasterTableName, StringComparison.OrdinalIgnoreCase))
            return SheetMapper.MasterTableName;
        if (string.Equals(tableName, SummaryTableName, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(tableName, SummaryTableLegacyName, StringComparison.OrdinalIgnoreCase))
            return SummaryTableName;
        return null;
    }

    // =========================================================================
    // 2. LIFECYCLE REGISTRATION
    // =========================================================================
    internal static void Register()
    {
        lock (StateLock)
        {
            SelectedByTable[SheetMapper.MasterTableName] = new HashSet<string>(Components, StringComparer.OrdinalIgnoreCase);
            SelectedByTable[SummaryTableName] = new HashSet<string>(Components, StringComparer.OrdinalIgnoreCase);
        }

        RuleCalculator.ClearColumnExpressionOverrides(SheetMapper.MasterTableName);
        RuleCalculator.ClearColumnExpressionOverrides(SummaryTableName);
        CustomDropdowns.Register(AppliesTo, Build, allowOnLockedCell: true);
    }

    internal static void Unregister()
    {
        RuleCalculator.ClearColumnExpressionOverrides(SheetMapper.MasterTableName);
        RuleCalculator.ClearColumnExpressionOverrides(SummaryTableName);
    }

    // =========================================================================
    // 3. CUSTOM DROPDOWN PROVIDER
    // =========================================================================
    private static bool AppliesTo(dynamic singleCell)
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
            if (!string.Equals(header, TotalCostHeader, StringComparison.OrdinalIgnoreCase))
                return false;

            dynamic wb = ws.Parent;
            if (SheetOperations.IsMasterTemplateFile(wb)) return false;

            return SheetOperations.IsModuleWorkbook(wb, Events.VehicleSyncDescriptor);
        }
        catch
        {
            return false;
        }
    }

    private static CustomDropdownResult? Build(dynamic singleCell)
    {
        try
        {
            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }
            if (table == null) return null;

            string? canonical = Canonicalize(table.Name?.ToString() ?? string.Empty);
            if (canonical == null) return null;

            string[] activeSnapshot;
            lock (StateLock)
            {
                if (!SelectedByTable.TryGetValue(canonical, out var selected))
                {
                    selected = new HashSet<string>(Components, StringComparer.OrdinalIgnoreCase);
                    SelectedByTable[canonical] = selected;
                }
                activeSnapshot = Components.Where(selected.Contains).ToArray();
            }

            var options = new List<DropdownOption>(Components.Length);
            for (int i = 0; i < Components.Length; i++)
            {
                options.Add(new DropdownOption
                {
                    Display = Components[i],
                    Raw = Components[i],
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

    // =========================================================================
    // 4. TOGGLE & BULK TABLE RECALCULATION
    // =========================================================================
    private static void OnToggle(dynamic cell, string canonicalTableName, string component)
    {
        if (string.IsNullOrWhiteSpace(component)) return;

        List<string> active;
        lock (StateLock)
        {
            if (!SelectedByTable.TryGetValue(canonicalTableName, out var selected))
            {
                selected = new HashSet<string>(Components, StringComparer.OrdinalIgnoreCase);
                SelectedByTable[canonicalTableName] = selected;
            }

            if (!selected.Remove(component)) selected.Add(component);
            active = Components.Where(selected.Contains).ToList();
        }

        string? expr = active.Count == Components.Length
            ? null
            : active.Count == 0
                ? "0"
                : string.Join(" + ", active.Select(c =>
                    c.Equals(InsuranceClaimHeader, StringComparison.OrdinalIgnoreCase) ? ClaimExpr : $"[{c}]"));

        RuleCalculator.SetColumnExpressionOverride(canonicalTableName, TotalCostHeader, expr);
        RecalculateTable(cell, canonicalTableName);

        var additive = active.Where(c => !c.Equals(InsuranceClaimHeader, StringComparison.OrdinalIgnoreCase)).ToList();
        bool hasClaim = active.Count > additive.Count;
        string summary;
        if (active.Count == 0) summary = "None (0)";
        else
        {
            summary = string.Join(" + ", additive);
            if (hasClaim) summary += additive.Count > 0 ? " - Insurance Claim" : "-Insurance Claim";
        }
        SheetOperations.ShowStatusConfirmation($"Total Cost tally ({canonicalTableName}): {summary}");
    }

    private static void RecalculateTable(dynamic cell, string canonicalTableName)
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

            int costCol = FindColumnByHeader(colHeaders, TotalCostHeader);
            if (costCol < 1) return;

            PropertyRuleDescriptor? costRule = RuleRegistry.GetRule(canonicalTableName, TotalCostHeader);
            if (costRule == null) return;

            string keyHeader = canonicalTableName == SummaryTableName ? DateHeader : VehiclePlateHeader;
            int keyCol = FindColumnByHeader(colHeaders, keyHeader);

            object[,] bodyData = TableMapper.GetRange2DValues(body, rowCount, colCount);
            int rowLb = bodyData.GetLowerBound(0);
            int colLb = bodyData.GetLowerBound(1);

            var costOut = new object?[rowCount, 1];
            var rawObjects = new object?[colCount + 1];

            for (int r = 1; r <= rowCount; r++)
            {
                int srcR = rowLb + r - 1;
                for (int c = 1; c <= colCount; c++)
                    rawObjects[c] = bodyData[srcR, colLb + c - 1];

                bool isPopulated = (keyCol >= 1 && HasNonBlankText(rawObjects[keyCol]))
                    || HasAnyUserData(rawObjects, colCount, costCol);

                if (!isPopulated)
                {
                    costOut[r - 1, 0] = rawObjects[costCol];
                    continue;
                }

                decimal? costVal = RuleCalculator.EvaluateColumnRule(costRule, colHeaders, rawObjects, _ => 0m);
                costOut[r - 1, 0] = costVal.HasValue ? (double)costVal.Value : NullDash;
            }

            table.ListColumns[costCol].DataBodyRange.Value2 = costOut;
            try { RuleRegistry.ApplyColumnHeaderNote(table.HeaderRowRange.Cells[1, costCol], costRule); } catch { }
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[DynamicCostToggle] RecalculateTable({canonicalTableName}) failed", ex);
        }
    }

    // =========================================================================
    // 5. SUMMARY ROW OVERRIDE
    // =========================================================================
    internal static void ApplySummaryOverride(List<VehicleSummaryRow> rows)
    {
        HashSet<string> sel;
        lock (StateLock)
        {
            if (!SelectedByTable.TryGetValue(SummaryTableName, out var selected)) return;
            sel = new HashSet<string>(selected, StringComparer.OrdinalIgnoreCase);
        }

        if (Components.All(sel.Contains)) return;

        if (sel.Count == 0)
        {
            foreach (var row in rows) row.TotalCost = 0m;
            return;
        }

        bool fuel = sel.Contains("Fuel Cost"), service = sel.Contains("Service Cost"),
             maint = sel.Contains("Maintenance Cost"), ins = sel.Contains("Insurance Cost"),
             permit = sel.Contains("Permit Cost"), road = sel.Contains("Road Tax and Inspection Cost"),
             other = sel.Contains(OtherClaimHeader), claim = sel.Contains(InsuranceClaimHeader);

        foreach (var row in rows)
        {
            decimal? total = null;
            void Add(bool on, decimal? v)
            {
                if (on && v.HasValue) total = (total ?? 0m) + v.Value;
            }

            Add(fuel, row.FuelCost);
            Add(service, row.ServiceCost);
            Add(maint, row.MaintenanceCost);
            Add(ins, row.InsuranceCost);
            Add(permit, row.PermitCost);
            Add(road, row.RoadTaxAndInspectionCost);
            Add(other, row.OtherClaimCost);
            if (claim && row.InsuranceClaimAmount is > 0m)
                total = (total ?? 0m) - row.InsuranceClaimAmount.Value;

            row.TotalCost = total;
        }
    }

    // =========================================================================
    // 6. HELPERS
    // =========================================================================
    private static int FindColumnByHeader(string[] headers, string target)
    {
        string normTarget = NormalizeHeader(target);
        for (int c = 1; c < headers.Length; c++)
        {
            if (string.Equals(headers[c], target, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(NormalizeHeader(headers[c]), normTarget, StringComparison.OrdinalIgnoreCase))
                return c;
        }
        return -1;
    }

    private static string NormalizeHeader(string text)
    {
        if (string.IsNullOrEmpty(text)) return string.Empty;
        Span<char> buf = stackalloc char[text.Length];
        int len = 0;
        foreach (char ch in text)
        {
            if (char.IsLetterOrDigit(ch)) buf[len++] = char.ToUpperInvariant(ch);
        }
        return new string(buf[..len]);
    }

    private static bool HasNonBlankText(object? value)
    {
        if (value == null) return false;
        string s = value.ToString()?.Trim() ?? string.Empty;
        return s.Length > 0 && s != NullDash;
    }

    private static bool HasAnyUserData(object?[] rawObjects, int colCount, int costCol)
    {
        for (int c = 1; c <= colCount; c++)
        {
            if (c == costCol) continue;
            if (HasNonBlankText(rawObjects[c])) return true;
        }
        return false;
    }
}
