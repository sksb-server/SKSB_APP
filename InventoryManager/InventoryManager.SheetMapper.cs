namespace SKSB_App.InventoryManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Validation;

public static class SheetMapper
{
    // =========================================================================
    // 1. SHEETS & TABLES
    // =========================================================================
    public const string MasterTableName = "ItemsTable";
    public const string LocationsTableName = "LocationsTable";
    public const string ToolsTableName = "ToolsTable";
    public const string CheckInsTableName = "CheckInsTable";
    public const string CheckOutsTableName = "CheckOutsTable";

    internal static readonly string[] MasterSheetAliases = { "Items", "Inventory Items", "Inventory", "Catalog" };
    internal static readonly string[] TableNames =
        { MasterTableName, LocationsTableName, ToolsTableName, CheckInsTableName, CheckOutsTableName };

    internal static readonly string[] SummaryAliases = ["Summary", "Stock Summary"];
    internal const string SummaryTableName = "StockSummaryTable";

    private static readonly string[] LocationAliases = { "Locations" };
    private static readonly string[] ToolAliases = { "Tools" };
    private static readonly string[] CheckInAliases = { "Check In", "Check Ins", "CheckIn" };
    private static readonly string[] CheckOutAliases = { "Check Out", "Check Outs", "CheckOut" };

    // =========================================================================
    // 2. EXTRACT + VALIDATE
    // =========================================================================
    public static (InventoryDataset? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings) ExtractInventoryDatasetWithDiagnostics()
    {
        var errors = new List<ValidationIssue>();
        var warnings = new List<ValidationIssue>();

        dynamic xlApp = ExcelDnaUtil.Application;
        object? wb = xlApp.ActiveWorkbook;
        if (wb == null) return (null, errors, warnings);

        var ds = new InventoryDataset
        {
            Items = ReadTable<InventoryItemRecord>(wb, MasterSheetAliases, MasterTableName).Where(r => !string.IsNullOrWhiteSpace(r.ItemCode)).ToList(),
            Locations = ReadTable<InventoryLocationRecord>(wb, LocationAliases, LocationsTableName).Where(r => !string.IsNullOrWhiteSpace(r.LocationCode)).ToList(),
            Tools = ReadTable<InventoryToolRecord>(wb, ToolAliases, ToolsTableName).Where(r => !string.IsNullOrWhiteSpace(r.AssetCode)).ToList(),
            CheckIns = ReadTable<InventoryCheckInRecord>(wb, CheckInAliases, CheckInsTableName)
                .Where(r => !string.IsNullOrWhiteSpace(r.LocationCode) || !string.IsNullOrWhiteSpace(r.ItemCode) || !string.IsNullOrWhiteSpace(r.ToolAssetCode)).ToList(),
            CheckOuts = ReadTable<InventoryCheckOutRecord>(wb, CheckOutAliases, CheckOutsTableName)
                .Where(r => !string.IsNullOrWhiteSpace(r.LocationCode) || !string.IsNullOrWhiteSpace(r.ItemCode) || !string.IsNullOrWhiteSpace(r.ToolAssetCode)).ToList()
        };

        foreach (var l in ds.Locations) l.LocationCode = l.LocationCode.Trim().ToUpperInvariant();
        foreach (var i in ds.Items)
        {
            i.ItemCode = i.ItemCode.Trim().ToUpperInvariant();
            i.DefaultLocationCode = string.IsNullOrWhiteSpace(i.DefaultLocationCode) ? null : i.DefaultLocationCode.Trim().ToUpperInvariant();
        }
        foreach (var t in ds.Tools) t.AssetCode = t.AssetCode.Trim().ToUpperInvariant();
        foreach (var t in ds.CheckIns)
        {
            t.ItemCode = (t.ItemCode ?? string.Empty).Trim().ToUpperInvariant();
            t.ToolAssetCode = (t.ToolAssetCode ?? string.Empty).Trim().ToUpperInvariant();
            t.LocationCode = (t.LocationCode ?? string.Empty).Trim().ToUpperInvariant();
        }
        foreach (var t in ds.CheckOuts)
        {
            t.ItemCode = (t.ItemCode ?? string.Empty).Trim().ToUpperInvariant();
            t.ToolAssetCode = (t.ToolAssetCode ?? string.Empty).Trim().ToUpperInvariant();
            t.LocationCode = (t.LocationCode ?? string.Empty).Trim().ToUpperInvariant();
        }

        static void Issue(ValidationSeverity sev, string sheet, string table, string header, string msg, List<ValidationIssue> into) =>
            into.Add(new ValidationIssue(sev, sheet, table, 0, 0, header, msg));

        foreach (var g in ds.Items.GroupBy(i => i.ItemCode).Where(g => g.Count() > 1))
            Issue(ValidationSeverity.Error, MasterSheetAliases[0], MasterTableName, "Item Code", $"Duplicate Item Code '{g.Key}'.", errors);
        foreach (var g in ds.Locations.GroupBy(l => l.LocationCode).Where(g => g.Count() > 1))
            Issue(ValidationSeverity.Error, LocationAliases[0], LocationsTableName, "Location Code", $"Duplicate Location Code '{g.Key}'.", errors);
        foreach (var g in ds.Tools.GroupBy(t => t.AssetCode).Where(g => g.Count() > 1))
            Issue(ValidationSeverity.Error, ToolAliases[0], ToolsTableName, "Asset Code", $"Duplicate Asset Code '{g.Key}'.", errors);

        var itemCodes = ds.Items.Select(i => i.ItemCode).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var locCodes = ds.Locations.Select(l => l.LocationCode).ToHashSet(StringComparer.OrdinalIgnoreCase);
        void CheckTx(string sheet, string table, string label, long id, string item, string tool, string loc, decimal qty, long? claimId = null)
        {
            if (item.Length == 0 && tool.Length == 0 && claimId.HasValue && claimId.Value > 0)
                Issue(ValidationSeverity.Warning, sheet, table, "Item Code", $"{label} {id} (from Claim #{claimId.Value}) still needs an Item Code or Tool Asset Code.", warnings);
            else if (item.Length == 0 && tool.Length == 0)
                Issue(ValidationSeverity.Error, sheet, table, "Item Code", $"{label} {id} needs an Item Code or Tool Asset Code.", errors);
            else if (loc.Length == 0)
                Issue(ValidationSeverity.Error, sheet, table, "Location Code", $"{label} {id} is missing Location Code.", errors);
            else if (qty <= 0)
                Issue(ValidationSeverity.Error, sheet, table, "Qty", $"{label} {id} must have Qty greater than 0.", errors);
            else if (item.Length > 0 && itemCodes.Count > 0 && !itemCodes.Contains(item))
                Issue(ValidationSeverity.Warning, sheet, table, "Item Code", $"{label} item '{item}' is not in the Items table.", warnings);
            else if (locCodes.Count > 0 && !locCodes.Contains(loc))
                Issue(ValidationSeverity.Warning, sheet, table, "Location Code", $"{label} location '{loc}' is not in the Locations table.", warnings);
        }
        foreach (var t in ds.CheckIns)
            CheckTx(CheckInAliases[0], CheckInsTableName, "Check In", t.CheckInId, t.ItemCode!, t.ToolAssetCode!, t.LocationCode, t.Qty, t.ClaimId);
        foreach (var t in ds.CheckOuts)
            CheckTx(CheckOutAliases[0], CheckOutsTableName, "Check Out", t.CheckOutId, t.ItemCode!, t.ToolAssetCode!, t.LocationCode, t.Qty);

        return (ds, errors, warnings);
    }

    private static List<T> ReadTable<T>(object wb, string[] aliases, string tableName) where T : new()
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wb, aliases, aliases[0]);
            if (ws == null) return new List<T>();
            return TableMapper.ExtractFromTable<T>((object)ws, tableName);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[InventoryManager] Read '{tableName}' failed: {ex.Message}");
            return new List<T>();
        }
    }

    // =========================================================================
    // 3. POPULATE
    // =========================================================================
    public static void PopulateWorksheet(InventoryDataset data)
    {
        data ??= new InventoryDataset();
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;

        using (SheetOperations.Freeze((object?)xlApp))
        {
            PopulateOne((object)wb, MasterSheetAliases, MasterTableName, data.Items);
            PopulateOne((object)wb, LocationAliases, LocationsTableName, data.Locations);
            PopulateOne((object)wb, ToolAliases, ToolsTableName, data.Tools);
            PopulateOne((object)wb, CheckInAliases, CheckInsTableName, data.CheckIns);
            PopulateOne((object)wb, CheckOutAliases, CheckOutsTableName, data.CheckOuts);
            PopulateOne((object)wb, SummaryAliases, SummaryTableName, ComputeStockBalances(data));
        }
    }

    /// <summary>Reads the active workbook's current Items/Locations/Tools/CheckOuts (no validation).</summary>
    internal static InventoryDataset ReadCurrentWorkbookSnapshot()
    {
        var ds = new InventoryDataset();
        dynamic xlApp = ExcelDnaUtil.Application;
        object? wb = xlApp.ActiveWorkbook;
        if (wb == null) return ds;
        ds.Items = ReadTable<InventoryItemRecord>(wb, MasterSheetAliases, MasterTableName).Where(r => !string.IsNullOrWhiteSpace(r.ItemCode)).ToList();
        ds.Locations = ReadTable<InventoryLocationRecord>(wb, LocationAliases, LocationsTableName).Where(r => !string.IsNullOrWhiteSpace(r.LocationCode)).ToList();
        ds.Tools = ReadTable<InventoryToolRecord>(wb, ToolAliases, ToolsTableName).Where(r => !string.IsNullOrWhiteSpace(r.AssetCode)).ToList();
        ds.CheckOuts = ReadTable<InventoryCheckOutRecord>(wb, CheckOutAliases, CheckOutsTableName);
        return ds;
    }

    /// <summary>Recomputes the Stock Summary table from the open workbook's Items/Check In/Check Out tables (no DB).</summary>
    internal static void RefreshStockSummaryFromWorkbook()
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;
        var ds = new InventoryDataset
        {
            Items = ReadTable<InventoryItemRecord>((object)wb, MasterSheetAliases, MasterTableName).Where(r => !string.IsNullOrWhiteSpace(r.ItemCode)).ToList(),
            CheckIns = ReadTable<InventoryCheckInRecord>((object)wb, CheckInAliases, CheckInsTableName),
            CheckOuts = ReadTable<InventoryCheckOutRecord>((object)wb, CheckOutAliases, CheckOutsTableName)
        };
        using (SheetOperations.Freeze((object?)xlApp))
            PopulateOne((object)wb, SummaryAliases, SummaryTableName, ComputeStockBalances(ds));
    }

    /// <summary>Appends draft rows to the Check Out table (not saved to the database). Returns rows appended.</summary>
    internal static int AppendCheckOuts(List<InventoryCheckOutRecord> newRows)
        => AppendCheckOuts(newRows, null, out _);

    /// <summary>
    /// Appends to the workbook whose FullName/Name matches <paramref name="targetWorkbookFullName"/> (captured before an async scan).
    /// Returns -1 with <paramref name="error"/> set when that workbook is no longer open; never falls back to ActiveWorkbook in that case.
    /// </summary>
    internal static int AppendCheckOuts(List<InventoryCheckOutRecord> newRows, string? targetWorkbookFullName, out string? error)
    {
        error = null;
        if (newRows == null || newRows.Count == 0) return 0;
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = null;
        if (string.IsNullOrWhiteSpace(targetWorkbookFullName))
        {
            wb = xlApp.ActiveWorkbook;
        }
        else
        {
            foreach (dynamic candidate in xlApp.Workbooks)
            {
                string full = string.Empty, name = string.Empty;
                try { full = (string?)candidate.FullName ?? string.Empty; name = (string?)candidate.Name ?? string.Empty; } catch { }
                if (string.Equals(full, targetWorkbookFullName, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(name, targetWorkbookFullName, StringComparison.OrdinalIgnoreCase))
                {
                    wb = candidate;
                    break;
                }
            }
            if (wb == null)
            {
                error = $"The Inventory workbook '{Path.GetFileName(targetWorkbookFullName)}' used for the scan is no longer open.";
                return -1;
            }
        }
        if (wb == null) return 0;

        var combined = ReadTable<InventoryCheckOutRecord>((object)wb, CheckOutAliases, CheckOutsTableName);
        combined.AddRange(newRows);
        using (SheetOperations.Freeze((object?)xlApp))
            PopulateOne((object)wb, CheckOutAliases, CheckOutsTableName, combined);
        return newRows.Count;
    }

    private static void PopulateOne<T>(object wb, string[] aliases, string tableName, List<T> rows)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wb, aliases, aliases[0]);
            if (ws == null) return; // sheet absent in this template: skip gracefully
            TableMapper.PopulateTableSafe<T>((object)ws, tableName, rows);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[InventoryManager] Populate '{tableName}' failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 4. STOCK BALANCES (computed, not persisted)
    // =========================================================================
    public static List<InventoryStockBalanceRow> ComputeStockBalances(InventoryDataset dataset)
    {
        var items = (dataset?.Items ?? new List<InventoryItemRecord>())
            .Where(i => !string.IsNullOrWhiteSpace(i.ItemCode))
            .GroupBy(i => i.ItemCode.Trim().ToUpperInvariant())
            .ToDictionary(g => g.Key, g => g.OrderByDescending(i => i.IsActive).First());

        var moves = (dataset?.CheckIns ?? new List<InventoryCheckInRecord>())
            .Select(t => (t.ItemCode, t.LocationCode, Delta: Math.Abs(t.Qty)))
            .Concat((dataset?.CheckOuts ?? new List<InventoryCheckOutRecord>())
                .Select(t => (t.ItemCode, t.LocationCode, Delta: -Math.Abs(t.Qty))));

        var validMoves = moves
            .Where(t => !string.IsNullOrWhiteSpace(t.ItemCode) && !string.IsNullOrWhiteSpace(t.LocationCode))
            .ToList();

        InventoryStockBalanceRow Build(string code, string loc, decimal qty)
        {
            items.TryGetValue(code, out var item);
            decimal cost = item?.StandardCost ?? 0m;
            decimal reorder = item?.ReorderLevel ?? 0m;
            return new InventoryStockBalanceRow
            {
                ItemCode = code,
                ItemName = item?.ItemName ?? string.Empty,
                Category = item?.Category ?? string.Empty,
                Uom = item?.Uom ?? string.Empty,
                LocationCode = loc,
                BinLocation = item != null ? InventoryLocationFormatter.FormatBinLocation(item.StorageRoom, item.ShelfCode, item.ShelfRow, item.ShelfCol) : string.Empty,
                QtyOnHand = qty,
                StandardCost = cost,
                StockValue = Math.Round(qty * cost, 2),
                ReorderLevel = reorder,
                IsLowStock = qty < 0m || (item != null && reorder > 0m && qty <= reorder)
            };
        }

        var rows = validMoves
            .GroupBy(t => (Item: t.ItemCode!.Trim().ToUpperInvariant(), Loc: t.LocationCode.Trim().ToUpperInvariant()))
            .Select(g => Build(g.Key.Item, g.Key.Loc, g.Sum(t => t.Delta)))
            .ToList();

        // Active items with no movement rows still appear as 0-qty rows.
        var moved = new HashSet<string>(rows.Select(r => r.ItemCode), StringComparer.Ordinal);
        foreach (var kv in items)
        {
            if (!kv.Value.IsActive || moved.Contains(kv.Key)) continue;
            string loc = string.IsNullOrWhiteSpace(kv.Value.DefaultLocationCode) ? string.Empty : kv.Value.DefaultLocationCode.Trim().ToUpperInvariant();
            rows.Add(Build(kv.Key, loc, 0m));
        }

        return rows
            .OrderBy(r => r.ItemCode, StringComparer.Ordinal).ThenBy(r => r.LocationCode, StringComparer.Ordinal)
            .ToList();
    }
}
