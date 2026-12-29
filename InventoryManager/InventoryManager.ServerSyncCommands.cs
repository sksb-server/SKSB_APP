namespace SKSB_App.InventoryManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookSave.Storage;

internal static class ServerSyncCommands
{
    private const string Module = "InventoryManager";

    // =========================================================================
    // 1. LOAD (server first; offline snapshot fallback)
    // =========================================================================
    internal static InventoryDataset FetchInventoryDataset()
    {
        if (ServerEnvironment.IsOnline)
        {
            var ds = ServerDispatcher.LoadInventoryDataset(out string err);
            if (string.IsNullOrEmpty(err))
            {
                SetBaseline(BuildFingerprints(ds));
                try { OfflineSnapshot.SaveOfflineSnapshot(ds); }
                catch (Exception ex) { AppLogger.Warn($"[{Module}] Offline snapshot write failed: {ex.Message}"); }
                return ds;
            }
            AppLogger.Warn($"[{Module}] Server load failed, using offline snapshot: {err}");
        }
        return OfflineSnapshot.Load<InventoryDataset>() ?? new InventoryDataset();
    }

    // =========================================================================
    // 2. SAVE
    // =========================================================================
    internal static bool SaveInventory(InventoryDataset dataset, out string errorMessage)
    {
        using (PostgreSqlService.UseAuditSource("Inventory Manager"))
            return ServerDispatcher.SaveInventoryDataset(dataset, out errorMessage);
    }

    internal static void SaveInventoryOffline(InventoryDataset dataset) =>
        OfflineSnapshot.SaveOfflineSnapshot(dataset ?? new InventoryDataset());

    // =========================================================================
    // 3. MULTI-USER ROW-DELTA CONFLICT CHECK
    // =========================================================================
    private static readonly object BaselineLock = new();
    private static Dictionary<string, string> _baseline = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, string> _lastServerByKey = new(StringComparer.OrdinalIgnoreCase);

    private static readonly Dictionary<string, string> KeyHeaders = new(StringComparer.OrdinalIgnoreCase)
    {
        [SheetMapper.LocationsTableName] = "Location Code",
        [SheetMapper.MasterTableName] = "Item Code",
        [SheetMapper.ToolsTableName] = "Asset Code",
        [SheetMapper.CheckInsTableName] = "Check In ID",
        [SheetMapper.CheckOutsTableName] = "Check Out ID"
    };

    private static string U(string? s) => RowDelta.NormUpperKey(s);

    private static Dictionary<string, string> BuildFingerprints(InventoryDataset? d)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (d == null) return map;

        foreach (var x in d.Locations.Where(x => !string.IsNullOrWhiteSpace(x.LocationCode)))
            map[$"{SheetMapper.LocationsTableName}|{U(x.LocationCode)}"] = RowDelta.JoinFields(
                RowDelta.Norm(x.LocationName), RowDelta.Norm(x.LocationType), U(x.ProjectID), RowDelta.Norm(x.OwnerCompanyId),
                RowDelta.Norm(x.IsActive), RowDelta.Norm(x.Remarks));

        foreach (var x in d.Items.Where(x => !string.IsNullOrWhiteSpace(x.ItemCode)))
            map[$"{SheetMapper.MasterTableName}|{U(x.ItemCode)}"] = RowDelta.JoinFields(
                RowDelta.Norm(x.ItemName), RowDelta.Norm(x.Category), RowDelta.Norm(x.ItemType), RowDelta.Norm(x.TaxCode), RowDelta.Norm(x.Uom), RowDelta.Norm(x.StandardCost),
                RowDelta.Norm(x.ReorderLevel), U(x.DefaultLocationCode), RowDelta.Norm(x.SqlItemCode),
                RowDelta.Norm(x.StorageRoom), RowDelta.Norm(x.ShelfCode), RowDelta.Norm(x.ShelfRow), RowDelta.Norm(x.ShelfCol),
                RowDelta.Norm(x.IsActive), RowDelta.Norm(x.Remarks));

        foreach (var x in d.Tools.Where(x => !string.IsNullOrWhiteSpace(x.AssetCode)))
            map[$"{SheetMapper.ToolsTableName}|{U(x.AssetCode)}"] = RowDelta.JoinFields(
                RowDelta.Norm(x.ToolName), RowDelta.Norm(x.Category), RowDelta.Norm(x.Brand), RowDelta.Norm(x.Model),
                RowDelta.Norm(x.SerialNo), RowDelta.Norm(x.PurchaseDate), RowDelta.Norm(x.PurchasePrice),
                RowDelta.Norm((long?)x.ExpectedUses), RowDelta.Norm(x.CostPerUse), RowDelta.Norm(x.OwnerCompanyId),
                U(x.CurrentLocationCode), RowDelta.Norm(x.AssignedStaffId), RowDelta.Norm(x.Status),
                RowDelta.Norm(x.StorageRoom), RowDelta.Norm(x.ShelfCode), RowDelta.Norm(x.ShelfRow), RowDelta.Norm(x.ShelfCol),
                RowDelta.Norm(x.Remarks));

        foreach (var x in d.CheckIns.Where(x => x.CheckInId > 0))
            map[$"{SheetMapper.CheckInsTableName}|{x.CheckInId}"] = RowDelta.JoinFields(
                RowDelta.Norm(x.TxDate), RowDelta.Norm(x.Reason), U(x.ItemCode), U(x.ToolAssetCode), U(x.LocationCode), RowDelta.Norm(x.Qty),
                RowDelta.Norm(x.UnitCost), RowDelta.Norm(x.TotalCost), U(x.ProjectID), U(x.VehiclePlate),
                RowDelta.Norm(x.StaffId), RowDelta.Norm(x.CompanyId), RowDelta.Norm(x.ReferenceNo), RowDelta.Norm(x.ClaimId),
                RowDelta.Norm(x.Remarks));

        foreach (var x in d.CheckOuts.Where(x => x.CheckOutId > 0))
            map[$"{SheetMapper.CheckOutsTableName}|{x.CheckOutId}"] = RowDelta.JoinFields(
                RowDelta.Norm(x.TxDate), RowDelta.Norm(x.Reason), U(x.ItemCode), U(x.ToolAssetCode), U(x.LocationCode), RowDelta.Norm(x.Qty),
                RowDelta.Norm(x.UnitCost), RowDelta.Norm(x.TotalCost), U(x.ProjectID), U(x.VehiclePlate),
                RowDelta.Norm(x.StaffId), RowDelta.Norm(x.CompanyId), RowDelta.Norm(x.ReferenceNo), RowDelta.Norm(x.Remarks));

        return map;
    }

    private static void SetBaseline(Dictionary<string, string> map)
    {
        lock (BaselineLock) _baseline = new Dictionary<string, string>(map, StringComparer.OrdinalIgnoreCase);
    }

    internal static bool SaveInventoryWithDelta(InventoryDataset dataset, bool forceOverwrite, out string errorMessage, out List<ConcurrencyConflict> conflicts)
    {
        conflicts = new List<ConcurrencyConflict>();
        var localMap = BuildFingerprints(dataset);

        Dictionary<string, string> baseline;
        lock (BaselineLock) baseline = new Dictionary<string, string>(_baseline, StringComparer.OrdinalIgnoreCase);

        if (!forceOverwrite && ServerEnvironment.IsOnline && baseline.Count > 0)
        {
            var serverDs = ServerDispatcher.LoadInventoryDataset(out string loadErr);
            if (string.IsNullOrEmpty(loadErr))
            {
                var serverMap = BuildFingerprints(serverDs);
                foreach (var (key, localFp) in localMap)
                {
                    if (!baseline.TryGetValue(key, out var baseFp) || !serverMap.TryGetValue(key, out var serverFp)) continue;
                    if (localFp == baseFp || serverFp == baseFp || localFp == serverFp) continue;

                    int sep = key.IndexOf('|');
                    string table = key[..sep], rawKey = key[(sep + 1)..];
                    KeyHeaders.TryGetValue(table, out var header);
                    conflicts.Add(new ConcurrencyConflict(
                        TableName: table,
                        RecordKey: rawKey,
                        Description: $"{table} '{rawKey}' was changed by another user since this workbook was loaded.",
                        ExpectedUpdatedAt: null,
                        CurrentServerUpdatedAt: null,
                        ExcelTableName: table,
                        KeyColumnHeader: header ?? string.Empty,
                        RawKeyValue: rawKey));
                }

                if (conflicts.Count > 0)
                {
                    lock (BaselineLock) _lastServerByKey = serverMap;
                    errorMessage = $"{conflicts.Count} conflicting row(s) detected. Review conflicts before saving.";
                    return false;
                }
            }
            else AppLogger.Warn($"[{Module}] Conflict pre-check skipped (server load failed): {loadErr}");
        }

        bool ok = SaveInventory(dataset, out errorMessage);
        if (ok)
        {
            var reloaded = ServerDispatcher.LoadInventoryDataset(out string reloadErr);
            SetBaseline(string.IsNullOrEmpty(reloadErr) ? BuildFingerprints(reloaded) : localMap);
        }
        return ok;
    }

    internal static void AcceptServerConflictBaselines(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        if (conflicts == null || conflicts.Count == 0) return;
        lock (BaselineLock)
        {
            foreach (var c in conflicts)
            {
                string key = $"{c.ExcelTableName}|{c.RawKeyValue}";
                if (_lastServerByKey.TryGetValue(key, out var fp)) _baseline[key] = fp;
            }
        }
    }
}
