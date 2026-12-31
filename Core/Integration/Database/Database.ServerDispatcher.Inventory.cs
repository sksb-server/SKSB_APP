namespace SKSB_App.Core.Integration.Database;

using System.Data;
using Dapper;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Types;

/// <summary>A BRKT-named project file eligible for AI extraction.</summary>
public sealed class BrktProjectFileRow
{
    public long FileId { get; set; }
    public string ProjectId { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public string RelativePath { get; set; } = string.Empty;
    public DateOnly? ProjectStartDate { get; set; }
    public long? CompanyId { get; set; }
}

public static partial class ServerDispatcher
{
    /// <summary>One selectable inventory item or tool for claim tagging.</summary>
    public sealed class InventoryLookupEntry
    {
        public string Code { get; init; } = "";
        public string Name { get; init; } = "";
        public bool IsTool { get; init; }
    }

    // =========================================================================
    // 1. INVENTORY SCHEMA (idempotent; mirrors Schema/inventory_schema.sql)
    // =========================================================================

    public const string PendingClaimLocationCode = "UNASSIGNED";
    internal static readonly string[] InventoryQualifyingGlCodes = { "610-000", "903-000", "934-000" };
    private static readonly HashSet<string> InventoryQualifyingGlCodeSet = new(InventoryQualifyingGlCodes, StringComparer.OrdinalIgnoreCase);

    private static volatile bool _inventorySchemaEnsured;
    private static readonly object _inventorySchemaLock = new();

    private const string SqlEnsureInventorySchema = @"
CREATE TABLE IF NOT EXISTS inventory_locations (
    location_code    VARCHAR(40)  PRIMARY KEY,
    location_name    VARCHAR(160) NOT NULL,
    location_type    VARCHAR(24)  NOT NULL DEFAULT 'Store',
    project_id       VARCHAR(80)  NULL,
    owner_company_id BIGINT       NULL,
    is_active        BOOLEAN      NOT NULL DEFAULT TRUE,
    remarks          TEXT         NOT NULL DEFAULT '',
    created_at       TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at       TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS inventory_items (
    item_code             VARCHAR(60)   PRIMARY KEY,
    item_name             VARCHAR(240)  NOT NULL,
    category              VARCHAR(40)   NOT NULL DEFAULT 'Other',
    item_type             VARCHAR(20)   NOT NULL DEFAULT 'Part',
    tax_code              VARCHAR(32)   NOT NULL DEFAULT '',
    uom                   VARCHAR(24)   NOT NULL DEFAULT 'PCS',
    standard_cost         NUMERIC(14,4) NOT NULL DEFAULT 0,
    reorder_level         NUMERIC(14,4) NOT NULL DEFAULT 0,
    default_location_code VARCHAR(40)   NULL REFERENCES inventory_locations(location_code),
    sql_item_code         VARCHAR(120)  NOT NULL DEFAULT '',
    is_active             BOOLEAN       NOT NULL DEFAULT TRUE,
    remarks               TEXT          NOT NULL DEFAULT '',
    created_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS inventory_tools (
    asset_code            VARCHAR(60)   PRIMARY KEY,
    tool_name             VARCHAR(240)  NOT NULL,
    category              VARCHAR(40)   NOT NULL DEFAULT 'Other',
    brand                 VARCHAR(120)  NOT NULL DEFAULT '',
    model                 VARCHAR(120)  NOT NULL DEFAULT '',
    serial_no             VARCHAR(120)  NOT NULL DEFAULT '',
    purchase_date         DATE          NULL,
    purchase_price        NUMERIC(14,2) NOT NULL DEFAULT 0,
    expected_uses         INT           NULL,
    cost_per_use          NUMERIC(14,2) NOT NULL DEFAULT 0,
    owner_company_id      BIGINT        NULL,
    current_location_code VARCHAR(40)   NULL REFERENCES inventory_locations(location_code),
    assigned_staff_id     BIGINT        NULL,
    status                VARCHAR(24)   NOT NULL DEFAULT 'Available',
    remarks               TEXT          NOT NULL DEFAULT '',
    created_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS inventory_transactions (
    tx_id           BIGSERIAL     PRIMARY KEY,
    tx_date         DATE          NOT NULL,
    tx_type         VARCHAR(24)   NOT NULL,
    item_code       VARCHAR(60)   NULL REFERENCES inventory_items(item_code),
    location_code   VARCHAR(40)   NOT NULL REFERENCES inventory_locations(location_code),
    qty_change      NUMERIC(14,4) NOT NULL,
    unit_cost       NUMERIC(14,4) NOT NULL DEFAULT 0,
    total_cost      NUMERIC(14,2) NOT NULL DEFAULT 0,
    project_id      VARCHAR(80)   NULL,
    tool_asset_code VARCHAR(60)   NULL REFERENCES inventory_tools(asset_code),
    vehicle_plate   VARCHAR(32)   NOT NULL DEFAULT '',
    staff_id        BIGINT        NULL,
    company_id      BIGINT        NULL,
    reference_no    VARCHAR(80)   NOT NULL DEFAULT '',
    claim_id        BIGINT        NULL,
    remarks         TEXT          NOT NULL DEFAULT '',
    created_at      TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at      TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);
ALTER TABLE inventory_transactions ALTER COLUMN item_code DROP NOT NULL;
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_item_location ON inventory_transactions (item_code, location_code);
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_tx_date       ON inventory_transactions (tx_date);
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_project_id    ON inventory_transactions (project_id);
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_tool_asset    ON inventory_transactions (tool_asset_code);
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_claim_id      ON inventory_transactions (claim_id) WHERE claim_id IS NOT NULL;
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS item_type    VARCHAR(20) NOT NULL DEFAULT 'Part';
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS tax_code     VARCHAR(32) NOT NULL DEFAULT '';
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS storage_room VARCHAR(60) NOT NULL DEFAULT '';
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS shelf_code   VARCHAR(40) NOT NULL DEFAULT '';
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS shelf_row    VARCHAR(20) NOT NULL DEFAULT '';
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS shelf_col    VARCHAR(20) NOT NULL DEFAULT '';
ALTER TABLE inventory_tools ADD COLUMN IF NOT EXISTS storage_room VARCHAR(60) NOT NULL DEFAULT '';
ALTER TABLE inventory_tools ADD COLUMN IF NOT EXISTS shelf_code   VARCHAR(40) NOT NULL DEFAULT '';
ALTER TABLE inventory_tools ADD COLUMN IF NOT EXISTS shelf_row    VARCHAR(20) NOT NULL DEFAULT '';
ALTER TABLE inventory_tools ADD COLUMN IF NOT EXISTS shelf_col    VARCHAR(20) NOT NULL DEFAULT '';";

    /// <summary>Runs the idempotent inventory DDL once per process on the supplied connection.</summary>
    public static void EnsureInventorySchema(IDbConnection conn, IDbTransaction? trans = null)
    {
        if (_inventorySchemaEnsured) return;
        lock (_inventorySchemaLock)
        {
            if (_inventorySchemaEnsured) return;
            try
            {
                if (IsSchemaAtVersion(conn, trans, InventorySchemaKey, InventorySchemaVersion))
                {
                    _inventorySchemaEnsured = true;
                    return;
                }
                IDbTransaction? own = trans == null ? conn.BeginTransaction() : null;
                var tx = trans ?? own!;
                try
                {
                    conn.Execute(SqlEnsureInventorySchema, transaction: tx);
                    RecordSchemaVersion(conn, tx, InventorySchemaKey, InventorySchemaVersion);
                    own?.Commit();
                }
                finally { own?.Dispose(); }
                _inventorySchemaEnsured = true;
            }
            catch (Exception ex)
            {
                AppLogger.Error("[ServerDispatcher.Inventory] EnsureInventorySchema failed.", ex);
                throw;
            }
        }
    }

    // =========================================================================
    // 2. LOAD
    // =========================================================================

    private static DateOnly InvDate(object? v) => v is DateTime d ? DateOnly.FromDateTime(d) : DateOnly.MinValue;
    private static DateOnly? InvDateN(object? v) => v is DateTime d ? DateOnly.FromDateTime(d) : null;
    private static string InvStr(object? v) => v is null or DBNull ? string.Empty : v.ToString() ?? string.Empty;
    private static string? InvStrN(object? v) => v is null or DBNull ? null : v.ToString();
    private static long? InvLongN(object? v) => v is null or DBNull ? null : Convert.ToInt64(v);
    private static int? InvIntN(object? v) => v is null or DBNull ? null : Convert.ToInt32(v);
    private static decimal InvDec(object? v) => v is null or DBNull ? 0m : Convert.ToDecimal(v);

    private static string SummarizeClaimFiles(List<string> names)
    {
        var named = names.Where(n => !string.IsNullOrWhiteSpace(n)).ToList();
        return names.Count switch
        {
            0 => string.Empty,
            1 => named.Count == 1 ? named[0] : "1 file",
            2 => named.Count == 2 ? $"{named[0]}, {named[1]}" : "2 files",
            _ => named.Count > 0 ? $"{names.Count} files ({named[0]}, ...)" : $"{names.Count} files"
        };
    }

    public static InventoryDataset LoadInventoryDataset(out string error)
    {
        error = string.Empty;
        var ds = new InventoryDataset();
        try
        {
            Db.ExecuteInTransaction((conn, trans) =>
            {
                EnsureInventorySchema(conn, trans);

                foreach (var r in conn.Query("SELECT * FROM inventory_locations ORDER BY location_code;", transaction: trans))
                {
                    var m = (IDictionary<string, object>)r;
                    ds.Locations.Add(new InventoryLocationRecord
                    {
                        LocationCode = InvStr(m["location_code"]), LocationName = InvStr(m["location_name"]),
                        LocationType = InvStr(m["location_type"]), ProjectID = InvStrN(m["project_id"]),
                        OwnerCompanyId = InvLongN(m["owner_company_id"]), IsActive = (bool)m["is_active"],
                        Remarks = InvStr(m["remarks"])
                    });
                }
                foreach (var r in conn.Query("SELECT * FROM inventory_items ORDER BY category, item_code;", transaction: trans))
                {
                    var m = (IDictionary<string, object>)r;
                    ds.Items.Add(new InventoryItemRecord
                    {
                        ItemCode = InvStr(m["item_code"]), ItemName = InvStr(m["item_name"]), Category = InvStr(m["category"]),
                        ItemType = m.ContainsKey("item_type") && !string.IsNullOrWhiteSpace(InvStr(m["item_type"])) ? InvStr(m["item_type"]) : InventoryItemTypes.Part,
                        TaxCode = m.ContainsKey("tax_code") ? InvStr(m["tax_code"]) : string.Empty,
                        Uom = InvStr(m["uom"]), StandardCost = InvDec(m["standard_cost"]), ReorderLevel = InvDec(m["reorder_level"]),
                        DefaultLocationCode = InvStrN(m["default_location_code"]),
                        StorageRoom = InvStr(m["storage_room"]), ShelfCode = InvStr(m["shelf_code"]),
                        ShelfRow = InvStr(m["shelf_row"]), ShelfCol = InvStr(m["shelf_col"]), SqlItemCode = InvStr(m["sql_item_code"]),
                        IsActive = (bool)m["is_active"], Remarks = InvStr(m["remarks"])
                    });
                }
                foreach (var r in conn.Query("SELECT * FROM inventory_tools ORDER BY asset_code;", transaction: trans))
                {
                    var m = (IDictionary<string, object>)r;
                    ds.Tools.Add(new InventoryToolRecord
                    {
                        AssetCode = InvStr(m["asset_code"]), ToolName = InvStr(m["tool_name"]), Category = InvStr(m["category"]),
                        Brand = InvStr(m["brand"]), Model = InvStr(m["model"]), SerialNo = InvStr(m["serial_no"]),
                        PurchaseDate = InvDateN(m["purchase_date"]), PurchasePrice = InvDec(m["purchase_price"]),
                        ExpectedUses = InvIntN(m["expected_uses"]), CostPerUse = InvDec(m["cost_per_use"]),
                        OwnerCompanyId = InvLongN(m["owner_company_id"]), CurrentLocationCode = InvStrN(m["current_location_code"]),
                        StorageRoom = InvStr(m["storage_room"]), ShelfCode = InvStr(m["shelf_code"]),
                        ShelfRow = InvStr(m["shelf_row"]), ShelfCol = InvStr(m["shelf_col"]),
                        AssignedStaffId = InvLongN(m["assigned_staff_id"]), Status = InvStr(m["status"]), Remarks = InvStr(m["remarks"])
                    });
                }
                foreach (var r in conn.Query("SELECT * FROM inventory_transactions ORDER BY tx_date, tx_id;", transaction: trans))
                {
                    var m = (IDictionary<string, object>)r;
                    var txId = Convert.ToInt64(m["tx_id"]);
                    var txDate = InvDate(m["tx_date"]);
                    var txType = InvStr(m["tx_type"]).Trim().ToUpperInvariant();
                    var itemCode = InvStrN(m["item_code"]);
                    var qtyChange = InvDec(m["qty_change"]);
                    var isOut = InventoryTxTypes.OutTypes.Contains(txType)
                        || (!InventoryTxTypes.InTypes.Contains(txType) && qtyChange < 0);
                    if (isOut)
                    {
                        ds.CheckOuts.Add(new InventoryCheckOutRecord
                        {
                            CheckOutId = txId, TxDate = txDate, ItemCode = itemCode, ToolAssetCode = InvStrN(m["tool_asset_code"]),
                            LocationCode = InvStr(m["location_code"]), Qty = Math.Abs(qtyChange), UnitCost = InvDec(m["unit_cost"]),
                            TotalCost = InvDec(m["total_cost"]), Reason = InventoryTxTypes.ToCheckOutReason(txType),
                            ProjectID = InvStrN(m["project_id"]), StaffId = InvLongN(m["staff_id"]), VehiclePlate = InvStr(m["vehicle_plate"]),
                            CompanyId = InvLongN(m["company_id"]), ReferenceNo = InvStr(m["reference_no"]), Remarks = InvStr(m["remarks"])
                        });
                    }
                    else
                    {
                        ds.CheckIns.Add(new InventoryCheckInRecord
                        {
                            CheckInId = txId, TxDate = txDate, ItemCode = itemCode, ToolAssetCode = InvStrN(m["tool_asset_code"]),
                            LocationCode = InvStr(m["location_code"]), Qty = Math.Abs(qtyChange), UnitCost = InvDec(m["unit_cost"]),
                            TotalCost = InvDec(m["total_cost"]), Reason = InventoryTxTypes.ToCheckInReason(txType),
                            ProjectID = InvStrN(m["project_id"]), StaffId = InvLongN(m["staff_id"]), VehiclePlate = InvStr(m["vehicle_plate"]),
                            CompanyId = InvLongN(m["company_id"]), ReferenceNo = InvStr(m["reference_no"]),
                            ClaimId = InvLongN(m["claim_id"]), Remarks = InvStr(m["remarks"])
                        });
                    }
                }

                // Display-only claim file summary; failures must never fail the load.
                var claimIds = ds.CheckIns.Where(c => c.ClaimId is > 0).Select(c => c.ClaimId!.Value).Distinct().ToArray();
                if (claimIds.Length > 0)
                {
                    try
                    {
                        var files = new Dictionary<long, List<string>>();
                        foreach (var f in conn.Query("SELECT claim_id, file_name FROM public.claim_files WHERE claim_id = ANY(@ClaimIds) ORDER BY claim_id, sort_order, file_id;", new { ClaimIds = claimIds }, trans))
                        {
                            var fm = (IDictionary<string, object>)f;
                            var cid = Convert.ToInt64(fm["claim_id"]);
                            if (!files.TryGetValue(cid, out var list)) files[cid] = list = new List<string>();
                            list.Add(InvStr(fm["file_name"]).Trim());
                        }
                        foreach (var c in ds.CheckIns)
                            if (c.ClaimId is > 0 && files.TryGetValue(c.ClaimId.Value, out var names))
                                c.ClaimFiles = SummarizeClaimFiles(names);
                    }
                    catch (Exception ex)
                    {
                        AppLogger.Warn($"[ServerDispatcher.Inventory] Claim file summary skipped: {ex.Message}");
                    }
                }

                // Display-only Photo summary from public.inventory_files; table may not exist yet -> never fail the load.
                // SAVEPOINT keeps the outer transaction alive if the table is missing.
                conn.Execute("SAVEPOINT inv_photo_sum;", transaction: trans);
                try
                {
                    var photos =new Dictionary<(string Type, string Id), List<string>>();
                    foreach (var f in conn.Query("SELECT entity_type, entity_id, COALESCE(NULLIF(display_name, ''), original_name) AS file_name FROM public.inventory_files WHERE NOT is_deleted ORDER BY uploaded_at DESC, file_id DESC;", transaction: trans))
                    {
                        var fm = (IDictionary<string, object>)f;
                        var key = (InvStr(fm["entity_type"]).Trim().ToLowerInvariant(), InvStr(fm["entity_id"]).Trim().ToUpperInvariant());
                        if (!photos.TryGetValue(key, out var list)) photos[key] = list = new List<string>();
                        list.Add(InvStr(fm["file_name"]).Trim());
                    }
                    if (photos.Count > 0)
                    {
                        string PhotoOf(string type, string? id) =>
                            !string.IsNullOrWhiteSpace(id) && photos.TryGetValue((type, id.Trim().ToUpperInvariant()), out var n)
                                ? SummarizeClaimFiles(n) : string.Empty;
                        foreach (var i in ds.Items) i.Photo = PhotoOf("item", i.ItemCode);
                        foreach (var t in ds.Tools) t.Photo = PhotoOf("tool", t.AssetCode);
                        foreach (var c in ds.CheckIns) if (c.CheckInId > 0) c.Photo = PhotoOf("tx", c.CheckInId.ToString(System.Globalization.CultureInfo.InvariantCulture));
                        foreach (var c in ds.CheckOuts) if (c.CheckOutId > 0) c.Photo = PhotoOf("tx", c.CheckOutId.ToString(System.Globalization.CultureInfo.InvariantCulture));
                    }
                }
                catch (Exception ex)
                {
                    try { conn.Execute("ROLLBACK TO SAVEPOINT inv_photo_sum;", transaction: trans); } catch { }
                    AppLogger.Warn($"[ServerDispatcher.Inventory] Photo summary skipped: {ex.Message}");
                }
            });
        }
        catch (Exception ex)
        {
            error = ex.Message;
            AppLogger.Error("[ServerDispatcher.Inventory] LoadInventoryDataset failed.", ex);
            return new InventoryDataset();
        }
        return ds;
    }

    // =========================================================================
    // 3. SAVE (upsert-only; never deletes omitted rows)
    // =========================================================================

    private static string? InvKey(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim().ToUpperInvariant();
    private static DateTime? InvDt(DateOnly? d) => d?.ToDateTime(TimeOnly.MinValue);

    public static bool SaveInventoryDataset(InventoryDataset dataset, out string error)
    {
        error = string.Empty;
        if (dataset == null) { error = "No inventory data supplied."; return false; }
        try
        {
            Db.ExecuteInTransaction((conn, trans) =>
            {
                EnsureInventorySchema(conn, trans);

                var locs = dataset.Locations.Where(x => !string.IsNullOrWhiteSpace(x.LocationCode)).Select(x => new
                {
                    LocationCode = InvKey(x.LocationCode), LocationName = (x.LocationName ?? "").Trim(),
                    LocationType = string.IsNullOrWhiteSpace(x.LocationType) ? InventoryLocationTypes.Store : x.LocationType.Trim(),
                    ProjectId = InvKey(x.ProjectID), x.OwnerCompanyId, x.IsActive, Remarks = x.Remarks ?? ""
                }).ToList();
                if (locs.Count > 0) conn.Execute(@"
INSERT INTO inventory_locations (location_code, location_name, location_type, project_id, owner_company_id, is_active, remarks)
VALUES (@LocationCode, @LocationName, @LocationType, @ProjectId, @OwnerCompanyId, @IsActive, @Remarks)
ON CONFLICT (location_code) DO UPDATE SET
    location_name = EXCLUDED.location_name, location_type = EXCLUDED.location_type, project_id = EXCLUDED.project_id,
    owner_company_id = EXCLUDED.owner_company_id, is_active = EXCLUDED.is_active, remarks = EXCLUDED.remarks,
    updated_at = CURRENT_TIMESTAMP;", locs, trans);

                var items = dataset.Items.Where(x => !string.IsNullOrWhiteSpace(x.ItemCode)).Select(x => new
                {
                    ItemCode = InvKey(x.ItemCode), ItemName = (x.ItemName ?? "").Trim(), Category = string.IsNullOrWhiteSpace(x.Category) ? "Other" : x.Category.Trim(),
                    ItemType = string.Equals((x.ItemType ?? "").Trim(), "Material", StringComparison.OrdinalIgnoreCase) ? "Material" : "Part",
                    TaxCode = (x.TaxCode ?? "").Trim().ToUpperInvariant(),
                    Uom = string.IsNullOrWhiteSpace(x.Uom) ? "PCS" : x.Uom.Trim(), x.StandardCost, x.ReorderLevel,
                    DefaultLocationCode = InvKey(x.DefaultLocationCode),
                    StorageRoom = (x.StorageRoom ?? "").Trim(), ShelfCode = (x.ShelfCode ?? "").Trim(),
                    ShelfRow = (x.ShelfRow ?? "").Trim(), ShelfCol = (x.ShelfCol ?? "").Trim(), SqlItemCode = x.SqlItemCode ?? "", x.IsActive, Remarks = x.Remarks ?? ""
                }).ToList();
                if (items.Count > 0) conn.Execute(@"
INSERT INTO inventory_items (item_code, item_name, category, item_type, tax_code, uom, standard_cost, reorder_level, default_location_code, storage_room, shelf_code, shelf_row, shelf_col, sql_item_code, is_active, remarks)
VALUES (@ItemCode, @ItemName, @Category, @ItemType, @TaxCode, @Uom, @StandardCost, @ReorderLevel, @DefaultLocationCode, @StorageRoom, @ShelfCode, @ShelfRow, @ShelfCol, @SqlItemCode, @IsActive, @Remarks)
ON CONFLICT (item_code) DO UPDATE SET
    storage_room = EXCLUDED.storage_room, shelf_code = EXCLUDED.shelf_code, shelf_row = EXCLUDED.shelf_row, shelf_col = EXCLUDED.shelf_col,
    item_name = EXCLUDED.item_name, category = EXCLUDED.category, item_type = EXCLUDED.item_type, tax_code = EXCLUDED.tax_code, uom = EXCLUDED.uom, standard_cost = EXCLUDED.standard_cost,
    reorder_level = EXCLUDED.reorder_level, default_location_code = EXCLUDED.default_location_code,
    sql_item_code = EXCLUDED.sql_item_code, is_active = EXCLUDED.is_active, remarks = EXCLUDED.remarks,
    updated_at = CURRENT_TIMESTAMP;", items, trans);

                var tools = dataset.Tools.Where(x => !string.IsNullOrWhiteSpace(x.AssetCode)).Select(x => new
                {
                    AssetCode = InvKey(x.AssetCode), ToolName = (x.ToolName ?? "").Trim(), Category = string.IsNullOrWhiteSpace(x.Category) ? "Other" : x.Category.Trim(),
                    Brand = x.Brand ?? "", Model = x.Model ?? "", SerialNo = x.SerialNo ?? "", PurchaseDate = InvDt(x.PurchaseDate),
                    x.PurchasePrice, x.ExpectedUses, x.CostPerUse, x.OwnerCompanyId, CurrentLocationCode = InvKey(x.CurrentLocationCode),
                    StorageRoom = (x.StorageRoom ?? "").Trim(), ShelfCode = (x.ShelfCode ?? "").Trim(),
                    ShelfRow = (x.ShelfRow ?? "").Trim(), ShelfCol = (x.ShelfCol ?? "").Trim(),
                    x.AssignedStaffId, Status = string.IsNullOrWhiteSpace(x.Status) ? InventoryToolStatuses.Available : x.Status.Trim(), Remarks = x.Remarks ?? ""
                }).ToList();
                if (tools.Count > 0) conn.Execute(@"
INSERT INTO inventory_tools (asset_code, tool_name, category, brand, model, serial_no, purchase_date, purchase_price, expected_uses, cost_per_use,
                             owner_company_id, current_location_code, storage_room, shelf_code, shelf_row, shelf_col, assigned_staff_id, status, remarks)
VALUES (@AssetCode, @ToolName, @Category, @Brand, @Model, @SerialNo, @PurchaseDate, @PurchasePrice, @ExpectedUses, @CostPerUse,
        @OwnerCompanyId, @CurrentLocationCode, @StorageRoom, @ShelfCode, @ShelfRow, @ShelfCol, @AssignedStaffId, @Status, @Remarks)
ON CONFLICT (asset_code) DO UPDATE SET
    storage_room = EXCLUDED.storage_room, shelf_code = EXCLUDED.shelf_code, shelf_row = EXCLUDED.shelf_row, shelf_col = EXCLUDED.shelf_col,
    tool_name = EXCLUDED.tool_name, category = EXCLUDED.category, brand = EXCLUDED.brand, model = EXCLUDED.model,
    serial_no = EXCLUDED.serial_no, purchase_date = EXCLUDED.purchase_date, purchase_price = EXCLUDED.purchase_price,
    expected_uses = EXCLUDED.expected_uses, cost_per_use = EXCLUDED.cost_per_use, owner_company_id = EXCLUDED.owner_company_id,
    current_location_code = EXCLUDED.current_location_code, assigned_staff_id = EXCLUDED.assigned_staff_id,
    status = EXCLUDED.status, remarks = EXCLUDED.remarks, updated_at = CURRENT_TIMESTAMP;", tools, trans);

                const string txCols = "tx_date, tx_type, item_code, location_code, qty_change, unit_cost, total_cost, project_id, tool_asset_code, vehicle_plate, staff_id, company_id, reference_no, claim_id, remarks";
                const string txVals = "@TxDate, @TxType, @ItemCode, @LocationCode, @QtyChange, @UnitCost, @TotalCost, @ProjectId, @ToolAssetCode, @VehiclePlate, @StaffId, @CompanyId, @ReferenceNo, @ClaimId, @Remarks";
                var txIn = dataset.CheckIns
                    .Where(x => !string.IsNullOrWhiteSpace(x.LocationCode) && (!string.IsNullOrWhiteSpace(x.ItemCode) || !string.IsNullOrWhiteSpace(x.ToolAssetCode)))
                    .Select(x => new
                    {
                        TxId = x.CheckInId, TxDate = InvDt(x.TxDate), TxType = InventoryTxTypes.FromCheckInReason(x.Reason),
                        ItemCode = InvKey(x.ItemCode), LocationCode = InvKey(x.LocationCode), QtyChange = Math.Abs(x.Qty), x.UnitCost,
                        TotalCost = x.TotalCost == 0 ? Math.Round(Math.Abs(x.Qty) * x.UnitCost, 2) : x.TotalCost,
                        ProjectId = InvKey(x.ProjectID), ToolAssetCode = InvKey(x.ToolAssetCode), VehiclePlate = (x.VehiclePlate ?? "").Trim().ToUpperInvariant(),
                        x.StaffId, x.CompanyId, ReferenceNo = x.ReferenceNo ?? "", ClaimId = x.ClaimId, Remarks = x.Remarks ?? ""
                    });
                var txOut = dataset.CheckOuts
                    .Where(x => !string.IsNullOrWhiteSpace(x.LocationCode) && (!string.IsNullOrWhiteSpace(x.ItemCode) || !string.IsNullOrWhiteSpace(x.ToolAssetCode)))
                    .Select(x => new
                    {
                        TxId = x.CheckOutId, TxDate = InvDt(x.TxDate), TxType = InventoryTxTypes.FromCheckOutReason(x.Reason),
                        ItemCode = InvKey(x.ItemCode), LocationCode = InvKey(x.LocationCode), QtyChange = -Math.Abs(x.Qty), x.UnitCost,
                        TotalCost = x.TotalCost == 0 ? Math.Round(Math.Abs(x.Qty) * x.UnitCost, 2) : x.TotalCost,
                        ProjectId = InvKey(x.ProjectID), ToolAssetCode = InvKey(x.ToolAssetCode), VehiclePlate = (x.VehiclePlate ?? "").Trim().ToUpperInvariant(),
                        x.StaffId, x.CompanyId, ReferenceNo = x.ReferenceNo ?? "", ClaimId = (long?)null, Remarks = x.Remarks ?? ""
                    });
                var txs = txIn.Concat(txOut).ToList();
                var txNew = txs.Where(x => x.TxId <= 0).ToList();
                var txOld = txs.Where(x => x.TxId > 0).ToList();
                if (txNew.Count > 0) conn.Execute($"INSERT INTO inventory_transactions ({txCols}) VALUES ({txVals});", txNew, trans);
                if (txOld.Count > 0) conn.Execute($@"
INSERT INTO inventory_transactions (tx_id, {txCols}) VALUES (@TxId, {txVals})
ON CONFLICT (tx_id) DO UPDATE SET
    tx_date = EXCLUDED.tx_date, tx_type = EXCLUDED.tx_type, item_code = EXCLUDED.item_code, location_code = EXCLUDED.location_code,
    qty_change = EXCLUDED.qty_change, unit_cost = EXCLUDED.unit_cost, total_cost = EXCLUDED.total_cost, project_id = EXCLUDED.project_id,
    tool_asset_code = EXCLUDED.tool_asset_code, vehicle_plate = EXCLUDED.vehicle_plate, staff_id = EXCLUDED.staff_id,
    company_id = EXCLUDED.company_id, reference_no = EXCLUDED.reference_no, claim_id = EXCLUDED.claim_id,
    remarks = EXCLUDED.remarks, updated_at = CURRENT_TIMESTAMP;", txOld, trans);
                conn.Execute("SELECT setval(pg_get_serial_sequence('inventory_transactions','tx_id'), COALESCE((SELECT MAX(tx_id) FROM inventory_transactions), 1), (SELECT COUNT(*) > 0 FROM inventory_transactions));", transaction: trans);

            });
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            AppLogger.Error("[ServerDispatcher.Inventory] SaveInventoryDataset failed.", ex);
            return false;
        }
    }

    // =========================================================================
    // 4. CLAIM -> INVENTORY STUB (best-effort, idempotent)
    // =========================================================================

    internal static bool IsInventoryQualifyingClaim(ClaimRecord c, IReadOnlyList<VehicleGlAccountRecord>? vehicleGl)
    {
        if (c.ClaimId <= 0) return false;
        if (NormalizeClaimDirection(c.Direction) != ClaimDirections.Out) return false;
        var status = c.Status.ToString();
        bool settled = (c.IsApproved && !string.Equals(status, "Rejected", StringComparison.OrdinalIgnoreCase))
            || string.Equals(status, "Approved", StringComparison.OrdinalIgnoreCase)
            || string.Equals(status, "Paid", StringComparison.OrdinalIgnoreCase)
            || string.Equals(status, "Settled", StringComparison.OrdinalIgnoreCase);
        if (!settled) return false;

        var typeCode = ResolveClaimTypeCode(c, vehicleGl);
        var parent = ResolveParentGlCode(typeCode, vehicleGl);
        foreach (var code in new[] { c.ResolvedGlCode, typeCode, parent })
            if (!string.IsNullOrWhiteSpace(code) && InventoryQualifyingGlCodeSet.Contains(code.Trim())) return true;
        return false;
    }

    /// <summary>Per-project inventory consumption (parts, materials, tools) from inventory_transactions; empty when schema is not applied.</summary>
    public static Dictionary<string, (decimal PartsCost, decimal MaterialsCost, decimal ToolCost, string PartsUsed, string MaterialsUsed)> FetchProjectInventoryCosts()
    {
        var result = new Dictionary<string, (decimal PartsCost, decimal MaterialsCost, decimal ToolCost, string PartsUsed, string MaterialsUsed)>(StringComparer.OrdinalIgnoreCase);
        Db.ExecuteInTransaction((conn, trans) =>
        {
            var reg = conn.ExecuteScalar<string?>("SELECT to_regclass('public.inventory_transactions')::text", transaction: trans);
            if (string.IsNullOrWhiteSpace(reg)) return;
            var itemsReg = conn.ExecuteScalar<string?>("SELECT to_regclass('public.inventory_items')::text", transaction: trans);
            string itemJoin = string.IsNullOrWhiteSpace(itemsReg)
                ? "LEFT JOIN (SELECT NULL::text AS item_code, NULL::text AS item_name, NULL::text AS uom, 'Part'::text AS item_type WHERE false) i ON false"
                : "LEFT JOIN public.inventory_items i ON UPPER(TRIM(i.item_code)) = UPPER(TRIM(t.item_code))";
            foreach (var r in conn.Query($@"
SELECT UPPER(TRIM(t.project_id)) AS project_id,
       COALESCE(SUM(CASE
           WHEN (t.tool_asset_code IS NULL OR TRIM(t.tool_asset_code) = '')
                AND t.item_code IS NOT NULL AND TRIM(t.item_code) <> ''
                AND t.tx_type IN ('OUT', 'DISPOSE', 'ADJUST_OUT')
                AND UPPER(TRIM(COALESCE(i.item_type, ''))) <> 'MATERIAL'
           THEN t.total_cost ELSE 0 END), 0) AS parts_cost,
       COALESCE(SUM(CASE
           WHEN (t.tool_asset_code IS NULL OR TRIM(t.tool_asset_code) = '')
                AND t.item_code IS NOT NULL AND TRIM(t.item_code) <> ''
                AND t.tx_type IN ('OUT', 'DISPOSE', 'ADJUST_OUT')
                AND UPPER(TRIM(COALESCE(i.item_type, ''))) = 'MATERIAL'
           THEN t.total_cost ELSE 0 END), 0) AS materials_cost,
       COALESCE(SUM(CASE
           WHEN t.tool_asset_code IS NOT NULL AND TRIM(t.tool_asset_code) <> ''
                AND t.tx_type IN ('ISSUE_TOOL', 'OUT', 'DISPOSE', 'ADJUST_OUT')
           THEN t.total_cost ELSE 0 END), 0) AS tool_cost
FROM inventory_transactions t
{itemJoin}
WHERE t.project_id IS NOT NULL AND TRIM(t.project_id) <> ''
GROUP BY UPPER(TRIM(t.project_id));", transaction: trans))
            {
                string key = ServerSyncHelper.ColumnText((object)r, "project_id");
                if (key.Length == 0) continue;
                result[key] = (ServerSyncHelper.Dec(ServerSyncHelper.Col((object)r, "parts_cost")),
                               ServerSyncHelper.Dec(ServerSyncHelper.Col((object)r, "materials_cost")),
                               ServerSyncHelper.Dec(ServerSyncHelper.Col((object)r, "tool_cost")),
                               string.Empty, string.Empty);
            }

            var parts = new Dictionary<string, List<(string Name, string Text)>>(StringComparer.OrdinalIgnoreCase);
            var materials = new Dictionary<string, List<(string Name, string Text)>>(StringComparer.OrdinalIgnoreCase);
            foreach (var r in conn.Query($@"
SELECT UPPER(TRIM(t.project_id)) AS project_id,
       COALESCE(NULLIF(TRIM(i.item_name), ''), TRIM(t.item_code)) AS item_name,
       TRIM(COALESCE(i.uom, '')) AS uom,
       (UPPER(TRIM(COALESCE(i.item_type, ''))) = 'MATERIAL') AS is_material,
       SUM(ABS(COALESCE(t.qty_change, 0))) AS qty
FROM inventory_transactions t
{itemJoin}
WHERE t.project_id IS NOT NULL AND TRIM(t.project_id) <> ''
  AND (t.tool_asset_code IS NULL OR TRIM(t.tool_asset_code) = '')
  AND t.item_code IS NOT NULL AND TRIM(t.item_code) <> ''
  AND t.tx_type IN ('OUT', 'DISPOSE', 'ADJUST_OUT')
GROUP BY UPPER(TRIM(t.project_id)), COALESCE(NULLIF(TRIM(i.item_name), ''), TRIM(t.item_code)), TRIM(COALESCE(i.uom, '')), (UPPER(TRIM(COALESCE(i.item_type, ''))) = 'MATERIAL');", transaction: trans))
            {
                string key = ServerSyncHelper.ColumnText((object)r, "project_id");
                decimal qty = ServerSyncHelper.Dec(ServerSyncHelper.Col((object)r, "qty"));
                if (key.Length == 0 || qty <= 0) continue;
                string name = ServerSyncHelper.ColumnText((object)r, "item_name");
                string uom = ServerSyncHelper.ColumnText((object)r, "uom");
                bool isMaterial = ServerSyncHelper.Col((object)r, "is_material") is true;
                string qtyText = qty.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);
                string text = uom.Length > 0 ? $"{name} × {qtyText} {uom}" : $"{name} × {qtyText}";
                var bucket = isMaterial ? materials : parts;
                if (!bucket.TryGetValue(key, out var list)) bucket[key] = list = new();
                list.Add((name, text));
            }
            static string JoinUsed(List<(string Name, string Text)> list) =>
                string.Join(", ", list.OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase).Select(x => x.Text));
            foreach (var key in parts.Keys.Concat(materials.Keys).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                string pu = parts.TryGetValue(key, out var pl) ? JoinUsed(pl) : string.Empty;
                string mu = materials.TryGetValue(key, out var ml) ? JoinUsed(ml) : string.Empty;
                result[key] = result.TryGetValue(key, out var cur) ? (cur.PartsCost, cur.MaterialsCost, cur.ToolCost, pu, mu) : (0m, 0m, 0m, pu, mu);
            }
        });
        return result;
    }

    /// <summary>
    /// Lists non-deleted project files whose name contains "BRKT" for projects starting on/after
    /// <paramref name="sinceProjectStartDate"/>. Returns an empty list and sets <paramref name="error"/> on failure.
    /// </summary>
    public static List<BrktProjectFileRow> FetchBrktProjectFiles(DateOnly sinceProjectStartDate, out string error)
    {
        error = string.Empty;
        var rows = new List<BrktProjectFileRow>();
        try
        {
            var since = sinceProjectStartDate.ToDateTime(TimeOnly.MinValue);
            Db.ExecuteInTransaction((conn, trans) =>
            {
                foreach (var r in conn.Query(@"
SELECT
    pf.file_id,
    pf.project_id,
    COALESCE(NULLIF(TRIM(pf.display_name), ''), pf.original_name, '') AS display_name,
    COALESCE(pf.relative_path, '') AS relative_path,
    pm.start_date AS project_start_date,
    pm.company_id
FROM public.project_files pf
INNER JOIN public.project_master pm ON pm.project_id = pf.project_id
WHERE UPPER(COALESCE(pf.display_name, pf.original_name, '')) LIKE '%BRKT%'
  AND COALESCE(pf.is_deleted, false) = false
  AND pm.start_date >= @SinceDate
ORDER BY pm.start_date ASC, pf.file_id ASC;", new { SinceDate = since }, transaction: trans))
                {
                    object o = r;
                    object? cid = ServerSyncHelper.Col(o, "company_id");
                    rows.Add(new BrktProjectFileRow
                    {
                        FileId = Convert.ToInt64(ServerSyncHelper.Col(o, "file_id")),
                        ProjectId = InvStr(ServerSyncHelper.Col(o, "project_id")),
                        DisplayName = InvStr(ServerSyncHelper.Col(o, "display_name")),
                        RelativePath = InvStr(ServerSyncHelper.Col(o, "relative_path")),
                        ProjectStartDate = InvDateN(ServerSyncHelper.Col(o, "project_start_date")),
                        CompanyId = cid is null or DBNull ? null : Convert.ToInt64(cid)
                    });
                }
            });
            return rows;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            AppLogger.Warn($"[ServerDispatcher.Inventory] FetchBrktProjectFiles failed: {ex.Message}");
            return new List<BrktProjectFileRow>();
        }
    }

    private static string? ClaimInvCode(string? s)
    {
        var t = (s ?? string.Empty).Trim().ToUpperInvariant();
        return t.Length == 0 ? null : t;
    }

    private static string BuildClaimStubRemarks(ClaimRecord c)
    {
        var parts = new[] { c.VendorName, c.Description }.Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s!.Trim());
        return $"[Auto from Claim #{c.ClaimId}] {string.Join(" - ", parts)}".Trim();
    }

    /// <summary>Active inventory items and tools for the Claim Manager "Item Code" dropdown (empty when tables are missing).</summary>
    public static List<InventoryLookupEntry> FetchInventoryDropdownEntries()
    {
        var result = new List<InventoryLookupEntry>();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            if (conn.ExecuteScalar<bool>("SELECT to_regclass('public.inventory_items') IS NOT NULL;", transaction: trans))
                foreach (var r in conn.Query<(string Code, string Name)>("SELECT item_code AS Code, COALESCE(item_name, '') AS Name FROM inventory_items WHERE COALESCE(is_active, TRUE) = TRUE ORDER BY item_code;", transaction: trans))
                    result.Add(new InventoryLookupEntry { Code = r.Code, Name = r.Name, IsTool = false });

            if (conn.ExecuteScalar<bool>("SELECT to_regclass('public.inventory_tools') IS NOT NULL;", transaction: trans))
                foreach (var r in conn.Query<(string Code, string Name)>("SELECT asset_code AS Code, COALESCE(tool_name, '') AS Name FROM inventory_tools WHERE COALESCE(status, '') NOT IN ('Disposed', 'Retired', 'Lost') ORDER BY asset_code;", transaction: trans))
                    result.Add(new InventoryLookupEntry { Code = r.Code, Name = r.Name, IsTool = true });
        });
        return result;
    }

    /// <summary>Inserts one untagged Check In stub per qualifying saved claim (never throws; never overwrites).</summary>
    internal static int EnsureClaimInventoryStubsBestEffort(IEnumerable<ClaimRecord> savedClaims, IReadOnlyList<VehicleGlAccountRecord>? vehicleGl)
    {
        try
        {
            var qualifying = (savedClaims ?? Enumerable.Empty<ClaimRecord>())
                .Where(c => IsInventoryQualifyingClaim(c, vehicleGl))
                .GroupBy(c => c.ClaimId).Select(g => g.Last()).ToList();
            if (qualifying.Count == 0) return 0;

            int inserted = 0;
            Db.ExecuteInTransaction((conn, trans) =>
            {
                if (!conn.ExecuteScalar<bool>("SELECT to_regclass('public.inventory_transactions') IS NOT NULL AND to_regclass('public.inventory_locations') IS NOT NULL;", transaction: trans))
                    return;

                bool unassignedEnsured = false;

                foreach (var c in qualifying)
                {
                    // Skip early when already checked in (idempotent; avoids needless lookups / UNASSIGNED creation).
                    if (conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM inventory_transactions WHERE claim_id = @ClaimId);", new { c.ClaimId }, trans))
                        continue;

                    var plate = (c.VehiclePlate ?? "").Trim().ToUpperInvariant();
                    string? itemCode = ClaimInvCode(c.ItemCode);
                    string? toolCode = ClaimInvCode(c.ToolAssetCode);
                    string? locCode = ClaimInvCode(c.LocationCode);
                    var notes = new List<string>();

                    decimal totalCost = Math.Round(c.Amount + c.TaxAmount, 2);
                    decimal qty = 1m;
                    decimal unitCost = totalCost;
                    string location = "UNASSIGNED";

                    if (itemCode != null || toolCode != null)
                    {
                        if (itemCode != null && toolCode == null
                            && !conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM inventory_items WHERE item_code = @Code);", new { Code = itemCode }, trans))
                        {
                            if (conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM inventory_tools WHERE asset_code = @Code);", new { Code = itemCode }, trans))
                            {
                                toolCode = itemCode;
                                itemCode = null;
                            }
                            else
                            {
                                notes.Add($"Item/Tool '{itemCode}' not found");
                                itemCode = null;
                            }
                        }
                        else if (itemCode != null && !conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM inventory_items WHERE item_code = @Code);", new { Code = itemCode }, trans))
                        {
                            notes.Add($"Item '{itemCode}' not found");
                            itemCode = null;
                        }
                        if (toolCode != null && !conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM inventory_tools WHERE asset_code = @Code);", new { Code = toolCode }, trans))
                        {
                            notes.Add($"Tool '{toolCode}' not found");
                            toolCode = null;
                        }
                        if (locCode != null && conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM inventory_locations WHERE location_code = @Code);", new { Code = locCode }, trans))
                            location = locCode;
                        else if (locCode != null)
                            notes.Add($"Location '{locCode}' not found, used UNASSIGNED");

                        qty = c.Qty is > 0m ? Math.Round(c.Qty.Value, 4) : 1m;
                        if (qty <= 0m) qty = 1m;
                        unitCost = Math.Round(totalCost / qty, 4);
                    }

                    if (location == "UNASSIGNED" && !unassignedEnsured)
                    {
                        conn.Execute(@"
INSERT INTO inventory_locations (location_code, location_name, location_type, is_active, remarks)
VALUES ('UNASSIGNED', 'Unassigned (Pending Claim)', 'Store', TRUE, 'Auto-created staging location for claim-linked check-ins awaiting tagging.')
ON CONFLICT (location_code) DO NOTHING;", transaction: trans);
                        unassignedEnsured = true;
                    }

                    string remarks = BuildClaimStubRemarks(c);
                    if (notes.Count > 0) remarks += $" [{string.Join("; ", notes)}]";

                    inserted += conn.Execute(@"
INSERT INTO inventory_transactions (
    tx_date, tx_type, item_code, location_code, qty_change, unit_cost, total_cost,
    project_id, tool_asset_code, vehicle_plate, staff_id, company_id, reference_no, claim_id, remarks
)
SELECT
    @TxDate, 'IN', @ItemCode, @LocationCode, @Qty, @UnitCost, @TotalCost,
    @ProjectId, @ToolAssetCode, @VehiclePlate, @StaffId, NULL, @ReferenceNo, @ClaimId, @Remarks
WHERE NOT EXISTS (
    SELECT 1 FROM inventory_transactions WHERE claim_id = @ClaimId
);", new
                    {
                        TxDate = InvDt(c.ReceiptDate ?? DateOnly.FromDateTime(DateTime.Today)),
                        ItemCode = itemCode,
                        ToolAssetCode = toolCode,
                        LocationCode = location,
                        Qty = qty,
                        UnitCost = unitCost,
                        TotalCost = totalCost,
                        ProjectId = InvKey(c.ProjectId),
                        VehiclePlate = plate.Length <= 32 ? plate : plate[..32],
                        StaffId = c.StaffId > 0 ? c.StaffId : (long?)null,
                        ReferenceNo = Truncate((c.ReceiptNo ?? "").Trim(), 80),
                        c.ClaimId,
                        Remarks = remarks
                    }, trans);
                }
            });
            if (inserted > 0)
                AppLogger.Info($"[ServerDispatcher.Inventory] Auto-created {inserted} Check In stub(s) from Claim save.");
            return inserted;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ServerDispatcher.Inventory] Auto-stub from claim save failed: {ex.Message}");
            return 0;
        }
    }
}
