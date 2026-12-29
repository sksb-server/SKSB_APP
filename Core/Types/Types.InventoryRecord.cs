namespace SKSB_App.Core.Types;

using SKSB_App.Core.Types.Attributes;

// =========================================================================
// 1. INVENTORY DOMAIN CONSTANTS
// =========================================================================

public static class InventoryLocationTypes
{
    public const string Store = "Store";
    public const string Yard = "Yard";
    public const string Site = "Site";
    public const string Vehicle = "Vehicle";

    public static readonly string[] All = [Store, Yard, Site, Vehicle];
}

public static class InventoryItemTypes
{
    public const string Part = "Part";
    public const string Material = "Material";

    public static readonly string[] All = [Part, Material];
}

public static class InventoryItemCategories
{
    public const string Pipes = "Pipes";
    public const string Fittings = "Fittings";
    public const string MsSteel = "MS / Steel";
    public const string Hardware = "Hardware";
    public const string Consumable = "Consumable";
    public const string ToolPart = "Tool Part";
    public const string Other = "Other";

    public static readonly string[] All = [Pipes, Fittings, MsSteel, Hardware, Consumable, ToolPart, Other];
}

public static class InventoryTxTypes
{
    public const string In = "IN";
    public const string Out = "OUT";
    public const string TransferOut = "TRANSFER_OUT";
    public const string TransferIn = "TRANSFER_IN";
    public const string Return = "RETURN";
    public const string Adjust = "ADJUST";
    public const string AdjustIn = "ADJUST_IN";
    public const string AdjustOut = "ADJUST_OUT";
    public const string IssueTool = "ISSUE_TOOL";
    public const string Dispose = "DISPOSE";

    public static readonly string[] All = [In, Out, TransferOut, TransferIn, Return, Adjust, AdjustIn, AdjustOut, IssueTool, Dispose];
    public static readonly string[] InTypes = [In, Return, TransferIn, AdjustIn];
    public static readonly string[] OutTypes = [Out, IssueTool, TransferOut, Dispose, AdjustOut];

    public static string FromCheckInReason(string? reason) => (reason ?? "").Trim() switch
    {
        InventoryCheckInReasons.Return => Return,
        InventoryCheckInReasons.TransferIn => TransferIn,
        InventoryCheckInReasons.Adjust => AdjustIn,
        _ => In
    };

    public static string FromCheckOutReason(string? reason) => (reason ?? "").Trim() switch
    {
        InventoryCheckOutReasons.IssueTool => IssueTool,
        InventoryCheckOutReasons.TransferOut => TransferOut,
        InventoryCheckOutReasons.Dispose => Dispose,
        InventoryCheckOutReasons.Adjust => AdjustOut,
        _ => Out
    };

    public static string ToCheckInReason(string? txType) => (txType ?? "").Trim().ToUpperInvariant() switch
    {
        Return => InventoryCheckInReasons.Return,
        TransferIn => InventoryCheckInReasons.TransferIn,
        AdjustIn or Adjust => InventoryCheckInReasons.Adjust,
        _ => InventoryCheckInReasons.Purchase
    };

    public static string ToCheckOutReason(string? txType) => (txType ?? "").Trim().ToUpperInvariant() switch
    {
        IssueTool => InventoryCheckOutReasons.IssueTool,
        TransferOut => InventoryCheckOutReasons.TransferOut,
        Dispose => InventoryCheckOutReasons.Dispose,
        AdjustOut or Adjust => InventoryCheckOutReasons.Adjust,
        _ => InventoryCheckOutReasons.Use
    };
}

public static class InventoryCheckInReasons
{
    public const string Purchase = "Purchase";
    public const string Return = "Return";
    public const string TransferIn = "Transfer In";
    public const string Adjust = "Adjust";

    public static readonly string[] All = [Purchase, Return, TransferIn, Adjust];
}

public static class InventoryCheckOutReasons
{
    public const string Use = "Use";
    public const string IssueTool = "Issue Tool";
    public const string TransferOut = "Transfer Out";
    public const string Dispose = "Dispose";
    public const string Adjust = "Adjust";

    public static readonly string[] All = [Use, IssueTool, TransferOut, Dispose, Adjust];
}

public static class InventoryToolCategories
{
    public const string PowerTool = "Power Tool";
    public const string Compactor = "Compactor";
    public const string Generator = "Generator";
    public const string Pump = "Pump";
    public const string WeldingFusion = "Welding / Fusion";
    public const string HandTool = "Hand Tool";
    public const string Survey = "Survey";
    public const string Other = "Other";

    public static readonly string[] All = [PowerTool, Compactor, Generator, Pump, WeldingFusion, HandTool, Survey, Other];
}

public static class InventoryToolStatuses
{
    public const string Available = "Available";
    public const string InUse = "In Use";
    public const string Maintenance = "Maintenance";
    public const string Damaged = "Damaged";
    public const string Lost = "Lost";
    public const string Disposed = "Disposed";

    public static readonly string[] All = [Available, InUse, Maintenance, Damaged, Lost, Disposed];
}

public static class InventoryLocationFormatter
{
    /// <summary>Formats "Room / Shelf / Row-Col", skipping blank parts.</summary>
    public static string FormatBinLocation(string? room, string? shelf, string? row, string? col)
    {
        var r = (row ?? string.Empty).Trim();
        var c = (col ?? string.Empty).Trim();
        var rowCol = r.Length > 0 && c.Length > 0 ? $"{r}-{c}" : (r.Length > 0 ? r : c);
        return string.Join(" / ", new[] { (room ?? string.Empty).Trim(), (shelf ?? string.Empty).Trim(), rowCol }
            .Where(p => p.Length > 0));
    }
}

// =========================================================================
// 2. INVENTORY RECORDS
// =========================================================================

public class InventoryLocationRecord
{
    [ExcelColumn("Location Code", isRequired: true)] public string LocationCode { get; set; } = string.Empty;
    [ExcelColumn("Location Name", isRequired: true)] public string LocationName { get; set; } = string.Empty;
    [ExcelColumn("Type")] public string LocationType { get; set; } = InventoryLocationTypes.Store;
    [ExcelColumn("Project ID")] public string? ProjectID { get; set; }
    [ExcelColumn("Owner Company ID")] public long? OwnerCompanyId { get; set; }
    [ExcelColumn("Active")] public bool IsActive { get; set; } = true;
    [ExcelColumn("Remarks")] public string Remarks { get; set; } = string.Empty;
}

public class InventoryItemRecord
{
    [ExcelColumn("Item Code", isRequired: true)] public string ItemCode { get; set; } = string.Empty;
    [ExcelColumn("Item Name", isRequired: true)] public string ItemName { get; set; } = string.Empty;
    [ExcelColumn("Item Type", isRequired: false)] public string ItemType { get; set; } = InventoryItemTypes.Part;
    [ExcelColumn("Category")] public string Category { get; set; } = InventoryItemCategories.Other;
    [ExcelColumn("UOM")] public string Uom { get; set; } = "PCS";
    [ExcelColumn("Standard Cost")] public decimal StandardCost { get; set; }
    [ExcelColumn("Reorder Level")] public decimal ReorderLevel { get; set; }
    [ExcelColumn("Default Location")] public string? DefaultLocationCode { get; set; }
    [ExcelColumn("Storage Room")] public string StorageRoom { get; set; } = string.Empty;
    [ExcelColumn("Shelf")] public string ShelfCode { get; set; } = string.Empty;
    [ExcelColumn("Row")] public string ShelfRow { get; set; } = string.Empty;
    [ExcelColumn("Col")] public string ShelfCol { get; set; } = string.Empty;
    [ExcelColumn("SQL Item Code")] public string SqlItemCode { get; set; } = string.Empty;
    [ExcelColumn("Tax Code", isRequired: false)] public string TaxCode { get; set; } = string.Empty;
    [ExcelColumn("Active")] public bool IsActive { get; set; } = true;
    /// <summary>Display-only file summary (from public.inventory_files); never persisted on the entity table.</summary>
    [ExcelColumn("Photo")] public string Photo { get; set; } = string.Empty;
    [ExcelColumn("Remarks")] public string Remarks { get; set; } = string.Empty;
}

public class InventoryToolRecord
{
    [ExcelColumn("Asset Code", isRequired: true)] public string AssetCode { get; set; } = string.Empty;
    [ExcelColumn("Tool Name", isRequired: true)] public string ToolName { get; set; } = string.Empty;
    [ExcelColumn("Category")] public string Category { get; set; } = InventoryToolCategories.Other;
    [ExcelColumn("Brand")] public string Brand { get; set; } = string.Empty;
    [ExcelColumn("Model")] public string Model { get; set; } = string.Empty;
    [ExcelColumn("Serial No")] public string SerialNo { get; set; } = string.Empty;
    [ExcelColumn("Purchase Date")] public DateOnly? PurchaseDate { get; set; }
    [ExcelColumn("Purchase Price")] public decimal PurchasePrice { get; set; }
    [ExcelColumn("Expected Uses")] public int? ExpectedUses { get; set; }
    [ExcelColumn("Cost Per Use")] public decimal CostPerUse { get; set; }
    [ExcelColumn("Owner Company ID")] public long? OwnerCompanyId { get; set; }
    [ExcelColumn("Current Location")] public string? CurrentLocationCode { get; set; }
    [ExcelColumn("Storage Room")] public string StorageRoom { get; set; } = string.Empty;
    [ExcelColumn("Shelf")] public string ShelfCode { get; set; } = string.Empty;
    [ExcelColumn("Row")] public string ShelfRow { get; set; } = string.Empty;
    [ExcelColumn("Col")] public string ShelfCol { get; set; } = string.Empty;
    [ExcelColumn("Assigned Staff ID")] public long? AssignedStaffId { get; set; }
    [ExcelColumn("Status")] public string Status { get; set; } = InventoryToolStatuses.Available;
    /// <summary>Display-only file summary (from public.inventory_files); never persisted on the entity table.</summary>
    [ExcelColumn("Photo")] public string Photo { get; set; } = string.Empty;
    [ExcelColumn("Remarks")] public string Remarks { get; set; } = string.Empty;
}

public class InventoryCheckInRecord
{
    [ExcelColumn("Check In ID")] public long CheckInId { get; set; }
    [ExcelColumn("Date", isRequired: true)] public DateOnly TxDate { get; set; }
    [ExcelColumn("Item Code")] public string? ItemCode { get; set; }
    [ExcelColumn("Tool Asset Code")] public string? ToolAssetCode { get; set; }
    [ExcelColumn("Location Code", isRequired: true)] public string LocationCode { get; set; } = string.Empty;
    [ExcelColumn("Qty")] public decimal Qty { get; set; }
    [ExcelColumn("Unit Cost")] public decimal UnitCost { get; set; }
    [ExcelColumn("Total Cost")] public decimal TotalCost { get; set; }
    [ExcelColumn("Reason")] public string Reason { get; set; } = InventoryCheckInReasons.Purchase;
    [ExcelColumn("Project ID")] public string? ProjectID { get; set; }
    [ExcelColumn("Staff ID")] public long? StaffId { get; set; }
    [ExcelColumn("Vehicle Plate")] public string VehiclePlate { get; set; } = string.Empty;
    [ExcelColumn("Company ID")] public long? CompanyId { get; set; }
    [ExcelColumn("Reference No")] public string ReferenceNo { get; set; } = string.Empty;
    [ExcelColumn("Claim ID")] public long? ClaimId { get; set; }
    /// <summary>Display-only summary of attached claim files (from public.claim_files); never persisted on inventory_transactions.</summary>
    [ExcelColumn("Claim Files")] public string ClaimFiles { get; set; } = string.Empty;
    /// <summary>Display-only file summary (from public.inventory_files); never persisted on the entity table.</summary>
    [ExcelColumn("Photo")] public string Photo { get; set; } = string.Empty;
    [ExcelColumn("Remarks")] public string Remarks { get; set; } = string.Empty;
}

public class InventoryCheckOutRecord
{
    [ExcelColumn("Check Out ID")] public long CheckOutId { get; set; }
    [ExcelColumn("Date", isRequired: true)] public DateOnly TxDate { get; set; }
    [ExcelColumn("Item Code")] public string? ItemCode { get; set; }
    [ExcelColumn("Tool Asset Code")] public string? ToolAssetCode { get; set; }
    [ExcelColumn("Location Code", isRequired: true)] public string LocationCode { get; set; } = string.Empty;
    [ExcelColumn("Qty")] public decimal Qty { get; set; }
    [ExcelColumn("Unit Cost")] public decimal UnitCost { get; set; }
    [ExcelColumn("Total Cost")] public decimal TotalCost { get; set; }
    [ExcelColumn("Reason")] public string Reason { get; set; } = InventoryCheckOutReasons.Use;
    [ExcelColumn("Project ID")] public string? ProjectID { get; set; }
    [ExcelColumn("Staff ID")] public long? StaffId { get; set; }
    [ExcelColumn("Vehicle Plate")] public string VehiclePlate { get; set; } = string.Empty;
    [ExcelColumn("Company ID")] public long? CompanyId { get; set; }
    [ExcelColumn("Reference No")] public string ReferenceNo { get; set; } = string.Empty;
    /// <summary>Display-only file summary (from public.inventory_files); never persisted on the entity table.</summary>
    [ExcelColumn("Photo")] public string Photo { get; set; } = string.Empty;
    [ExcelColumn("Remarks")] public string Remarks { get; set; } = string.Empty;
}

/// <summary>Container for the inventory workbook save contract.</summary>
public class InventoryDataset
{
    public List<InventoryLocationRecord> Locations { get; set; } = new();
    public List<InventoryItemRecord> Items { get; set; } = new();
    public List<InventoryToolRecord> Tools { get; set; } = new();
    public List<InventoryCheckInRecord> CheckIns { get; set; } = new();
    public List<InventoryCheckOutRecord> CheckOuts { get; set; } = new();
}

/// <summary>Computed stock summary row (not persisted).</summary>
public class InventoryStockBalanceRow
{
    [ExcelColumn("Item Code")] public string ItemCode { get; set; } = string.Empty;
    [ExcelColumn("Item Name")] public string ItemName { get; set; } = string.Empty;
    [ExcelColumn("Category")] public string Category { get; set; } = string.Empty;
    [ExcelColumn("UOM")] public string Uom { get; set; } = string.Empty;
    [ExcelColumn("Location Code")] public string LocationCode { get; set; } = string.Empty;
    [ExcelColumn("Bin Location")] public string BinLocation { get; set; } = string.Empty;
    [ExcelColumn("Qty On Hand")] public decimal QtyOnHand { get; set; }
    [ExcelColumn("Standard Cost")] public decimal StandardCost { get; set; }
    [ExcelColumn("Stock Value")] public decimal StockValue { get; set; }
    [ExcelColumn("Reorder Level")] public decimal ReorderLevel { get; set; }
    [ExcelColumn("Low Stock")] public bool IsLowStock { get; set; }
}
