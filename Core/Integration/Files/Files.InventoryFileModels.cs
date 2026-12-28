namespace SKSB_App.Core.Integration.Files;

/// <summary>Entity kinds for <c>/api/inventory-files</c> (<c>public.inventory_files.entity_type</c>).</summary>
public static class InventoryFileEntityType
{
    public const string Item = "item";
    public const string Tool = "tool";
    public const string Tx = "tx";
}

/// <summary>File Vault categories for <c>/api/inventory-files</c>.</summary>
public static class InventoryFileCategory
{
    public const string Photo = "Photo";
    public const string CheckIn = "CheckIn";
    public const string CheckOut = "CheckOut";
    public const string StockCount = "StockCount";
    public const string Storage = "Storage";
    public const string Other = "Other";

    public static IReadOnlyList<string> All { get; } = new[] { Photo, CheckIn, CheckOut, StockCount, Storage, Other };

    public static string GetDisplayLabel(string category) => category switch
    {
        Photo => "Photos",
        CheckIn => "Check-In Evidence",
        CheckOut => "Check-Out Evidence",
        StockCount => "Stock Counts",
        Storage => "Storage Photos",
        _ => "Other Files"
    };
}

public sealed class InventoryFileRecord
{
    public long FileId { get; set; }
    public string EntityType { get; set; } = string.Empty;
    public string EntityId { get; set; } = string.Empty;
    public string Category { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public string OriginalName { get; set; } = string.Empty;
    public string ContentType { get; set; } = string.Empty;
    public long FileSize { get; set; }
    public string Sha256Hash { get; set; } = string.Empty;
    public string RelativePath { get; set; } = string.Empty;
    public string Source { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public string UploadedBy { get; set; } = string.Empty;
    public string UploadedMachine { get; set; } = string.Empty;
    public DateTime UploadedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
    public string? UpdatedBy { get; set; }
    public DateTime? DocumentDate { get; set; }
    public string EvalStatus { get; set; } = string.Empty;
    public string ReviewStatus { get; set; } = string.Empty;

    /// <summary>Display name, else original name, else <paramref name="fallback"/>.</summary>
    public string ResolveName(string fallback) =>
        !string.IsNullOrWhiteSpace(DisplayName) ? DisplayName
        : !string.IsNullOrWhiteSpace(OriginalName) ? OriginalName
        : fallback;

    public static string FormatFileSize(long bytes) => VehicleFileRecord.FormatFileSize(bytes);
}
