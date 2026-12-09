namespace SKSB_App.Core.Integration.Files;

public static class VehicleFileCategory
{
    public const string FuelStatement = "Fuel_Statement";
    public const string Other = "Other";
    public const string Insurance = "Insurance";
    public const string Permits = "Permits";
    public const string RoadTax = "Road_Tax";
    public const string Inspections = "Inspections";

    public static string GetDisplayLabel(string category) => category switch
    {
        FuelStatement => "Fuel Statements",
        Insurance => "Insurance",
        Permits => "Permits",
        RoadTax => "Road Tax",
        Inspections => "Inspections",
        _ => "Other Files"
    };
}

public sealed class VehicleFileRecord
{
    public long FileId { get; set; }
    public string Category { get; set; } = string.Empty;
    public string VehiclePlate { get; set; } = string.Empty;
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

    public static string FormatFileSize(long bytes)
    {
        string[] units = { "B", "KB", "MB", "GB" };
        double size = Math.Max(0, bytes);
        int i = 0;
        while (size >= 1024 && i < units.Length - 1) { size /= 1024; i++; }
        return i == 0 ? $"{(long)size} {units[i]}" : $"{size:0.##} {units[i]}";
    }
}
