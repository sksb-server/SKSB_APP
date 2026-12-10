namespace SKSB_App.Core.Integration.Files;

public sealed class ProjectStatusEvalResult
{
    public string ProjectId { get; set; } = string.Empty;
    public string PreviousStatus { get; set; } = string.Empty;
    public string NewStatus { get; set; } = string.Empty;
    public string Reason { get; set; } = string.Empty;
    public bool ManualOverride { get; set; }
    public DateTime? ActualEndDate { get; set; }
    public bool Changed { get; set; }
}

public static class ProjectFileCategory
{
    public const string Letter = "Letter";
    public const string ClaimReceipt = "Claim_Receipt";
    public const string Report = "Report";
    public const string Other = "Other";
    public const string TechnicalHse = "Technical_HSE";
    public const string Claim = "Claim";
    public const string DailyReport = "Daily_Report";
    public const string CombinedClaimsQuery = "Claim,Claim_Receipt";

    public static string GetDisplayLabel(string category) => category switch
    {
        Letter => "Award / PO",
        TechnicalHse => "Technical & HSE",
        Report => "Project Report",
        Claim or ClaimReceipt or CombinedClaimsQuery => "Claim Files",
        DailyReport => "Daily Reports",
        _ => "Other Files"
    };
}

public sealed class ProjectFolderLinkResult
{
    public string RelativeFolder { get; set; } = string.Empty;
    public string CloudPath { get; set; } = string.Empty;
    public string? OneDriveUrl { get; set; }
}

public sealed class ProjectFileRelocateResult
{
    public string ProjectId { get; set; } = string.Empty;
    public int MovedCount { get; set; }
    public string NewCloudPath { get; set; } = string.Empty;
    public bool FolderMoved { get; set; }
}

public sealed class ProjectFileRecord
{
    public long FileId { get; set; }
    public string ProjectId { get; set; } = string.Empty;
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

    public static string FormatCloudPath(string relativePath)
        => "SKSB PROJECT / " + (relativePath ?? string.Empty).Replace('\\', '/').Trim('/').Replace("/", " / ");

    public static bool IsExcelFile(string? fileName)
    {
        var ext = Path.GetExtension(fileName ?? string.Empty);
        return ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase)
            || ext.Equals(".xlsm", StringComparison.OrdinalIgnoreCase)
            || ext.Equals(".xls", StringComparison.OrdinalIgnoreCase)
            || ext.Equals(".xlsb", StringComparison.OrdinalIgnoreCase);
    }

    public static bool IsPdfFile(string? fileName)
        => Path.GetExtension(fileName ?? string.Empty).Equals(".pdf", StringComparison.OrdinalIgnoreCase);

    public static bool IsWordFile(string? fileName)
    {
        var ext = Path.GetExtension(fileName ?? string.Empty);
        return ext.Equals(".docx", StringComparison.OrdinalIgnoreCase)
            || ext.Equals(".doc", StringComparison.OrdinalIgnoreCase);
    }

    public static string FormatFileSize(long bytes)
    {
        string[] units = { "B", "KB", "MB", "GB" };
        double size = Math.Max(0, bytes);
        int i = 0;
        while (size >= 1024 && i < units.Length - 1) { size /= 1024; i++; }
        return i == 0 ? $"{(long)size} {units[i]}" : $"{size:0.##} {units[i]}";
    }
}
