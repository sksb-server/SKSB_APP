namespace SKSB_App.Core.Integration.Files;

/// <summary>File Vault categories for <c>/api/staff-files</c> (one per HR / Admin folder).</summary>
public static class StaffFileCategory
{
    public const string PersonalFile = "Personal_File";
    public const string IcPassport = "IC_Passport";
    public const string VehicleLicense = "Vehicle_License";
    public const string SkillLicense = "Skill_License";
    public const string WorkPermit = "Work_Permit";
    public const string SalaryIncrement = "Salary_Increment";
    public const string Payslip = "Payslip";
    public const string LeaveMc = "Leave_MC";
    public const string HrLetter = "HR_Letter";
    public const string MedicalPerkeso = "Medical_PERKESO";

    public static IReadOnlyList<string> All { get; } = new[]
    {
        PersonalFile, IcPassport, VehicleLicense, SkillLicense, WorkPermit,
        SalaryIncrement, Payslip, LeaveMc, HrLetter, MedicalPerkeso
    };

    public static string GetDisplayLabel(string category) => category switch
    {
        IcPassport => "IC / Passport",
        VehicleLicense => "Vehicle Licenses",
        SkillLicense => "Skill Licenses",
        WorkPermit => "Work Permits",
        SalaryIncrement => "Salary Increments",
        Payslip => "Payslips",
        LeaveMc => "Leave / MC",
        HrLetter => "HR Letters",
        MedicalPerkeso => "Medical / PERKESO",
        _ => "Personal Files"
    };
}

public sealed class StaffFileRecord
{
    public long FileId { get; set; }
    public string Category { get; set; } = string.Empty;
    public long? StaffId { get; set; }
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

    /// <summary>Display name, else original name, else <paramref name="fallback"/>.</summary>
    public string ResolveName(string fallback) =>
        !string.IsNullOrWhiteSpace(DisplayName) ? DisplayName
        : !string.IsNullOrWhiteSpace(OriginalName) ? OriginalName
        : fallback;

    public static string FormatFileSize(long bytes) => VehicleFileRecord.FormatFileSize(bytes);
}
