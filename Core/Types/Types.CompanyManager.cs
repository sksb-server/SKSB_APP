namespace SKSB_App.Core.Types;

using System.Text.Json.Serialization;
using SKSB_App.Core.Types.Attributes;

// =========================================================================
// COMPANY MANAGER: bank accounts (ERP-owned, read-only) + summary view
// =========================================================================

/// <summary>One bank account of an AR customer / AP supplier mirrored from SQL Accounting (<c>company_bank_accounts</c>).</summary>
[ColumnOrigin(DataOriginKind.Derived, Detail = "SQL Accounting AR/AP bank accounts", AllowManualOverride = false)]
[TablePolicy(PrimaryKeyHeader = "Account No")]
[ExcelTable("CompanyBankAccountsTable")]
public record CompanyBankAccountRecord
{
    [ExcelColumn("Company ID", isRequired: true)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public long CompanyID { get; set; }

    [ExcelColumn("Source")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SourceRole { get; set; } = string.Empty;   // "AR" | "AP"

    [ExcelColumn("ERP Code")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ErpCode { get; set; } = string.Empty;

    [ExcelColumn("Bank")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string BankName { get; set; } = string.Empty;

    [ExcelColumn("Account No", isRequired: true)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string AccountNo { get; set; } = string.Empty;

    [ExcelColumn("Account Name")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string AccountName { get; set; } = string.Empty;

    [ExcelColumn("Active")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public bool IsActive { get; set; } = true;

    [ExcelColumn("Primary")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public bool IsPrimary { get; set; }

    [ExcelColumn("Proof File")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ProofFilePath { get; set; } = string.Empty;

    [ExcelColumn("Review Status")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ReviewStatus { get; set; } = "Pending_Review";

    [ExcelColumn("Reviewed By")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ReviewedBy { get; set; } = string.Empty;

    [ExcelColumn("Reviewed At")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateTime? ReviewedAt { get; set; }
}

/// <summary>Read-only listing of a company's uploaded documents (<c>company_files</c>) shown on the Documents sheet.</summary>
[ColumnOrigin(DataOriginKind.Derived, Detail = "company_files listing", AllowManualOverride = false)]
[TablePolicy(PrimaryKeyHeader = "File ID", IsPersisted = false)]
[ExcelTable("CompanyFilesTable")]
public record CompanyFileRecord
{
    [ExcelColumn("File ID")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public long FileID { get; set; }

    [ExcelColumn("Company ID")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public long? CompanyID { get; set; }

    [ExcelColumn("Company")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string CompanyName { get; set; } = string.Empty;

    [ExcelColumn("Category")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string Category { get; set; } = string.Empty;

    [ExcelColumn("Display Name")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string DisplayName { get; set; } = string.Empty;

    [ExcelColumn("Source")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string Source { get; set; } = string.Empty;

    [ExcelColumn("Document Date")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly? DocumentDate { get; set; }

    [ExcelColumn("Expiry Date")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly? ExpiryDate { get; set; }

    [ExcelColumn("Review Status")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ReviewStatus { get; set; } = string.Empty;

    [ExcelColumn("Size (KB)")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public decimal FileSizeKB { get; set; }

    [ExcelColumn("Relative Path")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string RelativePath { get; set; } = string.Empty;

    [ExcelColumn("Uploaded By")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string UploadedBy { get; set; } = string.Empty;

    [ExcelColumn("Uploaded At")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateTime? UploadedAt { get; set; }

    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

/// <summary>Derived per-company rollup shown on the Company Manager summary sheet; never persisted.</summary>
[ColumnOrigin(DataOriginKind.Derived, Detail = "CompanyManager summary mapper", AllowManualOverride = false)]
[TablePolicy(IsPersisted = false)]
[ExcelTable("CompanySummaryTable")]
public record CompanySummaryRow
{
    [ExcelColumn("Company ID")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public long CompanyID { get; set; }

    [ExcelColumn("Company")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string CompanyName { get; set; } = string.Empty;

    [ExcelColumn("Roles")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string Roles { get; set; } = string.Empty;

    [ExcelColumn("AR Outstanding")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public decimal ArOutstanding { get; set; }

    [ExcelColumn("AP Outstanding")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public decimal ApOutstanding { get; set; }

    [ExcelColumn("Bank Accounts")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int BankAccountCount { get; set; }

    [ExcelColumn("Last Transaction")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly? LastTxnDate { get; set; }

    [ExcelColumn("Review Status")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ReviewStatus { get; set; } = string.Empty;

    /// <summary>Server <c>updated_at</c> of the bank account row; unused by the summary but keeps parity with persisted records.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

/// <summary>Read-only tender-readiness rollup from <c>public.v_company_capability_matrix</c>; never persisted.</summary>
[ColumnOrigin(DataOriginKind.Derived, Detail = "public.v_company_capability_matrix", AllowManualOverride = false)]
[TablePolicy(IsPersisted = false)]
[ExcelTable("CompanyCapabilityTable")]
public record CompanyCapabilityRow
{
    [ExcelColumn("Company ID")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public long CompanyID { get; set; }

    [ExcelColumn("Short Name")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ShortCompanyName { get; set; } = string.Empty;

    [ExcelColumn("Legal Name")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string LegalCompanyName { get; set; } = string.Empty;

    [ExcelColumn("BRN")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string Brn { get; set; } = string.Empty;

    [ExcelColumn("Active")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public bool IsActive { get; set; }

    [ExcelColumn("CIDB Grade")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string CidbGrade { get; set; } = string.Empty;

    [ExcelColumn("CIDB Codes")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string CidbSubCodes { get; set; } = string.Empty;

    [ExcelColumn("CIDB Expiry")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly? CidbExpiryDate { get; set; }

    [ExcelColumn("SPKK Status")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SpkkStatus { get; set; } = string.Empty;

    [ExcelColumn("SCORE")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ScoreRating { get; set; } = string.Empty;

    [ExcelColumn("MOF Status")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string MofStatus { get; set; } = string.Empty;

    [ExcelColumn("MOF Codes")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int MofCodeCount { get; set; }

    [ExcelColumn("SPAN Active")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SpanActiveSummary { get; set; } = string.Empty;

    [ExcelColumn("SPAN Count")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int SpanActiveCount { get; set; }

    [ExcelColumn("TCC LHDN")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string TccLhdnStatus { get; set; } = string.Empty;

    [ExcelColumn("UPEN")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string UpenStatus { get; set; } = string.Empty;

    [ExcelColumn("Active Regs")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int ActiveRegCount { get; set; }

    [ExcelColumn("Expired Regs")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int ExpiredRegCount { get; set; }

    [ExcelColumn("Next Expiry")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly? NextRegExpiryDate { get; set; }

    [ExcelColumn("Owned Vehicles")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int OwnedActiveVehicles { get; set; }

    [ExcelColumn("Available Vehicles")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int AvailableActiveVehicles { get; set; }

    [ExcelColumn("Owned Tools")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int OwnedAvailableTools { get; set; }

    [ExcelColumn("Available Tools")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int AvailableTools { get; set; }

    [ExcelColumn("Owned Staff")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int OwnedActiveStaff { get; set; }

    [ExcelColumn("Available Staff")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int AvailableActiveStaff { get; set; }

    [ExcelColumn("Owned Skills")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string OwnedSkillsSummary { get; set; } = string.Empty;

    [ExcelColumn("Available Skills")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string AvailableSkillsSummary { get; set; } = string.Empty;

    [ExcelColumn("Projects")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int ProjectCount { get; set; }

    [ExcelColumn("Completed Projects")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int CompletedProjectCount { get; set; }

    [ExcelColumn("Project Types")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ProjectTypesSummary { get; set; } = string.Empty;

    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

/// <summary>Editable company registration / certificate row (<c>public.company_registrations</c>): CIDB, SPKK, MOF, SPAN, etc. Upsert-only; never deleted.</summary>
[ColumnOrigin(DataOriginKind.Derived, Detail = "public.company_registrations", AllowManualOverride = true)]
[TablePolicy(PrimaryKeyHeader = "Registration ID")]
[ExcelTable("CompanyRegistrationsTable")]
public record CompanyRegistrationRecord
{
    [ExcelColumn("Registration ID")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public long RegistrationID { get; set; }

    [ExcelColumn("Company ID")]
    [ColumnRule(IsRequired = true)]
    public long CompanyID { get; set; }

    /// <summary>Derived via JOIN to company_master; never persisted.</summary>
    [ExcelColumn("Short Name")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ShortCompanyName { get; set; } = string.Empty;

    [ExcelColumn("Scheme")]
    [ColumnRule(IsRequired = true)]
    public string Scheme { get; set; } = string.Empty;

    [ExcelColumn("Grade / Class")]
    [ColumnRule(IsRequired = false)]
    public string GradeOrClass { get; set; } = string.Empty;

    /// <summary>Comma-separated representation of the <c>sub_codes TEXT[]</c> column.</summary>
    [ExcelColumn("Sub Codes")]
    [ColumnRule(IsRequired = false)]
    public string SubCodes { get; set; } = string.Empty;

    [ExcelColumn("State Scope")]
    [ColumnRule(IsRequired = false)]
    public string StateScope { get; set; } = string.Empty;

    [ExcelColumn("Certificate No")]
    [ColumnRule(IsRequired = false)]
    public string CertificateNo { get; set; } = string.Empty;

    [ExcelColumn("Issue Date")]
    [ColumnRule(IsRequired = false)]
    public DateOnly? IssueDate { get; set; }

    [ExcelColumn("Expiry Date")]
    [ColumnRule(IsRequired = false)]
    public DateOnly? ExpiryDate { get; set; }

    [ExcelColumn("Status")]
    [ColumnRule(IsRequired = true)]
    public string Status { get; set; } = "Active";

    [ExcelColumn("Source File ID")]
    [ColumnRule(IsRequired = false)]
    public long? SourceFileID { get; set; }

    [ExcelColumn("Notes")]
    [ColumnRule(IsRequired = false)]
    public string Notes { get; set; } = string.Empty;

    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}
