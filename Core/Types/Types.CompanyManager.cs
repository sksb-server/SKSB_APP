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
