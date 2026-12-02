namespace SKSB_App.Core.Types;

using System.Text.Json.Serialization;
using SKSB_App.Core.Types.Attributes;

// =========================================================================
// 1. CLAIM DOMAIN ENUMS & CONSTANTS
// =========================================================================

public enum ClaimStatus
{
    Draft,
    Approved,
    Paid,
    Rejected
}

/// <summary>ClaimRecord.SubmittedVia values ("Source" column).</summary>
public static class ClaimSources
{
    public const string Excel = "Excel";
    public const string ReceiptImport = "ReceiptImport";
    public const string Telegram = "Telegram";
}

/// <summary>SQL Accounting tax codes selectable on ClaimsTable (dropdown 'TaxCodeList'); "" = no tax.</summary>
public static class ClaimTaxCodes
{
    public static readonly string[] All = ["", "PSV 8%", "PSV", "PST", "PST5"];
}

// =========================================================================
// 2. CLAIM TYPE (SQL Accounting GL_ACC 'CO' / 'EP' accounts, "ClaimTypesTable")
// =========================================================================

[ExcelTable("ClaimTypesTable")]
public record ClaimTypeRecord
{
    [ExcelColumn("GL Code", isRequired: true)]
    public string GlCode { get; set; } = string.Empty;

    [ExcelColumn("Description")]
    public string Description { get; set; } = string.Empty;

    /// <summary>SQL Accounting account group: "CO" (cost of sales) or "EP" (expenses).</summary>
    [ExcelColumn("Account Group")]
    public string AccType { get; set; } = string.Empty;

    /// <summary>True for parents with per-vehicle sub-accounts (906-000 / 960-000).</summary>
    [ExcelColumn("Vehicle-Linked")]
    public bool RequiresVehiclePlate { get; set; }

    /// <summary>Count of non-disposed per-vehicle sub-accounts under this parent (derived on fetch).</summary>
    [JsonIgnore]
    [ExcelColumn("Vehicle Sub-Accounts")]
    public int VehicleSubAccountCount { get; set; }

    [JsonIgnore]
    public bool IsActive { get; set; } = true;

    /// <summary>"906-000 - REPAIR OF MOTOR VEHICLE": the value shown in the Claim Type dropdown.</summary>
    [JsonIgnore]
    [DataList("ClaimTypeList")]
    public string DisplayLabel => string.IsNullOrWhiteSpace(GlCode) ? string.Empty : $"{GlCode} - {Description}";

    /// <summary>GL code from a dropdown label ("906-000 - REPAIR ..." -> "906-000") or a bare code.</summary>
    public static string ExtractGlCode(string? displayOrCode)
    {
        string s = (displayOrCode ?? string.Empty).Trim();
        int idx = s.IndexOf(" - ", StringComparison.Ordinal);
        return (idx >= 0 ? s[..idx] : s).Trim();
    }
}

// =========================================================================
// 3. PER-VEHICLE GL SUB-ACCOUNT (children of 906-000 / 960-000)
// =========================================================================

public record VehicleGlAccountRecord
{
    public string GlCode { get; set; } = string.Empty;
    public string ParentGlCode { get; set; } = string.Empty;

    /// <summary>Plate key with spaces / hyphens stripped, upper-cased (see <see cref="NormalizePlateKey"/>).</summary>
    public string VehiclePlateNorm { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public bool IsDisposed { get; set; }

    /// <summary>"bjy 9987" / "BJY-9987" -> "BJY9987".</summary>
    public static string NormalizePlateKey(string? plate) =>
        (plate ?? string.Empty).Replace(" ", string.Empty).Replace("-", string.Empty).Trim().ToUpperInvariant();
}

// =========================================================================
// 4. CLAIM RECORD ("ClaimsTable")
// =========================================================================

[ExcelTable("ClaimsTable")]
public record ClaimRecord
{
    [ExcelColumn("Claim ID")]
    public long ClaimId { get; set; }

    [ExcelColumn("Receipt Date", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly ReceiptDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Project ID", isRequired: true)]
    [ColumnRule("ProjectIDList", IsRequired = true, Transform = TransformKind.UpperCase)]
    public string ProjectId { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("SQL Account Project")]
    public string SqlAccountProject { get; set; } = string.Empty;

    [ExcelColumn("Staff ID", isRequired: true)]
    [ColumnRule("StaffIDList", IsRequired = true)]
    [ColumnSync("Staff Name", "StaffIDList", "StaffShortNameList")]
    public long StaffId { get; set; }

    [JsonIgnore]
    [ExcelColumn("Staff Name")]
    [ColumnRule("StaffShortNameList", IsRequired = false)]
    [ColumnSync("Staff ID", "StaffShortNameList", "StaffIDList")]
    public string StaffName { get; set; } = string.Empty;

    [ExcelColumn("Other Staffs")]
    public string OtherStaffs { get; set; } = string.Empty;

    /// <summary>Dropdown label ("906-000 - REPAIR OF MOTOR VEHICLE"); persisted as the bare GL code.</summary>
    [ExcelColumn("Claim Type", isRequired: true)]
    [ColumnRule("ClaimTypeList", IsRequired = true)]
    public string ClaimType { get; set; } = string.Empty;

    [ExcelColumn("Vehicle Plate")]
    [ColumnRule("VehiclePlateList", IsRequired = false, Transform = TransformKind.UpperCase)]
    public string VehiclePlate { get; set; } = string.Empty;

    /// <summary>Per-vehicle sub-account (e.g. 906-012) or the claim type's own code when no vehicle match exists.</summary>
    [JsonIgnore]
    [ExcelColumn("Resolved GL Code")]
    public string ResolvedGlCode { get; set; } = string.Empty;

    [ExcelColumn("Description", isRequired: true)]
    public string Description { get; set; } = string.Empty;

    [ExcelColumn("Vendor / Merchant")]
    public string VendorName { get; set; } = string.Empty;

    [ExcelColumn("Receipt / Inv No")]
    public string ReceiptNo { get; set; } = string.Empty;

    [ExcelColumn("Amount (Ex-Tax)", isRequired: true)]
    public decimal Amount { get; set; }

    [ExcelColumn("Tax Code")]
    [ColumnRule("TaxCodeList", IsRequired = false)]
    public string TaxCode { get; set; } = string.Empty;

    [ExcelColumn("Tax Amount")]
    public decimal TaxAmount { get; set; }

    [ColumnCalculate("[Amount (Ex-Tax)] + [Tax Amount]")]
    [ExcelColumn("Total Amount")]
    public decimal TotalAmount { get; set; }

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("ClaimStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Draft")]
    public ClaimStatus Status { get; set; } = ClaimStatus.Draft;

    [ExcelColumn("PV No")]
    public string PvNo { get; set; } = string.Empty;

    [ExcelColumn("Payout Date")]
    public DateOnly? PayoutDate { get; set; }

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;

    // ---- Approval tracking ----
    [ExcelColumn("Approved By")]
    public string ApprovedBy { get; set; } = string.Empty;

    [ExcelColumn("Approved Date")]
    public DateOnly? ApprovedDate { get; set; }

    /// <summary>Submission channel: "Excel", "ReceiptImport" or "Telegram".</summary>
    [ExcelColumn("Source")]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Excel")]
    public string SubmittedVia { get; set; } = ClaimSources.Excel;

    // ---- Receipt file (File Vault, category Claim_Receipt) ----
    /// <summary>UI-only: the receipt file name, "Pending Upload" while queued, or "".</summary>
    [JsonIgnore]
    [ExcelColumn("Receipt File")]
    public string ReceiptFileDisplay { get; set; } = string.Empty;

    /// <summary>File Vault id (claims_master.receipt_file_id); managed by the receipt attach flow, not the sheet.</summary>
    [JsonIgnore]
    public long? ReceiptFileId { get; set; }

    /// <summary>Uploaded file name (claims_master.receipt_file_name).</summary>
    [JsonIgnore]
    public string ReceiptFileName { get; set; } = string.Empty;

    /// <summary>Server <c>updated_at</c> as last loaded (optimistic-concurrency token); never serialized or shown.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

// =========================================================================
// 5. CLAIM SUMMARY ROW ("ClaimSummaryTable", derived view; not persisted)
// =========================================================================

[ExcelTable("ClaimSummaryTable")]
public record ClaimSummaryRow
{
    [ExcelColumn("Claim Type")]
    public string ClaimType { get; set; } = string.Empty;

    [ExcelColumn("GL Code")]
    public string GlCode { get; set; } = string.Empty;

    [ExcelColumn("Count")]
    public int ClaimCount { get; set; }

    [ExcelColumn("Amount (Ex-Tax)")]
    public decimal AmountExTax { get; set; }

    [ExcelColumn("Tax")]
    public decimal TaxAmount { get; set; }

    [ExcelColumn("Total Amount")]
    public decimal TotalAmount { get; set; }

    [ExcelColumn("% of Total")]
    public decimal PercentOfTotal { get; set; }
}

// =========================================================================
// 6. PROJECT CLAIM BREAKDOWN (per project + claim type; non-rejected claims)
// =========================================================================

public record ProjectClaimBreakdownRow(
    string ProjectId,
    string ClaimTypeCode,
    string ClaimTypeDescription,
    decimal ApprovedTotal,
    decimal PaidTotal,
    decimal PendingTotal,
    decimal TotalAmount,
    int ClaimCount);
