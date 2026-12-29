namespace SKSB_App.Core.Types;

using System.Text.Json.Serialization;
using SKSB_App.Core.Types.Attributes;

// =========================================================================
// 1. CLAIM DOMAIN ENUMS & CONSTANTS
// =========================================================================

public enum ClaimStatus
{
    Draft,
    Pending_Approval,
    Unpaid,
    In_Payroll,
    Approved,
    Paid,
    Rejected,
    Receivable,
    Settled
}

/// <summary>ClaimRecord.Direction values (money flow relative to the company).</summary>
public static class ClaimDirections
{
    public const string In = "In";
    public const string Out = "Out";

    public static readonly string[] All = [Out, In];
}

/// <summary>ClaimRecord.FlowType values.</summary>
public static class ClaimFlowTypes
{
    public const string PettyCash = "Petty Cash";
    public const string SupplierPayment = "Supplier Payment";
    public const string DirectExpense = "Direct Expense";
    public const string CustomerInvoice = "Customer Invoice";
    public const string CustomerReceipt = "Customer Receipt";
    public const string OtherInflow = "Other Inflow";
    public const string StaffClaim = "Staff Claim";
    public const string PayrollPayout = "Payroll Payout";
    public const string StatutoryPayout = "Statutory Payout";

    public static readonly string[] All = [PettyCash, SupplierPayment, DirectExpense, CustomerInvoice, CustomerReceipt, OtherInflow, StaffClaim, PayrollPayout, StatutoryPayout];

    /// <summary>Flow types valid on the "Cash Out" sheet (ClaimsOutTable).</summary>
    public static readonly string[] OutTypes = [PettyCash, SupplierPayment, DirectExpense, PayrollPayout, StatutoryPayout];

    /// <summary>Flow types valid on the "Staff Claims" sheet (StaffClaimsTable).</summary>
    public static readonly string[] StaffClaimTypes = [StaffClaim];

    /// <summary>Flow types valid on the "Claims In" sheet (ClaimsInTable).</summary>
    public static readonly string[] InTypes = [CustomerInvoice, CustomerReceipt, OtherInflow];
}

/// <summary>claims_master.erp_source_table values.</summary>
public static class ClaimErpSources
{
    public const string None = "";
    public const string GlCbDtl = "GL_CBDTL";
    public const string ApPi = "AP_PI";
    public const string ArIv = "AR_IV";
}

/// <summary>ClaimRecord.SubmittedVia values ("Source" column).</summary>
public static class ClaimSources
{
    public const string SksbApp = "SKSB App";
    public const string Telegram = "Telegram";
    public const string SqlAccounting = "SQL Accounting";
}

/// <summary>claim_files.doc_type values.</summary>
public static class ClaimDocTypes
{
    public const string Receipt = "Receipt";
    public const string Invoice = "Invoice";
    public const string DeliveryOrder = "Delivery Order";
    public const string PaymentSlip = "Payment Slip";
    public const string Mc = "MC";
    public const string Certificate = "Certificate";
    public const string Summons = "Summons";
    public const string Supporting = "Supporting";
    public const string PaymentVoucher = "Payment Voucher";

    public static readonly string[] All = [Receipt, Invoice, DeliveryOrder, PaymentSlip, Mc, Certificate, Summons, Supporting, PaymentVoucher];
}

/// <summary>One File Vault file linked to a claim (claim_files row).</summary>
public sealed record ClaimFileLink(long FileId, string FileName, string DocType = "Receipt", int SortOrder = 0);

/// <summary>SQL Accounting tax codes selectable on ClaimsTable (dropdown 'TaxCodeList'); "" = no tax.</summary>
public static class ClaimTaxCodes
{
    public static readonly string[] All = ["", "PSV 8%", "PSV", "PST", "PST5"];
}

// =========================================================================
// 2. CLAIM TYPE (SQL Accounting GL_ACC 'CO' / 'EP' accounts, "ClaimTypesTable")
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "GL Code")]
[ExcelTable("ClaimTypesTable")]
public record ClaimTypeRecord
{
    [ExcelColumn("GL Code", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true)]
    public string GlCode { get; set; } = string.Empty;

    [ExcelColumn("Description")]
    [DataList("ClaimTypeList")]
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
    public string DisplayLabel => string.IsNullOrWhiteSpace(GlCode) ? string.Empty : $"{GlCode} - {Description}";

    /// <summary>
    /// GlCode -> dropdown label ("GL Code - Description"). A disambiguator tag is appended only when the description
    /// is duplicated: AccType differs -> [Cost of Sales]/[Expense]; else RequiresVehiclePlate differs -> [Vehicle]/[General].
    /// </summary>
    public static Dictionary<string, string> BuildDropdownLabels(IReadOnlyList<ClaimTypeRecord> types)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var group in types.Where(t => !string.IsNullOrWhiteSpace(t.GlCode))
                                   .GroupBy(t => (t.Description ?? string.Empty).Trim(), StringComparer.OrdinalIgnoreCase))
        {
            var items = group.ToList();
            bool dup = items.Count > 1;
            bool accDiffers = dup && items.Select(t => (t.AccType ?? string.Empty).Trim().ToUpperInvariant()).Distinct().Count() > 1;
            bool vehDiffers = dup && !accDiffers && items.Select(t => t.RequiresVehiclePlate).Distinct().Count() > 1;
            foreach (var t in items)
            {
                string label = $"{t.GlCode.Trim()} - {t.Description}";
                if (accDiffers)
                {
                    string acc = (t.AccType ?? string.Empty).Trim().ToUpperInvariant();
                    if (acc == "CO") label += " [Cost of Sales]";
                    else if (acc == "EP") label += " [Expense]";
                }
                else if (vehDiffers)
                    label += t.RequiresVehiclePlate ? " [Vehicle]" : " [General]";
                result[t.GlCode.Trim()] = label;
            }
        }
        return result;
    }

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
// 4. CLAIM RECORD ("ClaimsOutTable" on "Claims Out" / "ClaimsInTable" on "Claims In")
// =========================================================================

[TablePolicy(IsAdditive = true, PrimaryKeyHeader = "Claim ID", CanonicalTableKey = "ClaimsTable", RequiredFileHeader = "Source", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.WorkflowStatus)]
[ExcelTable("ClaimsOutTable")]
[ExcelTable("ClaimsInTable")]
[ExcelTable("StaffClaimsTable")]
public record ClaimRecord : IReviewableRow
{
    [ExcelColumn("Claim ID")]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    [ColumnRule(IsRequired = false, IsUnique = true, UniqueAcrossTables = new[] { "ClaimsOutTable", "ClaimsInTable", "StaffClaimsTable" })]
    public long ClaimId { get; set; }

    /// <summary>Not a sheet column: implied by the sheet ("Claims Out" / "Claims In"); kept for JSON / DB.</summary>
    public string Direction { get; set; } = ClaimDirections.Out;

    [ExcelColumn("Flow Type", isRequired: true)]
    [ColumnRule("ClaimOutFlowTypeList", IsRequired = true, TableName = "ClaimsOutTable")]
    [ColumnRule("ClaimInFlowTypeList", IsRequired = true, TableName = "ClaimsInTable")]
    [ColumnRule("StaffClaimFlowTypeList", IsRequired = true, TableName = "StaffClaimsTable")]
    [ColumnRule("ClaimFlowTypeList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Petty Cash", TableName = "ClaimsOutTable")]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Customer Invoice", TableName = "ClaimsInTable")]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Staff Claim", TableName = "StaffClaimsTable")]
    public string FlowType { get; set; } = ClaimFlowTypes.PettyCash;

    [ExcelColumn("Receipt Date", isRequired: false)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly? ReceiptDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Due Date")]
    public DateOnly? DueDate { get; set; }

    [ExcelColumn("Project Code")]
    [ColumnRule("ProjectIDList", IsRequired = true, Transform = TransformKind.UpperCase, TableName = "StaffClaimsTable")]
    [ColumnRule("ProjectIDList", IsRequired = false, Transform = TransformKind.UpperCase, TableName = "ClaimsOutTable")]
    [ColumnRule("ProjectIDList", IsRequired = false, Transform = TransformKind.UpperCase, TableName = "ClaimsInTable")]
    [ColumnRule("ProjectIDList", IsRequired = false, Transform = TransformKind.UpperCase)]
    [ColumnSync("Project Name", "ProjectIDList", "ProjectNameList")]
    public string ProjectId { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Project Name")]
    [ColumnRule("ProjectNameList", IsRequired = false)]
    [ColumnSync("Project Code", "ProjectNameList", "ProjectIDList")]
    public string ProjectName { get; set; } = string.Empty;

    /// <summary>Resolved from Project ID -> project_master.sql_account_project_code; never bound to Excel.</summary>
    [JsonIgnore]
    public string SqlAccountProject { get; set; } = string.Empty;

    [ExcelColumn("Staff ID")]
    [ColumnRule("StaffIDList", IsRequired = true, TableName = "StaffClaimsTable")]
    [ColumnRule("StaffIDList", IsRequired = false, TableName = "ClaimsOutTable")]
    [ColumnRule("StaffIDList", IsRequired = false, TableName = "ClaimsInTable")]
    [ColumnRule("StaffIDList", IsRequired = false)]
    [ColumnSync("Staff Name", "StaffIDList", "StaffShortNameList")]
    public long StaffId { get; set; }

    [JsonIgnore]
    [ExcelColumn("Staff Name")]
    [ColumnRule("StaffShortNameList", IsRequired = false)]
    [ColumnSync("Staff ID", "StaffShortNameList", "StaffIDList")]
    public string StaffName { get; set; } = string.Empty;

    [ExcelColumn("Other Staffs")]
    public string OtherStaffs { get; set; } = string.Empty;

    /// <summary>Per-vehicle sub-account (e.g. 906-012) or the claim type's own code when no vehicle match exists. Authoritative GL code.</summary>
    [ExcelColumn("GL Code")]
    public string ResolvedGlCode { get; set; } = string.Empty;

    /// <summary>Clean claim type description only ("REPAIR OF MOTOR VEHICLE"), no GL prefix. Legacy "code - desc" / bare codes are still accepted on input.</summary>
    [ExcelColumn("Claim Type", isRequired: false)]
    [ColumnRule("ClaimTypeList", IsRequired = false, TableName = "ClaimsOutTable")]
    [ColumnRule("ClaimTypeList", IsRequired = false, TableName = "ClaimsInTable")]
    [ColumnRule("ClaimTypeList", IsRequired = true, TableName = "StaffClaimsTable")]
    [ColumnRule("ClaimTypeList", IsRequired = false)]
    public string ClaimType { get; set; } = string.Empty;

    /// <summary>Persisted / derived (project_master.vehicle_plate via Project ID, or ERP GL sub-account); not a sheet column.</summary>
    public string VehiclePlate { get; set; } = string.Empty;

    [ExcelColumn("Description")]
    public string Description { get; set; } = string.Empty;

    /// <summary>Optional inventory tagging (Out claims): accepts either an inventory item code or a tool asset code; used for auto Check In on approval.</summary>
    [ExcelColumn("Item Code", isRequired: false)]
    public string ItemCode { get; set; } = string.Empty;

    /// <summary>Not a sheet column; retained for legacy DB rows and resolved automatically from <see cref="ItemCode"/> when creating inventory check-ins.</summary>
    public string ToolAssetCode { get; set; } = string.Empty;

    [ExcelColumn("Qty", isRequired: false)]
    public decimal? Qty { get; set; }

    /// <summary>Not a sheet column; retained for legacy DB rows. Location is set inside Inventory Manager (defaults to UNASSIGNED).</summary>
    public string LocationCode { get; set; } = string.Empty;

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
    [ColumnRule("ClaimOutStatusList", IsRequired = true, TableName = "ClaimsOutTable")]
    [ColumnRule("ClaimInStatusList", IsRequired = true, TableName = "ClaimsInTable")]
    [ColumnRule("StaffClaimStatusList", IsRequired = true, TableName = "StaffClaimsTable")]
    [ColumnRule("ClaimStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Pending_Approval")]
    public ClaimStatus Status { get; set; } = ClaimStatus.Pending_Approval;

    [ExcelColumn("PV No")]
    public string PvNo { get; set; } = string.Empty;

    [ExcelColumn("Payout Date")]
    public DateOnly? PayoutDate { get; set; }

    [ExcelColumn("Payment Account")]
    [ColumnRule("PaymentAccountList", IsRequired = false)]
    public string PaymentAccount { get; set; } = string.Empty;

    /// <summary>When set (e.g. CLAIM, ADV_PAID, ALLOW), excludes this claim from Petty Cash PV sync and auto-picks it in PayrollShadowRunService. Blank = actual cash flow.</summary>
    [ExcelColumn("Payroll Pay Code", isRequired: false)]
    [ColumnRule("PayrollPayCodeList", IsRequired = true, IsWarningOnly = false, TableName = "StaffClaimsTable")]
    [ColumnRule("PayrollPayCodeList", IsRequired = false, IsWarningOnly = true, TableName = "ClaimsOutTable")]
    [ColumnDefault(DefaultKind.Literal, literalValue: "CLAIM", TableName = "StaffClaimsTable")]
    public string PayrollPayCode { get; set; } = string.Empty;

    /// <summary>Internal SKSB company entity paying or receiving this cash flow (e.g. SKSB, CHK, HD).</summary>
    [ExcelColumn("Company", isRequired: false)]
    [ColumnRule("InternalCompanyList", IsRequired = false)]
    public string PayingCompany { get; set; } = string.Empty;

    [JsonIgnore]
    public long? PayrollRunId { get; set; }

    [JsonIgnore]
    public string? PayrollPayoutKey { get; set; }

    public long? SettledPayrollRunId { get; set; }

    public bool IsSettledInFinalizedPayroll { get; set; }

    [JsonIgnore]
    public bool IsPayrollObligation =>
        PayrollRunId is > 0 ||
        string.Equals(FlowType, ClaimFlowTypes.PayrollPayout, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(FlowType, ClaimFlowTypes.StatutoryPayout, StringComparison.OrdinalIgnoreCase);

    [JsonIgnore]
    public bool IsStaffClaim =>
        string.Equals(FlowType, ClaimFlowTypes.StaffClaim, StringComparison.OrdinalIgnoreCase) ||
        (!string.IsNullOrWhiteSpace(PayrollPayCode) && !IsPayrollObligation && !IsFromSqlAccounting);

    /// <summary>SQL Accounting bank/cash GL code (e.g. "310-002"). Stored in claims_master.payment_method_gl.</summary>
    public string PaymentMethodGl { get; set; } = string.Empty;

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;

    // ---- Approval tracking ----
    private ReviewStatus _reviewStatus = ReviewStatus.Pending_Review;

    /// <summary>Unified review state (decoupled from <see cref="Status"/>). SQL Accounting rows are auto-approved unless explicitly Rejected.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Pending_Review")]
    public ReviewStatus ReviewStatus
    {
        get => ReviewPolicy.IsAutoApprovedClaimSource(SubmittedVia) && _reviewStatus != ReviewStatus.Rejected
            ? ReviewStatus.Approved
            : _reviewStatus;
        set => _reviewStatus = ReviewPolicy.Normalize(value, ReviewMode.WorkflowStatus, false);
    }

    [ExcelColumn("Review Reason")]
    public string ReviewReason { get; set; } = string.Empty;

    [ExcelColumn("Reviewed By")]
    public string ReviewedBy { get; set; } = string.Empty;

    [ExcelColumn("Reviewed At")]
    public DateTime? ReviewedAt { get; set; } = null;

    /// <summary>Legacy compat (DMZ_Bots <c>is_approved</c>): true only when <see cref="ReviewStatus"/> is Approved.</summary>
    [JsonIgnore]
    public bool IsApproved
    {
        get => ReviewStatus == ReviewStatus.Approved;
        set => ReviewStatus = value ? ReviewStatus.Approved : (ReviewStatus == ReviewStatus.Rejected ? ReviewStatus.Rejected : ReviewStatus.Pending_Review);
    }

    /// <summary>Legacy compat alias of <see cref="ReviewedBy"/>.</summary>
    [JsonIgnore]
    public string ApprovedBy
    {
        get => ReviewedBy;
        set => ReviewedBy = value ?? string.Empty;
    }

    /// <summary>Legacy compat date view of <see cref="ReviewedAt"/>.</summary>
    [JsonIgnore]
    public DateOnly? ApprovedDate
    {
        get => ReviewedAt.HasValue ? DateOnly.FromDateTime(ReviewedAt.Value) : null;
        set => ReviewedAt = value.HasValue ? value.Value.ToDateTime(TimeOnly.MinValue) : null;
    }

    /// <summary>Submission channel: "SKSB App", "Telegram" or "SQL Accounting".</summary>
    [ExcelColumn("Submitted Via")]
    [ColumnDefault(DefaultKind.Literal, literalValue: "SKSB App")]
    public string SubmittedVia { get; set; } = ClaimSources.SksbApp;

    // ---- Receipt file (File Vault, category Claim_Receipt) ----
    /// <summary>UI-only: the receipt file name, "Pending Upload" while queued, or "".</summary>
    [JsonIgnore]
    [ExcelColumn("Source")]
    public string ReceiptFileDisplay { get; set; } = string.Empty;

    /// <summary>All File Vault files linked to this claim (claim_files); ReceiptFileId/Name mirror the first one.</summary>
    [JsonIgnore]
    public List<ClaimFileLink> AttachedFiles { get; set; } = new();

    /// <summary>File Vault id (claims_master.receipt_file_id); managed by the receipt attach flow, not the sheet.</summary>
    [JsonIgnore]
    public long? ReceiptFileId { get; set; }

    /// <summary>Uploaded file name (claims_master.receipt_file_name).</summary>
    [JsonIgnore]
    public string ReceiptFileName { get; set; } = string.Empty;

    /// <summary>Server <c>updated_at</c> as last loaded (optimistic-concurrency token); never serialized or shown.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }

    /// <summary>SQL Accounting GL_CB.DOCKEY for ERP-mirrored petty cash rows (null for app-created claims).</summary>
    [JsonIgnore]
    public long? ErpDocKey { get; set; }

    /// <summary>SQL Accounting GL_CBDTL.DTLKEY for ERP-mirrored petty cash rows (unique key for idempotent sync).</summary>
    [JsonIgnore]
    public long? ErpDtlKey { get; set; }

    /// <summary>SQL Accounting GL_CBDTL.PROJECT mirrored for historical ERP rows (used when ProjectId is blank).</summary>
    [JsonIgnore]
    public string ErpProjectCode { get; set; } = string.Empty;

    /// <summary>SQL Accounting source table: GL_CBDTL, AP_PI, AR_IV or "" for app-created claims.</summary>
    [JsonIgnore]
    public string ErpSourceTable { get; set; } = string.Empty;

    /// <summary>SQL Accounting customer / supplier code (AP_PI / AR_IV rows).</summary>
    [JsonIgnore]
    public string CompanyCode { get; set; } = string.Empty;

    [JsonIgnore]
    public bool IsAddToPayroll => !string.IsNullOrWhiteSpace(PayrollPayCode);
    public bool IsPettyCash => string.Equals(FlowType, ClaimFlowTypes.PettyCash, StringComparison.OrdinalIgnoreCase);

    [JsonIgnore]
    public bool IsSupplierPayment => string.Equals(FlowType, ClaimFlowTypes.SupplierPayment, StringComparison.OrdinalIgnoreCase);

    /// <summary>True for open supplier / customer invoices mirrored from AP_PI / AR_IV.</summary>
    [JsonIgnore]
    public bool IsOpenErpInvoice =>
        string.Equals(ErpSourceTable, ClaimErpSources.ApPi, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(ErpSourceTable, ClaimErpSources.ArIv, StringComparison.OrdinalIgnoreCase);

    /// <summary>True for settled cash-book lines mirrored from GL_CBDTL.</summary>
    [JsonIgnore]
    public bool IsSettledErpCashRow =>
        IsFromSqlAccounting && string.Equals(ErpSourceTable, ClaimErpSources.GlCbDtl, StringComparison.OrdinalIgnoreCase);

    /// <summary>True when this row originated from SQL Accounting (historical mirror).</summary>
    [JsonIgnore]
    public bool IsFromSqlAccounting =>
        string.Equals(SubmittedVia, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase);
}

// =========================================================================
// 5. CLAIM SUMMARY ROW ("ClaimSummaryTable", derived view; not persisted)
// =========================================================================

[ColumnOrigin(DataOriginKind.Derived, Detail = "ClaimManager summary mapper", AllowManualOverride = false)]
[TablePolicy(IsPersisted = false)]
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

// =========================================================================
// 7. VEHICLE CLAIM LINKS (claims_master rows sourcing Vehicle Manager costs)
// =========================================================================

/// <summary>Approved / Paid / Settled claim attributable to a vehicle (explicit plate or per-vehicle GL sub-account).</summary>
public record VehicleClaimLinkRow(
    long ClaimId,
    string Direction,
    DateOnly ReceiptDate,
    string VehiclePlate,
    string ClaimTypeCode,
    string ResolvedGlCode,
    string Description,
    string VendorName,
    string ReceiptNo,
    decimal TotalAmount,
    string Status,
    string ProjectId = "");

/// <summary>Parses / canonicalizes multi-select "Claim ID" cells ("#12, 7; 9" -> "7, 9, 12").</summary>
public static class ClaimIdLinkHelper
{
    private static readonly char[] Separators = [',', ';', ' ', '\t', '\r', '\n', '|'];

    /// <summary>Sorted, distinct, positive claim ids from a comma / semicolon / whitespace separated cell.</summary>
    public static long[] ParseIds(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return [];
        var ids = new SortedSet<long>();
        foreach (string part in raw.Split(Separators, StringSplitOptions.RemoveEmptyEntries))
        {
            string token = part.Trim().TrimStart('#').Trim();
            if (token.EndsWith(".0", StringComparison.Ordinal)) token = token[..^2]; // Excel numeric round-trip
            if (long.TryParse(token, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out long id) && id > 0)
                ids.Add(id);
        }
        return ids.ToArray();
    }

    /// <summary>Canonical "7, 9, 12" form (empty string when no ids).</summary>
    public static string NormalizeIds(string? raw) => string.Join(", ", ParseIds(raw));
}

// =========================================================================
// 8. PAYROLL RUN SHEET ROW ("PayrollRunsTable" on "Payroll Runs"; lifecycle view, not persisted)
// =========================================================================

[TablePolicy(IsPersisted = false)]
[ExcelTable("PayrollRunsTable")]
public record PayrollRunSheetRow
{
    [ExcelColumn("Run ID")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public long RunId { get; set; }

    [ExcelColumn("Company")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string Company { get; set; } = string.Empty;

    [ExcelColumn("Year")]
    [ColumnFormat(ColumnFormatKind.Id)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int PayYear { get; set; }

    [ExcelColumn("Month")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int PayMonth { get; set; }

    [ExcelColumn("Period Start")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly PeriodStart { get; set; }

    [ExcelColumn("Period End")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly PeriodEnd { get; set; }

    [ExcelColumn("Headcount")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int Headcount { get; set; }

    [ExcelColumn("Total Gross")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal TotalGross { get; set; }

    [ExcelColumn("Employee Deductions")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal TotalDeductions { get; set; }

    [ExcelColumn("Total Net Pay")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal TotalNet { get; set; }

    [ExcelColumn("Employer EPF")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal TotalEpfEmpr { get; set; }

    [ExcelColumn("Employer SOCSO+EIS")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal TotalSocsoEisEmpr { get; set; }

    [ExcelColumn("Total PCB")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal TotalPcb { get; set; }

    [ExcelColumn("Total HRDF")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal TotalHrdf { get; set; }

    [ExcelColumn("Total Cash Out")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal TotalCompanyCashOut { get; set; }

    [ExcelColumn("Paid So Far")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal PaidAmount { get; set; }

    [ExcelColumn("Still Owed")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal UnpaidAmount { get; set; }

    [ExcelColumn("Run Status")]
    [ColumnRule("PayrollRunStatusList", IsRequired = true)]
    public string RunStatus { get; set; } = "Pending Review";

    [ExcelColumn("Reason / Remarks")]
    [ColumnRule(IsRequired = false)]
    public string Remarks { get; set; } = string.Empty;

    [ExcelColumn("Finalized By")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string FinalizedBy { get; set; } = string.Empty;

    [ExcelColumn("Finalized At")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateTime? FinalizedAt { get; set; }
}
