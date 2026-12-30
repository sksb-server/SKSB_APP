namespace SKSB_App.Core.Integration.Accounting;

public static class AccountingStatuses
{
    public const string Draft = "Draft";
    public const string Shadow = "Shadow";
    public const string Reviewed = "Reviewed";
    public const string Posted = "Posted";
    public const string Voided = "Voided";
    public const string Reversed = "Reversed";
}

public static class AccountingPeriodStatuses
{
    public const string Open = "Open";
    public const string Reviewed = "Reviewed";
    public const string Locked = "Locked";

    public static bool IsValid(string? status) =>
        status is Open or Reviewed or Locked;
}

public static class AccountingDocTypes
{
    public const string PV = "PV";
    public const string OR = "OR";
    public const string CF = "CF";
    public const string IV = "IV";
    public const string PI = "PI";
    public const string CN = "CN";
    public const string DN = "DN";
    public const string JV = "JV";

    public static readonly IReadOnlyList<string> All = new[] { PV, OR, CF, IV, PI, CN, DN, JV };

    public static bool IsValid(string? docType) => docType != null && All.Contains(docType);
}

public static class AccountingGlMappingKeys
{
    public const string VehicleRepairParent = "VEHICLE_REPAIR_PARENT";
    public const string VehicleUpkeepParent = "VEHICLE_UPKEEP_PARENT";
    public const string VehicleAssetParent = "VEHICLE_ASSET_PARENT";
    public const string PayrollSalaryExp = "PAYROLL_SALARY_EXP";
    public const string PayrollOtExp = "PAYROLL_OT_EXP";
    public const string PayrollAllowanceExp = "PAYROLL_ALLOWANCE_EXP";
    public const string PayrollEpfErExp = "PAYROLL_EPF_ER_EXP";
    public const string PayrollSocsoErExp = "PAYROLL_SOCSO_ER_EXP";
    public const string PayrollEisErExp = "PAYROLL_EIS_ER_EXP";
    public const string PayrollHrdfErExp = "PAYROLL_HRDF_ER_EXP";
    public const string PayrollNetPayable = "PAYROLL_NET_PAYABLE";
    public const string PayrollEpfPayable = "PAYROLL_EPF_PAYABLE";
    public const string PayrollSocsoPayable = "PAYROLL_SOCSO_PAYABLE";
    public const string PayrollEisPayable = "PAYROLL_EIS_PAYABLE";
    public const string PayrollHrdfPayable = "PAYROLL_HRDF_PAYABLE";
    public const string PayrollPcbPayable = "PAYROLL_PCB_PAYABLE";
}

public sealed record JournalLineInput(int LineSeq, string GlCode, decimal Debit, decimal Credit,
    string ProjectCode = "", long? PartyCompanyId = null, string VehiclePlate = "", string Description = "",
    string? TaxCode = null, decimal TaxAmount = 0m, long? ErpDtlKey = null);

public sealed record JournalDraft(long CompanyId, string DocType, DateTime DocDate, string Description,
    string SourceModule, string SourceRefId, IReadOnlyList<JournalLineInput> Lines,
    string? DocNo = null, string Status = AccountingStatuses.Draft, long? ReversalOfId = null,
    string? ErpSourceTable = null, long? ErpDocKey = null, string? CreatedBy = null);

public sealed record JournalValidationResult(bool IsValid, decimal TotalDebit, decimal TotalCredit, IReadOnlyList<string> Errors);

public sealed record JournalEntryRecord(long JournalId, long CompanyId, string DocType, string DocNo, DateTime DocDate,
    string Description, string Status, long? ReversalOfId, string SourceModule, string SourceRefId,
    string? ErpSourceTable, long? ErpDocKey, string? CreatedBy, string? PostedBy, DateTime? PostedAt, DateTime CreatedAt);

public sealed record JournalLineRecord(long LineId, long JournalId, int LineSeq, long CompanyId, string GlCode,
    string ProjectCode, long? PartyCompanyId, string VehiclePlate, string Description, decimal Debit, decimal Credit,
    string? TaxCode, decimal TaxAmount, bool IsReconciled, DateTime? ReconciledDate, long? ErpDtlKey);

public sealed record AccountingPeriodRecord(long CompanyId, int PeriodYear, int PeriodMonth, string Status,
    string? LockedBy, DateTime? LockedAt);

public sealed record PeriodTransitionResult(long CompanyId, int PeriodYear, int PeriodMonth, string PreviousStatus,
    string NewStatus, string Actor, DateTime TimestampUtc);

public sealed record PostJournalResult(long JournalId, long CompanyId, string DocType, string DocNo, string Status,
    decimal TotalDebit, decimal TotalCredit);

// ============================================================================
// Pure posting-builder inputs (DB independent)
// ============================================================================

public sealed record ExpenseLineInput(string GlCode, decimal Amount, string Description = "", string ProjectCode = "",
    string VehiclePlate = "", string? TaxCode = null, decimal TaxAmount = 0m, long? PartyCompanyId = null);

public sealed record ClaimPvPostingInput(long CompanyId, DateTime DocDate, string SourceRefId, string BankGlCode,
    string PayeeDescription, IReadOnlyList<ExpenseLineInput> Lines, string? CreatedBy = null);

/// <summary>DocType must be "OR" (receipt) or "CF" (payment).</summary>
public sealed record CashBookPostingInput(long CompanyId, string DocType, DateTime DocDate, string SourceRefId,
    string BankGlCode, string Description, IReadOnlyList<ExpenseLineInput> Lines, string? CreatedBy = null);

/// <summary>DocType must be "IV" (AR) or "PI" (AP).</summary>
public sealed record SubLedgerDocPostingInput(long CompanyId, string DocType, DateTime DocDate, string SourceRefId,
    long PartyCompanyId, string ControlGlCode, string Description, IReadOnlyList<ExpenseLineInput> Lines,
    string? TaxGlCode = null, decimal TaxTotal = 0m, string? CreatedBy = null);

public sealed record PayrollRunPostingInput(long CompanyId, DateTime DocDate, string SourceRefId, string Description,
    decimal GrossSalary, decimal EpfEmployee, decimal EpfEmployer, decimal SocsoEmployee, decimal SocsoEmployer,
    decimal EisEmployee, decimal EisEmployer, decimal HrdfEmployer, decimal Pcb, decimal NetPay,
    IReadOnlyDictionary<string, string> GlMap, decimal OtherDeductions = 0m, string? OtherDeductionsGlCode = null,
    string ProjectCode = "", string? CreatedBy = null);
