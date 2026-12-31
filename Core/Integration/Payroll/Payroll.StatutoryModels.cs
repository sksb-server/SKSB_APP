namespace SKSB_App.Core.Integration.Payroll;

public enum PayrollPayCategory { Earning, Deduction, Statutory, Adjustment }

public enum PayrollResidencyGroup { LocalUnder60, Local60Plus, Foreign }

public sealed record PayCodeRule(string PayCode, PayrollPayCategory Category, bool IsEpfApplicable, bool IsSocsoApplicable, bool IsEisApplicable, bool IsPcbApplicable, bool IsHrdfApplicable = true, bool IsAdditionalRemuneration = false);

/// <summary>Amount is always positive; Category determines the sign.</summary>
public sealed record PayrollLineInput(string PayCode, decimal Amount, string Description = "", bool? EpfOverride = null, bool? SocsoOverride = null, bool? EisOverride = null, bool? PcbOverride = null, bool? IsAdditionalRemunerationOverride = null);

public sealed record StaffTaxProfile(string MaritalStatus = "Single", bool SpouseWorking = false, int ChildrenUnder18 = 0, int ChildrenHigherEd = 0, int ChildrenDisabled = 0, bool IsDisabledSelf = false, bool IsDisabledSpouse = false, decimal ZakatMonthly = 0m, decimal AdditionalReliefsAnnual = 0m);

public sealed record PcbYtdContext(int PayMonth = 1, decimal YtdTaxableGross = 0m, decimal YtdEpfEmployee = 0m, decimal YtdPcbPaid = 0m, decimal YtdZakatPaid = 0m, decimal YtdBik = 0m, int MonthsProcessed = 0);

public sealed record PcbCalculationBreakdown(decimal PcbMonthly, decimal YtdTaxable, decimal ProjectedAnnual, decimal TotalReliefs, decimal EpfReliefUsed, decimal ChargeableIncome, decimal AnnualTaxBeforeRebate, decimal ZakatRebate, decimal YtdPcbPaid, int RemainingMonths);

public sealed record PayrollEmployeeInput(long StaffId, string Name, bool IsForeign, int AgeYears, decimal? EpfEmployeeRateOverride = null, bool IsMarriedSpouseNotWorking = false, int QualifyingChildren = 0, decimal? MonthlyPcbOverride = null,
    StaffTaxProfile? TaxProfile = null, PcbYtdContext? YtdContext = null, bool IsTaxNonResident = false);

public sealed record EpfRuleConfig(decimal EeRate, decimal ErRateLow, decimal ErRateHigh, decimal HighThreshold = 5000m, decimal MinWage = 10m, decimal BracketStepLow = 20m, decimal BracketStepHigh = 100m);

public sealed record SocsoRuleConfig(int Category, decimal EeRate, decimal ErRate, decimal WageCeiling = 6000m, decimal MaxAssumedWage = 5950m, bool ErHalfDown5Sen = false);

public sealed record EisRuleConfig(decimal EeRate, decimal ErRate, decimal WageCeiling = 6000m, decimal MaxAssumedWage = 5950m, decimal MaxContribution = 11.90m, bool Exempt = false);

public sealed record HrdfRuleConfig(decimal ErRate = 0.01m, bool Exempt = false);

public sealed record PcbBracket(decimal UpperLimit, decimal MarginalRate);

public sealed record PcbRuleConfig(decimal PersonalRelief, decimal EpfReliefCap, decimal SpouseRelief, decimal ChildRelief, decimal RebateThreshold, decimal RebateAmount, IReadOnlyList<PcbBracket> Brackets, decimal NonResidentFlatRate = 0.30m);

public sealed record PayrollCalculationResult(
    long StaffId, PayrollResidencyGroup ResidencyGroup,
    decimal GrossEarnings, decimal NonStatutoryDeductions,
    decimal EpfWage, decimal EpfEmployee, decimal EpfEmployer,
    decimal SocsoWage, decimal SocsoEmployee, decimal SocsoEmployer,
    decimal EisWage, decimal EisEmployee, decimal EisEmployer,
    decimal PcbTaxableWage, decimal PcbMonthly,
    decimal TotalDeductions, decimal NetPay,
    IReadOnlyList<string> Warnings,
    decimal HrdfWage = 0m, decimal HrdfEmployer = 0m, PcbCalculationBreakdown? PcbBreakdown = null);
