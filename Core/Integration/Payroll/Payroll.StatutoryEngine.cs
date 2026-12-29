namespace SKSB_App.Core.Integration.Payroll;

/// <summary>Pure deterministic Malaysian statutory payroll calculations (no DB/COM/Excel).</summary>
public static class PayrollStatutoryEngine
{
    private static PayCodeRule R(string c, PayrollPayCategory cat, bool epf, bool socso, bool eis, bool pcb, bool hrdf = false) => new(c, cat, epf, socso, eis, pcb, hrdf);

    /// <summary>Default pay code rules, matching payroll_pay_codes after the UL and COMM fixes.</summary>
    public static IReadOnlyDictionary<string, PayCodeRule> DefaultPayCodeRules { get; } =
        new[]
        {
            R("BASIC", PayrollPayCategory.Earning, true, true, true, true, true),
            R("OT_1_5", PayrollPayCategory.Earning, false, true, true, true),
            R("OT_2_0", PayrollPayCategory.Earning, false, true, true, true),
            R("OT_3_0", PayrollPayCategory.Earning, false, true, true, true),
            R("UL", PayrollPayCategory.Deduction, true, true, true, true, true),
            R("ALLOW", PayrollPayCategory.Earning, true, true, true, true),
            R("ADV", PayrollPayCategory.Deduction, false, false, false, false),
            R("DED", PayrollPayCategory.Deduction, false, false, false, false),
            R("SUNDAY", PayrollPayCategory.Earning, false, true, true, true),
            R("IJOB_ADD", PayrollPayCategory.Earning, false, true, true, true),
            R("PAID_LEAVE", PayrollPayCategory.Earning, false, true, true, true),
            R("COMM", PayrollPayCategory.Earning, false, true, true, true),
            R("BONUS", PayrollPayCategory.Earning, true, false, false, true),
            R("DIR_FEE", PayrollPayCategory.Earning, false, false, false, true),
            R("CLAIM", PayrollPayCategory.Earning, false, false, false, false),
            R("ADV_PAID", PayrollPayCategory.Deduction, false, false, false, false),
            R("LOAN", PayrollPayCategory.Deduction, false, false, false, false),
            R("CP38", PayrollPayCategory.Statutory, false, false, false, false),
        }.ToDictionary(r => r.PayCode, StringComparer.OrdinalIgnoreCase);

    public static PayCodeRule? GetDefaultPayCodeRule(string? payCode) =>
        payCode != null && DefaultPayCodeRules.TryGetValue(payCode, out var r) ? r : null;

    /// <summary>Resolves residency group; foreign takes precedence, otherwise age 60+ is Local60Plus.</summary>
    public static PayrollResidencyGroup ResolveResidencyGroup(bool isForeign, int ageYears) =>
        isForeign ? PayrollResidencyGroup.Foreign
        : ageYears >= 60 ? PayrollResidencyGroup.Local60Plus
        : PayrollResidencyGroup.LocalUnder60;

    /// <summary>Default EPF rates per residency group.</summary>
    public static EpfRuleConfig GetDefaultEpfConfig(PayrollResidencyGroup group) => group switch
    {
        PayrollResidencyGroup.Foreign => new EpfRuleConfig(0.02m, 0.02m, 0.02m),
        PayrollResidencyGroup.Local60Plus => new EpfRuleConfig(0.00m, 0.04m, 0.04m),
        _ => new EpfRuleConfig(0.11m, 0.13m, 0.12m),
    };

    /// <summary>Default SOCSO config (category 2 for local 60+).</summary>
    public static SocsoRuleConfig GetDefaultSocsoConfig(PayrollResidencyGroup group) => group == PayrollResidencyGroup.Local60Plus
        ? new SocsoRuleConfig(2, 0.0075m, 0.0125m, ErHalfDown5Sen: false)
        : new SocsoRuleConfig(1, 0.0125m, 0.0175m, ErHalfDown5Sen: true);

    /// <summary>Default EIS config (exempt for 60+ and foreign).</summary>
    public static EisRuleConfig GetDefaultEisConfig(PayrollResidencyGroup group) => group == PayrollResidencyGroup.LocalUnder60
        ? new EisRuleConfig(0.002m, 0.002m)
        : new EisRuleConfig(0m, 0m, Exempt: true);

    /// <summary>Default HRD Corp config (employer-only 1.0% for locals; foreign workers exempt).</summary>
    public static HrdfRuleConfig GetDefaultHrdfConfig(PayrollResidencyGroup group) => group == PayrollResidencyGroup.Foreign
        ? new HrdfRuleConfig(0m, Exempt: true)
        : new HrdfRuleConfig(0.01m, Exempt: false);

    /// <summary>Default resident PCB config.</summary>
    public static PcbRuleConfig GetDefaultPcbConfig() => new(9000m, 4000m, 4000m, 2000m, 35000m, 400m, new PcbBracket[]
    {
        new(5000m, 0.00m), new(20000m, 0.01m), new(35000m, 0.03m), new(50000m, 0.06m), new(70000m, 0.11m),
        new(100000m, 0.19m), new(400000m, 0.25m), new(600000m, 0.26m), new(2000000m, 0.28m), new(999999999m, 0.30m),
    });

    /// <summary>KWSP third-schedule upper bracket bound for a wage.</summary>
    public static decimal GetKwspUpperBracket(decimal wage, EpfRuleConfig config)
    {
        if (wage <= config.MinWage) return 0m;
        if (wage <= config.HighThreshold) return Math.Ceiling(wage / config.BracketStepLow) * config.BracketStepLow;
        return Math.Ceiling(wage / config.BracketStepHigh) * config.BracketStepHigh;
    }

    /// <summary>EPF contributions: ceil(upper bracket x rate), whole ringgit.</summary>
    public static (decimal Employee, decimal Employer) CalculateEpf(decimal epfWage, EpfRuleConfig config, decimal? eeRateOverride = null)
    {
        var upper = GetKwspUpperBracket(epfWage, config);
        if (upper == 0m) return (0m, 0m);
        var eeRate = eeRateOverride ?? config.EeRate;
        var erRate = epfWage <= config.HighThreshold ? config.ErRateLow : config.ErRateHigh;
        return (Math.Ceiling(upper * eeRate), Math.Ceiling(upper * erRate));
    }

    /// <summary>SOCSO/EIS assumed wage bracket midpoint.</summary>
    public static decimal GetSocsoAssumedWage(decimal wage, decimal ceiling = 6000m, decimal maxAssumedWage = 5950m)
    {
        if (wage <= 30m) return 0m;
        if (wage <= 50m) return 40m;
        if (wage <= 70m) return 60m;
        if (wage <= 100m) return 85m;
        if (wage <= 140m) return 120m;
        if (wage <= 200m) return 170m;
        if (wage > ceiling) return maxAssumedWage;
        return Math.Ceiling(wage / 100m) * 100m - 50m;
    }

    /// <summary>SOCSO employee/employer contributions (2026 PERKESO alternating 5-sen bracket rounding).</summary>
    public static (decimal Employee, decimal Employer) CalculateSocso(decimal socsoWage, SocsoRuleConfig config)
    {
        var aw = GetSocsoAssumedWage(socsoWage, config.WageCeiling, config.MaxAssumedWage);
        if (aw == 0m) return (0m, 0m);
        bool roundHalfUp = aw >= 250m && ((int)((aw - 50m) / 100m) % 2 == 1);
        var ee = roundHalfUp ? RoundNearest5Sen(aw * config.EeRate) : RoundHalfDown5Sen(aw * config.EeRate);
        var er = roundHalfUp ? RoundNearest5Sen(aw * config.ErRate) : RoundHalfDown5Sen(aw * config.ErRate);
        return (ee, er);
    }

    /// <summary>EIS employee/employer contributions.</summary>
    public static (decimal Employee, decimal Employer) CalculateEis(decimal eisWage, EisRuleConfig config)
    {
        if (config.Exempt) return (0m, 0m);
        var aw = GetSocsoAssumedWage(eisWage, config.WageCeiling, config.MaxAssumedWage);
        if (aw == 0m) return (0m, 0m);
        return (Math.Min(config.MaxContribution, RoundNearest5Sen(aw * config.EeRate)),
                Math.Min(config.MaxContribution, RoundNearest5Sen(aw * config.ErRate)));
    }

    /// <summary>HRD Corp levy (employer-only), rounded to the sen.</summary>
    public static decimal CalculateHrdf(decimal hrdfWage, HrdfRuleConfig config)
    {
        if (config.Exempt || hrdfWage <= 0m || config.ErRate <= 0m) return 0m;
        return Math.Round(hrdfWage * config.ErRate, 2, MidpointRounding.AwayFromZero);
    }

    /// <summary>Simplified annualized monthly PCB, rounded down to RM 0.05.</summary>
    public static decimal CalculateMonthlyPcb(decimal monthlyTaxableWage, decimal monthlyEpfEmployee, PayrollEmployeeInput employee, PcbRuleConfig config)
    {
        if (employee.MonthlyPcbOverride.HasValue) return employee.MonthlyPcbOverride.Value;
        if (employee.YtdContext != null) return CalculateCumulativeYtdPcb(monthlyTaxableWage, monthlyEpfEmployee, employee, config).PcbMonthly;
        var grossAnnual = Math.Max(0m, monthlyTaxableWage) * 12m;
        var reliefs = config.PersonalRelief
            + Math.Min(config.EpfReliefCap, Math.Max(0m, monthlyEpfEmployee) * 12m)
            + (employee.IsMarriedSpouseNotWorking ? config.SpouseRelief : 0m)
            + Math.Max(0, employee.QualifyingChildren) * config.ChildRelief;
        var chargeable = Math.Max(0m, grossAnnual - reliefs);

        decimal tax = 0m, lower = 0m;
        foreach (var b in config.Brackets)
        {
            if (chargeable <= lower) break;
            tax += (Math.Min(chargeable, b.UpperLimit) - lower) * b.MarginalRate;
            lower = b.UpperLimit;
        }
        if (chargeable <= config.RebateThreshold) tax = Math.Max(0m, tax - config.RebateAmount);
        return Math.Floor(tax / 12m * 20m) / 20m;
    }

    /// <summary>LHDN cumulative YTD PCB/MTD: projects annual income, applies reliefs/brackets/rebates, then spreads the remaining tax over the remaining months.</summary>
    public static PcbCalculationBreakdown CalculateCumulativeYtdPcb(decimal monthlyTaxableWage, decimal monthlyEpfEmployee, PayrollEmployeeInput employee, PcbRuleConfig config)
    {
        var ytd = employee.YtdContext ?? new PcbYtdContext();
        var profile = employee.TaxProfile ?? new StaffTaxProfile();
        int remainingMonths = Math.Max(0, 12 - Math.Clamp(ytd.PayMonth, 1, 12));
        var wage = Math.Max(0m, monthlyTaxableWage);
        var ytdTaxable = Math.Max(0m, ytd.YtdTaxableGross + ytd.YtdBik + wage);
        var projectedAnnual = ytdTaxable + wage * remainingMonths;
        var epfReliefUsed = Math.Min(config.EpfReliefCap, Math.Max(0m, ytd.YtdEpfEmployee) + Math.Max(0m, monthlyEpfEmployee) * (1 + remainingMonths));

        bool married = string.Equals(profile.MaritalStatus, "Married", StringComparison.OrdinalIgnoreCase);
        bool spouseNotWorking = (married && !profile.SpouseWorking) || employee.IsMarriedSpouseNotWorking;
        int under18 = employee.TaxProfile == null ? Math.Max(0, employee.QualifyingChildren) : Math.Max(0, profile.ChildrenUnder18);
        var reliefs = config.PersonalRelief
            + (spouseNotWorking ? config.SpouseRelief : 0m)
            + (profile.IsDisabledSelf ? 7000m : 0m)
            + (married && profile.IsDisabledSpouse ? 6000m : 0m)
            + under18 * config.ChildRelief
            + Math.Max(0, profile.ChildrenHigherEd) * 8000m
            + Math.Max(0, profile.ChildrenDisabled) * 8000m
            + epfReliefUsed
            + Math.Max(0m, profile.AdditionalReliefsAnnual);
        var chargeable = Math.Max(0m, projectedAnnual - reliefs);

        decimal taxBefore = 0m, lower = 0m;
        foreach (var b in config.Brackets)
        {
            if (chargeable <= lower) break;
            taxBefore += (Math.Min(chargeable, b.UpperLimit) - lower) * b.MarginalRate;
            lower = b.UpperLimit;
        }
        decimal rebate = chargeable <= config.RebateThreshold ? config.RebateAmount + (spouseNotWorking ? config.RebateAmount : 0m) : 0m;
        var taxAfter = Math.Max(0m, taxBefore - rebate);

        var ytdZakat = Math.Max(0m, ytd.YtdZakatPaid + profile.ZakatMonthly);
        var rawMonthly = (taxAfter - ytd.YtdPcbPaid) / (remainingMonths + 1) - profile.ZakatMonthly;
        var pcb = employee.MonthlyPcbOverride ?? Math.Max(0m, Math.Floor(rawMonthly * 20m) / 20m);
        return new PcbCalculationBreakdown(pcb, ytdTaxable, projectedAnnual, reliefs, epfReliefUsed, chargeable, taxBefore, ytdZakat, ytd.YtdPcbPaid, remainingMonths);
    }

    /// <summary>Calculates statutory contributions and net pay for one employee.</summary>
    public static PayrollCalculationResult Calculate(
        PayrollEmployeeInput employee,
        IReadOnlyList<PayrollLineInput> lines,
        IReadOnlyDictionary<string, PayCodeRule>? payCodeRules = null,
        EpfRuleConfig? epfConfig = null,
        SocsoRuleConfig? socsoConfig = null,
        EisRuleConfig? eisConfig = null,
        PcbRuleConfig? pcbConfig = null,
        HrdfRuleConfig? hrdfConfig = null)
    {
        var rules = payCodeRules ?? DefaultPayCodeRules;
        var group = ResolveResidencyGroup(employee.IsForeign, employee.AgeYears);
        var epfCfg = epfConfig ?? GetDefaultEpfConfig(group);
        var socsoCfg = socsoConfig ?? GetDefaultSocsoConfig(group);
        var eisCfg = eisConfig ?? GetDefaultEisConfig(group);
        var pcbCfg = pcbConfig ?? GetDefaultPcbConfig();
        var hrdfCfg = hrdfConfig ?? GetDefaultHrdfConfig(group);

        var warnings = new List<string>();
        decimal gross = 0m, nonStat = 0m, epfW = 0m, hrdfW = 0m, socsoW = 0m, eisW = 0m, pcbW = 0m;

        foreach (var line in lines)
        {
            if (!rules.TryGetValue(line.PayCode ?? string.Empty, out var rule))
            {
                warnings.Add($"Unknown pay code: {line.PayCode}");
                continue;
            }
            var amt = Math.Abs(line.Amount);
            var sign = rule.Category is PayrollPayCategory.Earning or PayrollPayCategory.Adjustment ? 1m : -1m;
            if (sign > 0) gross += amt; else nonStat += amt;

            if (line.EpfOverride ?? rule.IsEpfApplicable) epfW += sign * amt;
            if (rule.IsHrdfApplicable) hrdfW += sign * amt;
            if (line.SocsoOverride ?? rule.IsSocsoApplicable) socsoW += sign * amt;
            if (line.EisOverride ?? rule.IsEisApplicable) eisW += sign * amt;
            if (line.PcbOverride ?? rule.IsPcbApplicable) pcbW += sign * amt;
        }

        epfW = Math.Max(0m, epfW); hrdfW = Math.Max(0m, hrdfW); socsoW = Math.Max(0m, socsoW);
        eisW = Math.Max(0m, eisW); pcbW = Math.Max(0m, pcbW);

        var (epfEe, epfEr) = CalculateEpf(epfW, epfCfg, employee.EpfEmployeeRateOverride);
        var (socEe, socEr) = CalculateSocso(socsoW, socsoCfg);
        var (eisEe, eisEr) = CalculateEis(eisW, eisCfg);
        var pcbBreakdown = employee.YtdContext != null ? CalculateCumulativeYtdPcb(pcbW, epfEe, employee, pcbCfg) : null;
        var pcb = pcbBreakdown?.PcbMonthly ?? CalculateMonthlyPcb(pcbW, epfEe, employee, pcbCfg);
        var hrdfEr = CalculateHrdf(hrdfW, hrdfCfg);

        var totalDed = nonStat + epfEe + socEe + eisEe + pcb;
        return new PayrollCalculationResult(employee.StaffId, group, gross, nonStat,
            epfW, epfEe, epfEr, socsoW, socEe, socEr, eisW, eisEe, eisEr,
            pcbW, pcb, totalDed, gross - totalDed, warnings, hrdfW, hrdfEr, pcbBreakdown);
    }

    private static decimal RoundNearest5Sen(decimal value) => Math.Round(value * 20m, 0, MidpointRounding.AwayFromZero) / 20m;

    private static decimal RoundHalfDown5Sen(decimal value) => Math.Floor(value * 20m + 0.499999m) / 20m;
}
