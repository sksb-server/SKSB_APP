namespace SKSB_App.Core.Integration.Payroll.Exports;

public sealed class SocsoEisExporter : IPayrollExporter
{
    IReadOnlyList<PayrollExportOutput> IPayrollExporter.Generate(PayrollExportRun run) => GenerateAll(run);

    public static IReadOnlyList<PayrollExportOutput> GenerateAll(PayrollExportRun run) =>
        new[] { GenerateForm8ACsv(run), GenerateEisCsv(run), GenerateAssistTxt(run) };

    // =========================================================================
    // HELPERS
    // =========================================================================
    internal static bool IsEisExempt(PayrollExportLine l) =>
        l.IsForeign || l.ResidencyGroup != PayrollResidencyGroup.LocalUnder60
        || (l.AgeYears.HasValue && (l.AgeYears.Value < 18 || l.AgeYears.Value >= 60));

    internal static string GetEmploymentStatus(PayrollExportLine l, PayrollExportRun r)
    {
        if (l.JoinDate.HasValue && l.JoinDate.Value >= r.PeriodStart && l.JoinDate.Value <= r.PeriodEnd) return "N";
        if (l.ResignDate.HasValue && l.ResignDate.Value >= r.PeriodStart && l.ResignDate.Value <= r.PeriodEnd) return "R";
        return "A";
    }

    private static string Fmt(decimal v) => PayrollExportWriter.FmtAmount(v);
    private static string Period(PayrollExportRun r) => $"{r.PayYear:0000}-{r.PayMonth:00}";
    private static string Stamp(PayrollExportRun r) => $"{r.CompanySlug}_{r.PayYear:0000}{r.PayMonth:00}";

    // =========================================================================
    // SOCSO FORM 8A
    // =========================================================================
    public static PayrollExportOutput GenerateForm8ACsv(PayrollExportRun run)
    {
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        if (string.IsNullOrWhiteSpace(p.SocsoEmployerNo))
            warnings.Add("Missing company SOCSO employer code (company_master.socso_employer_no).");

        var included = new List<PayrollExportLine>();
        foreach (var l in run.OrderedLines)
        {
            if (l.SocsoEmp + l.SocsoEmpr <= 0m) continue;
            included.Add(l);

            if (l.ResidencyGroup == PayrollResidencyGroup.Local60Plus && l.SocsoEmp > 0m)
                warnings.Add($"{l.StaffName} (#{l.StaffId}): Local 60+ must be Category 2 (EE = 0.00), found EE RM {l.SocsoEmp:0.00}.");
            else if (l.ResidencyGroup == PayrollResidencyGroup.LocalUnder60 && l.SocsoEmp == 0m && l.SocsoEmpr > 0m)
                warnings.Add($"{l.StaffName} (#{l.StaffId}): Local under 60 has EE = 0.00 with ER RM {l.SocsoEmpr:0.00}; possible Category 2 mismatch.");
            if (l.ResidencyGroup == PayrollResidencyGroup.Foreign && string.IsNullOrWhiteSpace(l.Passport))
                warnings.Add($"{l.StaffName} (#{l.StaffId}): foreign worker has no passport number.");
            if (string.IsNullOrWhiteSpace(l.SocsoNo)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing SOCSO number.");
            if (string.IsNullOrWhiteSpace(l.PrimaryId)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing IC/passport.");
        }

        decimal sumEe = included.Sum(l => l.SocsoEmp);
        decimal sumEr = included.Sum(l => l.SocsoEmpr);
        var rows = new List<string>
        {
            PayrollExportWriter.CsvLine(new[]
            {
                "#PERKESO_FORM_8A", "EmployerCode", p.SocsoEmployerNo, "Company", p.LegalCompanyName, "Period", Period(run),
                "Records", included.Count.ToString(), "TotalEE", Fmt(sumEe), "TotalER", Fmt(sumEr), "Total", Fmt(sumEe + sumEr)
            }),
            "SOCSO No,IC,Name,Wages,EE,ER"
        };
        foreach (var l in included)
            rows.Add(PayrollExportWriter.CsvLine(new[] { l.SocsoNo, l.PrimaryId, l.StaffName, Fmt(l.SocsoWage), Fmt(l.SocsoEmp), Fmt(l.SocsoEmpr) }));

        return new PayrollExportOutput($"SOCSO_Form8A_{Stamp(run)}.csv", PayrollExportWriter.JoinLines(rows),
            included.Count, sumEe + sumEr, warnings, "SOCSO");
    }

    // =========================================================================
    // EIS (SIP)
    // =========================================================================
    public static PayrollExportOutput GenerateEisCsv(PayrollExportRun run)
    {
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        if (string.IsNullOrWhiteSpace(p.EffectiveEisEmployerNo))
            warnings.Add("Missing company EIS employer code (company_master.eis_employer_no / socso_employer_no).");

        var included = new List<PayrollExportLine>();
        foreach (var l in run.OrderedLines)
        {
            if (IsEisExempt(l))
            {
                if (l.EisEmp + l.EisEmpr > 0m)
                    warnings.Add($"ERROR: {l.StaffName} (#{l.StaffId}) is EIS-exempt ({l.ResidencyGroup}) but has EIS EE={l.EisEmp:0.00}/ER={l.EisEmpr:0.00}; excluded from EIS file.");
                continue;
            }
            if (l.EisEmp + l.EisEmpr <= 0m) continue;
            included.Add(l);
            if (string.IsNullOrWhiteSpace(l.SocsoNo)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing SOCSO number.");
            if (string.IsNullOrWhiteSpace(l.PrimaryId)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing IC/passport.");
        }

        decimal sumEe = included.Sum(l => l.EisEmp);
        decimal sumEr = included.Sum(l => l.EisEmpr);
        var rows = new List<string>
        {
            PayrollExportWriter.CsvLine(new[]
            {
                "#PERKESO_EIS_SIP", "EmployerCode", p.EffectiveEisEmployerNo, "Company", p.LegalCompanyName, "Period", Period(run),
                "Records", included.Count.ToString(), "TotalEE", Fmt(sumEe), "TotalER", Fmt(sumEr), "Total", Fmt(sumEe + sumEr)
            }),
            "SOCSO No,IC,Name,Wages,EE,ER"
        };
        foreach (var l in included)
            rows.Add(PayrollExportWriter.CsvLine(new[] { l.SocsoNo, l.PrimaryId, l.StaffName, Fmt(l.EisWage), Fmt(l.EisEmp), Fmt(l.EisEmpr) }));

        return new PayrollExportOutput($"EIS_SIP_{Stamp(run)}.csv", PayrollExportWriter.JoinLines(rows),
            included.Count, sumEe + sumEr, warnings, "EIS");
    }

    // =========================================================================
    // PERKESO ASSIST (TXT)
    // =========================================================================
    public static PayrollExportOutput GenerateAssistTxt(PayrollExportRun run)
    {
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        if (string.IsNullOrWhiteSpace(p.SocsoEmployerNo))
            warnings.Add("Missing company SOCSO employer code (company_master.socso_employer_no).");

        var rowsData = new List<(PayrollExportLine L, decimal EisEe, decimal EisEr)>();
        foreach (var l in run.OrderedLines)
        {
            bool eisExempt = IsEisExempt(l);
            decimal eisEe = eisExempt ? 0m : l.EisEmp;
            decimal eisEr = eisExempt ? 0m : l.EisEmpr;
            if (eisExempt && l.EisEmp + l.EisEmpr > 0m)
                warnings.Add($"ERROR: {l.StaffName} (#{l.StaffId}) is EIS-exempt ({l.ResidencyGroup}) but has EIS EE={l.EisEmp:0.00}/ER={l.EisEmpr:0.00}; emitted as 0.00.");
            if (l.SocsoEmp + l.SocsoEmpr + eisEe + eisEr <= 0m) continue;
            rowsData.Add((l, eisEe, eisEr));
            if (string.IsNullOrWhiteSpace(l.SocsoNo)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing SOCSO number.");
            if (string.IsNullOrWhiteSpace(l.PrimaryId)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing IC/passport.");
        }

        if (string.IsNullOrWhiteSpace(p.Brn))
            warnings.Add("Company BRN/MyCoID (company_master.brn) is blank; the optional SSM column in the PERKESO .txt will be empty.");

        decimal socso = rowsData.Sum(r => r.L.SocsoEmp + r.L.SocsoEmpr);
        decimal eis = rowsData.Sum(r => r.EisEe + r.EisEr);
        var lines = new List<string>();
        foreach (var (l, eisEe, eisEr) in rowsData)
        {
            decimal wage = Math.Max(l.SocsoWage, l.EisWage);
            string idClean = !l.IsForeign && !string.IsNullOrWhiteSpace(l.Nric)
                ? PayrollExportWriter.DigitsOnly(l.Nric)
                : (l.PrimaryId ?? string.Empty).Trim();
            lines.Add(PayrollExportWriter.PadRightTrunc(p.SocsoEmployerNo, 12)
                + PayrollExportWriter.PadRightTrunc(p.Brn, 20)
                + PayrollExportWriter.PadRightTrunc(idClean, 12)
                + PayrollExportWriter.PadRightTrunc(l.StaffName, 60)
                + $"{run.PayMonth:00}{run.PayYear:0000}"
                + PayrollExportWriter.FmtSen(wage, 14)
                + PayrollExportWriter.FmtSen(l.SocsoEmpr, 14)
                + PayrollExportWriter.FmtSen(l.SocsoEmp, 14)
                + PayrollExportWriter.FmtSen(eisEr, 14)
                + PayrollExportWriter.FmtSen(eisEe, 14)
                + PayrollExportWriter.FmtSen(0m, 14)
                + GetEmploymentStatus(l, run));
        }

        return new PayrollExportOutput($"PERKESO_Assist_{Stamp(run)}.txt", PayrollExportWriter.JoinLines(lines),
            rowsData.Count, socso + eis, warnings, "PERKESO_ASSIST");
    }
}
