namespace SKSB_App.Core.Integration.Payroll.Exports;

using System.Globalization;

public sealed class LhdnPcbExporter : IPayrollExporter
{
    IReadOnlyList<PayrollExportOutput> IPayrollExporter.Generate(PayrollExportRun run) => GenerateAll(run);

    public static IReadOnlyList<PayrollExportOutput> GenerateAll(PayrollExportRun run) =>
        new[] { GenerateCsv(run), GenerateCp39Txt(run) };

    private static string Stamp(PayrollExportRun r) => $"{r.CompanySlug}_{r.PayYear:0000}{r.PayMonth:00}";
    private static string Fmt(decimal v) => PayrollExportWriter.FmtAmount(v);

    private static string NormalizeTaxNo(string? taxNo) => (taxNo ?? string.Empty).Trim().ToUpperInvariant();

    private static List<PayrollExportLine> Select(PayrollExportRun run, List<string> warnings)
    {
        var p = run.CompanyProfile;
        if (string.IsNullOrWhiteSpace(p.EffectiveLhdnEmployerNo))
            warnings.Add("Missing LHDN employer number (company_master.lhdn_employer_no) and TIN fallback.");
        else if (string.IsNullOrWhiteSpace(p.LhdnEmployerNo))
            warnings.Add("company_master.lhdn_employer_no is blank; falling back to company TIN. Populate lhdn_employer_no (E-number) for CP39 submissions.");

        var included = run.OrderedLines.Where(l => l.Pcb + l.Cp38 > 0m).ToList();
        foreach (var l in included)
        {
            if (string.IsNullOrWhiteSpace(l.TaxNo)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing income tax number.");
            if (string.IsNullOrWhiteSpace(l.PrimaryId)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing IC/passport.");
        }
        return included;
    }

    public static PayrollExportOutput GenerateCsv(PayrollExportRun run)
    {
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        var included = Select(run, warnings);
        decimal sumPcb = included.Sum(l => l.Pcb);
        decimal sumCp38 = included.Sum(l => l.Cp38);

        var rows = new List<string>
        {
            PayrollExportWriter.CsvLine(new[]
            {
                "#LHDN_CP39", "EmployerNo", p.EffectiveLhdnEmployerNo, "TIN", p.Tin, "Company", p.LegalCompanyName,
                "Period", $"{run.PayYear:0000}-{run.PayMonth:00}", "Records", included.Count.ToString(),
                "TotalPCB", Fmt(sumPcb), "TotalCP38", Fmt(sumCp38), "GrandTotal", Fmt(sumPcb + sumCp38)
            }),
            "Tax No,Name,IC,PCB,CP38"
        };
        foreach (var l in included)
            rows.Add(PayrollExportWriter.CsvLine(new[] { NormalizeTaxNo(l.TaxNo), l.StaffName, l.PrimaryId, Fmt(l.Pcb), Fmt(l.Cp38) }));

        return new PayrollExportOutput($"LHDN_CP39_{Stamp(run)}.csv", PayrollExportWriter.JoinLines(rows),
            included.Count, sumPcb + sumCp38, warnings, "LHDN_PCB");
    }

    public static PayrollExportOutput GenerateCp39Txt(PayrollExportRun run)
    {
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        var included = Select(run, warnings);
        decimal sumPcb = included.Sum(l => l.Pcb);
        decimal sumCp38 = included.Sum(l => l.Cp38);

        string empDigits = PayrollExportWriter.PadLeftZero(p.EffectiveLhdnEmployerNo, 10);
        bool hasEmpDigits = PayrollExportWriter.DigitsOnly(p.EffectiveLhdnEmployerNo).Length > 0;
        int pcbCount = included.Count(l => l.Pcb > 0m);
        int cp38Count = included.Count(l => l.Cp38 > 0m);

        var lines = new List<string>
        {
            "H" + empDigits + empDigits + $"{run.PayYear:0000}" + $"{run.PayMonth:00}"
                + PayrollExportWriter.FmtSen(sumPcb, 10) + pcbCount.ToString(CultureInfo.InvariantCulture).PadLeft(5, '0')
                + PayrollExportWriter.FmtSen(sumCp38, 10) + cp38Count.ToString(CultureInfo.InvariantCulture).PadLeft(5, '0')
        };
        foreach (var l in included)
            lines.Add("D" + PayrollExportWriter.PadLeftZero(NormalizeTaxNo(l.TaxNo), 10) + "0"
                + PayrollExportWriter.PadRightTrunc(l.StaffName, 60)
                + PayrollExportWriter.PadRightTrunc("", 12)
                + PayrollExportWriter.PadRightTrunc(PayrollExportWriter.DigitsOnly(l.Nric), 12)
                + PayrollExportWriter.PadRightTrunc(l.Passport, 12)
                + PayrollExportWriter.PadRightTrunc("", 2)
                + PayrollExportWriter.FmtSen(l.Pcb, 9) + PayrollExportWriter.FmtSen(l.Cp38, 9));

        string fileName = hasEmpDigits
            ? $"{empDigits}{run.PayMonth:00}_{run.PayYear:0000}.txt"
            : $"LHDN_ePCB_{Stamp(run)}.txt";
        return new PayrollExportOutput(fileName, PayrollExportWriter.JoinLines(lines),
            included.Count, sumPcb + sumCp38, warnings, "LHDN_EPCB");
    }
}
