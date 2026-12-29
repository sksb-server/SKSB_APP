namespace SKSB_App.Core.Integration.Payroll.Exports;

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

        var lines = new List<string>
        {
            $"H|{PayrollExportWriter.PipeCell(p.EffectiveLhdnEmployerNo)}|{run.PayYear:0000}|{run.PayMonth:00}|{included.Count}|{Fmt(sumPcb)}|{Fmt(sumCp38)}|{Fmt(sumPcb + sumCp38)}"
        };
        foreach (var l in included)
            lines.Add($"D|{PayrollExportWriter.PipeCell(NormalizeTaxNo(l.TaxNo))}|{PayrollExportWriter.PipeCell(l.StaffName)}|{PayrollExportWriter.PipeCell(l.Nric)}|{PayrollExportWriter.PipeCell(l.Passport)}|{Fmt(l.Pcb)}|{Fmt(l.Cp38)}");

        return new PayrollExportOutput($"LHDN_ePCB_{Stamp(run)}.txt", PayrollExportWriter.JoinLines(lines),
            included.Count, sumPcb + sumCp38, warnings, "LHDN_EPCB");
    }
}
