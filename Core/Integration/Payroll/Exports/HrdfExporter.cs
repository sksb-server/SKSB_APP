namespace SKSB_App.Core.Integration.Payroll.Exports;

public sealed class HrdfExporter : IPayrollExporter
{
    IReadOnlyList<PayrollExportOutput> IPayrollExporter.Generate(PayrollExportRun run) => new[] { Generate(run) };

    public static PayrollExportOutput Generate(PayrollExportRun run)
    {
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        string period = $"{run.PayYear:0000}-{run.PayMonth:00}";
        string fileName = $"HRDF_Levy_{run.CompanySlug}_{run.PayYear:0000}{run.PayMonth:00}.csv";

        if (p.HrdfExempt)
        {
            warnings.Add($"Company '{run.Company}' is exempt from HRD Corp levy (company_master.hrdf_exempt = true); zero levy payable.");
            foreach (var l in run.OrderedLines.Where(x => x.HrdfEmpr > 0m))
                warnings.Add($"{l.StaffName} (#{l.StaffId}): HRDF RM {l.HrdfEmpr:0.00} recorded although the company is HRDF-exempt.");

            var exemptRows = new List<string>
            {
                PayrollExportWriter.CsvLine(new[] { "#HRDF_EXEMPT_NOTICE", "Company", p.LegalCompanyName, "BRN", p.Brn, "Period", period, "Status", "EXEMPT", "TotalLevy", "0.00" }),
                "Notice",
                "\"Exempt from HRD Corp levy (company_master.hrdf_exempt = true). No submission required.\""
            };
            return new PayrollExportOutput(fileName, PayrollExportWriter.JoinLines(exemptRows), 0, 0m, warnings, "HRDF");
        }

        if (string.IsNullOrWhiteSpace(p.EffectiveHrdfEmployerNo))
            warnings.Add("Missing HRDF employer number (company_master.hrdf_employer_no) and BRN fallback.");

        warnings.Add("HRD Corp levy CSV is for reconciliation and e-TRiS portal entry; verify portal upload template on first submission.");

        var included = new List<PayrollExportLine>();
        foreach (var l in run.OrderedLines)
        {
            if (l.IsForeign)
            {
                if (l.HrdfEmpr > 0m)
                    warnings.Add($"ERROR: {l.StaffName} (#{l.StaffId}) is foreign (HRDF-exempt) but has HRDF RM {l.HrdfEmpr:0.00}; excluded.");
                continue;
            }
            if (l.HrdfWage > 0m || l.HrdfEmpr > 0m) included.Add(l);
        }

        decimal sumWages = included.Sum(l => l.HrdfWage);
        decimal sumLevy = included.Sum(l => l.HrdfEmpr);
        var rows = new List<string>
        {
            PayrollExportWriter.CsvLine(new[]
            {
                "#HRDF_LEVY_SUMMARY", "EmployerNo", p.EffectiveHrdfEmployerNo, "Company", p.LegalCompanyName, "BRN", p.Brn, "Period", period,
                "MalaysianHeadcount", included.Count.ToString(), "TotalHrdfWages", PayrollExportWriter.FmtAmount(sumWages),
                "TotalLevy", PayrollExportWriter.FmtAmount(sumLevy)
            }),
            "Staff ID,IC,Name,Residency,HRDF Wages,HRDF Levy (ER)"
        };
        foreach (var l in included)
            rows.Add(PayrollExportWriter.CsvLine(new[]
            {
                l.StaffId.ToString(), l.Nric, l.StaffName, l.ResidencyGroup.ToString(),
                PayrollExportWriter.FmtAmount(l.HrdfWage), PayrollExportWriter.FmtAmount(l.HrdfEmpr)
            }));

        return new PayrollExportOutput(fileName, PayrollExportWriter.JoinLines(rows), included.Count, sumLevy, warnings, "HRDF");
    }
}
