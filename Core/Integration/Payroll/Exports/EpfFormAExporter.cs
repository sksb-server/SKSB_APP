namespace SKSB_App.Core.Integration.Payroll.Exports;

public sealed class EpfFormAExporter : IPayrollExporter
{
    IReadOnlyList<PayrollExportOutput> IPayrollExporter.Generate(PayrollExportRun run) => new[] { Generate(run) };

    public static PayrollExportOutput Generate(PayrollExportRun run)
    {
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        if (string.IsNullOrWhiteSpace(p.EpfEmployerNo))
            warnings.Add("Missing company EPF employer number (company_master.epf_employer_no).");

        var included = new List<PayrollExportLine>();
        foreach (var l in run.OrderedLines)
        {
            if (l.EpfEmp + l.EpfEmpr <= 0m)
            {
                if (l.EpfWage > 0m)
                    warnings.Add($"{l.StaffName} (#{l.StaffId}): EPF wage RM {l.EpfWage:0.00} but zero contribution; excluded from Form A.");
                continue;
            }
            included.Add(l);
            if (string.IsNullOrWhiteSpace(l.EpfNo)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing EPF number.");
            if (string.IsNullOrWhiteSpace(l.PrimaryId)) warnings.Add($"{l.StaffName} (#{l.StaffId}): missing IC/passport.");
            if (l.EpfEmp != decimal.Truncate(l.EpfEmp) || l.EpfEmpr != decimal.Truncate(l.EpfEmpr))
                warnings.Add($"{l.StaffName} (#{l.StaffId}): EPF EE/ER is not whole ringgit (EE {l.EpfEmp:0.00}, ER {l.EpfEmpr:0.00}).");
        }

        decimal sumWages = included.Sum(l => l.EpfWage);
        decimal sumEe = included.Sum(l => l.EpfEmp);
        decimal sumEr = included.Sum(l => l.EpfEmpr);
        string period = $"{run.PayYear:0000}-{run.PayMonth:00}";

        var rows = new List<string>
        {
            PayrollExportWriter.CsvLine(new[]
            {
                "#KWSP_FORM_A", "EmployerNo", p.EpfEmployerNo, "Company", p.LegalCompanyName, "ContributionMonth", period,
                "Records", included.Count.ToString(), "TotalWages", PayrollExportWriter.FmtAmount(sumWages),
                "TotalEE", PayrollExportWriter.FmtAmount(sumEe), "TotalER", PayrollExportWriter.FmtAmount(sumEr),
                "TotalContribution", PayrollExportWriter.FmtAmount(sumEe + sumEr)
            }),
            "EPF No,IC/Passport,Name,Wages,EE,ER"
        };
        foreach (var l in included)
        {
            string epfNo = PayrollExportWriter.DigitsOnly(l.EpfNo);
            if (epfNo.Length == 0) epfNo = l.EpfNo.Trim();
            rows.Add(PayrollExportWriter.CsvLine(new[]
            {
                epfNo, l.PrimaryId, l.StaffName, PayrollExportWriter.FmtAmount(l.EpfWage),
                PayrollExportWriter.FmtAmount(l.EpfEmp), PayrollExportWriter.FmtAmount(l.EpfEmpr)
            }));
        }

        return new PayrollExportOutput(
            $"EPF_FormA_{run.CompanySlug}_{run.PayYear:0000}{run.PayMonth:00}.csv",
            PayrollExportWriter.JoinLines(rows), included.Count, sumEe + sumEr, warnings, "EPF");
    }
}
