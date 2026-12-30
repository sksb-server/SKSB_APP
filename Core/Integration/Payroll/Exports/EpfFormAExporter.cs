namespace SKSB_App.Core.Integration.Payroll.Exports;

using System.Globalization;

public sealed class EpfFormAExporter : IPayrollExporter
{
    IReadOnlyList<PayrollExportOutput> IPayrollExporter.Generate(PayrollExportRun run) => new[] { Generate(run), GenerateFormATxt(run) };

    public static PayrollExportOutput GenerateFormATxt(PayrollExportRun run)
    {
        var warnings = new List<string>();
        var p = run.CompanyProfile;
        if (string.IsNullOrWhiteSpace(p.EpfEmployerNo))
            warnings.Add("Missing company EPF employer number (company_master.epf_employer_no).");
        warnings.Add("KWSP Form A .txt uses the standard i-Akaun 01/02/99 fixed-width layout; verify on first portal upload (Contribution Month = salary month + 1).");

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

        string contribMonth = new DateOnly(run.PayYear, run.PayMonth, 1).AddMonths(1).ToString("MMyyyy", CultureInfo.InvariantCulture);
        var now = DateTime.Now;
        string txnDate = now.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
        string txnTime = now.ToString("HHmmss", CultureInfo.InvariantCulture) + "00";
        string fileRef = now.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture) + "00";

        var lines = new List<string>
        {
            "01" + PayrollExportWriter.PadRightTrunc("EPF MONTHLY FORM A", 20)
                + PayrollExportWriter.PadLeftZero(p.EpfEmployerNo, 19) + contribMonth + "ITB"
                + PayrollExportWriter.PadLeftZero("03", 9) + "000"
                + PayrollExportWriter.PadRightTrunc(p.LegalCompanyName, 40) + PayrollExportWriter.PadRightTrunc("", 20)
                + "N" + txnDate + txnTime + fileRef + "N"
        };
        foreach (var l in included)
        {
            string idNo = (l.PrimaryId ?? string.Empty).Replace("-", "");
            lines.Add("02" + PayrollExportWriter.PadLeftZero(l.EpfNo, 19) + PayrollExportWriter.PadRightTrunc(idNo, 15)
                + PayrollExportWriter.PadRightTrunc(l.StaffName, 40)
                + PayrollExportWriter.FmtSen(l.EpfEmpr, 15) + PayrollExportWriter.FmtSen(l.EpfEmp, 15) + PayrollExportWriter.FmtSen(l.EpfWage, 15));
        }
        lines.Add("99" + included.Count.ToString(CultureInfo.InvariantCulture).PadLeft(7, '0')
            + PayrollExportWriter.FmtSen(sumEr, 15) + PayrollExportWriter.FmtSen(sumEe, 15) + PayrollExportWriter.FmtSen(sumWages, 15));

        return new PayrollExportOutput(
            $"EPF_FormA_{run.CompanySlug}_{run.PayYear:0000}{run.PayMonth:00}.txt",
            PayrollExportWriter.JoinLines(lines), included.Count, sumEe + sumEr, warnings, "KWSP_FORM_A_TXT");
    }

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
