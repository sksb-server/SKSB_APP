namespace SKSB_App.Core.Integration.Accounting.Reports;

using System.Globalization;
using System.Net;
using System.Text;
using SKSB_App.Core.Integration.Database;

/// <summary>
/// Convention: output (collected) tax lines carry the plain tax type (e.g. SERVICE_TAX); input (paid) tax lines carry
/// a TaxType prefixed with "INPUT_" (e.g. INPUT_SERVICE_TAX). Amounts are signed net (credit notes reduce them).
/// </summary>
public sealed record SstTaxLineSummary(string TaxCode, string Description, string TaxType, decimal RatePct,
    decimal TaxableAmount, decimal TaxAmount, int LineCount);

public sealed record Sst02Report(long CompanyId, string CompanyName, string SstRegNo, DateTime PeriodFrom,
    DateTime PeriodTo, IReadOnlyList<SstTaxLineSummary> OutputLines, IReadOnlyList<SstTaxLineSummary> InputLines,
    decimal TotalOutputTax, decimal TotalInputTax, decimal NetTaxPayable);

public static class SstReportGenerator
{
    public const string InputPrefix = "INPUT_";
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    private static readonly CultureInfo My = CultureInfo.GetCultureInfo("en-MY");

    private static decimal R(decimal x) => Math.Round(x, 2, MidpointRounding.AwayFromZero);
    private static string E(string? s) => WebUtility.HtmlEncode(s ?? string.Empty);

    public static bool IsInputLine(SstTaxLineSummary l) =>
        (l.TaxType ?? "").StartsWith(InputPrefix, StringComparison.OrdinalIgnoreCase);

    public static Sst02Report BuildReport(long companyId, string companyName, string sstRegNo, DateTime from, DateTime to,
        IReadOnlyList<SstTaxLineSummary> lines)
    {
        var output = lines.Where(l => !IsInputLine(l)).OrderBy(l => l.TaxCode, StringComparer.Ordinal).ToList();
        var input = lines.Where(IsInputLine).OrderBy(l => l.TaxCode, StringComparer.Ordinal).ToList();
        var tout = R(output.Sum(l => l.TaxAmount));
        var tin = R(input.Sum(l => l.TaxAmount));
        return new Sst02Report(companyId, companyName ?? "", sstRegNo ?? "", from, to, output, input, tout, tin, R(tout - tin));
    }

    private static string Csv(string? v)
    {
        if (string.IsNullOrEmpty(v)) return "";
        return v.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0 ? "\"" + v.Replace("\"", "\"\"") + "\"" : v;
    }

    private static string N(decimal v) => R(v).ToString("0.00", Inv);

    public static string RenderSst02Csv(Sst02Report report)
    {
        var sb = new StringBuilder();
        sb.Append("SST-02 Return\r\n");
        sb.Append("Company,").Append(Csv(report.CompanyName)).Append("\r\n");
        sb.Append("SST Reg No,").Append(Csv(report.SstRegNo)).Append("\r\n");
        sb.Append("Period,").Append(report.PeriodFrom.ToString("yyyy-MM-dd", Inv)).Append(" to ")
          .Append(report.PeriodTo.ToString("yyyy-MM-dd", Inv)).Append("\r\n\r\n");
        sb.Append("Section,Tax Code,Description,Tax Type,Rate %,Taxable Amount,Tax Amount,Lines\r\n");
        void Sec(string name, IReadOnlyList<SstTaxLineSummary> list)
        {
            foreach (var l in list)
                sb.Append(Csv(name)).Append(',').Append(Csv(l.TaxCode)).Append(',').Append(Csv(l.Description)).Append(',')
                  .Append(Csv(l.TaxType)).Append(',').Append(l.RatePct.ToString("0.###", Inv)).Append(',')
                  .Append(N(l.TaxableAmount)).Append(',').Append(N(l.TaxAmount)).Append(',')
                  .Append(l.LineCount.ToString(Inv)).Append("\r\n");
        }
        Sec("Output", report.OutputLines);
        Sec("Input", report.InputLines);
        sb.Append("Total Output Tax,,,,,,").Append(N(report.TotalOutputTax)).Append("\r\n");
        sb.Append("Total Input Tax,,,,,,").Append(N(report.TotalInputTax)).Append("\r\n");
        sb.Append("Net Tax Payable,,,,,,").Append(N(report.NetTaxPayable)).Append("\r\n");
        return sb.ToString();
    }

    public static string RenderSst02Html(Sst02Report report)
    {
        string M(decimal v) => R(v).ToString("N2", My);
        var sb = new StringBuilder();
        sb.Append("<!DOCTYPE html><html><head><meta charset=\"utf-8\"/><title>SST-02</title><style>")
          .Append("@page{size:A4;margin:14mm}body{font-family:Segoe UI,Arial,sans-serif;font-size:11px}")
          .Append("table{border-collapse:collapse;width:100%;margin-bottom:12px}th{background:#eee}")
          .Append("th,td{border:1px solid #ccc;padding:3px 5px}.r{text-align:right}</style></head><body>")
          .Append("<h2>SST-02 Return Worksheet</h2><p><b>").Append(E(report.CompanyName)).Append("</b><br/>SST Reg No: ")
          .Append(E(string.IsNullOrWhiteSpace(report.SstRegNo) ? "(not set)" : report.SstRegNo)).Append("<br/>Period: ")
          .Append(report.PeriodFrom.ToString("dd/MM/yyyy", Inv)).Append(" - ")
          .Append(report.PeriodTo.ToString("dd/MM/yyyy", Inv)).Append("</p>");
        void Sec(string title, IReadOnlyList<SstTaxLineSummary> list, decimal total)
        {
            sb.Append("<h3>").Append(E(title)).Append("</h3><table><thead><tr><th>Tax Code</th><th>Description</th>")
              .Append("<th>Type</th><th class=\"r\">Rate %</th><th class=\"r\">Taxable (RM)</th><th class=\"r\">Tax (RM)</th>")
              .Append("<th class=\"r\">Lines</th></tr></thead><tbody>");
            foreach (var l in list)
                sb.Append("<tr><td>").Append(E(l.TaxCode)).Append("</td><td>").Append(E(l.Description)).Append("</td><td>")
                  .Append(E(l.TaxType)).Append("</td><td class=\"r\">").Append(l.RatePct.ToString("0.###", My))
                  .Append("</td><td class=\"r\">").Append(M(l.TaxableAmount)).Append("</td><td class=\"r\">")
                  .Append(M(l.TaxAmount)).Append("</td><td class=\"r\">").Append(l.LineCount).Append("</td></tr>");
            sb.Append("<tr><th colspan=\"5\">Total</th><th class=\"r\">").Append(M(total)).Append("</th><th></th></tr></tbody></table>");
        }
        Sec("Output Tax (Collected)", report.OutputLines, report.TotalOutputTax);
        Sec("Input Tax (Paid)", report.InputLines, report.TotalInputTax);
        sb.Append("<h3>Net Tax Payable: RM ").Append(M(report.NetTaxPayable)).Append("</h3></body></html>");
        return sb.ToString();
    }
}

public sealed class SstReportService
{
    private sealed class SstDto
    {
        public string TaxCode { get; set; } = "";
        public string Description { get; set; } = "";
        public string TaxType { get; set; } = "";
        public decimal RatePct { get; set; }
        public bool IsOutput { get; set; }
        public decimal Taxable { get; set; }
        public decimal Tax { get; set; }
        public int LineCount { get; set; }
    }

    private readonly PostgreSqlService _db;

    public SstReportService(PostgreSqlService db)
    {
        _db = db ?? throw new ArgumentNullException(nameof(db));
    }

    public Sst02Report GetSst02Report(long companyId, DateTime from, DateTime to,
        string status = AccountingStatuses.Posted)
    {
        var statusFilter = string.IsNullOrWhiteSpace(status) ? AccountingStatuses.Posted : status.Trim();

        var name = _db.Query<string>(
            "SELECT COALESCE(NULLIF(TRIM(legal_company_name), ''), 'Company ' || company_id::text) FROM public.company_master WHERE company_id = @CompanyId",
            new { CompanyId = companyId }).FirstOrDefault() ?? $"Company {companyId}";

        string sstReg;
        try
        {
            sstReg = _db.Query<string>(
                "SELECT COALESCE(sst_reg_no, '') FROM public.accounting_company_settings WHERE company_id = @CompanyId",
                new { CompanyId = companyId }).FirstOrDefault() ?? "";
        }
        catch (Exception)
        {
            sstReg = ""; // column/table not migrated yet
        }

        // Direction: lines on REVENUE accounts are output tax; everything else is input tax.
        // Sign: a line moves tax in its natural direction when credit (output) / debit (input); the opposite reduces it.
        const string sql = @"
SELECT tc.tax_code AS TaxCode, tc.description AS Description, tc.tax_type AS TaxType, tc.rate_pct AS RatePct,
       (COALESCE(a.account_category, '') = 'REVENUE') AS IsOutput,
       COALESCE(SUM(CASE WHEN (COALESCE(a.account_category, '') = 'REVENUE') = (jl.credit > 0)
                         THEN jl.debit + jl.credit ELSE -(jl.debit + jl.credit) END), 0) AS Taxable,
       COALESCE(SUM(CASE WHEN (COALESCE(a.account_category, '') = 'REVENUE') = (jl.credit > 0)
                         THEN ABS(jl.tax_amount) ELSE -ABS(jl.tax_amount) END), 0) AS Tax,
       COUNT(*)::int AS LineCount
FROM public.journal_lines jl
JOIN public.journal_entries je ON je.journal_id = jl.journal_id
JOIN public.accounting_tax_codes tc ON tc.tax_code = jl.tax_code
LEFT JOIN public.accounting_accounts a ON a.company_id = jl.company_id AND a.gl_code = jl.gl_code
WHERE jl.company_id = @CompanyId AND je.status = @Status AND je.doc_date >= @From AND je.doc_date <= @To
  AND tc.tax_type IN ('SALES_TAX', 'SERVICE_TAX')
GROUP BY tc.tax_code, tc.description, tc.tax_type, tc.rate_pct, (COALESCE(a.account_category, '') = 'REVENUE')
ORDER BY tc.tax_code;";

        var data = _db.Query<SstDto>(sql,
            new { CompanyId = companyId, From = from.Date, To = to.Date, Status = statusFilter });

        var lines = data.Select(d => new SstTaxLineSummary(d.TaxCode, d.Description,
            d.IsOutput ? d.TaxType : SstReportGenerator.InputPrefix + d.TaxType,
            d.RatePct, d.Taxable, d.Tax, d.LineCount)).ToList();

        return SstReportGenerator.BuildReport(companyId, name, sstReg, from, to, lines);
    }
}
