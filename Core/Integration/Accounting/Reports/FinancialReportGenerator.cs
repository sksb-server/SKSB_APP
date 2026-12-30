namespace SKSB_App.Core.Integration.Accounting.Reports;

using System.Globalization;
using System.Net;
using System.Text;
using Dapper;
using SKSB_App.Core.Integration.Database;

public sealed record TrialBalanceRow(string GlCode, string Description, string AccountCategory,
    decimal OpeningDebit, decimal OpeningCredit, decimal PeriodDebit, decimal PeriodCredit,
    decimal ClosingDebit, decimal ClosingCredit);

public sealed record GeneralLedgerRow(DateTime DocDate, string DocType, string DocNo, string GlCode, string Description,
    string ProjectCode, string VehiclePlate, decimal Debit, decimal Credit, decimal RunningBalance);

public sealed record FinancialStatementRow(string GlCode, string Description, string AccountCategory, decimal Amount);

public sealed record ProfitAndLossReport(long CompanyId, DateTime PeriodFrom, DateTime PeriodTo,
    IReadOnlyList<FinancialStatementRow> Revenue, IReadOnlyList<FinancialStatementRow> Cogs,
    IReadOnlyList<FinancialStatementRow> Expenses, decimal TotalRevenue, decimal TotalCogs, decimal GrossProfit,
    decimal TotalExpenses, decimal NetProfit);

public sealed record BalanceSheetReport(long CompanyId, DateTime AsOfDate, IReadOnlyList<FinancialStatementRow> Assets,
    IReadOnlyList<FinancialStatementRow> Liabilities, IReadOnlyList<FinancialStatementRow> Equity,
    decimal TotalAssets, decimal TotalLiabilities, decimal TotalEquity, decimal CurrentEarnings, decimal CheckDifference);

public sealed record AgingBucketRow(long PartyCompanyId, string PartyName, decimal Current, decimal Days1To30,
    decimal Days31To60, decimal Days61To90, decimal DaysOver90, decimal Total);

public sealed record AuditorPackExport(long CompanyId, DateTime PeriodFrom, DateTime PeriodTo, string TrialBalanceCsv,
    string GeneralLedgerCsv, string ProfitAndLossCsv, string BalanceSheetCsv, string ArAgingCsv, string ApAgingCsv);

// ============================================================================
// Pure calculators + formatters
// ============================================================================
public static class FinancialReportGenerator
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    private static readonly CultureInfo My = CultureInfo.GetCultureInfo("en-MY");

    private static decimal R(decimal x) => Math.Round(x, 2, MidpointRounding.AwayFromZero);
    private static string N(decimal x) => R(x).ToString("0.00", Inv);
    private static string Dt(DateTime d) => d.ToString("yyyy-MM-dd", Inv);
    private static string E(string? s) => WebUtility.HtmlEncode(s ?? string.Empty);

    public static string EscapeCsv(string? value)
    {
        if (string.IsNullOrEmpty(value)) return string.Empty;
        return value.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0
            ? "\"" + value.Replace("\"", "\"\"") + "\""
            : value;
    }

    private static void Row(StringBuilder sb, params string?[] cells)
    {
        sb.Append(string.Join(",", cells.Select(EscapeCsv))).Append("\r\n");
    }

    // ---- Trial balance ----------------------------------------------------
    public static string RenderTrialBalanceCsv(IReadOnlyList<TrialBalanceRow> rows)
    {
        var sb = new StringBuilder();
        Row(sb, "GL Code", "Description", "Category", "Opening Debit", "Opening Credit", "Period Debit", "Period Credit",
            "Closing Debit", "Closing Credit");
        foreach (var r in rows)
            Row(sb, r.GlCode, r.Description, r.AccountCategory, N(r.OpeningDebit), N(r.OpeningCredit), N(r.PeriodDebit),
                N(r.PeriodCredit), N(r.ClosingDebit), N(r.ClosingCredit));
        Row(sb, "TOTAL", "", "", N(rows.Sum(x => x.OpeningDebit)), N(rows.Sum(x => x.OpeningCredit)),
            N(rows.Sum(x => x.PeriodDebit)), N(rows.Sum(x => x.PeriodCredit)),
            N(rows.Sum(x => x.ClosingDebit)), N(rows.Sum(x => x.ClosingCredit)));
        return sb.ToString();
    }

    public static string RenderTrialBalanceHtml(string companyName, DateTime periodFrom, DateTime periodTo,
        IReadOnlyList<TrialBalanceRow> rows)
    {
        string M(decimal v) => v == 0m ? "" : R(v).ToString("N2", My);
        var sb = new StringBuilder();
        sb.Append("<!DOCTYPE html><html><head><meta charset=\"utf-8\"/><title>Trial Balance</title><style>")
          .Append("body{font-family:Segoe UI,Arial,sans-serif;font-size:11px}table{border-collapse:collapse;width:100%}")
          .Append("th{background:#eee}th,td{border:1px solid #ccc;padding:3px 5px}.r{text-align:right}")
          .Append("@page{size:A4 landscape;margin:12mm}</style></head><body><h2>").Append(E(companyName))
          .Append("</h2><h3>Trial Balance: ").Append(Dt(periodFrom)).Append(" to ").Append(Dt(periodTo)).Append("</h3>")
          .Append("<table><thead><tr><th rowspan=\"2\">GL Code</th><th rowspan=\"2\">Description</th>")
          .Append("<th colspan=\"2\">Opening</th><th colspan=\"2\">Period</th><th colspan=\"2\">Closing</th></tr><tr>")
          .Append("<th>Debit</th><th>Credit</th><th>Debit</th><th>Credit</th><th>Debit</th><th>Credit</th></tr></thead><tbody>");
        foreach (var r in rows)
            sb.Append("<tr><td>").Append(E(r.GlCode)).Append("</td><td>").Append(E(r.Description)).Append("</td>")
              .Append("<td class=\"r\">").Append(M(r.OpeningDebit)).Append("</td><td class=\"r\">").Append(M(r.OpeningCredit))
              .Append("</td><td class=\"r\">").Append(M(r.PeriodDebit)).Append("</td><td class=\"r\">").Append(M(r.PeriodCredit))
              .Append("</td><td class=\"r\">").Append(M(r.ClosingDebit)).Append("</td><td class=\"r\">").Append(M(r.ClosingCredit))
              .Append("</td></tr>");
        sb.Append("<tr><th colspan=\"2\">TOTAL</th>")
          .Append("<th class=\"r\">").Append(R(rows.Sum(x => x.OpeningDebit)).ToString("N2", My)).Append("</th>")
          .Append("<th class=\"r\">").Append(R(rows.Sum(x => x.OpeningCredit)).ToString("N2", My)).Append("</th>")
          .Append("<th class=\"r\">").Append(R(rows.Sum(x => x.PeriodDebit)).ToString("N2", My)).Append("</th>")
          .Append("<th class=\"r\">").Append(R(rows.Sum(x => x.PeriodCredit)).ToString("N2", My)).Append("</th>")
          .Append("<th class=\"r\">").Append(R(rows.Sum(x => x.ClosingDebit)).ToString("N2", My)).Append("</th>")
          .Append("<th class=\"r\">").Append(R(rows.Sum(x => x.ClosingCredit)).ToString("N2", My)).Append("</th></tr>")
          .Append("</tbody></table></body></html>");
        return sb.ToString();
    }

    // ---- General ledger ---------------------------------------------------
    public static string RenderGeneralLedgerCsv(IReadOnlyList<GeneralLedgerRow> rows)
    {
        var sb = new StringBuilder();
        Row(sb, "Date", "Doc Type", "Doc No", "GL Code", "Description", "Project", "Vehicle", "Debit", "Credit", "Balance");
        foreach (var r in rows)
            Row(sb, Dt(r.DocDate), r.DocType, r.DocNo, r.GlCode, r.Description, r.ProjectCode, r.VehiclePlate,
                N(r.Debit), N(r.Credit), N(r.RunningBalance));
        return sb.ToString();
    }

    // ---- P&L --------------------------------------------------------------
    public static string RenderProfitAndLossCsv(ProfitAndLossReport report)
    {
        var sb = new StringBuilder();
        Row(sb, "Section", "GL Code", "Description", "Amount");
        void Sec(string name, IReadOnlyList<FinancialStatementRow> list, decimal total)
        {
            foreach (var r in list) Row(sb, name, r.GlCode, r.Description, N(r.Amount));
            Row(sb, name + " Total", "", "", N(total));
        }
        Sec("Revenue", report.Revenue, report.TotalRevenue);
        Sec("Cost of Sales", report.Cogs, report.TotalCogs);
        Row(sb, "Gross Profit", "", "", N(report.GrossProfit));
        Sec("Expenses", report.Expenses, report.TotalExpenses);
        Row(sb, "Net Profit", "", "", N(report.NetProfit));
        return sb.ToString();
    }

    // ---- Balance sheet ----------------------------------------------------
    public static string RenderBalanceSheetCsv(BalanceSheetReport report)
    {
        var sb = new StringBuilder();
        Row(sb, "Section", "GL Code", "Description", "Amount");
        void Sec(string name, IReadOnlyList<FinancialStatementRow> list, decimal total)
        {
            foreach (var r in list) Row(sb, name, r.GlCode, r.Description, N(r.Amount));
            Row(sb, name + " Total", "", "", N(total));
        }
        Sec("Assets", report.Assets, report.TotalAssets);
        Sec("Liabilities", report.Liabilities, report.TotalLiabilities);
        Sec("Equity", report.Equity, report.TotalEquity);
        Row(sb, "Current Earnings", "", "", N(report.CurrentEarnings));
        Row(sb, "Check Difference", "", "", N(report.CheckDifference));
        return sb.ToString();
    }

    // ---- Aging ------------------------------------------------------------
    public static string RenderAgingCsv(string ledgerLabel, IReadOnlyList<AgingBucketRow> rows)
    {
        var sb = new StringBuilder();
        Row(sb, ledgerLabel);
        Row(sb, "Party ID", "Party", "Current", "1-30", "31-60", "61-90", "Over 90", "Total");
        foreach (var r in rows)
            Row(sb, r.PartyCompanyId.ToString(Inv), r.PartyName, N(r.Current), N(r.Days1To30), N(r.Days31To60),
                N(r.Days61To90), N(r.DaysOver90), N(r.Total));
        Row(sb, "", "TOTAL", N(rows.Sum(x => x.Current)), N(rows.Sum(x => x.Days1To30)), N(rows.Sum(x => x.Days31To60)),
            N(rows.Sum(x => x.Days61To90)), N(rows.Sum(x => x.DaysOver90)), N(rows.Sum(x => x.Total)));
        return sb.ToString();
    }

    // ---- Builders ---------------------------------------------------------
    private static List<FinancialStatementRow> Section(
        IReadOnlyList<(string GlCode, string Description, string Category, decimal Debit, decimal Credit)> rows,
        string category, bool debitNormal)
    {
        return rows
            .Where(r => string.Equals(r.Category, category, StringComparison.OrdinalIgnoreCase))
            .GroupBy(r => (r.GlCode, r.Description))
            .Select(g => new FinancialStatementRow(g.Key.GlCode, g.Key.Description, category,
                R(debitNormal ? g.Sum(x => x.Debit - x.Credit) : g.Sum(x => x.Credit - x.Debit))))
            .Where(r => r.Amount != 0m)
            .OrderBy(r => r.GlCode, StringComparer.Ordinal)
            .ToList();
    }

    public static ProfitAndLossReport BuildProfitAndLoss(long companyId, DateTime from, DateTime to,
        IReadOnlyList<(string GlCode, string Description, string Category, decimal Debit, decimal Credit)> rows)
    {
        var revenue = Section(rows, "REVENUE", false);
        var cogs = Section(rows, "COGS", true);
        var exp = Section(rows, "EXPENSE", true);
        var tr = R(revenue.Sum(x => x.Amount));
        var tc = R(cogs.Sum(x => x.Amount));
        var te = R(exp.Sum(x => x.Amount));
        var gp = R(tr - tc);
        return new ProfitAndLossReport(companyId, from, to, revenue, cogs, exp, tr, tc, gp, te, R(gp - te));
    }

    public static BalanceSheetReport BuildBalanceSheet(long companyId, DateTime asOf,
        IReadOnlyList<(string GlCode, string Description, string Category, decimal Debit, decimal Credit)> rows)
    {
        var assets = Section(rows, "ASSET", true);
        var liab = Section(rows, "LIABILITY", false);
        var eq = Section(rows, "EQUITY", false);
        var earnings = R(
            Section(rows, "REVENUE", false).Sum(x => x.Amount)
            - Section(rows, "COGS", true).Sum(x => x.Amount)
            - Section(rows, "EXPENSE", true).Sum(x => x.Amount));
        var ta = R(assets.Sum(x => x.Amount));
        var tl = R(liab.Sum(x => x.Amount));
        var te = R(eq.Sum(x => x.Amount));
        return new BalanceSheetReport(companyId, asOf, assets, liab, eq, ta, tl, te, earnings,
            R(ta - (tl + te + earnings)));
    }

    public static IReadOnlyList<AgingBucketRow> BuildAgingBuckets(DateTime asOf,
        IReadOnlyList<(long PartyCompanyId, string PartyName, DateTime DocDate, DateTime? DueDate, decimal Outstanding)> openDocs)
    {
        var result = new List<AgingBucketRow>();
        foreach (var g in openDocs.Where(d => d.Outstanding != 0m).GroupBy(d => d.PartyCompanyId))
        {
            decimal cur = 0, b1 = 0, b2 = 0, b3 = 0, b4 = 0;
            foreach (var d in g)
            {
                var days = (int)(asOf.Date - (d.DueDate ?? d.DocDate).Date).TotalDays;
                if (days <= 0) cur += d.Outstanding;
                else if (days <= 30) b1 += d.Outstanding;
                else if (days <= 60) b2 += d.Outstanding;
                else if (days <= 90) b3 += d.Outstanding;
                else b4 += d.Outstanding;
            }
            result.Add(new AgingBucketRow(g.Key, g.First().PartyName, R(cur), R(b1), R(b2), R(b3), R(b4),
                R(cur + b1 + b2 + b3 + b4)));
        }
        return result.OrderBy(r => r.PartyName, StringComparer.OrdinalIgnoreCase).ToList();
    }
}

// ============================================================================
// Thin PostgreSQL loader
// ============================================================================
public sealed class FinancialReportService
{
    private sealed class TbDto
    {
        public string GlCode { get; set; } = "";
        public string Description { get; set; } = "";
        public string AccountCategory { get; set; } = "";
        public decimal OpenDebit { get; set; }
        public decimal OpenCredit { get; set; }
        public decimal PeriodDebit { get; set; }
        public decimal PeriodCredit { get; set; }
    }

    private sealed class GlDto
    {
        public DateTime DocDate { get; set; }
        public string DocType { get; set; } = "";
        public string DocNo { get; set; } = "";
        public string GlCode { get; set; } = "";
        public string Description { get; set; } = "";
        public string ProjectCode { get; set; } = "";
        public string VehiclePlate { get; set; } = "";
        public decimal Debit { get; set; }
        public decimal Credit { get; set; }
    }

    private sealed class OpenBalDto
    {
        public string GlCode { get; set; } = "";
        public decimal Balance { get; set; }
    }

    private sealed class AccRowDto
    {
        public string GlCode { get; set; } = "";
        public string Description { get; set; } = "";
        public string Category { get; set; } = "";
        public decimal Debit { get; set; }
        public decimal Credit { get; set; }
    }

    private sealed class AgingDto
    {
        public long PartyCompanyId { get; set; }
        public string PartyName { get; set; } = "";
        public DateTime DocDate { get; set; }
        public DateTime? DueDate { get; set; }
        public decimal Outstanding { get; set; }
    }

    private readonly PostgreSqlService _db;

    public FinancialReportService(PostgreSqlService db)
    {
        _db = db ?? throw new ArgumentNullException(nameof(db));
    }

    private static string NormStatus(string? s) => string.IsNullOrWhiteSpace(s) ? AccountingStatuses.Posted : s.Trim();

    public string GetCompanyName(long companyId) =>
        _db.Query<string>("SELECT COALESCE(NULLIF(TRIM(legal_company_name), ''), 'Company ' || company_id::text) FROM public.company_master WHERE company_id = @CompanyId",
            new { CompanyId = companyId }).FirstOrDefault() ?? $"Company {companyId}";

    public IReadOnlyList<TrialBalanceRow> GetTrialBalance(long companyId, DateTime from, DateTime to,
        string status = AccountingStatuses.Posted)
    {
        const string sql = @"
SELECT a.gl_code AS GlCode, a.description AS Description, a.account_category AS AccountCategory,
       COALESCE(SUM(CASE WHEN je.doc_date <  @From THEN jl.debit  END), 0) AS OpenDebit,
       COALESCE(SUM(CASE WHEN je.doc_date <  @From THEN jl.credit END), 0) AS OpenCredit,
       COALESCE(SUM(CASE WHEN je.doc_date >= @From AND je.doc_date <= @To THEN jl.debit  END), 0) AS PeriodDebit,
       COALESCE(SUM(CASE WHEN je.doc_date >= @From AND je.doc_date <= @To THEN jl.credit END), 0) AS PeriodCredit
FROM public.accounting_accounts a
JOIN public.journal_lines jl ON jl.company_id = a.company_id AND jl.gl_code = a.gl_code
JOIN public.journal_entries je ON je.journal_id = jl.journal_id AND je.status = @Status AND je.doc_date <= @To
WHERE a.company_id = @CompanyId
GROUP BY a.gl_code, a.description, a.account_category
ORDER BY a.gl_code;";
        var data = _db.Query<TbDto>(sql, new { CompanyId = companyId, From = from.Date, To = to.Date, Status = NormStatus(status) });
        var list = new List<TrialBalanceRow>();
        foreach (var d in data)
        {
            var open = d.OpenDebit - d.OpenCredit;
            var close = open + d.PeriodDebit - d.PeriodCredit;
            list.Add(new TrialBalanceRow(d.GlCode, d.Description, d.AccountCategory,
                open > 0 ? open : 0m, open < 0 ? -open : 0m, d.PeriodDebit, d.PeriodCredit,
                close > 0 ? close : 0m, close < 0 ? -close : 0m));
        }
        return list;
    }

    public IReadOnlyList<GeneralLedgerRow> GetGeneralLedger(long companyId, DateTime from, DateTime to,
        string? glCode = null, string status = AccountingStatuses.Posted)
    {
        var p = new
        {
            CompanyId = companyId, From = from.Date, To = to.Date, Status = NormStatus(status),
            GlCode = string.IsNullOrWhiteSpace(glCode) ? null : glCode.Trim()
        };
        const string sql = @"
SELECT je.doc_date AS DocDate, je.doc_type AS DocType, je.doc_no AS DocNo, jl.gl_code AS GlCode,
       jl.description AS Description, jl.project_code AS ProjectCode, jl.vehicle_plate AS VehiclePlate,
       jl.debit AS Debit, jl.credit AS Credit
FROM public.journal_lines jl
JOIN public.journal_entries je ON je.journal_id = jl.journal_id
WHERE jl.company_id = @CompanyId AND je.status = @Status AND je.doc_date >= @From AND je.doc_date <= @To
  AND (@GlCode::text IS NULL OR jl.gl_code = @GlCode)
ORDER BY jl.gl_code, je.doc_date, je.journal_id, jl.line_seq;";
        const string openSql = @"
SELECT jl.gl_code AS GlCode, COALESCE(SUM(jl.debit - jl.credit), 0) AS Balance
FROM public.journal_lines jl
JOIN public.journal_entries je ON je.journal_id = jl.journal_id
WHERE jl.company_id = @CompanyId AND je.status = @Status AND je.doc_date < @From
  AND (@GlCode::text IS NULL OR jl.gl_code = @GlCode)
GROUP BY jl.gl_code;";
        var opening = _db.Query<OpenBalDto>(openSql, p).ToDictionary(x => x.GlCode, x => x.Balance, StringComparer.Ordinal);
        var rows = new List<GeneralLedgerRow>();
        string current = "\u0000";
        decimal running = 0m;
        foreach (var d in _db.Query<GlDto>(sql, p))
        {
            if (!string.Equals(current, d.GlCode, StringComparison.Ordinal))
            {
                current = d.GlCode;
                running = opening.TryGetValue(d.GlCode, out var ob) ? ob : 0m;
            }
            running += d.Debit - d.Credit;
            rows.Add(new GeneralLedgerRow(d.DocDate, d.DocType, d.DocNo, d.GlCode, d.Description, d.ProjectCode,
                d.VehiclePlate, d.Debit, d.Credit, running));
        }
        return rows;
    }

    private List<(string GlCode, string Description, string Category, decimal Debit, decimal Credit)> LoadAccountTotals(
        long companyId, DateTime? from, DateTime to, string status)
    {
        const string sql = @"
SELECT a.gl_code AS GlCode, a.description AS Description, a.account_category AS Category,
       COALESCE(SUM(jl.debit), 0) AS Debit, COALESCE(SUM(jl.credit), 0) AS Credit
FROM public.accounting_accounts a
JOIN public.journal_lines jl ON jl.company_id = a.company_id AND jl.gl_code = a.gl_code
JOIN public.journal_entries je ON je.journal_id = jl.journal_id
WHERE a.company_id = @CompanyId AND je.status = @Status AND je.doc_date <= @To
  AND (@From::date IS NULL OR je.doc_date >= @From)
GROUP BY a.gl_code, a.description, a.account_category
ORDER BY a.gl_code;";
        return _db.Query<AccRowDto>(sql, new { CompanyId = companyId, From = from?.Date, To = to.Date, Status = NormStatus(status) })
            .Select(r => (r.GlCode, r.Description, r.Category, r.Debit, r.Credit)).ToList();
    }

    public ProfitAndLossReport GetProfitAndLoss(long companyId, DateTime from, DateTime to,
        string status = AccountingStatuses.Posted) =>
        FinancialReportGenerator.BuildProfitAndLoss(companyId, from, to, LoadAccountTotals(companyId, from, to, status));

    public BalanceSheetReport GetBalanceSheet(long companyId, DateTime asOfDate,
        string status = AccountingStatuses.Posted) =>
        FinancialReportGenerator.BuildBalanceSheet(companyId, asOfDate, LoadAccountTotals(companyId, null, asOfDate, status));

    /// <summary>docType: "IV" for AR aging, "PI" for AP aging.</summary>
    public IReadOnlyList<AgingBucketRow> GetAgingReport(long companyId, string docType, DateTime asOfDate,
        string status = AccountingStatuses.Posted)
    {
        const string sql = @"
SELECT d.party_company_id AS PartyCompanyId,
       COALESCE(NULLIF(TRIM(c.legal_company_name), ''), 'Company ' || d.party_company_id::text) AS PartyName,
       d.doc_date AS DocDate, d.due_date AS DueDate,
       d.grand_total - COALESCE((SELECT SUM(al.allocated_amount) FROM public.accounting_allocations al
                                 WHERE al.target_doc_id = d.doc_id AND al.allocated_date <= @AsOf), 0) AS Outstanding
FROM public.accounting_documents d
LEFT JOIN public.company_master c ON c.company_id = d.party_company_id
WHERE d.company_id = @CompanyId AND d.doc_type = @DocType AND d.status = @Status AND d.doc_date <= @AsOf;";
        var docs = _db.Query<AgingDto>(sql, new
        {
            CompanyId = companyId, DocType = (docType ?? "IV").Trim().ToUpperInvariant(),
            AsOf = asOfDate.Date, Status = NormStatus(status)
        }).Select(d => (d.PartyCompanyId, d.PartyName, d.DocDate, d.DueDate, d.Outstanding)).ToList();
        return FinancialReportGenerator.BuildAgingBuckets(asOfDate, docs);
    }

    public AuditorPackExport BuildAuditorPack(long companyId, DateTime from, DateTime to,
        string status = AccountingStatuses.Posted)
    {
        return new AuditorPackExport(companyId, from, to,
            FinancialReportGenerator.RenderTrialBalanceCsv(GetTrialBalance(companyId, from, to, status)),
            FinancialReportGenerator.RenderGeneralLedgerCsv(GetGeneralLedger(companyId, from, to, null, status)),
            FinancialReportGenerator.RenderProfitAndLossCsv(GetProfitAndLoss(companyId, from, to, status)),
            FinancialReportGenerator.RenderBalanceSheetCsv(GetBalanceSheet(companyId, to, status)),
            FinancialReportGenerator.RenderAgingCsv("Accounts Receivable Aging",
                GetAgingReport(companyId, AccountingDocTypes.IV, to, status)),
            FinancialReportGenerator.RenderAgingCsv("Accounts Payable Aging",
                GetAgingReport(companyId, AccountingDocTypes.PI, to, status)));
    }
}
