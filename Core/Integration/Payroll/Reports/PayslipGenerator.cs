namespace SKSB_App.Core.Integration.Payroll.Reports;

using Dapper;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll.Exports;
using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Text;
using System.Text.Json;

// =============================================================================
// MODELS
// =============================================================================

public sealed record PayslipGenerationOptions(
    bool MaskBankAccount = true,
    bool IncludeYtdSummary = true,
    bool IncludeCombinedMonthlyHtml = true,
    bool IncludeShadowOrDraftInYtd = false);

public sealed record PayslipEarningOrDeductionLine(string PayCode, string Label, string Description, decimal Units, decimal Rate, decimal Amount);

public sealed record PayslipYtdSummary(
    int MonthsIncluded, decimal GrossPay, decimal NetPay,
    decimal EpfEmployee, decimal EpfEmployer, decimal SocsoEmployee, decimal SocsoEmployer,
    decimal EisEmployee, decimal EisEmployer, decimal HrdfEmployer, decimal Pcb, decimal Cp38);

public sealed record EmployeePayslipDocument(
    long ItemId, long StaffId, string EmployeeCode, string StaffName, string Department, string JobTitle,
    string PrimaryId, string EpfNo, string SocsoNo, string TaxNo, string BankName, string DisplayBankAccount,
    string SalaryBasis, decimal SalaryRate, decimal DaysWorked, decimal OtHours, decimal UnpaidLeaveDays,
    IReadOnlyList<PayslipEarningOrDeductionLine> Earnings, IReadOnlyList<PayslipEarningOrDeductionLine> Deductions,
    decimal GrossPay, decimal TotalDeductions, decimal NetPay,
    decimal EpfEmployer, decimal SocsoEmployer, decimal EisEmployer, decimal HrdfEmployer, decimal Pcb, decimal Cp38,
    IReadOnlyList<string> CalcNotes, PayslipYtdSummary Ytd, string FileName, string HtmlContent,
    string PayeeNameOverride = "", string PayeeNricOverride = "");

public sealed record PayslipBatchResult(
    long RunId, string Company, int PayYear, int PayMonth, string RunStatus, bool IsShadowRun,
    IReadOnlyList<EmployeePayslipDocument> EmployeePayslips, string CombinedFileName, string CombinedHtmlContent,
    IReadOnlyList<string> Warnings);

public sealed record PayslipWriteResult(
    string OutputDirectory, string? CombinedHtmlPath, IReadOnlyList<string> IndividualHtmlPaths,
    IReadOnlyList<string> PdfPaths, IReadOnlyList<string> Warnings);

// =============================================================================
// GENERATOR
// =============================================================================

public static class PayslipGenerator
{
    private const int MaxIndividualPdfs = 100;

    private sealed class ItemRow
    {
        public long ItemId { get; set; }
        public long StaffId { get; set; }
        public string? SalaryBasis { get; set; }
        public decimal SalaryRate { get; set; }
        public decimal DaysWorked { get; set; }
        public decimal OtHours { get; set; }
        public decimal UnpaidLeaveDays { get; set; }
        public decimal GrossPay { get; set; }
        public decimal TotalDeductions { get; set; }
        public decimal NetPay { get; set; }
        public decimal EpfEmp { get; set; }
        public decimal EpfEmpr { get; set; }
        public decimal SocsoEmp { get; set; }
        public decimal SocsoEmpr { get; set; }
        public decimal EisEmp { get; set; }
        public decimal EisEmpr { get; set; }
        public decimal HrdfEmpr { get; set; }
        public decimal Pcb { get; set; }
        public string? BankName { get; set; }
        public string? BankAccount { get; set; }
        public string? CalcNotes { get; set; }
        public string? Department { get; set; }
        public string? JobTitle { get; set; }
        public string? EmployeeCode { get; set; }
        public string? StaffName { get; set; }
        public string? Nric { get; set; }
        public string? Passport { get; set; }
        public string? Nationality { get; set; }
        public string? EpfNo { get; set; }
        public string? SocsoNo { get; set; }
        public string? TaxNo { get; set; }
        public string? StaffBankName { get; set; }
        public string? StaffBankAccount { get; set; }
        public string? PayeeNameOverride { get; set; }
        public string? PayeeNricOverride { get; set; }
    }

    private sealed class LineRow
    {
        public long ItemId { get; set; }
        public string? PayCode { get; set; }
        public string? Label { get; set; }
        public string? Description { get; set; }
        public decimal Units { get; set; }
        public decimal Rate { get; set; }
        public decimal Amount { get; set; }
        public string? Category { get; set; }
    }

    private sealed class YtdRow
    {
        public long StaffId { get; set; }
        public int Months { get; set; }
        public decimal Gross { get; set; }
        public decimal Net { get; set; }
        public decimal EpfEmp { get; set; }
        public decimal EpfEmpr { get; set; }
        public decimal SocsoEmp { get; set; }
        public decimal SocsoEmpr { get; set; }
        public decimal EisEmp { get; set; }
        public decimal EisEmpr { get; set; }
        public decimal Hrdf { get; set; }
        public decimal Pcb { get; set; }
        public decimal Cp38 { get; set; }
    }

    private sealed record SlipContext(
        CompanyExportProfile Company, string Address, string Phone, int PayYear, int PayMonth,
        long RunId, string StatusLabel, bool IsDraft, PayslipGenerationOptions Options);

    public static PayslipBatchResult GenerateForRun(PostgreSqlService db, long runId, PayslipGenerationOptions? options = null)
    {
        options ??= new PayslipGenerationOptions();
        var run = PayrollExportLoader.LoadRun(db, runId);
        var warnings = new List<string>();
        if (run.LoadWarnings != null) warnings.AddRange(run.LoadWarnings.Where(w => !w.Contains("bank account", StringComparison.OrdinalIgnoreCase)));

        // Feature detection.
        var present = new HashSet<string>(db.Query<string>(@"
SELECT table_name || ':' || column_name FROM information_schema.columns
WHERE table_schema = current_schema() AND ((table_name = 'payroll_runs' AND column_name = 'run_status')
   OR (table_name = 'payroll_items' AND column_name IN ('hrdf_empr', 'payee_name_override', 'payee_nric_override')))"), StringComparer.OrdinalIgnoreCase);
        string payeeNameExpr = present.Contains("payroll_items:payee_name_override") ? "i.payee_name_override" : "NULL::text";
        string payeeNricExpr = present.Contains("payroll_items:payee_nric_override") ? "i.payee_nric_override" : "NULL::text";
        bool hasRunStatus = present.Contains("payroll_runs:run_status");
        bool hasHrdf = present.Contains("payroll_items:hrdf_empr");
        string effExpr = PayrollReportCommon.EffStatusExpr(hasRunStatus, "r");

        string effStatus = db.Query<string>($"SELECT {effExpr} FROM payroll_runs r WHERE r.run_id = @RunId", new { RunId = runId }).FirstOrDefault() ?? run.Status;
        var (address, phone) = PayrollReportCommon.LoadCompanyContact(db, run.CompanyProfile.CompanyId);
        bool isDraft = run.IsShadowRun || effStatus.Equals("Pending Review", StringComparison.OrdinalIgnoreCase) || effStatus.Equals("Shadow", StringComparison.OrdinalIgnoreCase) || effStatus.Equals("Draft", StringComparison.OrdinalIgnoreCase);
        if (isDraft) warnings.Add($"Run #{runId} is '{effStatus}' (non-final): payslips are watermarked DRAFT — PENDING REVIEW.");

        // Items.
        string hrdfExpr = hasHrdf ? "COALESCE(i.hrdf_empr, 0)" : "0";
        var items = db.Query<ItemRow>($@"
SELECT i.item_id AS ItemId, i.staff_id AS StaffId, i.salary_basis AS SalaryBasis, COALESCE(i.salary_rate,0) AS SalaryRate,
       COALESCE(i.days_worked,0) AS DaysWorked, COALESCE(i.ot_hours,0) AS OtHours, COALESCE(i.unpaid_leave_days,0) AS UnpaidLeaveDays,
       COALESCE(i.gross_pay,0) AS GrossPay, COALESCE(i.total_deductions,0) AS TotalDeductions, COALESCE(i.net_pay,0) AS NetPay,
       COALESCE(i.epf_emp,0) AS EpfEmp, COALESCE(i.epf_empr,0) AS EpfEmpr, COALESCE(i.socso_emp,0) AS SocsoEmp, COALESCE(i.socso_empr,0) AS SocsoEmpr,
       COALESCE(i.eis_emp,0) AS EisEmp, COALESCE(i.eis_empr,0) AS EisEmpr, {hrdfExpr} AS HrdfEmpr, COALESCE(i.pcb,0) AS Pcb,
       i.bank_name AS BankName, i.bank_account AS BankAccount, i.calc_notes::text AS CalcNotes,
       COALESCE(NULLIF(h.department,''), m.department, '') AS Department,
       COALESCE(NULLIF(h.job_title,''), m.job_title, '') AS JobTitle,
       COALESCE(NULLIF(h.payroll_emp_code,''), 'EMP-' || i.staff_id::text) AS EmployeeCode,
       m.staff_name AS StaffName, m.nric::text AS Nric, m.passport AS Passport, m.nationality AS Nationality,
       m.epf_no AS EpfNo, m.socso_no AS SocsoNo, m.tax_no AS TaxNo,
       m.bank_name AS StaffBankName, m.bank_account AS StaffBankAccount,
       {payeeNameExpr} AS PayeeNameOverride, {payeeNricExpr} AS PayeeNricOverride
FROM payroll_items i
LEFT JOIN staff_master m ON m.staff_id = i.staff_id
LEFT JOIN staff_employment_history h ON h.employment_id = i.employment_id
WHERE i.run_id = @RunId
ORDER BY m.staff_name, i.staff_id", new { RunId = runId }).ToList();

        var linesByItem = new Dictionary<long, List<LineRow>>();
        if (items.Count > 0)
        {
            var ids = items.Select(i => i.ItemId).ToArray();
            foreach (var l in db.Query<LineRow>(@"
SELECT l.item_id AS ItemId, l.pay_code AS PayCode, COALESCE(c.label, l.pay_code) AS Label, l.description AS Description,
       COALESCE(l.units,0) AS Units, COALESCE(l.rate,0) AS Rate, COALESCE(l.amount,0) AS Amount, c.category AS Category
FROM payroll_item_lines l LEFT JOIN payroll_pay_codes c ON c.pay_code = l.pay_code
WHERE l.item_id = ANY(@ItemIds)
ORDER BY COALESCE(c.sort_order, 100), l.line_id", new { ItemIds = ids }))
            {
                if (!linesByItem.TryGetValue(l.ItemId, out var list)) linesByItem[l.ItemId] = list = new List<LineRow>();
                list.Add(l);
            }
        }

        // YTD.
        var ytdByStaff = new Dictionary<long, YtdRow>();
        if (options.IncludeYtdSummary && items.Count > 0)
        {
            string yrEff = PayrollReportCommon.EffStatusExpr(hasRunStatus, "yr");
            string yHrdf = hasHrdf ? "COALESCE(yi.hrdf_empr,0)" : "0";
            string ytdSql = $@"
WITH cand AS (
    SELECT yr.run_id, yr.pay_month, yr.run_type, {yrEff} AS eff
    FROM payroll_runs yr
    WHERE yr.company = @Company AND yr.pay_year = @PayYear AND yr.pay_month <= @PayMonth
), sel AS (
    SELECT DISTINCT ON (pay_month, run_type) run_id, pay_month, run_type, eff
    FROM cand
    WHERE run_id = @RunId
       OR (LOWER(eff) NOT IN ('void','voided')
           AND (@IncludeNonFinal OR LOWER(eff) IN ('finalized','approved','verified')))
    ORDER BY pay_month, run_type,
             CASE WHEN LOWER(eff) = 'finalized' THEN 0 WHEN LOWER(eff) IN ('approved','verified') THEN 1 WHEN run_id = @RunId THEN 2 ELSE 3 END,
             run_id DESC
)
SELECT yi.staff_id AS StaffId, COUNT(DISTINCT sel.pay_month)::int AS Months,
       COALESCE(SUM(yi.gross_pay),0) AS Gross, COALESCE(SUM(yi.net_pay),0) AS Net,
       COALESCE(SUM(yi.epf_emp),0) AS EpfEmp, COALESCE(SUM(yi.epf_empr),0) AS EpfEmpr,
       COALESCE(SUM(yi.socso_emp),0) AS SocsoEmp, COALESCE(SUM(yi.socso_empr),0) AS SocsoEmpr,
       COALESCE(SUM(yi.eis_emp),0) AS EisEmp, COALESCE(SUM(yi.eis_empr),0) AS EisEmpr,
       COALESCE(SUM({yHrdf}),0) AS Hrdf, COALESCE(SUM(yi.pcb),0) AS Pcb, COALESCE(SUM(cp.cp38),0) AS Cp38
FROM sel
JOIN payroll_items yi ON yi.run_id = sel.run_id
LEFT JOIN (SELECT item_id, SUM(ABS(amount)) AS cp38 FROM payroll_item_lines WHERE UPPER(pay_code) = 'CP38' GROUP BY item_id) cp ON cp.item_id = yi.item_id
WHERE yi.staff_id = ANY(@StaffIds)
GROUP BY yi.staff_id";
            try
            {
                foreach (var y in db.Query<YtdRow>(ytdSql, new
                {
                    Company = run.Company, PayYear = run.PayYear, PayMonth = run.PayMonth, RunId = runId,
                    IncludeNonFinal = options.IncludeShadowOrDraftInYtd, StaffIds = items.Select(i => i.StaffId).Distinct().ToArray()
                }))
                    ytdByStaff[y.StaffId] = y;

                if (!options.IncludeShadowOrDraftInYtd)
                {
                    int nonFinal = db.ExecuteScalar<int>($@"
SELECT COUNT(*)::int FROM payroll_runs yr
WHERE yr.company = @Company AND yr.pay_year = @PayYear AND yr.pay_month <= @PayMonth AND yr.run_id <> @RunId
  AND LOWER({yrEff}) IN ('pending review','draft','shadow')", new { Company = run.Company, PayYear = run.PayYear, PayMonth = run.PayMonth, RunId = runId });
                    if (nonFinal > 0)
                        warnings.Add($"Info: YTD excludes {nonFinal} prior non-finalized (Pending Review / Draft) run(s) in {run.PayYear}.");
                }
            }
            catch (Exception ex)
            {
                warnings.Add($"YTD summary could not be calculated ({ex.Message}).");
            }
        }

        var ctx = new SlipContext(run.CompanyProfile, address, phone, run.PayYear, run.PayMonth, runId, effStatus, isDraft, options);
        string slug = run.CompanySlug;
        var docs = new List<EmployeePayslipDocument>();
        var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var it in items)
        {
            linesByItem.TryGetValue(it.ItemId, out var lines);
            var earnings = new List<PayslipEarningOrDeductionLine>();
            var deductions = new List<PayslipEarningOrDeductionLine>();
            decimal cp38 = 0m;

            if (lines != null && lines.Count > 0)
            {
                foreach (var l in lines)
                {
                    string code = (l.PayCode ?? string.Empty).Trim();
                    var cat = ResolveCategory(l.Category, code);
                    var row = new PayslipEarningOrDeductionLine(code, l.Label ?? code, l.Description ?? "", l.Units, l.Rate, l.Amount);
                    if (code.Equals("CP38", StringComparison.OrdinalIgnoreCase)) cp38 += Math.Abs(l.Amount);
                    if (cat is PayrollPayCategory.Earning or PayrollPayCategory.Adjustment) earnings.Add(row);
                    else deductions.Add(row);
                }
            }
            else
            {
                if (it.GrossPay != 0m)
                    earnings.Add(new PayslipEarningOrDeductionLine("BASIC", "Gross Pay", "No line detail recorded", 0m, 0m, it.GrossPay));
                decimal other = it.TotalDeductions - (it.EpfEmp + it.SocsoEmp + it.EisEmp + it.Pcb);
                if (other > 0m)
                    deductions.Add(new PayslipEarningOrDeductionLine("DED", "Other Deductions", "No line detail recorded", 0m, 0m, other));
            }

            if (it.EpfEmp > 0m) deductions.Add(new PayslipEarningOrDeductionLine("EPF", "EPF (Employee)", "", 0m, 0m, it.EpfEmp));
            if (it.SocsoEmp > 0m) deductions.Add(new PayslipEarningOrDeductionLine("SOCSO", "SOCSO (Employee)", "", 0m, 0m, it.SocsoEmp));
            if (it.EisEmp > 0m) deductions.Add(new PayslipEarningOrDeductionLine("EIS", "EIS (Employee)", "", 0m, 0m, it.EisEmp));
            if (it.Pcb > 0m) deductions.Add(new PayslipEarningOrDeductionLine("PCB", "PCB / MTD (Income Tax)", "", 0m, 0m, it.Pcb));

            string nat = (it.Nationality ?? "").Trim();
            bool isForeign = !string.IsNullOrWhiteSpace(nat) && !nat.Equals("Malaysian", StringComparison.OrdinalIgnoreCase);
            string nric = PayrollExportWriter.NormalizeMalaysianNric(it.Nric, isForeign);
            string primaryId = !isForeign && !string.IsNullOrWhiteSpace(nric) ? nric : (!string.IsNullOrWhiteSpace(it.Passport) ? it.Passport! : nric);

            string bankName = !string.IsNullOrWhiteSpace(it.BankName) ? it.BankName! : (it.StaffBankName ?? "");
            string bankAcct = (!string.IsNullOrWhiteSpace(it.BankAccount) ? it.BankAccount! : (it.StaffBankAccount ?? "")).Trim();
            string displayAcct = options.MaskBankAccount ? MaskBankAccount(bankAcct) : (string.IsNullOrWhiteSpace(bankAcct) ? "-" : bankAcct);

            PayslipYtdSummary ytd = ytdByStaff.TryGetValue(it.StaffId, out var y)
                ? new PayslipYtdSummary(y.Months, y.Gross, y.Net, y.EpfEmp, y.EpfEmpr, y.SocsoEmp, y.SocsoEmpr, y.EisEmp, y.EisEmpr, y.Hrdf, y.Pcb, y.Cp38)
                : new PayslipYtdSummary(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0);

            string baseName = PayrollReportCommon.SafeName(it.StaffName);
            string fileName = $"Payslip_{run.PayYear:0000}{run.PayMonth:00}_{it.StaffId}_{baseName}.html";
            for (int n = 2; !usedNames.Add(fileName); n++) fileName = $"Payslip_{run.PayYear:0000}{run.PayMonth:00}_{it.StaffId}_{baseName}_{n}.html";

            var doc = new EmployeePayslipDocument(
                it.ItemId, it.StaffId, it.EmployeeCode ?? $"EMP-{it.StaffId}", it.StaffName ?? "", it.Department ?? "", it.JobTitle ?? "",
                primaryId ?? "", it.EpfNo ?? "", it.SocsoNo ?? "", it.TaxNo ?? "", bankName, displayAcct,
                it.SalaryBasis ?? "", it.SalaryRate, it.DaysWorked, it.OtHours, it.UnpaidLeaveDays,
                earnings, deductions, it.GrossPay, it.TotalDeductions, it.NetPay,
                it.EpfEmpr, it.SocsoEmpr, it.EisEmpr, it.HrdfEmpr, it.Pcb, cp38,
                ParseCalcNotes(it.CalcNotes), ytd, fileName, "",
                (it.PayeeNameOverride ?? "").Trim(), (it.PayeeNricOverride ?? "").Trim());

            if (doc.NetPay < 0m) warnings.Add($"{doc.StaffName} (#{doc.StaffId}): negative net pay RM {doc.NetPay:0.00}.");
            docs.Add(doc with { HtmlContent = WrapDocument($"Payslip - {doc.StaffName}", RenderSlip(doc, ctx)) });
        }

        string combinedName = $"Payslips_Combined_{slug}_{run.PayYear:0000}{run.PayMonth:00}_Run{runId}.html";
        string combined = options.IncludeCombinedMonthlyHtml && docs.Count > 0
            ? WrapDocument($"Payslips - {run.Company} {run.PayYear:0000}-{run.PayMonth:00}", string.Concat(docs.Select(d => RenderSlip(d, ctx))))
            : "";
        if (docs.Count == 0) warnings.Add($"Run #{runId} has no payroll items; no payslips were generated.");

        return new PayslipBatchResult(runId, run.Company, run.PayYear, run.PayMonth, effStatus, run.IsShadowRun, docs, combinedName, combined, warnings);
    }

    private static PayrollPayCategory ResolveCategory(string? dbCategory, string code)
    {
        if (!string.IsNullOrWhiteSpace(dbCategory) && Enum.TryParse<PayrollPayCategory>(dbCategory, ignoreCase: true, out var c)) return c;
        return PayrollStatutoryEngine.GetDefaultPayCodeRule(code)?.Category ?? PayrollPayCategory.Earning;
    }

    // =========================================================================
    // HELPERS
    // =========================================================================
    public static string MaskBankAccount(string? accountNo)
    {
        string v = (accountNo ?? string.Empty).Trim();
        if (v.Length == 0) return "-";
        int keep = v.Length > 4 ? 4 : 1;
        if (v.Length == 1) return v;
        var sb = new StringBuilder();
        for (int i = 0; i < v.Length; i++)
            sb.Append(i < v.Length - keep && char.IsLetterOrDigit(v[i]) ? '*' : v[i]);
        return sb.ToString();
    }

    private static IReadOnlyList<string> ParseCalcNotes(string? raw)
    {
        var notes = new List<string>();
        if (string.IsNullOrWhiteSpace(raw)) return notes;
        string text = raw.Trim();
        try
        {
            using var jd = JsonDocument.Parse(text);
            var root = jd.RootElement;
            switch (root.ValueKind)
            {
                case JsonValueKind.Array:
                    foreach (var e in root.EnumerateArray()) AddNote(notes, e);
                    break;
                case JsonValueKind.Object:
                    if (root.TryGetProperty("notes", out var arr) && arr.ValueKind == JsonValueKind.Array)
                        foreach (var e in arr.EnumerateArray()) AddNote(notes, e);
                    else
                        foreach (var p in root.EnumerateObject())
                        {
                            string val = p.Value.ValueKind == JsonValueKind.String ? p.Value.GetString() ?? "" : p.Value.ToString();
                            if (p.Value.ValueKind is JsonValueKind.Null or JsonValueKind.Undefined) continue;
                            if (string.IsNullOrWhiteSpace(val)) continue;
                            notes.Add($"{p.Name}: {val}");
                        }
                    break;
                case JsonValueKind.String:
                    AddNote(notes, root);
                    break;
                case JsonValueKind.Null:
                    break;
                default:
                    notes.Add(root.ToString());
                    break;
            }
        }
        catch
        {
            if (text != "{}" && text != "[]" && text != "null") notes.Add(text);
        }
        return notes;
    }

    private static void AddNote(List<string> notes, JsonElement e)
    {
        string s = e.ValueKind == JsonValueKind.String ? e.GetString() ?? "" : e.ToString();
        if (!string.IsNullOrWhiteSpace(s)) notes.Add(s.Trim());
    }

    // =========================================================================
    // HTML RENDERING
    // =========================================================================
    private const string Css = """
@page { size: A4 portrait; margin: 12mm; }
* { box-sizing: border-box; }
body { font-family: 'Segoe UI', Arial, sans-serif; font-size: 9.5pt; color: #1f2933; margin: 0; background: #fff; }
.slip { position: relative; page-break-after: always; padding: 6mm; overflow: hidden; }
.slip:last-child { page-break-after: auto; }
.wm { position: absolute; top: 38%; left: 4%; font-size: 52pt; font-weight: 700; color: rgba(200,30,30,0.09); transform: rotate(-28deg); white-space: nowrap; pointer-events: none; }
.hdr { border-bottom: 2px solid #1f4e79; padding-bottom: 4px; margin-bottom: 6px; display: flex; justify-content: space-between; align-items: flex-start; }
.hdr h1 { font-size: 14pt; margin: 0 0 2px 0; color: #1f4e79; }
.hdr .meta { font-size: 8.5pt; color: #52606d; line-height: 1.35; }
.title { text-align: right; }
.title h2 { margin: 0; font-size: 13pt; letter-spacing: 1px; }
.badge { display: inline-block; padding: 1px 8px; border-radius: 10px; font-size: 8pt; font-weight: 700; background: #d9f2e3; color: #0b6b36; }
.badge.draft { background: #fde2e2; color: #a61b1b; border: 1px solid #a61b1b; }
table { border-collapse: collapse; width: 100%; }
.info td { padding: 2px 4px; vertical-align: top; font-size: 9pt; }
.info td.l { color: #52606d; width: 17%; white-space: nowrap; }
.info td.v { font-weight: 600; width: 33%; }
.cols { display: flex; gap: 8px; margin-top: 8px; }
.col { flex: 1; }
.col th { background: #1f4e79; color: #fff; text-align: left; padding: 3px 5px; font-size: 9pt; }
.col th.n, .col td.n { text-align: right; }
.col td { padding: 3px 5px; border-bottom: 1px solid #e4e7eb; vertical-align: top; }
.col td small { color: #7b8794; display: block; font-size: 7.5pt; }
.col tfoot td { font-weight: 700; border-top: 2px solid #1f4e79; border-bottom: none; }
.net { margin-top: 8px; background: #1f4e79; color: #fff; padding: 7px 10px; display: flex; justify-content: space-between; font-size: 12pt; font-weight: 700; border-radius: 3px; }
.box { margin-top: 8px; border: 1px solid #cbd2d9; padding: 5px 8px; border-radius: 3px; }
.box h3 { margin: 0 0 3px 0; font-size: 9pt; color: #1f4e79; text-transform: uppercase; letter-spacing: .5px; }
.box table td { padding: 1px 4px; font-size: 8.5pt; }
.box table td.n { text-align: right; }
.ytd td, .ytd th { font-size: 8pt; text-align: right; padding: 2px 4px; }
.ytd th { color: #52606d; font-weight: 600; border-bottom: 1px solid #cbd2d9; }
.notes ul { margin: 2px 0 0 14px; padding: 0; font-size: 8pt; color: #3e4c59; }
.foot { margin-top: 10px; font-size: 7.5pt; color: #7b8794; text-align: center; border-top: 1px solid #e4e7eb; padding-top: 4px; }
@media print { body { -webkit-print-color-adjust: exact; print-color-adjust: exact; } .slip { padding: 0; } }
""";

    private static string WrapDocument(string title, string body) =>
        $"<!DOCTYPE html>\n<html lang=\"en\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">" +
        $"<title>{PayrollReportCommon.Enc(title)}</title><style>{Css}</style></head><body>\n{body}\n</body></html>";

    private static string RenderSlip(EmployeePayslipDocument d, SlipContext c)
    {
        string E(string? s) => PayrollReportCommon.Enc(s);
        string Rm(decimal v) => PayrollReportCommon.Rm(v);
        var sb = new StringBuilder();
        var co = c.Company;
        string period = new DateTime(c.PayYear, c.PayMonth, 1).ToString("MMMM yyyy", CultureInfo.InvariantCulture);

        sb.Append("<section class=\"slip\">");
        if (c.IsDraft) sb.Append("<div class=\"wm\">DRAFT — PENDING REVIEW</div>");

        // Header
        sb.Append("<div class=\"hdr\"><div><h1>").Append(E(co.LegalCompanyName)).Append("</h1><div class=\"meta\">");
        var ids = new List<string>();
        if (!string.IsNullOrWhiteSpace(co.Brn)) ids.Add("BRN: " + E(co.Brn));
        if (!string.IsNullOrWhiteSpace(co.EpfEmployerNo)) ids.Add("EPF No: " + E(co.EpfEmployerNo));
        if (!string.IsNullOrWhiteSpace(co.SocsoEmployerNo)) ids.Add("SOCSO No: " + E(co.SocsoEmployerNo));
        if (!string.IsNullOrWhiteSpace(co.EffectiveLhdnEmployerNo)) ids.Add("LHDN No: " + E(co.EffectiveLhdnEmployerNo));
        if (ids.Count > 0) sb.Append(string.Join(" &nbsp;|&nbsp; ", ids)).Append("<br>");
        if (!string.IsNullOrWhiteSpace(c.Address)) sb.Append(E(c.Address)).Append("<br>");
        if (!string.IsNullOrWhiteSpace(c.Phone)) sb.Append("Tel: ").Append(E(c.Phone));
        sb.Append("</div></div><div class=\"title\"><h2>PAYSLIP</h2><div class=\"meta\">Pay Period: <b>").Append(E(period))
          .Append("</b><br>Run ID: ").Append(c.RunId).Append("<br><span class=\"badge")
          .Append(c.IsDraft ? " draft\">DRAFT — PENDING REVIEW" : "\">" + E(c.StatusLabel)).Append("</span></div></div></div>");

        // Employee info
        sb.Append("<table class=\"info\">");
        void Pair(string l1, string v1, string l2, string v2) =>
            sb.Append("<tr><td class=\"l\">").Append(E(l1)).Append("</td><td class=\"v\">").Append(E(v1))
              .Append("</td><td class=\"l\">").Append(E(l2)).Append("</td><td class=\"v\">").Append(E(v2)).Append("</td></tr>");
        string Dash(string? s) => string.IsNullOrWhiteSpace(s) ? "-" : s!;
        Pair("Employee Name", Dash(d.StaffName), "Employee Code", Dash(d.EmployeeCode));
        Pair("IC / Passport", Dash(d.PrimaryId), "Department", Dash(d.Department));
        Pair("Job Title", Dash(d.JobTitle), "Payment Bank", Dash(d.BankName));
        Pair("Bank Account", Dash(d.DisplayBankAccount), "EPF No", Dash(d.EpfNo));
        if (!string.IsNullOrWhiteSpace(d.PayeeNameOverride))
            Pair("Payee", d.PayeeNameOverride, "Payee IC", Dash(d.PayeeNricOverride));
        Pair("SOCSO No", Dash(d.SocsoNo), "Tax No", Dash(d.TaxNo));
        Pair("Days Worked", d.DaysWorked.ToString("0.##", CultureInfo.InvariantCulture), "OT Hours", d.OtHours.ToString("0.##", CultureInfo.InvariantCulture));
        Pair("Unpaid Leave Days", d.UnpaidLeaveDays.ToString("0.##", CultureInfo.InvariantCulture), "Salary Basis / Rate", $"{Dash(d.SalaryBasis)} @ RM {Rm(d.SalaryRate)}");
        sb.Append("</table>");

        // Earnings / Deductions
        sb.Append("<div class=\"cols\">");
        AppendLineTable(sb, "EARNINGS", d.Earnings);
        AppendLineTable(sb, "DEDUCTIONS", d.Deductions);
        sb.Append("</div>");

        sb.Append("<div class=\"net\"><span>NET PAY</span><span>RM ").Append(Rm(d.NetPay)).Append("</span></div>");

        // Employer contributions
        decimal erTotal = d.EpfEmployer + d.SocsoEmployer + d.EisEmployer + d.HrdfEmployer;
        sb.Append("<div class=\"box\"><h3>Employer Statutory Contributions</h3><table>")
          .Append("<tr><td>EPF (Employer)</td><td class=\"n\">").Append(Rm(d.EpfEmployer)).Append("</td>")
          .Append("<td>SOCSO (Employer)</td><td class=\"n\">").Append(Rm(d.SocsoEmployer)).Append("</td>")
          .Append("<td>EIS (Employer)</td><td class=\"n\">").Append(Rm(d.EisEmployer)).Append("</td></tr>")
          .Append("<tr><td>HRDF (Employer)</td><td class=\"n\">").Append(Rm(d.HrdfEmployer)).Append("</td>")
          .Append("<td colspan=\"2\"><b>Total Employer Statutory Cost</b></td><td colspan=\"2\" class=\"n\"><b>RM ").Append(Rm(erTotal)).Append("</b></td></tr></table></div>");

        // YTD
        if (c.Options.IncludeYtdSummary)
        {
            var y = d.Ytd;
            sb.Append("<div class=\"box\"><h3>Year-To-Date Summary (").Append(c.PayYear).Append(", ").Append(y.MonthsIncluded).Append(" month(s))</h3><table class=\"ytd\"><tr>")
              .Append("<th>Gross</th><th>Net</th><th>EPF (EE)</th><th>EPF (ER)</th><th>SOCSO (EE)</th><th>EIS (EE)</th><th>PCB</th><th>CP38</th></tr><tr>");
            foreach (var v in new[] { y.GrossPay, y.NetPay, y.EpfEmployee, y.EpfEmployer, y.SocsoEmployee, y.EisEmployee, y.Pcb, y.Cp38 })
                sb.Append("<td>").Append(Rm(v)).Append("</td>");
            sb.Append("</tr></table></div>");
        }

        if (d.CalcNotes.Count > 0)
        {
            sb.Append("<div class=\"box notes\"><h3>Calculation Notes</h3><ul>");
            foreach (var n in d.CalcNotes) sb.Append("<li>").Append(E(n)).Append("</li>");
            sb.Append("</ul></div>");
        }

        sb.Append("<div class=\"foot\">This is a computer-generated payslip. No signature is required. Confidential — for the named employee only.</div></section>\n");
        return sb.ToString();
    }

    private static void AppendLineTable(StringBuilder sb, string title, IReadOnlyList<PayslipEarningOrDeductionLine> lines)
    {
        sb.Append("<div class=\"col\"><table><thead><tr><th>").Append(title).Append("</th><th class=\"n\">RM</th></tr></thead><tbody>");
        foreach (var l in lines)
        {
            sb.Append("<tr><td>").Append(PayrollReportCommon.Enc(l.Label));
            var sub = new List<string>();
            if (!string.IsNullOrWhiteSpace(l.Description)) sub.Add(l.Description);
            if (l.Units != 0m) sub.Add($"{l.Units.ToString("0.####", CultureInfo.InvariantCulture)} @ {l.Rate.ToString("0.00##", CultureInfo.InvariantCulture)}");
            if (sub.Count > 0) sb.Append("<small>").Append(PayrollReportCommon.Enc(string.Join(" — ", sub))).Append("</small>");
            sb.Append("</td><td class=\"n\">").Append(PayrollReportCommon.Rm(l.Amount)).Append("</td></tr>");
        }
        if (lines.Count == 0) sb.Append("<tr><td colspan=\"2\"><small>None</small></td></tr>");
        sb.Append("</tbody><tfoot><tr><td>Total ").Append(title == "EARNINGS" ? "Earnings" : "Deductions").Append("</td><td class=\"n\">")
          .Append(PayrollReportCommon.Rm(lines.Sum(l => l.Amount))).Append("</td></tr></tfoot></table></div>");
    }

    // =========================================================================
    // WRITER
    // =========================================================================
    public static PayslipWriteResult WriteToDirectory(PayslipBatchResult batch, string directoryPath, bool tryRenderPdfViaEdge = false)
    {
        var warnings = new List<string>();
        Directory.CreateDirectory(directoryPath);
        string? combinedPath = null;
        if (!string.IsNullOrWhiteSpace(batch.CombinedHtmlContent))
        {
            combinedPath = Path.Combine(directoryPath, batch.CombinedFileName);
            PayrollReportCommon.WriteText(combinedPath, batch.CombinedHtmlContent);
        }

        string indDir = Path.Combine(directoryPath, "Individual");
        var individual = new List<string>();
        if (batch.EmployeePayslips.Count > 0) Directory.CreateDirectory(indDir);
        foreach (var d in batch.EmployeePayslips)
        {
            string p = Path.Combine(indDir, d.FileName);
            PayrollReportCommon.WriteText(p, d.HtmlContent);
            individual.Add(p);
        }

        var pdfs = new List<string>();
        if (tryRenderPdfViaEdge)
        {
            string? edge = FindEdge();
            if (edge == null)
                warnings.Add("Microsoft Edge (msedge.exe) was not found; PDF rendering skipped — HTML files were written. Open the HTML in a browser and use Print > Save as PDF.");
            else
            {
                var targets = new List<string>();
                if (combinedPath != null) targets.Add(combinedPath);
                if (individual.Count > MaxIndividualPdfs)
                {
                    warnings.Add($"Individual PDF rendering limited to the combined file ({individual.Count} slips exceeds {MaxIndividualPdfs}).");
                }
                else targets.AddRange(individual);

                foreach (var html in targets)
                {
                    string pdf = Path.ChangeExtension(html, ".pdf");
                    if (TryRenderPdf(edge, html, pdf, out string err)) pdfs.Add(pdf);
                    else warnings.Add($"PDF render failed for {Path.GetFileName(html)}: {err}");
                }
            }
        }

        return new PayslipWriteResult(directoryPath, combinedPath, individual, pdfs, warnings);
    }

    private static string? FindEdge()
    {
        foreach (var root in new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles) })
        {
            if (string.IsNullOrEmpty(root)) continue;
            string p = Path.Combine(root, "Microsoft", "Edge", "Application", "msedge.exe");
            if (File.Exists(p)) return p;
        }
        return null;
    }

    private static bool TryRenderPdf(string edgePath, string htmlPath, string pdfPath, out string error)
    {
        error = "";
        string profile = Path.Combine(Path.GetTempPath(), "SKSB_Edge_" + Guid.NewGuid().ToString("N"));
        try
        {
            string uri = new Uri(htmlPath).AbsoluteUri;
            var psi = new ProcessStartInfo
            {
                FileName = edgePath,
                Arguments = $"--headless --disable-gpu --no-pdf-header-footer --user-data-dir=\"{profile}\" --print-to-pdf=\"{pdfPath}\" \"{uri}\"",
                UseShellExecute = false,
                CreateNoWindow = true
            };
            using var proc = Process.Start(psi);
            if (proc == null) { error = "could not start Edge"; return false; }
            if (!proc.WaitForExit(30_000))
            {
                try { proc.Kill(true); } catch { }
                error = "timed out after 30s";
                return false;
            }
            if (!File.Exists(pdfPath) || new FileInfo(pdfPath).Length == 0) { error = $"Edge exited with code {proc.ExitCode} without producing a PDF"; return false; }
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
        finally
        {
            try { if (Directory.Exists(profile)) Directory.Delete(profile, true); } catch { }
        }
    }
}

// =============================================================================
// SHARED REPORT HELPERS
// =============================================================================

internal static class PayrollReportCommon
{
    private sealed class ContactRow
    {
        public string? Address { get; set; }
        public string? Postcode { get; set; }
        public string? City { get; set; }
        public string? State { get; set; }
        public string? Phone { get; set; }
    }

    public static string Enc(string? s) => WebUtility.HtmlEncode(s ?? string.Empty);

    public static string Rm(decimal v) => v.ToString("#,##0.00", CultureInfo.InvariantCulture);

    public static string SafeName(string? raw)
    {
        var sb = new StringBuilder();
        foreach (char ch in raw ?? string.Empty)
        {
            char c = char.IsLetterOrDigit(ch) ? ch : '_';
            if (c == '_' && sb.Length > 0 && sb[^1] == '_') continue;
            sb.Append(c);
        }
        string s = sb.ToString().Trim('_');
        if (s.Length > 40) s = s[..40].Trim('_');
        return s.Length == 0 ? "STAFF" : s;
    }

    public static string EffStatusExpr(bool hasRunStatus, string alias) =>
        hasRunStatus ? $"COALESCE({alias}.run_status, {alias}.status)" : $"{alias}.status";

    public static HashSet<string> ColumnSet(PostgreSqlService db, string table, params string[] columns) =>
        new(db.Query<string>(
            "SELECT column_name FROM information_schema.columns WHERE table_schema = current_schema() AND table_name = @T AND column_name = ANY(@C)",
            new { T = table, C = columns }), StringComparer.OrdinalIgnoreCase);

    public static (string Address, string Phone) LoadCompanyContact(PostgreSqlService db, long companyId)
    {
        if (companyId <= 0) return ("", "");
        try
        {
            var cols = ColumnSet(db, "company_master", "address", "postcode", "city", "state", "phone_primary");
            if (cols.Count == 0) return ("", "");
            string X(string c) => cols.Contains(c) ? $"COALESCE({c}::text,'')" : "''";
            var r = db.Query<ContactRow>(
                $"SELECT {X("address")} AS Address, {X("postcode")} AS Postcode, {X("city")} AS City, {X("state")} AS State, {X("phone_primary")} AS Phone FROM company_master WHERE company_id = @Id",
                new { Id = companyId }).FirstOrDefault();
            if (r == null) return ("", "");
            string line2 = string.Join(" ", new[] { r.Postcode, r.City }.Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s!.Trim()));
            string addr = string.Join(", ", new[] { r.Address, line2, r.State }.Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s!.Trim()));
            return (addr, (r.Phone ?? "").Trim());
        }
        catch
        {
            return ("", "");
        }
    }

    public static void WriteText(string path, string content)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, PayrollExportWriter.NormalizeCrLf(content), PayrollExportWriter.Utf8NoBom);
    }
}
