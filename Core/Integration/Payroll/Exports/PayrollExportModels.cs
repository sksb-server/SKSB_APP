namespace SKSB_App.Core.Integration.Payroll.Exports;

using Dapper;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll;
using System.Globalization;
using System.Text;

// =============================================================================
// MODELS
// =============================================================================

public sealed record CompanyExportProfile(
    long CompanyId,
    string LegalCompanyName,
    string ShortCompanyName = "",
    string Brn = "",
    string Tin = "",
    bool HrdfExempt = false,
    string EpfEmployerNo = "",
    string SocsoEmployerNo = "",
    string EisEmployerNo = "",
    string LhdnEmployerNo = "",
    string HrdfEmployerNo = "",
    string BankCode = "",
    string DebitBankName = "",
    string DebitAccountNo = "",
    string DebitAccountName = "")
{
    public string EffectiveEisEmployerNo => string.IsNullOrWhiteSpace(EisEmployerNo) ? SocsoEmployerNo : EisEmployerNo;
    public string EffectiveLhdnEmployerNo => string.IsNullOrWhiteSpace(LhdnEmployerNo) ? Tin : LhdnEmployerNo;
    public string EffectiveHrdfEmployerNo => string.IsNullOrWhiteSpace(HrdfEmployerNo) ? Brn : HrdfEmployerNo;
    public string EffectiveDebitAccountName => string.IsNullOrWhiteSpace(DebitAccountName) ? LegalCompanyName : DebitAccountName;
}

public sealed record PayrollExportLine(
    long ItemId,
    long StaffId,
    string StaffName,
    string Nric,
    string Passport,
    string Nationality,
    bool IsForeign,
    int? AgeYears,
    PayrollResidencyGroup ResidencyGroup,
    DateOnly? JoinDate,
    DateOnly? ResignDate,
    string EpfNo,
    string SocsoNo,
    string TaxNo,
    string BankName,
    string BankAccount,
    decimal GrossPay,
    decimal TotalDeductions,
    decimal NetPay,
    decimal EpfWage,
    decimal EpfEmp,
    decimal EpfEmpr,
    decimal SocsoWage,
    decimal SocsoEmp,
    decimal SocsoEmpr,
    decimal EisWage,
    decimal EisEmp,
    decimal EisEmpr,
    decimal HrdfWage,
    decimal HrdfEmpr,
    decimal PcbTaxableWage,
    decimal Pcb,
    decimal Cp38,
    string PayeeName = "",
    string PayeeId = "")
{
    public string PrimaryId => !IsForeign && !string.IsNullOrWhiteSpace(Nric) ? Nric : (!string.IsNullOrWhiteSpace(Passport) ? Passport : Nric);
}

public sealed record PayrollExportRun(
    long RunId,
    string Company,
    int PayYear,
    int PayMonth,
    string RunType,
    DateOnly PeriodStart,
    DateOnly PeriodEnd,
    string Status,
    bool IsShadowRun,
    CompanyExportProfile CompanyProfile,
    IReadOnlyList<PayrollExportLine> Lines,
    IReadOnlyList<string>? LoadWarnings = null)
{
    public IReadOnlyList<PayrollExportLine> OrderedLines => Lines.OrderBy(l => l.StaffName ?? string.Empty, StringComparer.OrdinalIgnoreCase).ThenBy(l => l.StaffId).ToList();

    public string CompanySlug => PayrollExportWriter.SanitizeFileSlug(string.IsNullOrWhiteSpace(CompanyProfile.ShortCompanyName) ? Company : CompanyProfile.ShortCompanyName);
}

public sealed record PayrollExportOutput(string FileName, string Content, int RecordCount, decimal TotalAmount, IReadOnlyList<string> Warnings, string ExporterKey = "");

public sealed record PayrollRunListItem(long RunId, string Company, int PayYear, int PayMonth, string RunType, string Status, bool IsShadowRun, int Headcount, decimal TotalNet, DateTime? UpdatedAt);

public interface IPayrollExporter
{
    IReadOnlyList<PayrollExportOutput> Generate(PayrollExportRun run);
}

// =============================================================================
// WRITER HELPERS
// =============================================================================

public static class PayrollExportWriter
{
    public const string CrLf = "\r\n";
    public static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

    public static string NormalizeCrLf(string content) =>
        (content ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", CrLf);

    public static string WriteToFile(PayrollExportOutput output, string directoryPath)
    {
        Directory.CreateDirectory(directoryPath);
        string path = Path.Combine(directoryPath, output.FileName);
        File.WriteAllText(path, NormalizeCrLf(output.Content), Utf8NoBom);
        return path;
    }

    public static List<string> WriteAllToDirectory(IEnumerable<PayrollExportOutput> outputs, string directoryPath)
    {
        var paths = new List<string>();
        foreach (var o in outputs) paths.Add(WriteToFile(o, directoryPath));
        return paths;
    }

    public static string CsvCell(string? value, char delimiter = ',')
    {
        string v = (value ?? string.Empty).Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Trim();
        return v.IndexOf(delimiter) >= 0 || v.Contains('"')
            ? "\"" + v.Replace("\"", "\"\"") + "\""
            : v;
    }

    public static string CsvLine(IEnumerable<string?> cells, char delimiter = ',') =>
        string.Join(delimiter, cells.Select(c => CsvCell(c, delimiter)));

    public static string FmtAmount(decimal amount) => amount.ToString("0.00", CultureInfo.InvariantCulture);

    public static string DigitsOnly(string? value) =>
        new string((value ?? string.Empty).Where(c => c is >= '0' and <= '9').ToArray());

    public static string PadRightTrunc(string? value, int width)
    {
        string v = (value ?? string.Empty).Replace("\r", " ").Replace("\n", " ").Replace("\t", " ").Trim();
        if (v.Length > width) v = v.Substring(0, width);
        return v.PadRight(width, ' ');
    }

    public static string PadLeftZero(string? value, int width)
    {
        string d = DigitsOnly(value);
        if (d.Length > width) d = d.Substring(d.Length - width);
        return d.PadLeft(width, '0');
    }

    public static string FmtSen(decimal amount, int width)
    {
        long sen = (long)decimal.Round(Math.Max(0m, amount) * 100m, 0, MidpointRounding.AwayFromZero);
        string s = sen.ToString(CultureInfo.InvariantCulture);
        if (s.Length > width) s = s.Substring(s.Length - width);
        return s.PadLeft(width, '0');
    }

    public static string PipeCell(string? value) =>
        (value ?? string.Empty).Replace("|", "").Replace("\r", "").Replace("\n", "").Trim();

    public static string SanitizeFileSlug(string? raw)
    {
        var sb = new StringBuilder();
        foreach (char ch in (raw ?? string.Empty).ToUpperInvariant())
        {
            char c = ch is (>= 'A' and <= 'Z') or (>= '0' and <= '9') ? ch : '_';
            if (c == '_' && sb.Length > 0 && sb[^1] == '_') continue;
            sb.Append(c);
        }
        string slug = sb.ToString().Trim('_');
        return slug.Length == 0 ? "COMPANY" : slug;
    }

    public static string NormalizeMalaysianNric(string? rawNric, bool isForeign)
    {
        string trimmed = (rawNric ?? string.Empty).Trim();
        if (isForeign) return trimmed;
        string digits = DigitsOnly(trimmed);
        if (digits.Length is >= 6 and <= 11) return digits.PadLeft(12, '0');
        if (digits.Length == 12) return digits;
        return trimmed;
    }

    public static string JoinLines(IEnumerable<string> lines) => string.Join(CrLf, lines) + CrLf;
}

// =============================================================================
// LOADER
// =============================================================================

public static class PayrollExportLoader
{
    private sealed class RunRow
    {
        public long RunId { get; set; }
        public string? Company { get; set; }
        public int PayYear { get; set; }
        public int PayMonth { get; set; }
        public string? RunType { get; set; }
        public DateTime PeriodStart { get; set; }
        public DateTime PeriodEnd { get; set; }
        public string? Status { get; set; }
        public bool IsShadowRun { get; set; }
    }

    private sealed class CompanyRow
    {
        public long CompanyId { get; set; }
        public string? LegalCompanyName { get; set; }
        public string? ShortCompanyName { get; set; }
        public string? Brn { get; set; }
        public string? Tin { get; set; }
        public bool HrdfExempt { get; set; }
        public string? EpfEmployerNo { get; set; }
        public string? SocsoEmployerNo { get; set; }
        public string? EisEmployerNo { get; set; }
        public string? LhdnEmployerNo { get; set; }
        public string? HrdfEmployerNo { get; set; }
        public string? BankCode { get; set; }
    }

    private sealed class BankRow
    {
        public string? BankName { get; set; }
        public string? AccountNo { get; set; }
        public string? AccountName { get; set; }
    }

    private sealed class ItemRow
    {
        public long ItemId { get; set; }
        public long StaffId { get; set; }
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
        public string? ItemBankName { get; set; }
        public string? ItemBankAccount { get; set; }
        public string? StaffName { get; set; }
        public string? Nric { get; set; }
        public string? Passport { get; set; }
        public string? Nationality { get; set; }
        public DateTime? JoinDate { get; set; }
        public DateTime? ResignDate { get; set; }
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
        public decimal Amount { get; set; }
    }

    private sealed class PayCodeRow
    {
        public string? PayCode { get; set; }
        public string? Category { get; set; }
        public bool IsEpfApplicable { get; set; }
        public bool IsSocsoApplicable { get; set; }
        public bool IsEisApplicable { get; set; }
        public bool IsPcbApplicable { get; set; }
        public bool IsHrdfApplicable { get; set; }
    }

    public static List<PayrollRunListItem> ListRuns(PostgreSqlService db, int limit = 50)
    {
        bool hasRunStatus = db.Query<int>(@"SELECT COUNT(*)::int FROM information_schema.columns
            WHERE table_schema = current_schema() AND table_name = 'payroll_runs' AND column_name = 'run_status'").FirstOrDefault() > 0;
        string statusExpr = hasRunStatus
            ? "CASE WHEN run_status IN ('Shadow', 'Draft') OR run_status IS NULL THEN 'Pending Review' ELSE run_status END"
            : "CASE WHEN status = 'Finalized' THEN 'Finalized' WHEN status = 'Void' THEN 'Voided' WHEN status = 'Verified' THEN 'Approved' ELSE 'Pending Review' END";
        string sql = $@"
SELECT run_id AS RunId, company AS Company, pay_year AS PayYear, pay_month AS PayMonth, run_type AS RunType,
       {statusExpr} AS Status, is_shadow_run AS IsShadowRun, headcount AS Headcount, total_net AS TotalNet, updated_at AS UpdatedAt
FROM payroll_runs
ORDER BY pay_year DESC, pay_month DESC, company ASC, is_shadow_run ASC, run_id DESC
LIMIT @Limit";
        return db.Query<ListRow>(sql, new { Limit = limit })
            .Select(r => new PayrollRunListItem(r.RunId, r.Company ?? "", r.PayYear, r.PayMonth, r.RunType ?? "", r.Status ?? "",
                r.IsShadowRun, r.Headcount, r.TotalNet, r.UpdatedAt))
            .ToList();
    }

    private sealed class ListRow
    {
        public long RunId { get; set; }
        public string? Company { get; set; }
        public int PayYear { get; set; }
        public int PayMonth { get; set; }
        public string? RunType { get; set; }
        public string? Status { get; set; }
        public bool IsShadowRun { get; set; }
        public int Headcount { get; set; }
        public decimal TotalNet { get; set; }
        public DateTime? UpdatedAt { get; set; }
    }

    public static PayrollExportRun LoadRun(PostgreSqlService db, long runId)
    {
        var warnings = new List<string>();

        // 1. Single batched schema feature-detection query.
        var present = new HashSet<string>(db.Query<string>(@"
SELECT table_name || ':' || column_name
FROM information_schema.columns
WHERE table_schema = current_schema() AND (
      (table_name = 'company_master' AND column_name = ANY(@Cm))
   OR (table_name = 'payroll_items' AND column_name IN ('hrdf_empr', 'payee_name_override', 'payee_nric_override'))
   OR (table_name = 'payroll_pay_codes' AND column_name = 'is_hrdf_applicable')
   OR (table_name = 'company_bank_accounts' AND column_name = 'company_id'))",
            new { Cm = new[] { "hrdf_exempt", "epf_employer_no", "socso_employer_no", "eis_employer_no", "lhdn_employer_no", "hrdf_employer_no", "bank_code" } }),
            StringComparer.OrdinalIgnoreCase);

        bool Has(string key) => present.Contains(key);
        string CmText(string col) => Has($"company_master:{col}") ? $"{col}::text" : "NULL::text";

        // 2. Run header.
        var run = db.Query<RunRow>(@"
SELECT run_id AS RunId, company AS Company, pay_year AS PayYear, pay_month AS PayMonth, run_type AS RunType,
       period_start AS PeriodStart, period_end AS PeriodEnd, status AS Status, is_shadow_run AS IsShadowRun
FROM payroll_runs WHERE run_id = @RunId", new { RunId = runId }).FirstOrDefault()
            ?? throw new InvalidOperationException($"Payroll run #{runId} was not found.");

        string company = run.Company ?? string.Empty;
        var periodStart = DateOnly.FromDateTime(run.PeriodStart);
        var periodEnd = DateOnly.FromDateTime(run.PeriodEnd);

        // 3. Company profile.
        string hrdfExpr = Has("company_master:hrdf_exempt") ? "COALESCE(hrdf_exempt, FALSE)" : "FALSE";
        string companySql = $@"
SELECT company_id AS CompanyId, legal_company_name AS LegalCompanyName, short_company_name AS ShortCompanyName,
       brn AS Brn, tin AS Tin, {hrdfExpr} AS HrdfExempt,
       {CmText("epf_employer_no")} AS EpfEmployerNo, {CmText("socso_employer_no")} AS SocsoEmployerNo,
       {CmText("eis_employer_no")} AS EisEmployerNo, {CmText("lhdn_employer_no")} AS LhdnEmployerNo,
       {CmText("hrdf_employer_no")} AS HrdfEmployerNo, {CmText("bank_code")} AS BankCode
FROM company_master
WHERE legal_company_name = @Company OR short_company_name = @Company
ORDER BY CASE WHEN legal_company_name = @Company THEN 0 ELSE 1 END
LIMIT 1";
        var cm = db.Query<CompanyRow>(companySql, new { Company = company }).FirstOrDefault();
        if (cm == null) warnings.Add($"Company '{company}' was not found in company_master; employer identifiers are blank.");

        foreach (var col in new[] { "epf_employer_no", "socso_employer_no", "lhdn_employer_no", "bank_code" })
            if (!Has($"company_master:{col}"))
                warnings.Add($"Schema: company_master.{col} column is missing; the related export header will be blank.");

        BankRow? bank = null;
        long companyId = cm?.CompanyId ?? 0;
        if (Has("company_bank_accounts:company_id") && companyId > 0)
        {
            bank = db.Query<BankRow>(@"
SELECT bank_name AS BankName, account_no AS AccountNo, account_name AS AccountName
FROM company_bank_accounts
WHERE company_id = @CompanyId AND is_active = TRUE
ORDER BY is_primary DESC, id ASC
LIMIT 1", new { CompanyId = companyId }).FirstOrDefault();
        }
        if (bank == null || string.IsNullOrWhiteSpace(bank.AccountNo))
            warnings.Add("Company primary debit bank account is not configured in company_bank_accounts.");

        var profile = new CompanyExportProfile(
            companyId,
            cm?.LegalCompanyName ?? company,
            cm?.ShortCompanyName ?? "",
            cm?.Brn ?? "",
            cm?.Tin ?? "",
            cm?.HrdfExempt ?? false,
            cm?.EpfEmployerNo ?? "",
            cm?.SocsoEmployerNo ?? "",
            cm?.EisEmployerNo ?? "",
            cm?.LhdnEmployerNo ?? "",
            cm?.HrdfEmployerNo ?? "",
            cm?.BankCode ?? "",
            bank?.BankName ?? "",
            bank?.AccountNo ?? "",
            bank?.AccountName ?? "");

        // 4. Items + staff.
        string hrdfItemExpr = Has("payroll_items:hrdf_empr") ? "COALESCE(i.hrdf_empr, 0)" : "0";
        string payeeNameExpr = Has("payroll_items:payee_name_override") ? "i.payee_name_override" : "NULL::text";
        string payeeNricExpr = Has("payroll_items:payee_nric_override") ? "i.payee_nric_override" : "NULL::text";
        string itemSql = $@"
SELECT i.item_id AS ItemId, i.staff_id AS StaffId,
       {payeeNameExpr} AS PayeeNameOverride, {payeeNricExpr} AS PayeeNricOverride,
       COALESCE(i.gross_pay, 0) AS GrossPay, COALESCE(i.total_deductions, 0) AS TotalDeductions, COALESCE(i.net_pay, 0) AS NetPay,
       COALESCE(i.epf_emp, 0) AS EpfEmp, COALESCE(i.epf_empr, 0) AS EpfEmpr,
       COALESCE(i.socso_emp, 0) AS SocsoEmp, COALESCE(i.socso_empr, 0) AS SocsoEmpr,
       COALESCE(i.eis_emp, 0) AS EisEmp, COALESCE(i.eis_empr, 0) AS EisEmpr,
       {hrdfItemExpr} AS HrdfEmpr, COALESCE(i.pcb, 0) AS Pcb,
       i.bank_name AS ItemBankName, i.bank_account AS ItemBankAccount,
       m.staff_name AS StaffName, m.nric::text AS Nric, m.passport AS Passport, m.nationality AS Nationality,
       m.join_date AS JoinDate, m.resign_date AS ResignDate,
       m.epf_no AS EpfNo, m.socso_no AS SocsoNo, m.tax_no AS TaxNo,
       m.bank_name AS StaffBankName, m.bank_account AS StaffBankAccount
FROM payroll_items i
LEFT JOIN staff_master m ON m.staff_id = i.staff_id
WHERE i.run_id = @RunId
ORDER BY m.staff_name, i.staff_id";
        var items = db.Query<ItemRow>(itemSql, new { RunId = runId }).ToList();

        // 5. Lines + pay-code rules.
        var linesByItem = new Dictionary<long, List<LineRow>>();
        if (items.Count > 0)
        {
            var ids = items.Select(i => i.ItemId).ToArray();
            foreach (var l in db.Query<LineRow>(
                         "SELECT item_id AS ItemId, pay_code AS PayCode, amount AS Amount FROM payroll_item_lines WHERE item_id = ANY(@ItemIds)",
                         new { ItemIds = ids }))
            {
                if (!linesByItem.TryGetValue(l.ItemId, out var list)) linesByItem[l.ItemId] = list = new List<LineRow>();
                list.Add(l);
            }
        }

        string hrdfRuleExpr = Has("payroll_pay_codes:is_hrdf_applicable") ? "COALESCE(is_hrdf_applicable, TRUE)" : "TRUE";
        var rules = new Dictionary<string, PayCodeRule>(StringComparer.OrdinalIgnoreCase);
        try
        {
            foreach (var r in db.Query<PayCodeRow>($@"
SELECT pay_code AS PayCode, category AS Category, is_epf_applicable AS IsEpfApplicable, is_socso_applicable AS IsSocsoApplicable,
       is_eis_applicable AS IsEisApplicable, is_pcb_applicable AS IsPcbApplicable, {hrdfRuleExpr} AS IsHrdfApplicable
FROM payroll_pay_codes WHERE is_active = TRUE"))
            {
                if (string.IsNullOrWhiteSpace(r.PayCode)) continue;
                var cat = Enum.TryParse<PayrollPayCategory>(r.Category, ignoreCase: true, out var c) ? c : PayrollPayCategory.Earning;
                string code = r.PayCode.Trim();
                rules[code] = new PayCodeRule(code, cat, r.IsEpfApplicable, r.IsSocsoApplicable, r.IsEisApplicable, r.IsPcbApplicable, r.IsHrdfApplicable);
            }
        }
        catch (Exception ex)
        {
            warnings.Add($"Pay-code rules could not be read ({ex.Message}); using built-in defaults.");
        }
        IReadOnlyDictionary<string, PayCodeRule> effectiveRules = rules.Count > 0 ? rules : PayrollStatutoryEngine.DefaultPayCodeRules;

        // 6. Build export lines.
        var lines = new List<PayrollExportLine>();
        foreach (var it in items)
        {
            string nat = (it.Nationality ?? string.Empty).Trim();
            bool isForeign = !string.IsNullOrWhiteSpace(nat) && !string.Equals(nat, "Malaysian", StringComparison.OrdinalIgnoreCase);
            string nric = PayrollExportWriter.NormalizeMalaysianNric(it.Nric, isForeign);
            int? age = isForeign ? null : PayrollShadowRunService.TryDeriveAgeFromNric(nric, periodEnd.ToDateTime(TimeOnly.MinValue));
            var residency = PayrollStatutoryEngine.ResolveResidencyGroup(isForeign, age ?? 30);

            decimal epfW, socsoW, eisW, hrdfW, pcbW, cp38 = 0m;
            if (linesByItem.TryGetValue(it.ItemId, out var itemLines) && itemLines.Count > 0)
            {
                epfW = socsoW = eisW = hrdfW = pcbW = 0m;
                foreach (var l in itemLines)
                {
                    string code = (l.PayCode ?? string.Empty).Trim();
                    if (string.Equals(code, "CP38", StringComparison.OrdinalIgnoreCase)) cp38 += Math.Abs(l.Amount);
                    if (!effectiveRules.TryGetValue(code, out var rule)) continue;
                    decimal signed = rule.Category is PayrollPayCategory.Earning or PayrollPayCategory.Adjustment ? l.Amount : -l.Amount;
                    if (rule.IsEpfApplicable) epfW += signed;
                    if (rule.IsSocsoApplicable) socsoW += signed;
                    if (rule.IsEisApplicable) eisW += signed;
                    if (rule.IsHrdfApplicable) hrdfW += signed;
                    if (rule.IsPcbApplicable) pcbW += signed;
                }
                epfW = Math.Max(0m, epfW); socsoW = Math.Max(0m, socsoW); eisW = Math.Max(0m, eisW);
                hrdfW = Math.Max(0m, hrdfW); pcbW = Math.Max(0m, pcbW);
            }
            else
            {
                epfW = it.GrossPay;
                socsoW = it.GrossPay;
                eisW = !isForeign && age is >= 18 and < 60 ? it.GrossPay : 0m;
                hrdfW = !profile.HrdfExempt && !isForeign ? it.GrossPay : 0m;
                pcbW = it.GrossPay;
            }

            string bankName = !string.IsNullOrWhiteSpace(it.ItemBankName) ? it.ItemBankName! : (it.StaffBankName ?? "");
            string bankAcct = !string.IsNullOrWhiteSpace(it.ItemBankAccount) ? it.ItemBankAccount! : (it.StaffBankAccount ?? "");

            // Payee info is for the bank file only; statutory files keep the employee of record.
            string payeeName = !string.IsNullOrWhiteSpace(it.PayeeNameOverride) ? it.PayeeNameOverride!.Trim() : (it.StaffName ?? "");
            string payeeRaw = (it.PayeeNricOverride ?? "").Trim();
            string payeeId;
            if (payeeRaw.Length == 0)
                payeeId = !isForeign && !string.IsNullOrWhiteSpace(nric) ? nric : (!string.IsNullOrWhiteSpace(it.Passport) ? it.Passport!.Trim() : nric);
            else
                payeeId = payeeRaw.All(char.IsDigit) ? PayrollExportWriter.NormalizeMalaysianNric(payeeRaw, false) : payeeRaw;

            lines.Add(new PayrollExportLine(
                it.ItemId, it.StaffId, it.StaffName ?? "", nric, it.Passport ?? "", nat,
                isForeign, age, residency,
                it.JoinDate.HasValue ? DateOnly.FromDateTime(it.JoinDate.Value) : null,
                it.ResignDate.HasValue ? DateOnly.FromDateTime(it.ResignDate.Value) : null,
                it.EpfNo ?? "", it.SocsoNo ?? "", it.TaxNo ?? "",
                bankName.Trim(), bankAcct.Trim(),
                it.GrossPay, it.TotalDeductions, it.NetPay,
                epfW, it.EpfEmp, it.EpfEmpr,
                socsoW, it.SocsoEmp, it.SocsoEmpr,
                eisW, it.EisEmp, it.EisEmpr,
                hrdfW, it.HrdfEmpr,
                pcbW, it.Pcb, cp38, payeeName, payeeId));
        }

        return new PayrollExportRun(run.RunId, company, run.PayYear, run.PayMonth, run.RunType ?? "",
            periodStart, periodEnd, run.Status ?? "", run.IsShadowRun, profile, lines, warnings);
    }
}

// =============================================================================
// SUITE
// =============================================================================

public static class PayrollExportSuite
{
    public static IReadOnlyList<PayrollExportOutput> GenerateAll(PayrollExportRun run, BankIbgFormatConfig? bankFormat = null, bool includeTxtVariants = true)
    {
        var outputs = new List<PayrollExportOutput>
        {
            EpfFormAExporter.Generate(run)
        };
        if (includeTxtVariants) outputs.Add(EpfFormAExporter.GenerateFormATxt(run));
        outputs.Add(SocsoEisExporter.GenerateForm8ACsv(run));
        outputs.Add(SocsoEisExporter.GenerateEisCsv(run));
        if (includeTxtVariants) outputs.Add(SocsoEisExporter.GenerateAssistTxt(run));
        outputs.Add(HrdfExporter.Generate(run));
        outputs.Add(LhdnPcbExporter.GenerateCsv(run));
        if (includeTxtVariants) outputs.Add(LhdnPcbExporter.GenerateCp39Txt(run));
        outputs.Add(BankIbgExporter.Generate(run, bankFormat ?? BankIbgExporter.ResolveDefaultFormat(run.CompanyProfile)));
        return outputs;
    }
}
