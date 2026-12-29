namespace SKSB_App.Core.Integration.Payroll.Reports;

using Dapper;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Payroll.Exports;
using System.Globalization;
using System.Text.Json;

// =============================================================================
// MODELS
// =============================================================================

public sealed record GlAccountMapping(string SlotKey, string GlCode, string AccountName, string ProjectCode = "----");

public sealed record GlJournalLine(int Seq, string SlotKey, string AccCode, string AccountName, string Description, string Project, decimal Debit, decimal Credit);

public sealed record GlJournalDocument(
    long RunId, string Company, int PayYear, int PayMonth, string DocNo, DateOnly DocDate, string HeaderDescription,
    string RunStatus, bool IsShadowRun, string MappingSource, IReadOnlyList<GlJournalLine> Lines,
    decimal TotalDebit, decimal TotalCredit, decimal ImbalanceAmount, bool IsBalanced, IReadOnlyList<string> Warnings);

public sealed record GlJournalExportResult(GlJournalDocument Document, PayrollExportOutput CsvOutput, PayrollExportOutput JsonOutput);

// =============================================================================
// EXPORTER
// =============================================================================

public static class SqlAccountingGlExporter
{
    public const string RecommendedMappingTableDdl = """
CREATE TABLE IF NOT EXISTS public.payroll_gl_account_mappings (
    mapping_id   bigserial    PRIMARY KEY,
    company      varchar(150) NOT NULL DEFAULT '*',
    slot_key     varchar(40)  NOT NULL,
    gl_code      varchar(30)  NOT NULL,
    account_name varchar(150) NOT NULL DEFAULT '',
    project_code varchar(20)  NOT NULL DEFAULT '----',
    is_active    boolean      NOT NULL DEFAULT TRUE,
    updated_at   timestamptz  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT uq_payroll_gl_account_mappings UNIQUE (company, slot_key)
);
ALTER TABLE public.payroll_gl_account_mappings OWNER TO sksb_server;
""";

    public static readonly IReadOnlyDictionary<string, GlAccountMapping> DefaultGlMappings = new[]
    {
        new GlAccountMapping("SALARIES_WAGES", "904-000", "SALARIES - OFFICE"),
        new GlAccountMapping("OVERTIME", "904-000", "SALARIES - OFFICE (OVERTIME)"),
        new GlAccountMapping("ALLOWANCES", "904-000", "SALARIES - OFFICE (ALLOWANCES)"),
        new GlAccountMapping("BONUS", "904-001", "BONUS"),
        new GlAccountMapping("DIRECTOR_FEE", "918-000", "DIRECTOR'S REMUNERATION"),
        new GlAccountMapping("STAFF_CLAIMS", "904-000", "STAFF CLAIM REIMBURSEMENTS"),
        new GlAccountMapping("EMPLOYER_EPF", "908-000", "EPF - EMPLOYER"),
        new GlAccountMapping("EMPLOYER_SOCSO", "909-000", "SOCSO - EMPLOYER"),
        new GlAccountMapping("EMPLOYER_EIS", "909-001", "EIS - EMPLOYER"),
        new GlAccountMapping("EMPLOYER_HRDF", "947-000", "TRAINING FEE / HRDF LEVY"),
        new GlAccountMapping("NET_SALARY_PAYABLE", "410-010", "WAGES & SALARIES ACCRUED"),
        new GlAccountMapping("EPF_PAYABLE", "420-000", "EPF - STAFF & EMPLOYER PAYABLE"),
        new GlAccountMapping("SOCSO_PAYABLE", "430-000", "SOCSO - PAYABLE"),
        new GlAccountMapping("EIS_PAYABLE", "430-000", "EIS - PAYABLE"),
        new GlAccountMapping("HRDF_PAYABLE", "410-090", "HRDF LEVY ACCRUED"),
        new GlAccountMapping("PCB_PAYABLE", "410-020", "EMPLOYEES WITHHOLDING TAX / PCB PAYABLE"),
        new GlAccountMapping("ADVANCE_LOAN_RECOVERY", "410-010", "SALARY ADVANCE / LOAN RECOVERY"),
    }.ToDictionary(m => m.SlotKey, StringComparer.OrdinalIgnoreCase);

    private static readonly string[] DebitSlots =
    {
        "SALARIES_WAGES", "OVERTIME", "ALLOWANCES", "BONUS", "DIRECTOR_FEE", "STAFF_CLAIMS",
        "EMPLOYER_EPF", "EMPLOYER_SOCSO", "EMPLOYER_EIS", "EMPLOYER_HRDF"
    };

    private static readonly string[] CreditSlots =
    {
        "NET_SALARY_PAYABLE", "EPF_PAYABLE", "SOCSO_PAYABLE", "EIS_PAYABLE", "HRDF_PAYABLE", "PCB_PAYABLE", "ADVANCE_LOAN_RECOVERY"
    };

    private sealed class MappingRow
    {
        public string? Company { get; set; }
        public string? SlotKey { get; set; }
        public string? GlCode { get; set; }
        public string? AccountName { get; set; }
        public string? ProjectCode { get; set; }
    }

    private sealed class LineRow
    {
        public long ItemId { get; set; }
        public string? PayCode { get; set; }
        public decimal Amount { get; set; }
        public string? Category { get; set; }
    }

    public static GlJournalExportResult GenerateForRun(PostgreSqlService db, long runId, bool throwOnImbalance = true, string? docNoOverride = null)
    {
        var run = PayrollExportLoader.LoadRun(db, runId);
        var warnings = new List<string>();
        if (run.LoadWarnings != null) warnings.AddRange(run.LoadWarnings.Where(w => !w.Contains("bank account", StringComparison.OrdinalIgnoreCase)));

        bool hasRunStatus = PayrollReportCommon.ColumnSet(db, "payroll_runs", "run_status").Contains("run_status");
        string status = db.Query<string>($"SELECT {PayrollReportCommon.EffStatusExpr(hasRunStatus, "r")} FROM payroll_runs r WHERE r.run_id = @RunId", new { RunId = runId }).FirstOrDefault() ?? run.Status;
        bool shadow = run.IsShadowRun || status.Equals("Pending Review", StringComparison.OrdinalIgnoreCase) || status.Equals("Shadow", StringComparison.OrdinalIgnoreCase) || status.Equals("Draft", StringComparison.OrdinalIgnoreCase);
        if (shadow) warnings.Add($"Run #{runId} is '{status}' (non-final); the journal is for review only — do not post to SQL Accounting until finalized.");

        // Default project.
        string defaultProject = "----";
        if (PayrollReportCommon.ColumnSet(db, "company_master", "default_sql_account_project").Count > 0 && run.CompanyProfile.CompanyId > 0)
        {
            string? p = db.Query<string>("SELECT default_sql_account_project::text FROM company_master WHERE company_id = @Id", new { Id = run.CompanyProfile.CompanyId }).FirstOrDefault();
            if (!string.IsNullOrWhiteSpace(p)) defaultProject = p.Trim();
        }

        // Mappings.
        var map = new Dictionary<string, GlAccountMapping>(DefaultGlMappings, StringComparer.OrdinalIgnoreCase);
        string source = "Built-in defaults (ACC-0007.FDB)";
        bool hasTable = db.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM information_schema.tables WHERE table_schema = 'public' AND table_name = 'payroll_gl_account_mappings')");
        if (hasTable)
        {
            var rows = db.Query<MappingRow>(@"
SELECT company AS Company, slot_key AS SlotKey, gl_code AS GlCode, account_name AS AccountName, project_code AS ProjectCode
FROM public.payroll_gl_account_mappings
WHERE is_active = TRUE AND (company = @Company OR company IN ('*', ''))", new { Company = run.Company }).ToList();
            foreach (var wildcard in new[] { true, false })
                foreach (var r in rows.Where(r => (r.Company == "*" || string.IsNullOrEmpty(r.Company)) == wildcard))
                {
                    if (string.IsNullOrWhiteSpace(r.SlotKey) || string.IsNullOrWhiteSpace(r.GlCode)) continue;
                    string key = r.SlotKey.Trim().ToUpperInvariant();
                    string fallbackName = DefaultGlMappings.TryGetValue(key, out var d) ? d.AccountName : key;
                    map[key] = new GlAccountMapping(key, r.GlCode.Trim(),
                        string.IsNullOrWhiteSpace(r.AccountName) ? fallbackName : r.AccountName.Trim(),
                        string.IsNullOrWhiteSpace(r.ProjectCode) ? "" : r.ProjectCode.Trim());
                }
            source = "public.payroll_gl_account_mappings";
        }
        else
        {
            warnings.Add("Info: public.payroll_gl_account_mappings does not exist; using built-in default GL mappings. Create it with SqlAccountingGlExporter.RecommendedMappingTableDdl to customise accounts.");
        }

        // Lines.
        var lineRows = new Dictionary<long, List<LineRow>>();
        foreach (var l in db.Query<LineRow>(@"
SELECT l.item_id AS ItemId, l.pay_code AS PayCode, COALESCE(l.amount,0) AS Amount, c.category AS Category
FROM payroll_item_lines l
JOIN payroll_items i ON i.item_id = l.item_id
LEFT JOIN payroll_pay_codes c ON c.pay_code = l.pay_code
WHERE i.run_id = @RunId", new { RunId = runId }))
        {
            if (!lineRows.TryGetValue(l.ItemId, out var list)) lineRows[l.ItemId] = list = new List<LineRow>();
            list.Add(l);
        }

        // Buckets (signed, in their natural direction).
        var dr = DebitSlots.ToDictionary(s => s, _ => 0m);
        var cr = CreditSlots.ToDictionary(s => s, _ => 0m);

        foreach (var it in run.Lines)
        {
            if (it.NetPay < 0m) warnings.Add($"{it.StaffName} (#{it.StaffId}): negative net pay RM {it.NetPay:0.00}; posted as a debit.");
            cr["NET_SALARY_PAYABLE"] += it.NetPay;
            cr["EPF_PAYABLE"] += it.EpfEmp + it.EpfEmpr;
            cr["SOCSO_PAYABLE"] += it.SocsoEmp + it.SocsoEmpr;
            cr["EIS_PAYABLE"] += it.EisEmp + it.EisEmpr;
            cr["HRDF_PAYABLE"] += it.HrdfEmpr;
            dr["EMPLOYER_EPF"] += it.EpfEmpr;
            dr["EMPLOYER_SOCSO"] += it.SocsoEmpr;
            dr["EMPLOYER_EIS"] += it.EisEmpr;
            dr["EMPLOYER_HRDF"] += it.HrdfEmpr;
            cr["PCB_PAYABLE"] += it.Pcb;

            if (lineRows.TryGetValue(it.ItemId, out var lines) && lines.Count > 0)
            {
                foreach (var l in lines)
                {
                    string code = (l.PayCode ?? "").Trim().ToUpperInvariant();
                    decimal amt = l.Amount;
                    switch (code)
                    {
                        case "BASIC": case "PAID_LEAVE": dr["SALARIES_WAGES"] += amt; break;
                        case "UL": dr["SALARIES_WAGES"] -= Math.Abs(amt); break;
                        case "OT_1_5": case "OT_2_0": case "OT_3_0": case "SUNDAY": case "IJOB_ADD": dr["OVERTIME"] += amt; break;
                        case "ALLOW": case "COMM": dr["ALLOWANCES"] += amt; break;
                        case "BONUS": dr["BONUS"] += amt; break;
                        case "DIR_FEE": dr["DIRECTOR_FEE"] += amt; break;
                        case "CLAIM": dr["STAFF_CLAIMS"] += amt; break;
                        case "CP38": cr["PCB_PAYABLE"] += Math.Abs(amt); break;
                        case "ADV": case "ADV_PAID": case "LOAN": case "DED": cr["ADVANCE_LOAN_RECOVERY"] += amt; break;
                        default:
                        {
                            var cat = Enum.TryParse<PayrollPayCategory>(l.Category, ignoreCase: true, out var c)
                                ? c : (PayrollStatutoryEngine.GetDefaultPayCodeRule(code)?.Category ?? PayrollPayCategory.Earning);
                            if (cat is PayrollPayCategory.Earning or PayrollPayCategory.Adjustment) dr["ALLOWANCES"] += amt;
                            else cr["ADVANCE_LOAN_RECOVERY"] += amt;
                            break;
                        }
                    }
                }
            }
            else
            {
                dr["SALARIES_WAGES"] += it.GrossPay;
                decimal other = it.TotalDeductions - (it.EpfEmp + it.SocsoEmp + it.EisEmp + it.Pcb);
                if (other < 0m)
                    warnings.Add($"{it.StaffName} (#{it.StaffId}): total deductions are less than statutory employee deductions by RM {Math.Abs(other):0.00}; journal may be unbalanced.");
                cr["ADVANCE_LOAN_RECOVERY"] += Math.Max(0m, other);
            }
        }

        // Emit lines.
        var journal = new List<GlJournalLine>();
        int seq = 0;
        string periodLabel = new DateTime(run.PayYear, run.PayMonth, 1).ToString("MMM yyyy", CultureInfo.InvariantCulture);
        void Emit(string slot, decimal natural, bool naturalIsDebit)
        {
            decimal v = Math.Round(natural, 2, MidpointRounding.AwayFromZero);
            if (v == 0m) return;
            bool debit = naturalIsDebit ? v > 0m : v < 0m;
            decimal amount = Math.Abs(v);
            var m = map.TryGetValue(slot, out var mm) ? mm : DefaultGlMappings[slot];
            string project = string.IsNullOrWhiteSpace(m.ProjectCode) ? defaultProject : m.ProjectCode;
            journal.Add(new GlJournalLine(++seq, slot, m.GlCode, m.AccountName, $"Payroll {periodLabel} - {m.AccountName}", project,
                debit ? amount : 0m, debit ? 0m : amount));
        }
        foreach (var s in DebitSlots) Emit(s, dr[s], true);
        foreach (var s in CreditSlots) Emit(s, cr[s], false);

        decimal totalDebit = journal.Sum(l => l.Debit);
        decimal totalCredit = journal.Sum(l => l.Credit);
        decimal imbalance = totalDebit - totalCredit;
        if (imbalance != 0m)
        {
            warnings.Insert(0, $"ERROR: Journal is out of balance by RM {imbalance:0.00} (Debit RM {totalDebit:0.00} vs Credit RM {totalCredit:0.00}).");
            if (throwOnImbalance)
                throw new InvalidOperationException($"GL journal for payroll run #{runId} is out of balance by RM {imbalance:0.00} (Debit RM {totalDebit:0.00} != Credit RM {totalCredit:0.00}).");
        }
        if (journal.Count == 0) warnings.Add("The run produced no journal lines (all amounts are zero).");

        string docNo = string.IsNullOrWhiteSpace(docNoOverride) ? $"JV-PAY-{run.PayYear:0000}{run.PayMonth:00}-R{runId}" : docNoOverride.Trim();
        string header = $"Payroll {new DateTime(run.PayYear, run.PayMonth, 1).ToString("MMMM yyyy", CultureInfo.InvariantCulture)} - {run.Company}{(shadow ? " (DRAFT)" : "")}";
        var doc = new GlJournalDocument(runId, run.Company, run.PayYear, run.PayMonth, docNo, run.PeriodEnd, header, status, shadow, source,
            journal, totalDebit, totalCredit, imbalance, imbalance == 0m, warnings);
        return new GlJournalExportResult(doc, GenerateCsv(doc, run.CompanySlug), GenerateJson(doc, run.CompanySlug));
    }

    // =========================================================================
    // OUTPUT
    // =========================================================================
    public static PayrollExportOutput GenerateCsv(GlJournalDocument doc, string? companySlug = null)
    {
        string slug = companySlug ?? PayrollExportWriter.SanitizeFileSlug(doc.Company);
        var lines = new List<string> { "DocNo,DocDate,HeaderDescription,Seq,AccCode,AccountName,LineDescription,Project,Debit,Credit,SlotKey" };
        foreach (var l in doc.Lines)
            lines.Add(PayrollExportWriter.CsvLine(new[]
            {
                doc.DocNo, doc.DocDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), doc.HeaderDescription, l.Seq.ToString(),
                l.AccCode, l.AccountName, l.Description, l.Project, PayrollExportWriter.FmtAmount(l.Debit), PayrollExportWriter.FmtAmount(l.Credit), l.SlotKey
            }));
        return new PayrollExportOutput($"SQLAcc_GL_JV_{slug}_{doc.PayYear:0000}{doc.PayMonth:00}_Run{doc.RunId}.csv",
            PayrollExportWriter.JoinLines(lines), doc.Lines.Count, doc.TotalDebit, doc.Warnings, "SQLACC_GL_CSV");
    }

    public static PayrollExportOutput GenerateJson(GlJournalDocument doc, string? companySlug = null)
    {
        string slug = companySlug ?? PayrollExportWriter.SanitizeFileSlug(doc.Company);
        var payload = new
        {
            docNo = doc.DocNo,
            docDate = doc.DocDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            headerDescription = doc.HeaderDescription,
            company = doc.Company,
            runId = doc.RunId,
            payYear = doc.PayYear,
            payMonth = doc.PayMonth,
            runStatus = doc.RunStatus,
            isShadowRun = doc.IsShadowRun,
            mappingSource = doc.MappingSource,
            totalDebit = doc.TotalDebit,
            totalCredit = doc.TotalCredit,
            imbalanceAmount = doc.ImbalanceAmount,
            isBalanced = doc.IsBalanced,
            warnings = doc.Warnings,
            lines = doc.Lines.Select(l => new
            {
                seq = l.Seq, slotKey = l.SlotKey, accCode = l.AccCode, accountName = l.AccountName,
                description = l.Description, project = l.Project, debit = l.Debit, credit = l.Credit
            })
        };
        string json = JsonSerializer.Serialize(payload, new JsonSerializerOptions { WriteIndented = true, PropertyNamingPolicy = JsonNamingPolicy.CamelCase });
        return new PayrollExportOutput($"SQLAcc_GL_JV_{slug}_{doc.PayYear:0000}{doc.PayMonth:00}_Run{doc.RunId}.json",
            json, doc.Lines.Count, doc.TotalDebit, doc.Warnings, "SQLACC_GL_JSON");
    }

    public static List<string> WriteToDirectory(GlJournalExportResult result, string directoryPath) =>
        PayrollExportWriter.WriteAllToDirectory(new[] { result.CsvOutput, result.JsonOutput }, directoryPath);
}
