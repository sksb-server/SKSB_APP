namespace SKSB_App.Core.Integration.Payroll;

using Dapper;
using SKSB_App.Core.Integration.Database;
using System.Globalization;
using System.Text.Json;

public sealed record PayrollShadowRunRequest(string Company, int PayYear, int PayMonth, string RunType = "Regular", string CreatedBy = "SYSTEM",
    decimal WorkingDaysPerMonth = 26m, decimal HoursPerDay = 8m, decimal OtMultiplier = 1.5m, bool IsShadowRun = true);

public sealed record PayrollShadowRunSummary(long RunId, string Company, int PayYear, int PayMonth, int Headcount,
    decimal TotalGross, decimal TotalDeductions, decimal TotalNet,
    decimal TotalEpfEmp, decimal TotalEpfEmpr, decimal TotalSocsoEmp, decimal TotalSocsoEmpr,
    decimal TotalEisEmp, decimal TotalEisEmpr, decimal TotalPcb, IReadOnlyList<string> Warnings, decimal TotalHrdf = 0m, string RunStatus = "Pending Review");

/// <summary>Phase 3: generates non-authoritative shadow payroll runs from live attendance/leave/salary data.</summary>
public sealed class PayrollShadowRunService(PostgreSqlService db)
{
    private sealed class PayCodeRow { public string PayCode { get; set; } = ""; public string? Category { get; set; } public bool IsEpfApplicable { get; set; } public bool IsSocsoApplicable { get; set; } public bool IsEisApplicable { get; set; } public bool IsPcbApplicable { get; set; } public bool? IsHrdfApplicable { get; set; } public bool? IsAdditionalRemuneration { get; set; } }
    private sealed class ConfigRow { public string Scheme { get; set; } = ""; public string? ResidencyGroup { get; set; } public string? Params { get; set; } }
    private sealed class StaffRow { public long StaffId { get; set; } public string? StaffName { get; set; } public string? Nric { get; set; } public string? Nationality { get; set; } public string? BankName { get; set; } public string? BankAccount { get; set; } public long EmploymentId { get; set; } public DateTime EffectiveFrom { get; set; } public DateTime? EffectiveTo { get; set; } public DateTime? JoinDate { get; set; } public DateTime? ResignDate { get; set; } public decimal? EpfEeRateOverride { get; set; } public bool IsNomineeSpell { get; set; } public bool SkipAttendanceSync { get; set; } public long? PayeeStaffId { get; set; } public string? PayeeNameOverride { get; set; } public string? PayeeNricOverride { get; set; } public string? EffectiveBankName { get; set; } public string? EffectiveBankAccount { get; set; } }
    private sealed class SalaryRow { public long StaffId { get; set; } public long? EmploymentId { get; set; } public string? SalaryBasis { get; set; } public decimal SalaryRate { get; set; } }
    private sealed class AttRow { public long StaffId { get; set; } public int DaysWorked { get; set; } public decimal OtHours { get; set; } }
    private sealed class OverlapRow { public long StaffId { get; set; } public string Companies { get; set; } = ""; }
    private sealed class LeaveSpanRow { public long StaffId { get; set; } public DateTime LeaveDate { get; set; } public DateTime? LeaveEndDate { get; set; } public decimal LeaveDay { get; set; } }

    private sealed class AdjustmentRow { public long AdjustmentId { get; set; } public long StaffId { get; set; } public long? EmploymentId { get; set; } public string PayCode { get; set; } = ""; public string? Description { get; set; } public decimal Units { get; set; } public decimal Rate { get; set; } public decimal Amount { get; set; } public long? SourceClaimId { get; set; } public long? SourceFileId { get; set; } }
    private sealed class ClaimLinkRow { public long ClaimId { get; set; } public long StaffId { get; set; } public string PayrollPayCode { get; set; } = ""; public string? Description { get; set; } public decimal Amount { get; set; } public long? ReceiptFileId { get; set; } public DateTime? ClaimDate { get; set; } }

    private sealed class TaxProfileRow { public long StaffId { get; set; } public string? MaritalStatus { get; set; } public bool SpouseWorking { get; set; } public int ChildrenUnder18 { get; set; } public int ChildrenHigherEd { get; set; } public int ChildrenDisabled { get; set; } public bool IsDisabledSelf { get; set; } public bool IsDisabledSpouse { get; set; } public decimal ZakatMonthly { get; set; } public string? AdditionalReliefsJson { get; set; } public bool IsTaxNonResident { get; set; } }
    private sealed class YtdRow { public long StaffId { get; set; } public decimal YtdGross { get; set; } public decimal YtdEpf { get; set; } public decimal YtdPcb { get; set; } public decimal YtdZakat { get; set; } public decimal YtdBik { get; set; } public int MonthsProcessed { get; set; } }

    private sealed record LineOut(string PayCode, string Description, decimal Units, decimal Rate, decimal Amount, string SourceRef = "SHADOW_GEN", long? SourceFileId = null);
    private sealed record ItemOut(StaffRow Staff, SalaryRow Salary, int DaysWorked, decimal OtHours, decimal UnpaidDays, PayrollCalculationResult Calc, List<LineOut> Lines, string Notes);

    public PayrollShadowRunSummary GenerateAndSaveShadowRun(PayrollShadowRunRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (string.IsNullOrWhiteSpace(request.Company)) throw new ArgumentException("Company is required.", nameof(request));
        var periodStart = new DateTime(request.PayYear, request.PayMonth, 1);
        var periodEnd = periodStart.AddMonths(1).AddDays(-1);
        var p = new { Company = request.Company, PeriodStart = periodStart, PeriodEnd = periodEnd };
        var warnings = new List<string>();

        // ---- Reference data ----
        bool hasPayCodeHrdf = HasColumn("payroll_pay_codes", "is_hrdf_applicable");
        bool hasPayCodeAddRem = HasColumn("payroll_pay_codes", "is_additional_remuneration");
        var payCodes = db.Query<PayCodeRow>($"SELECT pay_code, category, is_epf_applicable, is_socso_applicable, is_eis_applicable, is_pcb_applicable{(hasPayCodeHrdf ? ", is_hrdf_applicable" : "")}{(hasPayCodeAddRem ? ", COALESCE(is_additional_remuneration, FALSE) AS is_additional_remuneration" : "")} FROM payroll_pay_codes WHERE is_active = TRUE")
            .ToDictionary(r => r.PayCode, r => new PayCodeRule(r.PayCode,
                Enum.TryParse<PayrollPayCategory>(r.Category, true, out var cat) ? cat : PayrollPayCategory.Earning,
                r.IsEpfApplicable, r.IsSocsoApplicable, r.IsEisApplicable, r.IsPcbApplicable,
                hasPayCodeHrdf ? (r.IsHrdfApplicable ?? false) : PayrollStatutoryEngine.GetDefaultPayCodeRule(r.PayCode)?.IsHrdfApplicable ?? false,
                hasPayCodeAddRem ? (r.IsAdditionalRemuneration ?? false) : PayrollStatutoryEngine.GetDefaultPayCodeRule(r.PayCode)?.IsAdditionalRemuneration ?? false), StringComparer.OrdinalIgnoreCase);
        IReadOnlyDictionary<string, PayCodeRule> rules = payCodes.Count > 0 ? payCodes : PayrollStatutoryEngine.DefaultPayCodeRules;
        if (payCodes.Count == 0) warnings.Add("No active payroll_pay_codes found; using engine defaults.");

        var configs = db.Query<ConfigRow>(@"SELECT scheme, residency_group, params::text AS params FROM payroll_statutory_configs
            WHERE effective_from <= @PeriodEnd AND (effective_to IS NULL OR effective_to >= @PeriodEnd) ORDER BY effective_from DESC", p).ToList();

        bool companyHrdfExempt = HasColumn("company_master", "hrdf_exempt")
            && db.Query<bool>("SELECT COALESCE(hrdf_exempt, FALSE) FROM company_master WHERE legal_company_name = @Company LIMIT 1",
                new { request.Company }).FirstOrDefault();
        if (companyHrdfExempt) warnings.Add("HRDF exempt for this company (company_master.hrdf_exempt = true).");

        // ---- Optional Phase 3 schema feature detection (safe pre- and post-migration) ----
        bool hasEpfOverrideCol = HasColumn("staff_employment_history", "epf_ee_rate_override");
        bool hasSalaryEmpCol = HasColumn("staff_salaries", "employment_id");
        bool hasNomineeCol = HasColumn("staff_employment_history", "is_nominee_spell");
        bool hasSkipAttCol = HasColumn("staff_employment_history", "skip_attendance_sync");
        bool hasPayeeStaffIdCol = HasColumn("staff_employment_history", "payee_staff_id");
        bool hasPayeeNameCol = HasColumn("staff_employment_history", "payee_name_override");
        bool hasPayeeNricCol = HasColumn("staff_employment_history", "payee_nric_override");
        bool hasPayeeBankNameCol = HasColumn("staff_employment_history", "payee_bank_name_override");
        bool hasPayeeBankAcctCol = HasColumn("staff_employment_history", "payee_bank_acct_override");
        bool hasItemPayeeStaffIdCol = HasColumn("payroll_items", "payee_staff_id");
        bool hasItemPayeeNameCol = HasColumn("payroll_items", "payee_name_override");
        bool hasItemPayeeNricCol = HasColumn("payroll_items", "payee_nric_override");

        // ---- Staff, salary, attendance, leave ----
        var epfOverrideSelect = hasEpfOverrideCol ? "h.epf_ee_rate_override" : "NULL::numeric AS epf_ee_rate_override";
        var nomineeSel = hasNomineeCol ? "h.is_nominee_spell" : "FALSE AS is_nominee_spell";
        var skipAttSel = hasSkipAttCol ? "h.skip_attendance_sync" : "FALSE AS skip_attendance_sync";
        var payeeIdSel = hasPayeeStaffIdCol ? "h.payee_staff_id" : "NULL::bigint AS payee_staff_id";
        var explicitName = hasPayeeNameCol ? "NULLIF(TRIM(h.payee_name_override), '')" : "NULL::text";
        var explicitNric = hasPayeeNricCol ? "NULLIF(TRIM(h.payee_nric_override), '')" : "NULL::text";
        var explicitBank = hasPayeeBankNameCol ? "NULLIF(TRIM(h.payee_bank_name_override), '')" : "NULL::text";
        var explicitAcct = hasPayeeBankAcctCol ? "NULLIF(TRIM(h.payee_bank_acct_override), '')" : "NULL::text";
        var payeeNameSel = hasPayeeStaffIdCol
            ? $"COALESCE({explicitName}, CASE WHEN h.payee_staff_id IS NOT NULL THEN NULLIF(TRIM(pm.staff_name), '') END) AS payee_name_override"
            : $"{explicitName} AS payee_name_override";
        var payeeNricSel = hasPayeeStaffIdCol
            ? $"COALESCE({explicitNric}, CASE WHEN h.payee_staff_id IS NOT NULL THEN NULLIF(TRIM(pm.nric::text), '') END) AS payee_nric_override"
            : $"{explicitNric} AS payee_nric_override";
        var effBankSel = hasPayeeStaffIdCol
            ? $"COALESCE({explicitBank}, CASE WHEN h.payee_staff_id IS NOT NULL THEN NULLIF(TRIM(pm.bank_name), '') END, m.bank_name) AS effective_bank_name"
            : $"COALESCE({explicitBank}, m.bank_name) AS effective_bank_name";
        var effAcctSel = hasPayeeStaffIdCol
            ? $"COALESCE({explicitAcct}, CASE WHEN h.payee_staff_id IS NOT NULL THEN NULLIF(TRIM(pm.bank_account), '') END, m.bank_account) AS effective_bank_account"
            : $"COALESCE({explicitAcct}, m.bank_account) AS effective_bank_account";
        var payeeJoin = hasPayeeStaffIdCol ? "LEFT JOIN staff_master pm ON pm.staff_id = h.payee_staff_id" : "";
        var staff = db.Query<StaffRow>($@"SELECT DISTINCT ON (m.staff_id) m.staff_id, m.staff_name, m.nric, m.nationality, m.bank_name, m.bank_account, h.employment_id,
                h.effective_from, h.effective_to, m.join_date, m.resign_date, {epfOverrideSelect},
                {nomineeSel}, {skipAttSel}, {payeeIdSel}, {payeeNameSel}, {payeeNricSel}, {effBankSel}, {effAcctSel}
            FROM staff_employment_history h JOIN staff_master m ON m.staff_id = h.staff_id {payeeJoin}
            WHERE h.company = @Company AND h.effective_from <= @PeriodEnd AND (h.effective_to IS NULL OR h.effective_to >= @PeriodStart)
              AND (m.join_date IS NULL OR m.join_date <= @PeriodEnd) AND (m.resign_date IS NULL OR m.resign_date >= @PeriodStart)
            ORDER BY m.staff_id, h.employment_id DESC", p).ToList();

        var dualCompanyMap = db.Query<OverlapRow>(@"SELECT staff_id, string_agg(DISTINCT company, ', ' ORDER BY company) AS companies
            FROM staff_employment_history
            WHERE effective_from <= @PeriodEnd AND (effective_to IS NULL OR effective_to >= @PeriodStart)
            GROUP BY staff_id HAVING COUNT(DISTINCT company) > 1", p)
            .ToDictionary(r => r.StaffId, r => r.Companies);

        var salaryRows = hasSalaryEmpCol
            ? db.Query<SalaryRow>(@"SELECT DISTINCT ON (staff_id, employment_id) staff_id, employment_id, salary_basis, salary_rate FROM staff_salaries
                WHERE effective_date <= @PeriodEnd ORDER BY staff_id, employment_id, effective_date DESC, salary_id DESC", p).ToList()
            : db.Query<SalaryRow>(@"SELECT DISTINCT ON (staff_id) staff_id, NULL::bigint AS employment_id, salary_basis, salary_rate FROM staff_salaries
                WHERE effective_date <= @PeriodEnd ORDER BY staff_id, effective_date DESC, salary_id DESC", p).ToList();

        SalaryRow? PickSalary(long staffId, long employmentId) =>
            salaryRows.FirstOrDefault(r => r.StaffId == staffId && r.EmploymentId == employmentId)
            ?? salaryRows.FirstOrDefault(r => r.StaffId == staffId && r.EmploymentId == null);

        var attendance = db.Query<AttRow>(@"SELECT staff_id, (COUNT(*) FILTER (WHERE COALESCE(regular_shift, 0) > 0 OR clock_in_time IS NOT NULL))::int AS days_worked,
                COALESCE(SUM(COALESCE(ot_hours, 0) + COALESCE(additional_ot_hours, 0)), 0) AS ot_hours
            FROM daily_attendances WHERE schedule_date BETWEEN @PeriodStart AND @PeriodEnd GROUP BY staff_id", p).ToDictionary(r => r.StaffId);

        var leaves = db.Query<LeaveSpanRow>(@"SELECT staff_id, leave_date, leave_end_date, COALESCE(leave_day, 0) AS leave_day FROM staff_leaves
            WHERE leave_type = 'Unpaid_Leave'
              AND leave_date <= @PeriodEnd AND COALESCE(leave_end_date, leave_date) >= @PeriodStart
              AND COALESCE(LOWER(status), '') NOT IN ('rejected', 'cancelled')", p)
            .ToLookup(r => r.StaffId);

        decimal SumLeaveOverlap(IEnumerable<LeaveSpanRow> rows, DateTime winStart, DateTime winEnd) => rows.Sum(lv =>
        {
            var start = lv.LeaveDate.Date;
            var end = (lv.LeaveEndDate ?? lv.LeaveDate).Date;
            if (end < start) end = start;
            int spanDays = (end - start).Days + 1;
            var ovStart = start > winStart ? start : winStart;
            var ovEnd = end < winEnd ? end : winEnd;
            int ovDays = ovEnd >= ovStart ? (ovEnd - ovStart).Days + 1 : 0;
            if (ovDays == 0) return 0m;
            return ovDays == spanDays ? lv.LeaveDay : Math.Round(lv.LeaveDay * ovDays / spanDays, 2, MidpointRounding.AwayFromZero);
        });

        // ---- Phase 4 variable pay inputs (guarded; safe pre-migration) ----
        var adjustments = new List<AdjustmentRow>();
        var importedClaimIds = new HashSet<long>();
        if (HasTable("payroll_adjustments"))
        {
            adjustments = db.Query<AdjustmentRow>(@"SELECT adjustment_id, staff_id, employment_id, pay_code, description, units, rate, amount, source_claim_id, source_file_id
                FROM payroll_adjustments
                WHERE company = @Company AND COALESCE(review_status, '') <> 'Rejected'
                  AND ((is_recurring = FALSE AND pay_year = @PayYear AND pay_month = @PayMonth)
                    OR (is_recurring = TRUE AND effective_from <= @PeriodEnd AND (effective_to IS NULL OR effective_to >= @PeriodStart)))
                ORDER BY adjustment_id", new { request.Company, request.PayYear, request.PayMonth, PeriodStart = periodStart, PeriodEnd = periodEnd }).ToList();
            foreach (var a in adjustments) if (a.SourceClaimId.HasValue) importedClaimIds.Add(a.SourceClaimId.Value);
        }

        var claimLinks = new List<ClaimLinkRow>();
        bool hasClaimPayCode = HasColumn("claims_master", "payroll_pay_code");
        bool hasTypePayCode = HasColumn("lookup_sql_claim_types", "payroll_pay_code");
        // Best-effort (own transaction): make sure claims_master.settled_payroll_run_id exists before it is read.
        try
        {
            if (HasTable("claims_master") && !HasColumn("claims_master", "settled_payroll_run_id"))
                db.ExecuteInTransaction((c2, t2) => c2.Execute(@"ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS settled_payroll_run_id BIGINT NULL;
                    CREATE INDEX IF NOT EXISTS ix_claims_master_settled_payroll_run_id ON claims_master (settled_payroll_run_id) WHERE settled_payroll_run_id IS NOT NULL;", transaction: t2));
        }
        catch { }

        if (hasClaimPayCode)
        {
            var descSel = HasColumn("claims_master", "description") ? "c.description" : "NULL::text AS description";
            var fileSel = HasColumn("claims_master", "receipt_file_id") ? "c.receipt_file_id" : "NULL::bigint AS receipt_file_id";
            var codeExpr = "UPPER(BTRIM(c.payroll_pay_code))";
            var joinSql = "";
            var dateExpr = HasColumn("claims_master", "payout_date") && HasColumn("claims_master", "receipt_date") ? "COALESCE(c.payout_date, c.receipt_date)"
                         : HasColumn("claims_master", "payout_date") ? "c.payout_date" : "c.receipt_date";
            var amtExpr = HasColumn("claims_master", "tax_amount") ? "COALESCE(c.amount, 0) + COALESCE(c.tax_amount, 0)" : "COALESCE(c.amount, 0)";
            var periodCond = HasColumn("claims_master", "payroll_period_year") && HasColumn("claims_master", "payroll_period_month")
                ? "((c.payroll_period_year IS NOT NULL AND c.payroll_period_month IS NOT NULL AND (c.payroll_period_year < @PayYear OR (c.payroll_period_year = @PayYear AND c.payroll_period_month <= @PayMonth))) OR ((c.payroll_period_year IS NULL OR c.payroll_period_month IS NULL) AND (" + dateExpr + " IS NULL OR " + dateExpr + " <= @PeriodEnd)))"
                : "(" + dateExpr + " IS NULL OR " + dateExpr + " <= @PeriodEnd)";
            bool hasRunStatus = HasColumn("payroll_runs", "run_status");
            bool hasReplaces = HasColumn("payroll_runs", "replaces_run_id");
            string prStatus = hasRunStatus ? "COALESCE(pr.run_status, pr.status, '')" : "COALESCE(pr.status, '')";
            var extra = new System.Text.StringBuilder();
            if (HasColumn("claims_master", "payroll_run_id")) extra.Append(" AND c.payroll_run_id IS NULL");
            if (HasColumn("claims_master", "flow_type")) extra.Append(" AND COALESCE(c.flow_type, '') NOT IN ('Payroll Payout', 'Statutory Payout')");
            if (HasColumn("claims_master", "status")) extra.Append(" AND COALESCE(c.status, '') <> 'Rejected'");
            if (HasColumn("claims_master", "review_status")) extra.Append(" AND COALESCE(c.review_status, '') <> 'Rejected'");
            if (HasColumn("claims_master", "settled_payroll_run_id"))
            {
                string pr2 = hasRunStatus ? "COALESCE(pr2.run_status, pr2.status, '')" : "COALESCE(pr2.status, '')";
                extra.Append($@" AND (c.settled_payroll_run_id IS NULL OR NOT EXISTS (
                    SELECT 1 FROM payroll_runs pr2 WHERE pr2.run_id = c.settled_payroll_run_id AND {pr2} = 'Finalized'))");
            }
            if (HasTable("payroll_item_lines") && HasTable("payroll_items"))
            {
                string newerSql = hasReplaces
                    ? $@" AND NOT EXISTS (SELECT 1 FROM payroll_runs newer WHERE newer.replaces_run_id = pr.run_id
                        AND {(hasRunStatus ? "COALESCE(newer.run_status, newer.status, '')" : "COALESCE(newer.status, '')")} NOT IN ('Voided', 'Void'))"
                    : "";
                extra.Append($@" AND NOT EXISTS (
                    SELECT 1 FROM payroll_item_lines pil
                    JOIN payroll_items pi ON pi.item_id = pil.item_id
                    JOIN payroll_runs pr ON pr.run_id = pi.run_id
                    WHERE pil.source_ref = 'CLAIM:' || c.claim_id::text
                      AND {prStatus} NOT IN ('Voided', 'Void'){newerSql}
                      AND ({prStatus} = 'Finalized'
                           OR LOWER(TRIM(pr.company)) <> LOWER(TRIM(@Company))
                           OR (pr.pay_year, pr.pay_month) <> (@PayYear, @PayMonth)))");
            }
            claimLinks = db.Query<ClaimLinkRow>($@"SELECT c.claim_id, c.staff_id, {codeExpr} AS payroll_pay_code, {descSel}, {amtExpr} AS amount, {fileSel}, {dateExpr} AS claim_date
                FROM claims_master c
                {joinSql}
                WHERE c.direction = 'Out' AND COALESCE(c.is_approved, FALSE) = TRUE AND c.payroll_pay_code IS NOT NULL AND BTRIM(c.payroll_pay_code) <> ''
                  AND {periodCond}{extra}
                ORDER BY c.claim_id", new { request.Company, request.PayYear, request.PayMonth, PeriodEnd = periodEnd }).ToList();
        }
        var consumedClaimIds = new HashSet<long>();

        // ---- Cumulative YTD PCB inputs (guarded; legacy flat estimate when no supporting tables/history exist) ----
        var staffIds = staff.Select(x => x.StaffId).ToArray();
        var taxProfiles = new Dictionary<long, StaffTaxProfile>();
        var nonResidentIds = new HashSet<long>();
        if (HasTable("staff_tax_profiles") && staffIds.Length > 0)
        {
            var nonResSel = HasColumn("staff_tax_profiles", "is_tax_non_resident") ? "COALESCE(is_tax_non_resident, FALSE) AS is_tax_non_resident" : "FALSE AS is_tax_non_resident";
            foreach (var r in db.Query<TaxProfileRow>($@"SELECT staff_id, marital_status, spouse_working, children_under_18, children_higher_ed, children_disabled,
                    is_disabled_self, is_disabled_spouse, zakat_monthly, additional_reliefs_json::text AS additional_reliefs_json, {nonResSel}
                FROM staff_tax_profiles WHERE staff_id = ANY(@Ids)", new { Ids = staffIds }))
            {
                decimal extra = 0m;
                if (!string.IsNullOrWhiteSpace(r.AdditionalReliefsJson))
                    try
                    {
                        using var doc = JsonDocument.Parse(r.AdditionalReliefsJson);
                        if (doc.RootElement.ValueKind == JsonValueKind.Object)
                            foreach (var prop in doc.RootElement.EnumerateObject())
                                if (prop.Value.ValueKind == JsonValueKind.Number && prop.Value.TryGetDecimal(out var v) && v > 0m) extra += v;
                    }
                    catch (JsonException) { }
                taxProfiles[r.StaffId] = new StaffTaxProfile(string.IsNullOrWhiteSpace(r.MaritalStatus) ? "Single" : r.MaritalStatus!, r.SpouseWorking, r.ChildrenUnder18, r.ChildrenHigherEd,
                    r.ChildrenDisabled, r.IsDisabledSelf, r.IsDisabledSpouse, r.ZakatMonthly, extra);
                if (r.IsTaxNonResident) nonResidentIds.Add(r.StaffId);
            }
        }

        var ytdByStaff = new Dictionary<long, YtdRow>();
        bool hasPriorRuns = false;
        int priorMonthsCount = 0;
        if (request.PayMonth > 1 && HasTable("payroll_runs") && HasTable("payroll_items"))
        {
            string st = HasColumn("payroll_runs", "run_status") ? "COALESCE(run_status, status, '')" : "COALESCE(status, '')";
            var prior = db.Query<YtdRow>($@"SELECT i.staff_id, COALESCE(SUM(i.gross_pay), 0) AS ytd_gross, COALESCE(SUM(i.epf_emp), 0) AS ytd_epf, COALESCE(SUM(i.pcb), 0) AS ytd_pcb,
                    0::numeric AS ytd_zakat, 0::numeric AS ytd_bik, COUNT(*)::int AS months_processed
                FROM (SELECT DISTINCT ON (pay_month) run_id FROM payroll_runs
                      WHERE LOWER(TRIM(company)) = LOWER(TRIM(@Company)) AND pay_year = @PayYear AND pay_month < @PayMonth AND {st} NOT IN ('Voided', 'Void')
                      ORDER BY pay_month, CASE WHEN {st} IN ('Finalized', 'Approved') THEN 0 ELSE 1 END, run_id DESC) r
                JOIN payroll_items i ON i.run_id = r.run_id
                GROUP BY i.staff_id", new { request.Company, request.PayYear, request.PayMonth }).ToList();
            hasPriorRuns = prior.Count > 0;
            foreach (var y in prior) ytdByStaff[y.StaffId] = y;
            priorMonthsCount = db.ExecuteScalar<int>($@"SELECT COUNT(DISTINCT pay_month)::int FROM payroll_runs
                WHERE LOWER(TRIM(company)) = LOWER(TRIM(@Company)) AND pay_year = @PayYear AND pay_month < @PayMonth AND {st} NOT IN ('Voided', 'Void')",
                new { request.Company, request.PayYear, request.PayMonth });
        }
        bool hasOpeningTable = HasTable("staff_ytd_opening");
        bool hasOpeningRows = false;
        if (hasOpeningTable)
        {
            foreach (var o in db.Query<YtdRow>(@"SELECT staff_id, ytd_gross, ytd_epf, ytd_pcb, ytd_zakat, ytd_bik, months_processed FROM staff_ytd_opening
                WHERE LOWER(TRIM(company)) = LOWER(TRIM(@Company)) AND tax_year = @PayYear", new { request.Company, request.PayYear }))
            {
                hasOpeningRows = true;
                if (ytdByStaff.TryGetValue(o.StaffId, out var y))
                { y.YtdGross += o.YtdGross; y.YtdEpf += o.YtdEpf; y.YtdPcb += o.YtdPcb; y.YtdZakat += o.YtdZakat; y.YtdBik += o.YtdBik; y.MonthsProcessed += o.MonthsProcessed; }
                else ytdByStaff[o.StaffId] = o;
            }
        }
        bool useCumulativePcb = request.PayMonth <= 1 || priorMonthsCount >= request.PayMonth - 1 || hasOpeningRows;
        if (!useCumulativePcb)
            warnings.Add($"Incomplete YTD history ({priorMonthsCount}/{request.PayMonth - 1} prior months, no opening balances); using annualized PCB fallback.");

        var otCode = rules.ContainsKey("OT_15") || !rules.ContainsKey("OT_1_5") ? "OT_15" : "OT_1_5";
        var items = new List<ItemOut>();
        foreach (var s in staff.OrderBy(x => x.StaffId))
        {
            var name = string.IsNullOrWhiteSpace(s.StaffName) ? $"#{s.StaffId}" : s.StaffName!;
            var sal = PickSalary(s.StaffId, s.EmploymentId);
            if (sal == null) { warnings.Add($"{name}: no salary record; skipped."); continue; }
            attendance.TryGetValue(s.StaffId, out var att);
            int days = att?.DaysWorked ?? 0; decimal ot = att?.OtHours ?? 0m;
            bool monthly = !string.Equals(sal.SalaryBasis, "Daily", StringComparison.OrdinalIgnoreCase);
            var rate = sal.SalaryRate;

            var itemNotes = new List<string>();
            if (s.SkipAttendanceSync)
            {
                days = 0; ot = 0m;
                itemNotes.Add("Attendance/OT/UL skipped (skip_attendance_sync).");
            }
            bool isDual = dualCompanyMap.TryGetValue(s.StaffId, out var multiCos);
            if (isDual && s.IsNomineeSpell)
            {
                itemNotes.Add($"Dual-company (nominee/redirected payee: {(string.IsNullOrWhiteSpace(s.PayeeNameOverride) ? "n/a" : s.PayeeNameOverride)}).");
            }
            else if (isDual)
            {
                var dupNote = $"Note: Concurrent active employment in multiple companies ({multiCos}).";
                itemNotes.Add(dupNote);
                warnings.Add($"{name}: {dupNote}");
            }
            DateTime activeStart = s.EffectiveFrom > periodStart ? s.EffectiveFrom : periodStart;
            if (s.JoinDate.HasValue && s.JoinDate.Value > activeStart) activeStart = s.JoinDate.Value;
            DateTime activeEnd = s.EffectiveTo.HasValue && s.EffectiveTo.Value < periodEnd ? s.EffectiveTo.Value : periodEnd;
            if (s.ResignDate.HasValue && s.ResignDate.Value < activeEnd) activeEnd = s.ResignDate.Value;
            var staffLeaves = leaves[s.StaffId];
            decimal ul = s.SkipAttendanceSync ? 0m : SumLeaveOverlap(staffLeaves, activeStart, activeEnd);
            decimal periodUl = s.SkipAttendanceSync ? 0m : SumLeaveOverlap(staffLeaves, periodStart, periodEnd);
            if (periodUl > ul)
            {
                var ulNote = $"Ignored {periodUl - ul:0.##} unpaid leave day(s) outside active period ({activeStart:yyyy-MM-dd} to {activeEnd:yyyy-MM-dd})";
                itemNotes.Add(ulNote);
                warnings.Add($"{name}: {ulNote}.");
            }
            int totalCalDays = (periodEnd - periodStart).Days + 1;
            int activeCalDays = activeEnd >= activeStart ? (activeEnd - activeStart).Days + 1 : 0;
            bool proRated = monthly && activeCalDays < totalCalDays;
            decimal basicAmt = monthly
                ? (proRated ? Math.Round(rate * activeCalDays / totalCalDays, 2, MidpointRounding.AwayFromZero) : rate)
                : Math.Round(rate * days, 2, MidpointRounding.AwayFromZero);
            if (proRated)
            {
                var note = $"Pro-rated {activeCalDays}/{totalCalDays} days ({activeStart:yyyy-MM-dd} to {activeEnd:yyyy-MM-dd})";
                itemNotes.Add(note);
                warnings.Add($"{name}: {note}.");
            }

            var lines = new List<LineOut>
            {
                monthly ? new("BASIC", proRated ? $"Basic salary ({activeCalDays}/{totalCalDays} days)" : "Basic salary", proRated ? Math.Round((decimal)activeCalDays / totalCalDays, 4) : 1m, rate, basicAmt)
                        : new("BASIC", "Basic salary (daily)", days, rate, basicAmt)
            };
            if (ot > 0)
            {
                var hourly = monthly ? rate / (request.WorkingDaysPerMonth * request.HoursPerDay) : rate / request.HoursPerDay;
                lines.Add(new(otCode, "Overtime 1.5x", ot, Math.Round(hourly * request.OtMultiplier, 4), Math.Round(hourly * ot * request.OtMultiplier, 2, MidpointRounding.AwayFromZero)));
            }
            if (monthly && ul > 0)
            {
                var daily = rate / request.WorkingDaysPerMonth;
                var ulRaw = Math.Round(daily * ul, 2, MidpointRounding.AwayFromZero);
                var ulAmt = Math.Min(ulRaw, basicAmt);
                if (ulAmt < ulRaw)
                {
                    var capNote = $"Unpaid leave deduction capped at basic ({ulRaw:0.00} -> {ulAmt:0.00})";
                    itemNotes.Add(capNote);
                    warnings.Add($"{name}: {capNote}.");
                }
                lines.Add(new("UL", "Unpaid leave", ul, Math.Round(daily, 4), ulAmt));
            }

            foreach (var adj in adjustments.Where(a => a.StaffId == s.StaffId && (!a.EmploymentId.HasValue || a.EmploymentId.Value == s.EmploymentId)))
                lines.Add(new(adj.PayCode, string.IsNullOrWhiteSpace(adj.Description) ? adj.PayCode : adj.Description!, adj.Units, adj.Rate, adj.Amount, $"ADJ:{adj.AdjustmentId}", adj.SourceFileId));
            foreach (var c in claimLinks.Where(c => c.StaffId == s.StaffId && !importedClaimIds.Contains(c.ClaimId)))
            {
                lines.Add(new(c.PayrollPayCode, string.IsNullOrWhiteSpace(c.Description) ? $"Claim #{c.ClaimId}" : c.Description!, 1m, c.Amount, c.Amount, $"CLAIM:{c.ClaimId}", c.ReceiptFileId));
                consumedClaimIds.Add(c.ClaimId);
                if (c.ClaimDate.HasValue && c.ClaimDate.Value.Date < periodStart)
                {
                    var cfNote = $"Carried forward Claim #{c.ClaimId} from {c.ClaimDate.Value:yyyy-MM-dd} (RM {c.Amount:N2})";
                    itemNotes.Add(cfNote);
                }
            }

            bool foreign = !string.IsNullOrWhiteSpace(s.Nationality) && !string.Equals(s.Nationality!.Trim(), "Malaysian", StringComparison.OrdinalIgnoreCase);
            int? age = foreign ? null : TryDeriveAgeFromNric(s.Nric, periodEnd);
            if (!foreign && age == null) warnings.Add($"{name}: age not derivable from NRIC; assumed under 60.");
            taxProfiles.TryGetValue(s.StaffId, out var taxProfile);
            PcbYtdContext? ytdCtx = null;
            if (useCumulativePcb)
            {
                ytdByStaff.TryGetValue(s.StaffId, out var y);
                ytdCtx = new PcbYtdContext(request.PayMonth, y?.YtdGross ?? 0m, y?.YtdEpf ?? 0m, y?.YtdPcb ?? 0m, y?.YtdZakat ?? 0m, y?.YtdBik ?? 0m, y?.MonthsProcessed ?? 0);
            }
            var emp = new PayrollEmployeeInput(s.StaffId, name, foreign, age ?? 30, EpfEmployeeRateOverride: s.EpfEeRateOverride, TaxProfile: taxProfile, YtdContext: ytdCtx, IsTaxNonResident: nonResidentIds.Contains(s.StaffId));
            var group = PayrollStatutoryEngine.ResolveResidencyGroup(foreign, emp.AgeYears);
            var calc = PayrollStatutoryEngine.Calculate(emp, lines.Select(l => new PayrollLineInput(l.PayCode, l.Amount, l.Description)).ToList(), rules,
                BuildEpf(configs, group), BuildSocso(configs, group), BuildEis(configs, group), BuildPcb(configs, group),
                companyHrdfExempt ? new HrdfRuleConfig(0m, Exempt: true) : BuildHrdf(configs, group));
            foreach (var w in calc.Warnings) { warnings.Add($"{name}: {w}"); itemNotes.Add(w); }
            string notesJson;
            if (calc.PcbBreakdown is { } pb)
                notesJson = JsonSerializer.Serialize(new Dictionary<string, object?>
                {
                    ["notes"] = itemNotes,
                    ["pcb_breakdown"] = new Dictionary<string, object?>
                    {
                        ["ytd_taxable"] = pb.YtdTaxable, ["projected_annual"] = pb.ProjectedAnnual, ["epf_relief_used"] = pb.EpfReliefUsed, ["zakat_rebate"] = pb.ZakatRebate,
                        ["ytd_pcb_paid"] = pb.YtdPcbPaid, ["total_reliefs"] = pb.TotalReliefs, ["chargeable_income"] = pb.ChargeableIncome, ["remaining_months"] = pb.RemainingMonths
                    }
                });
            else notesJson = JsonSerializer.Serialize(itemNotes);
            items.Add(new ItemOut(s, sal, days, ot, ul, calc, lines, notesJson));
        }

        decimal Sum(Func<PayrollCalculationResult, decimal> f) => items.Sum(i => f(i.Calc));
        decimal gross = Sum(c => c.GrossEarnings), ded = Sum(c => c.TotalDeductions), net = Sum(c => c.NetPay);
        decimal epfEe = Sum(c => c.EpfEmployee), epfEr = Sum(c => c.EpfEmployer), socEe = Sum(c => c.SocsoEmployee), socEr = Sum(c => c.SocsoEmployer);
        decimal eisEe = Sum(c => c.EisEmployee), eisEr = Sum(c => c.EisEmployer), pcb = Sum(c => c.PcbMonthly);
        decimal hrdf = Sum(c => c.HrdfEmployer);
        bool hasRunHrdf = HasColumn("payroll_runs", "total_hrdf");
        bool hasItemHrdf = HasColumn("payroll_items", "hrdf_empr");
        long runId = 0;

        // Constraint upgrade runs in its own transaction so a permission error cannot abort (25P02) the main save.
        try { db.ExecuteInTransaction((c2, t2) => PayrollRunLifecycleService.EnsurePendingReviewConstraint(c2, t2)); } catch { }

        // ---- Persist (single transaction) ----
        db.ExecuteInTransaction((conn, trx) =>
        {
            var key = new { request.Company, request.PayYear, request.PayMonth, request.RunType };
            const string where = "company = @Company AND pay_year = @PayYear AND pay_month = @PayMonth AND run_type = @RunType";

            bool ColExists(string col) => conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM information_schema.columns WHERE table_schema = current_schema() AND table_name = 'payroll_runs' AND column_name = @Col", new { Col = col }, trx) > 0;
            bool hasLifecycleCols = ColExists("run_status") && ColExists("is_locked") && ColExists("replaces_run_id");
            bool hasAuditTable = conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM information_schema.tables WHERE table_schema = current_schema() AND table_name = 'payroll_run_audit_log'", transaction: trx) > 0;
            bool hasLegacyUniqueIdx = conn.ExecuteScalar<long>("SELECT COUNT(*) FROM pg_indexes WHERE schemaname = current_schema() AND tablename = 'payroll_runs' AND indexname = 'uq_payroll_runs_period'", transaction: trx) > 0;

            // Immutability guardrail: never generate over a Finalized period.
            if (hasLifecycleCols)
            {
                var finalizedId = conn.Query<long?>(@"SELECT run_id FROM payroll_runs WHERE company = @Company AND pay_year = @PayYear AND pay_month = @PayMonth
                    AND (run_status = 'Finalized' OR status = 'Finalized') ORDER BY run_id DESC LIMIT 1", key, trx).FirstOrDefault();
                if (finalizedId.HasValue)
                    throw new InvalidOperationException($"A Finalized payroll run (#{finalizedId.Value}) already exists for {request.Company} {request.PayYear:0000}-{request.PayMonth:00}. Void the finalized run before generating a new run.");
            }
            else if (conn.ExecuteScalar<long>($"SELECT COUNT(*) FROM payroll_runs WHERE {where} AND COALESCE(is_shadow_run, FALSE) = FALSE", key, trx) > 0)
                throw new InvalidOperationException($"A live {request.RunType} payroll run already exists for {request.Company} {request.PayYear}-{request.PayMonth:00}; new run not saved.");

            long? replacesRunId = hasLifecycleCols
                ? conn.Query<long?>($"SELECT run_id FROM payroll_runs WHERE {where} ORDER BY run_id DESC LIMIT 1", key, trx).FirstOrDefault()
                : null;

            // Only when the legacy unique index is still present (unmigrated DB) do we replace prior mutable, unlocked, un-audited shadow/draft rows.
            if (!hasLifecycleCols || hasLegacyUniqueIdx)
            {
                var mutable = $"{where} AND is_shadow_run = TRUE AND COALESCE(status, 'Draft') NOT IN ('Finalized', 'Void', 'Verified')"
                    + (hasLifecycleCols ? " AND run_status IN ('Pending Review', 'Shadow', 'Draft') AND COALESCE(is_locked, FALSE) = FALSE" : "")
                    + (hasAuditTable ? " AND NOT EXISTS (SELECT 1 FROM payroll_run_audit_log a WHERE a.run_id = payroll_runs.run_id)" : "");
                var shadowIds = $"SELECT run_id FROM payroll_runs WHERE {mutable}";
                conn.Execute($"DELETE FROM payroll_item_lines WHERE item_id IN (SELECT item_id FROM payroll_items WHERE run_id IN ({shadowIds}))", key, trx);
                conn.Execute($"DELETE FROM payroll_items WHERE run_id IN ({shadowIds})", key, trx);
                conn.Execute($"DELETE FROM payroll_runs WHERE {mutable}", key, trx);
            }

            string runStatus = PayrollRunStatuses.PendingReview;
            runId = conn.ExecuteScalar<long>($@"INSERT INTO payroll_runs
                (company, pay_year, pay_month, run_type, period_start, period_end, status, is_shadow_run, {(hasLifecycleCols ? "run_status, is_locked, replaces_run_id, " : "")}headcount, total_gross, total_deductions, total_net,
                 total_epf_emp, total_epf_empr, total_socso_emp, total_socso_empr, total_eis_emp, total_eis_empr, {(hasRunHrdf ? "total_hrdf, " : "")}total_pcb, remarks, created_by, updated_at)
                VALUES (@Company, @PayYear, @PayMonth, @RunType, @PeriodStart, @PeriodEnd, 'Draft', @IsShadow, {(hasLifecycleCols ? "@RunStatus, FALSE, @ReplacesRunId, " : "")}@Headcount, @Gross, @Ded, @Net,
                 @EpfEe, @EpfEr, @SocEe, @SocEr, @EisEe, @EisEr, {(hasRunHrdf ? "@Hrdf, " : "")}@Pcb, @Remarks, @CreatedBy, CURRENT_TIMESTAMP) RETURNING run_id",
                new { request.Company, request.PayYear, request.PayMonth, request.RunType, PeriodStart = periodStart, PeriodEnd = periodEnd, Headcount = items.Count,
                      Gross = gross, Ded = ded, Net = net, EpfEe = epfEe, EpfEr = epfEr, SocEe = socEe, SocEr = socEr, EisEe = eisEe, EisEr = eisEr, Hrdf = hrdf, Pcb = pcb, request.CreatedBy,
                      IsShadow = request.IsShadowRun, RunStatus = runStatus, ReplacesRunId = replacesRunId,
                      Remarks = "Calculated (Pending Review)" }, trx);

            if (hasAuditTable)
            {
                var snapshot = JsonSerializer.Serialize(new Dictionary<string, object?>
                {
                    ["run_status"] = runStatus, ["run_type"] = request.RunType, ["company"] = request.Company, ["pay_year"] = request.PayYear, ["pay_month"] = request.PayMonth,
                    ["headcount"] = items.Count, ["total_gross"] = gross, ["total_deductions"] = ded, ["total_net"] = net,
                    ["total_epf_emp"] = epfEe, ["total_epf_empr"] = epfEr, ["total_socso_emp"] = socEe, ["total_socso_empr"] = socEr,
                    ["total_eis_emp"] = eisEe, ["total_eis_empr"] = eisEr, ["total_hrdf"] = hrdf, ["total_pcb"] = pcb
                });
                conn.Execute(@"INSERT INTO payroll_run_audit_log (run_id, action, actor, reason, snapshot_totals) VALUES (@RunId, 'CREATE', @Actor, @Reason, @Snapshot::jsonb)",
                    new { RunId = runId, Actor = string.IsNullOrWhiteSpace(request.CreatedBy) ? "SYSTEM" : request.CreatedBy,
                          Reason = "Payroll run calculated (Pending Review)", Snapshot = snapshot }, trx);
            }

            var payeeInsCols = (hasItemPayeeStaffIdCol ? "payee_staff_id, " : "") + (hasItemPayeeNameCol ? "payee_name_override, " : "") + (hasItemPayeeNricCol ? "payee_nric_override, " : "");
            var payeeInsVals = (hasItemPayeeStaffIdCol ? "@PayeeStaffId, " : "") + (hasItemPayeeNameCol ? "@PayeeName, " : "") + (hasItemPayeeNricCol ? "@PayeeNric, " : "");
            foreach (var it in items)
            {
                var c = it.Calc;
                var itemId = conn.ExecuteScalar<long>($@"INSERT INTO payroll_items
                    (run_id, staff_id, employment_id, salary_basis, salary_rate, days_worked, ot_hours, unpaid_leave_days, gross_pay, total_deductions, net_pay,
                     epf_emp, epf_empr, socso_emp, socso_empr, eis_emp, eis_empr, {(hasItemHrdf ? "hrdf_empr, " : "")}pcb, bank_name, bank_account, {payeeInsCols}source_file_id, review_status, review_reason, calc_notes, updated_at)
                    VALUES (@RunId, @StaffId, @EmploymentId, @Basis, @Rate, @Days, @Ot, @Ul, @Gross, @Ded, @Net,
                     @EpfEe, @EpfEr, @SocEe, @SocEr, @EisEe, @EisEr, {(hasItemHrdf ? "@Hrdf, " : "")}@Pcb, @BankName, @BankAccount, {payeeInsVals}NULL, 'Pending', 'No Source', @Notes::jsonb, CURRENT_TIMESTAMP) RETURNING item_id",
                    new { RunId = runId, it.Staff.StaffId, it.Staff.EmploymentId, Basis = it.Salary.SalaryBasis ?? "", Rate = it.Salary.SalaryRate, Days = it.DaysWorked, Ot = it.OtHours, Ul = it.UnpaidDays,
                          Gross = c.GrossEarnings, Ded = c.TotalDeductions, Net = c.NetPay, EpfEe = c.EpfEmployee, EpfEr = c.EpfEmployer, SocEe = c.SocsoEmployee, SocEr = c.SocsoEmployer,
                          EisEe = c.EisEmployee, EisEr = c.EisEmployer, Hrdf = c.HrdfEmployer, Pcb = c.PcbMonthly, BankName = it.Staff.EffectiveBankName ?? it.Staff.BankName ?? "", BankAccount = it.Staff.EffectiveBankAccount ?? it.Staff.BankAccount ?? "",
                          PayeeStaffId = it.Staff.PayeeStaffId, PayeeName = it.Staff.PayeeNameOverride, PayeeNric = it.Staff.PayeeNricOverride, Notes = string.IsNullOrWhiteSpace(it.Notes) ? "[]" : it.Notes }, trx);

                conn.Execute(@"INSERT INTO payroll_item_lines (item_id, pay_code, description, units, rate, amount, source_ref, source_file_id, created_at)
                    VALUES (@ItemId, @PayCode, @Description, @Units, @Rate, @Amount, @SourceRef, @SourceFileId, CURRENT_TIMESTAMP)",
                    it.Lines.Select(l => new { ItemId = itemId, l.PayCode, l.Description, l.Units, l.Rate, l.Amount, l.SourceRef, l.SourceFileId }).ToList(), trx);
            }

            // Staff Claims: release those held by superseded non-finalized runs of this period, then mark the ones consumed now.
            bool hasClaims = conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM information_schema.columns WHERE table_schema = current_schema()
                AND table_name = 'claims_master' AND column_name = 'settled_payroll_run_id'", transaction: trx) > 0;
            if (hasClaims)
            {
                const string stripTag = @"\s*\[(Settled in )?Payroll Run #[0-9]+[^\]]*\]";
                string runStatusExpr = hasLifecycleCols ? "COALESCE(run_status, status, '')" : "COALESCE(status, '')";
                conn.Execute($@"UPDATE claims_master
                    SET settled_payroll_run_id = NULL,
                        status = CASE WHEN COALESCE(is_approved, FALSE) = TRUE THEN 'Unpaid' ELSE 'Pending_Approval' END,
                        remarks = BTRIM(REGEXP_REPLACE(COALESCE(remarks, ''), '{stripTag}', '', 'g')),
                        updated_at = CURRENT_TIMESTAMP
                    WHERE payroll_run_id IS NULL
                      AND status NOT IN ('Paid', 'Rejected')
                      AND settled_payroll_run_id IN (
                          SELECT run_id FROM payroll_runs
                          WHERE {where} AND run_id <> @RunId AND {runStatusExpr} <> 'Finalized')",
                    new { request.Company, request.PayYear, request.PayMonth, request.RunType, RunId = runId }, trx);
                if (consumedClaimIds.Count > 0)
                {
                    conn.Execute($@"UPDATE claims_master
                        SET settled_payroll_run_id = @RunId,
                            status = 'In_Payroll',
                            remarks = BTRIM(REGEXP_REPLACE(COALESCE(remarks, ''), '{stripTag}', '', 'g') || ' ' || @Tag),
                            updated_at = CURRENT_TIMESTAMP
                        WHERE claim_id = ANY(@ClaimIds)
                          AND payroll_run_id IS NULL
                          AND status NOT IN ('Paid', 'Rejected')",
                        new { RunId = runId, Tag = $"[Payroll Run #{runId} ({request.PayYear:0000}-{request.PayMonth:00})]", ClaimIds = consumedClaimIds.ToArray() }, trx);
                }
            }
        });

        return new PayrollShadowRunSummary(runId, request.Company, request.PayYear, request.PayMonth, items.Count, gross, ded, net,
            epfEe, epfEr, socEe, socEr, eisEe, eisEr, pcb, warnings, hrdf, PayrollRunStatuses.PendingReview);
    }

    /// <summary>Derives age from a Malaysian NRIC (YYMMDD prefix); returns null when not parseable.</summary>
    public static int? TryDeriveAgeFromNric(string? nric, DateTime asOfDate)
    {
        var digits = new string((nric ?? string.Empty).Where(char.IsDigit).ToArray());
        if (digits.Length is < 6 or > 12) return null;
        // staff_master.nric is stored as a numeric integer, so leading zeros (e.g. 2000-2003 births) are stripped.
        if (digits.Length < 12) digits = digits.PadLeft(12, '0');
        if (!int.TryParse(digits.AsSpan(0, 2), out var yy) || !int.TryParse(digits.AsSpan(2, 2), out var mm) || !int.TryParse(digits.AsSpan(4, 2), out var dd)) return null;
        var year = yy + (yy > asOfDate.Year % 100 ? 1900 : 2000);
        if (mm is < 1 or > 12 || dd < 1 || dd > DateTime.DaysInMonth(year, mm)) return null;
        var dob = new DateTime(year, mm, dd);
        var age = asOfDate.Year - dob.Year - (asOfDate.Date < dob.AddYears(asOfDate.Year - dob.Year) ? 1 : 0);
        return age is >= 0 and <= 120 ? age : null;
    }

    private bool HasTable(string tableName) =>
        db.Query<int>(@"SELECT COUNT(*)::int FROM information_schema.tables WHERE table_schema = current_schema() AND table_name = @Table",
            new { Table = tableName }).FirstOrDefault() > 0;

    private bool HasColumn(string tableName, string columnName) =>
        db.Query<int>(@"SELECT COUNT(*)::int FROM information_schema.columns
            WHERE table_schema = current_schema() AND table_name = @Table AND column_name = @Col",
            new { Table = tableName, Col = columnName }).FirstOrDefault() > 0;

    // ---- Config parsing (null => engine default) ----
    private static string ToDbResidencyKey(string scheme, PayrollResidencyGroup group) =>
        string.Equals(scheme, "PCB", StringComparison.OrdinalIgnoreCase)
            ? "RESIDENT"
            : group switch
            {
                PayrollResidencyGroup.LocalUnder60 => "LOCAL_UNDER_60",
                PayrollResidencyGroup.Local60Plus => "LOCAL_60_PLUS",
                PayrollResidencyGroup.Foreign => "FOREIGN",
                _ => group.ToString()
            };

    private static JsonElement? FindParams(List<ConfigRow> configs, string scheme, PayrollResidencyGroup group)
    {
        var key = ToDbResidencyKey(scheme, group);
        var row = configs.FirstOrDefault(c => string.Equals(c.Scheme, scheme, StringComparison.OrdinalIgnoreCase) && string.Equals(c.ResidencyGroup, key, StringComparison.OrdinalIgnoreCase))
            ?? configs.FirstOrDefault(c => string.Equals(c.Scheme, scheme, StringComparison.OrdinalIgnoreCase) && string.Equals(c.ResidencyGroup, group.ToString(), StringComparison.OrdinalIgnoreCase));
        if (row == null || string.IsNullOrWhiteSpace(row.Params)) return null;
        try { return JsonDocument.Parse(row.Params).RootElement.Clone(); } catch (JsonException) { return null; }
    }

    private static decimal Dec(JsonElement e, string key, decimal fallback) =>
        e.TryGetProperty(key, out var v) && v.ValueKind == JsonValueKind.Number && v.TryGetDecimal(out var d) ? d
        : e.TryGetProperty(key, out v) && v.ValueKind == JsonValueKind.String && decimal.TryParse(v.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out d) ? d : fallback;

    private static bool Bool(JsonElement e, string key, bool fallback) =>
        e.TryGetProperty(key, out var v) && v.ValueKind is JsonValueKind.True or JsonValueKind.False ? v.GetBoolean() : fallback;

    private static EpfRuleConfig? BuildEpf(List<ConfigRow> cfg, PayrollResidencyGroup g)
    {
        if (FindParams(cfg, "EPF", g) is not { } e) return null;
        var d = PayrollStatutoryEngine.GetDefaultEpfConfig(g);
        return new(Dec(e, "ee_rate", d.EeRate), Dec(e, "er_rate_low", d.ErRateLow), Dec(e, "er_rate_high", d.ErRateHigh), Dec(e, "high_threshold", d.HighThreshold),
            Dec(e, "min_wage", d.MinWage), Dec(e, "bracket_step_low", d.BracketStepLow), Dec(e, "bracket_step_high", d.BracketStepHigh));
    }

    private static SocsoRuleConfig? BuildSocso(List<ConfigRow> cfg, PayrollResidencyGroup g)
    {
        if (FindParams(cfg, "SOCSO", g) is not { } e) return null;
        var d = PayrollStatutoryEngine.GetDefaultSocsoConfig(g);
        return new((int)Dec(e, "category", d.Category), Dec(e, "ee_rate", d.EeRate), Dec(e, "er_rate", d.ErRate), Dec(e, "wage_ceiling", d.WageCeiling),
            Dec(e, "max_assumed_wage", d.MaxAssumedWage), Bool(e, "er_half_down_5sen", d.ErHalfDown5Sen));
    }

    private static EisRuleConfig? BuildEis(List<ConfigRow> cfg, PayrollResidencyGroup g)
    {
        if (FindParams(cfg, "EIS", g) is not { } e) return null;
        var d = PayrollStatutoryEngine.GetDefaultEisConfig(g);
        return new(Dec(e, "ee_rate", d.EeRate), Dec(e, "er_rate", d.ErRate), Dec(e, "wage_ceiling", d.WageCeiling), Dec(e, "max_assumed_wage", d.MaxAssumedWage),
            Dec(e, "max_contribution", d.MaxContribution), Bool(e, "exempt", d.Exempt));
    }

    private static HrdfRuleConfig? BuildHrdf(List<ConfigRow> cfg, PayrollResidencyGroup g)
    {
        if (FindParams(cfg, "HRDF", g) is not { } e) return null;
        var d = PayrollStatutoryEngine.GetDefaultHrdfConfig(g);
        return new(Dec(e, "er_rate", d.ErRate), Bool(e, "exempt", d.Exempt));
    }

    private static PcbRuleConfig? BuildPcb(List<ConfigRow> cfg, PayrollResidencyGroup g)
    {
        if (FindParams(cfg, "PCB", g) is not { } e) return null;
        var d = PayrollStatutoryEngine.GetDefaultPcbConfig();
        var bands = new List<PcbBracket>();
        if (e.TryGetProperty("bands", out var arr) && arr.ValueKind == JsonValueKind.Array)
            foreach (var b in arr.EnumerateArray())
                if (b.ValueKind == JsonValueKind.Array && b.GetArrayLength() >= 2 && b[0].TryGetDecimal(out var up) && b[1].TryGetDecimal(out var rt))
                    bands.Add(new PcbBracket(up, rt));
        decimal flatRate = 0.30m;
        var nrRow = cfg.FirstOrDefault(c => string.Equals(c.Scheme, "PCB", StringComparison.OrdinalIgnoreCase) && string.Equals(c.ResidencyGroup, "NON_RESIDENT", StringComparison.OrdinalIgnoreCase));
        if (nrRow != null && !string.IsNullOrWhiteSpace(nrRow.Params))
        {
            try { flatRate = Dec(JsonDocument.Parse(nrRow.Params).RootElement, "flat_rate", 0.30m); } catch (JsonException) { }
        }
        return new(Dec(e, "personal_relief", d.PersonalRelief), Dec(e, "epf_relief_cap", d.EpfReliefCap), Dec(e, "spouse_relief", d.SpouseRelief), Dec(e, "child_relief", d.ChildRelief),
            Dec(e, "rebate_threshold", d.RebateThreshold), Dec(e, "rebate_amount", d.RebateAmount), bands.Count > 0 ? bands : d.Brackets, flatRate);
    }
}
