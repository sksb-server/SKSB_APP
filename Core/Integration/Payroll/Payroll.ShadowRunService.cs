namespace SKSB_App.Core.Integration.Payroll;

using Dapper;
using SKSB_App.Core.Integration.Database;
using System.Globalization;
using System.Text.Json;

public sealed record PayrollShadowRunRequest(string Company, int PayYear, int PayMonth, string RunType = "MONTHLY", string CreatedBy = "SYSTEM",
    decimal WorkingDaysPerMonth = 26m, decimal HoursPerDay = 8m, decimal OtMultiplier = 1.5m);

public sealed record PayrollShadowRunSummary(long RunId, string Company, int PayYear, int PayMonth, int Headcount,
    decimal TotalGross, decimal TotalDeductions, decimal TotalNet,
    decimal TotalEpfEmp, decimal TotalEpfEmpr, decimal TotalSocsoEmp, decimal TotalSocsoEmpr,
    decimal TotalEisEmp, decimal TotalEisEmpr, decimal TotalPcb, IReadOnlyList<string> Warnings);

/// <summary>Phase 3: generates non-authoritative shadow payroll runs from live attendance/leave/salary data.</summary>
public sealed class PayrollShadowRunService(PostgreSqlService db)
{
    private sealed class PayCodeRow { public string PayCode { get; set; } = ""; public string? Category { get; set; } public bool IsEpfApplicable { get; set; } public bool IsSocsoApplicable { get; set; } public bool IsEisApplicable { get; set; } public bool IsPcbApplicable { get; set; } }
    private sealed class ConfigRow { public string Scheme { get; set; } = ""; public string? ResidencyGroup { get; set; } public string? Params { get; set; } }
    private sealed class StaffRow { public long StaffId { get; set; } public string? StaffName { get; set; } public string? Nric { get; set; } public string? Nationality { get; set; } public string? BankName { get; set; } public string? BankAccount { get; set; } public long EmploymentId { get; set; } public DateTime EffectiveFrom { get; set; } public DateTime? EffectiveTo { get; set; } public DateTime? JoinDate { get; set; } public DateTime? ResignDate { get; set; } }
    private sealed class SalaryRow { public long StaffId { get; set; } public string? SalaryBasis { get; set; } public decimal SalaryRate { get; set; } }
    private sealed class AttRow { public long StaffId { get; set; } public int DaysWorked { get; set; } public decimal OtHours { get; set; } }
    private sealed class LeaveRow { public long StaffId { get; set; } public decimal UnpaidLeaveDays { get; set; } }

    private sealed record LineOut(string PayCode, string Description, decimal Units, decimal Rate, decimal Amount);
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
        var payCodes = db.Query<PayCodeRow>("SELECT pay_code, category, is_epf_applicable, is_socso_applicable, is_eis_applicable, is_pcb_applicable FROM public.payroll_pay_codes WHERE is_active = TRUE")
            .ToDictionary(r => r.PayCode, r => new PayCodeRule(r.PayCode,
                Enum.TryParse<PayrollPayCategory>(r.Category, true, out var cat) ? cat : PayrollPayCategory.Earning,
                r.IsEpfApplicable, r.IsSocsoApplicable, r.IsEisApplicable, r.IsPcbApplicable), StringComparer.OrdinalIgnoreCase);
        IReadOnlyDictionary<string, PayCodeRule> rules = payCodes.Count > 0 ? payCodes : PayrollStatutoryEngine.DefaultPayCodeRules;
        if (payCodes.Count == 0) warnings.Add("No active payroll_pay_codes found; using engine defaults.");

        var configs = db.Query<ConfigRow>(@"SELECT scheme, residency_group, params::text AS params FROM public.payroll_statutory_configs
            WHERE effective_from <= @PeriodEnd AND (effective_to IS NULL OR effective_to >= @PeriodEnd) ORDER BY effective_from DESC", p).ToList();

        // ---- Staff, salary, attendance, leave ----
        var staff = db.Query<StaffRow>(@"SELECT DISTINCT ON (m.staff_id) m.staff_id, m.staff_name, m.nric, m.nationality, m.bank_name, m.bank_account, h.employment_id,
                h.effective_from, h.effective_to, m.join_date, m.resign_date
            FROM public.staff_employment_history h JOIN public.staff_master m ON m.staff_id = h.staff_id
            WHERE h.company = @Company AND h.effective_from <= @PeriodEnd AND (h.effective_to IS NULL OR h.effective_to >= @PeriodStart)
              AND (m.join_date IS NULL OR m.join_date <= @PeriodEnd) AND (m.resign_date IS NULL OR m.resign_date >= @PeriodStart)
            ORDER BY m.staff_id, h.employment_id DESC", p).ToList();
        var salaries = db.Query<SalaryRow>(@"SELECT DISTINCT ON (staff_id) staff_id, salary_basis, salary_rate FROM public.staff_salaries
            WHERE effective_date <= @PeriodEnd ORDER BY staff_id, effective_date DESC, salary_id DESC", p).ToDictionary(r => r.StaffId);
        var attendance = db.Query<AttRow>(@"SELECT staff_id, (COUNT(*) FILTER (WHERE COALESCE(regular_shift, 0) > 0 OR clock_in_time IS NOT NULL))::int AS days_worked,
                COALESCE(SUM(COALESCE(ot_hours, 0) + COALESCE(additional_ot_hours, 0)), 0) AS ot_hours
            FROM public.daily_attendances WHERE schedule_date BETWEEN @PeriodStart AND @PeriodEnd GROUP BY staff_id", p).ToDictionary(r => r.StaffId);
        var leaves = db.Query<LeaveRow>(@"SELECT staff_id, COALESCE(SUM(leave_day), 0) AS unpaid_leave_days FROM public.staff_leaves
            WHERE leave_type = 'Unpaid_Leave' AND leave_date BETWEEN @PeriodStart AND @PeriodEnd AND COALESCE(LOWER(status), '') NOT IN ('rejected', 'cancelled')
            GROUP BY staff_id", p).ToDictionary(r => r.StaffId);

        var otCode = rules.ContainsKey("OT_15") || !rules.ContainsKey("OT_1_5") ? "OT_15" : "OT_1_5";
        var items = new List<ItemOut>();
        foreach (var s in staff.OrderBy(x => x.StaffId))
        {
            var name = string.IsNullOrWhiteSpace(s.StaffName) ? $"#{s.StaffId}" : s.StaffName!;
            if (!salaries.TryGetValue(s.StaffId, out var sal)) { warnings.Add($"{name}: no salary record; skipped."); continue; }
            attendance.TryGetValue(s.StaffId, out var att);
            leaves.TryGetValue(s.StaffId, out var lv);
            int days = att?.DaysWorked ?? 0; decimal ot = att?.OtHours ?? 0m, ul = lv?.UnpaidLeaveDays ?? 0m;
            bool monthly = !string.Equals(sal.SalaryBasis, "Daily", StringComparison.OrdinalIgnoreCase);
            var rate = sal.SalaryRate;

            var itemNotes = new List<string>();
            DateTime activeStart = s.EffectiveFrom > periodStart ? s.EffectiveFrom : periodStart;
            if (s.JoinDate.HasValue && s.JoinDate.Value > activeStart) activeStart = s.JoinDate.Value;
            DateTime activeEnd = s.EffectiveTo.HasValue && s.EffectiveTo.Value < periodEnd ? s.EffectiveTo.Value : periodEnd;
            if (s.ResignDate.HasValue && s.ResignDate.Value < activeEnd) activeEnd = s.ResignDate.Value;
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
                lines.Add(new("UL", "Unpaid leave", ul, Math.Round(daily, 4), Math.Round(daily * ul, 2, MidpointRounding.AwayFromZero)));
            }

            bool foreign = !string.IsNullOrWhiteSpace(s.Nationality) && !string.Equals(s.Nationality!.Trim(), "Malaysian", StringComparison.OrdinalIgnoreCase);
            int? age = foreign ? null : TryDeriveAgeFromNric(s.Nric, periodEnd);
            if (!foreign && age == null) warnings.Add($"{name}: age not derivable from NRIC; assumed under 60.");
            var emp = new PayrollEmployeeInput(s.StaffId, name, foreign, age ?? 30);
            var group = PayrollStatutoryEngine.ResolveResidencyGroup(foreign, emp.AgeYears);
            var calc = PayrollStatutoryEngine.Calculate(emp, lines.Select(l => new PayrollLineInput(l.PayCode, l.Amount, l.Description)).ToList(), rules,
                BuildEpf(configs, group), BuildSocso(configs, group), BuildEis(configs, group), BuildPcb(configs, group));
            foreach (var w in calc.Warnings) { warnings.Add($"{name}: {w}"); itemNotes.Add(w); }
            items.Add(new ItemOut(s, sal, days, ot, ul, calc, lines, string.Join("; ", itemNotes)));
        }

        decimal Sum(Func<PayrollCalculationResult, decimal> f) => items.Sum(i => f(i.Calc));
        decimal gross = Sum(c => c.GrossEarnings), ded = Sum(c => c.TotalDeductions), net = Sum(c => c.NetPay);
        decimal epfEe = Sum(c => c.EpfEmployee), epfEr = Sum(c => c.EpfEmployer), socEe = Sum(c => c.SocsoEmployee), socEr = Sum(c => c.SocsoEmployer);
        decimal eisEe = Sum(c => c.EisEmployee), eisEr = Sum(c => c.EisEmployer), pcb = Sum(c => c.PcbMonthly);
        long runId = 0;

        // ---- Persist (single transaction) ----
        db.ExecuteInTransaction((conn, trx) =>
        {
            var key = new { request.Company, request.PayYear, request.PayMonth, request.RunType };
            const string where = "company = @Company AND pay_year = @PayYear AND pay_month = @PayMonth AND run_type = @RunType";
            if (conn.ExecuteScalar<long>($"SELECT COUNT(*) FROM public.payroll_runs WHERE {where} AND COALESCE(is_shadow_run, FALSE) = FALSE", key, trx) > 0)
                throw new InvalidOperationException($"A live (non-shadow) {request.RunType} payroll run already exists for {request.Company} {request.PayYear}-{request.PayMonth:00}; shadow run not saved.");

            var shadowIds = $"SELECT run_id FROM public.payroll_runs WHERE {where} AND is_shadow_run = TRUE";
            conn.Execute($"DELETE FROM public.payroll_item_lines WHERE item_id IN (SELECT item_id FROM public.payroll_items WHERE run_id IN ({shadowIds}))", key, trx);
            conn.Execute($"DELETE FROM public.payroll_items WHERE run_id IN ({shadowIds})", key, trx);
            conn.Execute($"DELETE FROM public.payroll_runs WHERE {where} AND is_shadow_run = TRUE", key, trx);

            runId = conn.ExecuteScalar<long>(@"INSERT INTO public.payroll_runs
                (company, pay_year, pay_month, run_type, period_start, period_end, status, is_shadow_run, headcount, total_gross, total_deductions, total_net,
                 total_epf_emp, total_epf_empr, total_socso_emp, total_socso_empr, total_eis_emp, total_eis_empr, total_pcb, remarks, created_by, updated_at)
                VALUES (@Company, @PayYear, @PayMonth, @RunType, @PeriodStart, @PeriodEnd, 'DRAFT', TRUE, @Headcount, @Gross, @Ded, @Net,
                 @EpfEe, @EpfEr, @SocEe, @SocEr, @EisEe, @EisEr, @Pcb, 'Shadow run (generated)', @CreatedBy, CURRENT_TIMESTAMP) RETURNING run_id",
                new { request.Company, request.PayYear, request.PayMonth, request.RunType, PeriodStart = periodStart, PeriodEnd = periodEnd, Headcount = items.Count,
                      Gross = gross, Ded = ded, Net = net, EpfEe = epfEe, EpfEr = epfEr, SocEe = socEe, SocEr = socEr, EisEe = eisEe, EisEr = eisEr, Pcb = pcb, request.CreatedBy }, trx);

            foreach (var it in items)
            {
                var c = it.Calc;
                var itemId = conn.ExecuteScalar<long>(@"INSERT INTO public.payroll_items
                    (run_id, staff_id, employment_id, salary_basis, salary_rate, days_worked, ot_hours, unpaid_leave_days, gross_pay, total_deductions, net_pay,
                     epf_emp, epf_empr, socso_emp, socso_empr, eis_emp, eis_empr, pcb, bank_name, bank_account, source_file_id, review_status, review_reason, calc_notes, updated_at)
                    VALUES (@RunId, @StaffId, @EmploymentId, @Basis, @Rate, @Days, @Ot, @Ul, @Gross, @Ded, @Net,
                     @EpfEe, @EpfEr, @SocEe, @SocEr, @EisEe, @EisEr, @Pcb, @BankName, @BankAccount, NULL, 'Pending', 'No Source', @Notes, CURRENT_TIMESTAMP) RETURNING item_id",
                    new { RunId = runId, it.Staff.StaffId, it.Staff.EmploymentId, Basis = it.Salary.SalaryBasis, Rate = it.Salary.SalaryRate, Days = it.DaysWorked, Ot = it.OtHours, Ul = it.UnpaidDays,
                          Gross = c.GrossEarnings, Ded = c.TotalDeductions, Net = c.NetPay, EpfEe = c.EpfEmployee, EpfEr = c.EpfEmployer, SocEe = c.SocsoEmployee, SocEr = c.SocsoEmployer,
                          EisEe = c.EisEmployee, EisEr = c.EisEmployer, Pcb = c.PcbMonthly, it.Staff.BankName, it.Staff.BankAccount, Notes = string.IsNullOrEmpty(it.Notes) ? null : it.Notes }, trx);

                conn.Execute(@"INSERT INTO public.payroll_item_lines (item_id, pay_code, description, units, rate, amount, source_ref, source_file_id, created_at)
                    VALUES (@ItemId, @PayCode, @Description, @Units, @Rate, @Amount, 'SHADOW_GEN', NULL, CURRENT_TIMESTAMP)",
                    it.Lines.Select(l => new { ItemId = itemId, l.PayCode, l.Description, l.Units, l.Rate, l.Amount }).ToList(), trx);
            }
        });

        return new PayrollShadowRunSummary(runId, request.Company, request.PayYear, request.PayMonth, items.Count, gross, ded, net,
            epfEe, epfEr, socEe, socEr, eisEe, eisEr, pcb, warnings);
    }

    /// <summary>Derives age from a Malaysian NRIC (YYMMDD prefix); returns null when not parseable.</summary>
    public static int? TryDeriveAgeFromNric(string? nric, DateTime asOfDate)
    {
        var digits = new string((nric ?? string.Empty).Where(char.IsDigit).ToArray());
        if (digits.Length < 6) return null;
        if (!int.TryParse(digits.AsSpan(0, 2), out var yy) || !int.TryParse(digits.AsSpan(2, 2), out var mm) || !int.TryParse(digits.AsSpan(4, 2), out var dd)) return null;
        var year = yy + (yy > asOfDate.Year % 100 ? 1900 : 2000);
        if (mm is < 1 or > 12 || dd < 1 || dd > DateTime.DaysInMonth(year, mm)) return null;
        var dob = new DateTime(year, mm, dd);
        var age = asOfDate.Year - dob.Year - (asOfDate.Date < dob.AddYears(asOfDate.Year - dob.Year) ? 1 : 0);
        return age is >= 0 and <= 120 ? age : null;
    }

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

    private static PcbRuleConfig? BuildPcb(List<ConfigRow> cfg, PayrollResidencyGroup g)
    {
        if (FindParams(cfg, "PCB", g) is not { } e) return null;
        var d = PayrollStatutoryEngine.GetDefaultPcbConfig();
        var bands = new List<PcbBracket>();
        if (e.TryGetProperty("bands", out var arr) && arr.ValueKind == JsonValueKind.Array)
            foreach (var b in arr.EnumerateArray())
                if (b.ValueKind == JsonValueKind.Array && b.GetArrayLength() >= 2 && b[0].TryGetDecimal(out var up) && b[1].TryGetDecimal(out var rt))
                    bands.Add(new PcbBracket(up, rt));
        return new(Dec(e, "personal_relief", d.PersonalRelief), Dec(e, "epf_relief_cap", d.EpfReliefCap), Dec(e, "spouse_relief", d.SpouseRelief), Dec(e, "child_relief", d.ChildRelief),
            Dec(e, "rebate_threshold", d.RebateThreshold), Dec(e, "rebate_amount", d.RebateAmount), bands.Count > 0 ? bands : d.Brackets);
    }
}
