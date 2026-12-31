namespace SKSB_App.ScheduleManager;

using System.Globalization;
using System.Text;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Types;

/// <summary>One month of pending SQL Payroll rows derived from SKSB attendance.</summary>
internal sealed record MonthlyPayrollPlan(
    int Year, int Month,
    List<SqlPayPendingWageRow> Wages,
    List<SqlPayPendingOtRow> Overtime,
    List<SqlPayPendingUlRow> UnpaidLeaves,
    List<string> Warnings,
    int StaffCount, int AttendanceRowCount);

/// <summary>Aggregates a month of daily attendance into SQL Payroll pending wages (PT_WA), overtime (PT_OT) and unpaid leave (PT_UL).</summary>
internal static class PayrollExporter
{
    private const string NoProject = "----";
    private const int MaxDescription = 160;

    private sealed class Bucket
    {
        public decimal Units;
        public readonly SortedSet<DateOnly> Dates = new();
        public readonly SortedSet<string> SubProjects = new(StringComparer.OrdinalIgnoreCase);
        public void Add(decimal units, DateOnly date, IEnumerable<string> subs)
        {
            Units += units;
            Dates.Add(date);
            foreach (var s in subs) SubProjects.Add(s);
        }
    }

    private static readonly object SyncLock = new();

    /// <summary>Background, fire-and-forget SQL Payroll pending sync for a month. Never throws.</summary>
    internal static void QueueAutoSyncMonth(int year, int month)
    {
        _ = Task.Run(() =>
        {
            try
            {
                lock (SyncLock)
                {
                    var plan = BuildForMonth(year, month);
                    if (plan.Wages.Count == 0 && plan.Overtime.Count == 0 && plan.UnpaidLeaves.Count == 0) return;
                    var resp = SqlAccBridgeClient.StagePendingPayroll(year, month, replaceExistingForMonth: true, plan.Wages, plan.Overtime, plan.UnpaidLeaves);
                    AppLogger.Info($"[ScheduleManager] Auto-synced {year:D4}-{month:D2} to SQL Payroll ({resp.Env}): {resp.WagesInserted} wages, {resp.OvertimeInserted} OT, {resp.UnpaidLeavesInserted} UL (replaced {resp.ReplacedRows}).");
                }
            }
            catch (InvalidOperationException ex) when (ex.Message.Contains("409") || ex.Message.Contains("already processed", StringComparison.OrdinalIgnoreCase))
            {
                AppLogger.Info($"[ScheduleManager] Skipped SQL Payroll auto-sync for {year:D4}-{month:D2} (already processed).");
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ScheduleManager] SQL Payroll auto-sync skipped/failed for {year:D4}-{month:D2}: {ex.Message}");
            }
        });
    }

    // =========================================================================
    // 1. BUILD
    // =========================================================================
    internal static MonthlyPayrollPlan BuildForMonth(int year, int month)
    {
        var start = new DateOnly(year, month, 1);
        var end = new DateOnly(year, month, DateTime.DaysInMonth(year, month));
        var param = new { Start = start.ToDateTime(TimeOnly.MinValue), End = end.ToDateTime(TimeOnly.MinValue) };
        var db = new PostgreSqlService();

        var attendance = db.Query<dynamic>(
            @"SELECT schedule_date, staff_id, attendance_status, project_check_ins, projects_done, planned_projects, regular_shift,
                     additional_shifts, ot_hours, additional_ot_hours
              FROM daily_attendances WHERE schedule_date BETWEEN @Start AND @End ORDER BY schedule_date, staff_id;", param)
            .Select(r => (IDictionary<string, object>)r).ToList();

        var slotRows = db.Query<dynamic>(
            "SELECT schedule_date, shift, project_id, workers FROM daily_project_schedules WHERE schedule_date BETWEEN @Start AND @End;", param)
            .Select(r => (IDictionary<string, object>)r).ToList();

        var holidays = db.Query<dynamic>("SELECT holiday_date FROM public_holidays WHERE holiday_date BETWEEN @Start AND @End;", param)
            .Select(r => (IDictionary<string, object>)r).Select(r => ToDate(r["holiday_date"])).ToHashSet();

        var umbrellaByProject = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (IDictionary<string, object> r in db.Query<dynamic>("SELECT project_id, sql_account_project_code FROM project_master;"))
        {
            string id = Text(r["project_id"]).Trim();
            string code = Text(r["sql_account_project_code"]).Trim();
            if (id.Length > 0) umbrellaByProject[id] = code;
        }

        var staffById = new Dictionary<long, StaffRow>();
        foreach (IDictionary<string, object> r in db.Query<dynamic>(
                     "SELECT staff_id, COALESCE(NULLIF(TRIM(nickname), ''), NULLIF(TRIM(short_name), ''), staff_name) AS short_name, department, join_date, resign_date FROM staff_master;"))
        {
            long id = Convert.ToInt64(r["staff_id"]);
            staffById[id] = new StaffRow(id, Text(r["short_name"]).Trim(), Text(r["department"]).Trim(),
                r["join_date"] is null or DBNull ? null : ToDate(r["join_date"]),
                r["resign_date"] is null or DBNull ? null : ToDate(r["resign_date"]));
        }

        // Salary basis/rate from Staff Manager (PostgreSQL); no Firebird/SQL Payroll dependency.
        var payrollByStaff = new Dictionary<long, PayrollSalaryRow>();
        var empCodeByStaff = new Dictionary<long, string>();
        var activeEmploymentByStaff = new Dictionary<long, long>();
        foreach (IDictionary<string, object> r in db.Query<dynamic>(
                     @"SELECT DISTINCT ON (staff_id) staff_id, employment_id, payroll_emp_code FROM staff_employment_history
                       WHERE effective_from <= @End AND (effective_to IS NULL OR effective_to >= @Start)
                       ORDER BY staff_id, effective_from DESC, employment_id DESC;", param))
        {
            long sid = Convert.ToInt64(r["staff_id"]);
            if (r["employment_id"] is not null and not DBNull) activeEmploymentByStaff[sid] = Convert.ToInt64(r["employment_id"]);
            string c = Text(r["payroll_emp_code"]).Trim();
            if (c.Length > 0) empCodeByStaff[sid] = c;
        }
        // Prefer the salary row linked to the active employment; fall back to the latest effective_date <= @End.
        var salaryFallbackSeen = new HashSet<long>();
        var salaryMatched = new HashSet<long>();
        foreach (IDictionary<string, object> r in db.Query<dynamic>(
                     @"SELECT staff_id, employment_id, salary_basis, salary_rate FROM staff_salaries
                       WHERE effective_date <= @End ORDER BY staff_id, effective_date DESC, salary_id DESC;", param))
        {
            long id = Convert.ToInt64(r["staff_id"]);
            bool matches = activeEmploymentByStaff.TryGetValue(id, out var activeEmp)
                && r["employment_id"] is not null and not DBNull && Convert.ToInt64(r["employment_id"]) == activeEmp;
            if (salaryMatched.Contains(id)) continue;
            if (!matches && !salaryFallbackSeen.Add(id)) continue;
            if (matches) salaryMatched.Add(id);
            payrollByStaff[id] = new PayrollSalaryRow(empCodeByStaff.TryGetValue(id, out var code) ? code : id.ToString(CultureInfo.InvariantCulture),
                NormalizeSalaryBasis(Text(r["salary_basis"])), Dec(r["salary_rate"]));
        }

        // (date, short name) -> which slots the staff member is scheduled in.
        var morning = new HashSet<(DateOnly, string)>();
        var night = new HashSet<(DateOnly, string)>();
        foreach (var r in slotRows)
        {
            var date = ToDate(r["schedule_date"]);
            bool isNight = Text(r["shift"]).Equals(nameof(Shifts.Night), StringComparison.OrdinalIgnoreCase);
            foreach (string w in Workers(r["workers"]))
                (isNight ? night : morning).Add((date, w.Trim().ToUpperInvariant()));
        }

        var warnings = new List<string>();
        var warnedProjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var warnedStaff = new HashSet<long>();

        string Umbrella(string project)
        {
            string p = AttendanceRollupService.NormalizeProjectId(project);
            if (p.Length == 0 || p.Equals("Office", StringComparison.OrdinalIgnoreCase)) return NoProject;
            if (umbrellaByProject.TryGetValue(p, out var code) && code.Length > 0) return code;
            if (warnedProjects.Add(p)) warnings.Add($"Project '{p}' has no SQL Account project code; used '{NoProject}'.");
            return NoProject;
        }

        var days = new Dictionary<(long, string), Bucket>();
        var ot = new Dictionary<(long, string, string), Bucket>();
        var uls = new List<SqlPayPendingUlRow>();
        var staffSeen = new HashSet<long>();

        void AddOt(long staffId, string code, string umbrella, decimal units, DateOnly date, IEnumerable<string> subs)
        {
            if (!ot.TryGetValue((staffId, code, umbrella), out var b)) ot[(staffId, code, umbrella)] = b = new Bucket();
            b.Add(units, date, subs);
        }

        foreach (var row in attendance)
        {
            long staffId = Convert.ToInt64(row["staff_id"]);
            if (!staffById.TryGetValue(staffId, out var staff)) continue;
            var date = ToDate(row["schedule_date"]);
            if (staff.JoinDate is { } j && date < j) continue;
            if (staff.ResignDate is { } rs && date > rs) continue;
            if (!payrollByStaff.TryGetValue(staffId, out var emp))
            {
                if (warnedStaff.Add(staffId)) warnings.Add($"Staff {staffId} ({staff.ShortName}) no active salary record found in Staff Manager (not found in staff_salaries / no salary configured); skipped.");
                continue;
            }
            if (staffSeen.Add(staffId) && !empCodeByStaff.ContainsKey(staffId))
                warnings.Add($"Staff {staffId} ({staff.ShortName}) has blank payroll_emp_code; falling back to staff_id '{staffId}'.");
            string empCode = emp.Code.Trim();

            bool isDaily = IsDailyBasis(emp.WagesType);
            bool isWorker = Roster.IsFieldDepartment(staff.Department);

            Enum.TryParse(Text(row["attendance_status"]), true, out AttendanceStatus status);
            bool isPaidLeave = status is AttendanceStatus.Annual_Leave or AttendanceStatus.Medical_Leave or AttendanceStatus.Hospitalization_Leave
                or AttendanceStatus.Maternity_Leave or AttendanceStatus.Time_Off or AttendanceStatus.On_Leave;
            bool isPresent = status is AttendanceStatus.Presence or AttendanceStatus.Late or AttendanceStatus.NightShift;
            bool isHoliday = holidays.Contains(date);

            string key = staff.ShortName.ToUpperInvariant();
            bool hasMorning = morning.Contains((date, key));
            bool hasNight = night.Contains((date, key));

            var projects = AttendanceRollupService.SplitProjects(Csv(row["projects_done"]));
            if (projects.Count == 0) projects = AttendanceRollupService.SplitProjects(Csv(row["project_check_ins"]));
            if (projects.Count == 0) projects = AttendanceRollupService.SplitProjects(Csv(row["planned_projects"]));
            if (projects.Count == 0 && !isWorker) projects = new List<string> { "Office" };
            string primary = projects.Count > 0 ? Umbrella(projects[0]) : NoProject;
            var subs = projects.Where(p => !p.Equals("Office", StringComparison.OrdinalIgnoreCase)).ToList();

            decimal regular = Dec(row["regular_shift"]);
            decimal shiftUnits = regular == 0m ? 1.0m : regular;

            void AddDay(decimal units, string umbrella, IEnumerable<string> s)
            {
                if (!days.TryGetValue((staffId, umbrella), out var b)) days[(staffId, umbrella)] = b = new Bucket();
                b.Add(units, date, s);
            }

            bool skipRegular = false;
            if (isHoliday && isPresent)
            {
                decimal reg = regular > 0m ? regular : 1.0m;
                if (isDaily)
                {
                    // PH 3.0 pays 2.0x, so reg * 2.0 = 2 * reg total.
                    AddOt(staffId, "PH 3.0", primary, reg, date, subs);
                    skipRegular = true;
                }
                else if (reg >= 1.0m)
                {
                    // Base monthly salary covers 1.0 day; extra DAY (1.0x) makes 2.0x. Late (0.5) already equals base day.
                    AddOt(staffId, "DAY", primary, 1.0m, date, subs);
                }
            }
            else if (isHoliday && !isPresent && isDaily && !isPaidLeave)
            {
                // Unworked public holiday: daily workers still get 1.0 paid shift (monthly staff covered by basic salary).
                AddDay(1.0m, NoProject, Array.Empty<string>());
            }
            else if (!isHoliday && isPresent && (status == AttendanceStatus.NightShift || (hasNight && !hasMorning)))
            {
                AddOt(staffId, "I - NW 1.5", primary, shiftUnits, date, subs);
                skipRegular = true;
            }

            if (!skipRegular && (isPresent || isPaidLeave))
            {
                bool late = isPresent && (status == AttendanceStatus.Late || regular == 0.5m);
                string umbrella = isPaidLeave ? NoProject : primary;
                AddDay(late ? 0.5m : 1.0m, umbrella, isPaidLeave ? Array.Empty<string>() : subs);
                if (late && !isDaily && !isHoliday)
                {
                    decimal rate = Math.Round(emp.Wages / 26m, 2);
                    uls.Add(new SqlPayPendingUlRow(empCode, date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), primary, "UL", "Late", 0.5m, rate, Math.Round(0.5m * rate, 2)));
                }
            }
            else if (!isPresent && !isPaidLeave && !isHoliday && date.DayOfWeek is not DayOfWeek.Saturday and not DayOfWeek.Sunday && !isDaily)
            {
                decimal rate = Math.Round(emp.Wages / 26m, 2);
                uls.Add(new SqlPayPendingUlRow(empCode, date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), NoProject, "UL",
                    status == AttendanceStatus.Unpaid_Leave ? "Unpaid Leave" : "Absence", 1.0m, rate, rate));
            }

            if (isWorker)
            {
                decimal addShifts = Dec(row["additional_shifts"]);
                if (addShifts > 0) AddOt(staffId, "DAY", primary, addShifts, date, subs);
                decimal otHours = Dec(row["ot_hours"]) + Dec(row["additional_ot_hours"]);
                if (otHours > 0) AddOt(staffId, "HW1.5", primary, otHours, date, subs);
            }
        }

        // ---- PT_WA ----
        var wages = new List<SqlPayPendingWageRow>();
        foreach (long staffId in staffSeen.OrderBy(i => i))
        {
            var emp = payrollByStaff[staffId];
            string empCode = emp.Code.Trim();
            bool isDaily = IsDailyBasis(emp.WagesType);
            var mine = days.Where(kv => kv.Key.Item1 == staffId && kv.Value.Units > 0).OrderBy(kv => kv.Key.Item2, StringComparer.Ordinal).ToList();

            if (isDaily)
            {
                foreach (var kv in mine)
                    wages.Add(new SqlPayPendingWageRow(empCode, kv.Key.Item2, emp.WagesType.Trim(),
                        BuildDescription(kv.Key.Item2, kv.Value.SubProjects, kv.Value.Dates, "DAILY WAGES"),
                        kv.Value.Units, emp.Wages, Math.Round(kv.Value.Units * emp.Wages, 2)));
            }
            else if (emp.Wages > 0)
            {
                string code = string.IsNullOrWhiteSpace(emp.WagesType) ? "MONTHLY" : emp.WagesType.Trim();
                if (mine.Count == 0)
                {
                    wages.Add(new SqlPayPendingWageRow(empCode, NoProject, code,
                        BuildDescription(NoProject, Array.Empty<string>(), Array.Empty<DateOnly>(), "BASIC SALARY"), 1m, emp.Wages, emp.Wages));
                }
                else
                {
                    decimal total = mine.Sum(kv => kv.Value.Units), allocated = 0m;
                    for (int i = 0; i < mine.Count; i++)
                    {
                        var kv = mine[i];
                        decimal amount = i == mine.Count - 1 ? emp.Wages - allocated : Math.Round(emp.Wages * kv.Value.Units / total, 2);
                        allocated += amount;
                        wages.Add(new SqlPayPendingWageRow(empCode, kv.Key.Item2, code,
                            BuildDescription(kv.Key.Item2, kv.Value.SubProjects, kv.Value.Dates, "BASIC SALARY"), 1m, amount, amount));
                    }
                }
            }
        }

        var overtime = ot.OrderBy(kv => kv.Key.Item1).ThenBy(kv => kv.Key.Item2, StringComparer.Ordinal).ThenBy(kv => kv.Key.Item3, StringComparer.Ordinal)
            .Select(kv => new SqlPayPendingOtRow(payrollByStaff[kv.Key.Item1].Code.Trim(), kv.Key.Item3, kv.Key.Item2,
                BuildDescription(kv.Key.Item3, kv.Value.SubProjects, kv.Value.Dates, kv.Key.Item2), kv.Value.Units))
            .ToList();

        return new MonthlyPayrollPlan(year, month, wages, overtime, uls, warnings, staffSeen.Count, attendance.Count);
    }

    // =========================================================================
    // 2. DESCRIPTION HELPERS
    // =========================================================================
    private static string BuildDescription(string umbrella, IEnumerable<string> subProjects, IEnumerable<DateOnly> dates, string label)
    {
        var sb = new StringBuilder(label);
        if (umbrella != NoProject) sb.Append(' ').Append(umbrella);
        var subs = subProjects.Where(s => !s.Equals("Office", StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (subs.Count > 0) sb.Append(" [").Append(string.Join(",", subs)).Append(']');
        string ranges = FormatDateRanges(dates);
        if (ranges.Length > 0) sb.Append(' ').Append(ranges);
        return sb.Length <= MaxDescription ? sb.ToString() : sb.ToString(0, MaxDescription);
    }

    /// <summary>Collapses consecutive dates: (1-3/11)(5/11)(10-12/11).</summary>
    internal static string FormatDateRanges(IEnumerable<DateOnly> dates)
    {
        var sorted = dates.Distinct().OrderBy(d => d).ToList();
        var sb = new StringBuilder();
        for (int i = 0; i < sorted.Count;)
        {
            int j = i;
            while (j + 1 < sorted.Count && sorted[j + 1].DayNumber == sorted[j].DayNumber + 1 && sorted[j + 1].Month == sorted[i].Month) j++;
            sb.Append('(').Append(sorted[i].Day);
            if (j > i) sb.Append('-').Append(sorted[j].Day);
            sb.Append('/').Append(sorted[i].Month).Append(')');
            i = j + 1;
        }
        return sb.ToString();
    }

    // =========================================================================
    // 3. CSV EXPORT
    // =========================================================================
    internal static List<string> ExportCsvFiles(MonthlyPayrollPlan plan, string folderPath)
    {
        var written = new List<string>();
        string tag = $"{plan.Year:0000}-{plan.Month:00}";
        string F(object? v) => Convert.ToString(v, CultureInfo.InvariantCulture) ?? string.Empty;

        if (plan.Wages.Count > 0)
        {
            string path = Path.Combine(folderPath, $"Pending_Wages_{tag}.csv");
            ErpExporter.ExportToFile(path, new[] { "Employee", "Project", "Code", "Description", "WorkUnit", "Rate", "Amount" },
                plan.Wages.Select(w => (IEnumerable<object?>)new object?[] { w.Employee, w.Project, w.Code, w.Description, F(w.WorkUnit), F(w.Rate), F(w.Amount) }));
            written.Add(path);
        }
        if (plan.Overtime.Count > 0)
        {
            string path = Path.Combine(folderPath, $"Pending_Overtime_{tag}.csv");
            ErpExporter.ExportToFile(path, new[] { "Employee", "Project", "Code", "Description", "WorkUnit" },
                plan.Overtime.Select(o => (IEnumerable<object?>)new object?[] { o.Employee, o.Project, o.Code, o.Description, F(o.WorkUnit) }));
            written.Add(path);
        }
        if (plan.UnpaidLeaves.Count > 0)
        {
            string path = Path.Combine(folderPath, $"Pending_UnpaidLeave_{tag}.csv");
            ErpExporter.ExportToFile(path, new[] { "Employee", "TransDate", "Project", "Code", "Description", "LeaveDay", "Rate", "Amount" },
                plan.UnpaidLeaves.Select(u => (IEnumerable<object?>)new object?[] { u.Employee, u.TransDate, u.Project, u.Code, u.Description, F(u.LeaveDay), F(u.Rate), F(u.Amount) }));
            written.Add(path);
        }
        return written;
    }

    // =========================================================================
    // 4. VALUE HELPERS
    // =========================================================================
    private sealed record PayrollSalaryRow(string Code, string WagesType, decimal Wages);

    private static string NormalizeSalaryBasis(string? basis) =>
        IsDailyBasis(basis) ? "DW-X" : "MONTHLY";

    private static bool IsDailyBasis(string? basis) =>
        (basis ?? string.Empty).Trim().ToUpperInvariant() is "DW-X" or "DAILY" or "DAY";

    private sealed record StaffRow(long Id, string ShortName, string Department, DateOnly? JoinDate, DateOnly? ResignDate);

    private static string Text(object? v) => v is null or DBNull ? string.Empty : v.ToString() ?? string.Empty;

    private static decimal Dec(object? v) => v is null or DBNull ? 0m : Convert.ToDecimal(v, CultureInfo.InvariantCulture);

    private static DateOnly ToDate(object? v) => v switch
    {
        DateOnly d => d,
        DateTime dt => DateOnly.FromDateTime(dt),
        _ => DateOnly.FromDateTime(Convert.ToDateTime(v, CultureInfo.InvariantCulture))
    };

    private static string Csv(object? v) => v switch
    {
        null or DBNull => string.Empty,
        string[] a => string.Join(",", a),
        IEnumerable<string> e => string.Join(",", e),
        _ => v.ToString() ?? string.Empty
    };

    private static IEnumerable<string> Workers(object? v) => v switch
    {
        string[] a => a,
        IEnumerable<string> e => e,
        _ => Array.Empty<string>()
    };
}
