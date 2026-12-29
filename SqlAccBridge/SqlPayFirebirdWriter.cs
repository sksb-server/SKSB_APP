using System.Data;
using System.Globalization;
using FirebirdSql.Data.FirebirdClient;

namespace SqlAccBridge;

public sealed class SqlPayOptions
{
    public string Host { get; set; } = "localhost";
    public int Port { get; set; } = 3050;
    public string Username { get; set; } = string.Empty;
    public string Password { get; set; } = string.Empty;
    public string ProdDatabase { get; set; } = string.Empty;
    public string DebugDatabase { get; set; } = string.Empty;
}

public sealed record PayrollPendingWageRow(string Employee, string Project, string Code, string Description, decimal WorkUnit, decimal Rate, decimal Amount);
public sealed record PayrollPendingOtRow(string Employee, string Project, string Code, string Description, decimal WorkUnit);
public sealed record PayrollPendingUlRow(string Employee, string TransDate, string Project, string Code, string Description, decimal LeaveDay, decimal Rate, decimal Amount);
public sealed record PayrollPendingSyncRequest(string Env, int Year, int Month, bool ReplaceExistingForMonth, List<PayrollPendingWageRow>? Wages, List<PayrollPendingOtRow>? Overtime, List<PayrollPendingUlRow>? UnpaidLeaves);
public sealed record PayrollPendingSyncResponse(bool Ok, string Env, int Year, int Month, int WagesInserted, int OvertimeInserted, int UnpaidLeavesInserted, int ReplacedRows, string? Error = null);

public sealed class PayrollMonthLockedException(string message) : Exception(message);

public sealed class SqlPayFirebirdWriter(SqlPayOptions cfg)
{
    private readonly object _writeLock = new();

    public PayrollPendingSyncResponse StagePendingPayroll(PayrollPendingSyncRequest req)
    {
        var env = (req.Env ?? "prod").Trim().ToLowerInvariant();
        if (env != "debug" && env != "prod")
            throw new ArgumentException($"Invalid env '{req.Env}'. Use 'debug' or 'prod'.");
        if (req.Year < 2000 || req.Year > 2100)
            throw new ArgumentException($"Invalid year {req.Year}.");
        if (req.Month < 1 || req.Month > 12)
            throw new ArgumentException($"Invalid month {req.Month}.");

        var dbPath = env == "debug" ? cfg.DebugDatabase : cfg.ProdDatabase;
        if (string.IsNullOrWhiteSpace(dbPath))
            throw new ArgumentException($"SQL Payroll database path for '{env}' is not configured.");
        if (string.IsNullOrWhiteSpace(cfg.Username) || string.IsNullOrWhiteSpace(cfg.Password))
            throw new InvalidOperationException("SQL Payroll Firebird credentials (SqlPayroll:Username / SqlPayroll:Password) are not configured in appsettings.json.");

        var cs = new FbConnectionStringBuilder
        {
            DataSource = cfg.Host,
            Port = cfg.Port,
            Database = dbPath,
            UserID = cfg.Username,
            Password = cfg.Password,
            Charset = "UTF8",
            Dialect = 3,
            ConnectionTimeout = 10,
            Pooling = false
        }.ToString();

        lock (_writeLock)
        {
            using var conn = new FbConnection(cs);
            conn.Open();
            using var tx = conn.BeginTransaction(IsolationLevel.ReadCommitted);

            // Safety guard: month already processed
            using (var cmd = new FbCommand(
                "SELECT COUNT(*) FROM PT_PROCESS WHERE PAYYEAR = @Year AND PAYMONTH = @Month AND COALESCE(ISMONTHEND, TRUE) = TRUE",
                conn, tx))
            {
                cmd.Parameters.AddWithValue("@Year", req.Year);
                cmd.Parameters.AddWithValue("@Month", req.Month);
                var n = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                if (n > 0)
                    throw new PayrollMonthLockedException($"Payroll for {req.Year:D4}-{req.Month:D2} is already processed in SQL Payroll ({env}).");
            }

            var monthStart = new DateTime(req.Year, req.Month, 1);
            var monthEnd = new DateTime(req.Year, req.Month, DateTime.DaysInMonth(req.Year, req.Month));

            var emps = LoadCodes(conn, tx, "SELECT CODE FROM HR_EMP");
            var projects = LoadCodes(conn, tx, "SELECT CODE FROM HR_PROJECT");

            var waMap = new Dictionary<string, (int Basis, int Contrib)>(StringComparer.OrdinalIgnoreCase);
            using (var cmd = new FbCommand("SELECT CODE, BASISTYPE, CONTRIBATTR FROM HR_WA", conn, tx))
            using (var r = cmd.ExecuteReader())
                while (r.Read())
                    waMap[r.GetString(0).Trim()] = (r.IsDBNull(1) ? 1 : Convert.ToInt32(r.GetValue(1)),
                                                    r.IsDBNull(2) ? 191 : Convert.ToInt32(r.GetValue(2)));

            var otMap = new Dictionary<string, (string Unit, decimal Rate, int Contrib)>(StringComparer.OrdinalIgnoreCase);
            using (var cmd = new FbCommand("SELECT CODE, UNITTYPE, RATE, CONTRIBATTR FROM PR_OT", conn, tx))
            using (var r = cmd.ExecuteReader())
                while (r.Read())
                {
                    var u = r.IsDBNull(1) ? "" : r.GetString(1).Trim();
                    if (u.Length > 1) u = u[..1];
                    if (u.Length == 0) u = "H";
                    otMap[r.GetString(0).Trim()] = (u,
                        r.IsDBNull(2) ? 0m : Convert.ToDecimal(r.GetValue(2), CultureInfo.InvariantCulture),
                        r.IsDBNull(3) ? 0 : Convert.ToInt32(r.GetValue(3)));
                }

            var wages = req.Wages ?? [];
            var ots = req.Overtime ?? [];
            var uls = req.UnpaidLeaves ?? [];

            string NormProject(string? p, string emp)
            {
                var project = string.IsNullOrWhiteSpace(p) ? "----" : p.Trim();
                if (project != "----" && !projects.Contains(project))
                    throw new ArgumentException($"Unknown SQL Payroll project '{project}' for employee '{emp}'.");
                return project;
            }
            string NormEmp(string? e)
            {
                var emp = (e ?? "").Trim();
                if (!emps.Contains(emp))
                    throw new ArgumentException($"Unknown SQL Payroll employee '{emp}'.");
                return emp;
            }

            // Validate everything before mutating.
            foreach (var w in wages)
            {
                var emp = NormEmp(w.Employee);
                NormProject(w.Project, emp);
                if (!waMap.ContainsKey((w.Code ?? "").Trim()))
                    throw new ArgumentException($"Unknown SQL Payroll wage code '{w.Code}' for employee '{emp}'.");
            }
            foreach (var o in ots)
            {
                var emp = NormEmp(o.Employee);
                NormProject(o.Project, emp);
                if (!otMap.ContainsKey((o.Code ?? "").Trim()))
                    throw new ArgumentException($"Unknown SQL Payroll overtime code '{o.Code}' for employee '{emp}'.");
            }
            var ulDates = new List<DateTime>(uls.Count);
            foreach (var u in uls)
            {
                var emp = NormEmp(u.Employee);
                NormProject(u.Project, emp);
                if (string.IsNullOrWhiteSpace(u.TransDate))
                    ulDates.Add(monthEnd);
                else if (DateTime.TryParseExact(u.TransDate.Trim(), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d))
                    ulDates.Add(d);
                else
                    throw new ArgumentException($"Invalid unpaid leave date '{u.TransDate}' for employee '{emp}'. Expected yyyy-MM-dd.");
            }

            var replaced = 0;
            if (req.ReplaceExistingForMonth)
            {
                foreach (var table in new[] { "PT_WA", "PT_OT", "PT_UL" })
                {
                    using var cmd = new FbCommand($"DELETE FROM {table} WHERE POSTDATE >= @MonthStart AND POSTDATE <= @MonthEnd", conn, tx);
                    cmd.Parameters.AddWithValue("@MonthStart", monthStart);
                    cmd.Parameters.AddWithValue("@MonthEnd", monthEnd);
                    replaced += cmd.ExecuteNonQuery();
                }
            }

            var today = DateTime.Today;

            foreach (var w in wages)
            {
                var (basis, contrib) = waMap[w.Code.Trim()];
                using var cmd = new FbCommand(
                    @"INSERT INTO PT_WA (TRANSKEY, ENTRYDATE, TRANSDATE, POSTDATE, AUTOPOST, EMPLOYEE, PROJECT, JOB, TASK, CODE, DESCRIPTION, BASISTYPE, WORKUNIT, TIMEINMINUTE, UOM, RATE, AMOUNT, CONTRIBATTR, ROWVER)
VALUES (GEN_ID(PT_WA, 1), @EntryDate, @TransDate, @PostDate, TRUE, @Employee, @Project, '----', '----', @Code, @Description, @BasisType, @WorkUnit, @TimeInMinute, '', @Rate, @Amount, @ContribAttr, 0)", conn, tx);
                cmd.Parameters.AddWithValue("@EntryDate", today);
                cmd.Parameters.AddWithValue("@TransDate", monthEnd);
                cmd.Parameters.AddWithValue("@PostDate", monthEnd);
                cmd.Parameters.AddWithValue("@Employee", w.Employee.Trim());
                cmd.Parameters.AddWithValue("@Project", NormProject(w.Project, w.Employee));
                cmd.Parameters.AddWithValue("@Code", w.Code.Trim());
                cmd.Parameters.AddWithValue("@Description", Cap(w.Description));
                cmd.Parameters.AddWithValue("@BasisType", basis);
                cmd.Parameters.AddWithValue("@WorkUnit", w.WorkUnit);
                cmd.Parameters.AddWithValue("@TimeInMinute", Math.Round(w.WorkUnit * 480m, 8));
                cmd.Parameters.AddWithValue("@Rate", w.Rate);
                cmd.Parameters.AddWithValue("@Amount", w.Amount);
                cmd.Parameters.AddWithValue("@ContribAttr", contrib);
                cmd.ExecuteNonQuery();
            }

            foreach (var o in ots)
            {
                var (unitType, rate, contrib) = otMap[o.Code.Trim()];
                using var cmd = new FbCommand(
                    @"INSERT INTO PT_OT (TRANSKEY, ENTRYDATE, TRANSDATE, POSTDATE, EMPLOYEE, PROJECT, JOB, TASK, CODE, DESCRIPTION, WORKUNIT, TIMEINMINUTE, UNITTYPE, RATE, PAYRATE, AMOUNT, CONTRIBATTR, SOURCEKEY, ROWVER)
VALUES (GEN_ID(PT_OT, 1), @EntryDate, @TransDate, @PostDate, @Employee, @Project, '----', '----', @Code, @Description, @WorkUnit, @TimeInMinute, @UnitType, @Rate, 0, 0, @ContribAttr, NULL, 0)", conn, tx);
                cmd.Parameters.AddWithValue("@EntryDate", today);
                cmd.Parameters.AddWithValue("@TransDate", monthEnd);
                cmd.Parameters.AddWithValue("@PostDate", monthEnd);
                cmd.Parameters.AddWithValue("@Employee", o.Employee.Trim());
                cmd.Parameters.AddWithValue("@Project", NormProject(o.Project, o.Employee));
                cmd.Parameters.AddWithValue("@Code", o.Code.Trim());
                cmd.Parameters.AddWithValue("@Description", Cap(o.Description));
                cmd.Parameters.AddWithValue("@WorkUnit", o.WorkUnit);
                cmd.Parameters.AddWithValue("@TimeInMinute", unitType == "H" ? o.WorkUnit * 60m : o.WorkUnit * 480m);
                cmd.Parameters.AddWithValue("@UnitType", unitType);
                cmd.Parameters.AddWithValue("@Rate", rate);
                cmd.Parameters.AddWithValue("@ContribAttr", contrib);
                cmd.ExecuteNonQuery();
            }

            for (var i = 0; i < uls.Count; i++)
            {
                var u = uls[i];
                using var cmd = new FbCommand(
                    @"INSERT INTO PT_UL (TRANSKEY, ENTRYDATE, TRANSDATE, POSTDATE, EMPLOYEE, PROJECT, JOB, TASK, CODE, DESCRIPTION, LEAVEDAY, TIMEINMINUTE, RATE, AMOUNT, CONTRIBATTR, LEAVEDOCKEY, ROWVER)
VALUES (GEN_ID(PT_UL, 1), @EntryDate, @TransDate, @PostDate, @Employee, @Project, '----', '----', @Code, @Description, @LeaveDay, @TimeInMinute, @Rate, @Amount, 159, NULL, 0)", conn, tx);
                cmd.Parameters.AddWithValue("@EntryDate", today);
                cmd.Parameters.AddWithValue("@TransDate", ulDates[i]);
                cmd.Parameters.AddWithValue("@PostDate", monthEnd);
                cmd.Parameters.AddWithValue("@Employee", u.Employee.Trim());
                cmd.Parameters.AddWithValue("@Project", NormProject(u.Project, u.Employee));
                cmd.Parameters.AddWithValue("@Code", string.IsNullOrWhiteSpace(u.Code) ? "UL" : u.Code.Trim());
                cmd.Parameters.AddWithValue("@Description", Cap(u.Description));
                cmd.Parameters.AddWithValue("@LeaveDay", u.LeaveDay);
                cmd.Parameters.AddWithValue("@TimeInMinute", u.LeaveDay * 480m);
                cmd.Parameters.AddWithValue("@Rate", u.Rate);
                cmd.Parameters.AddWithValue("@Amount", u.Amount);
                cmd.ExecuteNonQuery();
            }

            tx.Commit();
            return new PayrollPendingSyncResponse(true, env, req.Year, req.Month, wages.Count, ots.Count, uls.Count, replaced);
        }
    }

    private static string Cap(string? s)
    {
        var t = (s ?? "").Trim();
        return t.Length > 160 ? t[..160] : t;
    }

    private static HashSet<string> LoadCodes(FbConnection conn, FbTransaction tx, string sql)
    {
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using var cmd = new FbCommand(sql, conn, tx);
        using var r = cmd.ExecuteReader();
        while (r.Read())
            if (!r.IsDBNull(0)) set.Add(r.GetString(0).Trim());
        return set;
    }
}
