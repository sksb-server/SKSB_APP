namespace SKSB_App.Core.Integration.Erp;

using System.Globalization;
using FirebirdSql.Data.FirebirdClient;
using SKSB_App.Core.Diagnostics;
using static SKSB_App.Core.Integration.Erp.ErpHelper;

// =========================================================================
// 1. PAYROLL DTOs (read-only projection of SQL Payroll HR tables)
// =========================================================================

/// <summary>One row of SQL Payroll <c>HR_EMP</c>.</summary>
public sealed record PayrollEmployeeRow(
    string Code,
    string Name,
    string Department,
    string HrGroup,
    string JobTitle,
    string NewIc,
    string Passport,
    string Mobile,
    string Phone1,
    DateOnly? JoinDate,
    DateOnly? ResignDate,
    bool IsActive,
    string WagesType,
    decimal Wages,
    string Email,
    int DbIndex = 0,
    string CompanyName = "");

/// <summary>One "Revise Wages..." row of SQL Payroll <c>HR_EMP_HISTORY</c>.</summary>
public sealed record PayrollWageHistoryRow(long AutoKey, string Code, DateOnly PostDate, string Description, int DbIndex = 0, string CompanyName = "");

/// <summary>One SQL Payroll company database (Firebird <c>.FDB</c>) on the payroll host, in priority order.</summary>
public sealed record PayrollDatabaseSource(int DbIndex, string CompanyName, string DatabasePath, bool IsPrimary);

/// <summary>Everything read from all SQL Payroll company databases (one read-only session per database).</summary>
public sealed record PayrollSnapshot(List<PayrollEmployeeRow> Employees, List<PayrollWageHistoryRow> WageHistory, string ConnectedHost)
{
    /// <summary>Every non-voided LV_APP leave row (read in the same Firebird session as employees + wage history).</summary>
    public List<PayrollLeaveRow> Leaves { get; init; } = new();

    /// <summary>Secondary company databases that could not be read ("Company (FILE.FDB): error").</summary>
    public List<string> UnavailableDatabases { get; init; } = new();
}

/// <summary>One public holiday of SQL Payroll <c>LV_CALENDAR_DAYS</c> (<c>DAYTYPE = 2</c>).</summary>
public sealed record PayrollHolidayRow(long AutoKey, DateOnly HolidayDate, string Description);

/// <summary>One leave application day of SQL Payroll <c>LV_APP</c> (<c>CODE</c> = employee code = Staff ID).</summary>
/// <remarks><c>DocKey</c> is raw for the primary DB (DbIndex 0) and <c>DbIndex * 1_000_000_000 + DOCKEY</c> for secondary DBs.</remarks>
public sealed record PayrollLeaveRow(long DocKey, string Code, DateOnly LeaveDate, string LeaveType, decimal LeaveDay, string Description, int DbIndex = 0, string CompanyName = "");

/// <summary>
/// Read-only access to the SKSB SQL Payroll Firebird database (<c>PAY-0002.FDB</c>). Every query runs inside a
/// read-only, read-committed transaction; this service never writes to SQL Payroll.
/// </summary>
public class FirebirdPayrollService
{
    // =========================================================================
    // 2. EMBEDDED READ-ONLY CONNECTION CONFIG
    // =========================================================================
    public const string PrimaryHost = "192.168.35.10";
    public static readonly string[] Hosts = [PrimaryHost];
    public const int Port = 3050;
    public const string ProdDatabasePath = @"C:\eStream\SQL Payroll\DB\PAY-0002.FDB";
    public const string DebugDatabasePath = @"C:\eStream\SQL Payroll\DB\PAY-DEBUG.FDB";
#if DEBUG
    public const string DatabasePath = DebugDatabasePath;
#else
    public const string DatabasePath = ProdDatabasePath;
#endif
    public const string UserId = "SKSB_RO";
    public const string Password = "s5PY8uhqJTYkv3lhaBV5";
    public const int ConnectionTimeoutSeconds = 5;
    public const int CommandTimeoutSeconds = 10;

    /// <summary>Offset multiplier applied to secondary-DB LV_APP DOCKEYs so <c>payroll_dockey</c> never collides.</summary>
    public const long DocKeyDbOffset = 1_000_000_000L;

    /// <summary>All SQL Payroll company databases, in priority order (index 0 = primary, required).</summary>
    public static readonly IReadOnlyList<PayrollDatabaseSource> Databases =
    [
        new(0, "Seleksi Kekal Sdn. Bhd.", DatabasePath, true),
        new(1, "Pipesmore Sdn. Bhd.", @"C:\eStream\SQL Payroll\DB\PAY-0001.FDB", false),
        new(2, "Call Times Engineer Sdn. Bhd.", @"C:\eStream\SQL Payroll\DB\PAY-0003.FDB", false),
        new(3, "ISS Enertech", @"C:\eStream\SQL Payroll\DB\PAY-0004.FDB", false),
        new(4, "Setia Kekal", @"C:\eStream\SQL Payroll\DB\PAY-0005.FDB", false),
        new(5, "Trinity", @"C:\eStream\SQL Payroll\DB\PAY-0006.FDB", false),
    ];

    private const string SqlEmployees =
        "SELECT CODE, NAME, DEPARTMENT, HRGROUP, JOBTITLE, NEWIC, PASSPORT, MOBILE, PHONE1, JOINDATE, RESIGNDATE, ISACTIVE, WAGESTYPE, WAGES, EMAIL FROM HR_EMP ORDER BY CODE";

    private const string SqlWageHistory =
        "SELECT AUTOKEY, CODE, POSTDATE, DESCRIPTION FROM HR_EMP_HISTORY WHERE DESCRIPTION LIKE 'Revise Wages%' ORDER BY CODE, POSTDATE, AUTOKEY";

    private const string SqlPublicHolidays =
        "SELECT AUTOKEY, CALDAY, DESCRIPTION FROM LV_CALENDAR_DAYS WHERE DAYTYPE = 2 ORDER BY CALDAY DESC";

    /// <summary>LEAVETYPE '删' ("deleted") marks voided applications in SQL Payroll.</summary>
    private const string SqlLeavesForDate =
        "SELECT DOCKEY, CODE, LEAVEDATE, LEAVETYPE, LEAVEDAY, DESCRIPTION FROM LV_APP " +
        "WHERE LEAVEDATE = @LeaveDate AND COALESCE(LEAVETYPE, '') <> '删' ORDER BY CODE, DOCKEY";

    private const string SqlAllLeaves =
        "SELECT DOCKEY, CODE, LEAVEDATE, LEAVETYPE, LEAVEDAY, DESCRIPTION FROM LV_APP " +
        "WHERE COALESCE(LEAVETYPE, '') <> '删' ORDER BY LEAVEDATE DESC, DOCKEY DESC";

    /// <summary>Full LV_APP scans can be large (20k+ rows); give them more headroom than point queries.</summary>
    private const int LeaveScanTimeoutSeconds = 60;

    private const string ServiceTag = "SQL Payroll";

    public static string BuildConnectionString(string host) =>
        BuildConnectionString(host, DatabasePath);

    public static string BuildConnectionString(string host, string databasePath) =>
        BuildFirebirdConnectionString(host, Port, databasePath, UserId, Password, ConnectionTimeoutSeconds);

    private static long EncodeDocKey(PayrollDatabaseSource db, long rawDocKey) =>
        db.DbIndex == 0 ? rawDocKey : db.DbIndex * DocKeyDbOffset + rawDocKey;

    private static string DescribeDb(PayrollDatabaseSource db) =>
        $"{db.CompanyName} ({Path.GetFileName(db.DatabasePath)})";

    // =========================================================================
    // 3. SNAPSHOT FETCH (primary host)
    // =========================================================================
    /// <summary>
    /// Reads HR_EMP + wage revision history + leaves from every company database in <see cref="Databases"/> order.
    /// Primary DB failure throws; secondary DB failures are logged and listed in <see cref="PayrollSnapshot.UnavailableDatabases"/>.
    /// </summary>
    public PayrollSnapshot FetchPayrollSnapshot()
    {
        var employees = new List<PayrollEmployeeRow>();
        var history = new List<PayrollWageHistoryRow>();
        var leaves = new List<PayrollLeaveRow>();
        var unavailable = new List<string>();
        string connectedHost = PrimaryHost;

        foreach (var db in Databases)
        {
            PayrollSnapshot part;
            try
            {
                part = RunFirebirdReadOnly(ServiceTag, Hosts, h => BuildConnectionString(h, db.DatabasePath), label: null,
                    (conn, trans, host) => ReadSnapshot(conn, trans, host, db));
            }
            catch (Exception ex) when (!db.IsPrimary)
            {
                AppLogger.Warn($"[SQL Payroll] Secondary database {DescribeDb(db)} unavailable: {ex.Message}");
                unavailable.Add($"{DescribeDb(db)}: {ex.Message}");
                continue;
            }

            if (db.IsPrimary) connectedHost = part.ConnectedHost;
            employees.AddRange(part.Employees);
            history.AddRange(part.WageHistory);
            leaves.AddRange(part.Leaves);
            AppLogger.Info($"[SQL Payroll] {DescribeDb(db)}: {part.Employees.Count} employee(s), {part.WageHistory.Count} wage revision(s), {part.Leaves.Count} leave row(s).");
        }

        var snapshot = new PayrollSnapshot(employees, history, connectedHost) { Leaves = leaves, UnavailableDatabases = unavailable };
        AppLogger.Info($"[SQL Payroll] Read {snapshot.Employees.Count} employee(s), {snapshot.WageHistory.Count} wage revision(s), {snapshot.Leaves.Count} leave row(s) from {snapshot.ConnectedHost} ({Databases.Count - unavailable.Count}/{Databases.Count} database(s)).");
        return snapshot;
    }

    private static PayrollSnapshot ReadSnapshot(FbConnection conn, FbTransaction trans, string host, PayrollDatabaseSource db)
    {
        var employees = new List<PayrollEmployeeRow>();
        using (var cmd = new FbCommand(SqlEmployees, conn, trans) { CommandTimeout = CommandTimeoutSeconds })
        using (var reader = cmd.ExecuteReader())
        {
            while (reader.Read())
            {
                employees.Add(new PayrollEmployeeRow(
                    Code: Str(reader, 0),
                    Name: Str(reader, 1),
                    Department: Str(reader, 2),
                    HrGroup: Str(reader, 3),
                    JobTitle: Str(reader, 4),
                    NewIc: Str(reader, 5),
                    Passport: Str(reader, 6),
                    Mobile: Str(reader, 7),
                    Phone1: Str(reader, 8),
                    JoinDate: Date(reader, 9),
                    ResignDate: Date(reader, 10),
                    IsActive: Bool(reader, 11),
                    WagesType: Str(reader, 12),
                    Wages: Dec(reader, 13),
                    Email: Str(reader, 14),
                    DbIndex: db.DbIndex,
                    CompanyName: db.CompanyName));
            }
        }

        var history = new List<PayrollWageHistoryRow>();
        using (var cmd = new FbCommand(SqlWageHistory, conn, trans) { CommandTimeout = CommandTimeoutSeconds })
        using (var reader = cmd.ExecuteReader())
        {
            while (reader.Read())
            {
                DateOnly? post = Date(reader, 2);
                if (!post.HasValue) continue;
                long autoKey = reader.IsDBNull(0) ? 0 : Convert.ToInt64(reader.GetValue(0), CultureInfo.InvariantCulture);
                history.Add(new PayrollWageHistoryRow(autoKey, Str(reader, 1), post.Value, Str(reader, 3), db.DbIndex, db.CompanyName));
            }
        }

        var leaves = ReadAllLeaves(conn, trans, db);
        return new PayrollSnapshot(employees, history, host) { Leaves = leaves };
    }

    private static List<PayrollLeaveRow> ReadAllLeaves(FbConnection conn, FbTransaction trans, PayrollDatabaseSource db)
    {
        var list = new List<PayrollLeaveRow>();
        using var cmd = new FbCommand(SqlAllLeaves, conn, trans) { CommandTimeout = LeaveScanTimeoutSeconds };
        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            DateOnly? day = Date(reader, 2);
            if (!day.HasValue) continue;
            list.Add(new PayrollLeaveRow(
                DocKey: EncodeDocKey(db, Long(reader, 0)),
                Code: Str(reader, 1),
                LeaveDate: day.Value,
                LeaveType: Str(reader, 3),
                LeaveDay: reader.IsDBNull(4) ? 1m : Dec(reader, 4),
                Description: Str(reader, 5),
                DbIndex: db.DbIndex,
                CompanyName: db.CompanyName));
        }
        return list;
    }

    // =========================================================================
    // 4. LEAVE CALENDAR (public holidays + date-scoped leave applications)
    // =========================================================================
    /// <summary>Every public holiday (<c>LV_CALENDAR_DAYS.DAYTYPE = 2</c>), newest first. Throws when unreachable.</summary>
    public List<PayrollHolidayRow> FetchPublicHolidays()
    {
        return RunReadOnly("public holidays", (conn, trans) =>
        {
            var list = new List<PayrollHolidayRow>();
            using var cmd = new FbCommand(SqlPublicHolidays, conn, trans) { CommandTimeout = CommandTimeoutSeconds };
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                DateOnly? day = Date(reader, 1);
                if (!day.HasValue) continue;
                list.Add(new PayrollHolidayRow(Long(reader, 0), day.Value, Str(reader, 2)));
            }
            return list;
        });
    }

    /// <summary>
    /// Non-voided leave applications (<c>LV_APP</c>) on <paramref name="date"/> only, from every company database.
    /// Throws when the primary DB is unreachable; secondary DB failures are logged and skipped.
    /// </summary>
    public List<PayrollLeaveRow> FetchLeavesForDate(DateOnly date)
    {
        var all = new List<PayrollLeaveRow>();
        foreach (var db in Databases)
        {
            try
            {
                all.AddRange(RunFirebirdReadOnly(ServiceTag, Hosts, h => BuildConnectionString(h, db.DatabasePath),
                    $"leaves {date:yyyy-MM-dd} [{db.CompanyName}]", (conn, trans, _) =>
                {
                    var list = new List<PayrollLeaveRow>();
                    using var cmd = new FbCommand(SqlLeavesForDate, conn, trans) { CommandTimeout = CommandTimeoutSeconds };
                    cmd.Parameters.Add(new FbParameter("@LeaveDate", FbDbType.Date) { Value = date.ToDateTime(TimeOnly.MinValue) });
                    using var reader = cmd.ExecuteReader();
                    while (reader.Read())
                    {
                        list.Add(new PayrollLeaveRow(
                            DocKey: EncodeDocKey(db, Long(reader, 0)),
                            Code: Str(reader, 1),
                            LeaveDate: Date(reader, 2) ?? date,
                            LeaveType: Str(reader, 3),
                            LeaveDay: reader.IsDBNull(4) ? 1m : Dec(reader, 4),
                            Description: Str(reader, 5),
                            DbIndex: db.DbIndex,
                            CompanyName: db.CompanyName));
                    }
                    return list;
                }));
            }
            catch (Exception ex) when (!db.IsPrimary)
            {
                AppLogger.Warn($"[SQL Payroll] Secondary database {DescribeDb(db)} unavailable for leaves {date:yyyy-MM-dd}: {ex.Message}");
            }
        }
        return all;
    }

    /// <summary>Runs <paramref name="body"/> in a read-only transaction on the primary host.</summary>
    private static T RunReadOnly<T>(string label, Func<FbConnection, FbTransaction, T> body) =>
        RunFirebirdReadOnly(ServiceTag, Hosts, BuildConnectionString, label,
            (conn, trans, _) => body(conn, trans));
}
