namespace SKSB_App.Core.Integration.Erp;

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
/// Read-only SQL Payroll access, routed through the authenticated SKSB_Server ERP proxy (<c>/api/erp/payroll/...</c>).
/// The client never connects to Firebird directly.
/// </summary>
public class FirebirdPayrollService
{
    /// <summary>Offset multiplier applied to secondary-DB LV_APP DOCKEYs so <c>payroll_dockey</c> never collides.</summary>
    public const long DocKeyDbOffset = 1_000_000_000L;

    private const string ServiceTag = "SQL Payroll";

    private static string Dbg => ErpProxyClient.IsDebugBuild.ToString().ToLowerInvariant();

    /// <summary>HR_EMP + wage history + leaves from every company database (server-side). Throws when the proxy fails.</summary>
    public PayrollSnapshot FetchPayrollSnapshot() =>
        ErpProxyClient.GetJson<PayrollSnapshot>($"/api/erp/payroll/snapshot?debug={Dbg}", ServiceTag);

    /// <summary>Every public holiday, newest first.</summary>
    public List<PayrollHolidayRow> FetchPublicHolidays() =>
        ErpProxyClient.GetJson<List<PayrollHolidayRow>>($"/api/erp/payroll/public-holidays?debug={Dbg}", ServiceTag);

    /// <summary>Non-voided leave applications on <paramref name="date"/> from every company database.</summary>
    public List<PayrollLeaveRow> FetchLeavesForDate(DateOnly date) =>
        ErpProxyClient.GetJson<List<PayrollLeaveRow>>($"/api/erp/payroll/leaves?date={date:yyyy-MM-dd}&debug={Dbg}", ServiceTag);
}
