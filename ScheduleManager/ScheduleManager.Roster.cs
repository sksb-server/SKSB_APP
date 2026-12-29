namespace SKSB_App.ScheduleManager;

using System.Globalization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookSave.Storage;

/// <summary>An attendance-eligible staff member (Worker, Office or Admin) with the dates needed to decide whether they were employed on a given day.</summary>
internal sealed record StaffInfo(
    long Id, string ShortName, string FullName,
    DateOnly? JoinDate, DateOnly? ResignDate, ContractStatus Status, string Department,
    string DbShortName = "", string Nickname = "");

internal sealed record VehicleRenewalSpan(DateOnly? StartDate, DateOnly ExpiryDate, string Status);
internal sealed record VehicleMaintenanceSpan(DateOnly DateIn, DateOnly? DateCompleted, MaintenanceStatus Status);
internal sealed record VehicleInspectionSpan(DateOnly ScheduleDateIn, DateOnly DateOut, InspectionStatus Status);

/// <summary>Date-effective vehicle validity: <see cref="ShortNote"/> for dropdown labels, <see cref="Issues"/> for comments / warnings.</summary>
internal sealed record VehicleEvaluation(bool IsValid, string ShortNote, IReadOnlyList<string> Issues)
{
    internal string FormatComment(DateOnly date) =>
        IsValid ? string.Empty
                : $"⚠ Invalid vehicle on {date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)}\n• " + string.Join("\n• ", Issues);
}

internal sealed record VehicleInfo(
    string Plate, VehicleType Type, decimal Odometer, VehicleStatus Status,
    DateOnly? BoughtDate, DateOnly? SoldDate, DateOnly? RoadTaxExpiry, DateOnly? InspectionExpiry,
    IReadOnlyList<VehicleRenewalSpan> RoadTaxes, IReadOnlyList<VehicleInspectionSpan> Inspections,
    IReadOnlyList<VehicleRenewalSpan> Insurances, IReadOnlyList<VehicleRenewalSpan> Permits,
    IReadOnlyList<VehicleMaintenanceSpan> Maintenances);
/// <summary>
/// A project as the board sees it. Active General projects are always auto-listed on the board; Internal projects
/// are never auto-listed but can be picked manually.
/// </summary>
internal sealed record ProjectInfo(
    string Id, string Name, IReadOnlyList<ProjectType> Types,
    ProjectStatus Status, ProjectCategory Category,
    DateOnly StartDate, DateOnly TargetEndDate, DateOnly? ActualEndDate, int PremixHoles = 0, string CompanyName = "",
    ProjectScheduleMode ScheduleMode = ProjectScheduleMode.Off,
    double? GeoLat = null, double? GeoLng = null, string Address = "");

/// <summary>
/// Read-only reference data the board needs while the user types: staff, vehicles and projects.
/// <para>
/// <see cref="Staff"/> are FIELD workers only (<see cref="Department.Worker"/>, see <see cref="FieldDepartments"/>); Office and
/// Admin staff never appear there, so the Daily Schedule, preferences and teams exclude them.
/// <see cref="AttendanceStaff"/> holds everyone who appears in attendance: Worker + Office + Admin (see <see cref="AttendanceDepartments"/>).
/// The roster keeps the FULL staff history (resigned and terminated included) so any record can be resolved
/// to a Staff ID / name. Whether a worker may be <i>suggested or newly assigned</i> is a separate, date-effective
/// question answered by <see cref="IsActiveOn(StaffInfo, DateOnly)"/>.
/// </para>
/// Server first (one query each), local snapshots when the server is unreachable; cached briefly so a
/// dropdown open never waits on the network.
/// </summary>
internal static class Roster
{
    /// <summary>
    /// Departments whose staff go on-site (Daily Schedule, Preference, Teams). Office, Admin and None are deliberately absent.
    /// Adjust here if a department stops (or starts) working in the field.
    /// </summary>
    internal static readonly Department[] FieldDepartments = { Department.Worker };

    /// <summary>
    /// Departments that appear in attendance (Daily Attendances / Attendance Entries): field workers, Office staff
    /// (attendance only, never scheduled) and Admin staff (auto-attended on weekdays).
    /// </summary>
    internal static readonly Department[] AttendanceDepartments = { Department.Worker, Department.Office, Department.Admin };

    private static readonly string[] AttendanceDepartmentNames = AttendanceDepartments.Select(d => d.ToString().ToLowerInvariant()).ToArray();
    private static readonly string[] FieldDepartmentNames = FieldDepartments.Select(d => d.ToString().ToLowerInvariant()).ToArray();

    internal static bool IsFieldDepartment(string? department) =>
        !string.IsNullOrWhiteSpace(department) && FieldDepartmentNames.Contains(department.Trim().ToLowerInvariant());

    internal static bool IsAttendanceDepartment(string? department) =>
        !string.IsNullOrWhiteSpace(department) && AttendanceDepartmentNames.Contains(department.Trim().ToLowerInvariant());

    internal static bool IsOfficeDepartment(string? department) =>
        !string.IsNullOrWhiteSpace(department) && string.Equals(department.Trim(), nameof(Department.Office), StringComparison.OrdinalIgnoreCase);

    internal static bool IsAdminDepartment(string? department) =>
        !string.IsNullOrWhiteSpace(department) && string.Equals(department.Trim(), nameof(Department.Admin), StringComparison.OrdinalIgnoreCase);

    /// <summary>Office staff are attendance-eligible but never scheduled; their attendance is booked to the "Office" project.</summary>
    internal static bool IsOfficeStaff(StaffInfo? staff) => staff != null && IsOfficeDepartment(staff.Department);
    internal static bool IsOfficeStaff(long staffId) => IsOfficeStaff(FindAttendanceStaff(staffId));

    /// <summary>Admin staff are attendance-eligible but never scheduled; they are auto checked in / out on weekdays.</summary>
    internal static bool IsAdminStaff(StaffInfo? staff) => staff != null && IsAdminDepartment(staff.Department);
    internal static bool IsAdminStaff(long staffId) => IsAdminStaff(FindAttendanceStaff(staffId));

    private static readonly TimeSpan CacheLifetime = TimeSpan.FromMinutes(5);
    private static DateTime _loadedAt = DateTime.MinValue;

    private static List<StaffInfo> _attendanceStaff = new();
    private static List<StaffInfo> _staff = new();
    private static List<StaffInfo> _adminStaff = new();
    private static Dictionary<string, List<StaffInfo>> _attendanceAllByName = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, List<StaffInfo>> _staffAllByName = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, StaffInfo> _attendanceByName = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<long, StaffInfo> _attendanceById = new();
    private static List<VehicleInfo> _vehicles = new();
    private static List<ProjectInfo> _projects = new();
    private static Dictionary<string, StaffInfo> _staffByName = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<long, StaffInfo> _staffById = new();
    private static Dictionary<string, VehicleInfo> _vehicleByPlate = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, ProjectInfo> _projectById = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Every field worker (Worker), past and present. Use for resolution; use <see cref="ActiveOn"/> for suggestions.</summary>
    public static IReadOnlyList<StaffInfo> Staff { get { EnsureLoaded(); return _staff; } }
    /// <summary>Every Worker, Office and Admin staff member, past and present (attendance resolution).</summary>
    public static IReadOnlyList<StaffInfo> AttendanceStaff { get { EnsureLoaded(); return _attendanceStaff; } }
    /// <summary>Every Admin staff member, past and present.</summary>
    public static IReadOnlyList<StaffInfo> AdminStaff { get { EnsureLoaded(); return _adminStaff; } }
    public static IReadOnlyList<VehicleInfo> Vehicles { get { EnsureLoaded(); return _vehicles; } }
    public static IReadOnlyList<ProjectInfo> Projects { get { EnsureLoaded(); return _projects; } }
    /// <summary>Daily Dispatch templates (<c>daily_dispatch_templates</c>), ordered by dispatch order then company name.</summary>
    public static IReadOnlyList<DailyDispatchRule> DailyDispatchRules { get { EnsureLoaded(); return _dispatchRules; } }

    private static List<DailyDispatchRule> _dispatchRules = new();

    private static List<CheckInSite> _checkInSites = new();
    private static int _defaultProjectRadiusMeters = 250;

    /// <summary>
    /// Pure GPS → project lookup. Nearest project with coordinates inside the default radius wins;
    /// otherwise an active Office check-in site containing the point returns "Office"; otherwise null.
    /// </summary>
    internal static string? ResolveProjectFromGps(double lat, double lng)
    {
        EnsureLoaded();
        ProjectInfo? best = null;
        double bestDist = double.MaxValue;
        foreach (var p in _projects)
        {
            if (!p.GeoLat.HasValue || !p.GeoLng.HasValue) continue;
            double d = HaversineMeters(lat, lng, p.GeoLat.Value, p.GeoLng.Value);
            if (d <= _defaultProjectRadiusMeters && d < bestDist) { best = p; bestDist = d; }
        }
        if (best != null) return AttendanceRollupService.NormalizeProjectId(best.Id);

        foreach (var s in _checkInSites)
        {
            if (!s.IsActive || s.SiteType != CheckInSiteType.Office) continue;
            if (HaversineMeters(lat, lng, s.Latitude, s.Longitude) <= s.RadiusMeters) return "Office";
        }
        return null;
    }

    private static double HaversineMeters(double lat1, double lng1, double lat2, double lng2)
    {
        const double R = 6371000.0;
        static double Rad(double d) => d * Math.PI / 180.0;
        double dLat = Rad(lat2 - lat1), dLng = Rad(lng2 - lng1);
        double a = Math.Sin(dLat / 2) * Math.Sin(dLat / 2)
                 + Math.Cos(Rad(lat1)) * Math.Cos(Rad(lat2)) * Math.Sin(dLng / 2) * Math.Sin(dLng / 2);
        return 2 * R * Math.Asin(Math.Min(1, Math.Sqrt(a)));
    }

    private static Dictionary<long, string> _predictedHomeStores = new();
    /// <summary>staffId → DISPATCH store project id predicted from the last 30 days of approved check-ins.</summary>
    public static IReadOnlyDictionary<long, string> PredictedHomeStores { get { EnsureLoaded(); return _predictedHomeStores; } }

    /// <summary>Active Daily Dispatch rules for the board band of <paramref name="shift"/> (Night band = Night rules; Day band = the rest).</summary>
    public static IReadOnlyList<DailyDispatchRule> ActiveDailyDispatchRules(Shifts shift) =>
        DailyDispatchRules
            .Where(r => r.Active && !string.IsNullOrWhiteSpace(r.CompanyName) &&
                        (shift == Shifts.Night ? r.Shift == Shifts.Night : r.Shift != Shifts.Night))
            .ToList();

    /// <summary>True when <paramref name="p"/> belongs to the company + category of <paramref name="rule"/>.</summary>
    internal static bool MatchesDispatchRule(ProjectInfo p, DailyDispatchRule rule) =>
        !rule.IsDuty &&
        string.Equals(p.CompanyName.Trim(), rule.CompanyName.Trim(), StringComparison.OrdinalIgnoreCase) &&
        string.Equals(p.Category.ToString(), rule.Category.ToString(), StringComparison.OrdinalIgnoreCase);

    // =========================================================================
    // 1. DATE-EFFECTIVE EMPLOYMENT
    // =========================================================================

    /// <summary>
    /// True when the worker was employed on <paramref name="date"/>: joined on or before it and has not yet resigned.
    /// With a ResignDate the worker counts up to and including that day; without one, a Resigned / Terminated
    /// contract status means not employed.
    /// </summary>
    internal static bool IsActiveOn(StaffInfo s, DateOnly date)
    {
        if (s.JoinDate.HasValue && s.JoinDate.Value > date) return false;
        return s.ResignDate.HasValue
            ? date <= s.ResignDate.Value
            : s.Status is not (ContractStatus.Resigned or ContractStatus.Terminated);
    }

    /// <summary>Field workers only: false for Office / Admin staff and unknown IDs.</summary>
    internal static bool IsActiveOn(long staffId, DateOnly date) => FindStaff(staffId) is { } s && IsActiveOn(s, date);

    /// <summary>Field workers employed on <paramref name="date"/> - the only ones suggested or newly assignable that day.</summary>
    public static IReadOnlyList<StaffInfo> ActiveOn(DateOnly date) => Staff.Where(s => IsActiveOn(s, date)).ToList();

    /// <summary>Worker, Office and Admin staff employed on <paramref name="date"/> - the people who appear in attendance that day.</summary>
    public static IReadOnlyList<StaffInfo> ActiveAttendanceOn(DateOnly date) => AttendanceStaff.Where(s => IsActiveOn(s, date)).ToList();

    /// <summary>Admin staff employed on <paramref name="date"/>.</summary>
    public static IReadOnlyList<StaffInfo> ActiveAdminOn(DateOnly date) => AdminStaff.Where(s => IsActiveOn(s, date)).ToList();

    /// <summary>Why <paramref name="s"/> cannot work on <paramref name="date"/> (for validation messages).</summary>
    internal static string DescribeInactive(StaffInfo s, DateOnly date)
    {
        if (s.JoinDate.HasValue && s.JoinDate.Value > date) return $"joined on {s.JoinDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)}";
        if (s.ResignDate.HasValue) return $"resigned on {s.ResignDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)}";
        return $"is {s.Status}";
    }

    // =========================================================================
    // 2. RESOLUTION (FindStaff: field workers; FindAttendanceStaff: Worker + Office + Admin; any date)
    // =========================================================================
    public static StaffInfo? FindStaff(string? name, DateOnly? onDate = null)
    {
        EnsureLoaded();
        return ResolveByName(_staffByName, _staffAllByName, name, onDate);
    }

    private static StaffInfo? ResolveByName(Dictionary<string, StaffInfo> single,
        Dictionary<string, List<StaffInfo>> all, string? name, DateOnly? onDate)
    {
        if (string.IsNullOrWhiteSpace(name)) return null;
        var key = name.Trim();
        if (onDate.HasValue && all.TryGetValue(key, out var list) && list.Count > 0)
            return list.FirstOrDefault(s => IsActiveOn(s, onDate.Value)) ?? list[0];
        return single.TryGetValue(key, out var s) ? s : null;
    }

    private static (Dictionary<string, StaffInfo>, Dictionary<string, List<StaffInfo>>) BuildNameIndexes(IEnumerable<StaffInfo> source)
    {
        var ordered = source
            .OrderByDescending(s => !s.ResignDate.HasValue && s.Status is not (ContractStatus.Resigned or ContractStatus.Terminated))
            .ThenByDescending(s => s.JoinDate ?? DateOnly.MinValue)
            .ThenByDescending(s => s.ResignDate ?? DateOnly.MaxValue)
            .ThenByDescending(s => s.Id)
            .ToList();
        var single = new Dictionary<string, StaffInfo>(StringComparer.OrdinalIgnoreCase);
        var all = new Dictionary<string, List<StaffInfo>>(StringComparer.OrdinalIgnoreCase);
        void Add(string key, StaffInfo s)
        {
            single.TryAdd(key, s);
            if (!all.TryGetValue(key, out var l)) all[key] = l = new List<StaffInfo>();
            if (!l.Any(x => x.Id == s.Id)) l.Add(s);
        }
        foreach (var s in ordered.Where(s => s.FullName.Length > 0)) Add(s.FullName, s);
        foreach (var s in ordered.Where(s => s.ShortName.Length > 0)) Add(s.ShortName, s);
        foreach (var s in ordered.Where(s => s.DbShortName.Length > 0)) Add(s.DbShortName, s);
        foreach (var s in ordered.Where(s => s.Nickname.Length > 0)) Add(s.Nickname, s);
        return (single, all);
    }

    public static StaffInfo? FindStaff(long id)
    {
        EnsureLoaded();
        return _staffById.TryGetValue(id, out var s) ? s : null;
    }

    public static StaffInfo? FindAttendanceStaff(string? name, DateOnly? onDate = null)
    {
        EnsureLoaded();
        return ResolveByName(_attendanceByName, _attendanceAllByName, name, onDate);
    }

    public static StaffInfo? FindAttendanceStaff(long id)
    {
        EnsureLoaded();
        return _attendanceById.TryGetValue(id, out var s) ? s : null;
    }

    /// <summary>Display name for a Staff ID; resolves former workers, Office and Admin staff too so past dates keep their names.</summary>
    public static string NameOf(long id, string fallback = "") =>
        FindAttendanceStaff(id)?.ShortName is { Length: > 0 } n ? n : fallback;

    /// <summary>Department for a Staff ID; resolves former workers, Office and Admin staff too so past dates keep their department.</summary>
    public static string DepartmentOf(long id, string fallback = "") =>
        FindAttendanceStaff(id)?.Department is { Length: > 0 } d ? d : fallback;

    public static VehicleInfo? FindVehicle(string? plate)
    {
        EnsureLoaded();
        return !string.IsNullOrWhiteSpace(plate) && _vehicleByPlate.TryGetValue(plate.Trim(), out var v) ? v : null;
    }

    public static ProjectInfo? FindProject(string? id)
    {
        EnsureLoaded();
        return !string.IsNullOrWhiteSpace(id) && _projectById.TryGetValue(id.Trim(), out var p) ? p : null;
    }

    /// <summary>True for a <c>DISPATCH:&lt;NAME&gt;</c> placeholder whose Daily Dispatch rule is a <see cref="DailyDispatchCategory.Duty"/>.</summary>
    internal static bool IsDutyPlaceholder(string? projectId)
    {
        if (!DailyDispatchTokens.IsPlaceholder(projectId)) return false;
        string name = DailyDispatchTokens.ExtractCompanyName(projectId);
        return DailyDispatchRules.Any(r => r.IsDuty &&
            string.Equals((r.CompanyName ?? string.Empty).Trim(), name, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>True for a Duty placeholder whose name contains "PREMIX" (can carry premix holes).</summary>
    internal static bool IsPremixDutyPlaceholder(string? projectId) =>
        IsDutyPlaceholder(projectId) &&
        DailyDispatchTokens.ExtractCompanyName(projectId).Contains("PREMIX", StringComparison.OrdinalIgnoreCase);

    /// <summary>True when the project includes <see cref="ProjectType.Road_Reinstatement"/>, is an iJob, or carries premix holes.</summary>
    internal static bool SupportsPremixHoles(string? projectId)
    {
        if (IsPremixDutyPlaceholder(projectId)) return true;
        var p = FindProject(projectId);
        if (p == null) return false;
        return p.Types.Contains(ProjectType.Road_Reinstatement) || p.Category == ProjectCategory.iJob || p.PremixHoles > 0;
    }

    /// <summary>
    /// True when the project's status proves the work for payroll bonuses. Unknown projects (Office / legacy) fall
    /// back to true; Internal projects never earn bonuses.
    /// </summary>
    internal static bool IsProvenForPayroll(string? projectId)
    {
        var p = FindProject(projectId);
        if (p == null) return true;
        if (p.Category == ProjectCategory.Internal) return false;
        return ProjectStatusRules.IsProvenForPayroll(p.Status, p.Category);
    }

    /// <summary>Larger of the project-level premix hole count and the slot's own count (both floored at 0).</summary>
    internal static int EffectivePremixHoles(string? projectId, int slotPremixHoles) =>
        Math.Max(FindProject(projectId)?.PremixHoles ?? 0, Math.Max(0, slotPremixHoles));

    private static int CategoryOrder(ProjectCategory c) => c switch
    {
        ProjectCategory.iJob => 0, ProjectCategory.MWO => 1, ProjectCategory.PVT => 2, ProjectCategory.Other => 3, _ => 4
    };

    private static bool IsTier1General(ProjectInfo p, DateOnly date) =>
        p.Category != ProjectCategory.Internal && ProjectStatusRules.IsSchedulableTier1(p.Status, p.StartDate, date);

    private static bool IsActiveInternal(ProjectInfo p, DateOnly date) =>
        p.Category == ProjectCategory.Internal && p.Status == ProjectStatus.Active && p.StartDate <= date;

    /// <summary>Tier-1 non-Internal projects with Schedule Mode = Daily; auto-listed on the board (iJob -> MWO -> PVT -> Other, then ID).</summary>
    public static IReadOnlyList<ProjectInfo> AutoScheduledProjectsOn(DateOnly date) =>
        Projects
            .Where(p => IsTier1General(p, date) && p.ScheduleMode == ProjectScheduleMode.Daily)
            .OrderBy(p => CategoryOrder(p.Category))
            .ThenBy(p => p.Id, StringComparer.OrdinalIgnoreCase)
            .ToList();

    /// <summary>True when a project may appear in the board's manual project dropdown (hides iJobs unless explicitly marked Ready/Daily or Scheduled).</summary>
    private static bool IsDropdownEligible(ProjectInfo p) =>
        p.Category != ProjectCategory.iJob
        || p.ScheduleMode is ProjectScheduleMode.Daily or ProjectScheduleMode.Ready
        || p.Status == ProjectStatus.Scheduled;

    /// <summary>Tier-1 non-Internal projects with Schedule Mode Daily or Ready; Daily first, then most recent StartDate, category, ID.</summary>
    public static IReadOnlyList<ProjectInfo> SchedulableReadyProjectsOn(DateOnly date) =>
        Projects
            .Where(p => IsTier1General(p, date) && p.ScheduleMode is ProjectScheduleMode.Daily or ProjectScheduleMode.Ready)
            .OrderBy(p => p.ScheduleMode == ProjectScheduleMode.Daily ? 0 : 1)
            .ThenByDescending(p => p.StartDate)
            .ThenBy(p => CategoryOrder(p.Category))
            .ThenByDescending(p => p.Id, StringComparer.OrdinalIgnoreCase)
            .ToList();

    /// <summary>Tier-1 non-Internal projects with Schedule Mode = Off (pickable manually, shown greyed out; excludes unmarked iJobs).</summary>
    public static IReadOnlyList<ProjectInfo> SchedulableOffProjectsOn(DateOnly date) =>
        Projects
            .Where(p => IsTier1General(p, date) && p.ScheduleMode == ProjectScheduleMode.Off && IsDropdownEligible(p))
            .OrderByDescending(p => p.StartDate)
            .ThenBy(p => CategoryOrder(p.Category))
            .ThenByDescending(p => p.Id, StringComparer.OrdinalIgnoreCase)
            .ToList();

    /// <summary>Active Internal projects started on <paramref name="date"/>; only ever placed by hand, most recent first.</summary>
    public static IReadOnlyList<ProjectInfo> ActiveManualProjectsOn(DateOnly date) =>
        Projects
            .Where(p => IsActiveInternal(p, date))
            .OrderByDescending(p => p.StartDate)
            .ThenByDescending(p => p.Id, StringComparer.OrdinalIgnoreCase)
            .ToList();

    /// <summary>Non-blocked projects that are neither Tier-1 General nor active Internal (Draft, Pending, On_Hold, Work_Done, future Planned...; excludes unmarked iJobs).</summary>
    public static IReadOnlyList<ProjectInfo> ExceptionProjectsOn(DateOnly date) =>
        Projects
            .Where(p => !ProjectStatusRules.IsScheduleBlocked(p.Status) && !IsTier1General(p, date) && !IsActiveInternal(p, date) && IsDropdownEligible(p))
            .OrderByDescending(p => p.StartDate)
            .ThenBy(p => CategoryOrder(p.Category))
            .ThenByDescending(p => p.Id, StringComparer.OrdinalIgnoreCase)
            .ToList();

    private static readonly object _cacheLock = new();

    public static void Invalidate() { lock (_cacheLock) _loadedAt = DateTime.MinValue; }

    // =========================================================================
    // 3. LOADING
    // =========================================================================
    private static void EnsureLoaded()
    {
        lock (_cacheLock) EnsureLoadedCore();
    }

    private static void EnsureLoadedCore()
    {
        if (DateTime.UtcNow - _loadedAt < CacheLifetime) return;

        try
        {
            if (ServerEnvironment.IsOffline) throw new TimeoutException("Offline Mode: roster comes from the local snapshot.");
            var db = new PostgreSqlService();

            _attendanceStaff = new List<StaffInfo>();
            foreach (var r in db.Query<dynamic>(
                @"SELECT staff_id, staff_name,
                         COALESCE(NULLIF(TRIM(nickname), ''), NULLIF(TRIM(short_name), ''), staff_name) AS short_name,
                         COALESCE(NULLIF(TRIM(short_name), ''), '') AS db_short_name,
                         COALESCE(NULLIF(TRIM(nickname), ''), '') AS nickname,
                         contract_status, join_date, resign_date, department FROM staff_master
                  WHERE LOWER(department) = ANY(@Departments)
                  ORDER BY staff_id;",
                new { Departments = AttendanceDepartmentNames }))
            {
                long id = Convert.ToInt64(r.staff_id);
                string? full = r.staff_name;
                string? shortName = r.short_name;
                string? dbShortName = r.db_short_name;
                string? nickname = r.nickname;
                string? status = r.contract_status;
                object? join = r.join_date;
                object? resign = r.resign_date;
                string? department = r.department;
                _attendanceStaff.Add(MakeStaff(id, full, shortName, status, ToDate(join), ToDate(resign), department, dbShortName, nickname));
            }

            _vehicles = new List<VehicleInfo>();
            var roadTaxes = LoadRenewals(db, "SELECT vehicle_plate, renew_date, expiry_date, status FROM vehicle_road_taxes;", "renew_date", "vehicle_road_taxes");
            var inspections = new Dictionary<string, List<VehicleInspectionSpan>>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (var r in db.Query<dynamic>("SELECT vehicle_plate, schedule_date_in, date_out, status FROM vehicle_inspections;"))
                {
                    string key = ((string)r.vehicle_plate).Trim().ToUpperInvariant();
                    object? sin = r.schedule_date_in;
                    object? dout = r.date_out;
                    string? st = r.status;
                    var dateIn = NullIfUnset(ToDate(sin));
                    var dateOut = NullIfUnset(ToDate(dout));
                    if (dateIn == null || dateOut == null) continue;
                    if (!inspections.TryGetValue(key, out var list)) inspections[key] = list = new();
                    list.Add(new VehicleInspectionSpan(dateIn.Value, dateOut.Value,
                        Enum.TryParse<InspectionStatus>(st, true, out var ist) ? ist : InspectionStatus.Scheduled));
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleManager.Roster] vehicle_inspections load skipped: {ex.Message}"); }
            var insurances = LoadRenewals(db, "SELECT vehicle_plate, renew_date, expiry_date, status FROM vehicle_insurances;", "renew_date", "vehicle_insurances");
            var permits = LoadRenewals(db, "SELECT vehicle_plate, renew_date, expiry_date, status FROM vehicle_permits;", "renew_date", "vehicle_permits");
            var maintenances = new Dictionary<string, List<VehicleMaintenanceSpan>>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (var r in db.Query<dynamic>("SELECT vehicle_plate, date_in, date_completed, status FROM vehicle_maintenance;"))
                {
                    string key = ((string)r.vehicle_plate).Trim().ToUpperInvariant();
                    object? din = r.date_in;
                    object? dcomp = r.date_completed;
                    string? st = r.status;
                    var dateIn = NullIfUnset(ToDate(din));
                    if (dateIn == null) continue;
                    if (!maintenances.TryGetValue(key, out var list)) maintenances[key] = list = new();
                    list.Add(new VehicleMaintenanceSpan(dateIn.Value, NullIfUnset(ToDate(dcomp)),
                        Enum.TryParse<MaintenanceStatus>(st, true, out var ms) ? ms : MaintenanceStatus.None));
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleManager.Roster] vehicle_maintenance load skipped: {ex.Message}"); }

            foreach (var r in db.Query<dynamic>("SELECT vehicle_plate, vehicle_type, current_odometer, status, bought_date, sold_date, road_tax_expiry, inspection_expiry FROM vehicle_master ORDER BY vehicle_plate;"))
            {
                string plate = ((string)r.vehicle_plate).Trim().ToUpperInvariant();
                string? typeText = r.vehicle_type;
                object? odo = r.current_odometer;
                string? statusText = r.status;
                object? bought = r.bought_date;
                object? sold = r.sold_date;
                object? rtExp = r.road_tax_expiry;
                object? inExp = r.inspection_expiry;
                _vehicles.Add(new VehicleInfo(
                    plate,
                    Enum.TryParse<VehicleType>(typeText, true, out var vt) ? vt : VehicleType.None,
                    odo != null ? Convert.ToDecimal(odo) : 0m,
                    Enum.TryParse<VehicleStatus>(statusText, true, out var vs) ? vs : VehicleStatus.None,
                    NullIfUnset(ToDate(bought)), NullIfUnset(ToDate(sold)), NullIfUnset(ToDate(rtExp)), NullIfUnset(ToDate(inExp)),
                    roadTaxes.GetValueOrDefault(plate) ?? new(), inspections.GetValueOrDefault(plate) ?? new(),
                    insurances.GetValueOrDefault(plate) ?? new(), permits.GetValueOrDefault(plate) ?? new(),
                    maintenances.GetValueOrDefault(plate) ?? new()));
            }

            // project_name comes from the General / Internal Projects migration.
            ServerDispatcher.EnsureProjectSchema();
            _projects = new List<ProjectInfo>();
            const string projCols = "pm.project_id, pm.project_name, pm.project_type, pm.status, pm.category, pm.start_date, pm.target_end_date, pm.actual_end_date, COALESCE(pm.premix_holes, 0) AS premix_holes, COALESCE(pm.company_name, '') AS company_name, COALESCE(pm.schedule_mode, 'Off') AS schedule_mode";
            IEnumerable<dynamic> projRows;
            try
            {
                projRows = db.Query<dynamic>($@"SELECT {projCols},
    COALESCE(ij.geo_lat, pm.geo_lat) AS geo_lat, COALESCE(ij.geo_lng, pm.geo_lng) AS geo_lng,
    COALESCE(NULLIF(TRIM(ij.address), ''), pm.address, '') AS geo_address
FROM project_master pm
LEFT JOIN (
    SELECT DISTINCT ON (UPPER(TRIM(linked_project_id))) UPPER(TRIM(linked_project_id)) AS pid, geo_lat, geo_lng, address
    FROM airselangor_ijobs
    WHERE linked_project_id IS NOT NULL AND geo_lat IS NOT NULL AND geo_lng IS NOT NULL
    ORDER BY UPPER(TRIM(linked_project_id)), ctid DESC
) ij ON ij.pid = UPPER(TRIM(pm.project_id))
ORDER BY pm.project_id;").ToList();
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ScheduleManager.Roster] iJobs geo join skipped: {ex.Message}");
                try
                {
                    projRows = db.Query<dynamic>($"SELECT {projCols}, pm.geo_lat AS geo_lat, pm.geo_lng AS geo_lng, COALESCE(pm.address, '') AS geo_address FROM project_master pm ORDER BY pm.project_id;").ToList();
                }
                catch (Exception ex2)
                {
                    AppLogger.Warn($"[ScheduleManager.Roster] project geo columns skipped: {ex2.Message}");
                    projRows = db.Query<dynamic>($"SELECT {projCols} FROM project_master pm ORDER BY pm.project_id;").ToList();
                }
            }
            foreach (var r in projRows)
            {
                double? geoLat = null, geoLng = null;
                string geoAddress = string.Empty;
                if (r is IDictionary<string, object?> rd)
                {
                    if (rd.TryGetValue("geo_lat", out var gl) && gl is not (null or DBNull)) geoLat = Convert.ToDouble(gl, CultureInfo.InvariantCulture);
                    if (rd.TryGetValue("geo_lng", out var gg) && gg is not (null or DBNull)) geoLng = Convert.ToDouble(gg, CultureInfo.InvariantCulture);
                    if (rd.TryGetValue("geo_address", out var ga) && ga is not (null or DBNull)) geoAddress = Convert.ToString(ga)?.Trim() ?? string.Empty;
                }
                string? companyName = r.company_name;
                string? scheduleModeText = r.schedule_mode;
                string id = ((string)r.project_id).Trim().ToUpperInvariant();
                string? name = r.project_name;
                string? types = r.project_type;
                string? statusText = r.status;
                string? categoryText = r.category;
                object? start = r.start_date;
                object? target = r.target_end_date;
                object? actual = r.actual_end_date;
                object? premixRaw = r.premix_holes;
                int premix = premixRaw is null or DBNull ? 0 : Math.Max(0, Convert.ToInt32(premixRaw));
                var pc = Enum.TryParse<ProjectCategory>(categoryText, true, out var parsedCategory) ? parsedCategory : ProjectCategory.None;
                _projects.Add(new ProjectInfo(
                    id, name?.Trim() ?? string.Empty, ParseProjectTypes(types),
                    Enum.TryParse<ProjectStatus>(statusText, true, out var ps) ? ps : ProjectStatus.None,
                    pc,
                    ToDate(start) ?? DateOnly.MinValue, ToDate(target) ?? DateOnly.MaxValue, ToDate(actual), premix,
                    companyName?.Trim() ?? string.Empty,
                    Enum.TryParse<ProjectScheduleMode>(scheduleModeText, true, out var psm) ? psm : ProjectScheduleMode.Off,
                    geoLat, geoLng, geoAddress));
            }

            _checkInSites = new List<CheckInSite>();
            _defaultProjectRadiusMeters = 250;
            try
            {
                _checkInSites = ServerDispatcher.FetchCheckInSites().Where(s => s.IsActive).ToList();
                int radius = ServerDispatcher.FetchCheckInGeofenceSettings().DefaultProjectRadiusMeters;
                if (radius >= 10) _defaultProjectRadiusMeters = radius;
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleManager.Roster] check-in sites load skipped: {ex.Message}"); }

            _dispatchRules = new List<DailyDispatchRule>();
            try
            {
                ServerDispatcher.EnsureScheduleSchema();
                foreach (var r in db.Query<dynamic>(
                    "SELECT dispatch_order, company_id, company_name, category, shift, default_team, active, dispatch_type, updated_at FROM daily_dispatch_templates ORDER BY dispatch_order, company_name;"))
                {
                    object? cid = r.company_id;
                    string? cat = r.category;
                    string? shiftText = r.shift;
                    object? updated = r.updated_at;
                    string? dispatchTypeText = r.dispatch_type;
                    _dispatchRules.Add(new DailyDispatchRule
                    {
                        DispatchOrder = Convert.ToInt32(r.dispatch_order),
                        CompanyID = cid is null or DBNull ? 0 : Convert.ToInt64(cid),
                        CompanyName = ((string?)r.company_name)?.Trim() ?? string.Empty,
                        Category = string.Equals(dispatchTypeText?.Trim(), "Duty", StringComparison.OrdinalIgnoreCase)
                            ? DailyDispatchCategory.Duty
                            : (Enum.TryParse<DailyDispatchCategory>(cat, true, out var gc) ? gc : DailyDispatchCategory.iJob),
                        Shift = Enum.TryParse<Shifts>(shiftText, true, out var sh) ? sh : Shifts.Morning,
                        DefaultTeam = ((string?)r.default_team)?.Trim() ?? string.Empty,
                        Active = (bool)r.active,
                        ServerUpdatedAt = updated is DateTime dt ? dt : null
                    });
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleManager.Roster] daily_dispatch_templates load skipped: {ex.Message}"); }

            _predictedHomeStores = new Dictionary<long, string>();
            try
            {
                foreach (var (staffId, counts) in ServerDispatcher.FetchRecentStoreCheckInCounts(30))
                {
                    if (counts.PjCount == counts.KlangCount) continue;
                    _predictedHomeStores[staffId] = counts.PjCount > counts.KlangCount
                        ? StoreStaging.StorPjProjectId : StoreStaging.StorKlangProjectId;
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleManager.Roster] store prediction skipped: {ex.Message}"); }
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsOffline)
            {
                AppLogger.Warn($"[ScheduleManager.Roster] OFFLINE MODE, using local snapshots: {ex.Message}");
                LoadRosterFromSnapshots();
            }
            else
            {
                // Online + SQL error: never mix in offline data.
                AppLogger.Error("[ScheduleManager.Roster] Server query failed while online; roster left empty", ex);
                _attendanceStaff = new List<StaffInfo>();
                _vehicles = new List<VehicleInfo>();
                _projects = new List<ProjectInfo>();
            }
        }

        _staff = _attendanceStaff.Where(s => IsFieldDepartment(s.Department)).ToList();
        _adminStaff = _attendanceStaff.Where(s => IsAdminDepartment(s.Department)).ToList();
        (_attendanceByName, _attendanceAllByName) = BuildNameIndexes(_attendanceStaff);
        _attendanceById = _attendanceStaff.GroupBy(s => s.Id).ToDictionary(g => g.Key, g => g.First());
        (_staffByName, _staffAllByName) = BuildNameIndexes(_staff);
        _staffById = _staff.GroupBy(s => s.Id).ToDictionary(g => g.Key, g => g.First());
        _vehicleByPlate = _vehicles.GroupBy(v => v.Plate, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        _projectById = _projects.GroupBy(p => p.Id, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        _loadedAt = DateTime.UtcNow;
    }

    private static void LoadRosterFromSnapshots()
    {
        _attendanceStaff = (OfflineSnapshot.Load<List<StaffRecord>>() ?? new())
            .Where(s => s.StaffID > 0 && IsAttendanceDepartment(s.StaffDetails.Department))
            .Select(s => MakeStaff(
                s.StaffID, s.StaffDetails.StaffName, s.StaffDetails.PreferredShortName, s.StaffDetails.ContractStatus.ToString(),
                s.StaffDetails.JoinDate, s.StaffDetails.ResignDate, s.StaffDetails.Department,
                s.StaffDetails.StaffShortName, s.StaffDetails.Nickname))
            .ToList();
        _vehicles = (OfflineSnapshot.Load<List<VehicleRecord>>() ?? new())
            .Where(v => !string.IsNullOrWhiteSpace(v.VehiclePlate))
            .Select(v => new VehicleInfo(
                v.VehiclePlate.Trim().ToUpperInvariant(), v.VehicleDetail.Type, v.VehicleDetail.CurrentOdometer ?? 0m, v.VehicleStatus,
                NullIfUnset(v.VehicleDetail.BoughtDate), NullIfUnset(v.VehicleDetail.SoldDate),
                NullIfUnset(v.VehicleDetail.RoadTaxExpiry), NullIfUnset(v.VehicleDetail.InspectionExpiry),
                v.RoadTaxes.Select(x => new VehicleRenewalSpan(NullIfUnset(x.RenewDate), x.ExpiryDate, x.Status.ToString())).ToList(),
                v.Inspections.Where(x => NullIfUnset(x.ScheduleDateIn) != null && NullIfUnset(x.DateOut) != null)
                    .Select(x => new VehicleInspectionSpan(x.ScheduleDateIn, x.DateOut, x.Status)).ToList(),
                v.Insurances.Select(x => new VehicleRenewalSpan(NullIfUnset(x.RenewDate), x.ExpiryDate, x.Status.ToString())).ToList(),
                v.Permits.Select(x => new VehicleRenewalSpan(NullIfUnset(x.RenewDate), x.ExpiryDate, x.Status.ToString())).ToList(),
                v.Maintenances.Select(x => new VehicleMaintenanceSpan(x.DateIn, NullIfUnset(x.DateCompleted), x.MaintenanceStatus)).ToList()))
            .ToList();
        _projects = (OfflineSnapshot.Load<List<ProjectRecord>>() ?? new())
            .Where(p => !string.IsNullOrWhiteSpace(p.ProjectCode))
            .Select(p => new ProjectInfo(
                p.ProjectCode.Trim().ToUpperInvariant(),
                (p.ProjectDetails.ProjectName ?? string.Empty).Trim(),
                p.ProjectDetails.ProjectType.Where(t => t != ProjectType.None).ToList(),
                p.ProjectDetails.Status, p.Category,
                p.ProjectDetails.StartDate, p.ProjectDetails.TargetEndDate, p.ProjectDetails.ActualEndDate,
                Math.Max(0, p.ProjectDetails.PremixHoles ?? 0),
                (p.ProjectDetails.CompanyName ?? string.Empty).Trim(),
                p.ProjectDetails.ScheduleMode))
            .ToList();
        _dispatchRules = ((OfflineSnapshot.Load<ScheduleRecord>()?.DailyDispatchRules) ?? new List<DailyDispatchRule>())
            .Where(r => !string.IsNullOrWhiteSpace(r.CompanyName))
            .OrderBy(r => r.DispatchOrder).ThenBy(r => r.CompanyName, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    private static DateOnly? NullIfUnset(DateOnly? d) => d is { Year: <= 1900 } ? null : d;

    private static Dictionary<string, List<VehicleRenewalSpan>> LoadRenewals(PostgreSqlService db, string sql, string startColumn, string table)
    {
        var map = new Dictionary<string, List<VehicleRenewalSpan>>(StringComparer.OrdinalIgnoreCase);
        try
        {
            foreach (IDictionary<string, object?> r in db.Query<dynamic>(sql))
            {
                string key = Convert.ToString(r["vehicle_plate"])?.Trim().ToUpperInvariant() ?? string.Empty;
                var expiry = NullIfUnset(ToDate(r["expiry_date"]));
                if (key.Length == 0 || expiry == null) continue;
                var start = NullIfUnset(ToDate(r[startColumn]));
                if (!map.TryGetValue(key, out var list)) map[key] = list = new();
                list.Add(new VehicleRenewalSpan(start, expiry.Value, Convert.ToString(r["status"]) ?? string.Empty));
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager.Roster] {table} load skipped: {ex.Message}"); }
        return map;
    }

    /// <summary>Is the vehicle usable on <paramref name="date"/>? Checks status, ownership, maintenance and document validity.</summary>
    internal static VehicleEvaluation EvaluateVehicleOn(VehicleInfo v, DateOnly date)
    {
        var issues = new List<(string Short, string Detail)>();
        const string F = "dd/MM/yyyy";
        var ic = CultureInfo.InvariantCulture;
        var today = DateOnly.FromDateTime(DateTime.Today);

        if (v.BoughtDate.HasValue && v.BoughtDate.Value > date)
            issues.Add(("not yet owned", $"Not yet owned (bought {v.BoughtDate.Value.ToString(F, ic)})"));

        if (v.SoldDate.HasValue && date > v.SoldDate.Value)
            issues.Add(("decommissioned", $"Decommissioned (sold on {v.SoldDate.Value.ToString(F, ic)})"));
        else if (!v.SoldDate.HasValue && v.Status == VehicleStatus.Decommissioned)
            issues.Add(("decommissioned", "Vehicle is Decommissioned"));

        if (v.Status == VehicleStatus.Suspended) issues.Add(("suspended", "Vehicle is Suspended"));
        if (v.Status == VehicleStatus.Reserved) issues.Add(("reserved", "Vehicle is Reserved"));
        if (v.Status == VehicleStatus.Pending_Document) issues.Add(("pending_doc", "Vehicle is Pending Document (missing VOC / Geran)"));

        var shop = v.Maintenances.FirstOrDefault(m => m.Status != MaintenanceStatus.Cancelled &&
            ((m.DateCompleted.HasValue && m.DateIn <= date && date <= m.DateCompleted.Value) ||
             (!m.DateCompleted.HasValue && m.Status == MaintenanceStatus.In_Progress && m.DateIn <= date)));
        if (shop != null)
            issues.Add(("in shop", shop.DateCompleted.HasValue
                ? $"In shop ({shop.DateIn.ToString(F, ic)} – {shop.DateCompleted.Value.ToString(F, ic)})"
                : $"In shop since {shop.DateIn.ToString(F, ic)}"));
        else if (v.Status == VehicleStatus.In_Shop && date >= today)
            issues.Add(("in shop", "Vehicle is In Shop"));

        int docIssues = 0;
        void CheckDocument(string docName, IReadOnlyList<VehicleRenewalSpan> spans, DateOnly? masterFallbackExpiry)
        {
            var valid = spans.Where(s => !s.Status.Equals("Cancelled", StringComparison.OrdinalIgnoreCase)
                                      && !s.Status.Equals("Failed", StringComparison.OrdinalIgnoreCase)).ToList();
            if (valid.Count > 0)
            {
                if (valid.Any(s => (s.StartDate == null || s.StartDate.Value <= date) && date <= s.ExpiryDate)) return;
                var past = valid.Where(s => s.ExpiryDate < date).ToList();
                if (past.Count > 0)
                {
                    var latest = past.MaxBy(s => s.ExpiryDate)!;
                    issues.Add(($"{docName} expired", $"{docName} expired on {latest.ExpiryDate.ToString(F, ic)}"));
                    docIssues++;
                }
                else
                {
                    var future = valid.Where(s => s.StartDate.HasValue && s.StartDate.Value > date).ToList();
                    if (future.Count > 0)
                    {
                        var earliest = future.MinBy(s => s.StartDate!.Value)!;
                        issues.Add(($"{docName} not yet valid", $"{docName} not valid until {earliest.StartDate!.Value.ToString(F, ic)}"));
                        docIssues++;
                    }
                }
            }
            else if (masterFallbackExpiry.HasValue && masterFallbackExpiry.Value < date)
            {
                issues.Add(($"{docName} expired", $"{docName} expired on {masterFallbackExpiry.Value.ToString(F, ic)}"));
                docIssues++;
            }
        }
        CheckDocument("Road Tax", v.RoadTaxes, v.RoadTaxExpiry);
        CheckDocument("Insurance", v.Insurances, null);
        CheckDocument("Permit", v.Permits, null);

        // Expired inspection is OK; only the inspection window itself makes the vehicle unavailable.
        var insp = v.Inspections.FirstOrDefault(i => i.ScheduleDateIn <= date && date <= i.DateOut);
        if (insp != null)
            issues.Add(("in inspection", insp.ScheduleDateIn == insp.DateOut
                ? $"In inspection ({insp.ScheduleDateIn.ToString(F, ic)})"
                : $"In inspection ({insp.ScheduleDateIn.ToString(F, ic)} – {insp.DateOut.ToString(F, ic)})"));

        if (docIssues == 0 && v.Status == VehicleStatus.Expired && date >= today && !(v.InspectionExpiry.HasValue && v.InspectionExpiry.Value < today))
            issues.Add(("expired", "Vehicle status is Expired"));

        string shortNote = issues.Count == 0 ? string.Empty
            : issues.Count == 1 ? issues[0].Short
            : $"{issues[0].Short}, +{issues.Count - 1} more";
        return new VehicleEvaluation(issues.Count == 0, shortNote, issues.Select(i => i.Detail).ToList());
    }

    private static DateOnly? ToDate(object? raw) =>
        raw == null ? null : DateOnly.FromDateTime(Convert.ToDateTime(raw));

    private static StaffInfo MakeStaff(long id, string? fullName, string? shortName, string? contractStatus, DateOnly? join, DateOnly? resign, string? department,
        string? dbShortName = null, string? nickname = null)
    {
        string full = fullName?.Trim() ?? string.Empty;
        string shortN = !string.IsNullOrWhiteSpace(shortName) ? shortName.Trim() : full;
        var status = Enum.TryParse<ContractStatus>(contractStatus, true, out var parsed) ? parsed : ContractStatus.None;
        // Year <= 1900 is the "unset" sentinel used elsewhere in the app.
        if (join is { Year: <= 1900 }) join = null;
        if (resign is { Year: <= 1900 }) resign = null;
        return new StaffInfo(id, shortN, full, join, resign, status, department?.Trim() ?? string.Empty,
            dbShortName?.Trim() ?? string.Empty, nickname?.Trim() ?? string.Empty);
    }

    internal static List<ProjectType> ParseProjectTypes(string? csv) =>
        (csv ?? string.Empty)
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(t => Enum.TryParse<ProjectType>(t, true, out var pt) ? pt : ProjectType.None)
            .Where(t => t != ProjectType.None)
            .Distinct()
            .ToList();
}
