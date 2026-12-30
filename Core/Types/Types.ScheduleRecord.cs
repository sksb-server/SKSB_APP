namespace SKSB_App.Core.Types;

using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Types.Attributes;

// =========================================================================
// 1. SCHEDULE & ATTENDANCE ENUMS (Auto-discovered into 'Lookups' sheet)
// =========================================================================

public enum Shifts
{
    Morning,
    Afternoon,
    Night,
    None
}

public enum AttendanceStatus
{
    Presence,
    Late,
    NightShift,
    Annual_Leave,
    Medical_Leave,
    Unpaid_Leave,
    Hospitalization_Leave,
    Maternity_Leave,
    Time_Off,
    On_Leave,
    Unavailable,
    Absence,
    None
}

/// <summary>Maps SQL Payroll <c>LV_APP.LEAVETYPE</c> codes onto the leave values of <see cref="AttendanceStatus"/>.</summary>
public static class PayrollLeaveMapper
{
    /// <summary>Alias of <see cref="MapLeaveType"/>.</summary>
    public static AttendanceStatus MapStatus(string? leaveType) => MapLeaveType(leaveType);

    /// <summary>
    /// Accepts both raw SQL Payroll codes ("AL", "MC", "UL", ...) and <see cref="AttendanceStatus"/> leave names
    /// ("Annual_Leave", "Medical_Leave", ...) as stored by Staff Manager in <c>staff_leaves</c>.
    /// </summary>
    public static AttendanceStatus MapLeaveType(string? leaveType)
    {
        string raw = (leaveType ?? string.Empty).Trim();
        if (raw.Length > 0 && !char.IsDigit(raw[0]) && raw[0] != '-' &&
            Enum.TryParse<AttendanceStatus>(raw, ignoreCase: true, out var named) && IsLeave(named))
            return named;

        string t = raw.ToUpperInvariant();
        return t switch
        {
            "" => AttendanceStatus.None,
            "AL" => AttendanceStatus.Annual_Leave,
            "MC" => AttendanceStatus.Medical_Leave,
            "UL" or "UL (X)" => AttendanceStatus.Unpaid_Leave,
            "HOSPITALIZATION LEAV" or "HL" => AttendanceStatus.Hospitalization_Leave,
            "BERSALIN" => AttendanceStatus.Maternity_Leave,
            "T/O" => AttendanceStatus.Time_Off,
            _ => AttendanceStatus.On_Leave
        };
    }

    /// <summary>True for every leave status (un-punched staff on approved leave, never "Absence").</summary>
    public static bool IsLeave(AttendanceStatus status) => status is
        AttendanceStatus.Annual_Leave or AttendanceStatus.Medical_Leave or AttendanceStatus.Unpaid_Leave or
        AttendanceStatus.Hospitalization_Leave or AttendanceStatus.Maternity_Leave or AttendanceStatus.Time_Off or
        AttendanceStatus.On_Leave;
}

/// <summary>One staff leave day mirrored from SQL Payroll <c>LV_APP</c> (cached in PostgreSQL <c>staff_leaves</c>).</summary>
public record StaffLeaveEntry
{
    public long DocKey { get; set; }
    public long StaffID { get; set; }
    public DateOnly LeaveDate { get; set; }
    public string LeaveType { get; set; } = string.Empty;
    public decimal LeaveDay { get; set; } = 1m;
    public string Description { get; set; } = string.Empty;
    public AttendanceStatus MappedStatus { get; set; } = AttendanceStatus.On_Leave;
}

public enum AttendanceEntryType
{
    CheckIn,
    CheckOut
}

public enum AttendanceSource
{
    Thumbprint,
    Manual,
    SKSB_App,
    WhatsApp,
    Telegram,
    Admin
}

public enum Days
{
    None,
    Monday,
    Tuesday,
    Wednesday,
    Thursday,
    Friday,
    Saturday,
    Sunday
}

// =========================================================================
// 2. ROOT SCHEDULE AGGREGATE (one working date + the global reference tables)
// =========================================================================

public record ScheduleRecord
{
    /// <summary>The working date the date-scoped collections below belong to.</summary>
    public DateOnly DailyScheduleDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    /// <summary>
    /// Day Start Time for <see cref="DailyScheduleDate"/> (Daily Attendances C2). Default 06:00. Working-day boundary:
    /// punches before this time belong to the previous working day (night shifts).
    /// </summary>
    public TimeOnly DayStartTime { get; set; } = new(6, 0);

    /// <summary>Day Start Time for <see cref="DailyScheduleDate"/> + 1 (end boundary of this working day). Default 06:00.</summary>
    public TimeOnly NextDayStartTime { get; set; } = new(6, 0);

    /// <summary>Late Checked In Cut Off Time for <see cref="DailyScheduleDate"/> (Daily Attendances D2). Default 10:30.</summary>
    public TimeOnly LateCutOffTime { get; set; } = new(10, 30);

    /// <summary>OT Start Time for <see cref="DailyScheduleDate"/> (Daily Attendances E2). Default 18:00.</summary>
    public TimeOnly OTStartTime { get; set; } = new(18, 0);

    /// <summary>Day / Night dispatch board slots (8 per band) for <see cref="DailyScheduleDate"/>.</summary>
    public List<DailyProjectSchedule> Projects { get; set; } = new();

    /// <summary>
    /// Auto-scheduled project IDs the user removed from the board for <see cref="DailyScheduleDate"/> ("✕ Remove Slot");
    /// they are not auto-populated again for this date until re-added.
    /// </summary>
    public List<string> DismissedProjects { get; set; } = new();

    /// <summary>Per-worker rollup for <see cref="DailyScheduleDate"/>.</summary>
    public List<DailyWorkerAttendance> WorkerAttendance { get; set; } = new();

    /// <summary>Append-only punch log for <see cref="DailyScheduleDate"/>.</summary>
    public List<AttendanceEntry> AttendanceEntries { get; set; } = new();

    /// <summary>
    /// Save-time delta of <see cref="AttendanceEntries"/>. When non-null, <c>ServerDispatcher.PersistSchedule</c> only
    /// upserts these new/modified entries; when null (e.g. an offline pending upload), it upserts all
    /// <see cref="AttendanceEntries"/>.
    /// </summary>
    [JsonIgnore]
    public List<AttendanceEntry>? ModifiedAttendanceEntries { get; set; }

    /// <summary>
    /// Concurrency token for the date-scoped board: MAX(<c>updated_at</c>) across <c>daily_schedule_settings</c>,
    /// <c>daily_project_schedules</c> and <c>daily_attendances</c> for <see cref="DailyScheduleDate"/> (null = no rows).
    /// </summary>
    [JsonIgnore]
    public DateTime? BoardServerUpdatedAt { get; set; }

    /// <summary>Public holiday flag for <see cref="DailyScheduleDate"/> (PostgreSQL <c>public_holidays</c>, maintained on the Public Holidays sheet).</summary>
    public bool IsHoliday { get; set; }

    /// <summary>Description of the public holiday from <c>public_holidays</c> (empty when not a holiday).</summary>
    public string HolidayDescription { get; set; } = string.Empty;

    /// <summary>Approved leave days on <see cref="DailyScheduleDate"/> (SQL Payroll LV_APP; read-only).</summary>
    public List<StaffLeaveEntry> Leaves { get; set; } = new();

    public List<WorkerPreference> Preferences { get; set; } = new();
    public List<TeamRecord> Teams { get; set; } = new();
    public List<ScheduleSkillRecord> Skills { get; set; } = new();
    public List<ProjectSkillRequirement> ProjectSkillRequirements { get; set; } = new();

    /// <summary>Global Daily Dispatch templates (optional "Daily Dispatch" sheet; <c>daily_dispatch_templates</c>).</summary>
    public List<DailyDispatchRule> DailyDispatchRules { get; set; } = new();

    /// <summary>Company public holidays (optional "Public Holidays" sheet; <c>public_holidays</c>).</summary>
    public List<PublicHolidayRecord> PublicHolidays { get; set; } = new();

    /// <summary>Daily 8–9 AM Telegram work confirmations for <see cref="DailyScheduleDate"/> (<c>daily_work_confirmations</c>; read-only).</summary>
    public List<DailyWorkConfirmation> WorkConfirmations { get; set; } = new();

    /// <summary>True when the workbook contains the optional "Public Holidays" sheet (prevents older templates from wiping <c>public_holidays</c> on save).</summary>
    [JsonIgnore]
    public bool HasPublicHolidaysSheet { get; set; }
}

public enum WorkConfirmStatus { Pending, Confirmed, Declined, Missed }

/// <summary>Read-only daily work confirmation (optional "WorkConfirmationsTable"; server-owned by the Telegram bot).</summary>
[TablePolicy(PrimaryKeyHeader = "Staff ID")]
[ExcelTable("WorkConfirmationsTable")]
public record DailyWorkConfirmation
{
    [ExcelColumn("Date")]
    [ColumnFormat(ColumnFormatKind.Date, ZeroBehavior.Blank)]
    public DateOnly ScheduleDate { get; set; }

    [ExcelColumn("Staff ID")]
    public long StaffID { get; set; }

    [JsonIgnore]
    [ExcelColumn("Staff Name")]
    public string StaffName { get; set; } = string.Empty;

    [ExcelColumn("Status")]
    public WorkConfirmStatus Status { get; set; } = WorkConfirmStatus.Pending;

    [ExcelColumn("Prompted At")]
    public DateTime? PromptedAt { get; set; }

    [ExcelColumn("Responded At")]
    public DateTime? RespondedAt { get; set; }

    [ExcelColumn("Replaced By Staff ID")]
    public long? ReplacedByStaffID { get; set; }

    [JsonIgnore]
    [ExcelColumn("Replaced By")]
    public string ReplacedByStaffName { get; set; } = string.Empty;

    [ExcelColumn("Editor Notified At")]
    public DateTime? EditorNotifiedAt { get; set; }
}

[TablePolicy(PrimaryKeyHeader = "Holiday Date")]
[ExcelTable("PublicHolidaysTable")]
public record PublicHolidayRecord
{
    [ExcelColumn("Holiday Date", isRequired: true)]
    [ColumnRule(IsRequired = true)]
    [ColumnFormat(ColumnFormatKind.Date, ZeroBehavior.Blank)]
    public DateOnly HolidayDate { get; set; }

    [ExcelColumn("Description", isRequired: true)]
    [ColumnRule(IsRequired = true)]
    public string Description { get; set; } = string.Empty;
}

// =========================================================================
// 3. ATTENDANCE ENTRIES ("AttendanceEntriesTable") - APPEND-ONLY EVENT LOG
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, FileRole = FileAttachmentRole.ProofOnly, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("AttendanceEntriesTable")]
public record AttendanceEntry : IReviewableRow
{
    /// <summary>Database surrogate key; never shown in Excel.</summary>
    public long EntryId { get; set; }

    [ExcelColumn("Date", isRequired: true)]
    [ColumnRule(IsRequired = true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly Date { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Time", isRequired: true)]
    [ColumnRule(IsRequired = true)]
    [ColumnFormat(ColumnFormatKind.Time, ZeroBehavior.Blank)]
    public TimeOnly Time { get; set; } = TimeOnly.MinValue;

    [ExcelColumn("Staff ID", isRequired: true)]
    [ColumnRule("StaffIDList", IsRequired = true, IsWarningOnly = true)]
    [ColumnSync("Staff Name", "StaffIDList", "StaffNameList")]
    [ColumnFormat(ColumnFormatKind.Id, zero: ZeroBehavior.Blank)]
    public long StaffID { get; set; }

    [JsonIgnore]
    [ExcelColumn("Staff Name")]
    [ColumnRule("StaffNameList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff ID", "StaffNameList", "StaffIDList")]
    public string StaffName { get; set; } = string.Empty;

    public const string DefaultThumbprintLocation = "15, Jalan 51/215, Seksyen 51, 46050 Petaling Jaya, Selangor";

    /// <summary>Read-only in Excel (reverted by ScheduleManager.Events); populated from the server / proof metadata.</summary>
    [ExcelColumn("Check-In Location")]
    [ColumnRule(IsRequired = false)]
    public string CheckInLocation { get; set; } = string.Empty;

    [ExcelColumn("Project ID")]
    [ColumnRule("ProjectIDList", IsRequired = false, IsWarningOnly = true)]
    public string ProjectID { get; set; } = string.Empty;

    [ExcelColumn("Entry Type", isRequired: true)]
    [ColumnRule("AttendanceEntryTypeList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "CheckIn")]
    public AttendanceEntryType EntryType { get; set; } = AttendanceEntryType.CheckIn;

    [ExcelColumn("Source", isRequired: true)]
    [ColumnRule("AttendanceSourceList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Manual")]
    public AttendanceSource Source { get; set; } = AttendanceSource.Manual;

    [ExcelColumn("Override Reason")]
    [ColumnRule(IsRequired = false)]
    public string OverrideReason { get; set; } = string.Empty;

    private ReviewStatus _reviewStatus = ReviewStatus.Approved;

    /// <summary>Unified review state. Thumbprint rows are always <see cref="ReviewStatus.Approved"/> (auto-approved).</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus
    {
        get => ReviewPolicy.IsAutoApprovedSource(Source) ? ReviewStatus.Approved : _reviewStatus;
        set => _reviewStatus = ReviewPolicy.Normalize(value, ReviewMode.ApprovableRejectable, ReviewPolicy.IsAutoApprovedSource(Source));
    }

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    /// <summary>Legacy compat (DMZ_Bots <c>is_approved</c>): true only when <see cref="ReviewStatus"/> is Approved.</summary>
    [JsonIgnore]
    public bool IsApproved
    {
        get => ReviewStatus == ReviewStatus.Approved;
        set => ReviewStatus = value ? ReviewStatus.Approved : (ReviewStatus == ReviewStatus.Rejected ? ReviewStatus.Rejected : ReviewStatus.Pending_Review);
    }

    [ExcelColumn("Photo / Proof", aliases: new[] { "WhatsApp Picture" })]
    [ColumnRule(IsRequired = false)]
    public string WhatsAppPicture { get; set; } = string.Empty;

    /// <summary>Raw <c>proof_metadata</c> JSONB text written by the Telegram bot (no Excel column; kept in JSON snapshots).</summary>
    public string? ProofMetadataJson { get; set; }

    /// <summary>Display location: stored value, else Thumbprint default, else derived from Telegram proof metadata.</summary>
    public static string ResolveDisplayLocation(AttendanceSource source, string? storedLocation, string? proofMetadataJson)
    {
        if (!string.IsNullOrWhiteSpace(storedLocation)) return storedLocation.Trim();
        if (source == AttendanceSource.Thumbprint) return DefaultThumbprintLocation;

        var eval = AttendanceProofMetadata.TryParse(proofMetadataJson)?.Eval;
        if (eval == null) return string.Empty;

        if (!string.IsNullOrWhiteSpace(eval.ProjectAddress)) return eval.ProjectAddress.Trim();
        bool hasSite = !string.IsNullOrWhiteSpace(eval.NearestSiteName);
        if (hasSite && !eval.HasGpsException()) return eval.NearestSiteName!.Trim();
        if (eval.GpsLat.HasValue && eval.GpsLng.HasValue)
        {
            string coords = string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{eval.GpsLat.Value:F5}, {eval.GpsLng.Value:F5}");
            return hasSite ? $"{eval.NearestSiteName!.Trim()} ({coords})" : coords;
        }
        return string.Empty;
    }
}

/// <summary>Parsed <see cref="AttendanceEntry.ProofMetadataJson"/>.</summary>
public sealed class AttendanceProofMetadata
{
    [JsonPropertyName("photo_key")] public string? PhotoKey { get; set; }
    [JsonPropertyName("telegram_user_id")] public long? TelegramUserId { get; set; }
    [JsonPropertyName("photo_keys")] public List<string>? PhotoKeys { get; set; }
    [JsonPropertyName("extra_photo_keys")] public List<string>? ExtraPhotoKeys { get; set; }
    [JsonPropertyName("photos")] public List<AttendanceProofPhoto>? Photos { get; set; }
    [JsonPropertyName("eval")] public AttendanceProofEval? Eval { get; set; }

    public static AttendanceProofMetadata? TryParse(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return null;
        try { return JsonSerializer.Deserialize<AttendanceProofMetadata>(json); }
        catch { return null; }
    }

    /// <summary>All proof photos in order (Photos, PhotoKey, ExtraPhotoKeys, PhotoKeys, fallback), de-duplicated by normalized key.</summary>
    public List<AttendanceProofPhoto> GetAllPhotos(string? primaryFallbackKey)
    {
        var result = new List<AttendanceProofPhoto>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void Add(AttendanceProofPhoto p)
        {
            if (string.IsNullOrWhiteSpace(p.PhotoKey)) return;
            string norm = p.PhotoKey.Trim().Replace('\\', '/').TrimStart('/');
            if (norm.Length == 0 || !seen.Add(norm)) return;
            result.Add(p);
        }

        if (Photos != null) foreach (var p in Photos) if (p != null) Add(p);
        if (!string.IsNullOrWhiteSpace(PhotoKey)) Add(new AttendanceProofPhoto { PhotoKey = PhotoKey });
        if (ExtraPhotoKeys != null) foreach (var k in ExtraPhotoKeys) Add(new AttendanceProofPhoto { PhotoKey = k });
        if (PhotoKeys != null) foreach (var k in PhotoKeys) Add(new AttendanceProofPhoto { PhotoKey = k });
        if (!string.IsNullOrWhiteSpace(primaryFallbackKey))
        {
            foreach (var k in primaryFallbackKey.Split(new[] { '|', ';', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                Add(new AttendanceProofPhoto { PhotoKey = k });
        }
        return result;
    }
}

public sealed class AttendanceProofPhoto
{
    [JsonPropertyName("photo_key")] public string? PhotoKey { get; set; }
    [JsonPropertyName("caption")] public string? Caption { get; set; }
    [JsonPropertyName("quality_ok")] public bool? QualityOk { get; set; }
    [JsonPropertyName("reason")] public string? Reason { get; set; }
}

public enum CheckInSiteType { Office, Yard, Store, Workshop, Other }

public record CheckInSite
{
    public long SiteId { get; set; }
    public string SiteName { get; set; } = string.Empty;
    public CheckInSiteType SiteType { get; set; } = CheckInSiteType.Office;
    public double Latitude { get; set; }
    public double Longitude { get; set; }
    public int RadiusMeters { get; set; } = 150;
    public bool IsActive { get; set; } = true;
    public string Remarks { get; set; } = string.Empty;
    public DateTime? UpdatedAt { get; set; }
}

public record CheckInGeofenceSettings
{
    public int DefaultProjectRadiusMeters { get; set; } = 250;
    public int MaxGpsAccuracyMeters { get; set; } = 100;
    public DateTime? UpdatedAt { get; set; }
}

public sealed class AttendanceProofEval
{
    [JsonPropertyName("quality_ok")] public bool? QualityOk { get; set; }
    [JsonPropertyName("face_match_score")] public double? FaceMatchScore { get; set; }
    [JsonPropertyName("spoof_passed")] public bool? SpoofPassed { get; set; }
    [JsonPropertyName("scene_label")] public string? SceneLabel { get; set; }
    [JsonPropertyName("scene_reason")] public string? SceneReason { get; set; }
    [JsonPropertyName("enough_data")] public bool? EnoughData { get; set; }
    [JsonPropertyName("detected_issues")] public List<string>? DetectedIssues { get; set; }
    [JsonPropertyName("soft_flags")] public List<string>? SoftFlags { get; set; }
    [JsonPropertyName("gps_lat")] public double? GpsLat { get; set; }
    [JsonPropertyName("gps_lng")] public double? GpsLng { get; set; }
    [JsonPropertyName("gps_status")] public string? GpsStatus { get; set; }
    [JsonPropertyName("gps_accuracy_m")] public double? GpsAccuracyMeters { get; set; }
    [JsonPropertyName("nearest_site_name")] public string? NearestSiteName { get; set; }
    [JsonPropertyName("distance_m")] public double? DistanceMeters { get; set; }
    [JsonPropertyName("allowed_radius_m")] public int? AllowedRadiusMeters { get; set; }
    [JsonPropertyName("project_address")] public string? ProjectAddress { get; set; }
    [JsonPropertyName("exception_reason")] public string? ExceptionReason { get; set; }
    [JsonPropertyName("matched_project_id")] public string? MatchedProjectId { get; set; }
    [JsonPropertyName("matched_project_distance_m")] public double? MatchedProjectDistanceMeters { get; set; }

    public bool HasGpsException()
    {
        string s = (GpsStatus ?? string.Empty).Trim();
        bool verified = s.Equals("GPS: Verified", StringComparison.OrdinalIgnoreCase);
        if (s.Length > 0
            && !verified
            && !s.Equals("ok", StringComparison.OrdinalIgnoreCase)
            && !s.Equals("inside_geofence", StringComparison.OrdinalIgnoreCase)
            && !s.Equals("passed", StringComparison.OrdinalIgnoreCase)) return true;

        if (SoftFlags == null) return false;
        return SoftFlags.Any(f => f != null
            && (f.Contains("gps", StringComparison.OrdinalIgnoreCase)
                || f.Contains("geofence", StringComparison.OrdinalIgnoreCase)
                || f.Contains("location", StringComparison.OrdinalIgnoreCase))
            // A verified GPS status overrides generic GPS soft flags; only explicit warnings still count.
            && (!verified || f.Contains("warn", StringComparison.OrdinalIgnoreCase)
                || f.Contains("outside", StringComparison.OrdinalIgnoreCase)
                || f.Contains("mismatch", StringComparison.OrdinalIgnoreCase)));
    }
}

// =========================================================================
// 4. DAILY WORKER ATTENDANCE ("DailyAttendanceTable") - ONE ROW PER WORKER PER DAY
// =========================================================================

[ColumnOrigin(DataOriginKind.Derived, Detail = "Attendance rollup", AllowManualOverride = false)]
[TablePolicy(IsPersisted = false)]
[ExcelTable("DailyAttendanceTable")]
public record DailyWorkerAttendance
{
    public DateOnly DailyScheduleDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Staff ID", isRequired: true)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Id, zero: ZeroBehavior.Blank)]
    public long StaffID { get; set; }

    [JsonIgnore]
    [ExcelColumn("Staff Name")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string StaffName { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Department")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string Department { get; set; } = string.Empty;

    [ExcelColumn("Status")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public AttendanceStatus AttendanceStatus { get; set; } = AttendanceStatus.Absence;

    [ExcelColumn("Clock-In Time")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Time, ZeroBehavior.Blank)]
    public TimeOnly? ClockInTime { get; set; }

    [ExcelColumn("Clock-Out Time")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Time, ZeroBehavior.Blank)]
    public TimeOnly? ClockOutTime { get; set; }

    /// <summary>Distinct projects checked into that day, comma-separated (e.g. <c>PROJ-A, PROJ-B</c>), derived strictly from Attendance Entries.</summary>
    [ExcelColumn("Project Check-Ins")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ProjectCheckIns { get; set; } = string.Empty;

    /// <summary>
    /// Projects the worker is planned on, comma-separated: on-board slots listing the worker, plus projects whose slot was
    /// removed from the board (kept so re-adding the project restores its workers; shown in grey).
    /// </summary>
    [ExcelColumn("Planned Projects")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string PlannedProjects { get; set; } = string.Empty;

    /// <summary>Distinct projects worked that day (derived from <see cref="ProjectCheckIns"/>; not an Excel column).</summary>
    public List<string> ProjectsDone { get; set; } = new();

    [ExcelColumn("Regular Shift")]
    [ColumnRule(IsRequired = false, AllowNonNegativeZero = true, RoundDownStep = 0.5, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Shifts)]
    public decimal RegularShift { get; set; }

    /// <summary>+0.5 per distinct project beyond two: <c>Math.Max(0, distinctProjects - 2) * 0.5</c>.</summary>
    [ExcelColumn("Additional Shifts")]
    [ColumnRule(IsRequired = false, AllowNonNegativeZero = true, RoundDownStep = 0.5, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Shifts)]
    public decimal AdditionalShifts { get; set; }

    [ExcelColumn("OT Hours")]
    [ColumnRule(IsRequired = false, AllowNonNegativeZero = true, RoundDownStep = 0.5, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Hours)]
    public decimal OTHours { get; set; }

    /// <summary>+1.0 per premix hole fixed by the worker's slots that day.</summary>
    [ExcelColumn("Additional OT Hours")]
    [ColumnRule(IsRequired = false, AllowNonNegativeZero = true, RoundDownStep = 0.5, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Hours)]
    public decimal AdditionalOTHours { get; set; }

    [ColumnCalculate("ROUND((([Regular Shift] + [Additional Shifts]) * 8) + (([OT Hours] + [Additional OT Hours]) * 1.5), 2)")]
    [ExcelColumn("Total Flattened Hours")]
    [ColumnFormat(ColumnFormatKind.Hours)]
    public decimal TotalFlattenedHours { get; set; }

    /// <summary>Persisted for DB / JSON compatibility; no longer an Excel column (replaced by <see cref="PlannedProjects"/>).</summary>
    public bool IsAllocated { get; set; }

    // ---- UI-only display / tooltip metadata (not Excel columns, not serialized) ----

    /// <summary>Excel custom NumberFormat for the Clock-In cell (source icon + optional tag).</summary>
    [JsonIgnore]
    public string ClockInDisplayFormat { get; set; } = string.Empty;

    /// <summary>Excel custom NumberFormat for the Clock-Out cell (source icon + optional tag).</summary>
    [JsonIgnore]
    public string ClockOutDisplayFormat { get; set; } = string.Empty;

    /// <summary>True when the Clock-In time was auto-filled from a project fallback Start.</summary>
    [JsonIgnore]
    public bool ClockInIsFallback { get; set; }

    /// <summary>True when the Clock-Out time was auto-filled from a project fallback End.</summary>
    [JsonIgnore]
    public bool ClockOutIsFallback { get; set; }

    /// <summary>Equation note explaining how the Clock-In time was derived.</summary>
    [JsonIgnore]
    public string ClockInNote { get; set; } = string.Empty;

    /// <summary>Equation note explaining how the Clock-Out time was derived.</summary>
    [JsonIgnore]
    public string ClockOutNote { get; set; } = string.Empty;

    /// <summary>Equation note explaining the OT Hours math.</summary>
    [JsonIgnore]
    public string OTHoursNote { get; set; } = string.Empty;

    /// <summary>Projects checked into that day that are not on the board (Planned Projects) or are still unsaved auto-adds.</summary>
    [JsonIgnore]
    public List<string> UnscheduledCheckInProjects { get; set; } = new();
}

// =========================================================================
// 5. DAILY PROJECT SCHEDULE (board slot; not a ListObject - see ScheduleBoardMapper)
// =========================================================================

public record DailyProjectSchedule
{
    public DateOnly DailyScheduleDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    /// <summary><see cref="Shifts.Morning"/> = "Day Work" band, <see cref="Shifts.Night"/> = "Night Work" band.</summary>
    public Shifts Shift { get; set; } = Shifts.Morning;

    /// <summary>Board slot 0..7 (left to right).</summary>
    public int SlotIndex { get; set; }

    public string ProjectID { get; set; } = string.Empty;

    [JsonIgnore]
    public string ProjectName { get; set; } = string.Empty;

    /// <summary>Premix hole fixes for this project on this day (later also fed by claims data).</summary>
    public int PremixHoles { get; set; }

    public List<string> Workers { get; set; } = new();
    public List<string> Vehicles { get; set; } = new();
    public string Remarks { get; set; } = string.Empty;

    /// <summary>Manual project Start override for the day; null = auto fallback (latest worker check-in).</summary>
    public TimeOnly? ActualStartTime { get; set; }

    /// <summary>Manual project End override for the day; null = auto fallback (earliest worker exit).</summary>
    public TimeOnly? ActualEndTime { get; set; }

    /// <summary>Row 1 of the slot (Workers[0]) = Team Leader / primary Telegram contact; null when unassigned.</summary>
    public long? TeamLeaderStaffID { get; set; }

    /// <summary>Optional linked project code for Duty slots (e.g. <c>DP30</c> while <see cref="ProjectID"/> stays <c>DISPATCH:STOR PJ</c>).</summary>
    public string RefProjectID { get; set; } = string.Empty;
}

// =========================================================================
// 5b. DAILY DISPATCH TEMPLATES ("DailyDispatchTable" on optional "Daily Dispatch" sheet)
// =========================================================================

/// <summary>General project category (iJob/MWO/PVT/Other) = lazily promoted to a Draft project; Duty = daily non-project duty that stays a <c>DISPATCH:&lt;NAME&gt;</c> slot.</summary>
public enum DailyDispatchCategory { iJob, MWO, PVT, Other, Duty, None }

[TablePolicy(PrimaryKeyHeader = "Order")]
[ExcelTable("DailyDispatchTable")]
public record DailyDispatchRule
{
    [ExcelColumn("Order", isRequired: true)]
    public int DispatchOrder { get; set; } = 1;

    [ExcelColumn("Company ID", isRequired: false)]
    public long CompanyID { get; set; }

    [ExcelColumn("Company Name", isRequired: true)]
    public string CompanyName { get; set; } = string.Empty;

    [ExcelColumn("Category", isRequired: false)]
    [ColumnRule("DailyDispatchCategoryList", IsRequired = false)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "iJob")]
    public DailyDispatchCategory Category { get; set; } = DailyDispatchCategory.iJob;

    [ExcelColumn("Shift", isRequired: false)]
    public Shifts Shift { get; set; } = Shifts.Morning;

    [ExcelColumn("Default Team", isRequired: false)]
    public string DefaultTeam { get; set; } = string.Empty;

    [ExcelColumn("Active", isRequired: false)]
    public bool Active { get; set; } = true;

    [JsonIgnore]
    public bool IsDuty => Category == DailyDispatchCategory.Duty;

    /// <summary>Server <c>updated_at</c>; never written to Excel or JSON.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

/// <summary>Placeholder project IDs (<c>DISPATCH:&lt;COMPANY&gt;</c>) for unstaffed Daily Dispatch board slots.</summary>
public static class DailyDispatchTokens
{
    public const string Prefix = "DISPATCH:";

    public static bool IsPlaceholder(string? projectId) =>
        !string.IsNullOrWhiteSpace(projectId) &&
        projectId.Trim().StartsWith(Prefix, StringComparison.OrdinalIgnoreCase);

    public static string MakePlaceholder(string companyName) =>
        Prefix + (companyName ?? string.Empty).Trim().ToUpperInvariant();

    public static string ExtractCompanyName(string? projectId) =>
        IsPlaceholder(projectId) ? projectId!.Trim().Substring(Prefix.Length).Trim() : string.Empty;
}

// =========================================================================
// 6. WORKER PREFERENCE TABLE ("WorkerPreferencesTable")
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Staff ID")]
[ExcelTable("WorkerPreferencesTable")]
public record WorkerPreference
{
    [ExcelColumn("Staff ID", isRequired: true)]
    [ColumnRule("AllFieldStaffIDList", IsRequired = true, IsUnique = true)]
    [ColumnSync("Staff Name", "AllFieldStaffIDList", "AllFieldStaffNameList")]
    [ColumnFormat(ColumnFormatKind.Id, zero: ZeroBehavior.Blank)]
    public long StaffID { get; set; }

    [JsonIgnore]
    [ExcelColumn("Staff Name")]
    [ColumnRule("AllFieldStaffNameList", IsRequired = false, IsUnique = true)]
    [ColumnSync("Staff ID", "AllFieldStaffNameList", "AllFieldStaffIDList")]
    public string StaffName { get; set; } = string.Empty;

    /// <summary>Read-only: derived from the Teams sheet (TeamTable) leader / members.</summary>
    [ExcelColumn("Team")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Derived from Teams sheet (TeamTable)", AllowManualOverride = false)]
    public List<string> Team { get; set; } = new();

    /// <summary>Single dedicated role, e.g. Driver, Excavator Operator, Pipe Fitter, Foreman, General Worker.</summary>
    [ExcelColumn("Primary Skill")]
    [ColumnRule(IsRequired = false)]
    public string PrimarySkill { get; set; } = string.Empty;

    /// <summary>Read-only: derived from StaffManager's valid vehicle / skill licenses on every load.</summary>
    [ExcelColumn("Licensed Skills")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Valid staff licenses (StaffManager)", AllowManualOverride = false)]
    public List<string> LicensedSkills { get; set; } = new();

    [ExcelColumn("Other Skills")]
    [ColumnRule("OtherSkillList", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true)]
    public List<string> OtherSkills { get; set; } = new();

    [ExcelColumn("Blacklisted Skills")]
    [ColumnRule("StaffSkillList", "SkillsTable[Skills]", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true)]
    public List<string> BlacklistedSkills { get; set; } = new();

    [ExcelColumn("Preferred Vehicle Type")]
    [ColumnRule("VehicleTypeList", IsRequired = false)]
    public VehicleType PreferredVehicleType { get; set; } = VehicleType.None;

    [ExcelColumn("Dedicated Vehicle Plate")]
    [ColumnRule("VehiclePlateList", IsRequired = false, IsWarningOnly = true)]
    public string DedicatedVehiclePlate { get; set; } = string.Empty;


    [ExcelColumn("Max days a week")]
    [ColumnRule(IsRequired = false, AllowNonNegativeZero = true)]
    public int MaxDaysPerWeek { get; set; }

    [ExcelColumn("Rest Day Preference")]
    [ColumnRule("DaysList", IsRequired = false)]
    public Days RestDayPreference { get; set; } = Days.None;

    [ExcelColumn("Home Store")]
    [ColumnRule(IsRequired = false)]
    public string HomeStore { get; set; } = "Auto";

    /// <summary>Server <c>updated_at</c> (optimistic-concurrency token); never written to Excel or JSON.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

// =========================================================================
// 7. TEAM TABLE ("TeamTable" on the Teams sheet)
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Team Name")]
[ExcelTable("TeamTable")]
public record TeamRecord
{
    [ExcelColumn("Team Name", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true)]
    public string TeamName { get; set; } = string.Empty;

    /// <summary>Leader's short name (Excel); resolved to a Staff ID on save.</summary>
    [ExcelColumn("Team Leader")]
    [ColumnRule("AllFieldStaffNameList", IsRequired = false)]
    public string TeamLeader { get; set; } = string.Empty;

    [JsonIgnore]
    public long TeamLeaderStaffID { get; set; }

    [ExcelColumn("Default Vehicles")]
    [ColumnRule("VehiclePlateList", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true)]
    public List<string> DefaultVehicles { get; set; } = new();

    /// <summary>Pastel preset name in Excel (or raw #RRGGBB); stored as hex #RRGGBB in DB.</summary>
    [ExcelColumn("Team Colour")]
    [ColumnRule(IsRequired = false, IsWarningOnly = true)]
    public string TeamColour { get; set; } = string.Empty;

    /// <summary>Staff short names in Excel (multi-select); resolved to Staff IDs on save.</summary>
    [ExcelColumn("Team Members")]
    [ColumnRule("AllFieldStaffNameList", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true)]
    public List<string> Members { get; set; } = new();

    [JsonIgnore]
    public List<long> MemberStaffIDs { get; set; } = new();

    /// <summary>Server <c>updated_at</c> (optimistic-concurrency token); never written to Excel or JSON.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

// =========================================================================
// 7b. SKILLS TABLE ("SkillsTable" on the Preference sheet)
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Skills")]
[ExcelTable("SkillsTable")]
public record ScheduleSkillRecord
{
    [DataList("StaffSkillList")]
    [ExcelColumn("Skills", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true)]
    public string SkillName { get; set; } = string.Empty;

    [ExcelColumn("Display Icon")]
    [ColumnRule("DisplayIconList", IsRequired = false, IsWarningOnly = true)]
    public string DisplayIcon { get; set; } = string.Empty;

    /// <summary>Server <c>updated_at</c> (optimistic-concurrency token); never written to Excel or JSON.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

// =========================================================================
// 7c. PROJECT SKILL REQUIREMENTS TABLE ("ProjectRequirementsTable" on Preference)
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Project Type")]
[ExcelTable("ProjectRequirementsTable")]
public record ProjectSkillRequirement
{
    [ExcelColumn("Project Type", isRequired: true)]
    [ColumnRule("ProjectTypeList", IsRequired = true, IsUnique = true)]
    public ProjectType ProjectType { get; set; } = ProjectType.None;

    [ExcelColumn("Required Skills")]
    [ColumnRule("StaffSkillList", "SkillsTable[Skills]", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true)]
    public List<string> Skills { get; set; } = new();

    [ExcelColumn("Required Vehicles")]
    [ColumnRule("VehicleTypeList", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true)]
    public List<VehicleType> Vehicles { get; set; } = new();

    /// <summary>Server <c>updated_at</c> (optimistic-concurrency token); never written to Excel or JSON.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

// =========================================================================
// 8. PROJECT-TYPE REQUIREMENTS (editable mapping on 'Lookups')
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Project Type")]
[ExcelTable("ProjectTypeRequirementsTable")]
public record ProjectTypeRequirement
{
    [ExcelColumn("Project Type", isRequired: true)]
    [ColumnRule("ProjectTypeList", IsRequired = true, IsUnique = true)]
    public ProjectType ProjectType { get; set; } = ProjectType.None;

    [ExcelColumn("Required Skills")]
    [ColumnRule("StaffSkillList", "SkillsTable[Skills]", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true)]
    public List<string> RequiredSkills { get; set; } = new();

    [ExcelColumn("Required Vehicle Types")]
    [ColumnRule("VehicleTypeList", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true)]
    public List<VehicleType> RequiredVehicleTypes { get; set; } = new();
}

// =========================================================================
// 9. ICON LEGEND (editable mapping on 'Lookups')
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Skill / Vehicle Type")]
[ExcelTable("SkillIconsTable")]
public record SkillIcon
{
    [ExcelColumn("Skill / Vehicle Type", isRequired: true)]
    [ColumnRule(IsRequired = true)]
    public string Key { get; set; } = string.Empty;

    [ExcelColumn("Icon")]
    [ColumnRule(IsRequired = false)]
    public string Icon { get; set; } = string.Empty;
}
