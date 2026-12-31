namespace SKSB_App.Core.Integration.Database;

using System.Data;
using System.Globalization;
using System.Reflection;
using Dapper;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Types;

public static partial class ServerDispatcher
{
    private static volatile bool _scheduleSchemaEnsured;
    private static readonly object _scheduleSchemaLock = new();

    // =========================================================================
    // 1. SCHEMA BOOTSTRAP (embedded schedule_schema.sql, idempotent)
    // =========================================================================
    public static void EnsureScheduleSchema()
    {
        if (_scheduleSchemaEnsured) return;
        lock (_scheduleSchemaLock)
        {
            if (_scheduleSchemaEnsured) return;

            using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("schedule_schema.sql");
            if (stream == null) throw new InvalidOperationException("Embedded resource 'schedule_schema.sql' is missing from Core.");
            using var reader = new StreamReader(stream);
            string ddl = reader.ReadToEnd();

            Db.ExecuteInTransaction((conn, trans) =>
            {
                if (IsSchemaAtVersion(conn, trans, ScheduleSchemaKey, ScheduleSchemaVersion)) return;
                conn.Execute(ddl, transaction: trans);
                conn.Execute(SqlPayrollCalendarSchema, transaction: trans);
                EnsureStandingDutyProjects(conn, trans);
                RecordSchemaVersion(conn, trans, ScheduleSchemaKey, ScheduleSchemaVersion);
            });
            _scheduleSchemaEnsured = true;
        }
    }

    /// <summary>SQL Payroll calendar mirror: per-date holiday flag, public holidays and date-scoped leave days.</summary>
    private const string SqlPayrollCalendarSchema = @"
        ALTER TABLE attendance_entries ADD COLUMN IF NOT EXISTS checkin_location TEXT NOT NULL DEFAULT '';
        ALTER TABLE teams_master ADD COLUMN IF NOT EXISTS team_colour TEXT NOT NULL DEFAULT '';
        ALTER TABLE teams_master ADD COLUMN IF NOT EXISTS member_staff_ids BIGINT[] NOT NULL DEFAULT '{}';
        DO $teams_backfill$
        BEGIN
            IF NOT EXISTS (SELECT 1 FROM teams_master WHERE COALESCE(array_length(member_staff_ids, 1), 0) > 0) THEN
                UPDATE teams_master t
                SET member_staff_ids = COALESCE((
                    SELECT ARRAY(SELECT DISTINCT wp.staff_id FROM worker_preferences wp
                                 WHERE LOWER(TRIM(t.team_name)) = ANY(SELECT LOWER(TRIM(u)) FROM unnest(wp.team) u)
                                 ORDER BY wp.staff_id)
                ), '{}');
            END IF;
        END
        $teams_backfill$;
        ALTER TABLE daily_schedule_settings ADD COLUMN IF NOT EXISTS is_holiday BOOLEAN NOT NULL DEFAULT FALSE;
        ALTER TABLE daily_schedule_settings ADD COLUMN IF NOT EXISTS dismissed_projects TEXT[] NOT NULL DEFAULT '{}';
        ALTER TABLE daily_attendances ADD COLUMN IF NOT EXISTS planned_projects TEXT NOT NULL DEFAULT '';

        CREATE TABLE IF NOT EXISTS public.daily_work_confirmations (
            schedule_date        DATE        NOT NULL,
            staff_id             BIGINT      NOT NULL,
            status               VARCHAR(20) NOT NULL DEFAULT 'Pending',
            prompted_at          TIMESTAMPTZ,
            responded_at         TIMESTAMPTZ,
            replaced_by_staff_id BIGINT,
            editor_notified_at   TIMESTAMPTZ,
            updated_at           TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
            PRIMARY KEY (schedule_date, staff_id)
        );

        CREATE TABLE IF NOT EXISTS public_holidays (
            holiday_date DATE PRIMARY KEY,
            description  TEXT DEFAULT '',
            updated_at   TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        DO $$
        BEGIN
            IF NOT EXISTS (SELECT 1 FROM public_holidays WHERE holiday_date >= DATE '2025-01-01') THEN
                INSERT INTO public_holidays (holiday_date, description, updated_at) VALUES
                    ('2025-01-01', 'New Year''s Day', CURRENT_TIMESTAMP),
                    ('2025-01-29', 'Chinese New Year', CURRENT_TIMESTAMP),
                    ('2025-03-31', 'Hari Raya Aidilfitri', CURRENT_TIMESTAMP),
                    ('2025-05-01', 'Labour Day', CURRENT_TIMESTAMP),
                    ('2025-06-02', 'Agong''s Birthday', CURRENT_TIMESTAMP),
                    ('2025-06-07', 'Hari Raya Haji', CURRENT_TIMESTAMP),
                    ('2025-09-01', 'National Day (Replacement)', CURRENT_TIMESTAMP),
                    ('2025-09-16', 'Malaysia Day', CURRENT_TIMESTAMP),
                    ('2025-10-20', 'Deepavali', CURRENT_TIMESTAMP),
                    ('2025-12-11', 'Selangor Sultan''s Birthday', CURRENT_TIMESTAMP),
                    ('2025-12-25', 'Christmas Day', CURRENT_TIMESTAMP),
                    ('2026-01-01', 'New Year''s Day', CURRENT_TIMESTAMP),
                    ('2026-02-17', 'Chinese New Year', CURRENT_TIMESTAMP),
                    ('2026-03-21', 'Hari Raya Aidilfitri', CURRENT_TIMESTAMP),
                    ('2026-05-01', 'Labour Day', CURRENT_TIMESTAMP),
                    ('2026-05-27', 'Hari Raya Haji', CURRENT_TIMESTAMP),
                    ('2026-06-01', 'Agong''s Birthday', CURRENT_TIMESTAMP),
                    ('2026-08-31', 'National Day', CURRENT_TIMESTAMP),
                    ('2026-09-16', 'Malaysia Day', CURRENT_TIMESTAMP),
                    ('2026-11-09', 'Deepavali (Replacement)', CURRENT_TIMESTAMP),
                    ('2026-12-11', 'Selangor Sultan''s Birthday', CURRENT_TIMESTAMP),
                    ('2026-12-25', 'Christmas Day', CURRENT_TIMESTAMP),
                    ('2027-01-01', 'New Year''s Day', CURRENT_TIMESTAMP),
                    ('2027-02-06', 'Chinese New Year', CURRENT_TIMESTAMP),
                    ('2027-03-10', 'Hari Raya Aidilfitri', CURRENT_TIMESTAMP),
                    ('2027-05-01', 'Labour Day', CURRENT_TIMESTAMP),
                    ('2027-05-17', 'Hari Raya Haji', CURRENT_TIMESTAMP),
                    ('2027-06-07', 'Agong''s Birthday', CURRENT_TIMESTAMP),
                    ('2027-08-31', 'National Day', CURRENT_TIMESTAMP),
                    ('2027-09-16', 'Malaysia Day', CURRENT_TIMESTAMP),
                    ('2027-10-28', 'Deepavali', CURRENT_TIMESTAMP),
                    ('2027-12-11', 'Selangor Sultan''s Birthday', CURRENT_TIMESTAMP),
                    ('2027-12-25', 'Christmas Day', CURRENT_TIMESTAMP)
                ON CONFLICT (holiday_date) DO NOTHING;
            END IF;
        END $$;

        CREATE TABLE IF NOT EXISTS staff_leaves (
            leave_id       BIGSERIAL PRIMARY KEY,
            payroll_dockey BIGINT UNIQUE,
            staff_id       BIGINT NOT NULL,
            leave_date     DATE NOT NULL,
            leave_end_date DATE NULL,
            leave_type     VARCHAR(64) NOT NULL,
            leave_day      NUMERIC(5,2) NOT NULL DEFAULT 1.0,
            description    TEXT DEFAULT '',
            updated_at     TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        ALTER TABLE IF EXISTS staff_leaves ADD COLUMN IF NOT EXISTS leave_end_date DATE NULL;
        CREATE INDEX IF NOT EXISTS ix_staff_leaves_leave_date ON staff_leaves (leave_date);
        CREATE INDEX IF NOT EXISTS ix_staff_leaves_leave_end_date ON staff_leaves (leave_end_date);

        ALTER TABLE daily_project_schedules ADD COLUMN IF NOT EXISTS team_leader_staff_id BIGINT;
        ALTER TABLE daily_project_schedules ADD COLUMN IF NOT EXISTS ref_project_id VARCHAR(64);
        ALTER TABLE worker_preferences ADD COLUMN IF NOT EXISTS home_store VARCHAR(50) NOT NULL DEFAULT 'Auto';

        CREATE TABLE IF NOT EXISTS daily_dispatch_templates (
            dispatch_order INT NOT NULL DEFAULT 1,
            company_id     BIGINT,
            company_name   VARCHAR(128) PRIMARY KEY,
            category       VARCHAR(32) NOT NULL DEFAULT 'iJob',
            shift          VARCHAR(16) NOT NULL DEFAULT 'Morning',
            default_team   VARCHAR(128) NOT NULL DEFAULT '',
            active         BOOLEAN NOT NULL DEFAULT TRUE,
            updated_at     TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        ALTER TABLE daily_dispatch_templates ADD COLUMN IF NOT EXISTS dispatch_type VARCHAR(16) NOT NULL DEFAULT 'Project';
        UPDATE daily_dispatch_templates
        SET category = 'Duty'
        WHERE UPPER(TRIM(COALESCE(dispatch_type, ''))) = 'DUTY'
          AND UPPER(TRIM(COALESCE(category, ''))) <> 'DUTY';

        DO $seed$
        BEGIN
            IF NOT EXISTS (SELECT 1 FROM daily_dispatch_templates) AND to_regclass('company_master') IS NOT NULL THEN
                INSERT INTO daily_dispatch_templates (dispatch_order, company_id, company_name, category, shift, default_team, active, updated_at)
                SELECT MIN(CASE UPPER(TRIM(short_company_name))
                               WHEN 'SKSB A' THEN 1 WHEN 'SKSB B' THEN 2 WHEN 'HD' THEN 3 WHEN 'HAKMAT DUTA' THEN 3 ELSE 4 END),
                       MIN(company_id), UPPER(TRIM(short_company_name)), 'iJob', 'Morning', '', TRUE, CURRENT_TIMESTAMP
                FROM company_master
                WHERE UPPER(TRIM(short_company_name)) IN ('SKSB A', 'SKSB B', 'HD', 'HAKMAT DUTA', 'CHK')
                GROUP BY UPPER(TRIM(short_company_name))
                ON CONFLICT (company_name) DO NOTHING;
            END IF;
        END
        $seed$;

        CREATE TABLE IF NOT EXISTS checkin_sites (
            site_id       BIGSERIAL PRIMARY KEY,
            site_name     VARCHAR(128) NOT NULL UNIQUE,
            site_type     VARCHAR(32) NOT NULL DEFAULT 'Office',
            latitude      DOUBLE PRECISION NOT NULL,
            longitude     DOUBLE PRECISION NOT NULL,
            radius_meters INT NOT NULL DEFAULT 150,
            is_active     BOOLEAN NOT NULL DEFAULT TRUE,
            remarks       TEXT NOT NULL DEFAULT '',
            created_at    TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at    TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS checkin_geofence_settings (
            id                             INT PRIMARY KEY DEFAULT 1 CHECK (id = 1),
            default_project_radius_meters  INT NOT NULL DEFAULT 250,
            max_gps_accuracy_meters        INT NOT NULL DEFAULT 100,
            updated_at                     TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
        );

        INSERT INTO checkin_geofence_settings (id) VALUES (1) ON CONFLICT (id) DO NOTHING;";

    // =========================================================================
    // CHECK-IN SITES & GEOFENCE POLICY
    // =========================================================================
    private sealed class CheckInSiteRow
    {
        public long SiteId { get; set; }
        public string SiteName { get; set; } = string.Empty;
        public string SiteType { get; set; } = "Office";
        public double Latitude { get; set; }
        public double Longitude { get; set; }
        public int RadiusMeters { get; set; }
        public bool IsActive { get; set; }
        public string Remarks { get; set; } = string.Empty;
        public DateTime UpdatedAt { get; set; }
    }

    private static CheckInSite ToCheckInSite(CheckInSiteRow r) => new()
    {
        SiteId = r.SiteId,
        SiteName = r.SiteName,
        SiteType = Enum.TryParse<CheckInSiteType>(r.SiteType, true, out var t) ? t : CheckInSiteType.Office,
        Latitude = r.Latitude,
        Longitude = r.Longitude,
        RadiusMeters = r.RadiusMeters,
        IsActive = r.IsActive,
        Remarks = r.Remarks ?? string.Empty,
        UpdatedAt = r.UpdatedAt
    };

    private const string SqlCheckInSiteSelect =
        "SELECT site_id, site_name, site_type, latitude, longitude, radius_meters, is_active, remarks, updated_at FROM checkin_sites";

    public static List<CheckInSite> FetchCheckInSites()
    {
        EnsureScheduleSchema();
        Dapper.DefaultTypeMap.MatchNamesWithUnderscores = true;
        var list = new List<CheckInSite>();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            list = conn.Query<CheckInSiteRow>(SqlCheckInSiteSelect + " ORDER BY is_active DESC, site_name", transaction: trans)
                .Select(ToCheckInSite).ToList();
        });
        return list;
    }

    public static CheckInSite UpsertCheckInSite(CheckInSite site)
    {
        if (site == null) throw new ArgumentNullException(nameof(site));
        string name = (site.SiteName ?? string.Empty).Trim();
        if (name.Length == 0) throw new ArgumentException("Site name is required.");
        if (site.Latitude < -90 || site.Latitude > 90) throw new ArgumentException("Latitude must be between -90 and 90.");
        if (site.Longitude < -180 || site.Longitude > 180) throw new ArgumentException("Longitude must be between -180 and 180.");
        if (site.RadiusMeters < 10) throw new ArgumentException("Radius must be at least 10 m.");

        EnsureScheduleSchema();
        Dapper.DefaultTypeMap.MatchNamesWithUnderscores = true;
        var p = new
        {
            site.SiteId,
            SiteName = name,
            SiteType = site.SiteType.ToString(),
            site.Latitude,
            site.Longitude,
            site.RadiusMeters,
            site.IsActive,
            Remarks = (site.Remarks ?? string.Empty).Trim()
        };
        CheckInSite saved = site;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            CheckInSiteRow? row;
            if (site.SiteId > 0)
            {
                row = conn.QuerySingleOrDefault<CheckInSiteRow>(@"
                    UPDATE checkin_sites SET site_name = @SiteName, site_type = @SiteType, latitude = @Latitude,
                        longitude = @Longitude, radius_meters = @RadiusMeters, is_active = @IsActive,
                        remarks = @Remarks, updated_at = CURRENT_TIMESTAMP
                    WHERE site_id = @SiteId
                    RETURNING site_id, site_name, site_type, latitude, longitude, radius_meters, is_active, remarks, updated_at;",
                    p, trans);
            }
            else
            {
                row = conn.QuerySingleOrDefault<CheckInSiteRow>(@"
                    INSERT INTO checkin_sites (site_name, site_type, latitude, longitude, radius_meters, is_active, remarks)
                    VALUES (@SiteName, @SiteType, @Latitude, @Longitude, @RadiusMeters, @IsActive, @Remarks)
                    ON CONFLICT (site_name) DO UPDATE SET
                        site_type = EXCLUDED.site_type, latitude = EXCLUDED.latitude, longitude = EXCLUDED.longitude,
                        radius_meters = EXCLUDED.radius_meters, is_active = EXCLUDED.is_active,
                        remarks = EXCLUDED.remarks, updated_at = CURRENT_TIMESTAMP
                    RETURNING site_id, site_name, site_type, latitude, longitude, radius_meters, is_active, remarks, updated_at;",
                    p, trans);
            }
            if (row == null) throw new InvalidOperationException("Check-in site no longer exists on the server.");
            saved = ToCheckInSite(row);
        });
        return saved;
    }

    public static void DeleteCheckInSite(long siteId)
    {
        if (siteId <= 0) return;
        EnsureScheduleSchema();
        Db.ExecuteInTransaction((conn, trans) =>
            conn.Execute("DELETE FROM checkin_sites WHERE site_id = @siteId;", new { siteId }, trans));
    }

    public static CheckInGeofenceSettings FetchCheckInGeofenceSettings()
    {
        EnsureScheduleSchema();
        Dapper.DefaultTypeMap.MatchNamesWithUnderscores = true;
        var result = new CheckInGeofenceSettings();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            var r = conn.QuerySingleOrDefault<CheckInGeofenceSettings>(
                "SELECT default_project_radius_meters, max_gps_accuracy_meters, updated_at FROM checkin_geofence_settings WHERE id = 1;",
                transaction: trans);
            if (r != null) result = r;
        });
        return result;
    }

    public static void SaveCheckInGeofenceSettings(CheckInGeofenceSettings settings)
    {
        if (settings == null) throw new ArgumentNullException(nameof(settings));
        if (settings.DefaultProjectRadiusMeters < 10) throw new ArgumentException("Default project radius must be at least 10 m.");
        if (settings.MaxGpsAccuracyMeters < 10) throw new ArgumentException("Max GPS accuracy must be at least 10 m.");
        EnsureScheduleSchema();
        Db.ExecuteInTransaction((conn, trans) => conn.Execute(@"
            INSERT INTO checkin_geofence_settings (id, default_project_radius_meters, max_gps_accuracy_meters)
            VALUES (1, @DefaultProjectRadiusMeters, @MaxGpsAccuracyMeters)
            ON CONFLICT (id) DO UPDATE SET
                default_project_radius_meters = EXCLUDED.default_project_radius_meters,
                max_gps_accuracy_meters = EXCLUDED.max_gps_accuracy_meters,
                updated_at = CURRENT_TIMESTAMP;",
            new { settings.DefaultProjectRadiusMeters, settings.MaxGpsAccuracyMeters }, trans));
    }

    private static string[] CleanList(IEnumerable<string>? items) =>
        (items ?? Enumerable.Empty<string>()).Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim()).ToArray();

    // =========================================================================
    // 2. SCHEDULE ROW PROJECTIONS & SQL
    // =========================================================================
    /// <summary>
    /// Concurrency token for one working date's board: MAX(updated_at) across the three date-scoped tables
    /// (NULL when the date has no rows yet). Parameter: <c>@ScheduleDate</c>.
    /// </summary>
    public const string SqlScheduleBoardMaxUpdatedAt = @"
        SELECT MAX(u) FROM (
            SELECT updated_at AS u FROM daily_schedule_settings WHERE schedule_date = @ScheduleDate
            UNION ALL SELECT updated_at AS u FROM daily_project_schedules WHERE schedule_date = @ScheduleDate
            UNION ALL SELECT updated_at AS u FROM daily_attendances WHERE schedule_date = @ScheduleDate) t;";

    private static bool IsValidPreference(WorkerPreference p) => p.StaffID > 0;
    private static bool IsValidTeam(TeamRecord t) => !string.IsNullOrWhiteSpace(t.TeamName);
    private static bool IsValidScheduleSkill(ScheduleSkillRecord s) => !string.IsNullOrWhiteSpace(s.SkillName);
    private static bool IsValidProjectSkillRequirement(ProjectSkillRequirement r) => r.ProjectType != ProjectType.None;

    private static object ToPreferenceRow(WorkerPreference p, DateTime? expectedUpdatedAt = null) => new
    {
        StaffId = p.StaffID,
        Team = CleanList(p.Team),
        PrimarySkill = (p.PrimarySkill ?? string.Empty).Trim(),
        OtherSkills = CleanList(p.OtherSkills),
        BlacklistedSkills = CleanList(p.BlacklistedSkills),
        PreferredVehicleType = p.PreferredVehicleType.ToString(),
        DedicatedVehiclePlate = (p.DedicatedVehiclePlate ?? string.Empty).Trim().ToUpperInvariant(),
        MaxDaysPerWeek = Math.Max(0, p.MaxDaysPerWeek),
        RestDayPreference = p.RestDayPreference.ToString(),
        HomeStore = NormalizeHomeStore(p.HomeStore),
        ExpectedUpdatedAt = expectedUpdatedAt
    };

    private static string NormalizeHomeStore(string? raw)
    {
        string t = (raw ?? string.Empty).Trim();
        if (t.Equals("STOR PJ", StringComparison.OrdinalIgnoreCase)) return "STOR PJ";
        if (t.Equals("STOR KLANG", StringComparison.OrdinalIgnoreCase)) return "STOR KLANG";
        return "Auto";
    }

    /// <summary>Approved CheckIn counts per staff over the lookback window, split by store (Thumbprint = PJ terminal; proof site_name decides otherwise).</summary>
    public static Dictionary<long, (int PjCount, int KlangCount)> FetchRecentStoreCheckInCounts(int lookbackDays = 30)
    {
        var result = new Dictionary<long, (int PjCount, int KlangCount)>();
        try
        {
            EnsureScheduleSchema();
            var db = new PostgreSqlService();
            foreach (var r in db.Query<dynamic>(@"
                SELECT staff_id,
                       COUNT(*) FILTER (WHERE source = 'Thumbprint'
                                           OR (UPPER(COALESCE(proof_metadata->>'site_name', '')) LIKE '%PJ%'
                                               AND UPPER(COALESCE(proof_metadata->>'site_name', '')) NOT LIKE '%KLANG%')) AS pj_count,
                       COUNT(*) FILTER (WHERE source <> 'Thumbprint'
                                           AND UPPER(COALESCE(proof_metadata->>'site_name', '')) LIKE '%KLANG%') AS klang_count
                FROM attendance_entries
                WHERE entry_type = 'CheckIn' AND review_status = 'Approved'
                  AND entry_date >= CURRENT_DATE - (@Days * INTERVAL '1 day')
                GROUP BY staff_id;",
                new { Days = lookbackDays }))
            {
                int pj = Convert.ToInt32((object)r.pj_count);
                int klang = Convert.ToInt32((object)r.klang_count);
                result[Convert.ToInt64((object)r.staff_id)] = (pj, klang);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ServerDispatcher.Schedule] Recent store check-in counts unavailable: {ex.Message}");
            return new Dictionary<long, (int PjCount, int KlangCount)>();
        }
        return result;
    }

    private static object ToTeamRow(TeamRecord t, DateTime? expectedUpdatedAt = null) => new
    {
        TeamName = (t.TeamName ?? string.Empty).Trim(),
        TeamLeaderStaffId = t.TeamLeaderStaffID > 0 ? (long?)t.TeamLeaderStaffID : null,
        DefaultVehicles = CleanList(t.DefaultVehicles).Select(v => v.ToUpperInvariant()).ToArray(),
        TeamColour = (t.TeamColour ?? string.Empty).Trim().ToUpperInvariant(),
        MemberStaffIds = (t.MemberStaffIDs ?? new List<long>()).Where(i => i > 0).Distinct().OrderBy(i => i).ToArray(),
        ExpectedUpdatedAt = expectedUpdatedAt
    };

    private static object ToScheduleSkillRow(ScheduleSkillRecord s, DateTime? expectedUpdatedAt = null) => new
    {
        SkillName = (s.SkillName ?? string.Empty).Trim(),
        DisplayIcon = (s.DisplayIcon ?? string.Empty).Trim(),
        ExpectedUpdatedAt = expectedUpdatedAt
    };

    private static object ToProjectSkillRequirementRow(ProjectSkillRequirement r, DateTime? expectedUpdatedAt = null) => new
    {
        ProjectType = r.ProjectType.ToString(),
        RequiredSkills = CleanList(r.Skills),
        RequiredVehicles = (r.Vehicles ?? new List<VehicleType>())
            .Where(v => v != VehicleType.None)
            .Distinct()
            .Select(v => v.ToString())
            .ToArray(),
        ExpectedUpdatedAt = expectedUpdatedAt
    };

    // ---- worker_preferences ----
    private const string SqlPrefInsert = @"
        INSERT INTO worker_preferences (
            staff_id, team, primary_skill, other_skills, blacklisted_skills, preferred_vehicle_type,
            dedicated_vehicle_plate, max_days_per_week, rest_day_preference, home_store, updated_at)
        VALUES (
            @StaffId, @Team, @PrimarySkill, @OtherSkills, @BlacklistedSkills, @PreferredVehicleType,
            @DedicatedVehiclePlate, @MaxDaysPerWeek, @RestDayPreference, @HomeStore, clock_timestamp())";

    private const string SqlPrefUpsert = SqlPrefInsert + @"
        ON CONFLICT (staff_id) DO UPDATE SET
            team                    = EXCLUDED.team,
            primary_skill           = EXCLUDED.primary_skill,
            other_skills            = EXCLUDED.other_skills,
            blacklisted_skills      = EXCLUDED.blacklisted_skills,
            preferred_vehicle_type  = EXCLUDED.preferred_vehicle_type,
            dedicated_vehicle_plate = EXCLUDED.dedicated_vehicle_plate,
            max_days_per_week       = EXCLUDED.max_days_per_week,
            rest_day_preference     = EXCLUDED.rest_day_preference,
            home_store              = EXCLUDED.home_store,
            updated_at              = GREATEST(clock_timestamp(), worker_preferences.updated_at + INTERVAL '1 millisecond');";

    private const string SqlPrefInsertIfAbsent = SqlPrefInsert + @"
        ON CONFLICT (staff_id) DO NOTHING;";

    private const string SqlPrefConditionalUpdate = @"
        UPDATE worker_preferences SET
            team                    = @Team,
            primary_skill           = @PrimarySkill,
            other_skills            = @OtherSkills,
            blacklisted_skills      = @BlacklistedSkills,
            preferred_vehicle_type  = @PreferredVehicleType,
            dedicated_vehicle_plate = @DedicatedVehiclePlate,
            max_days_per_week       = @MaxDaysPerWeek,
            rest_day_preference     = @RestDayPreference,
            home_store              = @HomeStore,
            updated_at              = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE staff_id = @StaffId
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    // ---- teams_master ----
    private const string SqlTeamInsert = @"
        INSERT INTO teams_master (team_name, team_leader_staff_id, default_vehicles, team_colour, member_staff_ids, updated_at)
        VALUES (@TeamName, @TeamLeaderStaffId, @DefaultVehicles, @TeamColour, @MemberStaffIds, clock_timestamp())";

    private const string SqlTeamUpsert = SqlTeamInsert + @"
        ON CONFLICT (team_name) DO UPDATE SET
            team_leader_staff_id = EXCLUDED.team_leader_staff_id,
            default_vehicles     = EXCLUDED.default_vehicles,
            team_colour          = EXCLUDED.team_colour,
            member_staff_ids     = EXCLUDED.member_staff_ids,
            updated_at           = GREATEST(clock_timestamp(), teams_master.updated_at + INTERVAL '1 millisecond');";

    private const string SqlTeamInsertIfAbsent = SqlTeamInsert + @"
        ON CONFLICT (team_name) DO NOTHING;";

    private const string SqlTeamConditionalUpdate = @"
        UPDATE teams_master SET
            team_leader_staff_id = @TeamLeaderStaffId,
            default_vehicles     = @DefaultVehicles,
            team_colour          = @TeamColour,
            member_staff_ids     = @MemberStaffIds,
            updated_at           = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE LOWER(team_name) = LOWER(@TeamName)
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    // ---- lookup_schedule_skills ----
    private const string SqlSkillInsert = @"
        INSERT INTO lookup_schedule_skills (skill_name, display_icon, updated_at)
        VALUES (@SkillName, @DisplayIcon, clock_timestamp())";

    private const string SqlSkillUpsert = SqlSkillInsert + @"
        ON CONFLICT (skill_name) DO UPDATE SET
            display_icon = EXCLUDED.display_icon,
            updated_at   = GREATEST(clock_timestamp(), lookup_schedule_skills.updated_at + INTERVAL '1 millisecond');";

    private const string SqlSkillInsertIfAbsent = SqlSkillInsert + @"
        ON CONFLICT (skill_name) DO NOTHING;";

    private const string SqlSkillConditionalUpdate = @"
        UPDATE lookup_schedule_skills SET
            display_icon = @DisplayIcon,
            updated_at   = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE LOWER(skill_name) = LOWER(@SkillName)
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    // ---- project_skill_requirements ----
    private const string SqlProjSkillReqInsert = @"
        INSERT INTO project_skill_requirements (project_type, required_skills, required_vehicles, updated_at)
        VALUES (@ProjectType, @RequiredSkills, @RequiredVehicles, clock_timestamp())";

    private const string SqlProjSkillReqUpsert = SqlProjSkillReqInsert + @"
        ON CONFLICT (project_type) DO UPDATE SET
            required_skills   = EXCLUDED.required_skills,
            required_vehicles = EXCLUDED.required_vehicles,
            updated_at        = GREATEST(clock_timestamp(), project_skill_requirements.updated_at + INTERVAL '1 millisecond');";

    private const string SqlProjSkillReqInsertIfAbsent = SqlProjSkillReqInsert + @"
        ON CONFLICT (project_type) DO NOTHING;";

    private const string SqlProjSkillReqConditionalUpdate = @"
        UPDATE project_skill_requirements SET
            required_skills   = @RequiredSkills,
            required_vehicles = @RequiredVehicles,
            updated_at        = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE project_type = @ProjectType
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    // ---- date-scoped board / settings / daily attendance ----
    private const string SqlSlotUpsert = @"
        INSERT INTO daily_project_schedules (schedule_date, shift, slot_index, project_id, premix_holes, workers, vehicles, remarks, actual_start_time, actual_end_time, team_leader_staff_id, ref_project_id, updated_at)
        VALUES (@ScheduleDate, @Shift, @SlotIndex, @ProjectId, @PremixHoles, @Workers, @Vehicles, @Remarks, @ActualStartTime, @ActualEndTime, @TeamLeaderStaffId, @RefProjectId, clock_timestamp())
        ON CONFLICT (schedule_date, shift, slot_index) DO UPDATE SET
            project_id        = EXCLUDED.project_id,
            ref_project_id    = EXCLUDED.ref_project_id,
            team_leader_staff_id = EXCLUDED.team_leader_staff_id,
            premix_holes      = EXCLUDED.premix_holes,
            workers           = EXCLUDED.workers,
            vehicles          = EXCLUDED.vehicles,
            remarks           = EXCLUDED.remarks,
            actual_start_time = EXCLUDED.actual_start_time,
            actual_end_time   = EXCLUDED.actual_end_time,
            updated_at   = GREATEST(clock_timestamp(), daily_project_schedules.updated_at + INTERVAL '1 millisecond');";

    private const string SqlDailyAttendanceUpsert = @"
        INSERT INTO daily_attendances (
            schedule_date, staff_id, attendance_status, clock_in_time, clock_out_time, project_check_ins, planned_projects, projects_done,
            regular_shift, additional_shifts, ot_hours, additional_ot_hours, total_flattened_hours,
            is_allocated, updated_at)
        VALUES (
            @ScheduleDate, @StaffId, @AttendanceStatus, @ClockInTime, @ClockOutTime, @ProjectCheckIns, @PlannedProjects, @ProjectsDone,
            @RegularShift, @AdditionalShifts, @OtHours, @AdditionalOtHours, @TotalFlattenedHours,
            @IsAllocated, clock_timestamp())
        ON CONFLICT (schedule_date, staff_id) DO UPDATE SET
            attendance_status     = EXCLUDED.attendance_status,
            clock_in_time         = EXCLUDED.clock_in_time,
            clock_out_time        = EXCLUDED.clock_out_time,
            project_check_ins     = EXCLUDED.project_check_ins,
            planned_projects      = EXCLUDED.planned_projects,
            projects_done         = EXCLUDED.projects_done,
            regular_shift         = EXCLUDED.regular_shift,
            additional_shifts     = EXCLUDED.additional_shifts,
            ot_hours              = EXCLUDED.ot_hours,
            additional_ot_hours   = EXCLUDED.additional_ot_hours,
            total_flattened_hours = EXCLUDED.total_flattened_hours,
            is_allocated          = EXCLUDED.is_allocated,
            updated_at            = GREATEST(clock_timestamp(), daily_attendances.updated_at + INTERVAL '1 millisecond');";

    private const string SqlScheduleSettingsUpsert = @"
        INSERT INTO daily_schedule_settings (schedule_date, day_start_time, late_cut_off_time, ot_start_time, is_holiday, dismissed_projects, updated_at)
        VALUES (@ScheduleDate, @DayStartTime, @LateCutOffTime, @OtStartTime, @IsHoliday, @DismissedProjects, clock_timestamp())
        ON CONFLICT (schedule_date) DO UPDATE SET
            day_start_time     = EXCLUDED.day_start_time,
            late_cut_off_time  = EXCLUDED.late_cut_off_time,
            ot_start_time      = EXCLUDED.ot_start_time,
            is_holiday         = EXCLUDED.is_holiday,
            dismissed_projects = EXCLUDED.dismissed_projects,
            updated_at        = GREATEST(clock_timestamp(), daily_schedule_settings.updated_at + INTERVAL '1 millisecond');";

    /// <summary>
    /// Upserts the settings row and reconciles the board slots / daily attendances of ONE working date
    /// (rows removed from the board disappear for that date only). Returns (slots, attendances) written.
    /// </summary>
    private static (int Slots, int Attendances) WriteScheduleDateScoped(
        IDbConnection conn, IDbTransaction trans, ScheduleRecord schedule, Dictionary<DailyProjectSchedule, string> promoted)
    {
        DateTime date = schedule.DailyScheduleDate.ToDateTime(TimeOnly.MinValue);

        // Lazy Draft iJob: staffed DISPATCH:* placeholders become real Draft projects in this same transaction.
        PromoteDispatchPlaceholders(conn, trans, schedule, promoted, out var dutySlots);
        string SlotProjectId(DailyProjectSchedule p) =>
            KeepIJobCase(promoted.TryGetValue(p, out var code) ? code : p.ProjectID);

        var slots = schedule.Projects
            .Where(p => p.SlotIndex >= 0 &&
                        !(DailyDispatchTokens.IsPlaceholder(p.ProjectID) && !promoted.ContainsKey(p) && !dutySlots.Contains(p)) &&
                        (p.Workers.Count > 0 || p.Vehicles.Count > 0 || p.PremixHoles > 0
                         || p.ActualStartTime.HasValue || p.ActualEndTime.HasValue))
            .Select(p => new
            {
                ScheduleDate = date,
                Shift = p.Shift.ToString(),
                p.SlotIndex,
                ProjectId = SlotProjectId(p),
                TeamLeaderStaffId = p.TeamLeaderStaffID is > 0 ? p.TeamLeaderStaffID : null,
                RefProjectId = string.IsNullOrWhiteSpace(p.RefProjectID) ? null : p.RefProjectID.Trim().ToUpperInvariant(),
                PremixHoles = Math.Max(0, p.PremixHoles),
                Workers = CleanList(p.Workers),
                Vehicles = CleanList(p.Vehicles).Select(v => v.ToUpperInvariant()).ToArray(),
                Remarks = p.Remarks ?? string.Empty,
                ActualStartTime = p.ActualStartTime.HasValue ? (TimeSpan?)p.ActualStartTime.Value.ToTimeSpan() : null,
                ActualEndTime = p.ActualEndTime.HasValue ? (TimeSpan?)p.ActualEndTime.Value.ToTimeSpan() : null
            }).ToList();
        string[] activeSlotKeys = slots.Select(s => $"{s.Shift}:{s.SlotIndex}").ToArray();

        var attendances = schedule.WorkerAttendance.Where(a => a.StaffID > 0).Select(a => new
        {
            ScheduleDate = date,
            StaffId = a.StaffID,
            AttendanceStatus = a.AttendanceStatus.ToString(),
            ClockInTime = a.ClockInTime.HasValue ? (TimeSpan?)a.ClockInTime.Value.ToTimeSpan() : null,
            ClockOutTime = a.ClockOutTime.HasValue ? (TimeSpan?)a.ClockOutTime.Value.ToTimeSpan() : null,
            ProjectCheckIns = a.ProjectCheckIns ?? string.Empty,
            PlannedProjects = RewritePlaceholders(a.PlannedProjects ?? string.Empty, promoted),
            ProjectsDone = CleanList(a.ProjectsDone),
            a.RegularShift,
            a.AdditionalShifts,
            OtHours = a.OTHours,
            AdditionalOtHours = a.AdditionalOTHours,
            a.TotalFlattenedHours,
            a.IsAllocated
        }).ToList();
        long[] activeAttendanceIds = attendances.Select(a => a.StaffId).ToArray();

        // Safety guard: an empty roster (e.g. Roster failed to load) must never wipe existing attendance rows.
        if (activeAttendanceIds.Length == 0)
        {
            int existingAttendanceCount = conn.ExecuteScalar<int>(
                "SELECT COUNT(*) FROM daily_attendances WHERE schedule_date = @ScheduleDate;",
                new { ScheduleDate = date }, trans);
            if (existingAttendanceCount > 0)
            {
                AppLogger.Error($"[ServerDispatcher.Schedule] Blocked destructive empty-attendance save for {date:yyyy-MM-dd}: refusing to wipe {existingAttendanceCount} existing daily_attendances rows.");
                throw new InvalidOperationException(
                    $"Save blocked for {date:yyyy-MM-dd}: cannot replace {existingAttendanceCount} existing attendance records with an empty list. Reload Schedule Manager and try again.");
            }
        }

        if (activeAttendanceIds.Length == 0 && activeSlotKeys.Length == 0)
        {
            int existingSlotCount = conn.ExecuteScalar<int>(
                "SELECT COUNT(*) FROM daily_project_schedules WHERE schedule_date = @ScheduleDate;",
                new { ScheduleDate = date }, trans);
            if (existingSlotCount > 0)
            {
                AppLogger.Error($"[ServerDispatcher.Schedule] Blocked destructive empty-schedule save for {date:yyyy-MM-dd}: refusing to wipe {existingSlotCount} existing daily_project_schedules rows.");
                throw new InvalidOperationException(
                    $"Save blocked for {date:yyyy-MM-dd}: cannot replace {existingSlotCount} existing schedule slots with an empty board and empty attendance list. Reload Schedule Manager and try again.");
            }
        }

        ScheduleSettingsSnapshot? prevSettings = null;
        bool prevReadFailed = false;
        try
        {
            conn.Execute("SAVEPOINT sp_prov_prev", transaction: trans);
            prevSettings = conn.QueryFirstOrDefault<ScheduleSettingsSnapshot>(
                "SELECT day_start_time, late_cut_off_time, ot_start_time, is_holiday FROM daily_schedule_settings WHERE schedule_date = @ScheduleDate FOR UPDATE;",
                new { ScheduleDate = date }, trans);
            conn.Execute("RELEASE SAVEPOINT sp_prov_prev", transaction: trans);
        }
        catch (Exception ex)
        {
            try { conn.Execute("ROLLBACK TO SAVEPOINT sp_prov_prev", transaction: trans); } catch { }
            AppLogger.Warn($"[ServerDispatcher] Previous schedule settings read skipped: {ex.Message}");
            prevReadFailed = true;
        }

        conn.Execute(SqlScheduleSettingsUpsert, new
        {
            ScheduleDate = date,
            DayStartTime = schedule.DayStartTime.ToTimeSpan(),
            LateCutOffTime = schedule.LateCutOffTime.ToTimeSpan(),
            OtStartTime = schedule.OTStartTime.ToTimeSpan(),
            schedule.IsHoliday,
            DismissedProjects = CleanList(schedule.DismissedProjects)
                .Select(p => p.ToUpperInvariant())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray()
        }, trans);
        if (!prevReadFailed) SyncScheduleSettingsProvenance(conn, trans, schedule, prevSettings);

        // Date-scoped reconciliation: removed slots / workers disappear for THIS date only.
        conn.Execute(
            "DELETE FROM daily_project_schedules WHERE schedule_date = @ScheduleDate AND (shift || ':' || slot_index::text) != ALL(@ActiveKeys);",
            new { ScheduleDate = date, ActiveKeys = activeSlotKeys }, trans);
        conn.Execute(
            "DELETE FROM daily_attendances WHERE schedule_date = @ScheduleDate AND staff_id != ALL(@ActiveIds);",
            new { ScheduleDate = date, ActiveIds = activeAttendanceIds }, trans);

        if (slots.Count > 0) conn.Execute(SqlSlotUpsert, slots, trans);
        if (attendances.Count > 0) conn.Execute(SqlDailyAttendanceUpsert, attendances, trans);
        SyncScheduleSlotProvenance(schedule.DailyScheduleDate, slots.Select(s => (s.ProjectId, s.SlotIndex)));
        return (slots.Count, attendances.Count);
    }

    private sealed class ScheduleSettingsSnapshot
    {
        public TimeSpan? DayStartTime { get; set; }
        public TimeSpan? LateCutOffTime { get; set; }
        public TimeSpan? OtStartTime { get; set; }
        public bool? IsHoliday { get; set; }
    }

    private static string FmtTime(TimeSpan t) => $"{(int)t.TotalHours % 24:00}:{t.Minutes:00}";
    private static string? FmtTime(TimeSpan? t) => t.HasValue ? FmtTime(t.Value) : null;

    /// <summary>
    /// Appends per-field history (Day Start / Late Cut-Off / OT Start / Is Holiday) and upserts the row provenance of
    /// <c>daily_schedule_settings</c> when anything changed (or on first insert). Never throws.
    /// </summary>
    private static void SyncScheduleSettingsProvenance(IDbConnection conn, IDbTransaction trans, ScheduleRecord schedule, ScheduleSettingsSnapshot? prev)
    {
        try
        {
            const string table = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleSettingsTableKey;
            string rowKey = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleSettingsRowKey(schedule.DailyScheduleDate);
            string user = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername ?? string.Empty;
            string now = DateTimeOffset.UtcNow.ToString("o", CultureInfo.InvariantCulture);

            var changes = new List<(string Field, string? Old, string New)>
            {
                ("Day Start Time", prev == null ? null : FmtTime(prev.DayStartTime), FmtTime(schedule.DayStartTime.ToTimeSpan())),
                ("Late Cut-Off Time", prev == null ? null : FmtTime(prev.LateCutOffTime), FmtTime(schedule.LateCutOffTime.ToTimeSpan())),
                ("OT Start Time", prev == null ? null : FmtTime(prev.OtStartTime), FmtTime(schedule.OTStartTime.ToTimeSpan())),
                ("Is Holiday", prev == null ? null : (prev.IsHoliday.HasValue ? (prev.IsHoliday.Value ? "true" : "false") : null), schedule.IsHoliday ? "true" : "false")
            };
            // Re-saving an unchanged existing row must not spam history; a brand-new row records only non-trivial initial values via the row upsert.
            var changed = changes.Where(c => c.Old == null ? true : !string.Equals(c.Old, c.New, StringComparison.Ordinal)).ToList();
            if (changed.Count == 0) return;

            // Schema is ensured by the caller before BeginTransaction (never inside the open transaction).
            if (SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.IsDisabled) return;

            var rec = new SKSB_App.Core.WorkbookSave.Provenance.RowProvenanceRecord
            {
                TableKey = table, RowKey = rowKey, CreatedBy = user, CreatedAt = now, UpdatedBy = user, UpdatedAt = now
            };
            foreach (var (field, oldVal, newVal) in changed)
            {
                SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.RecordHistory(conn, trans, table, rowKey, field, oldVal, newVal, user);
                rec.Fields[field] = new SKSB_App.Core.WorkbookSave.Provenance.FieldProvenanceEntry
                {
                    Origin = SKSB_App.Core.WorkbookSave.Provenance.FieldProvenanceEntry.Manual,
                    By = user, At = now, Previous = oldVal
                };
            }
            SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.UpsertRowInTransaction(conn, trans, rec);
        }
        catch (Exception ex) { AppLogger.Warn($"[ServerDispatcher] Schedule settings provenance skipped: {ex.Message}"); }
    }

    /// <summary>Records slot-level row provenance <c>{yyyy-MM-dd}|{ProjectID}|{SlotIndex}</c> and prunes removed slots of that date. Never throws.</summary>
    private static void SyncScheduleSlotProvenance(DateOnly date, IEnumerable<(string ProjectId, int SlotIndex)> slots)
    {
        try
        {
            const string table = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleTableKey;
            string user = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
            string now = DateTimeOffset.UtcNow.ToString("o", System.Globalization.CultureInfo.InvariantCulture);
            var rows = new List<SKSB_App.Core.WorkbookSave.Provenance.RowProvenanceRecord>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var (projectId, slotIndex) in slots)
            {
                string key = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleRowKey(date, projectId, slotIndex);
                if (!seen.Add(key)) continue;
                if (!SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.TryGetRow(table, key, out var rec))
                    rec = new SKSB_App.Core.WorkbookSave.Provenance.RowProvenanceRecord { TableKey = table, RowKey = key, CreatedBy = user, CreatedAt = now };
                rec.UpdatedBy = user;
                rec.UpdatedAt = now;
                rows.Add(rec);
            }
            SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.UpsertAndPruneScheduleDate(date, rows);
        }
        catch (Exception ex) { AppLogger.Warn($"[ServerDispatcher] Schedule slot provenance skipped: {ex.Message}"); }
    }

    // =========================================================================
    // 2a. DAILY DISPATCH TEMPLATES & LAZY DRAFT iJOB PROMOTION
    // =========================================================================
    private const string SqlDispatchRuleUpsert = @"
        INSERT INTO daily_dispatch_templates (dispatch_order, company_id, company_name, category, shift, default_team, active, dispatch_type, updated_at)
        VALUES (@DispatchOrder, @CompanyId, @CompanyName, @Category, @Shift, @DefaultTeam, @Active, @DispatchType, CURRENT_TIMESTAMP)
        ON CONFLICT (company_name) DO UPDATE SET
            dispatch_type  = EXCLUDED.dispatch_type,
            dispatch_order = EXCLUDED.dispatch_order,
            company_id     = EXCLUDED.company_id,
            category       = EXCLUDED.category,
            shift          = EXCLUDED.shift,
            default_team   = EXCLUDED.default_team,
            active         = EXCLUDED.active,
            updated_at     = CURRENT_TIMESTAMP
        WHERE daily_dispatch_templates.dispatch_order IS DISTINCT FROM EXCLUDED.dispatch_order
           OR daily_dispatch_templates.company_id     IS DISTINCT FROM EXCLUDED.company_id
           OR daily_dispatch_templates.category       IS DISTINCT FROM EXCLUDED.category
           OR daily_dispatch_templates.shift          IS DISTINCT FROM EXCLUDED.shift
           OR daily_dispatch_templates.default_team   IS DISTINCT FROM EXCLUDED.default_team
           OR daily_dispatch_templates.active         IS DISTINCT FROM EXCLUDED.active
           OR daily_dispatch_templates.dispatch_type  IS DISTINCT FROM EXCLUDED.dispatch_type;";

    /// <summary>Upserts the Daily Dispatch templates by <c>company_name</c> (upsert-only; no-op when empty). Returns rows written.</summary>
    private static int UpsertDailyDispatchRules(IDbConnection conn, IDbTransaction trans, IEnumerable<DailyDispatchRule>? rules)
    {
        var rows = DistinctBy((rules ?? Enumerable.Empty<DailyDispatchRule>())
                .Where(r => r != null && !string.IsNullOrWhiteSpace(r.CompanyName)),
                r => r.CompanyName.Trim().ToUpperInvariant())
            .Select(r =>
            {
                var effectiveCategory = r.Category == DailyDispatchCategory.None ? DailyDispatchCategory.iJob : r.Category;
                return new
                {
                    DispatchOrder = Math.Max(0, r.DispatchOrder),
                    CompanyId = r.CompanyID > 0 ? (long?)r.CompanyID : null,
                    CompanyName = r.CompanyName.Trim().ToUpperInvariant(),
                    Category = effectiveCategory.ToString(),
                    Shift = (r.Shift == Shifts.None ? Shifts.Morning : r.Shift).ToString(),
                    DefaultTeam = (r.DefaultTeam ?? string.Empty).Trim(),
                    r.Active,
                    DispatchType = effectiveCategory == DailyDispatchCategory.Duty ? "Duty" : "Project"
                };
            }).ToList();
        if (rows.Count == 0) return 0;
        int written = conn.Execute(SqlDispatchRuleUpsert, rows, trans);
        EnsureStandingDutyProjects(conn, trans);
        return written;
    }

    /// <summary>Ensures one permanent standing Internal project (<c>DUTY-*</c>) per active Duty dispatch rule. Insert-only; never overwrites user edits.</summary>
    private static void EnsureStandingDutyProjects(IDbConnection conn, IDbTransaction trans)
    {
        if (conn.ExecuteScalar<string?>("SELECT to_regclass('project_master')::text", transaction: trans) == null
            || conn.ExecuteScalar<string?>("SELECT to_regclass('daily_dispatch_templates')::text", transaction: trans) == null)
            return;

        var companies = conn.Query<string>(@"
            SELECT company_name FROM daily_dispatch_templates
            WHERE active = TRUE AND (UPPER(TRIM(COALESCE(category, ''))) = 'DUTY' OR UPPER(TRIM(COALESCE(dispatch_type, ''))) = 'DUTY') AND COALESCE(TRIM(company_name), '') <> '';",
            transaction: trans).ToList();

        foreach (string companyName in companies)
        {
            string codePart = SanitizeCodePart(companyName);
            if (codePart.Length == 0) continue;
            conn.Execute(@"
                INSERT INTO project_master (
                    project_id, project_name, project_type, category, sql_account_project_code,
                    priority, status, start_date, target_end_date, updated_at)
                VALUES (
                    @ProjectId, @ProjectName, 'Admin_Internal', 'Internal', '----',
                    'Standard', 'Active', CURRENT_DATE, DATE '2099-12-31', clock_timestamp())
                ON CONFLICT (project_id) DO NOTHING;",
                new { ProjectId = $"DUTY-{codePart}", ProjectName = $"{companyName.Trim()} (Duty)" }, trans);
        }
    }

    private sealed class DispatchTemplateRow
    {
        public long? CompanyId { get; set; }
        public string CompanyName { get; set; } = string.Empty;
        public string Category { get; set; } = string.Empty;
        public string DispatchType { get; set; } = "Project";
    }

    /// <summary>Uppercase letters / digits only (e.g. "SKSB A" -> "SKSBA").</summary>
    private static string SanitizeCodePart(string? s) =>
        new string((s ?? string.Empty).Where(char.IsLetterOrDigit).ToArray()).ToUpperInvariant();

    /// <summary>iJob company segment: "SKSB B" -> "SKSB(B)", "CHK SDN BHD" -> "CHK".</summary>
    internal static string FormatIJobCompanyTag(string? companyName)
    {
        if (string.IsNullOrWhiteSpace(companyName)) return string.Empty;
        var tokens = System.Text.RegularExpressions.Regex.Split(companyName.Trim().ToUpperInvariant(), "[^A-Z0-9]+")
            .Where(t => t.Length > 0).ToList();
        if (tokens.Count > 1) tokens = tokens.Where(t => t != "SDN" && t != "BHD").ToList();
        if (tokens.Count == 0) return string.Empty;
        if (tokens.Count >= 2 && tokens[^1].Length == 1)
            return $"{string.Concat(tokens.Take(tokens.Count - 1))}({tokens[^1]})";
        return string.Concat(tokens);
    }

    private static string KeepIJobCase(string? id)
    {
        string t = (id ?? string.Empty).Trim();
        return t.StartsWith("iJob-", StringComparison.OrdinalIgnoreCase) ? "iJob-" + t[5..].ToUpperInvariant() : t.ToUpperInvariant();
    }

    private static string RewritePlaceholders(string text, Dictionary<DailyProjectSchedule, string> promoted)
    {
        if (promoted.Count == 0 || string.IsNullOrEmpty(text)) return text;
        foreach (var kv in promoted)
        {
            string placeholder = (kv.Key.ProjectID ?? string.Empty).Trim();
            if (placeholder.Length > 0) text = text.Replace(placeholder, kv.Value, StringComparison.OrdinalIgnoreCase);
        }
        return text;
    }

    /// <summary>
    /// For every staffed <c>DISPATCH:&lt;Company&gt;</c> slot, inserts a <c>Draft</c> project into <c>project_master</c> with the
    /// next free <c>{CAT}-{COMP}-{yyMM}-{NN}</c> code (iJobs: <c>iJob-{CompanyTag}-{dd/MM/yy}</c>, then <c>-02</c>, <c>-03</c>...) and records slot -&gt; code in <paramref name="promoted"/>. Unstaffed
    /// placeholders are skipped. The caller applies the codes to <c>slot.ProjectID</c> only after the transaction commits.
    /// </summary>
    private static void PromoteDispatchPlaceholders(
        IDbConnection conn, IDbTransaction trans, ScheduleRecord schedule, Dictionary<DailyProjectSchedule, string> promoted,
        out HashSet<DailyProjectSchedule> dutySlots)
    {
        promoted.Clear();
        dutySlots = new HashSet<DailyProjectSchedule>(ReferenceEqualityComparer.Instance);
        var candidates = schedule.Projects
            .Where(p => p.SlotIndex >= 0 && DailyDispatchTokens.IsPlaceholder(p.ProjectID) && p.Workers is { Count: > 0 })
            .ToList();
        if (candidates.Count == 0) return;

        DateTime date = schedule.DailyScheduleDate.ToDateTime(TimeOnly.MinValue);
        string yyMM = schedule.DailyScheduleDate.ToString("yyMM", CultureInfo.InvariantCulture);
        var serverRules = conn.Query<DispatchTemplateRow>(
            "SELECT company_id AS CompanyId, company_name AS CompanyName, category AS Category, dispatch_type AS DispatchType FROM daily_dispatch_templates;",
            transaction: trans).ToList();

        // Duty slots (workers-less staffed ones included) never touch project_master; they persist as DISPATCH:<NAME>.
        foreach (var p in schedule.Projects.Where(p => p.SlotIndex >= 0 && DailyDispatchTokens.IsPlaceholder(p.ProjectID)))
        {
            string key = DailyDispatchTokens.ExtractCompanyName(p.ProjectID).ToUpperInvariant();
            if (key.Length > 0 && IsDutyRule(schedule, serverRules, key)) dutySlots.Add(p);
        }

        foreach (var slot in candidates)
        {
            if (dutySlots.Contains(slot)) continue;
            string company = DailyDispatchTokens.ExtractCompanyName(slot.ProjectID);
            if (company.Length == 0) continue;
            string companyKey = company.ToUpperInvariant();

            var localRule = schedule.DailyDispatchRules?.FirstOrDefault(r =>
                string.Equals((r.CompanyName ?? string.Empty).Trim(), companyKey, StringComparison.OrdinalIgnoreCase));
            var serverRule = serverRules.FirstOrDefault(r =>
                string.Equals((r.CompanyName ?? string.Empty).Trim(), companyKey, StringComparison.OrdinalIgnoreCase));

            string? categoryText = localRule?.Category.ToString() ?? serverRule?.Category;
            GeneralProjectCategory category =
                Enum.TryParse<GeneralProjectCategory>(categoryText, ignoreCase: true, out var parsed) ? parsed : GeneralProjectCategory.iJob;
            if (category == GeneralProjectCategory.None) category = GeneralProjectCategory.iJob;

            long? companyId = localRule is { CompanyID: > 0 } ? localRule.CompanyID : serverRule?.CompanyId;
            if (companyId is not > 0)
                companyId = conn.ExecuteScalar<long?>(@"
                    SELECT company_id FROM company_master
                    WHERE UPPER(TRIM(short_company_name)) = @N OR UPPER(TRIM(legal_company_name)) = @N
                    ORDER BY company_id LIMIT 1;", new { N = companyKey }, trans);

            string newCode;
            if (category == GeneralProjectCategory.iJob)
            {
                string baseCode = $"iJob-{FormatIJobCompanyTag(company)}-{schedule.DailyScheduleDate.ToString("dd/MM/yy", CultureInfo.InvariantCulture)}";
                conn.Execute("SELECT pg_advisory_xact_lock(hashtext(@Prefix));", new { Prefix = baseCode.ToUpperInvariant() }, trans);
                var existingIds = conn.Query<string>(
                    "SELECT project_id FROM project_master WHERE UPPER(project_id) = UPPER(@Base) OR UPPER(project_id) LIKE UPPER(@Like);",
                    new { Base = baseCode, Like = baseCode.Replace("\\", "\\\\").Replace("_", "\\_").Replace("%", "\\%") + "-%" }, trans)
                    .Concat(promoted.Values)
                    .Where(id => id.StartsWith(baseCode, StringComparison.OrdinalIgnoreCase))
                    .ToList();
                if (existingIds.Count == 0) newCode = baseCode;
                else
                {
                    int max = 1;
                    string sfx = baseCode + "-";
                    foreach (var id in existingIds)
                        if (id.StartsWith(sfx, StringComparison.OrdinalIgnoreCase) &&
                            int.TryParse(id.AsSpan(sfx.Length), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > max)
                            max = n;
                    newCode = $"{baseCode}-{(max + 1).ToString("00", CultureInfo.InvariantCulture)}";
                }
            }
            else
            {
            string prefix = $"{category.ToString().ToUpperInvariant()}-{SanitizeCodePart(company)}-{yyMM}-";

            // Serialize code allocation per prefix across concurrent savers (released at commit / rollback).
            conn.Execute("SELECT pg_advisory_xact_lock(hashtext(@Prefix));", new { Prefix = prefix }, trans);
            var existing = conn.Query<string>(
                "SELECT project_id FROM project_master WHERE project_id LIKE @Like;",
                new { Like = prefix.Replace("_", "\\_").Replace("%", "\\%") + "%" }, trans);
            int max = 0;
            foreach (var id in existing)
                if (int.TryParse(id.AsSpan(prefix.Length), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > max)
                    max = n;
            foreach (var code in promoted.Values)
                if (code.StartsWith(prefix, StringComparison.Ordinal) &&
                    int.TryParse(code.AsSpan(prefix.Length), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > max)
                    max = n;

            newCode = prefix + (max + 1).ToString("00", CultureInfo.InvariantCulture);
            }
            var today = DateOnly.FromDateTime(DateTime.Today);
            var dispatchDate = schedule.DailyScheduleDate;
            string initialStatus = dispatchDate > today ? "Planned" : (dispatchDate == today ? "Active" : "Pending_Proof");
            // Default PIC from user_pic_scopes (guarded: table may not exist yet).
            string defaultPic = string.Empty;
            if (companyId is > 0 && conn.ExecuteScalar<string?>("SELECT to_regclass('user_pic_scopes')::text", transaction: trans) != null)
                defaultPic = conn.ExecuteScalar<string?>(@"
                    SELECT pic_name FROM user_pic_scopes
                    WHERE is_default = TRUE AND company_id = @CompanyId AND LOWER(category) = LOWER(@Category)
                    ORDER BY id LIMIT 1;", new { CompanyId = companyId, Category = category.ToString() }, trans) ?? string.Empty;

            conn.Execute(@"
                INSERT INTO project_master (
                    project_id, project_name, project_type, category, sql_account_project_code, priority, status,
                    company_id, company_name, start_date, target_end_date, pic, updated_at)
                VALUES (
                    @ProjectId, '', 'None', @Category, '', 'Standard', @Status,
                    @CompanyId, @CompanyName, @D, @D, @Pic, clock_timestamp());",
                new
                {
                    ProjectId = newCode,
                    Category = category.ToString(),
                    CompanyId = companyId,
                    CompanyName = (localRule?.CompanyName ?? serverRule?.CompanyName ?? company).Trim(),
                    D = date,
                    Status = initialStatus,
                    Pic = defaultPic
                }, trans);

            promoted[slot] = newCode;
            AppLogger.Info($"[ServerDispatcher] Daily Dispatch '{company}' promoted to {initialStatus} project {newCode} ({schedule.DailyScheduleDate:yyyy-MM-dd}).");
        }
    }

    /// <summary>True when the matching rule (local first, then server) for <paramref name="companyKey"/> is a Duty.</summary>
    private static bool IsDutyRule(ScheduleRecord schedule, List<DispatchTemplateRow> serverRules, string companyKey)
    {
        var localRule = schedule.DailyDispatchRules?.FirstOrDefault(r =>
            string.Equals((r.CompanyName ?? string.Empty).Trim(), companyKey, StringComparison.OrdinalIgnoreCase));
        if (localRule != null) return localRule.IsDuty;
        var serverRule = serverRules.FirstOrDefault(r =>
            string.Equals((r.CompanyName ?? string.Empty).Trim(), companyKey, StringComparison.OrdinalIgnoreCase));
        return serverRule != null &&
               (string.Equals(serverRule.Category?.Trim(), "Duty", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(serverRule.DispatchType?.Trim(), "Duty", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Applies committed placeholder -&gt; Draft code promotions to the in-memory record. Returns promotions applied.</summary>
    private static int ApplyPromotions(ScheduleRecord schedule, Dictionary<DailyProjectSchedule, string> promoted)
    {
        if (promoted.Count == 0) return 0;
        foreach (var a in schedule.WorkerAttendance)
            a.PlannedProjects = RewritePlaceholders(a.PlannedProjects ?? string.Empty, promoted);
        foreach (var kv in promoted) kv.Key.ProjectID = kv.Value;
        return promoted.Count;
    }

    // =========================================================================
    // 2b. SQL PAYROLL CALENDAR MIRROR (public holidays + date-scoped leaves)
    // =========================================================================
    private const string SqlPublicHolidayUpsert = @"
        INSERT INTO public_holidays (holiday_date, description, updated_at)
        VALUES (@HolidayDate, @Description, CURRENT_TIMESTAMP)
        ON CONFLICT (holiday_date) DO UPDATE SET
            description = EXCLUDED.description,
            updated_at  = CURRENT_TIMESTAMP
        WHERE public_holidays.description IS DISTINCT FROM EXCLUDED.description;";

    /// <summary>
    /// Syncs the optional "Public Holidays" sheet into <c>public_holidays</c> (upsert + delete removed dates).
    /// No-op when the workbook has no such sheet, so older templates never wipe the table.
    /// </summary>
    private static int SyncPublicHolidays(IDbConnection conn, IDbTransaction trans, IEnumerable<PublicHolidayRecord>? holidays, bool sheetPresent)
    {
        if (!sheetPresent) return 0;

        var rows = (holidays ?? Enumerable.Empty<PublicHolidayRecord>())
            .Where(h => h.HolidayDate.Year > 2000)
            .GroupBy(h => h.HolidayDate)
            .Select(g => new
            {
                HolidayDate = g.Key.ToDateTime(TimeOnly.MinValue),
                Description = (g.Last().Description ?? string.Empty).Trim()
            })
            .ToList();

        if (rows.Count == 0)
        {
            conn.Execute("DELETE FROM public_holidays;", transaction: trans);
            return 0;
        }

        int written = conn.Execute(SqlPublicHolidayUpsert, rows, trans);
        conn.Execute("DELETE FROM public_holidays WHERE NOT (holiday_date = ANY(@KeepDates));",
            new { KeepDates = rows.Select(r => r.HolidayDate).ToArray() }, trans);
        return written;
    }

    private const string SqlStaffLeaveUpsert = @"
        INSERT INTO staff_leaves (payroll_dockey, staff_id, leave_date, leave_type, leave_day, description, updated_at)
        VALUES (@DocKey, @StaffId, @LeaveDate, @LeaveType, @LeaveDay, @Description, CURRENT_TIMESTAMP)
        ON CONFLICT (payroll_dockey) DO UPDATE SET
            staff_id    = EXCLUDED.staff_id,
            leave_date  = EXCLUDED.leave_date,
            leave_type  = EXCLUDED.leave_type,
            leave_day   = EXCLUDED.leave_day,
            description = EXCLUDED.description,
            updated_at  = CURRENT_TIMESTAMP
        WHERE staff_leaves.staff_id    IS DISTINCT FROM EXCLUDED.staff_id
           OR staff_leaves.leave_date  IS DISTINCT FROM EXCLUDED.leave_date
           OR staff_leaves.leave_type  IS DISTINCT FROM EXCLUDED.leave_type
           OR staff_leaves.leave_day   IS DISTINCT FROM EXCLUDED.leave_day
           OR staff_leaves.description IS DISTINCT FROM EXCLUDED.description;";

    /// <summary>
    /// Mirrors SQL Payroll public holidays into <c>public_holidays</c> (upsert by date; SQL Payroll is authoritative
    /// but rows are never hard-deleted, so history survives a calendar clean-up there). Returns rows written.
    /// </summary>
    public static int UpsertPublicHolidays(IEnumerable<PayrollHolidayRow> holidays)
    {
        EnsureScheduleSchema();
        var rows = (holidays ?? Enumerable.Empty<PayrollHolidayRow>())
            .GroupBy(h => h.HolidayDate)
            .Select(g => new
            {
                HolidayDate = g.Key.ToDateTime(TimeOnly.MinValue),
                Description = (g.OrderByDescending(h => h.AutoKey).First().Description ?? string.Empty).Trim()
            })
            .ToList();
        if (rows.Count == 0) return 0;

        int written = 0;
        Db.ExecuteInTransaction((conn, trans) => { written = conn.Execute(SqlPublicHolidayUpsert, rows, trans); });
        AppLogger.Info($"[ServerDispatcher] public_holidays synced: {written}/{rows.Count} row(s) written.");
        return written;
    }

    /// <summary>Standalone read of <c>public_holidays</c> (optionally one calendar year), ordered by date.</summary>
    public static List<PublicHolidayRecord> GetPublicHolidays(int? year = null)
    {
        EnsureScheduleSchema();
        var list = new List<PublicHolidayRecord>();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            var rows = conn.Query(
                year.HasValue
                    ? "SELECT holiday_date, description FROM public_holidays WHERE EXTRACT(YEAR FROM holiday_date) = @Year ORDER BY holiday_date;"
                    : "SELECT holiday_date, description FROM public_holidays ORDER BY holiday_date;",
                new { Year = (double?)year }, trans);
            foreach (var r in rows)
                list.Add(new PublicHolidayRecord
                {
                    HolidayDate = DateOnly.FromDateTime((DateTime)r.holiday_date),
                    Description = (string?)r.description ?? string.Empty
                });
        });
        return list;
    }

    /// <summary>Inserts/updates a single holiday by date. Returns rows written (0 when unchanged).</summary>
    public static int UpsertPublicHoliday(DateOnly date, string description)
    {
        EnsureScheduleSchema();
        int written = 0;
        var p = new { HolidayDate = date.ToDateTime(TimeOnly.MinValue), Description = (description ?? string.Empty).Trim() };
        Db.ExecuteInTransaction((conn, trans) => { written = conn.Execute(SqlPublicHolidayUpsert, p, trans); });
        return written;
    }

    /// <summary>Explicitly deletes one holiday by date. Returns true when a row was removed.</summary>
    public static bool DeletePublicHoliday(DateOnly date)
    {
        EnsureScheduleSchema();
        int n = 0;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            n = conn.Execute("DELETE FROM public_holidays WHERE holiday_date = @HolidayDate;",
                new { HolidayDate = date.ToDateTime(TimeOnly.MinValue) }, trans);
        });
        return n > 0;
    }

    /// <summary>
    /// Copies holidays from <paramref name="sourceYear"/> to <paramref name="targetYear"/> (same month/day);
    /// existing target dates are never overwritten. Feb 29 is skipped when the target is not a leap year.
    /// </summary>
    public static int CopyPublicHolidaysToYear(int sourceYear, int targetYear)
    {
        if (sourceYear == targetYear || targetYear < 2000) return 0;
        int written = 0;
        foreach (var h in GetPublicHolidays(sourceYear))
        {
            if (h.HolidayDate.Month == 2 && h.HolidayDate.Day == 29 && !DateTime.IsLeapYear(targetYear)) continue;
            var target = new DateOnly(targetYear, h.HolidayDate.Month, h.HolidayDate.Day);
            Db.ExecuteInTransaction((conn, trans) =>
            {
                written += conn.Execute(
                    @"INSERT INTO public_holidays (holiday_date, description, updated_at)
                      VALUES (@HolidayDate, @Description, CURRENT_TIMESTAMP)
                      ON CONFLICT (holiday_date) DO NOTHING;",
                    new { HolidayDate = target.ToDateTime(TimeOnly.MinValue), h.Description }, trans);
            });
        }
        return written;
    }

    /// <summary>
    /// Makes <c>staff_leaves</c> for <paramref name="date"/> match SQL Payroll: upserts by <c>payroll_dockey</c> and
    /// deletes rows of that date no longer present in SQL Payroll (a cache, not user data). Returns rows upserted.
    /// </summary>
    public static int ReplaceLeavesForDate(DateOnly date, IEnumerable<StaffLeaveEntry> leaves)
    {
        EnsureScheduleSchema();
        DateTime d = date.ToDateTime(TimeOnly.MinValue);
        var rows = (leaves ?? Enumerable.Empty<StaffLeaveEntry>())
            .Where(l => l != null && l.DocKey > 0 && l.StaffID > 0 && l.LeaveDate == date)
            .GroupBy(l => l.DocKey)
            .Select(g => g.Last())
            .Select(l => new
            {
                l.DocKey,
                StaffId = l.StaffID,
                LeaveDate = d,
                LeaveType = (l.LeaveType ?? string.Empty).Trim(),
                l.LeaveDay,
                Description = (l.Description ?? string.Empty).Trim()
            })
            .ToList();
        long[] activeKeys = rows.Select(r => r.DocKey).ToArray();

        int written = 0;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            // Manual Staff Manager leaves (payroll_dockey NULL) are user data, not cache: never delete them here.
            conn.Execute("DELETE FROM staff_leaves WHERE leave_date = @D AND payroll_dockey IS NOT NULL AND payroll_dockey != ALL(@ActiveKeys);",
                new { D = d, ActiveKeys = activeKeys }, trans);
            if (rows.Count > 0) written = conn.Execute(SqlStaffLeaveUpsert, rows, trans);
        });
        return written;
    }

    /// <summary>
    /// Records the SQL Payroll holiday flag on an EXISTING <c>daily_schedule_settings</c> row without touching
    /// <c>updated_at</c>, so the date's board concurrency token is unaffected. New dates get the flag on save.
    /// </summary>
    public static void UpdateScheduleHolidayFlag(DateOnly date, bool isHoliday)
    {
        EnsureScheduleSchema();
        SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.TryEnsureSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            int updated = conn.Execute(
                "UPDATE daily_schedule_settings SET is_holiday = @IsHoliday WHERE schedule_date = @D AND is_holiday IS DISTINCT FROM @IsHoliday;",
                new { D = date.ToDateTime(TimeOnly.MinValue), IsHoliday = isHoliday }, trans);
            if (updated > 0)
                SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.RecordHistory(conn, trans,
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleSettingsTableKey,
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleSettingsRowKey(date),
                    "Is Holiday", isHoliday ? "false" : "true", isHoliday ? "true" : "false", changedBy: "SQL Payroll", via: "payroll_sync");
        });
    }

    // =========================================================================
    // 3. LEGACY / OFFLINE SCHEDULE PERSISTENCE (upsert-only, single transaction)
    // =========================================================================
    /// <summary>
    /// Persists one working date plus the global reference tables (offline pending upload / generic dispatch):
    /// date-scoped board slots and daily attendances are reconciled for <see cref="ScheduleRecord.DailyScheduleDate"/>;
    /// worker preferences, teams, skills and project skill requirements are upsert-only (never hard-deleted);
    /// attendance entries are append-only (a wrong punch is voided by clearing "Is Approved").
    /// </summary>
    public static void PersistSchedule(ScheduleRecord schedule)
    {
        EnsureScheduleSchema();

        // ModifiedAttendanceEntries == null (offline pending upload / no baseline) => safe full upsert.
        var entrySource = schedule.ModifiedAttendanceEntries ?? schedule.AttendanceEntries;
        int entriesUpserted = 0;
        (int Slots, int Attendances) written = (0, 0);

        var prefs = DistinctBy(schedule.Preferences.Where(IsValidPreference), p => p.StaffID.ToString(CultureInfo.InvariantCulture))
            .Select(p => ToPreferenceRow(p)).ToList();
        var teams = DistinctBy(schedule.Teams.Where(IsValidTeam), t => t.TeamName.Trim().ToUpperInvariant())
            .Select(t => ToTeamRow(t)).ToList();
        var skills = DistinctBy((schedule.Skills ?? new List<ScheduleSkillRecord>()).Where(IsValidScheduleSkill), s => s.SkillName.Trim().ToUpperInvariant())
            .Select(s => ToScheduleSkillRow(s)).ToList();
        var projSkillReqs = DistinctBy((schedule.ProjectSkillRequirements ?? new List<ProjectSkillRequirement>()).Where(IsValidProjectSkillRequirement), r => r.ProjectType.ToString())
            .Select(r => ToProjectSkillRequirementRow(r)).ToList();

        var promoted = new Dictionary<DailyProjectSchedule, string>(ReferenceEqualityComparer.Instance);
        int dispatchRules = 0;

        SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.TryEnsureSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            dispatchRules = UpsertDailyDispatchRules(conn, trans, schedule.DailyDispatchRules);
            SyncPublicHolidays(conn, trans, schedule.PublicHolidays, schedule.HasPublicHolidaysSheet);
            written = WriteScheduleDateScoped(conn, trans, schedule, promoted);

            // Reference tables: upsert-only (no hard deletes; rows missing from the workbook are kept).
            if (teams.Count > 0) conn.Execute(SqlTeamUpsert, teams, trans);
            if (prefs.Count > 0) conn.Execute(SqlPrefUpsert, prefs, trans);
            if (skills.Count > 0) conn.Execute(SqlSkillUpsert, skills, trans);
            if (projSkillReqs.Count > 0) conn.Execute(SqlProjSkillReqUpsert, projSkillReqs, trans);

            entriesUpserted = UpsertAttendanceEntriesBulk(conn, trans, entrySource);
        });
        int promotedCount = ApplyPromotions(schedule, promoted);

        AppLogger.Info(
            $"[PostgreSQL Upload - Schedule {schedule.DailyScheduleDate:yyyy-MM-dd}] " +
            $"dayStart={schedule.DayStartTime:HH:mm}, lateCutOff={schedule.LateCutOffTime:HH:mm}, otStart={schedule.OTStartTime:HH:mm}, " +
            $"slots={written.Slots}, attendances={written.Attendances}, entries={entriesUpserted}/{schedule.AttendanceEntries.Count}, prefs={prefs.Count}, teams={teams.Count}, skills={skills.Count}, projSkillReqs={projSkillReqs.Count}, " +
            $"dispatchRules={dispatchRules}, draftsCreated={promotedCount}");
    }

    private static IEnumerable<T> DistinctBy<T>(IEnumerable<T> rows, Func<T, string> key)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var r in rows)
            if (seen.Add(key(r))) yield return r;
    }

    // =========================================================================
    // 4. DELTA SAVE WITH OPTIMISTIC CONCURRENCY
    // =========================================================================
    private sealed class ScheduleRefSpec<T>
    {
        public string DbTable { get; init; } = string.Empty;
        public string ExcelTable { get; init; } = string.Empty;
        public string KeyHeader { get; init; } = string.Empty;
        public string Label { get; init; } = string.Empty;
        public Func<T, bool> IsValid { get; init; } = _ => true;
        /// <summary>Raw key as typed in the Excel key column (also the dedupe key after upper-casing).</summary>
        public Func<T, string> RawKey { get; init; } = _ => string.Empty;
        public Func<T, DateTime?, object> ToParams { get; init; } = (_, _) => new { };
        public string Upsert { get; init; } = string.Empty;
        public string InsertIfAbsent { get; init; } = string.Empty;
        public string ConditionalUpdate { get; init; } = string.Empty;
        /// <summary>Returns the server <c>updated_at</c> for the row; parameter <c>@Key</c>.</summary>
        public string ServerUpdatedAtSql { get; init; } = string.Empty;
        public Func<T, object> KeyParam { get; init; } = _ => new { };
        public Func<IDbConnection, IDbTransaction, T, List<FieldConflict>> Diff { get; init; } = (_, _, _) => new List<FieldConflict>();
    }

    private static readonly ScheduleRefSpec<TeamRecord> TeamRefSpec = new()
    {
        DbTable = "teams_master", ExcelTable = "TeamTable", KeyHeader = "Team Name", Label = "Team",
        IsValid = IsValidTeam, RawKey = t => (t.TeamName ?? string.Empty).Trim(), ToParams = ToTeamRow,
        Upsert = SqlTeamUpsert, InsertIfAbsent = SqlTeamInsertIfAbsent, ConditionalUpdate = SqlTeamConditionalUpdate,
        ServerUpdatedAtSql = "SELECT updated_at FROM teams_master WHERE LOWER(team_name) = LOWER(@Key) LIMIT 1;",
        KeyParam = t => new { Key = (t.TeamName ?? string.Empty).Trim() },
        Diff = ConflictDiff.ForTeam
    };

    private static readonly ScheduleRefSpec<WorkerPreference> PreferenceRefSpec = new()
    {
        DbTable = "worker_preferences", ExcelTable = "WorkerPreferencesTable", KeyHeader = "Staff ID", Label = "Worker Preference",
        IsValid = IsValidPreference, RawKey = p => p.StaffID.ToString(CultureInfo.InvariantCulture), ToParams = ToPreferenceRow,
        Upsert = SqlPrefUpsert, InsertIfAbsent = SqlPrefInsertIfAbsent, ConditionalUpdate = SqlPrefConditionalUpdate,
        ServerUpdatedAtSql = "SELECT updated_at FROM worker_preferences WHERE staff_id = @Key;",
        KeyParam = p => new { Key = p.StaffID },
        Diff = ConflictDiff.ForPreference
    };

    private static readonly ScheduleRefSpec<ScheduleSkillRecord> SkillRefSpec = new()
    {
        DbTable = "lookup_schedule_skills", ExcelTable = "SkillsTable", KeyHeader = "Skills", Label = "Skill",
        IsValid = IsValidScheduleSkill, RawKey = s => (s.SkillName ?? string.Empty).Trim(), ToParams = ToScheduleSkillRow,
        Upsert = SqlSkillUpsert, InsertIfAbsent = SqlSkillInsertIfAbsent, ConditionalUpdate = SqlSkillConditionalUpdate,
        ServerUpdatedAtSql = "SELECT updated_at FROM lookup_schedule_skills WHERE LOWER(skill_name) = LOWER(@Key) LIMIT 1;",
        KeyParam = s => new { Key = (s.SkillName ?? string.Empty).Trim() },
        Diff = ConflictDiff.ForSkill
    };

    private static readonly ScheduleRefSpec<ProjectSkillRequirement> ProjSkillReqRefSpec = new()
    {
        DbTable = "project_skill_requirements", ExcelTable = "ProjectRequirementsTable", KeyHeader = "Project Type", Label = "Project Requirement",
        IsValid = IsValidProjectSkillRequirement, RawKey = r => r.ProjectType.ToString(), ToParams = ToProjectSkillRequirementRow,
        Upsert = SqlProjSkillReqUpsert, InsertIfAbsent = SqlProjSkillReqInsertIfAbsent, ConditionalUpdate = SqlProjSkillReqConditionalUpdate,
        ServerUpdatedAtSql = "SELECT updated_at FROM project_skill_requirements WHERE project_type = @Key;",
        KeyParam = r => new { Key = r.ProjectType.ToString() },
        Diff = ConflictDiff.ForProjectSkillRequirement
    };

    /// <summary>
    /// Writes one reference table's delta: fallback rows are upserted; Added rows are inserted only when absent;
    /// Modified rows are updated only when the server <c>updated_at</c> still matches the baseline. Never deletes.
    /// </summary>
    private static void ApplyScheduleRefDelta<T>(
        IDbConnection conn, IDbTransaction trans, ScheduleRefSpec<T> spec, TableDelta<T> delta,
        bool forceOverwrite, List<ConcurrencyConflict> conflicts)
    {
        string DedupeKey(T r) => spec.RawKey(r).ToUpperInvariant();

        var fallback = DistinctBy(delta.FallbackUpsert.Where(spec.IsValid), DedupeKey).Select(r => spec.ToParams(r, null)).ToList();
        if (fallback.Count > 0) conn.Execute(spec.Upsert, fallback, trans);

        void AddConflict(T r, string what, DateTime? expected)
        {
            string key = spec.RawKey(r);
            DateTime? serverTs = null;
            bool useSp = trans != null;
            try
            {
                if (useSp) conn.Execute("SAVEPOINT sp_sched_ref_ts;", transaction: trans);
                serverTs = conn.ExecuteScalar<DateTime?>(spec.ServerUpdatedAtSql, spec.KeyParam(r), trans);
                if (useSp) conn.Execute("RELEASE SAVEPOINT sp_sched_ref_ts;", transaction: trans);
            }
            catch (Exception ex)
            {
                if (useSp) { try { conn.Execute("ROLLBACK TO SAVEPOINT sp_sched_ref_ts;", transaction: trans); } catch { } }
                AppLogger.Warn($"[ServerDispatcher] {spec.DbTable} updated_at lookup failed: {ex.Message}"); }

            conflicts.Add(new ConcurrencyConflict(spec.DbTable, $"{spec.Label} {key}",
                $"{spec.Label} '{key}' {what}",
                expected, serverTs,
                ExcelTableName: spec.ExcelTable,
                KeyColumnHeader: spec.KeyHeader,
                RawKeyValue: key,
                FieldDiffs: spec.Diff(conn, trans, r)));
        }

        foreach (var r in DistinctBy(delta.Added.Where(spec.IsValid), DedupeKey))
        {
            if (forceOverwrite)
            {
                conn.Execute(spec.Upsert, spec.ToParams(r, null), trans);
                continue;
            }
            if (conn.Execute(spec.InsertIfAbsent, spec.ToParams(r, null), trans) == 0)
                AddConflict(r, "already exists on the server (added by another user).", null);
        }

        var seenModified = new HashSet<string>(StringComparer.Ordinal);
        foreach (var item in delta.Modified.Where(m => spec.IsValid(m.Record)))
        {
            var r = item.Record;
            if (!seenModified.Add(DedupeKey(r))) continue;

            if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
            {
                if (conn.Execute(spec.ConditionalUpdate, spec.ToParams(r, item.ExpectedUpdatedAt), trans) == 0)
                    AddConflict(r, "was modified on the server by another user.", item.ExpectedUpdatedAt);
            }
            else
            {
                conn.Execute(spec.Upsert, spec.ToParams(r, null), trans);
            }
        }
    }

    /// <summary>
    /// Delta save for one working date: the four global reference tables write only Added / Modified rows (never
    /// hard-deleted) under row-level <c>updated_at</c> checks; attendance entries stay append-only; the date-scoped
    /// board / settings / daily attendance are rewritten only when they changed, guarded by the date's
    /// MAX(updated_at). Any conflict throws <see cref="ConcurrencyConflictException"/> so the whole batch rolls back.
    /// <paramref name="forceOverwrite"/> skips every check.
    /// </summary>
    /// <returns>Number of <c>DISPATCH:*</c> placeholders promoted to new Draft projects.</returns>
    public static int PersistScheduleDelta(ScheduleDeltaPayload delta, bool forceOverwrite = false)
    {
        EnsureScheduleSchema();

        var schedule = delta.Schedule;
        DateTime date = schedule.DailyScheduleDate.ToDateTime(TimeOnly.MinValue);
        var entrySource = schedule.ModifiedAttendanceEntries ?? schedule.AttendanceEntries;
        bool hasStaffedPlaceholder = schedule.Projects.Any(p => DailyDispatchTokens.IsPlaceholder(p.ProjectID) && p.Workers is { Count: > 0 });
        bool writeBoard = !delta.HasDateBaseline || delta.BoardOrAttendanceChanged || forceOverwrite || hasStaffedPlaceholder;
        int entriesUpserted = 0;
        (int Slots, int Attendances) written = (0, 0);
        var promoted = new Dictionary<DailyProjectSchedule, string>(ReferenceEqualityComparer.Instance);

        SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.TryEnsureSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            var conflicts = new List<ConcurrencyConflict>();

            // a0. Daily Dispatch templates (upsert-only; no-op when the optional sheet is absent).
            UpsertDailyDispatchRules(conn, trans, schedule.DailyDispatchRules);
            SyncPublicHolidays(conn, trans, schedule.PublicHolidays, schedule.HasPublicHolidaysSheet);

            // a. Global reference tables (teams first: preferences reference them by name).
            ApplyScheduleRefDelta(conn, trans, TeamRefSpec, delta.Teams, forceOverwrite, conflicts);
            ApplyScheduleRefDelta(conn, trans, PreferenceRefSpec, delta.Preferences, forceOverwrite, conflicts);
            ApplyScheduleRefDelta(conn, trans, SkillRefSpec, delta.Skills, forceOverwrite, conflicts);
            ApplyScheduleRefDelta(conn, trans, ProjSkillReqRefSpec, delta.ProjectSkillRequirements, forceOverwrite, conflicts);

            // b. Attendance entries: append-only delta upsert.
            entriesUpserted = UpsertAttendanceEntriesBulk(conn, trans, entrySource);

            // c. Date-scoped board + settings + daily attendance (untouched when only reference tables changed).
            if (writeBoard)
            {
                bool boardConflict = false;
                if (delta.HasDateBaseline && delta.BoardOrAttendanceChanged && !forceOverwrite)
                {
                    DateTime? serverMax = conn.ExecuteScalar<DateTime?>(SqlScheduleBoardMaxUpdatedAt, new { ScheduleDate = date }, trans);
                    if (serverMax.HasValue &&
                        (!delta.ExpectedBoardMaxUpdatedAt.HasValue ||
                         Math.Abs((serverMax.Value - delta.ExpectedBoardMaxUpdatedAt.Value).TotalSeconds) >= 0.001))
                    {
                        boardConflict = true;
                        conflicts.Add(new ConcurrencyConflict(
                            "daily_project_schedules",
                            $"Schedule {schedule.DailyScheduleDate:yyyy-MM-dd}",
                            $"Daily Schedule / Attendance for {schedule.DailyScheduleDate:dd/MM/yyyy} was modified on the server by another user.",
                            delta.ExpectedBoardMaxUpdatedAt,
                            serverMax,
                            ExcelTableName: "DailyAttendanceTable",
                            KeyColumnHeader: "",
                            RawKeyValue: schedule.DailyScheduleDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));
                    }
                }

                if (!boardConflict) written = WriteScheduleDateScoped(conn, trans, schedule, promoted);
            }

            // d. Any conflict rolls back the whole batch (ExecuteInTransaction catches, rolls back, rethrows).
            if (conflicts.Count > 0) throw new ConcurrencyConflictException(conflicts);
        });
        int promotedCount = ApplyPromotions(schedule, promoted);

        static string Stats<T>(string name, TableDelta<T> d) =>
            $"{name} +{d.Added.Count}/~{d.Modified.Count}/fallback {d.FallbackUpsert.Count}/={d.UnchangedCount}";

        AppLogger.Info(
            $"[ServerDispatcher] Schedule delta saved {schedule.DailyScheduleDate:yyyy-MM-dd} (force={forceOverwrite}): " +
            $"{Stats("teams", delta.Teams)}; {Stats("prefs", delta.Preferences)}; {Stats("skills", delta.Skills)}; " +
            $"{Stats("projSkillReqs", delta.ProjectSkillRequirements)}; entries={entriesUpserted}; " +
            (writeBoard ? $"board slots={written.Slots}, attendances={written.Attendances}, draftsCreated={promotedCount}." : "board unchanged (skipped)."));
        return promotedCount;
    }

    // =========================================================================
    // 5. SCHEDULE CONFLICT FIELD DIFFS ("Keep Server Values" cell write-back)
    // =========================================================================
    private static partial class ConflictDiff
    {
        public static List<FieldConflict> ForPreference(IDbConnection conn, IDbTransaction trans, WorkerPreference local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM worker_preferences WHERE staff_id = @Key;", new { Key = local.StaffID });
            if (row == null) return diffs;

            AddList(diffs, "Team", Arr(row, "team"), local.Team);
            AddText(diffs, "Primary Skill", Text(row, "primary_skill"), local.PrimarySkill);
            AddList(diffs, "Other Skills", Arr(row, "other_skills"), local.OtherSkills);
            AddList(diffs, "Blacklisted Skills", Arr(row, "blacklisted_skills"), local.BlacklistedSkills);
            AddParsedEnum(diffs, "Preferred Vehicle Type", Text(row, "preferred_vehicle_type"), local.PreferredVehicleType);
            AddText(diffs, "Dedicated Vehicle Plate", Text(row, "dedicated_vehicle_plate").ToUpperInvariant(),
                (local.DedicatedVehiclePlate ?? string.Empty).Trim().ToUpperInvariant());

            int serverMax = int.TryParse(Text(row, "max_days_per_week"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int m) ? m : 0;
            Add(diffs, "Max days a week", serverMax.ToString(CultureInfo.InvariantCulture),
                Math.Max(0, local.MaxDaysPerWeek).ToString(CultureInfo.InvariantCulture), serverMax);

            AddParsedEnum(diffs, "Rest Day Preference", Text(row, "rest_day_preference"), local.RestDayPreference);
            AddText(diffs, "Home Store", Text(row, "home_store"), NormalizeHomeStore(local.HomeStore));
            return diffs;
        }

        public static List<FieldConflict> ForTeam(IDbConnection conn, IDbTransaction trans, TeamRecord local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, @"
                SELECT t.*, COALESCE(NULLIF(TRIM(s.nickname), ''), NULLIF(TRIM(s.short_name), ''), s.staff_name, '') AS leader_name
                FROM teams_master t LEFT JOIN staff_master s ON s.staff_id = t.team_leader_staff_id
                WHERE LOWER(t.team_name) = LOWER(@Key) LIMIT 1;",
                new { Key = (local.TeamName ?? string.Empty).Trim() });
            if (row == null) return diffs;

            long serverLeader = long.TryParse(Text(row, "team_leader_staff_id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) ? id : 0;
            if (serverLeader != local.TeamLeaderStaffID)
            {
                string serverName = Text(row, "leader_name");
                if (serverName.Length == 0 && serverLeader > 0) serverName = serverLeader.ToString(CultureInfo.InvariantCulture);
                Add(diffs, "Team Leader", ShowText(serverName), ShowText(local.TeamLeader), serverName.Length == 0 ? null : serverName);
            }

            AddList(diffs, "Default Vehicles",
                Arr(row, "default_vehicles").Select(v => v.ToUpperInvariant()).ToList(),
                (local.DefaultVehicles ?? new List<string>()).Select(v => (v ?? string.Empty).ToUpperInvariant()).ToList());

            AddText(diffs, "Team Colour", Text(row, "team_colour").Trim().ToUpperInvariant(), (local.TeamColour ?? string.Empty).Trim().ToUpperInvariant());

            var serverIds = Raw(row, "member_staff_ids") switch
            {
                IEnumerable<long> e => e.ToList(),
                _ => new List<long>()
            };
            AddList(diffs, "Team Members",
                serverIds.Where(i => i > 0).Distinct().OrderBy(i => i).Select(i => i.ToString(CultureInfo.InvariantCulture)).ToList(),
                (local.MemberStaffIDs ?? new List<long>()).Where(i => i > 0).Distinct().OrderBy(i => i).Select(i => i.ToString(CultureInfo.InvariantCulture)).ToList());
            return diffs;
        }

        public static List<FieldConflict> ForSkill(IDbConnection conn, IDbTransaction trans, ScheduleSkillRecord local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM lookup_schedule_skills WHERE LOWER(skill_name) = LOWER(@Key) LIMIT 1;",
                new { Key = (local.SkillName ?? string.Empty).Trim() });
            if (row == null) return diffs;

            AddText(diffs, "Display Icon", Text(row, "display_icon"), local.DisplayIcon);
            return diffs;
        }

        public static List<FieldConflict> ForProjectSkillRequirement(IDbConnection conn, IDbTransaction trans, ProjectSkillRequirement local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM project_skill_requirements WHERE project_type = @Key;",
                new { Key = local.ProjectType.ToString() });
            if (row == null) return diffs;

            AddList(diffs, "Required Skills", Arr(row, "required_skills"), local.Skills);
            static List<string> Vehicles(IEnumerable<string> raw) => raw
                .Select(v => Enum.TryParse<VehicleType>(v, ignoreCase: true, out var vt) ? vt : VehicleType.None)
                .Where(v => v != VehicleType.None)
                .Distinct()
                .Select(v => v.ToString())
                .ToList();
            AddList(diffs, "Required Vehicles", Vehicles(Arr(row, "required_vehicles")),
                Vehicles((local.Vehicles ?? new List<VehicleType>()).Select(v => v.ToString())));
            return diffs;
        }

        // --- Schedule-specific diff collection (shared Add / AddText / AddParsedEnum / ShowText / QueryRow / Raw / Text live in Database.ServerDispatcher.cs) ---
        /// <summary>Multi-select cells: comma-separated, blanks dropped.</summary>
        private static void AddList(List<FieldConflict> diffs, string header, IEnumerable<string>? server, IEnumerable<string>? local)
        {
            string s = string.Join(", ", CleanList(server));
            string l = string.Join(", ", CleanList(local));
            Add(diffs, header, ShowText(s), ShowText(l), s.Length == 0 ? null : s);
        }

        // --- Server row access ---
        private static List<string> Arr(IDictionary<string, object> row, string col) => Raw(row, col) switch
        {
            string[] a => a.ToList(),
            IEnumerable<string> e => e.ToList(),
            _ => new List<string>()
        };
    }

    // =========================================================================
    // 6. ATTENDANCE ENTRY ROWS (bulk UNNEST, shared by the save path and the terminal sync)
    // =========================================================================
    private const string SqlEntryBulkInsertSelect = @"
        INSERT INTO attendance_entries (entry_date, entry_time, staff_id, project_id, entry_type, source, override_reason, whatsapp_picture,
                                        review_status, review_reason, reviewed_by, reviewed_at, checkin_location)
        SELECT t.entry_date::date, t.entry_time::time, t.staff_id, t.project_id, t.entry_type, t.source, t.override_reason, t.whatsapp_picture,
               t.review_status, NULLIF(t.review_reason, ''), NULLIF(t.reviewed_by, ''), NULLIF(t.reviewed_at, '')::timestamptz, t.checkin_location
        FROM UNNEST(
            @EntryDates::text[], @EntryTimes::text[], @StaffIds::bigint[], @ProjectIds::text[], @EntryTypes::text[],
            @Sources::text[], @OverrideReasons::text[], @WhatsappPictures::text[],
            @ReviewStatuses::text[], @ReviewReasons::text[], @ReviewedBys::text[], @ReviewedAts::text[], @CheckInLocations::text[])
            AS t(entry_date, entry_time, staff_id, project_id, entry_type, source, override_reason, whatsapp_picture,
                 review_status, review_reason, reviewed_by, reviewed_at, checkin_location)";

    private const string SqlEntryBulkUpsert = SqlEntryBulkInsertSelect + @"
        ON CONFLICT (entry_date, entry_time, staff_id, entry_type, source) DO UPDATE SET
            project_id       = EXCLUDED.project_id,
            override_reason  = EXCLUDED.override_reason,
            whatsapp_picture = EXCLUDED.whatsapp_picture,
            review_status    = EXCLUDED.review_status,
            review_reason    = EXCLUDED.review_reason,
            reviewed_by      = EXCLUDED.reviewed_by,
            reviewed_at      = EXCLUDED.reviewed_at,
            checkin_location = COALESCE(NULLIF(EXCLUDED.checkin_location, ''), attendance_entries.checkin_location),
            updated_at       = CURRENT_TIMESTAMP
        WHERE (NULLIF(EXCLUDED.checkin_location, '') IS NOT NULL AND attendance_entries.checkin_location IS DISTINCT FROM EXCLUDED.checkin_location)
           OR attendance_entries.project_id       IS DISTINCT FROM EXCLUDED.project_id
           OR attendance_entries.override_reason  IS DISTINCT FROM EXCLUDED.override_reason
           OR attendance_entries.whatsapp_picture IS DISTINCT FROM EXCLUDED.whatsapp_picture
           OR attendance_entries.review_status    IS DISTINCT FROM EXCLUDED.review_status
           OR attendance_entries.review_reason    IS DISTINCT FROM EXCLUDED.review_reason
           OR attendance_entries.reviewed_by      IS DISTINCT FROM EXCLUDED.reviewed_by;";

    // DO NOTHING: terminal sync never overwrites manual review_status / override_reason / project_id edits on stored punches.
    private const string SqlEntryBulkInsertIgnore = SqlEntryBulkInsertSelect + @"
        ON CONFLICT (entry_date, entry_time, staff_id, entry_type, source) DO NOTHING;";

    /// <summary>Inserts new attendance entries across any dates, skipping rows that already exist. Returns rows actually inserted.</summary>
    public static int InsertAttendanceEntries(IEnumerable<AttendanceEntry> entries)
    {
        EnsureScheduleSchema();
        var arrays = BuildEntryArrays(entries);
        if (arrays == null) return 0;

        int inserted = 0;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            inserted = conn.Execute(SqlEntryBulkInsertIgnore, arrays, trans);
        });
        AppLogger.Info($"[PostgreSQL Upload - Terminal Sync] inserted={inserted}, attempted={arrays.EntryDates.Length}");
        return inserted;
    }

    private const string SqlAttachThumbprintProof = @"
        UPDATE attendance_entries ae
        SET whatsapp_picture = @ProofPath, updated_at = CURRENT_TIMESTAMP
        FROM UNNEST(@EntryDates::date[], @EntryTimes::time[], @StaffIds::bigint[], @EntryTypes::text[])
             AS v(entry_date, entry_time, staff_id, entry_type)
        WHERE ae.source = 'Thumbprint'
          AND ae.entry_date = v.entry_date AND ae.entry_time = v.entry_time
          AND ae.staff_id = v.staff_id AND ae.entry_type = v.entry_type
          AND COALESCE(ae.whatsapp_picture, '') = '';";

    /// <summary>Attaches a daily Thumbprint proof PDF path (relative to AttendanceProofs/) to Thumbprint rows lacking a proof. Returns rows updated.</summary>
    public static int AttachThumbprintProofLinks(IEnumerable<AttendanceEntry> entries, string proofRelativePath)
    {
        if (string.IsNullOrWhiteSpace(proofRelativePath) || entries == null) return 0;

        var keys = new HashSet<(string Date, string Time, long StaffId, string EntryType)>();
        var dates = new List<string>();
        var times = new List<string>();
        var staff = new List<long>();
        var types = new List<string>();
        foreach (var e in entries)
        {
            if (e == null || e.StaffID <= 0 || e.Source != AttendanceSource.Thumbprint) continue;
            var d = e.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            var t = e.Time.ToString("HH:mm:ss.FFFFFF", CultureInfo.InvariantCulture);
            var ty = e.EntryType.ToString();
            if (!keys.Add((d, t, e.StaffID, ty))) continue;
            dates.Add(d); times.Add(t); staff.Add(e.StaffID); types.Add(ty);
        }
        if (dates.Count == 0) return 0;

        EnsureScheduleSchema();
        int updated = 0;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            updated = conn.Execute(SqlAttachThumbprintProof, new
            {
                ProofPath = proofRelativePath,
                EntryDates = dates.ToArray(),
                EntryTimes = times.ToArray(),
                StaffIds = staff.ToArray(),
                EntryTypes = types.ToArray()
            }, trans);
        });
        AppLogger.Info($"[PostgreSQL Upload - Thumbprint Proof] path={proofRelativePath}, updated={updated}, attempted={dates.Count}");
        return updated;
    }

    /// <summary>
    /// Upserts <paramref name="entries"/> in a single <c>INSERT ... SELECT FROM UNNEST(...)</c> statement.
    /// Unchanged rows are skipped by the <c>DO UPDATE ... WHERE IS DISTINCT FROM</c> guard. Returns rows inserted/updated.
    /// </summary>
    private static int UpsertAttendanceEntriesBulk(IDbConnection conn, IDbTransaction trans, IEnumerable<AttendanceEntry> entries)
    {
        var arrays = BuildEntryArrays(entries);
        return arrays == null ? 0 : conn.Execute(SqlEntryBulkUpsert, arrays, trans);
    }

    private sealed class EntryArrays
    {
        public string[] EntryDates { get; init; } = Array.Empty<string>();
        public string[] EntryTimes { get; init; } = Array.Empty<string>();
        public long[] StaffIds { get; init; } = Array.Empty<long>();
        public string[] ProjectIds { get; init; } = Array.Empty<string>();
        public string[] EntryTypes { get; init; } = Array.Empty<string>();
        public string[] Sources { get; init; } = Array.Empty<string>();
        public string[] OverrideReasons { get; init; } = Array.Empty<string>();
        public string[] WhatsappPictures { get; init; } = Array.Empty<string>();
        public string[] ReviewStatuses { get; init; } = Array.Empty<string>();
        public string[] ReviewReasons { get; init; } = Array.Empty<string>();
        public string[] ReviewedBys { get; init; } = Array.Empty<string>();
        public string[] ReviewedAts { get; init; } = Array.Empty<string>();
        public string[] CheckInLocations { get; init; } = Array.Empty<string>();
    }

    /// <summary>
    /// Projects entries into parallel UNNEST arrays, deduplicated on the conflict key
    /// (entry_date, entry_time, staff_id, entry_type, source) keeping the LAST occurrence, so a single statement never
    /// hits SQLSTATE 21000 ("ON CONFLICT DO UPDATE command cannot affect row a second time"). Null when empty.
    /// </summary>
    private static EntryArrays? BuildEntryArrays(IEnumerable<AttendanceEntry> entries)
    {
        var byKey = new Dictionary<(string Date, string Time, long StaffId, string EntryType, string Source), int>();
        var rows = new List<(string Date, string Time, long StaffId, string ProjectId, string EntryType, string Source, string OverrideReason, string WhatsappPicture, string ReviewStatus, string ReviewReason, string ReviewedBy, string ReviewedAt, string CheckInLocation)>();

        foreach (var e in entries)
        {
            if (e == null || e.StaffID <= 0) continue;

            var row = (
                Date: e.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                // Sub-second digits are kept (trimmed when zero) so the conflict key matches what the previous TimeSpan parameter stored.
                Time: e.Time.ToString("HH:mm:ss.FFFFFF", CultureInfo.InvariantCulture),
                StaffId: e.StaffID,
                ProjectId: KeepIJobCase(e.ProjectID),
                EntryType: e.EntryType.ToString(),
                Source: e.Source.ToString(),
                OverrideReason: e.OverrideReason ?? string.Empty,
                WhatsappPicture: e.WhatsAppPicture ?? string.Empty,
                ReviewStatus: e.ReviewStatus.ToString(),
                ReviewReason: e.ReviewReason ?? string.Empty,
                ReviewedBy: e.ReviewedBy ?? string.Empty,
                ReviewedAt: e.ReviewedAt?.ToString("o", CultureInfo.InvariantCulture) ?? string.Empty,
                CheckInLocation: (e.CheckInLocation ?? string.Empty).Trim());

            var key = (row.Date, row.Time, row.StaffId, row.EntryType, row.Source);
            if (byKey.TryGetValue(key, out int idx)) rows[idx] = row; // keep last occurrence
            else
            {
                byKey[key] = rows.Count;
                rows.Add(row);
            }
        }

        if (rows.Count == 0) return null;

        return new EntryArrays
        {
            EntryDates = rows.Select(r => r.Date).ToArray(),
            EntryTimes = rows.Select(r => r.Time).ToArray(),
            StaffIds = rows.Select(r => r.StaffId).ToArray(),
            ProjectIds = rows.Select(r => r.ProjectId).ToArray(),
            EntryTypes = rows.Select(r => r.EntryType).ToArray(),
            Sources = rows.Select(r => r.Source).ToArray(),
            OverrideReasons = rows.Select(r => r.OverrideReason).ToArray(),
            WhatsappPictures = rows.Select(r => r.WhatsappPicture).ToArray(),
            ReviewStatuses = rows.Select(r => r.ReviewStatus).ToArray(),
            ReviewReasons = rows.Select(r => r.ReviewReason).ToArray(),
            ReviewedBys = rows.Select(r => r.ReviewedBy).ToArray(),
            ReviewedAts = rows.Select(r => r.ReviewedAt).ToArray(),
            CheckInLocations = rows.Select(r => r.CheckInLocation).ToArray()
        };
    }
}
