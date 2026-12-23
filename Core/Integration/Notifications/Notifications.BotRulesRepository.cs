namespace SKSB_App.Core.Integration.Notifications;

using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

// =========================================================================
// MODELS
// =========================================================================
public sealed class BotTelegramLinkStatus
{
    public bool HasStaffId { get; set; }
    public long? StaffId { get; set; }
    public bool IsLinked { get; set; }
    public long? TelegramUserId { get; set; }
    public string ProfilePhotoStatus { get; set; } = "Unset";
}

public sealed class BotNotificationPref
{
    public string Category { get; set; } = "";
    public bool Enabled { get; set; } = true;
    /// <summary>HH:mm or empty (= bot default).</summary>
    public string CustomTime { get; set; } = "";
    public int? DelayMinutes { get; set; }
    public DateTime? SnoozeUntil { get; set; }
    public DateTime? SkipDate { get; set; }
}

public sealed class BotNotificationRule
{
    public long RuleId { get; set; }
    public long StaffId { get; set; }
    public string RuleType { get; set; } = "";
    public string Label { get; set; } = "";
    public string ParamsJson { get; set; } = "{}";
    public string Status { get; set; } = "active";
    public DateTime CreatedAt { get; set; }
    public DateTime? TriggeredAt { get; set; }
    public DateTime? ExpiresAt { get; set; }

    public Dictionary<string, string?> GetParams()
    {
        var d = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
        try
        {
            using var doc = JsonDocument.Parse(string.IsNullOrWhiteSpace(ParamsJson) ? "{}" : ParamsJson);
            if (doc.RootElement.ValueKind != JsonValueKind.Object) return d;
            foreach (var p in doc.RootElement.EnumerateObject())
                d[p.Name] = p.Value.ValueKind switch
                {
                    JsonValueKind.String => p.Value.GetString(),
                    JsonValueKind.Null => null,
                    _ => p.Value.ToString()
                };
        }
        catch (JsonException) { }
        return d;
    }

    public string FormatSummary()
    {
        var p = GetParams();
        string V(string k) => p.TryGetValue(k, out var v) ? v ?? "" : "";
        return RuleType switch
        {
            BotRuleTypes.TimeReminder => V("trigger_at").Replace('T', ' ').Replace(":00+08:00", " MYT").Replace("+08:00", " MYT"),
            BotRuleTypes.OwnScheduleReady => V("target_date") + (V("project_id") is { Length: > 0 } pj ? " · " + pj : ""),
            BotRuleTypes.OwnAttendanceApproved => V("target_date"),
            BotRuleTypes.ProfilePhotoApproved => "—",
            BotRuleTypes.ProjectStatus => V("project_id") + (V("target_status") is { Length: > 0 } st ? " → " + st : ""),
            BotRuleTypes.ProjectScheduleReady => V("project_id") + " · " + V("target_date"),
            BotRuleTypes.StaffCheckin => V("target_staff_name") + " · " + V("target_date"),
            _ => ParamsJson
        };
    }
}

public static class BotRuleTypes
{
    public const string TimeReminder = "time_reminder";
    public const string OwnScheduleReady = "own_schedule_ready";
    public const string OwnAttendanceApproved = "own_attendance_approved";
    public const string ProfilePhotoApproved = "profile_photo_approved";
    public const string ProjectStatus = "project_status";
    public const string ProjectScheduleReady = "project_schedule_ready";
    public const string StaffCheckin = "staff_checkin";

    public static readonly string[] All =
    {
        TimeReminder, OwnScheduleReady, OwnAttendanceApproved, ProfilePhotoApproved,
        ProjectStatus, ProjectScheduleReady, StaffCheckin
    };
}

/// <summary>Production repository for the shared <c>public.bot_*</c> / <c>public.staff_telegram_links</c> tables (owned with DMZ_Bots). Never DEBUG-gated.</summary>
public static class BotRulesRepository
{
    public const int MaxActiveRules = 20;
    public static readonly string[] BotPrefCategories = { "schedule", "checkin_reminder", "checkin_confirm", "daily_summary", "app_escalation" };

    private static readonly TimeSpan Myt = TimeSpan.FromHours(8);
    private static readonly Regex TimeRx = new(@"^([01]\d|2[0-3]):[0-5]\d$", RegexOptions.Compiled);

    static BotRulesRepository() { DefaultTypeMap.MatchNamesWithUnderscores = true; }

    private static NpgsqlConnection OpenConnection()
    {
        ServerEnvironment.GuardConnection();
        var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.DefaultConnectionString) { Timeout = 5, CommandTimeout = 30 };
        var conn = new NpgsqlConnection(csb.ConnectionString);
        try { conn.Open(); }
        catch { conn.Dispose(); throw; }
        return conn;
    }

    private static DateTimeOffset NowMyt => DateTimeOffset.UtcNow.ToOffset(Myt);

    // =========================================================================
    // LINK STATUS & PREFS
    // =========================================================================
    public static BotTelegramLinkStatus GetLinkStatus(long? staffId)
    {
        var s = new BotTelegramLinkStatus { HasStaffId = staffId is > 0, StaffId = staffId };
        if (!s.HasStaffId) return s;
        using var conn = OpenConnection();
        try
        {
            var row = conn.QueryFirstOrDefault(
                "SELECT telegram_user_id, COALESCE(profile_photo_status, 'Unset') AS profile_photo_status, COALESCE(is_active, TRUE) AS is_active FROM public.staff_telegram_links WHERE staff_id = @staffId",
                new { staffId });
            if (row != null)
            {
                long? tg = row.telegram_user_id == null ? null : (long?)row.telegram_user_id;
                s.TelegramUserId = tg;
                s.ProfilePhotoStatus = (string)row.profile_photo_status;
                s.IsLinked = tg.HasValue && (bool)row.is_active;
            }
        }
        catch (PostgresException ex) when (ex.SqlState == "42P01") { }
        return s;
    }

    public static List<BotNotificationPref> LoadPrefs(long staffId)
    {
        var map = new Dictionary<string, BotNotificationPref>(StringComparer.OrdinalIgnoreCase);
        using (var conn = OpenConnection())
        {
            try
            {
                var rows = conn.Query("SELECT category, enabled, custom_time, delay_minutes, snooze_until, skip_date FROM public.bot_notification_prefs WHERE staff_id = @staffId", new { staffId });
                foreach (var r in rows)
                {
                    string cat = (string)r.category;
                    map[cat] = new BotNotificationPref
                    {
                        Category = cat,
                        Enabled = r.enabled == null || (bool)r.enabled,
                        CustomTime = r.custom_time == null ? "" : ((object)r.custom_time).ToString()!.Trim(),
                        DelayMinutes = r.delay_minutes == null ? null : Convert.ToInt32((object)r.delay_minutes),
                        SnoozeUntil = r.snooze_until == null ? null : Convert.ToDateTime((object)r.snooze_until),
                        SkipDate = r.skip_date == null ? null : Convert.ToDateTime((object)r.skip_date)
                    };
                }
            }
            catch (PostgresException ex) when (ex.SqlState is "42P01" or "42703") { }
        }
        return BotPrefCategories.Select(c => map.TryGetValue(c, out var p) ? p : new BotNotificationPref { Category = c }).ToList();
    }

    public static (bool Ok, string Error) SavePrefs(long staffId, IEnumerable<BotNotificationPref> prefs)
    {
        try
        {
            var list = prefs.Where(p => BotPrefCategories.Contains(p.Category)).ToList();
            foreach (var p in list)
            {
                p.CustomTime = (p.CustomTime ?? "").Trim();
                if (p.CustomTime.Length > 0 && !TimeRx.IsMatch(p.CustomTime)) return (false, $"{p.Category}: HH:mm");
                if (p.DelayMinutes is < 0 or > 1440) return (false, $"{p.Category}: delay 0-1440");
            }
            using var conn = OpenConnection();
            using var tx = conn.BeginTransaction();
            foreach (var p in list)
                conn.Execute(@"
                    INSERT INTO public.bot_notification_prefs (staff_id, category, enabled, custom_time, delay_minutes, updated_at)
                    VALUES (@staffId, @Category, @Enabled, @CustomTime, @DelayMinutes, CURRENT_TIMESTAMP)
                    ON CONFLICT (staff_id, category) DO UPDATE SET enabled = EXCLUDED.enabled, custom_time = EXCLUDED.custom_time,
                        delay_minutes = EXCLUDED.delay_minutes, updated_at = CURRENT_TIMESTAMP",
                    new { staffId, p.Category, p.Enabled, CustomTime = p.CustomTime.Length == 0 ? null : p.CustomTime, p.DelayMinutes }, tx);
            tx.Commit();
            return (true, "");
        }
        catch (Exception ex) { return (false, ex.Message); }
    }

    public static (bool Ok, string Error) ResetPrefs(long staffId)
    {
        try
        {
            using var conn = OpenConnection();
            conn.Execute("DELETE FROM public.bot_notification_prefs WHERE staff_id = @sid", new { sid = staffId });
            return (true, "");
        }
        catch (Exception ex) { return (false, ex.Message); }
    }

    // =========================================================================
    // RULES
    // =========================================================================
    public static List<BotNotificationRule> LoadRules(long staffId, string filter)
    {
        string where = filter switch
        {
            "active" => "AND status = 'active'",
            "triggered" => "AND status = 'triggered'",
            _ => ""
        };
        using var conn = OpenConnection();
        try
        {
            return conn.Query<BotNotificationRule>($@"
                SELECT rule_id, staff_id, rule_type, label, params::text AS params_json, status, created_at, triggered_at, expires_at
                FROM public.bot_notification_rules WHERE staff_id = @staffId {where} ORDER BY rule_id DESC LIMIT 50",
                new { staffId }).ToList();
        }
        catch (PostgresException ex) when (ex.SqlState == "42P01") { return new(); }
    }

    public static int CountActiveRules(long staffId)
    {
        using var conn = OpenConnection();
        try { return conn.ExecuteScalar<int>("SELECT COUNT(*) FROM public.bot_notification_rules WHERE staff_id = @staffId AND status = 'active'", new { staffId }); }
        catch (PostgresException ex) when (ex.SqlState == "42P01") { return 0; }
    }

    public static (bool Ok, string Error) CreateRule(long staffId, string ruleType, string label, Dictionary<string, string?> paramValues)
    {
        try
        {
            label = CleanLabel(label);
            if (label.Length == 0) return (false, "label");
            using var conn = OpenConnection();
            int active = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM public.bot_notification_rules WHERE staff_id = @staffId AND status = 'active'", new { staffId });
            if (active >= MaxActiveRules) return (false, "quota");
            var v = Validate(conn, staffId, ruleType, paramValues, out var json, out var expires);
            if (!v.Ok) return v;
            conn.Execute(@"
                INSERT INTO public.bot_notification_rules (staff_id, rule_type, label, params, status, created_at, expires_at)
                VALUES (@staffId, @ruleType, @label, CAST(@params AS jsonb), 'active', CURRENT_TIMESTAMP, @expires)",
                new { staffId, ruleType, label, @params = json, expires = expires.UtcDateTime });
            return (true, "");
        }
        catch (Exception ex) { return (false, ex.Message); }
    }

    public static (bool Ok, string Error) UpdateRule(long staffId, long ruleId, string label, Dictionary<string, string?> paramValues)
    {
        try
        {
            label = CleanLabel(label);
            if (label.Length == 0) return (false, "label");
            using var conn = OpenConnection();
            string? ruleType = conn.ExecuteScalar<string?>(
                "SELECT rule_type FROM public.bot_notification_rules WHERE rule_id = @id AND staff_id = @sid AND status = 'active'",
                new { id = ruleId, sid = staffId });
            if (ruleType == null) return (false, "notfound");
            var v = Validate(conn, staffId, ruleType, paramValues, out var json, out var expires);
            if (!v.Ok) return v;
            int n = conn.Execute(@"
                UPDATE public.bot_notification_rules SET label = @label, params = CAST(@params AS jsonb), expires_at = @expires
                WHERE rule_id = @id AND staff_id = @sid AND status = 'active'",
                new { label, @params = json, expires = expires.UtcDateTime, id = ruleId, sid = staffId });
            return n > 0 ? (true, "") : (false, "notfound");
        }
        catch (Exception ex) { return (false, ex.Message); }
    }

    public static (bool Ok, string Error) CancelRule(long staffId, long ruleId)
    {
        try
        {
            using var conn = OpenConnection();
            int n = conn.Execute("UPDATE public.bot_notification_rules SET status = 'cancelled' WHERE rule_id = @id AND staff_id = @sid AND status = 'active'",
                new { id = ruleId, sid = staffId });
            return n > 0 ? (true, "") : (false, "notfound");
        }
        catch (Exception ex) { return (false, ex.Message); }
    }

    public static List<string> LoadActiveProjects()
    {
        try
        {
            using var conn = OpenConnection();
            return conn.Query<string>("SELECT project_id FROM public.project_master ORDER BY project_id LIMIT 200").ToList();
        }
        catch { return new(); }
    }

    public static List<string> LoadStaffNames()
    {
        try
        {
            using var conn = OpenConnection();
            return conn.Query<string>("SELECT DISTINCT COALESCE(NULLIF(TRIM(short_name), ''), staff_name) FROM public.staff_master WHERE staff_name IS NOT NULL ORDER BY 1 LIMIT 300").ToList();
        }
        catch { return new(); }
    }

    /// <summary>Rule types the current user may create.</summary>
    public static IEnumerable<string> AllowedRuleTypes()
    {
        foreach (var t in BotRuleTypes.All)
        {
            if (t == BotRuleTypes.ProjectStatus) { yield return t; continue; } // scheduled-on-project is verified at save time
            if (t == BotRuleTypes.ProjectScheduleReady && !(AuthContext.IsAdmin || AuthContext.GetAccess("schedule") != ManagerAccessLevel.None)) continue;
            if (t == BotRuleTypes.StaffCheckin && !(AuthContext.IsAdmin || AuthContext.GetAccess("staff") != ManagerAccessLevel.None || AuthContext.GetAccess("schedule") != ManagerAccessLevel.None)) continue;
            yield return t;
        }
    }

    /// <summary>Expiry preview used by the editor; null when params are incomplete.</summary>
    public static DateTimeOffset? PreviewExpiry(string ruleType, Dictionary<string, string?> p)
    {
        if (ruleType == BotRuleTypes.TimeReminder)
            return p.TryGetValue("trigger_at", out var t) && DateTimeOffset.TryParse(t, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt) ? dt.AddDays(7) : null;
        return NowMyt.AddDays(30);
    }

    // =========================================================================
    // VALIDATION
    // =========================================================================
    private static string CleanLabel(string? label)
    {
        string s = Regex.Replace(label ?? "", @"\s+", " ").Trim();
        return s.Length > 160 ? s[..160].TrimEnd() : s;
    }

    private static string Get(Dictionary<string, string?> p, string k) => p.TryGetValue(k, out var v) ? (v ?? "").Trim() : "";

    private static bool IsDate(string s) => DateOnly.TryParseExact(s, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out _);

    private static (bool Ok, string Error) Validate(NpgsqlConnection conn, long staffId, string ruleType,
        Dictionary<string, string?> p, out string json, out DateTimeOffset expires)
    {
        json = "{}";
        expires = NowMyt.AddDays(30);
        var o = new Dictionary<string, string>();
        switch (ruleType)
        {
            case BotRuleTypes.TimeReminder:
            {
                string at = Get(p, "trigger_at"), msg = Get(p, "message");
                if (!DateTimeOffset.TryParse(at, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dto)) return (false, "trigger_at");
                if (msg.Length == 0) return (false, "message");
                dto = dto.ToOffset(Myt);
                o["trigger_at"] = dto.ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);
                o["message"] = msg;
                expires = dto.AddDays(7);
                break;
            }
            case BotRuleTypes.OwnScheduleReady:
            {
                string d = Get(p, "target_date");
                if (!IsDate(d)) return (false, "target_date");
                o["target_date"] = d;
                if (Get(p, "project_id").ToUpperInvariant() is { Length: > 0 } pj) o["project_id"] = pj;
                break;
            }
            case BotRuleTypes.OwnAttendanceApproved:
            {
                string d = Get(p, "target_date");
                if (!IsDate(d)) return (false, "target_date");
                o["target_date"] = d;
                break;
            }
            case BotRuleTypes.ProfilePhotoApproved:
                break;
            case BotRuleTypes.ProjectStatus:
            {
                string pj = Get(p, "project_id").ToUpperInvariant();
                if (pj.Length == 0) return (false, "project_id");
                if (!(AuthContext.IsAdmin || AuthContext.GetAccess("project") != ManagerAccessLevel.None) && !IsScheduledOnProject(conn, staffId, pj))
                    return (false, "permission");
                o["project_id"] = pj;
                if (Get(p, "target_status") is { Length: > 0 } st) o["target_status"] = st;
                break;
            }
            case BotRuleTypes.ProjectScheduleReady:
            {
                if (!(AuthContext.IsAdmin || AuthContext.GetAccess("schedule") != ManagerAccessLevel.None)) return (false, "permission");
                string pj = Get(p, "project_id").ToUpperInvariant(), d = Get(p, "target_date");
                if (pj.Length == 0) return (false, "project_id");
                if (!IsDate(d)) return (false, "target_date");
                o["project_id"] = pj;
                o["target_date"] = d;
                break;
            }
            case BotRuleTypes.StaffCheckin:
            {
                if (!(AuthContext.IsAdmin || AuthContext.GetAccess("staff") != ManagerAccessLevel.None || AuthContext.GetAccess("schedule") != ManagerAccessLevel.None))
                    return (false, "permission");
                string nm = Get(p, "target_staff_name"), d = Get(p, "target_date");
                if (nm.Length == 0) return (false, "target_staff_name");
                if (!IsDate(d)) return (false, "target_date");
                o["target_staff_name"] = nm;
                o["target_date"] = d;
                break;
            }
            default:
                return (false, "rule_type");
        }
        json = JsonSerializer.Serialize(o);
        return (true, "");
    }

    private static bool IsScheduledOnProject(NpgsqlConnection conn, long staffId, string projectId)
    {
        try
        {
            // Mirrors DMZ_Bots: resolve the staff name, then match team leader or worker name.
            var row = conn.QueryFirstOrDefault(
                "SELECT COALESCE(TRIM(short_name), '') AS short_name, COALESCE(TRIM(staff_name), '') AS staff_name FROM public.staff_master WHERE staff_id = @sid LIMIT 1",
                new { sid = staffId });
            if (row is null) return false;

            string fullName = (string)row.staff_name;
            string shortName = (string)row.short_name;
            if (shortName.Length == 0) shortName = fullName;

            return conn.ExecuteScalar<int?>(
                @"SELECT 1 FROM public.daily_project_schedules
                  WHERE UPPER(TRIM(project_id)) = UPPER(TRIM(@pj))
                    AND (team_leader_staff_id = @sid OR EXISTS (
                          SELECT 1 FROM unnest(workers) AS w
                          WHERE LOWER(TRIM(w)) = LOWER(TRIM(@sn))
                             OR (@fn <> '' AND LOWER(TRIM(w)) = LOWER(TRIM(@fn)))
                        ))
                  LIMIT 1",
                new { pj = projectId, sid = staffId, sn = shortName, fn = fullName }).HasValue;
        }
        catch { return false; }
    }
}
