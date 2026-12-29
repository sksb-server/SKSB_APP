namespace SKSB_App.Core.RuntimeUI.Auth;

#if DEBUG
using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Database;

/// <summary>Bot notification preference row (one per canonical category).</summary>
public sealed class BotNotifPrefRow
{
    public string Category { get; set; } = "";
    public bool Enabled { get; set; } = true;
    /// <summary>"HH:mm" or empty.</summary>
    public string CustomTime { get; set; } = "";
    public int? DelayMinutes { get; set; }
    public DateTime? SnoozeUntil { get; set; }
    public DateTime? SkipDate { get; set; }
}

public sealed class UpcomingNotifRow
{
    public string Source { get; set; } = "";
    public string Category { get; set; } = "";
    public string Title { get; set; } = "";
    public string Priority { get; set; } = "normal";
    public string WhenText { get; set; } = "";
    public long? RuleId { get; set; }
}

public sealed class GlobalUserDefaults
{
    public string DefaultEmailNotifyMode { get; set; } = "daily_digest";
    public string DefaultLanguage { get; set; } = "";
    public string SchedulePushTime { get; set; } = "19:00";
    public string CheckinReminderTime { get; set; } = "08:00";
    public int EscalationDelayMinutes { get; set; } = 30;
}

/// <summary>DEBUG-only DB helper for the Users &amp; Access admin tabs (role text, bot prefs, upcoming notifications, global defaults).</summary>
public static class UserSettingsHelper
{
    public static readonly string[] BotCategories =
        { "schedule", "checkin_reminder", "checkin_confirm", "daily_summary", "app_escalation", "comment_mention" };

    private const string KeyMode = "default_email_notify_mode";
    private const string KeyLang = "default_preferred_language";
    private const string KeySchedule = "default_notif_schedule_time";
    private const string KeyCheckin = "default_notif_checkin_time";
    private const string KeyEscalation = "default_notif_escalation_delay_min";

    private static NpgsqlConnection Open()
    {
        ServerEnvironment.GuardConnection();
        var conn = new NpgsqlConnection(PostgreSqlService.ReleaseConnectionString);
        try { conn.Open(); }
        catch { conn.Dispose(); throw; }
        return conn;
    }

    // ----- Role description -----
    public static string LoadRoleDescription(string username)
    {
        if (string.IsNullOrWhiteSpace(username)) return "";
        try
        {
            using var conn = Open();
            return conn.ExecuteScalar<string?>(
                "SELECT fact_value FROM app.ai_learned_facts WHERE fact_key = @k AND category = 'user_role' AND is_active = TRUE",
                new { k = "role." + username.Trim() }) ?? "";
        }
        catch { return ""; }
    }

    public static void SaveRoleDescription(string username, string description)
    {
        if (string.IsNullOrWhiteSpace(username)) return;
        string k = "role." + username.Trim();
        using var conn = Open();
        if (string.IsNullOrWhiteSpace(description))
        {
            conn.Execute("UPDATE app.ai_learned_facts SET is_active = FALSE, updated_at = NOW() WHERE fact_key = @k", new { k });
            return;
        }
        conn.Execute(@"INSERT INTO app.ai_learned_facts (category, fact_key, fact_value, is_active, updated_by, updated_at)
VALUES ('user_role', @k, @v, TRUE, @by, NOW())
ON CONFLICT (fact_key) DO UPDATE SET fact_value = EXCLUDED.fact_value, category = 'user_role', is_active = TRUE,
    updated_by = EXCLUDED.updated_by, updated_at = NOW()",
            new { k, v = description.Trim(), by = Environment.UserName });
    }

    // ----- Bot notification prefs -----
    public static List<BotNotifPrefRow> LoadBotNotificationPrefs(long staffId)
    {
        var map = new Dictionary<string, BotNotifPrefRow>(StringComparer.OrdinalIgnoreCase);
        try
        {
            using var conn = Open();
            var rows = conn.Query(
                "SELECT category, enabled, custom_time, delay_minutes, snooze_until, skip_date FROM public.bot_notification_prefs WHERE staff_id = @sid",
                new { sid = staffId });
            foreach (var r in rows)
            {
                string cat = (string)r.category;
                TimeSpan? t = r.custom_time is TimeSpan ts ? ts : null;
                map[cat] = new BotNotifPrefRow
                {
                    Category = cat,
                    Enabled = (bool)r.enabled,
                    CustomTime = t.HasValue ? t.Value.ToString(@"hh\:mm") : "",
                    DelayMinutes = r.delay_minutes is int d ? d : null,
                    SnoozeUntil = r.snooze_until is DateTime sn ? sn.ToLocalTime() : null,
                    SkipDate = r.skip_date is DateTime sk ? sk : null
                };
            }
        }
        catch { }
        var result = new List<BotNotifPrefRow>();
        foreach (string c in BotCategories)
            result.Add(map.TryGetValue(c, out var row) ? row : new BotNotifPrefRow { Category = c });
        return result;
    }

    public static void SaveBotNotificationPrefs(long staffId, IEnumerable<BotNotifPrefRow> rows)
    {
        using var conn = Open();
        using var tx = conn.BeginTransaction();
        foreach (var r in rows)
        {
            TimeSpan? t = TimeSpan.TryParse(r.CustomTime?.Trim(), out var ts) ? ts : null;
            conn.Execute(@"INSERT INTO public.bot_notification_prefs (staff_id, category, enabled, custom_time, delay_minutes, updated_at)
VALUES (@sid, @cat, @en, @t, @dm, CURRENT_TIMESTAMP)
ON CONFLICT (staff_id, category) DO UPDATE SET enabled = EXCLUDED.enabled, custom_time = EXCLUDED.custom_time,
    delay_minutes = EXCLUDED.delay_minutes, updated_at = CURRENT_TIMESTAMP",
                new { sid = staffId, cat = r.Category, en = r.Enabled, t, dm = r.DelayMinutes }, transaction: tx);
        }
        tx.Commit();
    }

    public static void ResetBotNotificationPrefs(long staffId)
    {
        using var conn = Open();
        conn.Execute("DELETE FROM public.bot_notification_prefs WHERE staff_id = @sid", new { sid = staffId });
    }

    // ----- Upcoming notifications / rules -----
    public static List<UpcomingNotifRow> LoadUpcoming(int userId, long? staffId)
    {
        var list = new List<UpcomingNotifRow>();
        try
        {
            using var conn = Open();
            if (userId > 0)
            {
                try
                {
                    foreach (var r in conn.Query(
                        @"SELECT category, title, priority, updated_at FROM app.user_notifications
WHERE user_id = @uid AND NOT is_resolved AND NOT is_read ORDER BY updated_at DESC LIMIT 15", new { uid = userId }))
                        list.Add(new UpcomingNotifRow
                        {
                            Source = "Desktop", Category = (string)r.category, Title = (string)r.title,
                            Priority = (string)r.priority, WhenText = ((DateTime)r.updated_at).ToLocalTime().ToString("yyyy-MM-dd HH:mm")
                        });
                }
                catch { }
            }
            if (staffId is > 0)
            {
                try
                {
                    foreach (var r in conn.Query(
                        @"SELECT rule_id, rule_type, label, created_at, expires_at FROM public.bot_notification_rules
WHERE staff_id = @sid AND status = 'active' ORDER BY created_at DESC LIMIT 15", new { sid = staffId.Value }))
                    {
                        DateTime when = r.expires_at is DateTime ex ? ex : (DateTime)r.created_at;
                        list.Add(new UpcomingNotifRow
                        {
                            Source = "Telegram Rule", Category = (string)r.rule_type, Title = (string)r.label,
                            Priority = "normal", WhenText = when.ToLocalTime().ToString("yyyy-MM-dd HH:mm"), RuleId = (long)r.rule_id
                        });
                    }
                }
                catch { }
            }
        }
        catch { }
        return list;
    }

    public static void CancelBotRule(long ruleId)
    {
        using var conn = Open();
        conn.Execute("UPDATE public.bot_notification_rules SET status = 'cancelled' WHERE rule_id = @id", new { id = ruleId });
    }

    // ----- Global defaults -----
    public static GlobalUserDefaults LoadGlobalDefaults()
    {
        var d = new GlobalUserDefaults();
        try
        {
            using var conn = Open();
            var kv = conn.Query<(string K, string V)>(
                "SELECT setting_key AS K, setting_value AS V FROM app.settings WHERE setting_key = ANY(@keys)",
                new { keys = new[] { KeyMode, KeyLang, KeySchedule, KeyCheckin, KeyEscalation } })
                .ToDictionary(x => x.K, x => x.V ?? "");
            if (kv.TryGetValue(KeyMode, out var m) && m.Length > 0) d.DefaultEmailNotifyMode = m;
            if (kv.TryGetValue(KeyLang, out var l)) d.DefaultLanguage = l;
            if (kv.TryGetValue(KeySchedule, out var s) && s.Length > 0) d.SchedulePushTime = s;
            if (kv.TryGetValue(KeyCheckin, out var c) && c.Length > 0) d.CheckinReminderTime = c;
            if (kv.TryGetValue(KeyEscalation, out var e) && int.TryParse(e, out int mins)) d.EscalationDelayMinutes = mins;
        }
        catch { }
        return d;
    }

    public static void SaveGlobalDefaults(GlobalUserDefaults d)
    {
        using var conn = Open();
        Upsert(conn, KeyMode, d.DefaultEmailNotifyMode);
        Upsert(conn, KeyLang, d.DefaultLanguage);
        Upsert(conn, KeySchedule, d.SchedulePushTime);
        Upsert(conn, KeyCheckin, d.CheckinReminderTime);
        Upsert(conn, KeyEscalation, d.EscalationDelayMinutes.ToString());
    }

    private static void Upsert(NpgsqlConnection conn, string key, string value)
    {
        int n = conn.Execute("UPDATE app.settings SET setting_value = @v WHERE setting_key = @k", new { k = key, v = value });
        if (n == 0)
            conn.Execute("INSERT INTO app.settings (setting_key, setting_value) VALUES (@k, @v)", new { k = key, v = value });
    }

    /// <summary>Saves the per-user email notify mode and preferred language (blank = default/null).</summary>
    public static void SaveUserPreferences(int userId, string emailNotifyMode, string? language)
    {
        using var conn = Open();
        conn.Execute("UPDATE app.users SET email_notify_mode = @mode, preferred_language = @lang, updated_at = CURRENT_TIMESTAMP WHERE user_id = @id",
            new { id = userId, mode = emailNotifyMode, lang = string.IsNullOrWhiteSpace(language) ? null : language });
    }

    public static int ApplyEmailModeToAllActiveUsers(string emailNotifyMode)
    {
        using var conn = Open();
        return conn.Execute("UPDATE app.users SET email_notify_mode = @mode, updated_at = CURRENT_TIMESTAMP WHERE is_active = TRUE",
            new { mode = emailNotifyMode });
    }
}
#endif
