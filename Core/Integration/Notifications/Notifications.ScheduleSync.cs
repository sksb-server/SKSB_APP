namespace SKSB_App.Core.Integration.Notifications;

using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

/// <summary>Daily reminder: today's Schedule Manager board has not been saved to the server (<c>daily_project_schedules</c>).</summary>
public static partial class NotificationsRepository
{
    // =========================================================================
    // 1. CONSTANTS
    // =========================================================================
    public const string ScheduleMissingSourceType = "schedule_missing";
    public const string ScheduleMissingSourceId = "today";

    private const string ScheduleMissingScope = "schedule_missing";
    private static DateTime _lastScheduleMissingEvalUtc = DateTime.MinValue;

    // =========================================================================
    // 2. EVALUATION
    // =========================================================================
    /// <summary>Raises (or auto-resolves) the daily missing-schedule notification. Throttled locally and server-wide (15 min) unless <paramref name="force"/>.</summary>
    public static void EvaluateScheduleMissingNotification(bool force = false)
    {
        if (!ServerEnvironment.IsOnline) return;
        if (!force && (DateTime.UtcNow - _lastScheduleMissingEvalUtc).TotalMinutes < 15) return;
        _lastScheduleMissingEvalUtc = DateTime.UtcNow;

        using var conn = OpenEnsured();

        // Atomic server-wide throttle: the upsert only updates (and returns a row) when the interval has elapsed.
        int? claimed = conn.ExecuteScalar<int?>($@"
INSERT INTO {Schema}.notification_eval_state (scope_key, last_evaluated_at, last_eval_date)
VALUES (@scope, CURRENT_TIMESTAMP, CURRENT_DATE)
ON CONFLICT (scope_key) DO UPDATE
    SET last_evaluated_at = CURRENT_TIMESTAMP, last_eval_date = CURRENT_DATE
    WHERE @force
       OR {Schema}.notification_eval_state.last_eval_date <> CURRENT_DATE
       OR {Schema}.notification_eval_state.last_evaluated_at <= CURRENT_TIMESTAMP - make_interval(secs => 900)
RETURNING 1;", new { scope = ScheduleMissingScope, force });
        if (claimed == null) return;

        int count;
        try
        {
            count = conn.ExecuteScalar<int>(@"
SELECT COUNT(*)::int
FROM daily_project_schedules
WHERE schedule_date = @today
  AND COALESCE(TRIM(project_id), '') <> ''
  AND UPPER(COALESCE(TRIM(project_id), '')) NOT LIKE 'DISPATCH:%';", new { today = DateTime.Today });
        }
        catch (PostgresException ex) when (ex.SqlState == PostgresErrorCodes.UndefinedTable)
        {
            return;
        }

        if (count > 0)
        {
            ResolveScheduleMissingNotification(conn);
            return;
        }

        DateTime now = DateTime.Now;
        string? windowTag = null;
        if (now.DayOfWeek != DayOfWeek.Sunday)
        {
            if (now.TimeOfDay >= MorningWindowStart && now.TimeOfDay < EveningWindowStart) windowTag = "am";
            else if (now.TimeOfDay >= EveningWindowStart) windowTag = "pm";
        }
        if (windowTag == null) return;

        int[] recipients = conn.Query<int>($@"
SELECT DISTINCT u.user_id
FROM {UsersTable} u
WHERE u.is_active = TRUE
  AND (
    u.is_admin = TRUE
    OR EXISTS (SELECT 1 FROM app.user_permissions p
               WHERE p.user_id = u.user_id AND p.manager_key = 'schedule' AND p.access_level = 'edit')
    OR EXISTS (SELECT 1 FROM app.access_delegations d
               WHERE d.to_user_id = u.user_id AND (d.manager_key = 'schedule' OR d.manager_key IS NULL)
                 AND d.granted_level = 'edit'
                 AND d.revoked_at IS NULL
                 AND CURRENT_DATE BETWEEN d.starts_on AND d.ends_on)
  );").ToArray();
        if (recipients.Length == 0) return;

        int[] affected = conn.ExecuteScalar<int[]>(
            $"SELECT {Schema}.apply_condition_notification(@p_recipients, @p_category, @p_source_type, @p_source_id, @p_manager_key, @p_priority, @p_cadence, @p_title, @p_body, @p_action_type, @p_action_payload, @p_fingerprint, @p_today)",
            new
            {
                p_recipients = recipients,
                p_category = NotificationCategories.General,
                p_source_type = ScheduleMissingSourceType,
                p_source_id = ScheduleMissingSourceId,
                p_manager_key = ManagerKeys.Schedule,
                p_priority = NotificationPriority.Normal,
                p_cadence = NotificationCadence.Event,
                p_title = "Schedule Manager — Today's Schedule Not Done",
                p_body = "Today's schedule has not been saved to the system yet. Your schedule might actually be saved from today's work — please check your offline draft, or open Schedule Manager and complete today's schedule.",
                p_action_type = NotificationActions.OpenManager,
                p_action_payload = ManagerKeys.Schedule,
                p_fingerprint = $"{now:yyyy-MM-dd}:{windowTag}",
                p_today = now.Date
            }) ?? Array.Empty<int>();
        if (affected.Length > 0) EmitNotify(conn, affected);
    }

    private static void ResolveScheduleMissingNotification(NpgsqlConnection conn)
    {
        int[] resolved = conn.ExecuteScalar<int[]>($"SELECT {Schema}.resolve_condition_notification(@st, @sid)",
            new { st = ScheduleMissingSourceType, sid = ScheduleMissingSourceId }) ?? Array.Empty<int>();
        if (resolved.Length > 0) EmitNotify(conn, resolved);
    }
}
