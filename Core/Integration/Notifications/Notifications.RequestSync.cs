namespace SKSB_App.Core.Integration.Notifications;

using System.Globalization;
using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

/// <summary>Raises (and auto-resolves) a per-user notification for pending Telegram project requests in <c>public.worker_requests</c>.</summary>
public static partial class NotificationsRepository
{
    // =========================================================================
    // 1. CONSTANTS
    // =========================================================================
    public const string WorkerRequestSourceType = "worker_request_pending";
    public const string WorkerRequestSourceId = "pending";

    private const string WorkerRequestScope = "worker_requests";
    private static DateTime _lastWorkerRequestEvalUtc = DateTime.MinValue;

    private sealed record PendingRequestRow(long RequestId, string RequestType, string Title, string ProjectId,
        string TargetManagerKey, string StaffName, long? ProjStaffId, string ProjPic);
    private sealed record RequestUserRow(int UserId, long? StaffId, string Username, string DisplayName, bool IsAdmin);
    private sealed record RequestPermRow(int UserId, string ManagerKey);

    // =========================================================================
    // 2. EVALUATION
    // =========================================================================
    /// <summary>Raises/updates a pending-requests notification per target user and resolves it for users with none. Throttled locally and server-wide (15 min) unless <paramref name="force"/>.</summary>
    public static void EvaluateWorkerRequestsNotification(bool force = false)
    {
        if (!ServerEnvironment.IsOnline) return;
        if (!force && (DateTime.UtcNow - _lastWorkerRequestEvalUtc).TotalMinutes < 15) return;
        _lastWorkerRequestEvalUtc = DateTime.UtcNow;

        using var conn = OpenEnsured();

        int? claimed = conn.ExecuteScalar<int?>($@"
INSERT INTO {Schema}.notification_eval_state (scope_key, last_evaluated_at, last_eval_date)
VALUES (@scope, CURRENT_TIMESTAMP, CURRENT_DATE)
ON CONFLICT (scope_key) DO UPDATE
    SET last_evaluated_at = CURRENT_TIMESTAMP, last_eval_date = CURRENT_DATE
    WHERE @force
       OR {Schema}.notification_eval_state.last_eval_date <> CURRENT_DATE
       OR {Schema}.notification_eval_state.last_evaluated_at <= CURRENT_TIMESTAMP - make_interval(secs => 900)
RETURNING 1;", new { scope = WorkerRequestScope, force });
        if (claimed == null) return;

        List<PendingRequestRow> pending;
        try
        {
            pending = conn.Query<PendingRequestRow>(@"
SELECT r.request_id AS RequestId,
       COALESCE(TRIM(r.request_type), '') AS RequestType,
       COALESCE(TRIM(r.title), '') AS Title,
       COALESCE(TRIM(r.project_id), '') AS ProjectId,
       LOWER(COALESCE(TRIM(r.target_manager_key), '')) AS TargetManagerKey,
       COALESCE(NULLIF(TRIM(m.short_name), ''), TRIM(m.staff_name), '') AS StaffName,
       p.staff_id AS ProjStaffId,
       COALESCE(TRIM(p.pic), '') AS ProjPic
FROM public.worker_requests r
LEFT JOIN staff_master m ON m.staff_id = r.staff_id
LEFT JOIN project_master p ON UPPER(TRIM(p.project_id)) = UPPER(TRIM(COALESCE(r.project_id, '')))
WHERE r.status = 'pending'
ORDER BY r.created_at;").ToList();
        }
        catch (PostgresException ex) when (ex.SqlState == PostgresErrorCodes.UndefinedTable)
        {
            return;
        }

        var perUser = new Dictionary<int, List<PendingRequestRow>>();
        if (pending.Count > 0)
        {
            var users = conn.Query<RequestUserRow>($@"
SELECT user_id AS UserId, staff_id AS StaffId, COALESCE(TRIM(username), '') AS Username,
       COALESCE(TRIM(display_name), '') AS DisplayName, is_admin AS IsAdmin
FROM {UsersTable} WHERE is_active = TRUE;").ToList();
            var perms = conn.Query<RequestPermRow>(@"
SELECT user_id AS UserId, LOWER(manager_key) AS ManagerKey
FROM app.user_permissions WHERE access_level IN ('edit', 'edit_full');").ToList();

            int[] admins = users.Where(u => u.IsAdmin).Select(u => u.UserId).ToArray();
            var editors = perms.GroupBy(p => p.ManagerKey)
                .ToDictionary(g => g.Key, g => g.Select(p => p.UserId).ToHashSet());
            var activeIds = users.Select(u => u.UserId).ToHashSet();

            foreach (var req in pending)
            {
                var targets = new HashSet<int>();
                if (req.TargetManagerKey.Length > 0 && req.TargetManagerKey != "admin"
                    && editors.TryGetValue(req.TargetManagerKey, out var ed))
                    foreach (int id in ed) if (activeIds.Contains(id)) targets.Add(id);
                if (targets.Count == 0) foreach (int id in admins) targets.Add(id);

                foreach (var u in users)
                {
                    if (req.ProjStaffId is > 0 && u.StaffId == req.ProjStaffId) targets.Add(u.UserId);
                    else if (req.ProjPic.Length > 0
                             && (string.Equals(u.Username, req.ProjPic, StringComparison.OrdinalIgnoreCase)
                                 || string.Equals(u.DisplayName, req.ProjPic, StringComparison.OrdinalIgnoreCase)))
                        targets.Add(u.UserId);
                }

                foreach (int id in targets)
                {
                    if (!perUser.TryGetValue(id, out var list)) perUser[id] = list = new();
                    list.Add(req);
                }
            }
        }

        var affected = new HashSet<int>();
        DateTime now = DateTime.Now;
        foreach (var (userId, list) in perUser)
        {
            var lines = list.Take(3).Select(r =>
            {
                string who = r.StaffName.Length > 0 ? r.StaffName : "Unknown";
                string what = r.Title.Length > 0 ? r.Title : r.RequestType;
                string proj = r.ProjectId.Length > 0 ? $" ({r.ProjectId})" : string.Empty;
                return $"#{r.RequestId} {who}: {what}{proj}";
            });
            string body = string.Join("; ", lines) + (list.Count > 3 ? $"; +{list.Count - 3} more" : string.Empty);
            string title = $"{list.Count} pending project request{(list.Count == 1 ? string.Empty : "s")}";

            int[] changed = conn.ExecuteScalar<int[]>(
                $"SELECT {Schema}.apply_condition_notification(@p_recipients, @p_category, @p_source_type, @p_source_id, @p_manager_key, @p_priority, @p_cadence, @p_title, @p_body, @p_action_type, @p_action_payload, @p_fingerprint, @p_today)",
                new
                {
                    p_recipients = new[] { userId },
                    p_category = NotificationCategories.General,
                    p_source_type = WorkerRequestSourceType,
                    p_source_id = WorkerRequestSourceId,
                    p_manager_key = ManagerKeys.Project,
                    p_priority = NotificationPriority.Normal,
                    p_cadence = NotificationCadence.Event,
                    p_title = title,
                    p_body = body,
                    p_action_type = NotificationActions.OpenManager,
                    p_action_payload = ManagerKeys.Project,
                    p_fingerprint = string.Join(",", list.Select(r => r.RequestId.ToString(CultureInfo.InvariantCulture))),
                    p_today = now.Date
                }) ?? Array.Empty<int>();
            foreach (int id in changed) affected.Add(id);
        }

        // Auto-resolve for users that no longer have pending requests.
        int[] resolved = conn.Query<int>($@"
UPDATE {Schema}.user_notifications
SET is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
WHERE source_type = @st AND source_id = @sid AND NOT is_resolved AND NOT (user_id = ANY(@keep))
RETURNING user_id;", new { st = WorkerRequestSourceType, sid = WorkerRequestSourceId, keep = perUser.Keys.ToArray() }).ToArray();
        foreach (int id in resolved) affected.Add(id);

        if (affected.Count > 0) EmitNotify(conn, affected.ToArray());
    }
}
