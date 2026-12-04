namespace SKSB_App.Core.Integration.Notifications;

using System.Reflection;
using System.Text;
using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Comments;
using SKSB_App.Core.Integration.Database;

/// <summary>PostgreSQL-backed per-user notifications (<c>debug.*</c> in Debug, <c>app.*</c> in Release) with LISTEN/NOTIFY push.</summary>
public static partial class NotificationsRepository
{
#if DEBUG
    private const string Schema = "debug";
    public const string NotifyChannel = "sksb_notify_debug";
#else
    private const string Schema = "app";
    public const string NotifyChannel = "sksb_notify_app";
#endif
    private const string Table = $"{Schema}.user_notifications";
    private static readonly object _schemaLock = new();
    private static bool _schemaEnsured;

    static NotificationsRepository()
    {
        DefaultTypeMap.MatchNamesWithUnderscores = true;
    }

    // =========================================================================
    // 1. CONNECTION & SCHEMA
    // =========================================================================
    private static NpgsqlConnection OpenConnection()
    {
        ServerEnvironment.GuardConnection();
        var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.DefaultConnectionString)
        {
            Timeout = 5,
            CommandTimeout = 30
        };
        var conn = new NpgsqlConnection(csb.ConnectionString);
        try { conn.Open(); }
        catch { conn.Dispose(); throw; }
        return conn;
    }

    internal static string LoadSchemaSql()
    {
        using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("notifications_schema.sql");
        if (stream == null)
            throw new InvalidOperationException("Embedded resource 'notifications_schema.sql' not found.");
        using var reader = new StreamReader(stream, Encoding.UTF8);
        string sql = reader.ReadToEnd();
#if DEBUG
        sql = sql.Replace("CREATE SCHEMA IF NOT EXISTS app;", "CREATE SCHEMA IF NOT EXISTS debug;")
                 .Replace("app.user_notifications", "debug.user_notifications");
#endif
        return sql;
    }

    internal static void ResetSchemaCache()
    {
        lock (_schemaLock) { _schemaEnsured = false; }
    }

    public static void EnsureSchema()
    {
        if (_schemaEnsured) return;
        lock (_schemaLock)
        {
            if (_schemaEnsured) return;
            string sql = LoadSchemaSql();
            using var conn = OpenConnection();
            conn.Execute(sql);
            _schemaEnsured = true;
        }
    }

    private static NpgsqlConnection OpenEnsured()
    {
        EnsureSchema();
        return OpenConnection();
    }

    private static string Truncate(string? s, int max)
    {
        s = (s ?? string.Empty).Trim().Replace("\r", " ").Replace("\n", " ");
        return s.Length <= max ? s : s[..(max - 1)] + "…";
    }

    // =========================================================================
    // 2. RECIPIENTS & PUSH
    // =========================================================================
    /// <summary>Active non-admin users with effective Edit access (direct permission or active delegation) to the manager.</summary>
    public static List<int> GetEditableManagerRecipients(NpgsqlConnection conn, string managerKey, int excludeUserId)
        => GetManagerRecipients(conn, managerKey, excludeUserId, includeReadOnly: false);

    /// <summary>Active non-admin users with Edit (or Edit/Read-Only when <paramref name="includeReadOnly"/>) access via permission or active delegation.</summary>
    public static List<int> GetManagerRecipients(NpgsqlConnection conn, string managerKey, int excludeUserId, bool includeReadOnly, NpgsqlTransaction? trans = null)
    {
        const string sql = @"
SELECT DISTINCT u.user_id
FROM app.users u
WHERE u.is_active = TRUE AND u.is_admin = FALSE AND u.user_id <> @excludeUserId
  AND (
    EXISTS (SELECT 1 FROM app.user_permissions p
            WHERE p.user_id = u.user_id AND p.manager_key = @k
              AND (p.access_level = 'edit' OR (@ro AND p.access_level = 'read_only')))
    OR EXISTS (SELECT 1 FROM app.access_delegations d
               WHERE d.to_user_id = u.user_id AND (d.manager_key = @k OR d.manager_key IS NULL)
                 AND (d.granted_level = 'edit' OR (@ro AND d.granted_level = 'read_only'))
                 AND d.revoked_at IS NULL
                 AND CURRENT_DATE BETWEEN d.starts_on AND d.ends_on)
  )";
        string k = (managerKey ?? string.Empty).Trim().ToLowerInvariant();
        return conn.Query<int>(sql, new { k, excludeUserId, ro = includeReadOnly }, transaction: trans).ToList();
    }

    public static void CreateManagerNotification(string managerKey, string category, string priority, string title, string body,
        int actorUserId = 0, string? actorDisplayName = null, string? sourceType = null, string? sourceId = null,
        string actionType = NotificationActions.OpenManager, string? actionPayload = null)
    {
        using var conn = OpenEnsured();
        bool urgent = string.Equals(priority, NotificationPriority.Urgent, StringComparison.OrdinalIgnoreCase);
        var recipients = GetManagerRecipients(conn, managerKey, actorUserId, includeReadOnly: urgent).Distinct().ToList();
        if (recipients.Count == 0) return;
        foreach (int uid in recipients)
            Insert(conn, uid, category, priority, title, body, managerKey, sourceType, sourceId,
                actorUserId > 0 ? actorUserId : null, actorDisplayName, actionType, actionPayload ?? managerKey);
        EmitNotify(conn, recipients);
    }

    public static void EmitNotify(NpgsqlConnection conn, IEnumerable<int> userIds)
    {
        try
        {
            string payload = string.Join(",", userIds.Distinct());
            if (payload.Length == 0) return;
            conn.Execute("SELECT pg_notify(@channel, @payload)", new { channel = NotifyChannel, payload });
        }
        catch
        {
        }
    }

    private const string InsertSql = @"
INSERT INTO " + Table + @"
 (user_id, category, priority, title, body, manager_key, source_type, source_id,
  actor_user_id, actor_display_name, action_type, action_payload)
VALUES
 (@UserId, @Category, @Priority, @Title, @Body, @ManagerKey, @SourceType, @SourceId,
  @ActorUserId, @ActorDisplayName, @ActionType, @ActionPayload)";

    private static void Insert(NpgsqlConnection conn, int userId, string category, string priority, string title, string body,
        string? managerKey, string? sourceType, string? sourceId, int? actorUserId, string? actorDisplayName,
        string actionType, string actionPayload, NpgsqlTransaction? trans = null)
    {
        conn.Execute(InsertSql, new
        {
            UserId = userId,
            Category = category,
            Priority = priority,
            Title = Truncate(title, 180),
            Body = body ?? string.Empty,
            ManagerKey = managerKey,
            SourceType = sourceType,
            SourceId = sourceId,
            ActorUserId = actorUserId,
            ActorDisplayName = Truncate(actorDisplayName, 120),
            ActionType = actionType,
            ActionPayload = actionPayload ?? string.Empty
        }, transaction: trans);
    }

    // =========================================================================
    // 3. CREATE
    // =========================================================================
    public static void CreateNotification(int userId, string category, string priority, string title, string body,
        string? managerKey = null, string? sourceType = null, string? sourceId = null,
        int? actorUserId = null, string? actorDisplayName = null,
        string actionType = NotificationActions.None, string actionPayload = "")
    {
        if (userId <= 0) return;
        using var conn = OpenEnsured();
        Insert(conn, userId, category, priority, title, body, managerKey, sourceType, sourceId,
            actorUserId, actorDisplayName, actionType, actionPayload);
        EmitNotify(conn, new[] { userId });
    }

    public static void NotifyManagerComment(ManagerComment comment, int actorUserId, string actorDisplayName, int? parentAuthorUserId = null)
    {
        using var conn = OpenEnsured();
        var recipients = GetEditableManagerRecipients(conn, comment.ManagerKey, actorUserId);
        if (parentAuthorUserId.HasValue && parentAuthorUserId.Value > 0 && parentAuthorUserId.Value != actorUserId
            && !recipients.Contains(parentAuthorUserId.Value))
            recipients.Add(parentAuthorUserId.Value);
        if (recipients.Count == 0) return;

        string display = ManagerKeys.DisplayName(comment.ManagerKey);
        string title = comment.IsReply ? $"New reply in {display}" : $"New comment in {display}";
        string anchor = string.Join(" · ", new[] { comment.RecordLabel, comment.ColumnHeader }
            .Where(s => !string.IsNullOrWhiteSpace(s)));
        string body = string.IsNullOrEmpty(anchor)
            ? $"{actorDisplayName}: {Truncate(comment.Body, 140)}"
            : $"{actorDisplayName} ({anchor}): {Truncate(comment.Body, 140)}";
        string category = comment.IsReply ? NotificationCategories.CommentReply : NotificationCategories.CommentNew;
        string sourceId = (comment.ParentCommentId ?? comment.CommentId).ToString();

        foreach (int uid in recipients.Distinct())
            Insert(conn, uid, category, NotificationPriority.Normal, title, body, comment.ManagerKey,
                "comment", sourceId, actorUserId, actorDisplayName, NotificationActions.OpenManager, comment.ManagerKey);
        EmitNotify(conn, recipients);
    }

    public static void NotifyCommentResolved(string managerKey, long commentId, int commentAuthorUserId,
        string commentPreview, int resolvedByUserId, string resolvedByDisplayName)
    {
        if (commentAuthorUserId <= 0 || commentAuthorUserId == resolvedByUserId) return;
        using var conn = OpenEnsured();
        Insert(conn, commentAuthorUserId, NotificationCategories.CommentResolved, NotificationPriority.Normal,
            $"Comment resolved in {ManagerKeys.DisplayName(managerKey)}",
            $"{resolvedByDisplayName} resolved your comment: {Truncate(commentPreview, 140)}",
            managerKey, "comment_resolved", commentId.ToString(), resolvedByUserId, resolvedByDisplayName,
            NotificationActions.OpenManager, managerKey);
        EmitNotify(conn, new[] { commentAuthorUserId });
    }

    /// <summary>Marks every notification tied to the root comment resolved (root + replies) and pushes the badge update.</summary>
    public static void ResolveCommentNotifications(long rootCommentId)
    {
        using var conn = OpenEnsured();
        var affected = conn.Query<int>($@"
UPDATE {Table}
SET is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
WHERE source_type = 'comment' AND source_id = @sid AND NOT is_resolved
RETURNING user_id", new { sid = rootCommentId.ToString() }).ToList();
        if (affected.Count > 0) EmitNotify(conn, affected);
    }

    public static void NotifyManagerEdited(string managerKey, int actorUserId, string actorDisplayName, string? detail = null)
    {
        using var conn = OpenEnsured();
        var recipients = GetEditableManagerRecipients(conn, managerKey, actorUserId);
        if (recipients.Count == 0) return;

        string display = ManagerKeys.DisplayName(managerKey);
        string title = $"{display} was edited";
        string body = string.IsNullOrWhiteSpace(detail)
            ? $"{actorDisplayName} made changes in {display}."
            : $"{actorDisplayName}: {Truncate(detail, 140)}";

        foreach (int uid in recipients.Distinct())
        {
            int updated = conn.Execute($@"
UPDATE {Table}
SET actor_user_id = @actorUserId, actor_display_name = @actorName, body = @body,
    is_read = FALSE, read_at = NULL, updated_at = CURRENT_TIMESTAMP
WHERE user_id = @uid AND category = 'manager_edited' AND manager_key = @mk
  AND NOT is_resolved AND updated_at >= CURRENT_TIMESTAMP - INTERVAL '15 minutes'",
                new { actorUserId, actorName = Truncate(actorDisplayName, 120), body, uid, mk = managerKey });
            if (updated == 0)
                Insert(conn, uid, NotificationCategories.ManagerEdited, NotificationPriority.Normal, title, body,
                    managerKey, "manager_edit", managerKey, actorUserId, actorDisplayName,
                    NotificationActions.OpenManager, managerKey);
        }
        EmitNotify(conn, recipients);
    }

    /// <summary>Marks unresolved <c>manager_edited</c> notifications for a user and manager as resolved and pushes the badge update.</summary>
    public static void ResolveManagerEditedNotifications(int userId, string managerKey)
    {
        if (userId <= 0 || string.IsNullOrWhiteSpace(managerKey)) return;
        string mk = managerKey.Trim().ToLowerInvariant();
        using var conn = OpenEnsured();
        int affected = conn.Execute($@"
UPDATE {Table}
SET is_read = TRUE, read_at = COALESCE(read_at, CURRENT_TIMESTAMP),
    is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
WHERE user_id = @userId AND category = @category AND LOWER(manager_key) = @mk AND NOT is_resolved",
            new { userId, category = NotificationCategories.ManagerEdited, mk });
        if (affected > 0) EmitNotify(conn, new[] { userId });
    }

    // =========================================================================
    // 4. READ / DISMISS
    // =========================================================================
    public static NotificationSnapshot FetchUnresolved(int userId, int limit = 50)
    {
        var snap = new NotificationSnapshot();
        try
        {
            using var conn = OpenEnsured();
            snap.Items = conn.Query<UserNotification>($@"
SELECT * FROM {Table}
WHERE user_id = @userId AND NOT is_resolved
ORDER BY CASE WHEN priority = 'urgent' THEN 0 ELSE 1 END, updated_at DESC
LIMIT @limit", new { userId, limit }).ToList();
            var counts = conn.QuerySingle<(long total, long urgent)>($@"
SELECT COUNT(*), COUNT(*) FILTER (WHERE priority = 'urgent')
FROM {Table} WHERE user_id = @userId AND NOT is_resolved", new { userId });
            snap.UnresolvedCount = (int)counts.total;
            snap.UrgentCount = (int)counts.urgent;
        }
        catch (Exception ex)
        {
            snap.IsOffline = true;
            snap.ErrorMessage = ex.Message;
        }
        return snap;
    }

    public static void Dismiss(long notificationId, int userId)
    {
        using var conn = OpenEnsured();
        conn.Execute($@"
UPDATE {Table}
SET is_read = TRUE, read_at = COALESCE(read_at, CURRENT_TIMESTAMP),
    is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
WHERE notification_id = @notificationId AND user_id = @userId", new { notificationId, userId });
    }

    public static void MarkAllResolved(int userId)
    {
        using var conn = OpenEnsured();
        conn.Execute($@"
UPDATE {Table}
SET is_read = TRUE, read_at = COALESCE(read_at, CURRENT_TIMESTAMP),
    is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
WHERE user_id = @userId AND NOT is_resolved", new { userId });
    }
}
