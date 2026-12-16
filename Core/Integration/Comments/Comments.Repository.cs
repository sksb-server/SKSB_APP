namespace SKSB_App.Core.Integration.Comments;

using System.Collections.Concurrent;
using System.Reflection;
using System.Text;
using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Notifications;

///<summary>PostgreSQL-backed comments repository (<c>debug.*</c> in Debug builds, <c>app.*</c> in Release builds). Rows are never hard-deleted (archive only).</summary>
public static class CommentsRepository
{
#if DEBUG
    private const string Schema = "debug";
#else
    private const string Schema = "app";
#endif
    private const int MaxBodyLength = 2000;
    private static readonly System.Text.RegularExpressions.Regex MentionRegex = new(@"@([A-Za-z0-9_.\-]+)", System.Text.RegularExpressions.RegexOptions.Compiled);
    private static readonly object _schemaLock = new();
    private static bool _schemaEnsured;
    private static readonly ConcurrentDictionary<string, CommentCounts> _counts = new();

    static CommentsRepository()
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
        using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("comments_schema.sql");
        if (stream == null)
            throw new InvalidOperationException("Embedded resource 'comments_schema.sql' not found.");
        using var reader = new StreamReader(stream, Encoding.UTF8);
        string sql = reader.ReadToEnd();
#if DEBUG
        sql = sql.Replace("CREATE SCHEMA IF NOT EXISTS app;", "CREATE SCHEMA IF NOT EXISTS debug;")
                 .Replace("app.manager_comments", "debug.manager_comments")
                 .Replace("app.manager_comment_reads", "debug.manager_comment_reads");
#endif
        return sql;
    }

    internal static void ResetSchemaCache()
    {
        lock (_schemaLock)
        {
            _schemaEnsured = false;
            _counts.Clear();
        }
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

    private static string NormKey(string managerKey) => (managerKey ?? string.Empty).Trim().ToLowerInvariant();

    // =========================================================================
    // 2. COUNTS
    // =========================================================================
    public static CommentCounts GetCachedCounts(string managerKey) =>
        _counts.TryGetValue(NormKey(managerKey), out var c) ? c : new CommentCounts();

    private const string OpenCountSql =
        $"SELECT COUNT(*) FROM {Schema}.manager_comments WHERE manager_key = @k AND parent_comment_id IS NULL AND status = 'open'";

    private const string UnreadCountSql = $@"SELECT COUNT(*) FROM {Schema}.manager_comments
        WHERE manager_key = @k AND status <> 'archived' AND author_user_id <> @uid
          AND created_at > COALESCE((SELECT last_read_at FROM {Schema}.manager_comment_reads WHERE user_id = @uid AND manager_key = @k), '-infinity'::timestamptz)";

    public static CommentCounts FetchCounts(string managerKey, int currentUserId)
    {
        string k = NormKey(managerKey);
        CommentCounts result;
        try
        {
            using var conn = OpenEnsured();
            result = new CommentCounts
            {
                OpenCount = conn.ExecuteScalar<int>(OpenCountSql, new { k }),
                UnreadCount = conn.ExecuteScalar<int>(UnreadCountSql, new { k, uid = currentUserId })
            };
        }
        catch (Exception ex) when (ServerEnvironment.IsOffline || ServerEnvironment.IsConnectionException(ex))
        {
            var env = CommentsCache.Load(k);
            result = new CommentCounts
            {
                OpenCount = env?.Comments.Count(c => c.ParentCommentId == null && c.Status == CommentStatuses.Open) ?? 0,
                UnreadCount = 0,
                FromCache = true,
                CachedAtUtc = env?.CachedAtUtc
            };
        }
        _counts[k] = result;
        return result;
    }

    // =========================================================================
    // 3. FEED
    // =========================================================================
    private const string SelectSql = $@"SELECT c.*,
            au.username AS author_username, au.display_name AS author_display_name,
            ru.username AS resolved_by_username, ru.display_name AS resolved_by_display_name,
            xu.username AS archived_by_username, xu.display_name AS archived_by_display_name
        FROM {Schema}.manager_comments c
        JOIN app.users au ON au.user_id = c.author_user_id
        LEFT JOIN app.users ru ON ru.user_id = c.resolved_by_user_id
        LEFT JOIN app.users xu ON xu.user_id = c.archived_by_user_id";

    public static CommentFeedResult FetchComments(string managerKey, int currentUserId, bool markRead = false)
    {
        string k = NormKey(managerKey);
        try
        {
            using var conn = OpenEnsured();
            var list = conn.Query<ManagerComment>(SelectSql + " WHERE c.manager_key = @k ORDER BY c.created_at ASC, c.comment_id ASC", new { k }).ToList();
            CommentsCache.Save(k, list);

            int open = conn.ExecuteScalar<int>(OpenCountSql, new { k });
            int unread = conn.ExecuteScalar<int>(UnreadCountSql, new { k, uid = currentUserId });

            if (markRead && currentUserId > 0)
            {
                UpsertRead(conn, k, currentUserId);
                unread = 0;
            }

            _counts[k] = new CommentCounts { OpenCount = open, UnreadCount = unread };
            return new CommentFeedResult { Comments = list, OpenCount = open, UnreadCount = unread };
        }
        catch (Exception ex) when (ServerEnvironment.IsOffline || ServerEnvironment.IsConnectionException(ex))
        {
            var env = CommentsCache.Load(k);
            var list = env?.Comments ?? new List<ManagerComment>();
            int open = list.Count(c => c.ParentCommentId == null && c.Status == CommentStatuses.Open);
            _counts[k] = new CommentCounts { OpenCount = open, FromCache = true, CachedAtUtc = env?.CachedAtUtc };
            return new CommentFeedResult
            {
                Comments = list,
                OpenCount = open,
                IsOffline = true,
                CachedAtUtc = env?.CachedAtUtc,
                ErrorMessage = ex.Message
            };
        }
    }

    // =========================================================================
    // 4. WRITES
    // =========================================================================
    public static ManagerComment PostComment(string managerKey, CommentAnchor anchor, int authorUserId, string body, long? parentCommentId = null, IReadOnlyList<int>? explicitMentionedUserIds = null)
    {
        string k = NormKey(managerKey);
        if (!AuthContext.CanComment(k)) throw new UnauthorizedAccessException("You do not have permission to comment on this manager.");
        if (authorUserId <= 0) throw new ArgumentException("Invalid author.", nameof(authorUserId));
        string text = (body ?? string.Empty).Trim();
        if (text.Length == 0) throw new ArgumentException("Comment cannot be empty.", nameof(body));
        if (text.Length > MaxBodyLength) throw new ArgumentException($"Comment exceeds {MaxBodyLength} characters.", nameof(body));
        anchor ??= new CommentAnchor();

        using var conn = OpenEnsured();
        string scope = anchor.ScopeType, sheet = anchor.SheetName, table = anchor.TableName, rkey = anchor.RecordKey,
               rlabel = anchor.RecordLabel, col = anchor.ColumnHeader, cell = anchor.CellAddress;

        int? parentAuthorUserId = null;
        if (parentCommentId.HasValue)
        {
            var p = conn.QuerySingleOrDefault<ManagerComment>(
                $"SELECT * FROM {Schema}.manager_comments WHERE comment_id = @id", new { id = parentCommentId.Value });
            if (p == null || p.ManagerKey != k) throw new InvalidOperationException("Parent comment not found.");
            if (p.ParentCommentId.HasValue) throw new InvalidOperationException("Replies can only target a root comment.");
            if (p.Status != CommentStatuses.Open) throw new InvalidOperationException("Parent comment is not open.");
            parentAuthorUserId = p.AuthorUserId;
            scope = p.ScopeType; sheet = p.SheetName; table = p.TableName; rkey = p.RecordKey;
            rlabel = p.RecordLabel; col = p.ColumnHeader; cell = p.CellAddress;
        }

        var names = MentionRegex.Matches(text).Select(m => m.Groups[1].Value.ToLowerInvariant()).Distinct().ToArray();
        var ids = (explicitMentionedUserIds ?? Array.Empty<int>()).Where(i => i > 0).Distinct().ToArray();
        int[] mentioned = Array.Empty<int>();
        if (names.Length > 0 || ids.Length > 0)
        {
            mentioned = conn.Query<int>(
                @"SELECT user_id FROM app.users
                  WHERE is_active AND user_id <> @authorUserId
                    AND (LOWER(username) = ANY(@names) OR user_id = ANY(@ids))
                  ORDER BY user_id",
                new { authorUserId, names, ids }).ToArray();
        }

        long id = conn.ExecuteScalar<long>($@"INSERT INTO {Schema}.manager_comments
            (manager_key, scope_type, sheet_name, table_name, record_key, record_label, column_header, cell_address,
             parent_comment_id, author_user_id, body, mentioned_user_ids)
            VALUES (@k, @scope, @sheet, @table, @rkey, @rlabel, @col, @cell, @parent, @author, @text, @mentioned)
            RETURNING comment_id",
            new { k, scope, sheet, table, rkey, rlabel, col, cell, parent = parentCommentId, author = authorUserId, text, mentioned });

        var created = conn.QuerySingle<ManagerComment>(SelectSql + " WHERE c.comment_id = @id", new { id });
        string actorName = !string.IsNullOrWhiteSpace(created.AuthorDisplayName) ? created.AuthorDisplayName! : (!string.IsNullOrWhiteSpace(created.AuthorUsername) ? created.AuthorUsername! : "Someone");
        _ = Task.Run(() =>
        {
            try { NotificationsRepository.NotifyManagerComment(created, authorUserId, actorName, parentAuthorUserId); }
            catch (Exception ex) { AppLogger.Warn($"[Notifications] Failed to notify comment #{created.CommentId}: {ex.Message}"); }
        });
        return created;
    }

    public static void EditComment(string managerKey, long commentId, int actorUserId, string newBody)
    {
        string k = NormKey(managerKey);
        string text = (newBody ?? string.Empty).Trim();
        if (text.Length == 0) throw new ArgumentException("Comment cannot be empty.", nameof(newBody));
        if (text.Length > MaxBodyLength) throw new ArgumentException($"Comment exceeds {MaxBodyLength} characters.", nameof(newBody));

        using var conn = OpenEnsured();
        int n = conn.Execute($@"UPDATE {Schema}.manager_comments
            SET body = @text, edited_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
            WHERE comment_id = @commentId AND manager_key = @k AND author_user_id = @actorUserId AND status = 'open'",
            new { text, commentId, k, actorUserId });
        if (n == 0) throw new InvalidOperationException("Only the author can edit an open comment.");
    }

    public static void SetResolved(string managerKey, long commentId, int actorUserId, bool resolved)
    {
        string k = NormKey(managerKey);
        if (!AuthContext.CanModerateComments(k)) throw new UnauthorizedAccessException("You do not have permission to resolve comments.");

        using var conn = OpenEnsured();
        int n = resolved
            ? conn.Execute($@"UPDATE {Schema}.manager_comments
                SET status = 'resolved', resolved_by_user_id = @actorUserId, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
                WHERE comment_id = @commentId AND manager_key = @k AND parent_comment_id IS NULL AND status = 'open'",
                new { commentId, k, actorUserId })
            : conn.Execute($@"UPDATE {Schema}.manager_comments
                SET status = 'open', resolved_by_user_id = NULL, resolved_at = NULL, updated_at = CURRENT_TIMESTAMP
                WHERE comment_id = @commentId AND manager_key = @k AND parent_comment_id IS NULL AND status = 'resolved'",
                new { commentId, k });
        if (n == 0) throw new InvalidOperationException("Comment not found or not in a state that allows this change.");

        if (resolved)
        {
            var info = conn.QuerySingleOrDefault<(int AuthorUserId, string Body)>(
                $"SELECT author_user_id AS AuthorUserId, body AS Body FROM {Schema}.manager_comments WHERE comment_id = @commentId",
                new { commentId });
            string? sessionName = AuthContext.CurrentSession?.DisplayName;
            if (string.IsNullOrWhiteSpace(sessionName)) sessionName = AuthContext.CurrentSession?.Username;
            string? actorName = sessionName;
            if (string.IsNullOrWhiteSpace(actorName))
                actorName = conn.ExecuteScalar<string?>(
                    "SELECT COALESCE(NULLIF(TRIM(display_name), ''), username) FROM app.users WHERE user_id = @actorUserId",
                    new { actorUserId });
            if (string.IsNullOrWhiteSpace(actorName)) actorName = "Someone";
            int authorUserId = info.AuthorUserId;
            string bodyPreview = info.Body ?? string.Empty;
            string name = actorName!;
            _ = Task.Run(() =>
            {
                try
                {
                    NotificationsRepository.ResolveCommentNotifications(commentId);
                    NotificationsRepository.NotifyCommentResolved(k, commentId, authorUserId, bodyPreview, actorUserId, name);
                }
                catch (Exception ex) { AppLogger.Warn($"[Notifications] Failed to notify resolve #{commentId}: {ex.Message}"); }
            });
        }
    }

    public static void SetArchived(string managerKey, long commentId, int actorUserId, bool archived)
    {
        string k = NormKey(managerKey);
        bool moderator = AuthContext.CanModerateComments(k);
        if (!archived && !moderator) throw new UnauthorizedAccessException("You do not have permission to unarchive comments.");

        using var conn = OpenEnsured();
        int n;
        if (archived)
        {
            n = conn.Execute($@"UPDATE {Schema}.manager_comments
                SET status = 'archived', archived_by_user_id = @actorUserId, archived_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
                WHERE comment_id = @commentId AND manager_key = @k AND status <> 'archived'
                  AND (@moderator OR (author_user_id = @actorUserId AND status = 'open'))",
                new { commentId, k, actorUserId, moderator });
        }
        else
        {
            n = conn.Execute($@"UPDATE {Schema}.manager_comments
                SET status = 'open', archived_by_user_id = NULL, archived_at = NULL, updated_at = CURRENT_TIMESTAMP
                WHERE comment_id = @commentId AND manager_key = @k AND status = 'archived'",
                new { commentId, k });
        }
        if (n == 0) throw new InvalidOperationException("Comment not found or you are not allowed to change it.");
        if (archived)
        {
            _ = Task.Run(() =>
            {
                try { NotificationsRepository.ResolveCommentNotifications(commentId); }
                catch (Exception ex) { AppLogger.Warn($"[Notifications] Failed to clear notifications for #{commentId}: {ex.Message}"); }
            });
        }
    }

    public static void MarkRead(string managerKey, int userId)
    {
        if (userId <= 0) return;
        string k = NormKey(managerKey);
        using var conn = OpenEnsured();
        UpsertRead(conn, k, userId);
        if (_counts.TryGetValue(k, out var c))
            _counts[k] = new CommentCounts { OpenCount = c.OpenCount, UnreadCount = 0, FromCache = c.FromCache, CachedAtUtc = c.CachedAtUtc };
    }

    private static void UpsertRead(NpgsqlConnection conn, string k, int userId) =>
        conn.Execute($@"INSERT INTO {Schema}.manager_comment_reads (user_id, manager_key, last_read_at)
            VALUES (@userId, @k, CURRENT_TIMESTAMP)
            ON CONFLICT (user_id, manager_key) DO UPDATE SET last_read_at = CURRENT_TIMESTAMP",
            new { userId, k });
}
