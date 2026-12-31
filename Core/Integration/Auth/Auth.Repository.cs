namespace SKSB_App.Core.Integration.Auth;

using System.Reflection;
using System.Text;
using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;

/// <summary>PostgreSQL-backed auth repository (<c>app.*</c> schema). Admin accounts require password sign-in (never auto-logged-in or cached offline).</summary>
public static class AuthRepository
{
    private const string CoverageText = "Auto-Fallback (all primary holders on leave)";
    private static readonly object _schemaLock = new();
    private static bool _schemaEnsured;

    static AuthRepository()
    {
        DefaultTypeMap.MatchNamesWithUnderscores = true;
    }

    private static string BuildMode =>
#if DEBUG
        "Debug";
#else
        "Release";
#endif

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

    public static void EnsureSchema()
    {
        if (_schemaEnsured) return;
        lock (_schemaLock)
        {
            if (_schemaEnsured) return;
            using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("auth_schema.sql");
            if (stream == null)
                throw new InvalidOperationException("Embedded resource 'auth_schema.sql' not found.");
            using var reader = new StreamReader(stream, Encoding.UTF8);
            string sql = reader.ReadToEnd();

            using var conn = OpenConnection();
            if (!ServerDispatcher.IsSchemaAtVersion(conn, null, ServerDispatcher.AuthSchemaKey, ServerDispatcher.AuthSchemaVersion))
            {
                // Best-effort statements run outside any transaction (a caught PostgresException must not abort a tx).
                // The version is recorded only when every statement succeeded, so a missing table / non-owner client retries next start.
                bool allOk = true;
                conn.Execute(sql);
                try { conn.Execute("ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS email VARCHAR(200) NOT NULL DEFAULT '';"); } catch (PostgresException) { allOk = false; }
                try
                {
                    conn.Execute(@"
                        CREATE TABLE IF NOT EXISTS public.staff_telegram_links (
                            telegram_user_id BIGINT UNIQUE,
                            staff_id BIGINT PRIMARY KEY REFERENCES public.staff_master(staff_id),
                            user_id BIGINT,
                            link_code VARCHAR(32) UNIQUE,
                            link_code_expires_at TIMESTAMPTZ,
                            reference_photo_key TEXT NOT NULL DEFAULT '',
                            face_embedding REAL[],
                            profile_photo_status VARCHAR(32) NOT NULL DEFAULT 'Unset',
                            profile_photo_updated_at TIMESTAMPTZ,
                            is_active BOOLEAN NOT NULL DEFAULT TRUE,
                            created_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
                            updated_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
                        );");
                }
                catch (PostgresException) { allOk = false; /* staff_master missing or non-owner client */ }
                try { conn.Execute("ALTER TABLE IF EXISTS app.users ADD COLUMN IF NOT EXISTS preferred_language VARCHAR(16);"); } catch (PostgresException) { allOk = false; }
                try { conn.Execute("ALTER TABLE IF EXISTS app.users ADD COLUMN IF NOT EXISTS project_focus JSONB;"); } catch (PostgresException) { allOk = false; }
                try { conn.Execute("ALTER TABLE IF EXISTS app.users ADD COLUMN IF NOT EXISTS permission_tags text[] NOT NULL DEFAULT '{}'::text[];"); } catch (PostgresException) { allOk = false; }
                try { conn.Execute("ALTER TABLE IF EXISTS app.known_devices ADD COLUMN IF NOT EXISTS mac_address VARCHAR(32);"); } catch (PostgresException) { allOk = false; }
                try { conn.Execute("ALTER TABLE IF EXISTS app.known_devices ADD COLUMN IF NOT EXISTS wol_interface VARCHAR(32);"); } catch (PostgresException) { allOk = false; }
                try { conn.Execute("ALTER TABLE IF EXISTS public.staff_telegram_links ADD COLUMN IF NOT EXISTS preferred_language VARCHAR(16);"); } catch (PostgresException) { allOk = false; }
                try { conn.Execute("ALTER TABLE IF EXISTS public.staff_telegram_links ADD COLUMN IF NOT EXISTS language_locked BOOLEAN NOT NULL DEFAULT FALSE;"); } catch (PostgresException) { allOk = false; }
                try
                {
                    conn.Execute(@"
                        UPDATE app.users u
                        SET staff_id = stl.staff_id, updated_at = CURRENT_TIMESTAMP
                        FROM public.staff_telegram_links stl
                        WHERE u.staff_id IS NULL
                          AND stl.user_id = u.user_id
                          AND stl.staff_id > 0
                          AND NOT EXISTS (SELECT 1 FROM app.users u2 WHERE u2.staff_id = stl.staff_id);");
                }
                catch (PostgresException) { allOk = false; }
                if (allOk)
                {
                    // A non-owner client cannot write schema_versions; never let that abort EnsureSchema before the 'he' bootstrap.
                    try
                    {
                        using var tx = conn.BeginTransaction();
                        ServerDispatcher.RecordSchemaVersion(conn, tx, ServerDispatcher.AuthSchemaKey, ServerDispatcher.AuthSchemaVersion);
                        tx.Commit();
                    }
                    catch (PostgresException) { /* non-owner client; version retried next start */ }
                }
            }
            if (conn.ExecuteScalar<int?>("SELECT 1 FROM app.users WHERE username = 'he'") == null)
            {
                string? bootstrapPwd = Environment.GetEnvironmentVariable("SKSB_BOOTSTRAP_ADMIN_PASSWORD");
                if (!string.IsNullOrWhiteSpace(bootstrapPwd))
                {
                    conn.Execute(@"
                        INSERT INTO app.users (username, display_name, password_hash, is_admin, is_active, must_change_password)
                        VALUES ('he', 'He', @h, TRUE, TRUE, TRUE)
                        ON CONFLICT (username) DO NOTHING",
                        new { h = PasswordHasher.HashPassword(bootstrapPwd) });
                }
                else
                {
                    System.Diagnostics.Debug.WriteLine("[Auth] Admin account 'he' is absent. SKSB_BOOTSTRAP_ADMIN_PASSWORD is required to bootstrap the initial admin account; skipping seed.");
                }
            }
            _schemaEnsured = true;
        }
    }

    private static NpgsqlConnection OpenEnsured()
    {
        EnsureSchema();
        return OpenConnection();
    }

    // =========================================================================
    // 2. USERS
    // =========================================================================
    private const string UsersFrom = "app.users u LEFT JOIN staff_master s ON s.staff_id = u.staff_id";

    private const string UserCols = @"u.user_id, u.staff_id, u.username,
        COALESCE(NULLIF(TRIM(s.nickname), ''), NULLIF(TRIM(s.short_name), ''), u.display_name) AS display_name,
        COALESCE(NULLIF(TRIM(s.email), ''), u.email) AS email,
        u.email_notify_mode, u.fallback_managers, u.password_hash, u.is_admin, u.is_active, u.erp_username,
        u.must_change_password, u.password_expires_at, u.created_at, u.updated_at, u.last_login_at, u.preferred_language, u.project_focus::text AS project_focus_json,
        COALESCE(u.permission_tags, '{}'::text[]) AS permission_tags";

    public static bool HasAnyAdminUser()
    {
        using var conn = OpenEnsured();
        return conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM app.users WHERE is_admin AND is_active)");
    }

    public static List<UserAccount> GetAllUsers()
    {
        using var conn = OpenEnsured();
        return conn.Query<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} ORDER BY u.username").ToList();
    }

    public static UserAccount? GetUserByUsername(string username)
    {
        using var conn = OpenEnsured();
        return conn.QueryFirstOrDefault<UserAccount>(
            $"SELECT {UserCols} FROM {UsersFrom} WHERE LOWER(u.username) = LOWER(@u)", new { u = (username ?? string.Empty).Trim() });
    }

    public static UserAccount? GetUserById(int userId)
    {
        using var conn = OpenEnsured();
        return conn.QueryFirstOrDefault<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} WHERE u.user_id = @userId", new { userId });
    }

    public static UserAccount? GetUserByStaffId(long staffId)
    {
        using var conn = OpenEnsured();
        return conn.QueryFirstOrDefault<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} WHERE u.staff_id = @staffId", new { staffId });
    }

    /// <summary>Inserts (UserId == 0) or updates a user; never touches <c>password_hash</c>. Returns the user id.</summary>
    public static int UpsertUser(UserAccount u)
    {
        using var conn = OpenEnsured();
        string username = u.Username.Trim();
        string? displayName = u.DisplayName;
        string? email = u.Email;
        if (u.StaffId.HasValue)
        {
            try
            {
                var sp = conn.Query<(string, string)>(
                    "SELECT COALESCE(NULLIF(TRIM(nickname), ''), NULLIF(TRIM(short_name), ''), '') AS short_name, COALESCE(email, '') AS email FROM staff_master WHERE staff_id = @StaffId",
                    new { StaffId = u.StaffId.Value }).ToList();
                if (sp.Count > 0)
                {
                    if (!string.IsNullOrWhiteSpace(sp[0].Item1)) displayName = sp[0].Item1;
                    if (!string.IsNullOrWhiteSpace(sp[0].Item2)) email = sp[0].Item2;
                }
            }
            catch (PostgresException) { }
        }
        string? projectFocusJson = ProjectFocusConfig.ToJson(ProjectFocusConfig.ParseJson(u.ProjectFocusJson));
        string[] permissionTags = NormalizeTags(u.PermissionTags);
        if (u.UserId <= 0)
        {
            return conn.ExecuteScalar<int>(@"
                INSERT INTO app.users (staff_id, username, display_name, email, email_notify_mode, fallback_managers,
                                       is_admin, is_active, erp_username, must_change_password, project_focus, permission_tags)
                VALUES (@StaffId, @username, @DisplayName, @Email, @EmailNotifyMode, @FallbackManagers,
                        @IsAdmin, @IsActive, @ErpUsername, @MustChangePassword, CAST(@ProjectFocusJson AS jsonb), @PermissionTags)
                RETURNING user_id",
                new { u.StaffId, username, DisplayName = displayName, Email = email, u.EmailNotifyMode, u.FallbackManagers, u.IsAdmin, u.IsActive, u.ErpUsername, u.MustChangePassword, ProjectFocusJson = projectFocusJson, PermissionTags = permissionTags });
        }
        conn.Execute(@"
            UPDATE app.users SET staff_id = @StaffId, username = @username, display_name = @DisplayName, email = @Email,
                email_notify_mode = @EmailNotifyMode, fallback_managers = @FallbackManagers, is_admin = @IsAdmin,
                is_active = @IsActive, erp_username = @ErpUsername, must_change_password = @MustChangePassword,
                project_focus = CAST(@ProjectFocusJson AS jsonb),
                permission_tags = @PermissionTags,
                updated_at = CURRENT_TIMESTAMP
            WHERE user_id = @UserId",
            new { u.UserId, u.StaffId, username, DisplayName = displayName, Email = email, u.EmailNotifyMode, u.FallbackManagers, u.IsAdmin, u.IsActive, u.ErpUsername, u.MustChangePassword, ProjectFocusJson = projectFocusJson, PermissionTags = permissionTags });
        return u.UserId;
    }

    private static string[] NormalizeTags(IEnumerable<string>? tags)
        => (tags ?? Array.Empty<string>())
            .Select(t => (t ?? string.Empty).Trim().ToLowerInvariant())
            .Where(t => t.Length > 0).Distinct().ToArray();

    private static bool IsTeamLeader(NpgsqlConnection conn, long? staffId)
    {
        if (!staffId.HasValue) return false;
        try
        {
            return conn.ExecuteScalar<bool>(@"SELECT EXISTS (SELECT 1 FROM public.daily_project_schedules WHERE schedule_date = CURRENT_DATE AND team_leader_staff_id = @sid)
                OR EXISTS (SELECT 1 FROM public.teams_master WHERE team_leader_staff_id = @sid)", new { sid = staffId.Value });
        }
        catch { return false; }
    }

    public static bool IsStaffTeamLeader(long? staffId)
    {
        try { using var conn = OpenEnsured(); return IsTeamLeader(conn, staffId); }
        catch { return false; }
    }

    public static bool IsTelegramLinked(int userId, long? staffId)
    {
        try
        {
            using var conn = OpenEnsured();
            return conn.ExecuteScalar<bool>(@"SELECT EXISTS (SELECT 1 FROM public.staff_telegram_links WHERE is_active AND telegram_user_id IS NOT NULL
                AND (user_id = @uid OR (@sid::bigint IS NOT NULL AND staff_id = @sid)))", new { uid = userId, sid = staffId });
        }
        catch { return false; }
    }

    public static void SetPassword(int userId, string newPassword, bool mustChangePassword)
    {
        using var conn = OpenEnsured();
        conn.Execute(@"UPDATE app.users SET password_hash = @h, must_change_password = @m, password_expires_at = NULL, updated_at = CURRENT_TIMESTAMP
                       WHERE user_id = @userId",
            new { h = PasswordHasher.HashPassword(newPassword), m = mustChangePassword, userId });
    }

    private const string TempPasswordAlphabet = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789";

    /// <summary>Issues a one-time temporary password (non-admin only) that expires after <paramref name="expiryHours"/>.</summary>
    public static bool IssueTemporaryPassword(int userId, out string tempPassword, int expiryHours = 24)
    {
        expiryHours = Math.Clamp(expiryHours, 1, 168);
        var chars = new char[12];
        for (int i = 0; i < chars.Length; i++)
            chars[i] = TempPasswordAlphabet[System.Security.Cryptography.RandomNumberGenerator.GetInt32(TempPasswordAlphabet.Length)];
        string pwd = new string(chars);
        using var conn = OpenEnsured();
        string? uname = conn.ExecuteScalar<string?>(@"UPDATE app.users SET password_hash = @h, must_change_password = TRUE,
                       password_expires_at = CURRENT_TIMESTAMP + make_interval(hours => @hours), updated_at = CURRENT_TIMESTAMP
                       WHERE user_id = @userId AND NOT is_admin RETURNING username",
            new { h = PasswordHasher.HashPassword(pwd), hours = expiryHours, userId });
        if (uname == null) { tempPassword = string.Empty; return false; }
        tempPassword = pwd;
        LogAuditEvent("temp_password_issued", uname, false, null);
        return true;
    }

    public static bool IsPasswordExpired(DateTime? expiresAtUtc, DateTime nowUtc)
        => expiresAtUtc.HasValue && expiresAtUtc.Value.ToUniversalTime() <= nowUtc;

    public static bool DeleteUser(int userId, out string error)
    {
        error = string.Empty;
        if (userId <= 0) { error = "Invalid user."; return false; }
        if (AuthContext.CurrentSession?.UserId == userId) { error = "You cannot delete your own account."; return false; }
        using var conn = OpenEnsured();
        var target = conn.QueryFirstOrDefault<(string username, bool is_admin, bool is_active)?>(
            "SELECT username, is_admin, is_active FROM app.users WHERE user_id = @userId", new { userId });
        if (target == null) { error = "User not found."; return false; }
        string uname = target.Value.username;
        if (target.Value.is_admin && target.Value.is_active)
        {
            long others = conn.ExecuteScalar<long>("SELECT COUNT(*) FROM app.users WHERE is_admin AND is_active AND user_id <> @userId", new { userId });
            if (others == 0) { error = "Cannot delete the last active admin account."; return false; }
        }
        if (conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM app.manager_comments WHERE author_user_id = @userId)", new { userId }))
        {
            error = "Cannot delete this user because they have authored manager comments. Uncheck 'Active' to deactivate instead.";
            return false;
        }
        try
        {
            conn.Execute("DELETE FROM app.users WHERE user_id = @userId", new { userId });
        }
        catch (Npgsql.PostgresException ex) when (ex.SqlState == "23503")
        {
            error = "Cannot delete this user because existing records still reference them. Uncheck 'Active' to deactivate instead.";
            return false;
        }
        LogAuditEvent("user_deleted", uname, true, null);
        error = string.Empty;
        return true;
    }

    /// <summary>Creates/updates non-sensitive fields for a staff member; never touches password, admin flag or permissions.</summary>
    public static void SyncStaffProfileFromStaffManager(long staffId, string staffName, string? username, string? email, string? fallbackManagers)
    {
        if (staffId <= 0) return;
        using var conn = OpenEnsured();
        string? uname = string.IsNullOrWhiteSpace(username) ? null : username.Trim();
        try
        {
            string? preferred = conn.ExecuteScalar<string?>(
                "SELECT COALESCE(NULLIF(TRIM(nickname), ''), NULLIF(TRIM(short_name), '')) FROM staff_master WHERE staff_id = @staffId",
                new { staffId });
            if (!string.IsNullOrWhiteSpace(preferred)) staffName = preferred;
        }
        catch (PostgresException) { }
        int updated = conn.Execute(@"
            UPDATE app.users SET display_name = @staffName, email = @email,
                fallback_managers = COALESCE(@fb, fallback_managers),
                username = COALESCE(@uname, username), updated_at = CURRENT_TIMESTAMP
            WHERE staff_id = @staffId",
            new { staffId, staffName = staffName ?? string.Empty, email, fb = fallbackManagers, uname });
        if (updated > 0 || uname == null) return;
        conn.Execute(@"
            INSERT INTO app.users (staff_id, username, display_name, email, fallback_managers)
            VALUES (@staffId, @uname, @staffName, @email, COALESCE(@fb, ''))
            ON CONFLICT (username) DO UPDATE SET staff_id = COALESCE(app.users.staff_id, EXCLUDED.staff_id),
                display_name = EXCLUDED.display_name, email = EXCLUDED.email, updated_at = CURRENT_TIMESTAMP",
            new { staffId, uname, staffName = staffName ?? string.Empty, email, fb = fallbackManagers });
    }

    // ---- Avatars ----
    public static byte[]? GetUserAvatarPng(int userId)
    {
        using var conn = OpenEnsured();
        return conn.ExecuteScalar<byte[]?>("SELECT avatar_png FROM app.users WHERE user_id = @userId", new { userId });
    }

    public static void SetUserAvatarPng(int userId, byte[]? pngBytes)
    {
        using var conn = OpenEnsured();
        conn.Execute("UPDATE app.users SET avatar_png = @pngBytes, updated_at = CURRENT_TIMESTAMP WHERE user_id = @userId",
            new { userId, pngBytes });
    }

    /// <summary>Returns the DB avatar (synced locally); imports the Windows account picture when none is stored.</summary>
    public static byte[]? EnsureUserAvatarPopulated(int userId, string username)
    {
        byte[]? bytes = GetUserAvatarPng(userId);
        if (bytes == null || bytes.Length == 0)
        {
            bytes = AvatarHelper.TryCaptureWindowsAccountPicturePng();
            if (bytes == null) return null;
            SetUserAvatarPng(userId, bytes);
        }
        AvatarHelper.SaveLocalAvatar(username, bytes);
        return bytes;
    }

    /// <summary>All users linked to a staff member (<c>staff_id IS NOT NULL</c>), keyed by staff id.</summary>
    public static Dictionary<long, UserAccount> GetUsersByStaffId()
    {
        using var conn = OpenEnsured();
        var result = new Dictionary<long, UserAccount>();
        foreach (var u in conn.Query<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} WHERE u.staff_id IS NOT NULL ORDER BY u.user_id"))
            if (u.StaffId.HasValue) result[u.StaffId.Value] = u;
        return result;
    }

    /// <summary>Staff Short Name + Email from <c>staff_master</c>, keyed by staff id (empty when the table is absent).</summary>
    public static Dictionary<long, (string ShortName, string Email)> GetStaffProfileLookup()
    {
        var result = new Dictionary<long, (string ShortName, string Email)>();
        using var conn = OpenEnsured();
        try
        {
            foreach (var r in conn.Query(@"SELECT staff_id, COALESCE(NULLIF(TRIM(nickname), ''), NULLIF(TRIM(short_name), ''), '') AS short_name,
                    COALESCE(email, '') AS email FROM staff_master"))
                result[(long)r.staff_id] = ((string)r.short_name, (string)r.email);
        }
        catch (PostgresException) { }
        return result;
    }

    /// <summary>
    /// Batch sync of non-sensitive profile fields (username, display name, email, fallback managers) from Staff Manager.
    /// Never touches <c>password_hash</c>, <c>is_admin</c>, <c>is_active</c> or <c>app.user_permissions</c>.
    /// </summary>
    public static void SyncStaffProfilesFromStaffManager(
        IEnumerable<(long StaffId, string StaffShortName, string AppUsername, string Email, string FallbackAccess)> profiles)
    {
        using var conn = OpenEnsured();
        // Raw app.users values (not the staff_master-projected ones) so changes are detected against what is stored.
        var existing = new Dictionary<long, (string DisplayName, string Email)>();
        foreach (var r in conn.Query("SELECT staff_id, COALESCE(display_name, '') AS display_name, COALESCE(email, '') AS email FROM app.users WHERE staff_id IS NOT NULL"))
            existing[(long)r.staff_id] = ((string)r.display_name, (string)r.email);

        using var tx = conn.BeginTransaction();
        foreach (var p in profiles)
        {
            if (p.StaffId <= 0) continue;
            string email = (p.Email ?? string.Empty).Trim();
            // Email-only: users are created in Office Manager; username/fallback_managers are never written here.
            if (!existing.TryGetValue(p.StaffId, out var cur)) continue;
            string shortName = (p.StaffShortName ?? string.Empty).Trim();
            bool emailSame = string.Equals(cur.Email, email, StringComparison.Ordinal);
            bool nameSame = shortName.Length == 0 || string.Equals(cur.DisplayName, shortName, StringComparison.Ordinal);
            if (emailSame && nameSame) continue;
            conn.Execute(@"
                UPDATE app.users SET email = NULLIF(@email, ''),
                    display_name = COALESCE(NULLIF(@shortName, ''), display_name), updated_at = CURRENT_TIMESTAMP
                WHERE staff_id = @StaffId",
                new { email, shortName, p.StaffId }, tx);
        }
        tx.Commit();
    }

    /// <summary>
    /// Staff on an <c>Approved</c> leave today. Falls back to the legacy (status-less) query when the
    /// <c>staff_leaves.status</c> column does not exist yet (42703, before the first Staff save migrates it).
    /// </summary>
    private static HashSet<long> QueryApprovedOnLeaveToday(System.Data.IDbConnection conn)
    {
        try
        {
            return conn.Query<long>(
                "SELECT DISTINCT staff_id FROM staff_leaves WHERE leave_date <= CURRENT_DATE " +
                "AND COALESCE(leave_end_date, leave_date) >= CURRENT_DATE AND leave_day > 0 " +
                "AND COALESCE(status, 'Approved') = 'Approved'").ToHashSet();
        }
        catch (PostgresException ex) when (ex.SqlState == "42703")
        {
            return conn.Query<long>("SELECT DISTINCT staff_id FROM staff_leaves WHERE leave_date = CURRENT_DATE AND leave_day > 0")
                .ToHashSet();
        }
    }

    private sealed class UpcomingLeaveRow
    {
        public DateTime LeaveDate { get; set; }
        public DateTime? LeaveEndDate { get; set; }
        public string LeaveType { get; set; } = string.Empty;
    }

    private sealed class DelegationWindowRow
    {
        public DateTime StartsOn { get; set; }
        public DateTime EndsOn { get; set; }
        public string? ManagerKey { get; set; }
    }

    /// <summary>
    /// Earliest contiguous run of upcoming approved leave days for which at least one of the user's primary Edit
    /// managers has no covering delegation. Returns <c>null</c> when nothing needs covering.
    /// </summary>
    public static UncoveredLeaveSummary? GetUncoveredLeaveSummary(int userId, long staffId, int lookaheadDays = 14)
    {
        try
        {
            using var conn = OpenEnsured();
            var managers = conn.Query<string>(@"
                SELECT DISTINCT LOWER(manager_key) FROM app.user_permissions
                WHERE user_id = @userId AND access_level IN ('edit', 'edit_full')", new { userId })
                .Where(m => !string.IsNullOrWhiteSpace(m)).ToList();
            if (managers.Count == 0) return null;

            const string selectPart = "SELECT leave_date AS LeaveDate, leave_end_date AS LeaveEndDate, COALESCE(leave_type, '') AS LeaveType FROM staff_leaves " +
                "WHERE staff_id = @staffId AND leave_date <= CURRENT_DATE + @lookaheadDays " +
                "AND COALESCE(leave_end_date, leave_date) >= CURRENT_DATE AND leave_day > 0 ";
            const string legacySelectPart = "SELECT leave_date AS LeaveDate, COALESCE(leave_type, '') AS LeaveType FROM staff_leaves " +
                "WHERE staff_id = @staffId AND leave_date >= CURRENT_DATE AND leave_date <= CURRENT_DATE + @lookaheadDays " +
                "AND leave_day > 0 ";
            List<UpcomingLeaveRow> leaves;
            try
            {
                leaves = conn.Query<UpcomingLeaveRow>(selectPart + "AND COALESCE(status, 'Approved') = 'Approved' ORDER BY leave_date ASC",
                    new { staffId, lookaheadDays }).ToList();
            }
            catch (PostgresException ex) when (ex.SqlState == "42703")
            {
                leaves = conn.Query<UpcomingLeaveRow>(legacySelectPart + "ORDER BY leave_date ASC", new { staffId, lookaheadDays }).ToList();
            }
            if (leaves.Count == 0) return null;

            // Expand each (possibly multi-day) leave across [max(start, today), min(end, today + lookahead)].
            var today = DateOnly.FromDateTime(DateTime.Today);
            var windowEnd = today.AddDays(lookaheadDays);
            var expanded = new List<(DateOnly Day, string LeaveType)>();
            foreach (var l in leaves)
            {
                var start = DateOnly.FromDateTime(l.LeaveDate);
                var end = l.LeaveEndDate.HasValue ? DateOnly.FromDateTime(l.LeaveEndDate.Value) : start;
                if (end < start) end = start;
                if (start < today) start = today;
                if (end > windowEnd) end = windowEnd;
                for (var d = start; d <= end; d = d.AddDays(1)) expanded.Add((d, l.LeaveType));
            }
            if (expanded.Count == 0) return null;

            var delegations = conn.Query<DelegationWindowRow>(@"
                SELECT starts_on AS StartsOn, ends_on AS EndsOn, manager_key AS ManagerKey
                FROM app.access_delegations
                WHERE from_user_id = @userId AND revoked_at IS NULL AND ends_on >= CURRENT_DATE", new { userId }).ToList();

            DateOnly? runStart = null, runEnd = null;
            string runType = string.Empty;
            int runDays = 0;
            var uncovered = new List<string>();
            foreach (var group in expanded.GroupBy(l => l.Day).OrderBy(g => g.Key))
            {
                DateOnly day = group.Key;
                var missing = managers.Where(mk => !delegations.Any(d =>
                    DateOnly.FromDateTime(d.StartsOn) <= day && DateOnly.FromDateTime(d.EndsOn) >= day &&
                    (string.IsNullOrEmpty(d.ManagerKey) || string.Equals(d.ManagerKey, mk, StringComparison.OrdinalIgnoreCase)))).ToList();
                if (missing.Count == 0)
                {
                    if (runStart != null) break; // earliest run ended
                    continue;
                }
                if (runStart != null && runEnd!.Value.AddDays(1) != day) break;
                runStart ??= day;
                runEnd = day;
                runDays++;
                if (runType.Length == 0) runType = (group.First().LeaveType ?? string.Empty).Trim();
                foreach (string mk in missing) if (!uncovered.Contains(mk)) uncovered.Add(mk);
            }
            if (runStart == null) return null;
            return new UncoveredLeaveSummary
            {
                StartDate = runStart.Value,
                EndDate = runEnd!.Value,
                DayCount = runDays,
                PrimaryLeaveType = runType,
                UncoveredManagerKeys = uncovered
            };
        }
        catch (PostgresException ex) when (ex.SqlState == "42P01")
        {
            return null;
        }
    }

    public sealed record AutoFallbackGrant(string ManagerKey, string FallbackUsername, string DisplayName, int PrimaryHoldersOnLeaveCount);

    /// <summary>Auto-fallback grants active today (every primary Edit holder of a manager is on leave).</summary>
    public static List<AutoFallbackGrant> GetActiveAutoFallbackPreview()
    {
        var result = new List<AutoFallbackGrant>();
        using var conn = OpenEnsured();
        HashSet<long> onLeave;
        try
        {
            onLeave = QueryApprovedOnLeaveToday(conn);
        }
        catch (PostgresException) { return result; }
        if (onLeave.Count == 0) return result;

        var users = conn.Query<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} WHERE u.is_active AND NOT u.is_admin").ToList();
        foreach (string m in ManagerKeys.All)
        {
            var holders = conn.Query<long>(@"
                SELECT u.staff_id FROM app.users u
                JOIN app.user_permissions p ON p.user_id = u.user_id
                WHERE u.is_active AND NOT u.is_admin AND u.staff_id IS NOT NULL
                  AND p.manager_key = @m AND p.access_level IN ('edit', 'edit_full')", new { m }).ToList();
            if (holders.Count == 0 || !holders.All(onLeave.Contains)) continue;
            foreach (var u in users)
            {
                if (u.StaffId.HasValue && onLeave.Contains(u.StaffId.Value)) continue;
                if (!ManagerKeys.ParseFallbackCsv(u.FallbackManagers).Contains(m)) continue;
                result.Add(new AutoFallbackGrant(m, u.Username,
                    string.IsNullOrWhiteSpace(u.DisplayName) ? u.Username : u.DisplayName, holders.Count));
            }
        }
        return result;
    }

    // =========================================================================
    // 2b. TELEGRAM LINKS & REFERENCE PHOTO
    // =========================================================================
    private const string TelegramCols = @"staff_id, user_id, telegram_user_id, link_code, link_code_expires_at,
        reference_photo_key, profile_photo_status, profile_photo_updated_at, is_active,
        preferred_language, COALESCE(language_locked, FALSE) AS language_locked";
    private const string LinkCodeAlphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";

    public static Dictionary<long, StaffTelegramLink> GetAllTelegramLinks()
    {
        using var conn = OpenEnsured();
        try
        {
            return conn.Query($"SELECT {TelegramCols} FROM public.staff_telegram_links").Select(r => (StaffTelegramLink)MapLink(r)).ToDictionary(l => l.StaffId);
        }
        catch (PostgresException ex) when (ex.SqlState == "42P01") { return new(); }
    }

    public static StaffTelegramLink? GetTelegramLinkByStaffId(long staffId)
    {
        using var conn = OpenEnsured();
        try
        {
            return conn.Query($"SELECT {TelegramCols} FROM public.staff_telegram_links WHERE staff_id = @staffId", new { staffId })
                .Select(r => (StaffTelegramLink)MapLink(r)).FirstOrDefault();
        }
        catch (PostgresException ex) when (ex.SqlState == "42P01") { return null; }
    }

    private static DateTimeOffset? ToDto(object? v) => v switch
    {
        DateTimeOffset o => o,
        DateTime d => new DateTimeOffset(d.Kind == DateTimeKind.Unspecified ? DateTime.SpecifyKind(d, DateTimeKind.Utc) : d),
        _ => null
    };

    private static StaffTelegramLink MapLink(dynamic r) => new()
    {
        StaffId = (long)r.staff_id,
        UserId = (long?)r.user_id,
        TelegramUserId = (long?)r.telegram_user_id,
        LinkCode = (string?)r.link_code,
        LinkCodeExpiresAt = ToDto((object?)r.link_code_expires_at),
        ReferencePhotoKey = (string?)r.reference_photo_key ?? string.Empty,
        ProfilePhotoStatus = (string?)r.profile_photo_status ?? "Unset",
        ProfilePhotoUpdatedAt = ToDto((object?)r.profile_photo_updated_at),
        IsActive = (bool)r.is_active,
        PreferredLanguage = (string?)r.preferred_language,
        LanguageLocked = (bool)r.language_locked
    };

    private static string NewLinkCode()
    {
        Span<char> c = stackalloc char[9];
        for (int i = 0; i < 9; i++)
            c[i] = i == 4 ? '-' : LinkCodeAlphabet[System.Security.Cryptography.RandomNumberGenerator.GetInt32(LinkCodeAlphabet.Length)];
        return new string(c);
    }

    private static void BackfillUserStaffId(NpgsqlConnection conn, long userId, long staffId, NpgsqlTransaction? tx = null)
    {
        try
        {
            if (tx != null) conn.Execute("SAVEPOINT sp_backfill_user_staff;", transaction: tx);
            conn.Execute(@"
                UPDATE app.users
                SET staff_id = @staffId, updated_at = CURRENT_TIMESTAMP
                WHERE user_id = @userId
                  AND staff_id IS NULL
                  AND NOT EXISTS (SELECT 1 FROM app.users WHERE staff_id = @staffId)", new { userId, staffId }, tx);
            if (tx != null) conn.Execute("RELEASE SAVEPOINT sp_backfill_user_staff;", transaction: tx);
        }
        catch (PostgresException)
        {
            if (tx != null) { try { conn.Execute("ROLLBACK TO SAVEPOINT sp_backfill_user_staff;", transaction: tx); } catch { } }
        }
    }

    private static long? ResolveAndBackfillStaffId(NpgsqlConnection conn, int userId, long? currentStaffId, NpgsqlTransaction? tx = null)
    {
        if (currentStaffId is long existing && existing > 0) return existing;
        try
        {
            long? sid = conn.ExecuteScalar<long?>(
                "SELECT staff_id FROM public.staff_telegram_links WHERE user_id = @userId AND staff_id > 0 ORDER BY updated_at DESC NULLS LAST LIMIT 1",
                new { userId }, tx);
            if (sid is long found && found > 0)
            {
                BackfillUserStaffId(conn, userId, found, tx);
                return found;
            }
        }
        catch (PostgresException ex) when (ex.SqlState == "42P01") { }
        return null;
    }

    public static long? ResolveStaffIdForUser(int userId, long? currentStaffId)
    {
        if (currentStaffId is long s && s > 0) return s;
        using var conn = OpenEnsured();
        return ResolveAndBackfillStaffId(conn, userId, currentStaffId);
    }

    public static StaffTelegramLink GenerateTelegramLinkCode(long staffId, long? userId, TimeSpan? ttl = null)
    {
        using var conn = OpenEnsured();
        if (userId is long uid && uid > 0 && staffId > 0) BackfillUserStaffId(conn, uid, staffId);
        DateTimeOffset expires = DateTimeOffset.UtcNow + (ttl ?? TimeSpan.FromHours(24));
        for (int attempt = 0; ; attempt++)
        {
            try
            {
                return MapLink(conn.QuerySingle($@"
                    INSERT INTO public.staff_telegram_links (staff_id, user_id, link_code, link_code_expires_at, is_active)
                    VALUES (@staffId, @userId, @code, @expires, TRUE)
                    ON CONFLICT (staff_id) DO UPDATE SET user_id = COALESCE(EXCLUDED.user_id, public.staff_telegram_links.user_id), link_code = EXCLUDED.link_code,
                        link_code_expires_at = EXCLUDED.link_code_expires_at, is_active = TRUE, updated_at = CURRENT_TIMESTAMP
                    RETURNING {TelegramCols}", new { staffId, userId, code = NewLinkCode(), expires }));
            }
            catch (PostgresException ex) when (ex.SqlState == "23505" && attempt < 5) { /* code collision: retry */ }
        }
    }

    public static List<StaffTelegramDirectoryRow> GetStaffTelegramDirectory()
    {
        using var conn = OpenEnsured();
        try
        {
            return conn.Query<StaffTelegramDirectoryRow>(@"
                SELECT s.staff_id AS StaffId, COALESCE(s.staff_name, '') AS StaffName, COALESCE(s.short_name, '') AS ShortName,
                       COALESCE(s.department, '') AS Department, COALESCE(s.phone, '') AS Phone,
                       COALESCE(s.contract_status, '') AS ContractStatus, u.user_id AS UserId, COALESCE(u.username, '') AS Username
                FROM staff_master s
                LEFT JOIN app.users u ON u.staff_id = s.staff_id
                ORDER BY CASE WHEN LOWER(COALESCE(s.contract_status, '')) = 'active' THEN 0 ELSE 1 END, s.staff_id").ToList();
        }
        catch (PostgresException) { return new List<StaffTelegramDirectoryRow>(); }
    }

    public static StaffTelegramLink BindTelegramUserId(long staffId, long? userId, long telegramUserId)
    {
        using var conn = OpenEnsured();
        if (userId is long uid && uid > 0 && staffId > 0) BackfillUserStaffId(conn, uid, staffId);
        return MapLink(conn.QuerySingle($@"
            INSERT INTO public.staff_telegram_links (staff_id, user_id, telegram_user_id, is_active)
            VALUES (@staffId, @userId, @telegramUserId, TRUE)
            ON CONFLICT (staff_id) DO UPDATE SET telegram_user_id = EXCLUDED.telegram_user_id,
                user_id = COALESCE(EXCLUDED.user_id, public.staff_telegram_links.user_id),
                link_code = NULL, link_code_expires_at = NULL, is_active = TRUE, updated_at = CURRENT_TIMESTAMP
            RETURNING {TelegramCols}", new { staffId, userId, telegramUserId }));
    }

    public static void UnlinkTelegramAccount(long staffId)
    {
        using var conn = OpenEnsured();
        conn.Execute(@"UPDATE public.staff_telegram_links SET telegram_user_id = NULL, link_code = NULL,
            link_code_expires_at = NULL, updated_at = CURRENT_TIMESTAMP WHERE staff_id = @staffId", new { staffId });
    }

    public static void ApproveProfilePhoto(long staffId)
    {
        using var conn = OpenEnsured();
        conn.Execute(@"UPDATE public.staff_telegram_links SET profile_photo_status = 'Active',
            updated_at = CURRENT_TIMESTAMP WHERE staff_id = @staffId", new { staffId });
    }

    public static void RejectProfilePhoto(long staffId)
    {
        using var conn = OpenEnsured();
        conn.Execute(@"UPDATE public.staff_telegram_links SET profile_photo_status = 'Unset', reference_photo_key = '',
            face_embedding = NULL, updated_at = CURRENT_TIMESTAMP WHERE staff_id = @staffId", new { staffId });
    }

    // =========================================================================
    // 2c. MY PROFILE (self-service; strictly non-sensitive columns only)
    // =========================================================================
    internal sealed class ProfileUserRow
    {
        public int UserId { get; set; }
        public long? StaffId { get; set; }
        public string Username { get; set; } = string.Empty;
        public string DisplayName { get; set; } = string.Empty;
        public string Email { get; set; } = string.Empty;
        public string? PreferredLanguage { get; set; }
    }

    internal sealed class ProfileStaffRow
    {
        public string StaffName { get; set; } = string.Empty;
        public string ShortName { get; set; } = string.Empty;
        public string Nickname { get; set; } = string.Empty;
        public string Phone { get; set; } = string.Empty;
        public string Email { get; set; } = string.Empty;
        public string JobTitle { get; set; } = string.Empty;
        public string Department { get; set; } = string.Empty;
        public string Company { get; set; } = string.Empty;
        public DateTime? JoinDate { get; set; }
        public string ContractStatus { get; set; } = string.Empty;
        public DateTime? PassportExpiryDate { get; set; }
    }

    private static readonly System.Text.RegularExpressions.Regex ProfileEmailRx =
        new(@"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$", System.Text.RegularExpressions.RegexOptions.Compiled);

    public static MyProfileSnapshot? GetMyProfile(int userId)
    {
        using var conn = OpenEnsured();
        var u = conn.QueryFirstOrDefault<ProfileUserRow>(@"
            SELECT user_id, staff_id, username, COALESCE(display_name, '') AS display_name,
                   COALESCE(email, '') AS email, preferred_language
            FROM app.users WHERE user_id = @userId", new { userId });
        if (u == null) return null;

        var snap = new MyProfileSnapshot
        {
            UserId = u.UserId,
            StaffId = u.StaffId,
            Username = u.Username,
            DisplayName = u.DisplayName,
            Email = u.Email,
            PreferredLanguage = string.IsNullOrWhiteSpace(u.PreferredLanguage) ? null : u.PreferredLanguage.Trim()
        };
        // Duty & access (read-only; available to non-staff accounts too).
        try
        {
            snap.RoleDescription = (conn.QueryFirstOrDefault<string>(@"
                SELECT fact_value FROM app.ai_learned_facts
                WHERE fact_key = @k AND category = 'user_role' AND is_active = TRUE",
                new { k = "role." + snap.Username.Trim() }) ?? string.Empty).Trim();
        }
        catch (PostgresException) { }
        try
        {
            snap.AssignedPermissions = conn.Query<UserPermissionRow>(@"
                SELECT user_id, manager_key, access_level, can_approve, updated_by, updated_at
                FROM app.user_permissions
                WHERE user_id = @userId AND LOWER(access_level) <> 'none'
                ORDER BY manager_key", new { userId }).ToList();
        }
        catch (PostgresException) { }

        long? resolvedSid = ResolveAndBackfillStaffId(conn, u.UserId, u.StaffId);
        snap.StaffId = resolvedSid;
        if (resolvedSid is not long sid || sid <= 0) return snap;

        try
        {
            var s = conn.QueryFirstOrDefault<ProfileStaffRow>(@"
                SELECT COALESCE(staff_name, '') AS staff_name, COALESCE(short_name, '') AS short_name,
                       COALESCE(nickname, '') AS nickname, COALESCE(phone, '') AS phone, COALESCE(email, '') AS email,
                       COALESCE(job_title, '') AS job_title, COALESCE(department, '')::text AS department,
                       COALESCE(company, '')::text AS company, join_date,
                       COALESCE(contract_status, '')::text AS contract_status, passport_expiry_date
                FROM staff_master WHERE staff_id = @sid", new { sid });
            if (s != null)
            {
                snap.StaffName = s.StaffName;
                snap.ShortName = s.ShortName;
                snap.Nickname = s.Nickname;
                snap.Phone = s.Phone;
                if (!string.IsNullOrWhiteSpace(s.Email)) snap.Email = s.Email;
                snap.JobTitle = s.JobTitle;
                snap.Department = s.Department;
                snap.Company = s.Company;
                snap.JoinDate = s.JoinDate;
                snap.ContractStatus = s.ContractStatus;
                snap.PassportExpiryDate = s.PassportExpiryDate;
            }
        }
        catch (PostgresException) { }

        try
        {
            var restPref = conn.QueryFirstOrDefault<string>(@"
                SELECT COALESCE(rest_day_preference, 'None')
                FROM worker_preferences WHERE staff_id = @sid", new { sid });
            if (!string.IsNullOrWhiteSpace(restPref)) snap.RestDayPreference = restPref;
        }
        catch (PostgresException) { }

        foreach (string sql in new[]
        {
            "SELECT 'WorkPermit' AS category, 'Work Permit' AS label, expiry_date, COALESCE(status, '')::text AS status FROM staff_work_permits WHERE staff_id = @sid",
            "SELECT 'VehicleLicense' AS category, COALESCE(vehicle_license_class::text, '') AS label, expiry_date, COALESCE(status, '')::text AS status FROM staff_vehicle_licenses WHERE staff_id = @sid",
            "SELECT 'SkillLicense' AS category, COALESCE(skill_license_type::text, '') AS label, expiry_date, COALESCE(status, '')::text AS status FROM staff_skill_licenses WHERE staff_id = @sid"
        })
        {
            try { snap.ComplianceItems.AddRange(conn.Query<ProfileComplianceItem>(sql + " ORDER BY expiry_date", new { sid })); }
            catch (PostgresException) { }
        }

        // STRICT PRIVACY: own job-description documents only; never broaden to other staff_files categories.
        try
        {
            snap.JobDescriptionFiles.AddRange(conn.Query<ProfileJobDocument>(@"
                SELECT file_id AS FileId,
                       COALESCE(display_name, '') AS DisplayName,
                       COALESCE(original_name, '') AS OriginalName,
                       document_date AS DocumentDate,
                       uploaded_at AS UploadedAt,
                       COALESCE(category, '') AS Category
                FROM public.staff_files
                WHERE staff_id = @sid
                  AND is_deleted = false
                  AND (
                      category = 'Job_Description'
                      OR display_name ILIKE '%job%scope%'
                      OR original_name ILIKE '%job%scope%'
                      OR display_name ILIKE '%jobscope%'
                      OR original_name ILIKE '%jobscope%'
                      OR display_name ILIKE '%job%responsib%'
                      OR original_name ILIKE '%job%responsib%'
                      OR display_name ILIKE '%job%desc%'
                      OR original_name ILIKE '%job%desc%'
                  )
                ORDER BY COALESCE(document_date, uploaded_at::date) DESC, file_id DESC", new { sid }));
        }
        catch (PostgresException) { }

        try
        {
            var link = conn.Query($"SELECT {TelegramCols} FROM public.staff_telegram_links WHERE staff_id = @sid", new { sid })
                .Select(r => (StaffTelegramLink)MapLink(r)).FirstOrDefault();
            if (link != null)
            {
                snap.IsTelegramLinked = link.IsLinked;
                snap.TelegramUserId = link.TelegramUserId;
                snap.ReferencePhotoKey = link.ReferencePhotoKey;
                snap.ProfilePhotoStatus = string.IsNullOrWhiteSpace(link.ProfilePhotoStatus) ? "Unset" : link.ProfilePhotoStatus;
                snap.LanguageLocked = link.LanguageLocked;
                if (link.HasActiveLinkCode)
                {
                    snap.ActiveLinkCode = link.LinkCode;
                    snap.LinkCodeExpiresAt = link.LinkCodeExpiresAt?.UtcDateTime;
                }
                if (string.IsNullOrWhiteSpace(snap.PreferredLanguage) && !string.IsNullOrWhiteSpace(link.PreferredLanguage))
                    snap.PreferredLanguage = link.PreferredLanguage.Trim();
            }
        }
        catch (PostgresException) { }
        return snap;
    }

    /// <summary>Validates and saves self-service profile fields in one transaction. Throws <see cref="ArgumentException"/> on invalid input.</summary>
    public static void SaveMyProfile(int userId, MyProfileUpdateRequest req)
    {
        ArgumentNullException.ThrowIfNull(req);
        string nickname = (req.Nickname ?? string.Empty).Trim();
        string phone = (req.Phone ?? string.Empty).Trim();
        string email = (req.Email ?? string.Empty).Trim();
        string restDay = (req.RestDayPreference ?? string.Empty).Trim();
        string nonStaffName = (req.NonStaffDisplayName ?? string.Empty).Trim();

        if (nickname.Length > 60) throw new ArgumentException(Loc.T("profile.err.nickname"));
        if (phone.Length > 32 || (phone.Length > 0
            && (phone.Any(c => !(char.IsDigit(c) || c is ' ' or '+' or '-' or '(' or ')')) || phone.Count(char.IsDigit) < 7)))
            throw new ArgumentException(Loc.T("profile.err.phone"));
        if (email.Length > 200 || (email.Length > 0 && !ProfileEmailRx.IsMatch(email)))
            throw new ArgumentException(Loc.T("profile.err.email"));
        if (restDay.Length == 0) restDay = "None";
        if (!Enum.TryParse<SKSB_App.Core.Types.Days>(restDay, ignoreCase: true, out var dayEnum) || !Enum.IsDefined(dayEnum))
            throw new ArgumentException(Loc.T("profile.err.restDay"));
        string lang = (req.PreferredLanguage ?? string.Empty).Trim().ToLowerInvariant();
        if (lang.Length > 0 && !AppLanguageInfo.All.Any(l => AppLanguageInfo.ToCode(l) == lang)) lang = string.Empty;
        string? langOrNull = lang.Length == 0 ? null : lang;
        string? emailOrNull = email.Length == 0 ? null : email;

        using var conn = OpenEnsured();
        var u = conn.QueryFirstOrDefault<ProfileUserRow>(
            "SELECT user_id, staff_id, username, COALESCE(display_name, '') AS display_name FROM app.users WHERE user_id = @userId", new { userId })
            ?? throw new InvalidOperationException("User account not found.");
        bool hasPrefs = conn.ExecuteScalar<bool>("SELECT to_regclass('worker_preferences') IS NOT NULL");
        bool hasLinks = conn.ExecuteScalar<bool>("SELECT to_regclass('public.staff_telegram_links') IS NOT NULL");

        long? resolvedSid = ResolveAndBackfillStaffId(conn, u.UserId, u.StaffId);
        using var tx = conn.BeginTransaction();
        if (resolvedSid is long sid && sid > 0)
        {
            conn.Execute(@"UPDATE staff_master SET nickname = @nickname, phone = @phone, email = @email,
                    updated_at = CURRENT_TIMESTAMP WHERE staff_id = @sid",
                new { nickname, phone, email, sid }, tx);
            if (hasPrefs)
                conn.Execute(@"
                    INSERT INTO worker_preferences (staff_id, rest_day_preference)
                    VALUES (@sid, @restDay)
                    ON CONFLICT (staff_id) DO UPDATE SET
                        rest_day_preference = EXCLUDED.rest_day_preference, updated_at = CURRENT_TIMESTAMP",
                    new { sid, restDay = dayEnum.ToString() }, tx);

            bool langLocked = false;
            if (hasLinks)
            {
                bool? locked = conn.ExecuteScalar<bool?>(
                    "SELECT COALESCE(language_locked, FALSE) FROM public.staff_telegram_links WHERE staff_id = @sid", new { sid }, tx);
                langLocked = locked == true;
                if (locked == false)
                    conn.Execute("UPDATE public.staff_telegram_links SET preferred_language = @langOrNull, updated_at = CURRENT_TIMESTAMP WHERE staff_id = @sid",
                        new { langOrNull, sid }, tx);
            }

            string shortName = conn.ExecuteScalar<string?>(
                "SELECT COALESCE(TRIM(short_name), '') FROM staff_master WHERE staff_id = @sid", new { sid }, tx) ?? string.Empty;
            string resolved = nickname.Length > 0 ? nickname : (shortName.Length > 0 ? shortName : u.DisplayName);
            conn.Execute(@"UPDATE app.users SET display_name = @resolved, email = @emailOrNull,
                    preferred_language = CASE WHEN @langLocked THEN preferred_language ELSE @langOrNull END,
                    updated_at = CURRENT_TIMESTAMP WHERE user_id = @userId",
                new { resolved, emailOrNull, langLocked, langOrNull, userId }, tx);
        }
        else
        {
            string display = nonStaffName.Length > 0 ? nonStaffName : u.DisplayName;
            if (display.Length > 120) throw new ArgumentException(Loc.T("profile.err.nickname"));
            conn.Execute(@"UPDATE app.users SET display_name = @display, email = @emailOrNull, preferred_language = @langOrNull,
                    updated_at = CURRENT_TIMESTAMP WHERE user_id = @userId",
                new { display, emailOrNull, langOrNull, userId }, tx);
        }
        tx.Commit();
        LogAuditEvent("profile_updated", u.Username, false, null);
    }

    // =========================================================================
    // 3. PERMISSIONS
    // =========================================================================
    private static string LevelToDb(ManagerAccessLevel l) => l switch
    {
        ManagerAccessLevel.EditFull => "edit_full",
        ManagerAccessLevel.Edit => "edit",
        ManagerAccessLevel.ReadFull => "read_full",
        ManagerAccessLevel.ReadOnly => "read_only",
        _ => "none"
    };

    private static ManagerAccessLevel LevelFromDb(string? s) => (s ?? string.Empty).Trim().ToLowerInvariant() switch
    {
        "edit_full" => ManagerAccessLevel.EditFull,
        "edit" => ManagerAccessLevel.Edit,
        "read_full" => ManagerAccessLevel.ReadFull,
        "read_only" => ManagerAccessLevel.ReadOnly,
        _ => ManagerAccessLevel.None
    };

    public static Dictionary<string, ManagerAccessLevel> GetUserPermissions(int userId)
    {
        using var conn = OpenEnsured();
        return ReadPermissions(conn, userId);
    }

    private static Dictionary<string, ManagerAccessLevel> ReadPermissions(NpgsqlConnection conn, int userId)
    {
        var result = new Dictionary<string, ManagerAccessLevel>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in conn.Query<UserPermissionRow>(
            "SELECT user_id, manager_key, access_level, updated_by, updated_at FROM app.user_permissions WHERE user_id = @userId", new { userId }))
            result[row.ManagerKey.Trim().ToLowerInvariant()] = LevelFromDb(row.AccessLevel);
        return result;
    }

    public static Dictionary<string, bool> GetUserApprovePermissions(int userId)
    {
        using var conn = OpenEnsured();
        return ReadApprovePermissions(conn, userId);
    }

    private static Dictionary<string, bool> ReadApprovePermissions(NpgsqlConnection conn, int userId)
    {
        var result = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in conn.Query<UserPermissionRow>(
            "SELECT user_id, manager_key, access_level, can_approve FROM app.user_permissions WHERE user_id = @userId", new { userId }))
            result[row.ManagerKey.Trim().ToLowerInvariant()] = row.CanApprove;
        return result;
    }

    /// <summary>Reads access levels and approve flags in a single <c>app.user_permissions</c> query.</summary>
    private static (Dictionary<string, ManagerAccessLevel> Levels, Dictionary<string, bool> Approve) ReadPermissionsAndApprove(NpgsqlConnection conn, int userId)
    {
        var levels = new Dictionary<string, ManagerAccessLevel>(StringComparer.OrdinalIgnoreCase);
        var approve = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in conn.Query<UserPermissionRow>(
            "SELECT manager_key, access_level, can_approve FROM app.user_permissions WHERE user_id = @userId", new { userId }))
        {
            string key = row.ManagerKey.Trim().ToLowerInvariant();
            levels[key] = LevelFromDb(row.AccessLevel);
            approve[key] = row.CanApprove;
        }
        return (levels, approve);
    }

    /// <summary>Upserts access levels; <paramref name="approvePerms"/> (optional) sets <c>can_approve</c> per manager (missing key = false; null = keep existing).</summary>
    public static void SetUserPermissions(int userId, Dictionary<string, ManagerAccessLevel> perms, string updatedBy,
        Dictionary<string, bool>? approvePerms = null)
    {
        using var conn = OpenEnsured();
        using var tx = conn.BeginTransaction();
        foreach (var kv in perms)
        {
            string key = kv.Key.Trim().ToLowerInvariant();
            bool approve = approvePerms != null && kv.Value != ManagerAccessLevel.None
                && approvePerms.TryGetValue(key, out var a) && a;
            conn.Execute(@"
                INSERT INTO app.user_permissions (user_id, manager_key, access_level, can_approve, updated_by)
                VALUES (@userId, @key, @level, @approve, @by)
                ON CONFLICT (user_id, manager_key) DO UPDATE SET access_level = EXCLUDED.access_level,
                    can_approve = CASE WHEN @setApprove THEN EXCLUDED.can_approve ELSE app.user_permissions.can_approve END,
                    updated_by = EXCLUDED.updated_by, updated_at = CURRENT_TIMESTAMP",
                new { userId, key, level = LevelToDb(kv.Value), approve, setApprove = approvePerms != null, by = updatedBy ?? string.Empty }, tx);
        }
        tx.Commit();
    }

    // =========================================================================
    // 4. DEVICE BINDINGS
    // =========================================================================
    private const string BindingCols = "machine_guid, machine_name, default_user_id, bound_by, bound_at, last_seen_at";

    public static List<DeviceBinding> GetAllDeviceBindings()
    {
        using var conn = OpenEnsured();
        return conn.Query<DeviceBinding>($"SELECT {BindingCols} FROM app.device_bindings ORDER BY machine_name").ToList();
    }

    /// <summary>Registers this PC in app.known_devices. Never throws (offline-safe).</summary>
    public static void RegisterCurrentDeviceSafe()
    {
        try
        {
            string guid = MachineIdentity.GetMachineGuid();
            if (guid.Length == 0) return;
            EnsureSchema();
            string mac = MachineIdentity.GetPrimaryMacAddress();
            using var conn = OpenConnection();
            conn.Execute(@"
                INSERT INTO app.known_devices (machine_guid, machine_name, windows_user, mac_address, last_seen_at)
                VALUES (@guid, @name, @winUser, @mac, CURRENT_TIMESTAMP)
                ON CONFLICT (machine_guid) DO UPDATE SET machine_name = EXCLUDED.machine_name,
                    windows_user = EXCLUDED.windows_user,
                    mac_address = COALESCE(NULLIF(EXCLUDED.mac_address, ''), app.known_devices.mac_address),
                    last_seen_at = CURRENT_TIMESTAMP",
                new { guid, name = MachineIdentity.GetMachineName(), winUser = Environment.UserName ?? string.Empty,
                      mac = string.IsNullOrEmpty(mac) ? null : mac });
        }
        catch { /* offline / unavailable: never disrupt startup */ }
    }

    public static List<KnownDevice> GetAllKnownDevicesWithBinding()
    {
        using var conn = OpenEnsured();
        return conn.Query<KnownDevice>(@"
            SELECT COALESCE(k.machine_guid, b.machine_guid) AS machine_guid,
                   COALESCE(NULLIF(k.machine_name, ''), b.machine_name, '') AS machine_name,
                   COALESCE(k.windows_user, '') AS windows_user,
                   COALESCE(k.last_seen_at, b.last_seen_at) AS last_seen_at,
                   u.user_id AS bound_user_id,
                   u.username AS bound_username
            FROM app.known_devices k
            FULL OUTER JOIN app.device_bindings b ON b.machine_guid = k.machine_guid
            LEFT JOIN app.users u ON u.user_id = b.default_user_id
            ORDER BY last_seen_at DESC").ToList();
    }

    public static DeviceBinding? GetDeviceBinding(string machineGuid)
    {
        using var conn = OpenEnsured();
        return conn.QueryFirstOrDefault<DeviceBinding>(
            $"SELECT {BindingCols} FROM app.device_bindings WHERE machine_guid = @machineGuid", new { machineGuid });
    }

    public static void UpsertDeviceBinding(string machineGuid, string machineName, int defaultUserId, string boundBy)
    {
        using var conn = OpenEnsured();
        conn.Execute(@"
            INSERT INTO app.device_bindings (machine_guid, machine_name, default_user_id, bound_by)
            VALUES (@machineGuid, @machineName, @defaultUserId, @boundBy)
            ON CONFLICT (machine_guid) DO UPDATE SET machine_name = EXCLUDED.machine_name,
                default_user_id = EXCLUDED.default_user_id, bound_by = EXCLUDED.bound_by,
                bound_at = CURRENT_TIMESTAMP, last_seen_at = CURRENT_TIMESTAMP",
            new { machineGuid, machineName, defaultUserId, boundBy = boundBy ?? string.Empty });
    }

    public static void DeleteDeviceBinding(string machineGuid)
    {
        using var conn = OpenEnsured();
        conn.Execute("DELETE FROM app.device_bindings WHERE machine_guid = @machineGuid", new { machineGuid });
    }

    public static void TouchDeviceBinding(string machineGuid, string machineName)
    {
        using var conn = OpenEnsured();
        conn.Execute("UPDATE app.device_bindings SET last_seen_at = CURRENT_TIMESTAMP, machine_name = @machineName WHERE machine_guid = @machineGuid",
            new { machineGuid, machineName });
    }

    // =========================================================================
    // 5. DELEGATIONS
    // =========================================================================
    public static List<AccessDelegation> GetAllDelegations()
    {
        using var conn = OpenEnsured();
        return conn.Query<AccessDelegation>(@"
            SELECT delegation_id, from_user_id, to_user_id, manager_key, granted_level, can_approve, starts_on, ends_on,
                   reason, revoked_at, created_by, created_at
            FROM app.access_delegations ORDER BY created_at DESC").ToList();
    }

    public static long CreateDelegation(int fromUserId, int toUserId, string? managerKey, ManagerAccessLevel level,
        DateTime startsOn, DateTime endsOn, string reason, string createdBy, bool canApprove = false)
    {
        using var conn = OpenEnsured();
        return conn.ExecuteScalar<long>(@"
            INSERT INTO app.access_delegations (from_user_id, to_user_id, manager_key, granted_level, can_approve, starts_on, ends_on, reason, created_by)
            VALUES (@fromUserId, @toUserId, @managerKey, @level, @canApprove, @s, @e, @reason, @createdBy)
            RETURNING delegation_id",
            new
            {
                fromUserId, toUserId, canApprove,
                managerKey = string.IsNullOrWhiteSpace(managerKey) ? null : managerKey.Trim().ToLowerInvariant(),
                level = LevelToDb(level) is var lv && lv != "none" ? lv : "read_only",
                s = startsOn.Date, e = endsOn.Date,
                reason = reason ?? string.Empty, createdBy = createdBy ?? string.Empty
            });
    }

    public static void RevokeDelegation(long delegationId)
    {
        using var conn = OpenEnsured();
        conn.Execute("UPDATE app.access_delegations SET revoked_at = CURRENT_TIMESTAMP WHERE delegation_id = @delegationId AND revoked_at IS NULL",
            new { delegationId });
    }

    // ---- Self-service delegation (primary Edit owners only) ----
    private const int MaxSelfDelegationDays = 30;

    /// <summary>Canonical manager keys where the user holds a PRIMARY <c>edit</c> permission (no delegation/fallback/admin).</summary>
    public static List<string> GetPrimaryEditManagers(int userId)
    {
        using var conn = OpenEnsured();
        var keys = conn.Query<string>(
            "SELECT manager_key FROM app.user_permissions WHERE user_id = @userId AND access_level IN ('edit', 'edit_full')", new { userId });
        return keys.Select(k => (k ?? string.Empty).Trim().ToLowerInvariant())
            .Where(k => ManagerKeys.All.Contains(k)).Distinct()
            .OrderBy(k => Array.IndexOf(ManagerKeys.All, k)).ToList();
    }

    public static List<UserAccount> GetActiveNonAdminUsersExcept(int excludeUserId)
    {
        using var conn = OpenEnsured();
        return conn.Query<UserAccount>(
            $"SELECT {UserCols} FROM {UsersFrom} WHERE u.is_active AND NOT u.is_admin AND u.user_id <> @excludeUserId ORDER BY u.display_name, u.username",
            new { excludeUserId }).ToList();
    }

    public static List<AccessDelegation> GetDelegationsCreatedByUser(int fromUserId)
    {
        using var conn = OpenEnsured();
        return conn.Query<AccessDelegation>(@"
            SELECT delegation_id, from_user_id, to_user_id, manager_key, granted_level, can_approve, starts_on, ends_on,
                   reason, revoked_at, created_by, created_at
            FROM app.access_delegations WHERE from_user_id = @fromUserId ORDER BY created_at DESC",
            new { fromUserId }).ToList();
    }

    public static bool CreateSelfDelegation(int fromUserId, int toUserId, string managerKey, ManagerAccessLevel grantedLevel,
        DateOnly startsOn, DateOnly endsOn, string reason, out string? errorMessage, bool canApprove = false)
    {
        errorMessage = null;
        string key = (managerKey ?? string.Empty).Trim().ToLowerInvariant();
        if (fromUserId == toUserId) { errorMessage = "You cannot delegate access to yourself."; return false; }
        if (grantedLevel is ManagerAccessLevel.None) { errorMessage = "Invalid access level."; return false; }
        if (endsOn < startsOn) { errorMessage = "End date must not be before start date."; return false; }
        if (endsOn.DayNumber - startsOn.DayNumber > MaxSelfDelegationDays)
        { errorMessage = $"Self-delegation is limited to {MaxSelfDelegationDays} days."; return false; }
        if (!ManagerKeys.All.Contains(key)) { errorMessage = "Unknown manager."; return false; }

        using var conn = OpenEnsured();
        var fromUser = conn.QueryFirstOrDefault<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} WHERE u.user_id = @fromUserId", new { fromUserId });
        if (fromUser == null || !fromUser.IsActive) { errorMessage = "Your account is not active."; return false; }
        bool primaryEdit = conn.ExecuteScalar<bool>(
            "SELECT EXISTS (SELECT 1 FROM app.user_permissions WHERE user_id = @fromUserId AND manager_key = @key AND access_level IN ('edit', 'edit_full'))",
            new { fromUserId, key });
        if (!primaryEdit) { errorMessage = "You do not hold primary Edit access to this manager."; return false; }
        if (canApprove && !conn.ExecuteScalar<bool>(
                "SELECT EXISTS (SELECT 1 FROM app.user_permissions WHERE user_id = @fromUserId AND manager_key = @key AND can_approve)",
                new { fromUserId, key }))
        { errorMessage = "You cannot delegate approval for a manager where you do not hold Approve."; return false; }
        var toUser = conn.QueryFirstOrDefault<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} WHERE u.user_id = @toUserId", new { toUserId });
        if (toUser == null || !toUser.IsActive || toUser.IsAdmin) { errorMessage = "Covering user must be an active non-admin user."; return false; }

        conn.Execute(@"
            INSERT INTO app.access_delegations (from_user_id, to_user_id, manager_key, granted_level, can_approve, starts_on, ends_on, reason, created_by)
            VALUES (@fromUserId, @toUserId, @key, @level, @canApprove, @s, @e, @reason, @createdBy)",
            new
            {
                fromUserId, toUserId, key, canApprove,
                level = LevelToDb(grantedLevel),
                s = startsOn.ToDateTime(TimeOnly.MinValue), e = endsOn.ToDateTime(TimeOnly.MinValue),
                reason = reason ?? string.Empty, createdBy = fromUser.Username
            });
        LogAuditEvent("self_delegation_created", fromUser.Username, false, null);
        return true;
    }

    public static bool RevokeSelfDelegation(long delegationId, int fromUserId)
    {
        using var conn = OpenEnsured();
        int n = conn.Execute(@"UPDATE app.access_delegations SET revoked_at = CURRENT_TIMESTAMP
            WHERE delegation_id = @delegationId AND from_user_id = @fromUserId AND revoked_at IS NULL",
            new { delegationId, fromUserId });
        if (n == 0) return false;
        string uname = conn.ExecuteScalar<string?>("SELECT username FROM app.users WHERE user_id = @fromUserId", new { fromUserId }) ?? string.Empty;
        LogAuditEvent("self_delegation_revoked", uname, false, null);
        return true;
    }

    // =========================================================================
    // 6. EFFECTIVE PERMISSIONS
    // =========================================================================
    private sealed class DelegationSigRow
    {
        public long DelegationId { get; set; }
        public int FromUserId { get; set; }
        public int ToUserId { get; set; }
        public string? ManagerKey { get; set; }
        public string? GrantedLevel { get; set; }
        public bool CanApprove { get; set; }
        public DateTime StartsOn { get; set; }
        public DateTime EndsOn { get; set; }
        public string? FromUsername { get; set; }
    }

    public static Dictionary<string, ManagerAccessLevel> ResolveEffectivePermissions(UserAccount user, out Dictionary<string, string> coverageGrants)
        => ResolveEffectivePermissions(user, out coverageGrants, out _);

    public static Dictionary<string, ManagerAccessLevel> ResolveEffectivePermissions(UserAccount user,
        out Dictionary<string, string> coverageGrants, out Dictionary<string, string> accessSignatures)
        => ResolveEffectivePermissions(user, out coverageGrants, out accessSignatures, out _);

    public static Dictionary<string, ManagerAccessLevel> ResolveEffectivePermissions(UserAccount user,
        out Dictionary<string, string> coverageGrants, out Dictionary<string, string> accessSignatures,
        out Dictionary<string, bool> approvePerms)
    {
        coverageGrants = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        accessSignatures = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        approvePerms = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        var result = new Dictionary<string, ManagerAccessLevel>(StringComparer.OrdinalIgnoreCase);
        foreach (string k in ManagerKeys.All) { result[k] = ManagerAccessLevel.None; approvePerms[k] = false; }

        if (user.IsAdmin)
        {
            foreach (string k in ManagerKeys.All) { result[k] = ManagerAccessLevel.EditFull; approvePerms[k] = true; }
            return result;
        }

        using var conn = OpenEnsured();
        var (levelRows, approveRows) = ReadPermissionsAndApprove(conn, user.UserId);
        foreach (var kv in levelRows)
            if (result.ContainsKey(kv.Key)) result[kv.Key] = kv.Value;
        foreach (var kv in approveRows)
            if (approvePerms.ContainsKey(kv.Key) && kv.Value) approvePerms[kv.Key] = true;

        // Manual delegations
        var delegations = conn.Query<DelegationSigRow>(@"
            SELECT d.delegation_id, d.from_user_id, d.to_user_id, d.manager_key, d.granted_level, d.can_approve, d.starts_on, d.ends_on,
                   u.username AS from_username
            FROM app.access_delegations d
            LEFT JOIN app.users u ON u.user_id = d.from_user_id
            WHERE d.to_user_id = @uid AND d.revoked_at IS NULL AND CURRENT_DATE BETWEEN d.starts_on AND d.ends_on",
            new { uid = user.UserId }).ToList();
        foreach (var d in delegations)
        {
            var granted = LevelFromDb(d.GrantedLevel);
            if (granted == ManagerAccessLevel.None) granted = ManagerAccessLevel.ReadOnly;
            var fromPerms = ReadPermissions(conn, d.FromUserId);
            var fromApprove = d.CanApprove ? ReadApprovePermissions(conn, d.FromUserId) : null;
            IEnumerable<string> keys = string.IsNullOrWhiteSpace(d.ManagerKey)
                ? ManagerKeys.All.Where(k => fromPerms.TryGetValue(k, out var l) && l >= ManagerAccessLevel.ReadOnly)
                : [d.ManagerKey.Trim().ToLowerInvariant()];
            foreach (string k in keys)
            {
                if (!result.ContainsKey(k)) continue;
                var cap = fromPerms.TryGetValue(k, out var fl) ? fl : ManagerAccessLevel.None;
                var eff = (ManagerAccessLevel)Math.Min((int)granted, (int)cap);
                if (eff > ManagerAccessLevel.None && fromApprove != null
                    && fromApprove.TryGetValue(k, out var fa) && fa)
                    approvePerms[k] = true;
                if (eff > result[k])
                {
                    result[k] = eff;
                    coverageGrants[k] = "Delegation";
                    string fromName = string.IsNullOrWhiteSpace(d.FromUsername) ? $"user#{d.FromUserId}" : d.FromUsername!;
                    accessSignatures[k] = $"delegated by {fromName} (#{d.DelegationId}, {d.StartsOn:yyyy-MM-dd}..{d.EndsOn:yyyy-MM-dd})";
                }
            }
        }

        // Automatic fallback coverage
        try
        {
            var onLeave = QueryApprovedOnLeaveToday(conn);
            var fallback = ManagerKeys.ParseFallbackCsv(user.FallbackManagers);
            bool userOnLeave = user.StaffId.HasValue && onLeave.Contains(user.StaffId.Value);
            if (fallback.Count > 0 && !userOnLeave)
            {
                foreach (string m in ManagerKeys.All)
                {
                    if (!fallback.Contains(m) || result[m] >= ManagerAccessLevel.Edit) continue;
                    var holders = conn.Query<(long staff_id, string username, bool can_approve)>(@"
                        SELECT u.staff_id, u.username, p.can_approve FROM app.users u
                        JOIN app.user_permissions p ON p.user_id = u.user_id
                        WHERE u.is_active AND NOT u.is_admin AND u.staff_id IS NOT NULL
                          AND p.manager_key = @m AND p.access_level IN ('edit', 'edit_full')", new { m }).ToList();
                    if (holders.Count > 0 && holders.All(h => onLeave.Contains(h.staff_id)))
                    {
                        result[m] = result[m] == ManagerAccessLevel.ReadFull ? ManagerAccessLevel.EditFull : ManagerAccessLevel.Edit;
                        if (holders.Any(h => h.can_approve)) approvePerms[m] = true;
                        coverageGrants[m] = CoverageText;
                        accessSignatures[m] = $"fallback (on leave: {string.Join(", ", holders.Select(h => h.username))})";
                    }
                }
            }
        }
        catch (PostgresException) { /* staff_leaves may not exist yet */ }

        return result;
    }

    /// <summary>Best-effort sync of the app language to <c>app.users</c> and the Telegram link (shared with DMZ_Bots). Never throws.</summary>
    public static void TrySyncPreferredLanguageToDb(int userId, long? staffId, string langCode)
    {
        try
        {
            using var conn = OpenEnsured();
            conn.Execute("UPDATE app.users SET preferred_language = @lang, updated_at = CURRENT_TIMESTAMP WHERE user_id = @userId",
                new { lang = langCode, userId });
            if (staffId is > 0)
                conn.Execute("UPDATE public.staff_telegram_links SET preferred_language = @lang, updated_at = CURRENT_TIMESTAMP WHERE staff_id = @staffId",
                    new { lang = langCode, staffId });
        }
        catch { /* offline, missing column or unprivileged client: language stays local */ }
    }

    // ---- Project Manager Focus ----
    /// <summary>Category -> sorted distinct company short names that currently have projects assigned.</summary>
    public static Dictionary<string, List<string>> GetAssignedProjectCategoryCompanies()
    {
        var result = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        try
        {
            using var conn = OpenEnsured();
            var rows = conn.Query<(string category, string company_name)>(@"
                SELECT DISTINCT p.category, TRIM(c.short_company_name) AS company_name
                FROM public.project_master p
                JOIN public.company_master c ON c.company_id = p.company_id
                WHERE COALESCE(TRIM(c.short_company_name), '') <> ''
                  AND p.category IN ('iJob', 'MWO', 'PVT', 'Other')
                ORDER BY p.category, company_name");
            foreach (var (cat, company) in rows)
            {
                if (!result.TryGetValue(cat, out var list)) result[cat] = list = new List<string>();
                if (!list.Contains(company, StringComparer.OrdinalIgnoreCase)) list.Add(company);
            }
            foreach (var l in result.Values) l.Sort(StringComparer.OrdinalIgnoreCase);
        }
        catch (PostgresException) { result.Clear(); }
        return result;
    }

    private static ProjectFocusConfig? ResolveEffectiveProjectFocus(NpgsqlConnection conn, UserAccount user,
        Dictionary<string, ManagerAccessLevel> perms, Dictionary<string, string> coverageGrants)
    {
        if (!perms.TryGetValue(ManagerKeys.Project, out var projLvl) || projLvl == ManagerAccessLevel.None) return null;
        var own = ProjectFocusConfig.ParseJson(user.ProjectFocusJson);
        bool softOverride = user.PermissionTags?.Any(t => string.Equals(t?.Trim(), PermissionTagNames.SoftProjectFocus, StringComparison.OrdinalIgnoreCase)) == true;

        var delegatorConfigs = new List<ProjectFocusConfig?>();
        try
        {
            var rows = conn.Query<(int from_user_id, string? focus)>(@"
                SELECT d.from_user_id, u.project_focus::text AS focus
                FROM app.access_delegations d
                JOIN app.users u ON u.user_id = d.from_user_id
                WHERE d.to_user_id = @uid AND d.revoked_at IS NULL AND CURRENT_DATE BETWEEN d.starts_on AND d.ends_on
                  AND (d.manager_key IS NULL OR TRIM(d.manager_key) = '' OR LOWER(TRIM(d.manager_key)) = 'project')",
                new { uid = user.UserId }).ToList();
            foreach (var (fromId, focus) in rows)
            {
                var fromPerms = ReadPermissions(conn, fromId);
                bool hasProject = fromPerms.TryGetValue(ManagerKeys.Project, out var fl) && fl >= ManagerAccessLevel.ReadOnly;
                if (!hasProject) continue;
                delegatorConfigs.Add(ProjectFocusConfig.ParseJson(focus));
            }
        }
        catch (PostgresException) { }

        if (delegatorConfigs.Count > 0)
        {
            var sources = new List<ProjectFocusConfig?>();
            if (own != null) sources.Add(own);
            sources.AddRange(delegatorConfigs);

            var merged = new ProjectFocusConfig();
            if (sources.All(s => s != null && s.HasGeneralFocus))
            {
                var general = new List<string>();
                foreach (var e in sources.SelectMany(s => s!.General).Select(e => e.Trim()).Where(e => e.Length > 0))
                    if (!general.Contains(e, StringComparer.OrdinalIgnoreCase)) general.Add(e);
                var allCats = general.Where(e => e.EndsWith(":*", StringComparison.Ordinal))
                    .Select(e => e[..^2]).ToHashSet(StringComparer.OrdinalIgnoreCase);
                merged.General = general.Where(e => e.EndsWith(":*", StringComparison.Ordinal)
                    || !allCats.Contains(e.Split(':')[0])).ToList();
            }
            if (sources.All(s => s != null && s.HasInternalFocus))
            {
                var internals = new List<string>();
                foreach (var e in sources.SelectMany(s => s!.Internal).Select(e => e.Trim()).Where(e => e.Length > 0))
                    if (!internals.Contains(e, StringComparer.OrdinalIgnoreCase)) internals.Add(e);
                merged.Internal = internals;
            }
            merged.HardGate = !softOverride && !merged.IsEmpty;
            return merged.IsEmpty ? null : merged;
        }

        if (own != null)
        {
            own.HardGate = !softOverride && !own.IsEmpty;
            return own;
        }

        if (coverageGrants.TryGetValue(ManagerKeys.Project, out var grant)
            && string.Equals(grant, CoverageText, StringComparison.Ordinal))
        {
            var guessed = new ProjectFocusConfig();
            if (perms.TryGetValue(ManagerKeys.Vehicle, out var vl) && vl >= ManagerAccessLevel.ReadOnly)
                guessed.Internal.Add("Vehicle");
            if ((perms.TryGetValue(ManagerKeys.Staff, out var sl) && sl >= ManagerAccessLevel.ReadOnly)
                || (perms.TryGetValue(ManagerKeys.Claim, out var cl) && cl >= ManagerAccessLevel.ReadOnly))
                guessed.Internal.Add("Office");
            return guessed.IsEmpty ? null : guessed;
        }
        return null;
    }

    private static AuthSessionSnapshot BuildSession(UserAccount user, bool isSwitched, string? defaultUsername)
    {
        var perms = ResolveEffectivePermissions(user, out var coverage, out var signatures, out var approvePerms);
        ProjectFocusConfig? focus = null;
        var permTags = new HashSet<string>(NormalizeTags(user.PermissionTags), StringComparer.OrdinalIgnoreCase);
        var tags = new HashSet<string>(permTags, StringComparer.OrdinalIgnoreCase) { PermissionTagNames.OfficeUser };
        if (user.IsAdmin || (perms.TryGetValue(ManagerKeys.Schedule, out var schedLv) && schedLv >= ManagerAccessLevel.Edit))
            tags.Add(PermissionTagNames.ScheduleEditor);
        try
        {
            using var focusConn = OpenEnsured();
            focus = ResolveEffectiveProjectFocus(focusConn, user, perms, coverage);
            if (IsTeamLeader(focusConn, user.StaffId)) tags.Add(PermissionTagNames.TeamLeader);
        }
        catch (Exception ex) when (ex is PostgresException || ServerEnvironment.IsConnectionException(ex)) { }
        return new AuthSessionSnapshot
        {
            PermissionTags = permTags,
            Tags = tags,
            UserId = user.UserId,
            StaffId = user.StaffId,
            Username = user.Username,
            DisplayName = string.IsNullOrWhiteSpace(user.DisplayName) ? user.Username : user.DisplayName,
            Email = user.Email,
            PreferredLanguage = user.PreferredLanguage,
            IsAdmin = user.IsAdmin,
            IsSwitchedUser = isSwitched,
            DefaultUsername = defaultUsername,
            MachineGuid = MachineIdentity.GetMachineGuid(),
            Permissions = perms,
            ApprovePermissions = approvePerms,
            CoverageGrants = coverage,
            AccessSignatures = signatures,
            EffectiveProjectFocus = focus,
            IssuedAtUtc = DateTime.UtcNow
        };
    }

    /// <summary>Re-resolves permissions/delegation/focus from the DB for an active non-soft session. Null = not refreshable.</summary>
    public static AuthSessionSnapshot? RefreshSessionAccess(AuthSessionSnapshot current)
    {
        if (current == null || current.IsSoftLogin || current.UserId <= 0) return null;
        var user = GetUserById(current.UserId);
        if (user == null || !user.IsActive) return null;
        var refreshed = BuildSession(user, current.IsSwitchedUser, current.DefaultUsername);
        refreshed.IssuedAtUtc = current.IssuedAtUtc; // never defeat the daily midnight logout
        refreshed.IsOfflineSession = false;
        return refreshed;
    }

    public static bool HasSessionAccessChanged(AuthSessionSnapshot a, AuthSessionSnapshot b)
    {
        if (a.IsAdmin != b.IsAdmin) return true;
        if (!DictEquals(a.Permissions, b.Permissions)) return true;
        if (!DictEquals(a.ApprovePermissions, b.ApprovePermissions)) return true;
        if (!DictEquals(a.CoverageGrants, b.CoverageGrants)) return true;
        if (!DictEquals(a.AccessSignatures, b.AccessSignatures)) return true;
        return System.Text.Json.JsonSerializer.Serialize(a.EffectiveProjectFocus)
            != System.Text.Json.JsonSerializer.Serialize(b.EffectiveProjectFocus);

        static bool DictEquals<TV>(Dictionary<string, TV>? x, Dictionary<string, TV>? y)
        {
            x ??= new(StringComparer.OrdinalIgnoreCase);
            y ??= new(StringComparer.OrdinalIgnoreCase);
            if (x.Count != y.Count) return false;
            var cmp = EqualityComparer<TV>.Default;
            foreach (var kv in x)
            {
                var found = y.Keys.FirstOrDefault(k => string.Equals(k, kv.Key, StringComparison.OrdinalIgnoreCase));
                if (found == null || !cmp.Equals(kv.Value, y[found])) return false;
            }
            return true;
        }
    }

    // =========================================================================
    // 7. AUTHENTICATION
    // =========================================================================
    public static AuthLoginResult AuthenticatePassword(string username, string password, bool isSwitchUser, string? defaultUsername, bool rememberOnThisPc)
    {
        try
        {
            RegisterCurrentDeviceSafe();
            var user = GetUserByUsername(username);
            string uname = (username ?? string.Empty).Trim();
            bool credentialsOk = user != null && user.IsActive
                && !string.IsNullOrEmpty(user.PasswordHash)
                && PasswordHasher.VerifyPassword(password, user.PasswordHash);
            bool isFirstTimeSetup = user != null && user.IsActive && !user.IsAdmin && string.IsNullOrEmpty(user.PasswordHash);
            if (user == null || (!credentialsOk && !isFirstTimeSetup))
            {
                LogAuditEvent("login_failed", uname, isSwitchUser, defaultUsername);
                return AuthLoginResult.Fail("Invalid username or password.");
            }
            if (isFirstTimeSetup)
            {
                // No password yet: defer last_login/device binding/daily-auth until the user finishes setup.
                LogAuditEvent("first_login_password_setup", user.Username, isSwitchUser, defaultUsername);
                var setupSession = BuildSession(user, isSwitchUser, defaultUsername);
                return new AuthLoginResult { Success = true, Session = setupSession, MustChangePassword = true };
            }
            if (IsPasswordExpired(user.PasswordExpiresAt, DateTime.UtcNow))
            {
                LogAuditEvent("login_failed_expired_temp_password", uname, isSwitchUser, defaultUsername);
                return AuthLoginResult.Fail("Temporary password has expired. Please ask an admin to reset it.");
            }
            string machineGuid = MachineIdentity.GetMachineGuid();
            if (rememberOnThisPc && !user.IsAdmin && machineGuid.Length > 0)
            {
                var existing = GetDeviceBinding(machineGuid);
                if (existing == null || existing.DefaultUserId == user.UserId)
                    UpsertDeviceBinding(machineGuid, MachineIdentity.GetMachineName(), user.UserId, user.Username);
            }

            using (var conn = OpenEnsured())
                conn.Execute("UPDATE app.users SET last_login_at = CURRENT_TIMESTAMP WHERE user_id = @UserId", new { user.UserId });

            string evt = user.IsAdmin ? (BuildMode == "Debug" ? "debug_admin_unlock" : "admin_login") : isSwitchUser ? "switch_user" : "password_login";
            LogAuditEvent(evt, user.Username, isSwitchUser, defaultUsername);

            var session = BuildSession(user, isSwitchUser, defaultUsername);
            AuthSessionStore.RecordDailyPasswordAuth(machineGuid, user.UserId);
            return new AuthLoginResult { Success = true, Session = session, MustChangePassword = user.MustChangePassword };
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
        {
            return AuthLoginResult.Fail(ServerEnvironment.SimulateOffline
                ? "Simulated offline mode active."
                : NetworkDiagnostics.FormatLocalized().Body);
        }
    }

    /// <summary>True when the user has no password set or is flagged to change it.</summary>
    public static bool NeedsPasswordChange(int userId)
    {
        var u = GetUserById(userId);
        return u != null && (string.IsNullOrEmpty(u.PasswordHash) || u.MustChangePassword);
    }

    /// <summary>Auto-login via the device binding for this PC. Never auto-logs-in admins. Returns null if unbound/unavailable.</summary>
    public static AuthSessionSnapshot? TryAutoLoginForCurrentMachine()
    {
        try
        {
            EnsureSchema();
            RegisterCurrentDeviceSafe();
            string machineGuid = MachineIdentity.GetMachineGuid();
            if (machineGuid.Length == 0) return null;
            var binding = GetDeviceBinding(machineGuid);
            if (binding == null) return null;
            var user = GetUserById(binding.DefaultUserId);
            if (user == null || !user.IsActive || user.IsAdmin) return null;
            if (!AuthSessionStore.HasValidDailyPasswordAuth(machineGuid, user.UserId)) return null;

            var session = BuildSession(user, false, null);
            TouchDeviceBinding(machineGuid, MachineIdentity.GetMachineName());
            LogAuditEvent("auto_login", user.Username, false, null);
            return session;
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
        {
            return null;
        }
    }

    /// <summary>
    /// Restricted tray-only session without password: device-bound user, or (unbound PC) the last user only if an active admin.
    /// Never records daily auth. Returns null when no eligible user / server unavailable.
    /// </summary>
    public static AuthSessionSnapshot? TryResolveSoftLoginForCurrentMachine()
    {
        try
        {
            EnsureSchema();
            RegisterCurrentDeviceSafe();
            string machineGuid = MachineIdentity.GetMachineGuid();
            UserAccount? user = null;
            DeviceBinding? binding = null;
            if (machineGuid.Length > 0)
            {
                binding = GetDeviceBinding(machineGuid);
                if (binding != null) user = GetUserById(binding.DefaultUserId);
            }
            if (binding == null)
            {
                string? lastUsername = AuthSessionStore.LoadLastUsername();
                if (!string.IsNullOrWhiteSpace(lastUsername))
                {
                    var candidate = GetUserByUsername(lastUsername);
                    if (candidate is { IsAdmin: true }) user = candidate;
                }
            }
            if (user is not { IsActive: true } || NeedsPasswordChange(user.UserId)) return null;

            var session = BuildSession(user, false, null);
            session.IsSoftLogin = true;
            if (binding != null) TouchDeviceBinding(machineGuid, MachineIdentity.GetMachineName());
            LogAuditEvent("soft_auto_login", user.Username, false, null);
            return session;
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
        {
            return null;
        }
    }

    public static void LogAuditEvent(string eventType, string username, bool actingAsOverride, string? defaultUsername)
    {
        try
        {
            using var conn = OpenEnsured();
            conn.Execute(@"
                INSERT INTO app.auth_audit_log (event_type, username, acting_as_override, default_username, machine_guid, machine_name, windows_user, build_mode)
                VALUES (@eventType, @username, @actingAsOverride, @defaultUsername, @guid, @machine, @winUser, @build)",
                new
                {
                    eventType, username = username ?? string.Empty, actingAsOverride, defaultUsername,
                    guid = MachineIdentity.GetMachineGuid(), machine = MachineIdentity.GetMachineName(),
                    winUser = Environment.UserName ?? string.Empty, build = BuildMode
                });
        }
        catch { /* audit must never break login */ }
    }
}
