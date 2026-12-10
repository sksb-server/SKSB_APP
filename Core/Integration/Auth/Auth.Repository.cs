namespace SKSB_App.Core.Integration.Auth;

using System.Reflection;
using System.Text;
using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Database;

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
            conn.Execute(sql);
            try { conn.Execute("ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS email VARCHAR(200) NOT NULL DEFAULT '';"); } catch (PostgresException) { }
            if (conn.ExecuteScalar<int?>("SELECT 1 FROM app.users WHERE username = 'he'") == null)
            {
                conn.Execute(@"
                    INSERT INTO app.users (username, display_name, password_hash, is_admin, is_active)
                    VALUES ('he', 'He', @h, TRUE, TRUE)
                    ON CONFLICT (username) DO NOTHING",
                    new { h = PasswordHasher.HashPassword("sksb7811") });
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
        COALESCE(NULLIF(TRIM(s.short_name), ''), u.display_name) AS display_name,
        COALESCE(NULLIF(TRIM(s.email), ''), u.email) AS email,
        u.email_notify_mode, u.fallback_managers, u.password_hash, u.is_admin, u.is_active, u.erp_username,
        u.must_change_password, u.created_at, u.updated_at, u.last_login_at";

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
                    "SELECT COALESCE(short_name, '') AS short_name, COALESCE(email, '') AS email FROM staff_master WHERE staff_id = @StaffId",
                    new { StaffId = u.StaffId.Value }).ToList();
                if (sp.Count > 0)
                {
                    if (!string.IsNullOrWhiteSpace(sp[0].Item1)) displayName = sp[0].Item1;
                    if (!string.IsNullOrWhiteSpace(sp[0].Item2)) email = sp[0].Item2;
                }
            }
            catch (PostgresException) { }
        }
        if (u.UserId <= 0)
        {
            return conn.ExecuteScalar<int>(@"
                INSERT INTO app.users (staff_id, username, display_name, email, email_notify_mode, fallback_managers,
                                       is_admin, is_active, erp_username, must_change_password)
                VALUES (@StaffId, @username, @DisplayName, @Email, @EmailNotifyMode, @FallbackManagers,
                        @IsAdmin, @IsActive, @ErpUsername, @MustChangePassword)
                RETURNING user_id",
                new { u.StaffId, username, DisplayName = displayName, Email = email, u.EmailNotifyMode, u.FallbackManagers, u.IsAdmin, u.IsActive, u.ErpUsername, u.MustChangePassword });
        }
        conn.Execute(@"
            UPDATE app.users SET staff_id = @StaffId, username = @username, display_name = @DisplayName, email = @Email,
                email_notify_mode = @EmailNotifyMode, fallback_managers = @FallbackManagers, is_admin = @IsAdmin,
                is_active = @IsActive, erp_username = @ErpUsername, must_change_password = @MustChangePassword,
                updated_at = CURRENT_TIMESTAMP
            WHERE user_id = @UserId",
            new { u.UserId, u.StaffId, username, DisplayName = displayName, Email = email, u.EmailNotifyMode, u.FallbackManagers, u.IsAdmin, u.IsActive, u.ErpUsername, u.MustChangePassword });
        return u.UserId;
    }

    public static void SetPassword(int userId, string newPassword, bool mustChangePassword)
    {
        using var conn = OpenEnsured();
        conn.Execute(@"UPDATE app.users SET password_hash = @h, must_change_password = @m, updated_at = CURRENT_TIMESTAMP
                       WHERE user_id = @userId",
            new { h = PasswordHasher.HashPassword(newPassword), m = mustChangePassword, userId });
    }

    public static bool ClearPassword(int userId)
    {
        using var conn = OpenEnsured();
        string? uname = conn.ExecuteScalar<string?>(@"UPDATE app.users SET password_hash = NULL, must_change_password = TRUE, updated_at = CURRENT_TIMESTAMP
                       WHERE user_id = @userId AND NOT is_admin RETURNING username", new { userId });
        if (uname == null) return false;
        LogAuditEvent("password_cleared", uname, false, null);
        return true;
    }

    /// <summary>Creates/updates non-sensitive fields for a staff member; never touches password, admin flag or permissions.</summary>
    public static void SyncStaffProfileFromStaffManager(long staffId, string staffName, string? username, string? email, string? fallbackManagers)
    {
        if (staffId <= 0) return;
        using var conn = OpenEnsured();
        string? uname = string.IsNullOrWhiteSpace(username) ? null : username.Trim();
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
            foreach (var r in conn.Query("SELECT staff_id, COALESCE(short_name, '') AS short_name, COALESCE(email, '') AS email FROM staff_master"))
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

    public sealed record AutoFallbackGrant(string ManagerKey, string FallbackUsername, string DisplayName, int PrimaryHoldersOnLeaveCount);

    /// <summary>Auto-fallback grants active today (every primary Edit holder of a manager is on leave).</summary>
    public static List<AutoFallbackGrant> GetActiveAutoFallbackPreview()
    {
        var result = new List<AutoFallbackGrant>();
        using var conn = OpenEnsured();
        HashSet<long> onLeave;
        try
        {
            onLeave = conn.Query<long>("SELECT DISTINCT staff_id FROM staff_leaves WHERE leave_date = CURRENT_DATE AND leave_day > 0").ToHashSet();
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
                  AND p.manager_key = @m AND p.access_level = 'edit'", new { m }).ToList();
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
    // 3. PERMISSIONS
    // =========================================================================
    private static string LevelToDb(ManagerAccessLevel l) => l switch
    {
        ManagerAccessLevel.Edit => "edit",
        ManagerAccessLevel.ReadOnly => "read_only",
        _ => "none"
    };

    private static ManagerAccessLevel LevelFromDb(string? s) => (s ?? string.Empty).Trim().ToLowerInvariant() switch
    {
        "edit" => ManagerAccessLevel.Edit,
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

    public static void SetUserPermissions(int userId, Dictionary<string, ManagerAccessLevel> perms, string updatedBy)
    {
        using var conn = OpenEnsured();
        using var tx = conn.BeginTransaction();
        foreach (var kv in perms)
        {
            conn.Execute(@"
                INSERT INTO app.user_permissions (user_id, manager_key, access_level, updated_by)
                VALUES (@userId, @key, @level, @by)
                ON CONFLICT (user_id, manager_key) DO UPDATE SET access_level = EXCLUDED.access_level,
                    updated_by = EXCLUDED.updated_by, updated_at = CURRENT_TIMESTAMP",
                new { userId, key = kv.Key.Trim().ToLowerInvariant(), level = LevelToDb(kv.Value), by = updatedBy ?? string.Empty }, tx);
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
            using var conn = OpenConnection();
            conn.Execute(@"
                INSERT INTO app.known_devices (machine_guid, machine_name, windows_user, last_seen_at)
                VALUES (@guid, @name, @winUser, CURRENT_TIMESTAMP)
                ON CONFLICT (machine_guid) DO UPDATE SET machine_name = EXCLUDED.machine_name,
                    windows_user = EXCLUDED.windows_user, last_seen_at = CURRENT_TIMESTAMP",
                new { guid, name = MachineIdentity.GetMachineName(), winUser = Environment.UserName ?? string.Empty });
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
            SELECT delegation_id, from_user_id, to_user_id, manager_key, granted_level, starts_on, ends_on,
                   reason, revoked_at, created_by, created_at
            FROM app.access_delegations ORDER BY created_at DESC").ToList();
    }

    public static long CreateDelegation(int fromUserId, int toUserId, string? managerKey, ManagerAccessLevel level,
        DateTime startsOn, DateTime endsOn, string reason, string createdBy)
    {
        using var conn = OpenEnsured();
        return conn.ExecuteScalar<long>(@"
            INSERT INTO app.access_delegations (from_user_id, to_user_id, manager_key, granted_level, starts_on, ends_on, reason, created_by)
            VALUES (@fromUserId, @toUserId, @managerKey, @level, @s, @e, @reason, @createdBy)
            RETURNING delegation_id",
            new
            {
                fromUserId, toUserId,
                managerKey = string.IsNullOrWhiteSpace(managerKey) ? null : managerKey.Trim().ToLowerInvariant(),
                level = level == ManagerAccessLevel.ReadOnly ? "read_only" : "edit",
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
            "SELECT manager_key FROM app.user_permissions WHERE user_id = @userId AND access_level = 'edit'", new { userId });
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
            SELECT delegation_id, from_user_id, to_user_id, manager_key, granted_level, starts_on, ends_on,
                   reason, revoked_at, created_by, created_at
            FROM app.access_delegations WHERE from_user_id = @fromUserId ORDER BY created_at DESC",
            new { fromUserId }).ToList();
    }

    public static bool CreateSelfDelegation(int fromUserId, int toUserId, string managerKey, ManagerAccessLevel grantedLevel,
        DateOnly startsOn, DateOnly endsOn, string reason, out string? errorMessage)
    {
        errorMessage = null;
        string key = (managerKey ?? string.Empty).Trim().ToLowerInvariant();
        if (fromUserId == toUserId) { errorMessage = "You cannot delegate access to yourself."; return false; }
        if (grantedLevel is not (ManagerAccessLevel.ReadOnly or ManagerAccessLevel.Edit)) { errorMessage = "Invalid access level."; return false; }
        if (endsOn < startsOn) { errorMessage = "End date must not be before start date."; return false; }
        if (endsOn.DayNumber - startsOn.DayNumber > MaxSelfDelegationDays)
        { errorMessage = $"Self-delegation is limited to {MaxSelfDelegationDays} days."; return false; }
        if (!ManagerKeys.All.Contains(key)) { errorMessage = "Unknown manager."; return false; }

        using var conn = OpenEnsured();
        var fromUser = conn.QueryFirstOrDefault<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} WHERE u.user_id = @fromUserId", new { fromUserId });
        if (fromUser == null || !fromUser.IsActive) { errorMessage = "Your account is not active."; return false; }
        bool primaryEdit = conn.ExecuteScalar<bool>(
            "SELECT EXISTS (SELECT 1 FROM app.user_permissions WHERE user_id = @fromUserId AND manager_key = @key AND access_level = 'edit')",
            new { fromUserId, key });
        if (!primaryEdit) { errorMessage = "You do not hold primary Edit access to this manager."; return false; }
        var toUser = conn.QueryFirstOrDefault<UserAccount>($"SELECT {UserCols} FROM {UsersFrom} WHERE u.user_id = @toUserId", new { toUserId });
        if (toUser == null || !toUser.IsActive || toUser.IsAdmin) { errorMessage = "Covering user must be an active non-admin user."; return false; }

        conn.Execute(@"
            INSERT INTO app.access_delegations (from_user_id, to_user_id, manager_key, granted_level, starts_on, ends_on, reason, created_by)
            VALUES (@fromUserId, @toUserId, @key, @level, @s, @e, @reason, @createdBy)",
            new
            {
                fromUserId, toUserId, key,
                level = grantedLevel == ManagerAccessLevel.ReadOnly ? "read_only" : "edit",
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
    public static Dictionary<string, ManagerAccessLevel> ResolveEffectivePermissions(UserAccount user, out Dictionary<string, string> coverageGrants)
    {
        coverageGrants = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var result = new Dictionary<string, ManagerAccessLevel>(StringComparer.OrdinalIgnoreCase);
        foreach (string k in ManagerKeys.All) result[k] = ManagerAccessLevel.None;

        if (user.IsAdmin)
        {
            foreach (string k in ManagerKeys.All) result[k] = ManagerAccessLevel.Edit;
            return result;
        }

        using var conn = OpenEnsured();
        foreach (var kv in ReadPermissions(conn, user.UserId))
            if (result.ContainsKey(kv.Key)) result[kv.Key] = kv.Value;

        // Manual delegations
        var delegations = conn.Query<AccessDelegation>(@"
            SELECT delegation_id, from_user_id, to_user_id, manager_key, granted_level
            FROM app.access_delegations
            WHERE to_user_id = @uid AND revoked_at IS NULL AND CURRENT_DATE BETWEEN starts_on AND ends_on",
            new { uid = user.UserId }).ToList();
        foreach (var d in delegations)
        {
            var granted = d.GrantedLevel.Equals("edit", StringComparison.OrdinalIgnoreCase) ? ManagerAccessLevel.Edit : ManagerAccessLevel.ReadOnly;
            var fromPerms = ReadPermissions(conn, d.FromUserId);
            IEnumerable<string> keys = string.IsNullOrWhiteSpace(d.ManagerKey)
                ? ManagerKeys.All.Where(k => fromPerms.TryGetValue(k, out var l) && l >= ManagerAccessLevel.ReadOnly)
                : [d.ManagerKey.Trim().ToLowerInvariant()];
            foreach (string k in keys)
            {
                if (!result.ContainsKey(k)) continue;
                var cap = fromPerms.TryGetValue(k, out var fl) ? fl : ManagerAccessLevel.None;
                var eff = (ManagerAccessLevel)Math.Min((int)granted, (int)cap);
                if (eff > result[k])
                {
                    result[k] = eff;
                    coverageGrants[k] = "Delegation";
                }
            }
        }

        // Automatic fallback coverage
        try
        {
            var onLeave = conn.Query<long>("SELECT DISTINCT staff_id FROM staff_leaves WHERE leave_date = CURRENT_DATE AND leave_day > 0")
                .ToHashSet();
            var fallback = ManagerKeys.ParseFallbackCsv(user.FallbackManagers);
            bool userOnLeave = user.StaffId.HasValue && onLeave.Contains(user.StaffId.Value);
            if (fallback.Count > 0 && !userOnLeave)
            {
                foreach (string m in ManagerKeys.All)
                {
                    if (!fallback.Contains(m) || result[m] == ManagerAccessLevel.Edit) continue;
                    var holders = conn.Query<long>(@"
                        SELECT u.staff_id FROM app.users u
                        JOIN app.user_permissions p ON p.user_id = u.user_id
                        WHERE u.is_active AND NOT u.is_admin AND u.staff_id IS NOT NULL
                          AND p.manager_key = @m AND p.access_level = 'edit'", new { m }).ToList();
                    if (holders.Count > 0 && holders.All(onLeave.Contains))
                    {
                        result[m] = ManagerAccessLevel.Edit;
                        coverageGrants[m] = CoverageText;
                    }
                }
            }
        }
        catch (PostgresException) { /* staff_leaves may not exist yet */ }

        return result;
    }

    private static AuthSessionSnapshot BuildSession(UserAccount user, bool isSwitched, string? defaultUsername)
    {
        var perms = ResolveEffectivePermissions(user, out var coverage);
        return new AuthSessionSnapshot
        {
            UserId = user.UserId,
            StaffId = user.StaffId,
            Username = user.Username,
            DisplayName = string.IsNullOrWhiteSpace(user.DisplayName) ? user.Username : user.DisplayName,
            Email = user.Email,
            IsAdmin = user.IsAdmin,
            IsSwitchedUser = isSwitched,
            DefaultUsername = defaultUsername,
            MachineGuid = MachineIdentity.GetMachineGuid(),
            Permissions = perms,
            CoverageGrants = coverage,
            IssuedAtUtc = DateTime.UtcNow
        };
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
            bool hasNoPassword = user != null && string.IsNullOrEmpty(user.PasswordHash);
            bool credentialsOk = user != null && user.IsActive
                && (hasNoPassword
                    ? !user.IsAdmin
                    : PasswordHasher.VerifyPassword(password, user.PasswordHash));
            if (user == null || !credentialsOk)
            {
                LogAuditEvent("login_failed", uname, isSwitchUser, defaultUsername);
                return AuthLoginResult.Fail("Invalid username or password.");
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
            return new AuthLoginResult { Success = true, Session = session, MustChangePassword = hasNoPassword || user.MustChangePassword };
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
