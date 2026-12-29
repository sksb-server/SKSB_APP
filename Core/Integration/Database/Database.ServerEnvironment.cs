namespace SKSB_App.Core.Integration.Database;

using Npgsql;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Comments;
using System.Net.Sockets;

public static class ServerEnvironment
{
#if DEBUG
    private static bool _simulateOffline = false;
#else
    private static readonly bool _simulateOffline = false;
#endif

    private static bool _isServerOffline;
    private static string _lastOfflineReason = string.Empty;

    /// <summary>Raised whenever <see cref="IsOffline"/> flips between Online and Offline Mode.</summary>
    public static event Action? StatusChanged;

    public static bool SimulateOffline
    {
        get => _simulateOffline;
        set
        {
#if DEBUG
            bool before = IsOffline;
            _simulateOffline = value;
            if (before != IsOffline) RaiseStatusChanged();
#else
            throw new InvalidOperationException("Offline simulation is disabled in Release builds.");
#endif

        }
    }

    public static bool IsOffline => _simulateOffline || _isServerOffline;
    public static bool IsOnline => !IsOffline;
    public static string LastOfflineReason => _simulateOffline ? "Simulated offline mode active." : _lastOfflineReason;

    /// <summary>True when the server is reachable but this client version is too old to go online.</summary>
    public static bool IsUpdateRequired { get; private set; }
    public static string RequiredVersion { get; private set; } = string.Empty;

    public static void EnterUpdateRequiredMode(string requiredVersion, string reason)
    {
        bool before = IsOffline;
        bool changed = !IsUpdateRequired || RequiredVersion != requiredVersion;
        IsUpdateRequired = true;
        RequiredVersion = requiredVersion;
        _isServerOffline = true;
        _lastOfflineReason = reason;
        if (!before || changed)
        {
            AppLogger.Warn($"[ServerEnvironment] Entering UPDATE REQUIRED mode (v{requiredVersion}): {reason}");
            RaiseStatusChanged();
        }
    }

    public static void EnterOfflineMode(string? reason = null)
    {
        bool before = IsOffline;
        bool hadUpdate = IsUpdateRequired;
        IsUpdateRequired = false;
        RequiredVersion = string.Empty;
        _isServerOffline = true;
        _lastOfflineReason = reason ?? string.Empty;
        if (!before || hadUpdate)
        {
            AppLogger.Warn($"[ServerEnvironment] Entering OFFLINE MODE: {reason}");
            RaiseStatusChanged();
        }
    }

    public static void SetOnline()
    {
        bool before = IsOffline;
        IsUpdateRequired = false;
        RequiredVersion = string.Empty;
        _isServerOffline = false;
        _lastOfflineReason = string.Empty;
        if (before && !IsOffline)
        {
            AppLogger.Info("[ServerEnvironment] Back ONLINE.");
            RaiseStatusChanged();
        }
    }

    private static void RaiseStatusChanged()
    {
        try { StatusChanged?.Invoke(); }
        catch (Exception ex) { AppLogger.Error("[ServerEnvironment] StatusChanged handler failed", ex); }
    }

    /// <summary>Opens a short-lived connection and runs SELECT 1; updates Online/Offline Mode from the outcome.</summary>
    public static bool PingServer(out string errorMessage)
    {
        errorMessage = string.Empty;
        if (SimulateOffline)
        {
            errorMessage = "Simulated offline mode active.";
            EnterOfflineMode(errorMessage);
            return false;
        }

        try
        {
            var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.DefaultConnectionString)
            {
                Timeout = 3,
                CommandTimeout = 3,
                Pooling = false
            };
            using var conn = new NpgsqlConnection(csb.ConnectionString);
            conn.Open();
            using var cmd = new NpgsqlCommand("SELECT 1;", conn);
            cmd.ExecuteScalar();
            var verCheck = ClientVersionGuard.CheckForOnlineTransition(conn);
            if (verCheck.Status == VersionGateStatus.UpdateRequired)
            {
                errorMessage = verCheck.Reason;
                EnterUpdateRequiredMode(verCheck.LatestVersion ?? verCheck.MinCompatibleVersion ?? "latest", verCheck.Reason);
                return false;
            }
            SetOnline();
#if DEBUG
            try { EnsureDebugSchemaBootstrapped(); }
            catch (Exception ex) { AppLogger.Warn($"[Debug Server] Schema bootstrap warning: {ex.Message}"); }
#endif
            return true;
        }
        catch (Exception ex)
        {
            errorMessage = ex.Message;
            EnterOfflineMode(ex.Message);
            return false;
        }
    }

    /// <summary>True for network-level failures. A PostgresException means the server answered (it is online).</summary>
    public static bool IsConnectionException(Exception? ex)
    {
        for (var e = ex; e != null; e = e.InnerException)
        {
            if (e is PostgresException) return false;
            if (e is TimeoutException || e is SocketException || e is IOException || e is NpgsqlException) return true;
        }
        return false;
    }

    public static void ToggleSimulatedOffline(ExcelDna.Integration.CustomUI.IRibbonUI? ribbonUi, string controlId, bool pressed)
    {
#if DEBUG
        SimulateOffline = pressed;
        if (!pressed) PingServer(out _);
        ribbonUi?.Invalidate();
        AppLogger.Warn(pressed
            ? "[Debug Server Mode] Server is now SIMULATED OFFLINE: all PostgreSQL operations fail immediately to test offline local stashing."
            : "[Debug Server Mode] Simulation disabled: server re-pinged.");
#endif
    }

#if DEBUG
    // =========================================================================
    // DEBUG SCHEMA SANDBOX (debug.* mirrors public.*)
    // =========================================================================
    private static bool _debugSchemaBootstrapped;
    private static readonly object _mirrorLock = new();
    private const long DebugSchemaAdvisoryLockKey = 0x534B53425F444247L; // "SKSB_DBG"

    public static void EnsureDebugSchemaBootstrapped()
    {
        if (_debugSchemaBootstrapped || IsOffline) return;
        lock (_mirrorLock)
        {
            if (_debugSchemaBootstrapped) return;
            var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.ReleaseConnectionString) { Timeout = 5, CommandTimeout = 30 };
            using var conn = new NpgsqlConnection(csb.ConnectionString);
            conn.Open();
            using (var check = new NpgsqlCommand("SELECT COUNT(*) FROM information_schema.tables WHERE table_schema = 'debug' AND table_name IN ('staff_master', 'vehicle_master', 'project_master');", conn))
            {
                long count = Convert.ToInt64(check.ExecuteScalar());
                if (count < 3)
                {
                    MirrorReleaseToDebugCore(conn, out int tableCount, out int rowCount);
                    AppLogger.Info($"[Debug Server] Bootstrapped 'debug' schema from 'public' ({tableCount} tables, {rowCount} rows mirrored).");
                    _debugSchemaBootstrapped = true;
                    ServerDispatcher.ResetAllSchemaCaches();
                    ServerDispatcher.EnsureAllSchemas();
                }
            }
            _debugSchemaBootstrapped = true;
        }
    }

    public static bool MirrorReleaseToDebug(out int tableCount, out int totalRows, out string errorMessage)
    {
        tableCount = 0;
        totalRows = 0;
        errorMessage = string.Empty;
        if (IsOffline)
        {
            errorMessage = LastOfflineReason;
            return false;
        }
        lock (_mirrorLock)
        {
            try
            {
                var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.ReleaseConnectionString) { Timeout = 5, CommandTimeout = 60 };
                using var conn = new NpgsqlConnection(csb.ConnectionString);
                conn.Open();
                MirrorReleaseToDebugCore(conn, out tableCount, out totalRows);
                _debugSchemaBootstrapped = true;
                ServerDispatcher.ResetAllSchemaCaches();
                ServerDispatcher.EnsureAllSchemas();
                return true;
            }
            catch (Exception ex)
            {
                AppLogger.Error("[Debug Server] Mirror failed", ex);
                errorMessage = ex.Message;
                return false;
            }
        }
    }

    private static void MirrorReleaseToDebugCore(NpgsqlConnection conn, out int tableCount, out int totalRows)
    {
        totalRows = 0;
        using var trans = conn.BeginTransaction();

        void Exec(string sql, out int affected)
        {
            using var cmd = new NpgsqlCommand(sql, conn, trans);
            affected = cmd.ExecuteNonQuery();
        }

        // Serialize concurrent drop/recreate across clients (released automatically at commit/rollback).
        using (var lockCmd = new NpgsqlCommand("SELECT pg_advisory_xact_lock(@k);", conn, trans))
        {
            lockCmd.Parameters.AddWithValue("k", DebugSchemaAdvisoryLockKey);
            lockCmd.ExecuteNonQuery();
        }

        static string Q(string ident) => ident.Replace("\"", "\"\"");

        Exec("DROP SCHEMA IF EXISTS debug CASCADE; CREATE SCHEMA debug;", out _);

        var tables = new System.Collections.Generic.List<string>();
        using (var cmd = new NpgsqlCommand("SELECT table_name FROM information_schema.tables WHERE table_schema = 'public' AND table_type = 'BASE TABLE' AND table_name NOT IN ('bug_reports', 'bug_report_attachments', 'project_files') ORDER BY table_name;", conn, trans))
        using (var r = cmd.ExecuteReader())
            while (r.Read()) tables.Add(r.GetString(0));

        var seqs = new System.Collections.Generic.List<(string Seq, string Table, string Col)>();
        const string seqSql = @"SELECT c.relname AS seq_name, t.relname AS table_name, a.attname AS col_name
FROM pg_class c
JOIN pg_namespace n ON n.oid = c.relnamespace AND n.nspname = 'public'
JOIN pg_depend d ON d.objid = c.oid
JOIN pg_class t ON d.refobjid = t.oid
JOIN pg_attribute a ON a.attrelid = t.oid AND a.attnum = d.refobjsubid
WHERE c.relkind = 'S'
  AND t.relname NOT IN ('bug_reports', 'bug_report_attachments', 'project_files');";
        using (var cmd = new NpgsqlCommand(seqSql, conn, trans))
        using (var r = cmd.ExecuteReader())
            while (r.Read()) seqs.Add((r.GetString(0), r.GetString(1), r.GetString(2)));

        foreach (var (seqName, _, _) in seqs)
            Exec($"CREATE SEQUENCE debug.\"{Q(seqName)}\";", out _);

        foreach (var tbl in tables)
        {
            string qt = Q(tbl);
            Exec($"CREATE TABLE debug.\"{qt}\" (LIKE public.\"{qt}\" INCLUDING DEFAULTS INCLUDING CONSTRAINTS INCLUDING INDEXES);", out _);
            Exec($"INSERT INTO debug.\"{qt}\" SELECT * FROM public.\"{qt}\";", out int n);
            totalRows += n;
        }

        foreach (var (seqName, tblName, colName) in seqs)
        {
            string qs = Q(seqName), qt = Q(tblName), qc = Q(colName);
            string seqLiteral = $"debug.\"{qs}\"".Replace("'", "''"); // regclass string literal
            Exec($"ALTER TABLE debug.\"{qt}\" ALTER COLUMN \"{qc}\" SET DEFAULT nextval('{seqLiteral}'::regclass);", out _);
            Exec($"ALTER SEQUENCE debug.\"{qs}\" OWNED BY debug.\"{qt}\".\"{qc}\";", out _);
            using var cmd = new NpgsqlCommand($"SELECT setval('{seqLiteral}', COALESCE((SELECT MAX(\"{qc}\") FROM debug.\"{qt}\"), 0) + 1, false);", conn, trans);
            cmd.ExecuteScalar();
        }

        // project_files is mirrored excluding 06_Site_Photos (matches the Debug server folder mirror).
        bool hasProjectFiles;
        using (var cmd = new NpgsqlCommand("SELECT to_regclass('public.project_files') IS NOT NULL;", conn, trans))
            hasProjectFiles = (bool)cmd.ExecuteScalar()!;
        if (hasProjectFiles)
        {
            Exec("CREATE SEQUENCE IF NOT EXISTS debug.project_files_file_id_seq;", out _);
            Exec("CREATE TABLE IF NOT EXISTS debug.project_files (LIKE public.project_files INCLUDING DEFAULTS INCLUDING CONSTRAINTS INCLUDING INDEXES);", out _);
            Exec("ALTER TABLE debug.project_files ALTER COLUMN file_id SET DEFAULT nextval('debug.project_files_file_id_seq'::regclass);", out _);
            Exec("ALTER SEQUENCE debug.project_files_file_id_seq OWNED BY debug.project_files.file_id;", out _);
            Exec("ALTER TABLE debug.project_files DROP CONSTRAINT IF EXISTS project_files_project_id_fkey;", out _);
            Exec("ALTER TABLE debug.project_files ADD CONSTRAINT project_files_project_id_fkey FOREIGN KEY (project_id) REFERENCES debug.project_master(project_id) ON UPDATE CASCADE;", out _);
            Exec(@"INSERT INTO debug.project_files
SELECT * FROM public.project_files
WHERE COALESCE(category, '') <> 'Site_Photo'
  AND COALESCE(relative_path, '') NOT LIKE '%/06_Site_Photos/%';", out int pfRows);
            totalRows += pfRows;
            using var seqCmd = new NpgsqlCommand("SELECT setval('debug.project_files_file_id_seq', COALESCE((SELECT MAX(file_id) FROM debug.project_files), 0) + 1, false);", conn, trans);
            seqCmd.ExecuteScalar();
        }

        // Comments are never mirrored; recreate empty debug.manager_comments / debug.manager_comment_reads.
        bool hasUsers;
        using (var cmd = new NpgsqlCommand("SELECT to_regclass('app.users') IS NOT NULL;", conn, trans))
            hasUsers = (bool)cmd.ExecuteScalar()!;
        if (hasUsers)
            Exec(CommentsRepository.LoadSchemaSql(), out _);

        // Bug reports are never mirrored (production data); recreate them empty so the bot/gatekeeper keep working.
        Exec(@"DO $$
BEGIN
    IF to_regclass('public.bug_reports') IS NOT NULL THEN
        CREATE TABLE debug.bug_reports (LIKE public.bug_reports INCLUDING DEFAULTS INCLUDING CONSTRAINTS INCLUDING INDEXES);
        IF to_regclass('public.bug_reports_bug_id_seq') IS NOT NULL THEN
            CREATE SEQUENCE debug.bug_reports_bug_id_seq;
            ALTER TABLE debug.bug_reports ALTER COLUMN bug_id SET DEFAULT nextval('debug.bug_reports_bug_id_seq'::regclass);
            ALTER SEQUENCE debug.bug_reports_bug_id_seq OWNED BY debug.bug_reports.bug_id;
        END IF;
    END IF;
    IF to_regclass('public.bug_report_attachments') IS NOT NULL THEN
        CREATE TABLE debug.bug_report_attachments (LIKE public.bug_report_attachments INCLUDING DEFAULTS INCLUDING CONSTRAINTS INCLUDING INDEXES);
        IF to_regclass('public.bug_report_attachments_attachment_id_seq') IS NOT NULL THEN
            CREATE SEQUENCE debug.bug_report_attachments_attachment_id_seq;
            ALTER TABLE debug.bug_report_attachments ALTER COLUMN attachment_id SET DEFAULT nextval('debug.bug_report_attachments_attachment_id_seq'::regclass);
            ALTER SEQUENCE debug.bug_report_attachments_attachment_id_seq OWNED BY debug.bug_report_attachments.attachment_id;
        END IF;
        IF to_regclass('debug.bug_reports') IS NOT NULL THEN
            ALTER TABLE debug.bug_report_attachments ADD CONSTRAINT bug_report_attachments_bug_id_fkey FOREIGN KEY (bug_id) REFERENCES debug.bug_reports(bug_id) ON DELETE CASCADE;
        END IF;
    END IF;
END $$;", out _);

        // DROP SCHEMA CASCADE wipes grants; re-mirror public grants onto debug for the bot/AI roles.
        Exec(@"DO $$
DECLARE
    r record;
    g record;
BEGIN
    FOR r IN SELECT rolname FROM pg_roles WHERE rolname IN ('sksb_bot_writer', 'sksb_ai_reader') LOOP
        EXECUTE format('GRANT USAGE ON SCHEMA debug TO %I', r.rolname);
        FOR g IN
            SELECT DISTINCT tg.table_name, tg.privilege_type
            FROM information_schema.role_table_grants tg
            WHERE tg.table_schema = 'public' AND tg.grantee = r.rolname
              AND tg.privilege_type IN ('SELECT','INSERT','UPDATE','DELETE','TRUNCATE','REFERENCES','TRIGGER')
              AND to_regclass(format('debug.%I', tg.table_name)) IS NOT NULL
        LOOP
            EXECUTE format('GRANT %s ON TABLE debug.%I TO %I', g.privilege_type, g.table_name, r.rolname);
        END LOOP;
        FOR g IN
            SELECT DISTINCT ug.object_name, ug.privilege_type
            FROM information_schema.role_usage_grants ug
            WHERE ug.object_schema = 'public' AND ug.object_type = 'SEQUENCE' AND ug.grantee = r.rolname
              AND ug.privilege_type IN ('USAGE','SELECT','UPDATE')
              AND to_regclass(format('debug.%I', ug.object_name)) IS NOT NULL
        LOOP
            EXECUTE format('GRANT %s ON SEQUENCE debug.%I TO %I', g.privilege_type, g.object_name, r.rolname);
        END LOOP;
    END LOOP;
END $$;", out _);

        trans.Commit();
        tableCount = tables.Count + (hasProjectFiles ? 1 : 0);
    }
#endif

    public static void GuardConnection()
    {
        if (IsOffline)
        {
            throw new TimeoutException(_simulateOffline
                ? "[Simulated Offline Mode Active] Connection to PostgreSQL server blocked by user switch."
                : $"[Offline Mode] PostgreSQL server unreachable. {_lastOfflineReason}".TrimEnd());
        }
    }
}
