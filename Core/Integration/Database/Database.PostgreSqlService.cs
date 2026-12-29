namespace SKSB_App.Core.Integration.Database;

using Dapper;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using System.Data;
using System.Text;

public class PostgreSqlService
{
    public const string ActiveHost = "192.168.30.20";
    private const int DefaultPort = 5432;

    private static string BuildConnectionString(string suffix) =>
        $"Host={ActiveHost};Port={DefaultPort};Database=sksb_db;Username=sksb_server;Password=sksb7811;Timeout=5;SslMode=Require;{suffix}";

    public static string ReleaseConnectionString => BuildConnectionString("");
    public static string DebugConnectionString => BuildConnectionString("SearchPath=debug;");
#if DEBUG
    public static string DefaultConnectionString => DebugConnectionString;
#else
    public static string DefaultConnectionString => ReleaseConnectionString;
#endif

    private readonly string? _explicitConnectionString;

    public PostgreSqlService(string? connectionString = null)
    {
        _explicitConnectionString = connectionString;
    }

    private NpgsqlConnection CreateConnection()
    {
        ServerEnvironment.GuardConnection();
        string connStr = _explicitConnectionString ?? DefaultConnectionString;
#if DEBUG
        if (_explicitConnectionString == null)
            ServerEnvironment.EnsureDebugSchemaBootstrapped();
#endif
        return new NpgsqlConnection(connStr);
    }

    /// <summary>Runs a server call; a network-level failure flips the app into Offline Mode before rethrowing.</summary>
    private T Guarded<T>(Func<T> action)
    {
        try
        {
            return action();
        }
        catch (Exception ex)
        {
            if (!ServerEnvironment.IsConnectionException(ex)) throw;

            ServerEnvironment.EnterOfflineMode(ex.Message);
            throw;
        }
    }

    [ThreadStatic] private static bool _isHealingSchema;

    private static bool IsSchemaDrift(PostgresException ex) => ex.SqlState is "42703" or "42P01";

    [ThreadStatic] private static bool _isRetrying;

    private bool WillHeal(PostgresException ex) => IsSchemaDrift(ex) && !_isHealingSchema && !_isRetrying && _explicitConnectionString == null;

    /// <summary>On undefined column/table: re-runs idempotent migrations (caches reset) and retries the action once.</summary>
    private T WithSchemaDriftRetry<T>(Func<T> action)
    {
        try
        {
            return action();
        }
        catch (PostgresException pgEx) when (WillHeal(pgEx))
        {
            AppLogger.Warn($"[PostgreSqlService] Schema drift ({pgEx.SqlState}: {pgEx.MessageText}); re-running idempotent schema migrations and retrying once.");
            try
            {
                _isHealingSchema = true;
                ServerDispatcher.ResetAllSchemaCaches();
                ServerDispatcher.EnsureAllSchemas();
            }
            finally
            {
                _isHealingSchema = false;
            }
            _isRetrying = true;
            try { return action(); }
            finally { _isRetrying = false; }
        }
    }

    public IEnumerable<T> Query<T>(string sql, object? param = null)
    {
        return WithSchemaDriftRetry(() => Guarded(() =>
        {
            using var db = CreateConnection();
            return db.Query<T>(sql, param).ToList();
        }));
    }

    private static readonly AsyncLocal<string?> _ambientAuditSource = new();

    private sealed class AuditSourceScope(string? previous) : IDisposable
    {
        public void Dispose() => _ambientAuditSource.Value = previous;
    }

    /// <summary>Optionally names the module/action recorded as <c>app.source</c> for transactions opened within the scope.</summary>
    public static IDisposable UseAuditSource(string source)
    {
        var scope = new AuditSourceScope(_ambientAuditSource.Value);
        _ambientAuditSource.Value = source;
        return scope;
    }

    /// <summary>Best-effort: sets transaction-local app.actor / app.source for audit triggers. Never aborts a save.</summary>
    private static void ApplySessionAuditContext(IDbConnection db, IDbTransaction trans)
    {
        try
        {
            string actor = string.Empty;
            try { actor = Auth.AuthContext.ResolvedUsername ?? string.Empty; } catch { }
            string source = string.IsNullOrWhiteSpace(_ambientAuditSource.Value) ? "SKSB_App" : _ambientAuditSource.Value!;
            db.Execute("SELECT set_config('app.actor', @actor, true), set_config('app.source', @source, true);",
                new { actor, source }, transaction: trans);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[PostgreSqlService] Audit context not applied: {ex.Message}");
        }
    }

    public void ExecuteInTransaction(Action<IDbConnection, IDbTransaction> action)
    {
        WithSchemaDriftRetry(() => Guarded(() =>
        {
            using var db = CreateConnection();
            db.Open();
            using var trans = db.BeginTransaction();
            ApplySessionAuditContext(db, trans);
            try
            {
                action(db, trans);
                trans.Commit();
            }
            catch (PostgresException pgEx)
            {
                try { trans.Rollback(); } catch { }
                if (WillHeal(pgEx)) throw; // rolled back; the retry wrapper heals and retries without the error banner

                var errSb = new StringBuilder();
                errSb.AppendLine("==========================================================================");
                errSb.AppendLine($" POSTGRESQL TRANSACTION ERROR [{pgEx.SqlState}]");
                errSb.AppendLine("==========================================================================");
                errSb.AppendLine($"Message  : {pgEx.Message}");
                errSb.AppendLine($"Position : {pgEx.Position}");
                errSb.AppendLine($"Table    : {pgEx.TableName}");
                errSb.AppendLine($"Column   : {pgEx.ColumnName}");
                errSb.AppendLine($"Where    : {pgEx.Where}");
                errSb.AppendLine($"Routine  : {pgEx.Routine}");

                AppLogger.Error(errSb.ToString(), pgEx);
                throw;
            }
            catch (Exception ex)
            {
                try { trans.Rollback(); } catch { }
                AppLogger.Error("ExecuteInTransaction general error", ex);
                throw;
            }
            return 0;
        }));
    }

    public T? ExecuteScalar<T>(string sql, object? param = null)
    {
        return WithSchemaDriftRetry(() => Guarded(() =>
        {
            using var db = CreateConnection();
            db.Open();
            return db.ExecuteScalar<T>(sql, param);
        }));
    }
}
