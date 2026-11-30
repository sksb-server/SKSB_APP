namespace SKSB_App.Core.Integration.Database;

using Dapper;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using System.Data;
using System.Text;

public class PostgreSqlService
{
    private static readonly string[] CandidateHosts = ["192.168.30.20", "192.168.0.20"];
    private const int DefaultPort = 5432;
    private const int ProbeTimeoutMs = 1500;

    private static readonly object _hostLock = new();
    private static volatile string? _activeHost;

    /// <summary>Session-cached reachable server host (re-probed lazily when none is cached).</summary>
    public static string ActiveHost => ResolveHost(forceReprobe: false);

    /// <summary>True when the last probe found a reachable host.</summary>
    public static bool HasResolvedHost => _activeHost != null;

    public static string ReprobeHost() => ResolveHost(forceReprobe: true);

    public static void InvalidateResolvedHost()
    {
        lock (_hostLock) _activeHost = null;
    }

    private static string ResolveHost(bool forceReprobe)
    {
        var cached = _activeHost;
        if (!forceReprobe && cached != null) return cached;

        lock (_hostLock)
        {
            if (!forceReprobe && _activeHost != null) return _activeHost;

            string? previous = _activeHost;
            foreach (var host in CandidateHosts)
            {
                if (!ProbeHost(host)) continue;
                _activeHost = host;
                if (!string.Equals(previous, host, StringComparison.OrdinalIgnoreCase))
                    AppLogger.Info($"PostgreSQL server host resolved: {host}:{DefaultPort}");
                return host;
            }

            _activeHost = null;
            return CandidateHosts[0];
        }
    }

    private static bool ProbeHost(string host)
    {
        try
        {
            using var cts = new CancellationTokenSource(ProbeTimeoutMs);
            using var client = new System.Net.Sockets.TcpClient();
            client.ConnectAsync(host, DefaultPort, cts.Token).AsTask().GetAwaiter().GetResult();
            return client.Connected;
        }
        catch
        {
            return false;
        }
    }

    private static string BuildConnectionString(string suffix) =>
        $"Host={ActiveHost};Port={DefaultPort};Database=sksb_db;Username=sksb_server;Password=sksb7811;Timeout=5;{suffix}";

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

    /// <summary>Runs a server call; a network-level failure re-probes for an alternate host (VLAN cutover) once, else flips the app into Offline Mode before rethrowing.</summary>
    private T Guarded<T>(Func<T> action)
    {
        try
        {
            return action();
        }
        catch (Exception ex)
        {
            if (!ServerEnvironment.IsConnectionException(ex)) throw;

            if (_explicitConnectionString == null)
            {
                string? failedHost = _activeHost;
                string reprobedHost = ReprobeHost();
                if (HasResolvedHost && !string.Equals(reprobedHost, failedHost, StringComparison.OrdinalIgnoreCase))
                {
                    try
                    {
                        return action();
                    }
                    catch (Exception retryEx) when (ServerEnvironment.IsConnectionException(retryEx))
                    {
                        ex = retryEx;
                    }
                }
                InvalidateResolvedHost();
            }

            ServerEnvironment.EnterOfflineMode(ex.Message);
            throw;
        }
    }

    public IEnumerable<T> Query<T>(string sql, object? param = null)
    {
        return Guarded(() =>
        {
            using var db = CreateConnection();
            return db.Query<T>(sql, param).ToList();
        });
    }

    public void ExecuteInTransaction(Action<IDbConnection, IDbTransaction> action)
    {
        Guarded(() =>
        {
            using var db = CreateConnection();
            db.Open();
            using var trans = db.BeginTransaction();
            try
            {
                action(db, trans);
                trans.Commit();
            }
            catch (PostgresException pgEx)
            {
                trans.Rollback();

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
        });
    }

    public T? ExecuteScalar<T>(string sql, object? param = null)
    {
        return Guarded(() =>
        {
            using var db = CreateConnection();
            db.Open();
            return db.ExecuteScalar<T>(sql, param);
        });
    }
}
