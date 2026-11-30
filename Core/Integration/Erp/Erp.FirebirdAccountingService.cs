namespace SKSB_App.Core.Integration.Erp;

using FirebirdSql.Data.FirebirdClient;
using static SKSB_App.Core.Integration.Erp.ErpHelper;

// =========================================================================
// 1. ACCOUNTING DTOs (read-only projection of SQL Accounting tables)
// =========================================================================

/// <summary>One row of SQL Accounting <c>PROJECT</c>.</summary>
public sealed record AccountingProjectRow(string Code, string Description, bool IsActive);

/// <summary>Offline-snapshot wrapper for active SQL Accounting project codes (avoids colliding with other <c>List&lt;string&gt;</c> snapshots).</summary>
public sealed record SqlAccountProjectCache(string Code);

/// <summary>
/// Read-only access to the SKSB SQL Accounting Firebird database (<c>ACC-0014.FDB</c>). Every query runs inside a
/// read-only, read-committed transaction; this service never writes to SQL Accounting.
/// </summary>
public class FirebirdAccountingService
{
    // =========================================================================
    // 2. EMBEDDED READ-ONLY CONNECTION CONFIG
    // =========================================================================
    public const string PrimaryHost = "NOR-HUAWEI";
    public const string FallbackHost = "192.168.0.222";
    public const string VlanHost = "192.168.35.10";
    public static readonly string[] Hosts = [PrimaryHost, VlanHost, FallbackHost];
    public const int Port = 3050;
    public const string DatabasePath = @"C:\eStream\SQLAccounting\DB\ACC-0014.FDB";
    public const string UserId = "SKSB_RO";
    public const string Password = "s5PY8uhqJTYkv3lhaBV5";
    public const int ConnectionTimeoutSeconds = 5;
    public const int CommandTimeoutSeconds = 10;

    private const string ServiceTag = "SQL Accounting";
    private const string SqlProjects = "SELECT CODE, DESCRIPTION, ISACTIVE FROM PROJECT ORDER BY CODE";

    public static string BuildConnectionString(string host) =>
        BuildFirebirdConnectionString(host, Port, DatabasePath, UserId, Password, ConnectionTimeoutSeconds);

    // =========================================================================
    // 3. PROJECT FETCH (primary host -> fallback host)
    // =========================================================================
    /// <summary>Every SQL Accounting project (blank codes skipped). Throws <see cref="InvalidOperationException"/> when both hosts fail.</summary>
    public List<AccountingProjectRow> FetchProjects()
    {
        return RunReadOnly("projects", (conn, trans) =>
        {
            var list = new List<AccountingProjectRow>();
            using var cmd = new FbCommand(SqlProjects, conn, trans) { CommandTimeout = CommandTimeoutSeconds };
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                string code = Str(reader, 0);
                if (string.IsNullOrWhiteSpace(code)) continue;
                list.Add(new AccountingProjectRow(code, Str(reader, 1), Bool(reader, 2)));
            }
            return list;
        });
    }

    /// <summary>Runs <paramref name="body"/> in a read-only transaction on the primary host, then the fallback IP.</summary>
    private static T RunReadOnly<T>(string label, Func<FbConnection, FbTransaction, T> body) =>
        RunFirebirdReadOnly(ServiceTag, Hosts, BuildConnectionString, label,
            (conn, trans, _) => body(conn, trans));
}
