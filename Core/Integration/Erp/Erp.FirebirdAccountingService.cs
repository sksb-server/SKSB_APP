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

/// <summary>One claimable SQL Accounting GL account (<c>GL_ACC</c>, ACCTYPE 'CO' / 'EP').</summary>
public sealed record AccountingClaimTypeRow(string GlCode, string Description, string AccType, bool RequiresVehiclePlate);

/// <summary>One per-vehicle GL sub-account under 906-000 / 960-000 (collapsed out of the claim type list).</summary>
public sealed record AccountingVehicleGlRow(string GlCode, string ParentGlCode, string VehiclePlateNorm, string Description, bool IsDisposed);

public sealed record AccountingClaimAccountsResult(List<AccountingClaimTypeRow> ClaimTypes, List<AccountingVehicleGlRow> VehicleGlAccounts);

/// <summary>
/// Read-only access to the SKSB SQL Accounting Firebird database (<c>ACC-0014.FDB</c>). Every query runs inside a
/// read-only, read-committed transaction; this service never writes to SQL Accounting.
/// </summary>
public class FirebirdAccountingService
{
    // =========================================================================
    // 2. EMBEDDED READ-ONLY CONNECTION CONFIG
    // =========================================================================
    public const string PrimaryHost = "192.168.35.10";
    public static readonly string[] Hosts = [PrimaryHost];
    public const int Port = 3050;
    public const string DatabasePath = @"C:\eStream\SQLAccounting\DB\ACC-0014.FDB";
    public const string UserId = "SKSB_RO";
    public const string Password = "s5PY8uhqJTYkv3lhaBV5";
    public const int ConnectionTimeoutSeconds = 5;
    public const int CommandTimeoutSeconds = 10;

    private const string ServiceTag = "SQL Accounting";
    private const string SqlProjects = "SELECT CODE, DESCRIPTION, ISACTIVE FROM PROJECT ORDER BY CODE";
    private const string SqlClaimAccounts =
        "SELECT DOCKEY, PARENT, CODE, DESCRIPTION, ACCTYPE FROM GL_ACC WHERE ACCTYPE IN ('CO', 'EP') ORDER BY CODE";

    /// <summary>Parents whose " - "-suffixed children are per-vehicle sub-accounts.</summary>
    public const string VehicleRepairGlCode = "906-000";
    public const string VehicleUpkeepGlCode = "960-000";

    public static string BuildConnectionString(string host) =>
        BuildFirebirdConnectionString(host, Port, DatabasePath, UserId, Password, ConnectionTimeoutSeconds);

    // =========================================================================
    // 3. PROJECT FETCH (primary host)
    // =========================================================================
    /// <summary>Every SQL Accounting project (blank codes skipped). Throws <see cref="InvalidOperationException"/> when the host fails.</summary>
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

    // =========================================================================
    // 4. CLAIM ACCOUNT FETCH (GL_ACC 'CO' / 'EP', per-vehicle children collapsed)
    // =========================================================================
    /// <summary>
    /// Claimable GL accounts. Children of 906-000 / 960-000 whose description carries " - &lt;plate&gt;" are split
    /// into <see cref="AccountingClaimAccountsResult.VehicleGlAccounts"/>; everything else (incl. the two parents,
    /// flagged <c>RequiresVehiclePlate</c>) is a claim type. Root nodes (<c>_CO_</c>, <c>_EP_</c>) are skipped.
    /// </summary>
    public AccountingClaimAccountsResult FetchClaimAccounts()
    {
        var raw = RunReadOnly("claim accounts", (conn, trans) =>
        {
            var rows = new List<(long DocKey, long Parent, string Code, string Description, string AccType)>();
            using var cmd = new FbCommand(SqlClaimAccounts, conn, trans) { CommandTimeout = CommandTimeoutSeconds };
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                string code = Str(reader, 2);
                if (string.IsNullOrWhiteSpace(code) || code.StartsWith('_')) continue;
                rows.Add((Long(reader, 0), reader.IsDBNull(1) ? long.MinValue : Long(reader, 1), code,
                    NormalizeDescription(Str(reader, 3)), Str(reader, 4).ToUpperInvariant()));
            }
            return rows;
        });

        long? repairKey = raw.Where(r => r.Code == VehicleRepairGlCode).Select(r => (long?)r.DocKey).FirstOrDefault();
        long? upkeepKey = raw.Where(r => r.Code == VehicleUpkeepGlCode).Select(r => (long?)r.DocKey).FirstOrDefault();

        var claimTypes = new List<AccountingClaimTypeRow>();
        var vehicles = new List<AccountingVehicleGlRow>();

        foreach (var r in raw)
        {
            string? parentCode = repairKey.HasValue && r.Parent == repairKey.Value ? VehicleRepairGlCode
                : upkeepKey.HasValue && r.Parent == upkeepKey.Value ? VehicleUpkeepGlCode
                : null;

            int sep = r.Description.IndexOf(" - ", StringComparison.Ordinal);
            if (parentCode != null && sep >= 0)
            {
                string rest = r.Description[(sep + 3)..];
                int sep2 = rest.IndexOf(" - ", StringComparison.Ordinal);
                string plateToken = sep2 >= 0 ? rest[..sep2] : rest;
                vehicles.Add(new AccountingVehicleGlRow(
                    r.Code,
                    parentCode,
                    SKSB_App.Core.Types.VehicleGlAccountRecord.NormalizePlateKey(plateToken),
                    r.Description,
                    r.Description.Contains("disposal", StringComparison.OrdinalIgnoreCase)));
                continue;
            }

            bool isVehicleParent = r.Code is VehicleRepairGlCode or VehicleUpkeepGlCode;
            string description = r.Code == VehicleRepairGlCode
                ? r.Description.Replace("REPAIP OF MOTOR VEHICLE", "REPAIR OF MOTOR VEHICLE", StringComparison.OrdinalIgnoreCase)
                : r.Description;
            claimTypes.Add(new AccountingClaimTypeRow(r.Code, description, r.AccType, isVehicleParent));
        }

        return new AccountingClaimAccountsResult(claimTypes, vehicles);
    }

    /// <summary>CR/LF -> space, runs of spaces collapsed, trimmed.</summary>
    private static string NormalizeDescription(string s)
    {
        s = (s ?? string.Empty).Replace("\r", " ").Replace("\n", " ");
        while (s.Contains("  ", StringComparison.Ordinal)) s = s.Replace("  ", " ");
        return s.Trim();
    }

    /// <summary>Runs <paramref name="body"/> in a read-only transaction on the primary host.</summary>
    private static T RunReadOnly<T>(string label, Func<FbConnection, FbTransaction, T> body) =>
        RunFirebirdReadOnly(ServiceTag, Hosts, BuildConnectionString, label,
            (conn, trans, _) => body(conn, trans));
}
