namespace SKSB_App.Core.Integration.Database;

using System.Data;
using Dapper;

public static partial class ServerDispatcher
{
    // =========================================================================
    // DB-BACKED DDL VERSION GATE (schema_versions)
    // =========================================================================
    // NOTE: any future DDL change in a domain's Ensure*Schema must bump the corresponding *SchemaVersion constant.
    internal const string ProjectSchemaKey = "project";
    internal const int ProjectSchemaVersion = 1;
    internal const string VehicleSchemaKey = "vehicle";
    internal const int VehicleSchemaVersion = 1;
    internal const string CompanySchemaKey = "company";
    internal const int CompanySchemaVersion = 1;
    internal const string ClaimSchemaKey = "claim";
    internal const int ClaimSchemaVersion = 1;
    internal const string StaffSchemaKey = "staff";
    internal const int StaffSchemaVersion = 1;

    /// <summary>
    /// True when <c>schema_versions</c> already records <paramref name="key"/> at <paramref name="version"/> or newer, so the
    /// idempotent DDL can be skipped (SELECT-only on a normal load). Probes <c>information_schema</c> first so a missing
    /// table never raises an error that would abort the surrounding Postgres transaction.
    /// </summary>
    private static bool IsSchemaAtVersion(IDbConnection conn, IDbTransaction? trans, string key, int version)
    {
        bool tableExists = conn.ExecuteScalar<bool>(
            "SELECT EXISTS (SELECT 1 FROM information_schema.tables WHERE table_schema = current_schema() AND table_name = 'schema_versions');",
            transaction: trans);
        if (!tableExists) return false;

        int? v = conn.ExecuteScalar<int?>("SELECT version FROM schema_versions WHERE key = @Key;", new { Key = key }, trans);
        return v.HasValue && v.Value >= version;
    }

    /// <summary>Records <paramref name="key"/> at <paramref name="version"/>; never downgrades a newer version written by a newer client.</summary>
    private static void RecordSchemaVersion(IDbConnection conn, IDbTransaction trans, string key, int version)
    {
        conn.Execute("SELECT pg_advisory_xact_lock(hashtext(current_schema() || '.schema_versions'));", transaction: trans);
        conn.Execute(
            "CREATE TABLE IF NOT EXISTS schema_versions (key TEXT PRIMARY KEY, version INT NOT NULL, updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW());",
            transaction: trans);
        conn.Execute(@"
INSERT INTO schema_versions (key, version, updated_at) VALUES (@Key, @Version, NOW())
ON CONFLICT (key) DO UPDATE SET
    version    = GREATEST(schema_versions.version, EXCLUDED.version),
    updated_at = NOW();", new { Key = key, Version = version }, trans);
    }
}
