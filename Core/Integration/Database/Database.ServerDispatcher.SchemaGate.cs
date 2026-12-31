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
    internal const string ScheduleSchemaKey = "schedule";
    internal const int ScheduleSchemaVersion = 1;
    internal const string InventorySchemaKey = "inventory";
    internal const int InventorySchemaVersion = 1;
    internal const string PayrollLifecycleSchemaKey = "payroll_lifecycle";
    internal const int PayrollLifecycleSchemaVersion = 1;
    internal const string AuthSchemaKey = "auth";
    internal const int AuthSchemaVersion = 1;
    internal const string NotificationsSchemaKey = "notifications";
    internal const int NotificationsSchemaVersion = 1;
    internal const string ProvenanceSchemaKey = "provenance";
    internal const int ProvenanceSchemaVersion = 2;
    internal const string ProgressSchemaKey = "progress";
    internal const int ProgressSchemaVersion = 1;

    /// <summary>
    /// True when <c>schema_versions</c> already records <paramref name="key"/> at <paramref name="version"/> or newer, so the
    /// idempotent DDL can be skipped (SELECT-only on a normal load). Probes <c>information_schema</c> first so a missing
    /// table never raises an error that would abort the surrounding Postgres transaction.
    /// </summary>
    internal static bool IsSchemaAtVersion(IDbConnection conn, IDbTransaction? trans, string key, int version)
    {
        bool tableExists = conn.ExecuteScalar<bool>(
            "SELECT EXISTS (SELECT 1 FROM information_schema.tables WHERE table_schema = current_schema() AND table_name = 'schema_versions');",
            transaction: trans);
        if (!tableExists) return false;

        int? v = conn.ExecuteScalar<int?>("SELECT version FROM schema_versions WHERE key = @Key;", new { Key = key }, trans);
        return v.HasValue && v.Value >= version;
    }

    /// <summary>Records <paramref name="key"/> at <paramref name="version"/>; never downgrades a newer version written by a newer client.</summary>
    internal static void RecordSchemaVersion(IDbConnection conn, IDbTransaction trans, string key, int version)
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
