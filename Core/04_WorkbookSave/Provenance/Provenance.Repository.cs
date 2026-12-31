namespace SKSB_App.Core.WorkbookSave.Provenance;

using System.Data;
using System.Globalization;
using System.Text.Json;
using Dapper;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;

/// <summary>
/// PostgreSQL persistence of Layer-2 provenance (<c>debug.row_provenance</c> in Debug, <c>app.row_provenance</c> in Release).
/// Every method is failure-tolerant: provenance must never break workbook open / save.
/// </summary>
public static class ProvenanceRepository
{
#if DEBUG
    private const string Schema = "debug";
#else
    private const string Schema = "app";
#endif
    private const string Table = Schema + ".row_provenance";

    private static readonly object _schemaLock = new();
    private static bool _schemaEnsured;

    private static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = false,
        PropertyNameCaseInsensitive = true,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull
    };

    static ProvenanceRepository() { DefaultTypeMap.MatchNamesWithUnderscores = true; }

    // =========================================================================
    // 1. CONNECTION & SCHEMA
    // =========================================================================

    private static NpgsqlConnection OpenConnection()
    {
        ServerEnvironment.GuardConnection();
        var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.DefaultConnectionString) { Timeout = 5, CommandTimeout = 30 };
        var conn = new NpgsqlConnection(csb.ConnectionString);
        try { conn.Open(); }
        catch { conn.Dispose(); throw; }
        return conn;
    }

    /// <summary>Mirror of <c>Schema/provenance_schema.sql</c> (kept inline so no EmbeddedResource is required).</summary>
    internal static string BuildSchemaSql() => $@"
CREATE SCHEMA IF NOT EXISTS {Schema};

CREATE TABLE IF NOT EXISTS {Table} (
    table_key  TEXT        NOT NULL,
    row_key    TEXT        NOT NULL,
    row_source TEXT        NOT NULL DEFAULT '',
    created_by TEXT        NOT NULL DEFAULT '',
    created_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_by TEXT        NOT NULL DEFAULT '',
    updated_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    fields     JSONB       NOT NULL DEFAULT '{{}}'::jsonb,
    approved_by TEXT       NOT NULL DEFAULT '',
    approved_at TIMESTAMPTZ NULL,
    PRIMARY KEY (table_key, row_key)
);

ALTER TABLE {Table} ADD COLUMN IF NOT EXISTS approved_by TEXT NOT NULL DEFAULT '', ADD COLUMN IF NOT EXISTS approved_at TIMESTAMPTZ NULL;

CREATE INDEX IF NOT EXISTS ix_row_provenance_table_updated
    ON {Table} (table_key, updated_at DESC);

DO $$ BEGIN
    ALTER TABLE {Table} OWNER TO sksb_server;
EXCEPTION WHEN insufficient_privilege THEN NULL;
END $$;

DO $$ BEGIN
    GRANT USAGE ON SCHEMA {Schema} TO sksb_ai_reader;
    GRANT SELECT ON {Table} TO sksb_ai_reader;
EXCEPTION WHEN OTHERS THEN NULL;
END $$;";

    internal static void ResetSchemaCache()
    {
        lock (_schemaLock) { _schemaEnsured = false; }
    }

    public static void EnsureSchema()
    {
        if (_schemaEnsured) return;
        lock (_schemaLock)
        {
            if (_schemaEnsured) return;
            using var conn = OpenConnection();
            if (ServerDispatcher.IsSchemaAtVersion(conn, null, ServerDispatcher.ProvenanceSchemaKey, ServerDispatcher.ProvenanceSchemaVersion))
            {
                _schemaEnsured = true;
                return;
            }
            using var trans = conn.BeginTransaction();
            conn.Execute("SELECT pg_advisory_xact_lock(hashtext(@k))", new { k = $"sksb_provenance_schema_{Schema}" }, trans);
            conn.Execute(BuildSchemaSql(), transaction: trans);
            ServerDispatcher.RecordSchemaVersion(conn, trans, ServerDispatcher.ProvenanceSchemaKey, ServerDispatcher.ProvenanceSchemaVersion);
            trans.Commit();
            _schemaEnsured = true;
        }
    }

    private static bool Available => !ServerEnvironment.SimulateOffline && !ServerEnvironment.IsOffline && !ProvenanceTracker.IsDisabled;

    // =========================================================================
    // 2. LOAD
    // =========================================================================

    private sealed class Row
    {
        public string TableKey { get; set; } = "";
        public string RowKey { get; set; } = "";
        public string? RowSource { get; set; }
        public string? CreatedBy { get; set; }
        public DateTime? CreatedAt { get; set; }
        public string? UpdatedBy { get; set; }
        public DateTime? UpdatedAt { get; set; }
        public string? Fields { get; set; }
        public string? ApprovedBy { get; set; }
        public DateTime? ApprovedAt { get; set; }
    }

    private static string Iso(DateTime? d) => d.HasValue
        ? DateTime.SpecifyKind(d.Value, d.Value.Kind == DateTimeKind.Unspecified ? DateTimeKind.Utc : d.Value.Kind).ToUniversalTime().ToString("o", CultureInfo.InvariantCulture)
        : string.Empty;

    /// <summary>Single query by <c>table_key = ANY(@tableKeys)</c>. Returns empty when offline or on any DB error.</summary>
    public static List<RowProvenanceRecord> LoadBatch(IReadOnlyCollection<string> tableKeys)
    {
        var result = new List<RowProvenanceRecord>();
        try
        {
            if (tableKeys == null || tableKeys.Count == 0 || !Available) return result;
            EnsureSchema();
            using var conn = OpenConnection();
            var rows = conn.Query<Row>(
                $"SELECT table_key, row_key, row_source, created_by, created_at, updated_by, updated_at, fields::text AS fields, approved_by, approved_at FROM {Table} WHERE table_key = ANY(@tableKeys);",
                new { tableKeys = tableKeys.Select(ProvenanceTracker.ResolveTableKey).Distinct().ToArray() });
            foreach (var r in rows)
            {
                var rec = new RowProvenanceRecord
                {
                    TableKey = r.TableKey, RowKey = r.RowKey,
                    RowSource = string.IsNullOrEmpty(r.RowSource) ? null : r.RowSource,
                    CreatedBy = string.IsNullOrEmpty(r.CreatedBy) ? null : r.CreatedBy,
                    CreatedAt = r.CreatedAt.HasValue ? Iso(r.CreatedAt) : null,
                    UpdatedBy = string.IsNullOrEmpty(r.UpdatedBy) ? null : r.UpdatedBy,
                    UpdatedAt = r.UpdatedAt.HasValue ? Iso(r.UpdatedAt) : null,
                    ApprovedBy = string.IsNullOrEmpty(r.ApprovedBy) ? null : r.ApprovedBy,
                    ApprovedAt = r.ApprovedAt.HasValue ? Iso(r.ApprovedAt) : null
                };
                try
                {
                    var f = string.IsNullOrWhiteSpace(r.Fields) ? null : JsonSerializer.Deserialize<Dictionary<string, FieldProvenanceEntry>>(r.Fields, Json);
                    if (f != null) rec.Fields = new Dictionary<string, FieldProvenanceEntry>(f, StringComparer.OrdinalIgnoreCase);
                }
                catch (Exception ex) { AppLogger.Warn($"[ProvenanceRepository] Bad fields JSON for {r.TableKey}|{r.RowKey}: {ex.Message}"); }
                result.Add(rec);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProvenanceRepository] LoadBatch failed (provenance skipped): {ex.Message}");
            result.Clear();
        }
        return result;
    }

    /// <summary>
    /// Server rows into the tracker (never clobbering rows with unsaved local changes), then newer sidecar entries
    /// (offline / draft) on top. Never throws.
    /// </summary>
    public static void LoadIntoTracker(IReadOnlyCollection<string>? tableKeys)
    {
        try
        {
            if (tableKeys == null || tableKeys.Count == 0 || ProvenanceTracker.IsDisabled) return;
            var dirty = ProvenanceTracker.GetDirtyRows(tableKeys)
                .Select(r => r.TableKey + "|" + r.RowKey).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var server = LoadBatch(tableKeys).Where(r => !dirty.Contains(r.TableKey + "|" + r.RowKey)).ToList();
            ProvenanceTracker.LoadBatch(server);
            foreach (var tk in tableKeys) ProvenanceStore.LoadAndOverlayTableSidecar(tk);
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceRepository] LoadIntoTracker: {ex.Message}"); }
    }

    /// <summary>Entry point used by <c>SaveContract&lt;T&gt;.FetchFromServer</c>.</summary>
    public static void LoadForTables(IReadOnlyCollection<string> tableKeys) => LoadIntoTracker(tableKeys);

    /// <summary>Entry point used by <c>SaveContract&lt;T&gt;.FlushProvenance</c>.</summary>
    public static void FlushDirtyForTables(IReadOnlyCollection<string> tableKeys) => FlushDirty(tableKeys);

    /// <summary>Re-run <see cref="EnsureSchema"/> on the next call (schema-drift healing).</summary>

    // =========================================================================
    // 3. UPSERT
    // =========================================================================

    private const string UpsertSql = $@"
INSERT INTO {Table} AS t (table_key, row_key, row_source, created_by, created_at, updated_by, updated_at, fields, approved_by, approved_at)
VALUES (@TableKey, @RowKey, @RowSource, @CreatedBy, COALESCE(@CreatedAt, CURRENT_TIMESTAMP), @UpdatedBy, CURRENT_TIMESTAMP, @PatchJson::jsonb, @ApprovedBy, @ApprovedAt)
ON CONFLICT (table_key, row_key) DO UPDATE SET
    row_source = COALESCE(NULLIF(EXCLUDED.row_source, ''), t.row_source),
    created_by = COALESCE(NULLIF(t.created_by, ''), EXCLUDED.created_by),
    created_at = COALESCE(t.created_at, EXCLUDED.created_at),
    updated_by = COALESCE(NULLIF(EXCLUDED.updated_by, ''), t.updated_by),
    updated_at = CURRENT_TIMESTAMP,
    fields     = (COALESCE(t.fields, '{{}}'::jsonb) - @RemovedKeys) || EXCLUDED.fields,
    approved_by = EXCLUDED.approved_by,
    approved_at = EXCLUDED.approved_at;";

    private static object ToParams(RowProvenanceRecord r, string tableKey, string rowKey)
    {
        DateTime? created = DateTimeOffset.TryParse(r.CreatedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var c) ? c.UtcDateTime : null;
        return new
        {
            TableKey = tableKey,
            RowKey = rowKey,
            RowSource = r.RowSource ?? string.Empty,
            CreatedBy = r.CreatedBy ?? string.Empty,
            CreatedAt = created,
            UpdatedBy = r.UpdatedBy ?? string.Empty,
            PatchJson = JsonSerializer.Serialize(r.Fields, Json),
            RemovedKeys = r.RemovedFields.ToArray(),
            ApprovedBy = r.ApprovedBy ?? string.Empty,
            ApprovedAt = DateTimeOffset.TryParse(r.ApprovedAt, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var ap) ? (DateTime?)ap.UtcDateTime : null
        };
    }

    private static bool IsFlushable(RowProvenanceRecord r) =>
        !string.IsNullOrWhiteSpace(r.TableKey) && !string.IsNullOrWhiteSpace(r.RowKey) &&
        !r.RowKey.StartsWith(ProvenanceTracker.NewKeyPrefix, StringComparison.Ordinal);

    /// <summary>Upserts rows in one transaction. Returns true on success (also when there is nothing to do).</summary>
    public static bool UpsertBatch(IReadOnlyList<RowProvenanceRecord> dirtyRows)
    {
        try
        {
            var rows = (dirtyRows ?? Array.Empty<RowProvenanceRecord>()).Where(IsFlushable).ToList();
            if (rows.Count == 0) return true;
            if (!Available) return false;
            EnsureSchema();
            using var conn = OpenConnection();
            using var trans = conn.BeginTransaction();
            foreach (var r in rows) conn.Execute(UpsertSql, ToParams(r, r.TableKey, r.RowKey), trans);
            trans.Commit();
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProvenanceRepository] UpsertBatch failed (rows stay dirty): {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Flushes dirty provenance of the given tables after a successful domain save: upsert, mark clean, drop sidecars.
    /// On failure (offline / DB error) the rows stay dirty and are persisted to the local sidecar for the next reconnect flush.
    /// </summary>
    public static void FlushDirty(IReadOnlyCollection<string>? tableKeys)
    {
        try
        {
            if (tableKeys == null || tableKeys.Count == 0 || ProvenanceTracker.IsDisabled) return;
            var dirty = ProvenanceTracker.GetDirtyRows(tableKeys).Where(IsFlushable).ToList();
            if (dirty.Count == 0) return;
            if (UpsertBatch(dirty))
            {
                foreach (var g in dirty.GroupBy(r => r.TableKey, StringComparer.OrdinalIgnoreCase))
                {
                    ProvenanceTracker.MarkClean(g.Key, g.Select(r => r.RowKey));
                    if (!ProvenanceTracker.GetDirtyRows(new[] { g.Key }).Any()) ProvenanceStore.ClearTableSidecar(g.Key);
                }
            }
            else ProvenanceStore.SaveDirtyTableSidecars();
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceRepository] FlushDirty: {ex.Message}"); }
    }

    // =========================================================================
    // 4. DELETE
    // =========================================================================

    /// <summary>
    /// Deletes provenance rows. When sharing an outer transaction the statement is wrapped in a SAVEPOINT so a missing
    /// table (before the first EnsureSchema) can never abort the domain transaction. Never throws.
    /// </summary>
    public static void DeleteRows(IDbConnection conn, IDbTransaction? trans, string tableKey, IReadOnlyCollection<string> rowKeys)
    {
        if (rowKeys == null || rowKeys.Count == 0 || string.IsNullOrWhiteSpace(tableKey)) return;
        string tk = ProvenanceTracker.ResolveTableKey(tableKey);
        string[] keys = rowKeys.Select(k => k.Trim().ToUpperInvariant()).Distinct().ToArray();
        bool sp = trans != null;
        try
        {
            if (sp) conn.Execute("SAVEPOINT sp_prov_del", transaction: trans);
            conn.Execute($"DELETE FROM {Table} WHERE table_key = @tk AND row_key = ANY(@keys);", new { tk, keys }, trans);
            if (sp) conn.Execute("RELEASE SAVEPOINT sp_prov_del", transaction: trans);
        }
        catch (Exception ex)
        {
            if (sp) { try { conn.Execute("ROLLBACK TO SAVEPOINT sp_prov_del", transaction: trans); } catch { } }
            AppLogger.Warn($"[ProvenanceRepository] DeleteRows({tk}) skipped: {ex.Message}");
        }
        try { foreach (var k in keys) ProvenanceTracker.Forget(tk, k); } catch { }
    }

    // =========================================================================
    // 5. DAILY PROJECT SCHEDULE SLOTS
    // =========================================================================

    public const string ScheduleTableKey = "DailyProjectSchedule";

    public static string ScheduleRowKey(DateOnly date, string projectCode, int slotIndex) =>
        $"{date:yyyy-MM-dd}|{(projectCode ?? string.Empty).Trim().ToUpperInvariant()}|{slotIndex}";

    /// <summary>Upserts the slot rows of one date and prunes that date's orphan provenance rows.</summary>
    public static void UpsertAndPruneScheduleDate(DateOnly scheduleDate, IReadOnlyList<RowProvenanceRecord> slotRows)
    {
        try
        {
            if (!Available) return;
            EnsureSchema();
            var rows = (slotRows ?? Array.Empty<RowProvenanceRecord>()).Where(IsFlushable).ToList();
            string prefix = $"{scheduleDate:yyyy-MM-dd}|";
            using var conn = OpenConnection();
            using var trans = conn.BeginTransaction();
            foreach (var r in rows) conn.Execute(UpsertSql, ToParams(r, ScheduleTableKey, r.RowKey), trans);
            conn.Execute(
                $"DELETE FROM {Table} WHERE table_key = @tk AND row_key LIKE @pfx AND NOT (row_key = ANY(@active));",
                new { tk = ScheduleTableKey, pfx = prefix + "%", active = rows.Select(r => r.RowKey).ToArray() }, trans);
            trans.Commit();
            ProvenanceTracker.MarkClean(ScheduleTableKey, rows.Select(r => r.RowKey));
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceRepository] UpsertAndPruneScheduleDate({scheduleDate}): {ex.Message}"); }
    }
}
