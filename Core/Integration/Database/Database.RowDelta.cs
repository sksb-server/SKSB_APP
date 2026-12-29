namespace SKSB_App.Core.Integration.Database;

using System.Globalization;
using SKSB_App.Core.Types;

// =========================================================================
// 1. CONCURRENCY CONFLICTS
// =========================================================================

/// <summary>
/// One column whose server value differs from the value this save would write. <see cref="ServerExcelValue"/> is
/// the server value in the shape written back to the sheet by "Keep Server Values" (null = empty cell).
/// </summary>
public sealed record FieldConflict(
    string ColumnHeader,
    string ServerDisplay,
    string LocalDisplay,
    object? ServerExcelValue = null);

/// <summary>
/// One row whose server copy changed (or appeared) since this workbook last loaded it. The Excel locator
/// (<see cref="ExcelTableName"/> / <see cref="KeyColumnHeader"/> / <see cref="RawKeyValue"/>) lets the save pipeline
/// point the Validation Task Pane at the exact conflicting cells.
/// </summary>
public sealed record ConcurrencyConflict(
    string TableName,
    string RecordKey,
    string Description,
    DateTime? ExpectedUpdatedAt,
    DateTime? CurrentServerUpdatedAt,
    string ExcelTableName = "",
    string KeyColumnHeader = "",
    string RawKeyValue = "",
    IReadOnlyList<FieldConflict>? FieldDiffs = null);

/// <summary>
/// Thrown inside a delta-save transaction when one or more optimistic-concurrency checks fail, so
/// <c>ExecuteInTransaction</c> rolls the whole batch back. Not a connection error: never triggers Offline Mode.
/// </summary>
public sealed class ConcurrencyConflictException : Exception
{
    public IReadOnlyList<ConcurrencyConflict> Conflicts { get; }

    public ConcurrencyConflictException(IReadOnlyList<ConcurrencyConflict> conflicts)
        : base(BuildMessage(conflicts))
    {
        Conflicts = conflicts;
    }

    private static string BuildMessage(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        if (conflicts.Count == 0) return "Concurrency conflict detected.";
        const int maxListed = 5;
        var lines = conflicts.Take(maxListed).Select(c => $"  - {c.Description}").ToList();
        if (conflicts.Count > maxListed) lines.Add($"  ... and {conflicts.Count - maxListed} more");
        return $"{conflicts.Count} record(s) were changed on the server by another user since this workbook was loaded:\n" +
               string.Join("\n", lines);
    }
}

// =========================================================================
// 2. TABLE DELTAS
// =========================================================================

/// <summary>A changed row plus the server <c>updated_at</c> it was based on (null = no concurrency token).</summary>
public sealed record ModifiedRow<TRecord>(TRecord Record, DateTime? ExpectedUpdatedAt);

public sealed class TableDelta<TRecord>
{
    /// <summary>False when no server baseline was captured (e.g. offline start): everything goes to <see cref="FallbackUpsert"/>.</summary>
    public bool HasBaseline { get; init; }
    public List<TRecord> Added { get; init; } = new();
    public List<ModifiedRow<TRecord>> Modified { get; init; } = new();
    public List<TRecord> FallbackUpsert { get; init; } = new();
    public int UnchangedCount { get; init; }

}

/// <summary>
/// Snapshot of the rows (fingerprint + server <c>updated_at</c>) as last loaded from the server. Diffing the
/// current sheet rows against it yields the Added / Modified / Unchanged split used by delta saves.
/// </summary>
public sealed class TableBaseline<TKey> where TKey : notnull
{
    private readonly object _sync = new();
    private readonly Dictionary<TKey, (string Fingerprint, DateTime? UpdatedAt)> _rows = new();
    private readonly Dictionary<TKey, string> _coreFingerprints = new();

    public bool HasBaseline { get; private set; }

    public void Capture<TRecord>(
        IEnumerable<TRecord> rows,
        Func<TRecord, TKey> keySelector,
        Func<TRecord, string> fingerprintSelector,
        Func<TRecord, DateTime?> updatedAtSelector,
        Func<TRecord, string>? coreFingerprintSelector = null)
    {
        var snapshot = new Dictionary<TKey, (string, DateTime?)>();
        var cores = new Dictionary<TKey, string>();
        foreach (var row in rows)
        {
            TKey key = keySelector(row);
            snapshot[key] = (fingerprintSelector(row), updatedAtSelector(row));
            if (coreFingerprintSelector != null) cores[key] = coreFingerprintSelector(row);
        }

        lock (_sync)
        {
            _rows.Clear();
            _coreFingerprints.Clear();
            foreach (var kv in snapshot) _rows[kv.Key] = kv.Value;
            foreach (var kv in cores) _coreFingerprints[kv.Key] = kv.Value;
            HasBaseline = true;
        }
    }

    /// <summary>True when <paramref name="key"/> is part of the captured server baseline.</summary>
    public bool ContainsKey(TKey key)
    {
        lock (_sync) { return _rows.ContainsKey(key); }
    }

    /// <summary>Returns the baseline (full) fingerprint for <paramref name="key"/>, if present.</summary>
    public bool TryGetFingerprint(TKey key, out string fingerprint)
    {
        lock (_sync)
        {
            if (_rows.TryGetValue(key, out var entry))
            {
                fingerprint = entry.Fingerprint;
                return true;
            }
            fingerprint = string.Empty;
            return false;
        }
    }

    /// <summary>
    /// True when a baseline row's core (e.g. non-Remarks) fields changed. Uses the captured core fingerprint when
    /// available, otherwise compares against the full baseline fingerprint. Rows absent from the baseline return false.
    /// </summary>
    public bool IsCoreModified<TRecord>(TKey key, TRecord row, Func<TRecord, string> coreFingerprintSelector)
    {
        lock (_sync)
        {
            if (!_rows.TryGetValue(key, out var entry)) return false;
            string current = coreFingerprintSelector(row);
            if (_coreFingerprints.TryGetValue(key, out var baseCore))
                return !string.Equals(baseCore, current, StringComparison.Ordinal);
            return !string.Equals(entry.Fingerprint, current, StringComparison.Ordinal);
        }
    }

    public TableDelta<TRecord> Diff<TRecord>(
        IEnumerable<TRecord> currentRows,
        Func<TRecord, TKey> keySelector,
        Func<TRecord, string> fingerprintSelector)
    {
        lock (_sync)
        {
            if (!HasBaseline)
                return new TableDelta<TRecord> { HasBaseline = false, FallbackUpsert = currentRows.ToList() };

            var added = new List<TRecord>();
            var modified = new List<ModifiedRow<TRecord>>();
            int unchanged = 0;

            foreach (var row in currentRows)
            {
                if (!_rows.TryGetValue(keySelector(row), out var baseline))
                    added.Add(row);
                else if (!string.Equals(baseline.Fingerprint, fingerprintSelector(row), StringComparison.Ordinal))
                    modified.Add(new ModifiedRow<TRecord>(row, baseline.UpdatedAt));
                else
                    unchanged++;
            }

            return new TableDelta<TRecord>
            {
                HasBaseline = true,
                Added = added,
                Modified = modified,
                UnchangedCount = unchanged
            };
        }
    }

    /// <summary>Returns the baseline server <c>updated_at</c> for <paramref name="key"/>, if the row is in the baseline.</summary>
    public bool TryGetUpdatedAt(TKey key, out DateTime? updatedAt)
    {
        lock (_sync)
        {
            if (_rows.TryGetValue(key, out var entry))
            {
                updatedAt = entry.UpdatedAt;
                return true;
            }
            updatedAt = null;
            return false;
        }
    }

    /// <summary>Replaces (or adds) a single row's baseline, e.g. after the user accepted the server's copy of it.</summary>
    public void UpsertEntry(TKey key, string fingerprint, DateTime? updatedAt, string? coreFingerprint = null)
    {
        lock (_sync)
        {
            _rows[key] = (fingerprint, updatedAt);
            if (coreFingerprint != null) _coreFingerprints[key] = coreFingerprint;
            else _coreFingerprints.Remove(key); // stale core entry would mis-classify Remarks-only edits
            HasBaseline = true;
        }
    }

    public void Clear()
    {
        lock (_sync)
        {
            _rows.Clear();
            _coreFingerprints.Clear();
            HasBaseline = false;
        }
    }
}

// =========================================================================
// 3. SHARED ROW-DELTA HELPERS (fingerprints, updated_at tokens, conflict baseline refresh)
// =========================================================================

/// <summary>
/// Shared helpers for the Manager <c>ServerSyncCommands</c>: invariant fingerprint normalization, UTC
/// <c>updated_at</c> tokens, and "Keep Server Values" baseline refresh for conflicting rows.
/// </summary>
public static class RowDelta
{
    /// <summary>ASCII Unit Separator used between fingerprint fields.</summary>
    public const string FieldSeparator = "\u001F";

    public static string JoinFields(params string[] parts) => string.Join(FieldSeparator, parts);

    // -------------------------------------------------------------------------
    // updated_at tokens
    // -------------------------------------------------------------------------
    public static DateTime? ToUtcDateTime(object? raw) => raw switch
    {
        DateTime dt => dt.Kind == DateTimeKind.Local ? DateTime.SpecifyKind(dt.ToUniversalTime(), DateTimeKind.Utc) : dt,
        DateTimeOffset dto => DateTime.SpecifyKind(dto.UtcDateTime, DateTimeKind.Utc),
        _ => null
    };

    public static DateTime? ReadUpdatedAt(object? row, string column = "updated_at") =>
        row == null ? null : ToUtcDateTime(ServerSyncHelper.Col(row, column));

    // -------------------------------------------------------------------------
    // Fingerprint normalization (culture-invariant)
    // -------------------------------------------------------------------------
    public static string Norm(string? s) => (s ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').Trim();
    public static string NormUpperKey(string? key) => (key ?? string.Empty).Trim().ToUpperInvariant();
    public static string Norm(DateOnly d) => d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    public static string Norm(DateOnly? d) => d.HasValue ? Norm(d.Value) : string.Empty;
    public static string Norm(TimeOnly t) => t.ToString("HH:mm", CultureInfo.InvariantCulture);
    public static string Norm(TimeOnly? t) => t.HasValue ? Norm(t.Value) : string.Empty;
    public static string Norm(decimal m, int decimals = 2) =>
        decimal.Round(m, decimals).ToString("F" + decimals.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
    public static string Norm(decimal? m, int decimals = 2) => m.HasValue ? Norm(m.Value, decimals) : string.Empty;
    public static string Norm(long v) => v.ToString(CultureInfo.InvariantCulture);
    public static string Norm(long? v) => v.HasValue ? Norm(v.Value) : string.Empty;
    public static string Norm(int v) => v.ToString(CultureInfo.InvariantCulture);
    public static string Norm(bool v) => v ? "1" : "0";

    // -------------------------------------------------------------------------
    // Conflict keys
    // -------------------------------------------------------------------------
    /// <summary>Distinct, trimmed, non-empty <see cref="ConcurrencyConflict.RawKeyValue"/>s of <paramref name="tableName"/>.</summary>
    public static string[] ConflictKeysFor(IReadOnlyList<ConcurrencyConflict>? conflicts, string tableName, bool upperCase = false)
    {
        if (conflicts == null || conflicts.Count == 0) return Array.Empty<string>();
        return conflicts
            .Where(c => string.Equals(c.TableName, tableName, StringComparison.OrdinalIgnoreCase))
            .Select(c => (c.RawKeyValue ?? string.Empty).Trim())
            .Where(k => k.Length > 0)
            .Select(k => upperCase ? k.ToUpperInvariant() : k)
            .Distinct(StringComparer.Ordinal)
            .ToArray();
    }

    /// <summary>Distinct positive numeric ids parsed from the conflict keys of <paramref name="tableName"/>.</summary>
    public static long[] ConflictIdsFor(IReadOnlyList<ConcurrencyConflict>? conflicts, string tableName) =>
        ConflictKeysFor(conflicts, tableName)
            .Select(k => long.TryParse(k, NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) ? id : 0)
            .Where(id => id > 0)
            .Distinct()
            .ToArray();

    // -------------------------------------------------------------------------
    // Baseline refresh ("Keep Server Values")
    // -------------------------------------------------------------------------
    /// <summary>
    /// Re-reads the conflicting rows of <paramref name="tableName"/> by numeric id and moves their baselines to the
    /// server's latest fingerprint + <c>updated_at</c>. Returns the number of refreshed rows.
    /// </summary>
    public static int RefreshByIds<TRecord>(
        PostgreSqlService db,
        IReadOnlyList<ConcurrencyConflict>? conflicts,
        string tableName,
        string idColumn,
        TableBaseline<long> baseline,
        Func<dynamic, TRecord> mapRow,
        Func<TRecord, long> keySelector,
        Func<TRecord, string> fingerprintSelector,
        Func<TRecord, DateTime?> updatedAtSelector,
        Func<TRecord, string>? coreFingerprintSelector = null)
    {
        SqlIdentifier.Require(tableName, nameof(tableName));
        SqlIdentifier.Require(idColumn, nameof(idColumn));
        long[] ids = ConflictIdsFor(conflicts, tableName);
        if (ids.Length == 0) return 0;

        int refreshed = 0;
        foreach (var row in db.Query<dynamic>($"SELECT * FROM {tableName} WHERE {idColumn} = ANY(@Ids);", new { Ids = ids }))
        {
            TRecord rec = mapRow((object)row);
            baseline.UpsertEntry(keySelector(rec), fingerprintSelector(rec), updatedAtSelector(rec), coreFingerprintSelector?.Invoke(rec));
            refreshed++;
        }
        return refreshed;
    }

    /// <summary>
    /// Re-reads the conflicting rows of <paramref name="tableName"/> by string key via
    /// <paramref name="selectWhereKeysSql"/> (must reference <c>@Keys</c>, e.g. <c>... WHERE code = ANY(@Keys)</c>)
    /// and moves their baselines to the server's latest fingerprint + <c>updated_at</c>.
    /// </summary>
    public static int RefreshByStringKeys<TRecord>(
        PostgreSqlService db,
        IReadOnlyList<ConcurrencyConflict>? conflicts,
        string tableName,
        string selectWhereKeysSql,
        bool upperCaseKeys,
        TableBaseline<string> baseline,
        Func<dynamic, TRecord> mapRow,
        Func<TRecord, string> keySelector,
        Func<TRecord, string> fingerprintSelector,
        Func<TRecord, DateTime?> updatedAtSelector,
        Func<TRecord, string>? coreFingerprintSelector = null)
    {
        string[] keys = ConflictKeysFor(conflicts, tableName, upperCaseKeys);
        if (keys.Length == 0) return 0;

        int refreshed = 0;
        foreach (var row in db.Query<dynamic>(selectWhereKeysSql, new { Keys = keys }))
        {
            TRecord rec = mapRow((object)row);
            baseline.UpsertEntry(keySelector(rec), fingerprintSelector(rec), updatedAtSelector(rec), coreFingerprintSelector?.Invoke(rec));
            refreshed++;
        }
        return refreshed;
    }

    /// <summary>
    /// Re-reads the conflicting rows of a compound-key (or otherwise custom-keyed) table. <paramref name="keys"/> are
    /// passed as <c>@Keys</c> to <paramref name="selectSql"/>; the baseline key comes from <paramref name="keySelector"/>.
    /// </summary>
    public static int RefreshByQuery<TKey, TRecord>(
        PostgreSqlService db,
        string[] keys,
        string selectSql,
        TableBaseline<TKey> baseline,
        Func<dynamic, TRecord?> mapRow,
        Func<TRecord, TKey> keySelector,
        Func<TRecord, string> fingerprintSelector,
        Func<TRecord, DateTime?> updatedAtSelector,
        Func<TRecord, string>? coreFingerprintSelector = null) where TKey : notnull where TRecord : class
    {
        if (keys.Length == 0) return 0;

        int refreshed = 0;
        foreach (var row in db.Query<dynamic>(selectSql, new { Keys = keys }))
        {
            TRecord? rec = mapRow((object)row);
            if (rec == null) continue;
            baseline.UpsertEntry(keySelector(rec), fingerprintSelector(rec), updatedAtSelector(rec), coreFingerprintSelector?.Invoke(rec));
            refreshed++;
        }
        return refreshed;
    }
}

// =========================================================================
// 4. MODULE PAYLOADS
// =========================================================================

public sealed class StaffDeltaPayload
{
    public TableDelta<StaffRecord> Staff { get; init; } = new();
    public TableDelta<VehicleLicense> VehicleLicenses { get; init; } = new();
    public TableDelta<SkillLicense> SkillLicenses { get; init; } = new();
    public TableDelta<WorkPermit> WorkPermits { get; init; } = new();
    public TableDelta<StaffSalary> Salaries { get; init; } = new();
    public TableDelta<StaffLeave> Leaves { get; init; } = new();
    public List<SkillLicenseType> SkillLicenseTypes { get; init; } = new();
}

public sealed class ProjectDeltaPayload
{
    public TableDelta<CompanyRecord> Companies { get; init; } = new();
    public TableDelta<ProjectRecord> Projects { get; init; } = new();
    public List<ProjectCodeRename> ProjectCodeRenames { get; init; } = new();
}

public sealed record ProjectCodeRename(string OldProjectCode, string NewProjectCode, ProjectRecord Record, DateTime? ExpectedUpdatedAt);

public sealed class VehicleDeltaPayload
{
    public TableDelta<VehicleRecord> Vehicles { get; init; } = new();
    public TableDelta<Maintenance> Maintenances { get; init; } = new();
    public TableDelta<VehicleService> Services { get; init; } = new();
    public TableDelta<RoadTax> RoadTaxes { get; init; } = new();
    public TableDelta<Inspection> Inspections { get; init; } = new();
    public TableDelta<VehiclePermit> Permits { get; init; } = new();
    public TableDelta<VehicleInsurance> Insurances { get; init; } = new();
    public TableDelta<InsuranceClaim> InsuranceClaims { get; init; } = new();
    public TableDelta<OdometerLog> OdometerLogs { get; init; } = new();
    public TableDelta<Workshop> Workshops { get; init; } = new();
    public TableDelta<InsuranceCompanyRecord> InsuranceCompanies { get; init; } = new();
    public TableDelta<FuelCardRecord> FuelCards { get; init; } = new();
    public List<string> FuelCompanies { get; init; } = new();
}

/// <summary>
/// Schedule delta: the four global reference tables are row deltas; the date-scoped board / settings / daily
/// attendance are written as one unit only when they changed (guarded by <see cref="ExpectedBoardMaxUpdatedAt"/>).
/// </summary>
public sealed class ScheduleDeltaPayload
{
    public ScheduleRecord Schedule { get; init; } = new();
    public bool HasDateBaseline { get; init; }
    public bool BoardOrAttendanceChanged { get; init; }
    public DateTime? ExpectedBoardMaxUpdatedAt { get; init; }
    public TableDelta<WorkerPreference> Preferences { get; init; } = new();
    public TableDelta<TeamRecord> Teams { get; init; } = new();
    public TableDelta<ScheduleSkillRecord> Skills { get; init; } = new();
    public TableDelta<ProjectSkillRequirement> ProjectSkillRequirements { get; init; } = new();
}

// =========================================================================
// SQL IDENTIFIER VALIDATION
// =========================================================================

/// <summary>Strict guard for table/column identifiers interpolated into dynamic SQL.</summary>
public static class SqlIdentifier
{
    private static readonly System.Text.RegularExpressions.Regex Pattern =
        new(@"^[A-Za-z_][A-Za-z0-9_]*(\.[A-Za-z_][A-Za-z0-9_]*)?$", System.Text.RegularExpressions.RegexOptions.Compiled | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    public static string Require(string? name, string paramName)
    {
        if (string.IsNullOrEmpty(name) || !Pattern.IsMatch(name))
            throw new ArgumentException($"Invalid SQL identifier: '{name}'.", paramName);
        return name;
    }
}
