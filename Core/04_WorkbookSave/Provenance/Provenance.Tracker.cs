namespace SKSB_App.Core.WorkbookSave.Provenance;

using System.Collections.Concurrent;
using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.RuleEngine;

/// <summary>
/// Cross-XLL runtime provenance tracker. Every .xll loads its own Core.dll copy in its own AssemblyLoadContext,
/// so the only shared state is a BCL <see cref="ConcurrentDictionary{TKey,TValue}"/> of JSON strings held in
/// <see cref="AppDomain"/> data. Never cache provenance in static fields.
/// </summary>
public static class ProvenanceTracker
{
    private const string StoreKey = "SKSB_PROVENANCE_STORE_V1";
    public const string NewKeyPrefix = "~NEW:";

    private static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = false,
        PropertyNameCaseInsensitive = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    [ThreadStatic] private static int _suppressDepth;
    [ThreadStatic] private static int _suppressAllDepth;

    // =========================================================================
    // SHARED STORE
    // =========================================================================

    private static ConcurrentDictionary<string, string> Store()
    {
        if (AppDomain.CurrentDomain.GetData(StoreKey) is ConcurrentDictionary<string, string> existing) return existing;
        lock (AppDomain.CurrentDomain)
        {
            if (AppDomain.CurrentDomain.GetData(StoreKey) is ConcurrentDictionary<string, string> again) return again;
            var created = new ConcurrentDictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            AppDomain.CurrentDomain.SetData(StoreKey, created);
            return created;
        }
    }

    // =========================================================================
    // SUPPRESSION / KILL SWITCH
    // =========================================================================

    public static bool IsDisabled =>
        Environment.GetEnvironmentVariable($"SKSB_PROV_DISABLED_{Environment.ProcessId}") == "1";

    /// <summary>
    /// Suppresses capture on this thread. Default: blocks manual/clear stamping only (defaults still record).
    /// <paramref name="includeDefaults"/> also blocks default/file/external capture (e.g. server load population).
    /// </summary>
    public static IDisposable SuppressScope(bool includeDefaults = false) => new Scope(includeDefaults);

    private sealed class Scope : IDisposable
    {
        private readonly bool _all;
        private bool _disposed;
        public Scope(bool all) { _all = all; _suppressDepth++; if (all) _suppressAllDepth++; }
        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _suppressDepth--;
            if (_all) _suppressAllDepth--;
        }
    }

    private static bool BlockManual => IsDisabled || _suppressDepth > 0;
    private static bool BlockAuto => IsDisabled || _suppressAllDepth > 0;

    // =========================================================================
    // KEYS
    // =========================================================================

    public static string ResolveTableKey(string? tableName)
    {
        string name = (tableName ?? string.Empty).Trim();
        try { return RuleRegistry.GetTablePolicy(name)?.CanonicalTableKey ?? name; }
        catch { return name; }
    }

    /// <summary>Trims + upper-cases string keys; integer-like keys &gt; 0 are invariant-formatted. Null when blank.</summary>
    public static string? NormalizeRowKey(object? raw)
    {
        switch (raw)
        {
            case null: return null;
            case double d:
                return d > 0 && d == Math.Floor(d) ? ((long)d).ToString(CultureInfo.InvariantCulture) : (d > 0 ? d.ToString(CultureInfo.InvariantCulture) : null);
            case int i: return i > 0 ? i.ToString(CultureInfo.InvariantCulture) : null;
            case long l: return l > 0 ? l.ToString(CultureInfo.InvariantCulture) : null;
        }
        string s = raw.ToString()?.Trim() ?? string.Empty;
        if (s.Length == 0) return null;
        if (long.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out long n))
            return n > 0 ? n.ToString(CultureInfo.InvariantCulture) : null;
        return s.ToUpperInvariant();
    }

    private static string MakeKey(string tableKey, string rowKey) => $"{tableKey}|{rowKey}";

    private static string NormHeader(string? header) => (header ?? string.Empty).Trim();

    // =========================================================================
    // SERIALIZATION
    // =========================================================================

    private static RowProvenanceRecord Deserialize(string json)
    {
        var rec = JsonSerializer.Deserialize<RowProvenanceRecord>(json, Json) ?? new RowProvenanceRecord();
        rec.Fields = new Dictionary<string, FieldProvenanceEntry>(rec.Fields ?? new(), StringComparer.OrdinalIgnoreCase);
        rec.RemovedFields = new HashSet<string>(rec.RemovedFields ?? new(), StringComparer.OrdinalIgnoreCase);
        return rec;
    }

    private static string Serialize(RowProvenanceRecord rec) => JsonSerializer.Serialize(rec, Json);

    private static string Now() => DateTimeOffset.UtcNow.ToString("o", CultureInfo.InvariantCulture);

    /// <summary>Atomic read-modify-write of one row bundle.</summary>
    private static void Mutate(string tableName, string rowKey, Action<RowProvenanceRecord> mutate)
    {
        try
        {
            string tableKey = ResolveTableKey(tableName);
            if (string.IsNullOrWhiteSpace(tableKey) || string.IsNullOrWhiteSpace(rowKey)) return;
            string key = MakeKey(tableKey, rowKey);

            RowProvenanceRecord Create() => new() { TableKey = tableKey, RowKey = rowKey, IsNewClientKey = rowKey.StartsWith(NewKeyPrefix, StringComparison.Ordinal) };

            Store().AddOrUpdate(
                key,
                _ => { var r = Create(); mutate(r); return Serialize(r); },
                (_, existing) => { var r = Deserialize(existing); mutate(r); return Serialize(r); });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProvenanceTracker] Mutate failed for {tableName}|{rowKey}: {ex.Message}");
        }
    }

    private static void Touch(RowProvenanceRecord r, string? by, string at)
    {
        r.CreatedBy ??= by;
        r.CreatedAt ??= at;
        r.UpdatedBy = by;
        r.UpdatedAt = at;
        r.IsDirty = true;
    }

    private static string? Summarize(FieldProvenanceEntry? e) => e == null ? null : e.Origin switch
    {
        FieldProvenanceEntry.Default => string.IsNullOrWhiteSpace(e.DefaultText) ? "default" : $"default:{e.DefaultText}",
        FieldProvenanceEntry.File => string.IsNullOrWhiteSpace(e.FileName) ? "file" : $"file:{e.FileName}",
        FieldProvenanceEntry.External => string.IsNullOrWhiteSpace(e.ExternalSystem) ? "external" : $"external:{e.ExternalSystem}",
        _ => null
    };

    // =========================================================================
    // RECORD
    // =========================================================================

    public static void RecordManual(string tableName, string rowKey, string header, string? user, DateTimeOffset? at = null, string? via = null)
    {
        if (BlockManual) return;
        string stamp = (at ?? DateTimeOffset.UtcNow).ToUniversalTime().ToString("o", CultureInfo.InvariantCulture);
        string h = NormHeader(header);
        if (h.Length == 0) return;
        Mutate(tableName, rowKey, r =>
        {
            r.Fields.TryGetValue(h, out var old);
            // Keep the replaced default/file/external; a repeated manual edit keeps the ORIGINAL replaced origin.
            string? prev = old != null && old.Origin != FieldProvenanceEntry.Manual ? Summarize(old) : old?.Previous;
            long? prevFileId = old != null && old.Origin != FieldProvenanceEntry.Manual ? old.FileId : old?.PreviousFileId;
            r.Fields[h] = new FieldProvenanceEntry { Origin = FieldProvenanceEntry.Manual, By = user, At = stamp, Previous = prev, PreviousFileId = prevFileId, Via = string.IsNullOrWhiteSpace(via) ? null : via };
            r.ApprovedBy = null; r.ApprovedAt = null;
            r.RemovedFields.Remove(h);
            Touch(r, user, stamp);
        });
    }

    public static void RecordDefault(string tableName, string rowKey, string header, string? defaultText, string? user = null)
    {
        if (BlockAuto) return;
        string h = NormHeader(header);
        if (h.Length == 0) return;
        string stamp = Now();
        Mutate(tableName, rowKey, r =>
        {
            r.Fields[h] = new FieldProvenanceEntry { Origin = FieldProvenanceEntry.Default, By = user ?? "system", At = stamp, DefaultText = defaultText };
            r.RemovedFields.Remove(h);
            Touch(r, user ?? "system", stamp);
        });
    }

    public static void RecordFile(string tableName, string rowKey, string header, long? fileId, string? fileName, string? user, string? extractor = null)
    {
        if (BlockAuto) return;
        string h = NormHeader(header);
        if (h.Length == 0) return;
        string stamp = Now();
        Mutate(tableName, rowKey, r =>
        {
            r.Fields.TryGetValue(h, out var old);
            r.Fields[h] = new FieldProvenanceEntry
            {
                Origin = FieldProvenanceEntry.File, By = user, At = stamp, FileId = fileId, FileName = fileName, ExternalSystem = extractor,
                Previous = old != null && old.Origin != FieldProvenanceEntry.File ? Summarize(old) : old?.Previous
            };
            r.ApprovedBy = null; r.ApprovedAt = null;
            r.RemovedFields.Remove(h);
            Touch(r, user, stamp);
        });
    }

    public static void RecordExternal(string tableName, string rowKey, string header, string externalSystem, string? user = null)
    {
        if (BlockAuto) return;
        string h = NormHeader(header);
        if (h.Length == 0) return;
        string stamp = Now();
        Mutate(tableName, rowKey, r =>
        {
            r.Fields.TryGetValue(h, out var old);
            r.Fields[h] = new FieldProvenanceEntry
            {
                Origin = FieldProvenanceEntry.External, By = user ?? "system", At = stamp, ExternalSystem = externalSystem,
                Previous = old != null && old.Origin != FieldProvenanceEntry.External ? Summarize(old) : old?.Previous
            };
            r.RemovedFields.Remove(h);
            Touch(r, user, stamp);
        });
    }

    /// <summary>Stamps row-level and per-field approval (verified against the attached source file).</summary>
    public static void ApproveRow(string tableKey, string rowKey, string user, DateTime utcNow, string? via = null)
    {
        if (IsDisabled) return;
        string iso = new DateTimeOffset(DateTime.SpecifyKind(utcNow, DateTimeKind.Utc)).ToString("o", CultureInfo.InvariantCulture);
        string? cleanVia = string.IsNullOrWhiteSpace(via) ? null : via;
        Mutate(tableKey, rowKey, r =>
        {
            r.ApprovedBy = user; r.ApprovedAt = iso;
            foreach (var f in r.Fields.Values)
                if (string.IsNullOrWhiteSpace(f.ApprovedBy)) { f.ApprovedBy = user; f.ApprovedAt = iso; f.ApprovedVia = cleanVia; }
            r.CreatedBy ??= user; r.CreatedAt ??= iso;
            r.UpdatedBy = user; r.UpdatedAt = iso; r.IsDirty = true;
        });
    }

    public static void UnapproveRow(string tableKey, string rowKey, string user, DateTime utcNow, string? via = null)
    {
        if (IsDisabled) return;
        if (!Store().ContainsKey(MakeKey(ResolveTableKey(tableKey), rowKey))) return;
        string iso = new DateTimeOffset(DateTime.SpecifyKind(utcNow, DateTimeKind.Utc)).ToString("o", CultureInfo.InvariantCulture);
        Mutate(tableKey, rowKey, r =>
        {
            r.ApprovedBy = null; r.ApprovedAt = null;
            foreach (var f in r.Fields.Values) { f.ApprovedBy = null; f.ApprovedAt = null; f.ApprovedVia = null; }
            r.UpdatedBy = user; r.UpdatedAt = iso; r.IsDirty = true;
        });
    }

    public static void MarkRowSource(string tableName, string rowKey, string source, string? user = null)
    {
        if (BlockAuto) return;
        string stamp = Now();
        Mutate(tableName, rowKey, r => { r.RowSource = source; Touch(r, user, stamp); });
    }

    /// <summary>
    /// Non-dirty hydration of a row's source / creator from domain columns when no stored provenance exists yet.
    /// Never overwrites existing values and never flags the row for upload.
    /// </summary>
    public static void SeedRowSource(string tableName, string rowKey, string? source, string? createdBy = null)
    {
        try
        {
            if (IsDisabled || string.IsNullOrWhiteSpace(rowKey)) return;
            if (string.IsNullOrWhiteSpace(source) && string.IsNullOrWhiteSpace(createdBy)) return;
            string tk = ResolveTableKey(tableName);
            Store().AddOrUpdate(
                MakeKey(tk, rowKey),
                _ => Serialize(new RowProvenanceRecord { TableKey = tk, RowKey = rowKey, RowSource = NullIfBlank(source), CreatedBy = NullIfBlank(createdBy) }),
                (_, existing) =>
                {
                    var r = Deserialize(existing);
                    bool changed = false;
                    if (string.IsNullOrWhiteSpace(r.RowSource) && !string.IsNullOrWhiteSpace(source)) { r.RowSource = source; changed = true; }
                    if (string.IsNullOrWhiteSpace(r.CreatedBy) && !string.IsNullOrWhiteSpace(createdBy)) { r.CreatedBy = createdBy; changed = true; }
                    return changed ? Serialize(r) : existing;
                });
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceTracker] SeedRowSource failed for {tableName}|{rowKey}: {ex.Message}"); }
    }

    /// <summary>Seeds approver/time from persisted data without marking the row dirty or overwriting existing values.</summary>
    public static void SeedRowApproval(string tableName, string rowKey, string? approvedBy, DateTime? approvedAtUtc)
    {
        try
        {
            if (IsDisabled || string.IsNullOrWhiteSpace(rowKey)) return;
            if (string.IsNullOrWhiteSpace(approvedBy) && approvedAtUtc == null) return;
            string? at = approvedAtUtc.HasValue
                ? DateTime.SpecifyKind(approvedAtUtc.Value.Kind == DateTimeKind.Local ? approvedAtUtc.Value.ToUniversalTime() : approvedAtUtc.Value, DateTimeKind.Utc).ToString("o", System.Globalization.CultureInfo.InvariantCulture)
                : null;
            string tk = ResolveTableKey(tableName);
            Store().AddOrUpdate(
                MakeKey(tk, rowKey),
                _ => Serialize(new RowProvenanceRecord { TableKey = tk, RowKey = rowKey, ApprovedBy = NullIfBlank(approvedBy), ApprovedAt = at }),
                (_, existing) =>
                {
                    var r = Deserialize(existing);
                    bool changed = false;
                    if (string.IsNullOrWhiteSpace(r.ApprovedBy) && !string.IsNullOrWhiteSpace(approvedBy)) { r.ApprovedBy = approvedBy; changed = true; }
                    if (string.IsNullOrWhiteSpace(r.ApprovedAt) && at != null) { r.ApprovedAt = at; changed = true; }
                    return changed ? Serialize(r) : existing;
                });
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceTracker] SeedRowApproval failed for {tableName}|{rowKey}: {ex.Message}"); }
    }

    private static string? NullIfBlank(string? s) => string.IsNullOrWhiteSpace(s) ? null : s;

    public static void ClearField(string tableName, string rowKey, string header)
    {
        if (BlockManual) return;
        string h = NormHeader(header);
        if (h.Length == 0) return;
        string key = MakeKey(ResolveTableKey(tableName), rowKey);
        if (!Store().ContainsKey(key)) return; // nothing tracked; nothing to remove
        Mutate(tableName, rowKey, r =>
        {
            if (!r.Fields.Remove(h)) return;
            r.RemovedFields.Add(h);
            r.IsDirty = true;
        });
    }

    /// <summary>Moves a row bundle from a temporary client key to its assigned key (e.g. AutoIncrement ID).</summary>
    public static void RemapKey(string tableKey, string oldRowKey, string newRowKey)
    {
        try
        {
            if (BlockAuto || string.Equals(oldRowKey, newRowKey, StringComparison.OrdinalIgnoreCase)) return;
            string tk = ResolveTableKey(tableKey);
            var store = Store();
            RemapPendingHistory(tk, oldRowKey, newRowKey);
            if (!store.TryRemove(MakeKey(tk, oldRowKey), out string? json)) return;
            var rec = Deserialize(json);
            rec.TableKey = tk;
            rec.RowKey = newRowKey;
            rec.IsNewClientKey = true;
            rec.IsDirty = true;
            store.AddOrUpdate(MakeKey(tk, newRowKey), _ => Serialize(rec), (_, existing) =>
            {
                var cur = Deserialize(existing);
                foreach (var kv in rec.Fields) cur.Fields[kv.Key] = kv.Value;
                cur.IsDirty = true;
                cur.IsNewClientKey = true;
                return Serialize(cur);
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProvenanceTracker] RemapKey failed: {ex.Message}");
        }
    }

    // =========================================================================
    // PENDING FIELD-VALUE HISTORY (flushed with provenance rows)
    // =========================================================================

    // Shared via AppDomain data like the main store; entries are JSON strings so no Core type crosses AssemblyLoadContexts.
    private const string HistoryStoreKey = "SKSB_PROVENANCE_HISTORY_V1";

    private static List<(string TableKey, string RowKey, string Json)> HistoryStore()
    {
        if (AppDomain.CurrentDomain.GetData(HistoryStoreKey) is List<(string, string, string)> existing) return existing;
        lock (AppDomain.CurrentDomain)
        {
            if (AppDomain.CurrentDomain.GetData(HistoryStoreKey) is List<(string, string, string)> again) return again;
            var created = new List<(string TableKey, string RowKey, string Json)>();
            AppDomain.CurrentDomain.SetData(HistoryStoreKey, created);
            return created;
        }
    }

    public static void RecordValueChange(string tableName, string rowKey, string fieldKey, string? oldValue, string? newValue, string? changedBy = null, string? via = null)
    {
        if (IsDisabled || string.IsNullOrWhiteSpace(tableName) || string.IsNullOrWhiteSpace(rowKey) || string.IsNullOrWhiteSpace(fieldKey)) return;
        if (string.Equals(oldValue ?? string.Empty, newValue ?? string.Empty, StringComparison.Ordinal)) return;
        string tableKey = ResolveTableKey(tableName);
        var entry = new ProvenanceHistoryEntry
        {
            FieldKey = NormHeader(fieldKey),
            OldValue = oldValue,
            NewValue = newValue,
            ChangedBy = changedBy ?? Integration.Auth.AuthContext.ResolvedUsername ?? string.Empty,
            ChangedAt = DateTimeOffset.UtcNow.ToString("o", CultureInfo.InvariantCulture),
            Via = string.IsNullOrWhiteSpace(via) ? null : via
        };
        var store = HistoryStore();
        lock (store)
        {
            store.Add((tableKey, rowKey, JsonSerializer.Serialize(entry, Json)));
            if (store.Count > 5000) store.RemoveRange(0, store.Count - 5000);
        }
    }

    internal static List<(string TableKey, string RowKey, ProvenanceHistoryEntry Entry)> DrainPendingHistoryForRows(IEnumerable<(string TableKey, string RowKey)> keys)
    {
        var wanted = new HashSet<string>(keys.Select(k => MakeKey(k.TableKey, k.RowKey)), StringComparer.OrdinalIgnoreCase);
        var drained = new List<(string TableKey, string RowKey, ProvenanceHistoryEntry Entry)>();
        var store = HistoryStore();
        lock (store)
        {
            for (int i = 0; i < store.Count;)
            {
                var h = store[i];
                if (!wanted.Contains(MakeKey(h.TableKey, h.RowKey))) { i++; continue; }
                store.RemoveAt(i);
                try
                {
                    var e = JsonSerializer.Deserialize<ProvenanceHistoryEntry>(h.Json, Json);
                    if (e != null) drained.Add((h.TableKey, h.RowKey, e));
                }
                catch (Exception ex) { AppLogger.Warn($"[ProvenanceTracker] Drain history deserialize failed for {h.TableKey}|{h.RowKey}: {ex.Message}"); }
            }
        }
        return drained;
    }

    internal static void RestorePendingHistory(IEnumerable<(string TableKey, string RowKey, ProvenanceHistoryEntry Entry)>? entries)
    {
        if (entries == null) return;
        var store = HistoryStore();
        lock (store) store.InsertRange(0, entries.Select(e => (e.TableKey, e.RowKey, JsonSerializer.Serialize(e.Entry, Json))));
    }

    private static void RemapPendingHistory(string tableKey, string oldRowKey, string newRowKey)
    {
        var store = HistoryStore();
        lock (store)
            for (int i = 0; i < store.Count; i++)
            {
                var h = store[i];
                if (string.Equals(h.TableKey, tableKey, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(h.RowKey, oldRowKey, StringComparison.OrdinalIgnoreCase))
                    store[i] = (h.TableKey, newRowKey, h.Json);
            }
    }

    // =========================================================================
    // READ
    // =========================================================================

    public static bool TryGetRow(string tableName, string rowKey, out RowProvenanceRecord row)
    {
        row = null!;
        try
        {
            if (IsDisabled || string.IsNullOrWhiteSpace(rowKey)) return false;
            if (!Store().TryGetValue(MakeKey(ResolveTableKey(tableName), rowKey), out string? json)) return false;
            row = Deserialize(json);
            return true;
        }
        catch { return false; }
    }

    public static bool TryGetField(string tableName, string rowKey, string header, out FieldProvenanceEntry entry)
    {
        entry = null!;
        if (!TryGetRow(tableName, rowKey, out var row)) return false;
        return row.Fields.TryGetValue(NormHeader(header), out entry!);
    }

    // =========================================================================
    // BULK (server load overlay, save pipeline, sidecars)
    // =========================================================================

    /// <summary>Overlays loaded rows (server / sidecar). Loaded rows keep their own IsDirty flag.</summary>
    public static void LoadBatch(IEnumerable<RowProvenanceRecord>? rows)
    {
        if (rows == null || IsDisabled) return;
        var store = Store();
        foreach (var r in rows)
        {
            if (r == null || string.IsNullOrWhiteSpace(r.TableKey) || string.IsNullOrWhiteSpace(r.RowKey)) continue;
            r.TableKey = ResolveTableKey(r.TableKey);
            store[MakeKey(r.TableKey, r.RowKey)] = Serialize(r);
        }
    }

    public static List<RowProvenanceRecord> GetDirtyRows(IEnumerable<string> tableKeys)
    {
        var wanted = new HashSet<string>(tableKeys.Select(ResolveTableKey), StringComparer.OrdinalIgnoreCase);
        var result = new List<RowProvenanceRecord>();
        foreach (var kv in Store())
        {
            try
            {
                var rec = Deserialize(kv.Value);
                if (rec.IsDirty && wanted.Contains(rec.TableKey)) result.Add(rec);
            }
            catch { }
        }
        return result;
    }

    internal static List<RowProvenanceRecord> GetAllDirtyRows()
    {
        var result = new List<RowProvenanceRecord>();
        foreach (var kv in Store())
        {
            try { var rec = Deserialize(kv.Value); if (rec.IsDirty) result.Add(rec); } catch { }
        }
        return result;
    }

    /// <summary>Drops a row bundle (domain row deleted).</summary>
    public static void Forget(string tableName, string rowKey)
    {
        try { Store().TryRemove(MakeKey(ResolveTableKey(tableName), rowKey), out _); } catch { }
    }

    public static void MarkClean(string tableName, IEnumerable<string> rowKeys)
    {
        string tk = ResolveTableKey(tableName);
        var store = Store();
        foreach (var rk in rowKeys)
        {
            string key = MakeKey(tk, rk);
            if (!store.TryGetValue(key, out string? json)) continue;
            var rec = Deserialize(json);
            rec.IsDirty = false;
            rec.IsNewClientKey = false;
            rec.RemovedFields.Clear();
            store[key] = Serialize(rec);
        }
    }

    public static List<RowProvenanceRecord> ExportTableSnapshot(string tableName)
    {
        string prefix = ResolveTableKey(tableName) + "|";
        var result = new List<RowProvenanceRecord>();
        foreach (var kv in Store())
        {
            if (!kv.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
            try { result.Add(Deserialize(kv.Value)); } catch { }
        }
        return result;
    }

    public static void ImportTableSnapshot(string tableName, IEnumerable<RowProvenanceRecord>? rows, bool replace = false)
    {
        string tk = ResolveTableKey(tableName);
        var store = Store();
        if (replace)
        {
            string prefix = tk + "|";
            foreach (var k in store.Keys.Where(k => k.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)).ToList())
                store.TryRemove(k, out _);
        }
        if (rows == null) return;
        foreach (var r in rows) r.TableKey = tk;
        LoadBatch(rows);
    }
}
