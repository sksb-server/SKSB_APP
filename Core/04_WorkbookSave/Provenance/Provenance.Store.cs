namespace SKSB_App.Core.WorkbookSave.Provenance;

using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Diagnostics;

/// <summary>
/// Local JSON sidecars (%LOCALAPPDATA%\SKSB_App\Data\provenance\) so cell provenance survives Excel restarts for
/// unsaved personal drafts, workbook recovery drafts and offline saves. Never throws into save/load paths.
/// </summary>
public static class ProvenanceStore
{
    private static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = false,
        PropertyNameCaseInsensitive = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    // =========================================================================
    // PATHS
    // =========================================================================

    private static string Safe(string? key)
    {
        var sb = new System.Text.StringBuilder();
        foreach (char ch in key ?? string.Empty)
            if (char.IsLetterOrDigit(ch) || ch == '_' || ch == '-') sb.Append(char.ToLowerInvariant(ch));
        return sb.Length > 0 ? sb.ToString() : "default";
    }

    private static string Dir()
    {
        string dir = Path.Combine(FolderRegistry.Data.GetPath(), "provenance");
        Directory.CreateDirectory(dir);
        return dir;
    }

    public static string GetTableSidecarPath(string tableKey) => Path.Combine(Dir(), $"provenance_{Safe(tableKey)}.json");
    public static string GetDraftSidecarPath(string scopeKey) => Path.Combine(Dir(), $"provenance_draft_{Safe(scopeKey)}.json");

    // =========================================================================
    // IO (all guarded)
    // =========================================================================

    private static void Write(string path, List<RowProvenanceRecord> rows)
    {
        try
        {
            if (rows.Count == 0) { Delete(path); return; }
            string tmp = path + ".tmp";
            File.WriteAllText(tmp, JsonSerializer.Serialize(rows, Json));
            File.Move(tmp, path, overwrite: true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProvenanceStore] Could not write '{Path.GetFileName(path)}': {ex.Message}");
        }
    }

    private static List<RowProvenanceRecord> Read(string path)
    {
        try
        {
            if (!File.Exists(path)) return new();
            return JsonSerializer.Deserialize<List<RowProvenanceRecord>>(File.ReadAllText(path), Json) ?? new();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProvenanceStore] Could not read '{Path.GetFileName(path)}': {ex.Message}");
            return new();
        }
    }

    private static void Delete(string path)
    {
        try { if (File.Exists(path)) File.Delete(path); }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceStore] Could not delete '{Path.GetFileName(path)}': {ex.Message}"); }
    }

    // =========================================================================
    // TABLE SIDECARS (offline saves)
    // =========================================================================

    /// <summary>Persists every table that currently has unsaved (dirty) provenance rows.</summary>
    public static void SaveDirtyTableSidecars()
    {
        try
        {
            foreach (var g in ProvenanceTracker.GetAllDirtyRows().GroupBy(r => r.TableKey, StringComparer.OrdinalIgnoreCase))
                Write(GetTableSidecarPath(g.Key), ProvenanceTracker.ExportTableSnapshot(g.Key));
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceStore] SaveDirtyTableSidecars: {ex.Message}"); }
    }

    /// <summary>Overlays every table sidecar on disk into the live tracker (pending offline data).</summary>
    public static void LoadAndOverlayAllTableSidecars()
    {
        try
        {
            string dir = Dir();
            foreach (var f in Directory.EnumerateFiles(dir, "provenance_*.json"))
            {
                if (Path.GetFileName(f).StartsWith("provenance_draft_", StringComparison.OrdinalIgnoreCase)) continue;
                ProvenanceTracker.LoadBatch(Read(f));
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceStore] LoadAndOverlayAllTableSidecars: {ex.Message}"); }
    }

    /// <summary>Overlays one table's sidecar (pending offline provenance) into the live tracker.</summary>
    public static void LoadAndOverlayTableSidecar(string tableKey)
    {
        try { ProvenanceTracker.LoadBatch(Read(GetTableSidecarPath(tableKey))); }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceStore] LoadAndOverlayTableSidecar '{tableKey}': {ex.Message}"); }
    }

    public static void ClearTableSidecar(string tableKey) { try { Delete(GetTableSidecarPath(tableKey)); } catch { } }

    // =========================================================================
    // DRAFT SIDECARS (personal drafts / workbook recovery drafts)
    // =========================================================================

    public static void SaveDraftSidecar(string scopeKey)
    {
        try { Write(GetDraftSidecarPath(scopeKey), ProvenanceTracker.GetAllDirtyRows()); }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceStore] SaveDraftSidecar '{scopeKey}': {ex.Message}"); }
    }

    public static void LoadAndOverlayDraftSidecar(string scopeKey)
    {
        try { ProvenanceTracker.LoadBatch(Read(GetDraftSidecarPath(scopeKey))); }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceStore] LoadAndOverlayDraftSidecar '{scopeKey}': {ex.Message}"); }
    }

    public static void ClearDraftSidecar(string scopeKey) { try { Delete(GetDraftSidecarPath(scopeKey)); } catch { } }
}
