namespace SKSB_App.Core.WorkbookSave.Storage;

using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.WorkbookSave.Provenance;

/// <summary>
/// Personal, uncommitted local Draft records per type
/// (<c>%LOCALAPPDATA%\SKSB_App\Data\&lt;type&gt;_PersonalDrafts.json</c>). Never uploaded to PostgreSQL.
/// </summary>
public static class PersonalDraftStore
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = false,
        PropertyNameCaseInsensitive = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    // =========================================================================
    // 1. FILE MANAGEMENT
    // =========================================================================
    private static string ResolveTypeName(Type type)
    {
        if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(List<>))
            return type.GetGenericArguments()[0].Name;
        if (type.IsArray)
            return type.GetElementType()?.Name ?? "Object";
        return type.Name;
    }

    public static string GetDraftPath<T>() =>
        FolderRegistry.Data.GetFilePath($"{ResolveTypeName(typeof(T)).ToLowerInvariant()}_PersonalDrafts.json");

    /// <summary>Returns the count of persisted personal local Drafts for contract type <typeparamref name="T"/> (0 if none).</summary>
    public static int CountForContract<T>()
    {
        try
        {
            string path = GetDraftPath<T>();
            if (!File.Exists(path)) return 0;
            using var doc = JsonDocument.Parse(File.ReadAllText(path));
            return doc.RootElement.ValueKind == JsonValueKind.Array ? doc.RootElement.GetArrayLength() : 0;
        }
        catch { return 0; }
    }

    // =========================================================================
    // 2. LOAD / SAVE / CLEAR
    // =========================================================================
    public static List<T> Load<T>()
    {
        try
        {
            string path = GetDraftPath<T>();
            if (!File.Exists(path)) return new List<T>();
            ProvenanceStore.LoadAndOverlayDraftSidecar(typeof(T).Name);
            return JsonSerializer.Deserialize<List<T>>(File.ReadAllText(path), JsonOptions) ?? new List<T>();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[PersonalDraftStore] Could not read personal drafts for {typeof(T).Name}: {ex.Message}");
            return new List<T>();
        }
    }

    public static void Save<T>(IEnumerable<T>? rows)
    {
        var list = rows?.ToList();
        if (list == null || list.Count == 0)
        {
            Clear<T>();
            return;
        }

        string path = GetDraftPath<T>();
        string tmp = path + ".tmp";
        try
        {
            File.WriteAllText(tmp, JsonSerializer.Serialize(list, JsonOptions));
            File.Move(tmp, path, overwrite: true);
            ProvenanceStore.SaveDraftSidecar(typeof(T).Name);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[PersonalDraftStore] Could not save personal drafts for {typeof(T).Name}: {ex.Message}");
            try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
        }
    }

    /// <summary>
    /// Splits <paramref name="rows"/> with <paramref name="isDraft"/> (which may also promote non-draft rows) and
    /// persists the drafts via <see cref="Save{T}"/> (an empty draft list clears the store).
    /// </summary>
    public static (List<T> Committed, List<T> Drafts) PartitionAndPersist<T>(IEnumerable<T>? rows, Func<T, bool> isDraft)
    {
        var (committed, drafts) = Partition(rows, isDraft);
        Save(drafts);
        return (committed, drafts);
    }

    /// <summary>Scoped (named) variant of <see cref="PartitionAndPersist{T}"/>.</summary>
    public static (List<T> Committed, List<T> Drafts) PartitionAndPersistNamed<T>(string scopeKey, IEnumerable<T>? rows, Func<T, bool> isDraft)
    {
        var (committed, drafts) = Partition(rows, isDraft);
        SaveNamed(scopeKey, drafts);
        return (committed, drafts);
    }

    private static (List<T> Committed, List<T> Drafts) Partition<T>(IEnumerable<T>? rows, Func<T, bool> isDraft)
    {
        var committed = new List<T>();
        var drafts = new List<T>();
        foreach (var r in rows ?? Enumerable.Empty<T>())
            (isDraft(r) ? drafts : committed).Add(r);
        return (committed, drafts);
    }

    public static void Clear<T>()
    {
        try
        {
            string path = GetDraftPath<T>();
            ProvenanceStore.ClearDraftSidecar(typeof(T).Name);
            if (File.Exists(path))
            {
                File.Delete(path);
                AppLogger.Info($"[PersonalDraftStore] Cleared personal drafts '{Path.GetFileName(path)}'.");
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[PersonalDraftStore] Could not clear personal drafts for {typeof(T).Name}: {ex.Message}");
        }
    }

    // =========================================================================
    // 3. SCOPED (NAMED) DRAFTS — e.g. child-table Required-File drafts
    // =========================================================================
    public static string GetNamedDraftPath(string scopeKey)
    {
        var sb = new System.Text.StringBuilder();
        foreach (char ch in scopeKey ?? string.Empty)
            if (char.IsLetterOrDigit(ch) || ch == '_' || ch == '-') sb.Append(char.ToLowerInvariant(ch));
        string safeScope = sb.Length > 0 ? sb.ToString() : "default";
        return FolderRegistry.Data.GetFilePath($"{safeScope}_PersonalDrafts.json");
    }

    public static int CountNamed(string scopeKey)
    {
        try
        {
            string path = GetNamedDraftPath(scopeKey);
            if (!File.Exists(path)) return 0;
            using var doc = JsonDocument.Parse(File.ReadAllText(path));
            return doc.RootElement.ValueKind == JsonValueKind.Array ? doc.RootElement.GetArrayLength() : 0;
        }
        catch { return 0; }
    }

    public static List<T> LoadNamed<T>(string scopeKey)
    {
        try
        {
            string path = GetNamedDraftPath(scopeKey);
            if (!File.Exists(path)) return new List<T>();
            ProvenanceStore.LoadAndOverlayDraftSidecar(scopeKey);
            return JsonSerializer.Deserialize<List<T>>(File.ReadAllText(path), JsonOptions) ?? new List<T>();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[PersonalDraftStore] Could not read personal drafts '{scopeKey}': {ex.Message}");
            return new List<T>();
        }
    }

    public static void SaveNamed<T>(string scopeKey, IEnumerable<T>? rows)
    {
        var list = rows?.ToList();
        if (list == null || list.Count == 0)
        {
            ClearNamed(scopeKey);
            return;
        }

        string path = GetNamedDraftPath(scopeKey);
        string tmp = path + ".tmp";
        try
        {
            File.WriteAllText(tmp, JsonSerializer.Serialize(list, JsonOptions));
            File.Move(tmp, path, overwrite: true);
            ProvenanceStore.SaveDraftSidecar(scopeKey);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[PersonalDraftStore] Could not save personal drafts '{scopeKey}': {ex.Message}");
            try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
        }
    }

    public static void ClearNamed(string scopeKey)
    {
        try
        {
            string path = GetNamedDraftPath(scopeKey);
            ProvenanceStore.ClearDraftSidecar(scopeKey);
            if (File.Exists(path))
            {
                File.Delete(path);
                AppLogger.Info($"[PersonalDraftStore] Cleared personal drafts '{Path.GetFileName(path)}'.");
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[PersonalDraftStore] Could not clear personal drafts '{scopeKey}': {ex.Message}");
        }
    }
}
