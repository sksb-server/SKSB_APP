namespace SKSB_App.Core.WorkbookSave.Storage;

using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Diagnostics;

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
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[PersonalDraftStore] Could not save personal drafts for {typeof(T).Name}: {ex.Message}");
            try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
        }
    }

    public static void Clear<T>()
    {
        try
        {
            string path = GetDraftPath<T>();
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
}
