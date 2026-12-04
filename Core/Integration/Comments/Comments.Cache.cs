namespace SKSB_App.Core.Integration.Comments;

using System.Text.Json;
using SKSB_App.Core.Bootstrap.Storage;

/// <summary>Offline JSON cache of manager comments (<c>comments_{key}_cache.json</c>). Never throws.</summary>
public static class CommentsCache
{
    private static readonly object _ioLock = new();
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

    private static string PathFor(string managerKey)
    {
        string key = (managerKey ?? string.Empty).Trim().ToLowerInvariant();
#if DEBUG
        return FolderRegistry.Data.GetFilePath($"comments_{key}_debug_cache.json");
#else
        return FolderRegistry.Data.GetFilePath($"comments_{key}_cache.json");
#endif
    }

    public static void Save(string managerKey, List<ManagerComment> comments)
    {
        try
        {
            var env = new CachedCommentsEnvelope
            {
                ManagerKey = managerKey,
                CachedAtUtc = DateTime.UtcNow,
                Comments = comments ?? new()
            };
            string json = JsonSerializer.Serialize(env, _json);
            lock (_ioLock)
            {
                string path = PathFor(managerKey);
                string tmp = path + ".tmp";
                File.WriteAllText(tmp, json);
                File.Move(tmp, path, overwrite: true);
            }
        }
        catch { /* cache is best-effort */ }
    }

    public static CachedCommentsEnvelope? Load(string managerKey)
    {
        try
        {
            lock (_ioLock)
            {
                string path = PathFor(managerKey);
                if (!File.Exists(path)) return null;
                return JsonSerializer.Deserialize<CachedCommentsEnvelope>(File.ReadAllText(path), _json);
            }
        }
        catch { return null; }
    }
}
