namespace SKSB_App.Portal;

#if !DEBUG
using System.Security.Cryptography;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Diagnostics;
#endif

/// <summary>
/// Keeps the user-facing <c>SKSB_App.exe</c> launcher current: the release package bundles the newest launcher as
/// <c>SKSB_App_Update.exe</c>, and this class copies it over every known <c>SKSB_App.exe</c> in the background.
/// Completely non-fatal and a no-op in Debug builds.
/// </summary>
static class LauncherSelfUpdater
{
    public static void RunInBackground(string? launcherPathArg, string? runningLauncherPath)
    {
#if !DEBUG
        Task.Run(() =>
        {
            try { Run(launcherPathArg, runningLauncherPath); }
            catch (Exception ex) { SafeWarn($"[LauncherSelfUpdater] Failed: {ex.Message}"); }
        });
#endif
    }

#if !DEBUG
    private const string LauncherFileName = "SKSB_App.exe";
    private const string UpdateFileName = "SKSB_App_Update.exe";

    private static void SafeWarn(string message)
    {
        try { AppLogger.Warn(message); } catch { }
    }

    private static void Run(string? launcherPathArg, string? runningLauncherPath)
    {
        string? source = LocateSource();
        if (source == null) return;

        var targets = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void Add(string? path)
        {
            if (string.IsNullOrWhiteSpace(path)) return;
            try
            {
                string full = Path.GetFullPath(path);
                if (string.Equals(full, source, StringComparison.OrdinalIgnoreCase)) return;
                if (!File.Exists(full)) return;
                if (seen.Add(full)) targets.Add(full);
            }
            catch { }
        }

        Add(launcherPathArg);
        Add(runningLauncherPath);

        string?[] folders =
        [
            SafeFolder(() => Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)),
            SafeFolder(() => Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory)),
            SafeFolder(() => FolderRegistry.SKSB_App.GetPath()),
            SafeFolder(() => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads")),
            SafeFolder(() => Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments))
        ];
        foreach (string? folder in folders)
        {
            if (!string.IsNullOrWhiteSpace(folder)) Add(Path.Combine(folder, LauncherFileName));
        }

        if (targets.Count == 0) return;

        string sourceHash = Hash(source);
        foreach (string target in targets)
        {
            try
            {
                if (string.Equals(Hash(target), sourceHash, StringComparison.OrdinalIgnoreCase)) continue;
                CopyWithRetry(source, target);
                AppLogger.Info($"[LauncherSelfUpdater] Updated launcher: {target}");
            }
            catch (Exception ex)
            {
                SafeWarn($"[LauncherSelfUpdater] Could not update '{target}': {ex.Message}");
            }
        }
    }

    private static string? SafeFolder(Func<string?> get)
    {
        try { return get(); } catch { return null; }
    }

    private static string? LocateSource()
    {
        string?[] candidates =
        [
            SafeFolder(() => Path.Combine(FolderRegistry.SKSB_App.GetPath(), UpdateFileName)),
            Path.Combine(AppContext.BaseDirectory, UpdateFileName)
        ];
        foreach (string? c in candidates)
        {
            if (string.IsNullOrWhiteSpace(c)) continue;
            try
            {
                string full = Path.GetFullPath(c);
                if (File.Exists(full)) return full;
            }
            catch { }
        }
        return null;
    }

    private static string Hash(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return Convert.ToHexString(SHA256.HashData(fs));
    }

    private static void CopyWithRetry(string source, string target)
    {
        for (int attempt = 1; ; attempt++)
        {
            try
            {
                File.Copy(source, target, overwrite: true);
                return;
            }
            catch (Exception) when (attempt < 10)
            {
                Thread.Sleep(500); // an exiting SKSB_App.exe still holds its file lock
            }
        }
    }
#endif
}
