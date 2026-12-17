namespace SKSB_App.Core.Integration.Database;

using Npgsql;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Localization;
using System.Diagnostics;
using System.Text.Json;
using System.Windows.Forms;

public enum VersionGateStatus { UpToDate, UpdateAvailable, UpdateRequired }

public sealed record VersionCheckResult(
    VersionGateStatus Status,
    string LocalVersion,
    string? LatestVersion,
    string? MinCompatibleVersion,
    string Reason);

/// <summary>
/// Two-tier client version gate: <c>latest_version</c> from the update server (HTTP) and
/// <c>min_compatible_version</c> from PostgreSQL <c>app.settings</c>.
/// </summary>
public static class ClientVersionGuard
{
    public const string UpdateVersionUrl = "http://192.168.30.20:5000/api/update/version";
    public const string UpdateReleaseNotesUrl = "http://192.168.30.20:5000/api/update/release-notes";
    private const int TimeoutSeconds = 3;

    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(TimeoutSeconds) };
    private static string? _registeredLauncherPath;

    public static void RegisterLauncherPath(string? path)
    {
        if (!string.IsNullOrWhiteSpace(path)) _registeredLauncherPath = path;
    }

    public static string GetLocalVersion()
    {
        try
        {
            var dirs = new List<string>();
            try { dirs.Add(FolderRegistry.SKSB_App.GetPath()); } catch { }
            dirs.Add(AppContext.BaseDirectory);
            foreach (var dir in dirs)
            {
                string file = Path.Combine(dir, "version.json");
                if (!File.Exists(file)) continue;
                using var doc = JsonDocument.Parse(File.ReadAllText(file));
                if (doc.RootElement.TryGetProperty("version", out var v) && v.ValueKind == JsonValueKind.String)
                {
                    string? s = v.GetString();
                    if (!string.IsNullOrWhiteSpace(s)) return s.Trim();
                }
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ClientVersionGuard] Could not read local version: {ex.Message}"); }
        return "0.0.0";
    }

    public static bool IsNewerVersion(string remote, string local)
    {
        try
        {
            return Version.Parse(remote.Trim().TrimStart('v', 'V')) > Version.Parse(local.Trim().TrimStart('v', 'V'));
        }
        catch { return false; }
    }

    public static string? ReadMinCompatibleVersion(NpgsqlConnection? existingConn)
    {
        const string sql = "SELECT setting_value FROM app.settings WHERE setting_key = 'min_compatible_version' LIMIT 1;";
        try
        {
            if (existingConn != null)
            {
                using var cmd = new NpgsqlCommand(sql, existingConn) { CommandTimeout = TimeoutSeconds };
                return NormalizeVersion(cmd.ExecuteScalar() as string);
            }

            var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.DefaultConnectionString)
            {
                Timeout = TimeoutSeconds,
                CommandTimeout = TimeoutSeconds,
                Pooling = false
            };
            using var conn = new NpgsqlConnection(csb.ConnectionString);
            conn.Open();
            using var cmd2 = new NpgsqlCommand(sql, conn);
            return NormalizeVersion(cmd2.ExecuteScalar() as string);
        }
        catch (Exception ex)
        {
            // Missing schema/table/row or unreachable server: treat as "no minimum configured".
            AppLogger.Warn($"[ClientVersionGuard] min_compatible_version unavailable: {ex.Message}");
            return null;
        }
    }

    private static string? NormalizeVersion(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();

    public static string? FetchRemoteLatestVersion()
    {
        try
        {
            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(TimeoutSeconds));
            string json = Http.GetStringAsync(UpdateVersionUrl, cts.Token).GetAwaiter().GetResult();
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.TryGetProperty("version", out var v) && v.ValueKind == JsonValueKind.String)
                return NormalizeVersion(v.GetString());
        }
        catch (Exception ex) { AppLogger.Warn($"[ClientVersionGuard] Latest version unavailable: {ex.Message}"); }
        return null;
    }

    /// <summary>Returns the raw release-notes JSON from the update server, or null on any failure.</summary>
    public static string? FetchRemoteReleaseNotesJson()
    {
        try
        {
            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(TimeoutSeconds));
            string json = Http.GetStringAsync(UpdateReleaseNotesUrl, cts.Token).GetAwaiter().GetResult();
            return string.IsNullOrWhiteSpace(json) ? null : json;
        }
        catch (Exception ex) { AppLogger.Warn($"[ClientVersionGuard] Release notes unavailable: {ex.Message}"); }
        return null;
    }

    public static VersionCheckResult CheckForOnlineTransition(NpgsqlConnection? existingConn = null)
    {
#if DEBUG
        return new VersionCheckResult(VersionGateStatus.UpToDate, GetLocalVersion(), null, null, string.Empty);
#else
        string local = GetLocalVersion();
        string? minCompat = ReadMinCompatibleVersion(existingConn);
        string? latest = FetchRemoteLatestVersion();

        if (minCompat != null && IsNewerVersion(minCompat, local))
            return new VersionCheckResult(VersionGateStatus.UpdateRequired, local, latest, minCompat,
                $"Client v{local} is below the minimum compatible version v{minCompat}. Update required.");
        if (latest != null && IsNewerVersion(latest, local))
            return new VersionCheckResult(VersionGateStatus.UpdateRequired, local, latest, minCompat,
                $"A newer version (v{latest}) is available; v{local} cannot go online. Update required.");
        return new VersionCheckResult(VersionGateStatus.UpToDate, local, latest, minCompat, string.Empty);
#endif
    }

    public static VersionCheckResult CheckBeforeMidEditCommit()
    {
#if DEBUG
        return new VersionCheckResult(VersionGateStatus.UpToDate, GetLocalVersion(), null, null, string.Empty);
#else
        string local = GetLocalVersion();
        string? minCompat = ReadMinCompatibleVersion(null);
        string? latest = FetchRemoteLatestVersion();

        if (minCompat != null && IsNewerVersion(minCompat, local))
            return new VersionCheckResult(VersionGateStatus.UpdateRequired, local, latest, minCompat,
                $"Client v{local} is below the minimum compatible version v{minCompat}.");
        if (latest != null && IsNewerVersion(latest, local))
            return new VersionCheckResult(VersionGateStatus.UpdateAvailable, local, latest, minCompat,
                $"A newer version (v{latest}) is available.");
        return new VersionCheckResult(VersionGateStatus.UpToDate, local, latest, minCompat, string.Empty);
#endif
    }

    public static string? TryFindLauncherExe()
    {
        var candidates = new List<string?> { _registeredLauncherPath };
        string? appDir = null;
        try { appDir = FolderRegistry.SKSB_App.GetPath(); } catch { }
        try { candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "SKSB_App.exe")); } catch { }
        try { candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory), "SKSB_App.exe")); } catch { }
        if (appDir != null) candidates.Add(Path.Combine(appDir, "SKSB_App.exe"));
        try { candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads", "SKSB_App.exe")); } catch { }
        try { candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SKSB_App.exe")); } catch { }
        if (appDir != null) candidates.Add(Path.Combine(appDir, "SKSB_App_Update.exe"));

        foreach (var c in candidates)
        {
            try { if (!string.IsNullOrWhiteSpace(c) && File.Exists(c)) return c; } catch { }
        }
        return null;
    }

    public static bool TryLaunchUpdater(out string? errorMessage)
    {
        errorMessage = null;
        string? path = TryFindLauncherExe();
        if (path == null)
        {
            errorMessage = Loc.T("update.err.launcherNotFound");
            return false;
        }
        try
        {
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClientVersionGuard] Failed to launch updater '{path}': {ex.Message}");
            errorMessage = ex.Message;
            return false;
        }
    }

    public static bool ShowUpdateRequiredDialog(string title, string heading, string body, bool allowStayOffline = true)
    {
        var launch = new TaskDialogButton(Loc.T("update.btn.launchUpdater"));
        var secondary = new TaskDialogButton(allowStayOffline ? Loc.T("update.btn.stayOffline") : Loc.T("update.btn.close"));
        var page = new TaskDialogPage
        {
            Caption = title,
            Heading = heading,
            Text = body,
            Icon = TaskDialogIcon.Information,
            AllowCancel = true,
            Buttons = { launch, secondary },
            DefaultButton = launch
        };

        var result = TaskDialog.ShowDialog(page);
        if (result != launch) return false;

        if (TryLaunchUpdater(out string? err)) return true;
        MessageBox.Show(err ?? Loc.T("update.err.launcherNotFound"), title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        return false;
    }

    public static bool ShowBreakingMidEditSaveDialog(string localVersion, string requiredVersion)
    {
        var save = new TaskDialogButton(Loc.T("update.btn.saveLocallyAndUpdate"));
        var cancel = new TaskDialogButton(Loc.T("update.btn.cancel"));
        var page = new TaskDialogPage
        {
            Caption = Loc.T("save.update.breakingTitle"),
            Heading = Loc.T("save.update.breakingHeading", requiredVersion),
            Text = Loc.T("save.update.breakingBody", localVersion, requiredVersion),
            Icon = TaskDialogIcon.Warning,
            AllowCancel = true,
            Buttons = { save, cancel },
            DefaultButton = save
        };
        return TaskDialog.ShowDialog(page) == save;
    }
}
