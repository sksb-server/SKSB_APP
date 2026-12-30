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
            string json = Http.GetStringAsync(InternalEndpoints.UpgradeUrlIfTrusted(UpdateVersionUrl), cts.Token).GetAwaiter().GetResult();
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
            string json = Http.GetStringAsync(InternalEndpoints.UpgradeUrlIfTrusted(UpdateReleaseNotesUrl), cts.Token).GetAwaiter().GetResult();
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
        bool registeredIsUpdater = !string.IsNullOrWhiteSpace(_registeredLauncherPath)
            && Path.GetFileName(_registeredLauncherPath).Equals("SKSB_App_Update.exe", StringComparison.OrdinalIgnoreCase);
        var candidates = new List<string?> { registeredIsUpdater ? null : _registeredLauncherPath };
        string? appDir = null;
        try { appDir = FolderRegistry.SKSB_App.GetPath(); } catch { }
        try { candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "SKSB_App.exe")); } catch { }
        try { candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory), "SKSB_App.exe")); } catch { }
        if (appDir != null) candidates.Add(Path.Combine(appDir, "SKSB_App.exe"));
        try { candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads", "SKSB_App.exe")); } catch { }
        try { candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "SKSB_App.exe")); } catch { }
        if (registeredIsUpdater) candidates.Add(_registeredLauncherPath);
        if (appDir != null) candidates.Add(Path.Combine(appDir, "SKSB_App_Update.exe"));

        foreach (var c in candidates)
        {
            try { if (!string.IsNullOrWhiteSpace(c) && File.Exists(c)) return c; } catch { }
        }
        return null;
    }

    /// <summary>True when any Excel process owns a visible main window. Never throws.</summary>
    public static bool HasVisibleExcelWindows()
    {
        bool any = false;
        Process[] procs;
        try { procs = Process.GetProcessesByName("excel"); }
        catch { return false; }
        foreach (var p in procs)
        {
            try
            {
                p.Refresh();
                if (p.MainWindowHandle != IntPtr.Zero) any = true;
            }
            catch { }
            finally { p.Dispose(); }
        }
        return any;
    }

    public static bool TryLaunchUpdater(out string? errorMessage, bool silent = false)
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
            if (Path.GetFileName(path).Equals("SKSB_App_Update.exe", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    string dir = Path.GetDirectoryName(path) ?? "";
                    string copy = Path.Combine(dir, "SKSB_App.exe");
                    File.Copy(path, copy, overwrite: true);
                    path = copy;
                }
                catch (Exception copyEx)
                {
                    AppLogger.Warn($"[ClientVersionGuard] Could not copy updater to SKSB_App.exe, launching original: {copyEx.Message}");
                }
            }
            var psi = new ProcessStartInfo(path) { UseShellExecute = true };
            if (silent) psi.Arguments = "--silent";
            Process.Start(psi);
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClientVersionGuard] Failed to launch updater '{path}': {ex.Message}");
            errorMessage = ex.Message;
            return false;
        }
    }

    private const string UpdatePromptMutexName = @"Local\SKSB_UpdatePromptOpen";

    private static string LastPromptedUpdatePath() => Path.Combine(FolderRegistry.SKSB_App.GetPath(), "last_prompted_update.txt");

    private static string AutoUpdateSilentlyPath() => Path.Combine(FolderRegistry.SKSB_App.GetPath(), "auto_update_silently.txt");

    public static bool IsAutoUpdateSilentlyEnabled()
    {
        try
        {
            string path = AutoUpdateSilentlyPath();
            if (!File.Exists(path)) return false;
            string s = File.ReadAllText(path).Trim();
            return s == "1" || s.Equals("true", StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }

    public static void SetAutoUpdateSilentlyEnabled(bool enabled)
    {
        try
        {
            string path = AutoUpdateSilentlyPath();
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, enabled ? "1" : "0");
        }
        catch (Exception ex) { AppLogger.Warn($"[ClientVersionGuard] Could not persist auto-update preference: {ex.Message}"); }
    }

    public static bool IsUpdateDismissedToday(string version)
    {
        try
        {
            string v = (version ?? "").Trim().TrimStart('v', 'V');
            string path = LastPromptedUpdatePath();
            if (v.Length == 0 || !File.Exists(path)) return false;
            string[] parts = File.ReadAllText(path).Trim().Split('|');
            if (parts.Length != 2) return false;
            return string.Equals(parts[0].Trim().TrimStart('v', 'V'), v, StringComparison.OrdinalIgnoreCase)
                && parts[1].Trim() == DateTime.Today.ToString("yyyy-MM-dd");
        }
        catch { return false; }
    }

    public static void MarkUpdateDismissedToday(string version)
    {
        try
        {
            string v = (version ?? "").Trim().TrimStart('v', 'V');
            if (v.Length == 0) return;
            string path = LastPromptedUpdatePath();
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, $"{v}|{DateTime.Today:yyyy-MM-dd}");
        }
        catch (Exception ex) { AppLogger.Warn($"[ClientVersionGuard] Could not persist update dismissal: {ex.Message}"); }
    }

    /// <summary>
    /// Shows the unified update dialog. Returns true only when the updater was launched.
    /// A cross-process mutex prevents Portal and Excel from showing two prompts at once.
    /// </summary>
    public static bool ShowUpdateDialog(string localVersion, string latestVersion, bool isRequired, bool fromManualCheck = false, IWin32Window? owner = null)
    {
        string latest = (latestVersion ?? "").Trim().TrimStart('v', 'V');
        if (latest.Length == 0) return false;
        if (!fromManualCheck && IsUpdateDismissedToday(latest)) return false;

        using var mutex = new Mutex(false, UpdatePromptMutexName);
        bool acquired;
        try { acquired = mutex.WaitOne(0); }
        catch (AbandonedMutexException) { acquired = true; }
        if (!acquired) return false;

        try
        {
            using var dlg = new UpdateAvailableDialog(localVersion, latest, isRequired, ownerVisible: owner != null);
            DialogResult result;
            if (owner == null)
            {
                dlg.StartPosition = FormStartPosition.CenterScreen;
                dlg.ShowInTaskbar = true;
                dlg.TopMost = false;
                result = dlg.ShowDialog();
            }
            else result = dlg.ShowDialog(owner);

            if (result == DialogResult.OK)
            {
                if (TryLaunchUpdater(out string? err)) return true;
                MessageBox.Show(err ?? Loc.T("update.err.launcherNotFound"), dlg.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (!fromManualCheck) MarkUpdateDismissedToday(latest);
            return false;
        }
        finally
        {
            try { mutex.ReleaseMutex(); } catch { }
        }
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
