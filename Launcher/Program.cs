namespace SKSB_App.Launcher;

using System.Diagnostics;
using System.IO.Compression;
using System.Text.Json;
using System.Text.Json.Serialization;
using Microsoft.Win32;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.BugReport;
using SKSB_App.Core.WorkbookSave.Entry;

public class LauncherPackageManifest
{
    [JsonPropertyName("version")]
    public string Version { get; set; } = "1.0.0";

    [JsonPropertyName("lastUpdatedUtc")]
    public DateTime LastUpdatedUtc { get; set; } = DateTime.UtcNow;

    [JsonPropertyName("environment")]
    public string Environment { get; set; } = "Production";
}

static class Program
{
    private static string ServerHost => InternalEndpoints.SksbServerBaseUrl(ServerIp);
    // Long overall timeout for package downloads; the cheap version check uses its own short CTS.
    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromMinutes(5) };
    private static readonly TimeSpan VersionCheckTimeout = TimeSpan.FromSeconds(10);
    private static readonly string LogFilePath = Path.Combine(FolderRegistry.Data.GetPath(), "Launcher.log");

    private const string ServerOfflinePrefix = "SERVER OFFLINE";

    /// <summary>True when the exception means the server could not be reached (refused, DNS, timeout).</summary>
    private static bool IsServerUnreachable(Exception ex)
    {
        for (Exception? e = ex; e != null; e = e.InnerException)
        {
            if (e is System.Net.Sockets.SocketException or TimeoutException or TaskCanceledException) return true;
            if (e is HttpRequestException h && h.StatusCode == null) return true;
        }
        return false;
    }

    private static string DescribeServerError(Exception ex)
    {
        if (!IsServerUnreachable(ex)) return ex.Message;
        var (_, body) = NetworkDiagnostics.FormatEnglish();
        return $"{ServerOfflinePrefix}: {body}\n\nDetails: {ex.Message}";
    }

    private static void LogLauncher(string message)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(LogFilePath)!);
            File.AppendAllText(LogFilePath, $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}{System.Environment.NewLine}");
        }
        catch { }
    }

    private static readonly string RootPath = FolderRegistry.SKSB_App.GetPath();
    private static readonly string TemplatesFolder = FolderRegistry.Templates.GetPath();
    private static readonly string AddInsFolder = FolderRegistry.AddIns.GetPath();
    private static readonly string VersionFilePath = Path.Combine(RootPath, "version.json");
    private static readonly string PortalExePath = Path.Combine(RootPath, "Portal.exe");

    private const string LauncherMutexName = "Global\\SKSB_App_SingleGateway_Mutex";

    [STAThread]
    static void Main(string[] args)
    {
        bool silent = args.Any(a => string.Equals(a, "--silent", StringComparison.OrdinalIgnoreCase));

        // 1. Guard against duplicate running launcher processes
        using var mutex = new Mutex(true, LauncherMutexName, out bool isInitialInstance);
        if (!isInitialInstance) return;

        if (silent)
        {
            try { RunSilentUpdateAsync().GetAwaiter().GetResult(); }
            catch (Exception ex) { LogLauncher($"[Silent] Fatal: {ex}"); }
            return;
        }

        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        AutoBugReporter.InstallForLauncher();

        try
        {
            var startupForm = new InstallationProgressForm();
            startupForm.Shown += async (s, e) =>
            {
                try
                {
                    await RunStartupAsync(startupForm);
                }
                catch (OperationCanceledException)
                {
                    // User closed the startup prompt.
                }
                catch (Exception ex)
                {
                    LogLauncher($"[Startup] Fatal: {ex}");
                    AutoBugReporter.ReportException("LauncherFatal", ex, waitBriefly: false);
                    MessageBox.Show(
                        startupForm,
                        $"Fatal startup failure in SKSB_App:\n\n{ex.Message}",
                        "Gateway Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                }
                finally
                {
                    startupForm.Close();
                }
            };
            Application.Run(startupForm);
        }
        catch (Exception ex)
        {
            AutoBugReporter.ReportException("LauncherFatal", ex, waitBriefly: false);
            MessageBox.Show(
                $"Fatal startup failure in SKSB_App:\n\n{ex.Message}",
                "Gateway Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
    }

    // =========================================================================
    // STARTUP PIPELINE
    // =========================================================================
    private const string ServerIp = "192.168.30.20";

    private sealed class InstallServerOfflineException(string message) : Exception(message);

    private static void Log(InstallationProgressForm? form, string message)
    {
        form?.AppendLog(message);
        LogLauncher(message);
    }

    /// <summary>
    /// Headless background update (--silent): no UI, never kills Excel/Portal unless an update is
    /// actually going to be applied with no visible Excel windows. Always leaves Portal running.
    /// </summary>
    private static async Task RunSilentUpdateAsync()
    {
        Log(null, "[Silent] Background update started.");
        EnsureDirectoryHierarchy();
        EnsureWindowsStartupRegistration();
        EnsureExcelTrustedLocation();
        RemoveLegacyPhotoReportAddInRegistration();

        bool portalExists = File.Exists(PortalExePath);
        bool versionExists = File.Exists(VersionFilePath);
        bool isFirstInstall = !portalExists || !versionExists;
        if (isFirstInstall)
        {
            Log(null, $"[Silent] Install incomplete (portalExists={portalExists}, versionExists={versionExists}); silent mode only updates existing installs. Exiting.");
            return;
        }

        var localVersion = ReadVersionManifest();
        string localVer = localVersion?.Version ?? "unknown";

        LauncherPackageManifest? remoteVersion;
        try
        {
            using var cts = new CancellationTokenSource(VersionCheckTimeout);
            string manifestJson = await Http.GetStringAsync($"{ServerHost}/api/update/version", cts.Token);
            remoteVersion = JsonSerializer.Deserialize<LauncherPackageManifest>(manifestJson, new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            });
        }
        catch (Exception ex)
        {
            Log(null, $"[Silent] Version check failed ({(IsServerUnreachable(ex) ? "server offline" : "error")}): {ex.Message}");
            return;
        }

        if (remoteVersion == null || localVersion == null || !IsNewerVersion(remoteVersion.Version, localVersion.Version))
        {
            Log(null, $"[Silent] Up to date (v{localVer}).");
            return;
        }

        bool killedPortal = false;
        try
        {
            Log(null, $"[Silent] Updating v{localVer} -> v{remoteVersion.Version}...");
            var (applied, err) = await DownloadAndExtractFromServerAsync(null, () =>
            {
                int visibleCount = 0;
                var hidden = new List<Process>();
                foreach (var p in Process.GetProcessesByName("excel"))
                {
                    bool isVisible = false;
                    try { p.Refresh(); isVisible = p.MainWindowHandle != IntPtr.Zero; } catch { }
                    if (isVisible) { visibleCount++; p.Dispose(); } else hidden.Add(p);
                }
                if (visibleCount > 0)
                {
                    foreach (var p in hidden) p.Dispose();
                    Log(null, $"[Silent] Update to v{remoteVersion.Version} deferred: {visibleCount} Excel window(s) opened during download.");
                    return false;
                }

                foreach (var p in hidden)
                {
                    try { p.Kill(); p.WaitForExit(2000); } catch { }
                    finally { p.Dispose(); }
                }

                killedPortal = true;
                KillExistingProcesses();
                return true;
            });

            if (applied)
            {
                WriteVersionManifest(remoteVersion);
                Log(null, $"[Silent] Update to v{remoteVersion.Version} applied successfully.");
            }
            else if (err != "ABORTED_BEFORE_DISPATCH")
            {
                Log(null, $"[Silent] Update to v{remoteVersion.Version} failed: {err}");
            }
        }
        catch (Exception ex)
        {
            LogLauncher($"[Silent] Update exception: {ex}");
        }
        finally
        {
            if (killedPortal)
            {
                try { EnsureReportGeneratorAutoOpenRegistration(); }
                catch (Exception ex) { LogLauncher($"[Silent] Auto-open registration failed: {ex.Message}"); }
                try { LaunchOperationsPortal(background: true); }
                catch (Exception ex) { LogLauncher($"[Silent] Portal relaunch failed: {ex.Message}"); }
            }
        }
    }

    private static async Task<(string Title, string Body)> OfflinePrompt(string? installedVersion)
    {
        var (diagTitle, diagBody) = await Task.Run(() => NetworkDiagnostics.FormatEnglish());
        return (diagTitle,
            $"{diagBody}\n\n" +
            (installedVersion != null
                ? $"Click Retry once resolved, or continue offline with the installed version (v{installedVersion})."
                : "Click Retry once resolved."));
    }

    private static async Task RunStartupAsync(InstallationProgressForm form)
    {
        Log(form, "Initializing SKSB environment...");
        EnsureDirectoryHierarchy();
        EnsureWindowsStartupRegistration();
        EnsureExcelTrustedLocation();
        RemoveLegacyPhotoReportAddInRegistration();
        Log(form, "Environment ready (folders, Excel trusted location, legacy cleanup).");

        if (!await EnsureDotNetRuntimeAsync(form)) return;

        bool portalExists = File.Exists(PortalExePath);
        bool versionExists = File.Exists(VersionFilePath);
        bool isFirstInstall = !portalExists || !versionExists;

        if (isFirstInstall)
        {
            if (!portalExists)
            {
                form.SetTitle("Setting up SKSB Operations Hub...");
                form.SetSubtitle("First-time installation");
                Log(form, $"[Install] Starting first-time install (portalExists={portalExists}, versionExists={versionExists}).");
            }
            else
            {
                form.SetTitle("Updating SKSB Operations Hub...");
                form.SetSubtitle("Repairing installation...");
                Log(form, $"[Install] Starting repair install (version.json missing; portalExists={portalExists}, versionExists={versionExists}).");
            }

            while (true)
            {
                try
                {
                    await RunFullInstallationAsync(form);
                    Log(form, $"[Install] Completed (installed version: v{ReadVersionManifest()?.Version ?? "unknown"}).");
                    break;
                }
                catch (InstallServerOfflineException ex)
                {
                    Log(form, $"SERVER OFFLINE: {ex.Message.Split('\n')[0]}");
                    var (offTitle, offBody) = await OfflinePrompt(null);
                    var action = await form.ShowPromptAsync(offTitle,
                        offBody, false, true, "Close", StartupPromptAction.Close);
                    if (action != StartupPromptAction.Retry) return;
                    Log(form, "Retrying server connection...");
                    form.SetIndeterminate();
                }
                catch (Exception ex)
                {
                    LogLauncher($"[Install] Failed: {ex}");
                    form.AppendLog($"Installation failed: {ex.Message}");
                    await form.ShowPromptAsync("Installation Failed", ex.Message, true, false, "Close", StartupPromptAction.Close);
                    return;
                }
            }
        }
        else
        {
            await CheckAndApplyUpdateAsync(form);
        }

        EnsureReportGeneratorAutoOpenRegistration();

        form.SetProgress(100);
        form.UpdateStatus("Launching SKSB Operations Portal...");
        LaunchOperationsPortal(form);
        await Task.Delay(300);
    }

    private static async Task CheckAndApplyUpdateAsync(InstallationProgressForm form)
    {
        var localVersion = ReadVersionManifest();
        string localVer = localVersion?.Version ?? "unknown";
        form.SetSubtitle($"Installed version: v{localVer}");

        while (true)
        {
            form.UpdateStatus($"Checking SKSB server ({ServerIp}) for updates...");
            form.SetIndeterminate();

            LauncherPackageManifest? remoteVersion;
            try
            {
                string endpoint = $"{ServerHost}/api/update/version";
                using var cts = new CancellationTokenSource(VersionCheckTimeout);
                string manifestJson = await Http.GetStringAsync(endpoint, cts.Token);
                remoteVersion = JsonSerializer.Deserialize<LauncherPackageManifest>(manifestJson, new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                });
            }
            catch (Exception ex)
            {
                LogLauncher($"[AutoUpdate] Version check failed: {ex.Message}");
                if (IsServerUnreachable(ex))
                {
                    form.AppendLog("SERVER OFFLINE: cannot reach SKSB update server.");
                    form.AppendLog($"Detail: {ex.Message}");
                    var (offTitle, offBody) = await OfflinePrompt(localVer);
                    var action = await form.ShowPromptAsync(offTitle,
                        offBody, false, true, "Continue Offline", StartupPromptAction.ContinueOffline);
                    if (action == StartupPromptAction.Retry)
                    {
                        form.AppendLog("Retrying server connection...");
                        continue;
                    }
                    if (action == StartupPromptAction.Close) throw new OperationCanceledException();
                    form.AppendLog($"Continuing offline with v{localVer}.");
                    return;
                }

                form.AppendLog($"Version check skipped: {ex.Message}");
                return;
            }

            if (remoteVersion != null && localVersion != null && IsNewerVersion(remoteVersion.Version, localVersion.Version))
            {
                form.AppendLog($"Update available: v{localVer} -> v{remoteVersion.Version}");

                // Save + close every open SKSB manager first so no unsaved work is lost when Excel is killed.
                var saveResult = await UpdateSaveCoordinator.SaveAndCloseAllManagersAsync(
                    status => form.UpdateStatus(status, log: false),
                    msg => Log(form, msg));
                if (saveResult.SavedCount > 0)
                    Log(form, $"Saved and closed {saveResult.SavedCount} SKSB manager(s).");
                if (!saveResult.AllSucceeded)
                {
                    Log(form, $"Update paused: {saveResult.FailureMessage}");
                    var saveAction = await form.ShowPromptAsync("System Update - Save Required",
                        $"The update to v{remoteVersion.Version} was paused so no unsaved work is lost.\n\n{saveResult.FailureMessage}\n\nPlease resolve the issue in Excel, then click Retry.",
                        false, true, "Close", StartupPromptAction.Close);
                    if (saveAction == StartupPromptAction.Retry)
                    {
                        form.SetIndeterminate();
                        continue;
                    }
                    throw new OperationCanceledException();
                }

                bool excelStillOpen = true;
                while (excelStillOpen)
                {
                    var visibleTitles = new List<string>();
                    int visibleCount = 0;
                    var hidden = new List<Process>();
                    foreach (var p in Process.GetProcessesByName("excel"))
                    {
                        bool isVisible = false;
                        try
                        {
                            p.Refresh();
                            isVisible = p.MainWindowHandle != IntPtr.Zero;
                            if (isVisible)
                            {
                                visibleCount++;
                                string t = p.MainWindowTitle?.Trim() ?? "";
                                if (t.Length > 0 && visibleTitles.Count < 3)
                                    visibleTitles.Add(t.Length > 60 ? t.Substring(0, 57) + "..." : t);
                            }
                        }
                        catch { }
                        if (isVisible) p.Dispose(); else hidden.Add(p);
                    }

                    if (visibleCount == 0)
                    {
                        foreach (var p in hidden)
                        {
                            try { p.Kill(); p.WaitForExit(2000); } catch { }
                            finally { p.Dispose(); }
                        }
                        if (hidden.Count > 0)
                            form.AppendLog($"Closed {hidden.Count} hidden background Excel process(es).");
                        excelStillOpen = false;
                        break;
                    }
                    foreach (var p in hidden) p.Dispose();

                    form.AppendLog("Excel is currently open — awaiting confirmation...");
                    string titleInfo = visibleTitles.Count > 0 ? "\n\nOpen: " + string.Join("; ", visibleTitles) : "";
                    var excelAction = await form.ShowPromptAsync("System Update - Excel Open",
                        $"A new system update (v{remoteVersion.Version}) is ready.\n\n{visibleCount} Excel window(s) are still open.{titleInfo}\n\nPlease save and close Excel, then click \"Check Again\", or click \"Kill Excel & Continue\" to close Excel immediately (unsaved work will be lost).",
                        false, true, "Close", StartupPromptAction.Close,
                        primaryText: "Check Again", tertiaryText: "Kill Excel & Continue", tertiaryAction: StartupPromptAction.KillExcel);
                    if (excelAction == StartupPromptAction.Retry)
                    {
                        form.SetIndeterminate();
                        continue;
                    }
                    if (excelAction == StartupPromptAction.KillExcel)
                    {
                        form.AppendLog("Closing remaining Excel process(es)...");
                        foreach (var p in Process.GetProcessesByName("excel"))
                        {
                            try { p.Kill(); p.WaitForExit(2000); } catch { }
                            finally { p.Dispose(); }
                        }
                        form.SetIndeterminate();
                        excelStillOpen = false;
                        break;
                    }
                    form.AppendLog("Update skipped (Excel open).");
                    throw new OperationCanceledException();
                }

                try
                {
                    KillExistingProcesses();
                    form.SetSubtitle($"Updating v{localVer} -> v{remoteVersion.Version}");
                    form.UpdateStatus($"Updating system to v{remoteVersion.Version}...");

                    var (applied, err) = await DownloadAndExtractFromServerAsync(form);
                    if (applied)
                    {
                        WriteVersionManifest(remoteVersion);
                        form.SetSubtitle($"Installed version: v{remoteVersion.Version}");
                        Log(form, $"Update to v{remoteVersion.Version} applied successfully!");
                    }
                    else
                    {
                        Log(form, $"Update to v{remoteVersion.Version} failed: {err}");
                        MessageBox.Show(form,
                            $"The update to v{remoteVersion.Version} could not be installed.\n\n{err}\n\nThe currently installed version will be launched. Details: {LogFilePath}",
                            "Update Failed", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
                catch (Exception ex)
                {
                    LogLauncher($"[AutoUpdate Exception]: {ex}");
                    form.AppendLog($"Update failed unexpectedly: {ex.Message}");
                    MessageBox.Show(form,
                        $"The update failed unexpectedly:\n\n{ex.Message}\n\nDetails: {LogFilePath}",
                        "Update Failed", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            else
            {
                Log(form, $"Up to date (v{localVer}).");
            }
            return;
        }
    }

    /// <summary>Streams a download to disk, reporting real progress (throttled ~100ms).</summary>
    private static async Task DownloadFileWithProgressAsync(string url, string destinationPath, InstallationProgressForm? progress, string statusPrefix)
    {
        using var response = await Http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead);
        response.EnsureSuccessStatusCode();

        long? total = response.Content.Headers.ContentLength;
        if (total is null or <= 0) progress?.SetIndeterminate();

        await using var source = await response.Content.ReadAsStreamAsync();
        await using var fs = new FileStream(destinationPath, FileMode.Create, FileAccess.Write, FileShare.None, 81920, useAsync: true);

        var buffer = new byte[81920];
        long downloaded = 0;
        var sw = Stopwatch.StartNew();
        long lastReport = -1000;
        int read;
        while ((read = await source.ReadAsync(buffer)) > 0)
        {
            await fs.WriteAsync(buffer.AsMemory(0, read));
            downloaded += read;

            if (progress != null && (sw.ElapsedMilliseconds - lastReport >= 100))
            {
                lastReport = sw.ElapsedMilliseconds;
                double dlMb = downloaded / 1048576.0;
                if (total is > 0)
                {
                    int pct = (int)Math.Min(100, downloaded * 100 / total.Value);
                    progress.SetProgress(pct);
                    progress.UpdateStatus($"{statusPrefix} {dlMb:F1} / {total.Value / 1048576.0:F1} MB ({pct}%)", log: false);
                }
                else
                {
                    progress.UpdateStatus($"{statusPrefix} {dlMb:F1} MB", log: false);
                }
            }
        }

        if (progress != null)
        {
            double dlMb = downloaded / 1048576.0;
            if (total is > 0) progress.SetProgress(100);
            progress.UpdateStatus(total is > 0
                ? $"{statusPrefix} {dlMb:F1} / {total.Value / 1048576.0:F1} MB (100%)"
                : $"{statusPrefix} {dlMb:F1} MB", log: false);
        }
    }

    // =========================================================================
    // .NET 8 DESKTOP RUNTIME PREREQUISITE
    // =========================================================================
    private const string RuntimeUrlX64 = "https://aka.ms/dotnet/8.0/windowsdesktop-runtime-win-x64.exe";
    private const string RuntimeUrlX86 = "https://aka.ms/dotnet/8.0/windowsdesktop-runtime-win-x86.exe";

    private static bool HasDesktopRuntime8(string programFilesDir)
    {
        try
        {
            string shared = Path.Combine(programFilesDir, "dotnet", "shared", "Microsoft.WindowsDesktop.App");
            return Directory.Exists(shared) &&
                   Directory.GetDirectories(shared, "8.*").Length > 0;
        }
        catch { return false; }
    }

    /// <summary>64-bit Excel needs only x64; 32-bit (or unknown) Excel also needs the x86 runtime.</summary>
    private static bool IsExcel64Bit()
    {
        try
        {
            using var key = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration");
            return string.Equals(key?.GetValue("Platform") as string, "x64", StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }

    private static async Task<bool> EnsureDotNetRuntimeAsync(InstallationProgressForm form)
    {
        form.AppendLog("Checking .NET 8 Desktop Runtime...");
        var missing = new List<(string Name, string Url)>();
        if (!HasDesktopRuntime8(System.Environment.GetFolderPath(System.Environment.SpecialFolder.ProgramFiles)))
            missing.Add((".NET 8 Desktop Runtime (x64)", RuntimeUrlX64));
        if (!IsExcel64Bit() && !HasDesktopRuntime8(System.Environment.GetFolderPath(System.Environment.SpecialFolder.ProgramFilesX86)))
            missing.Add((".NET 8 Desktop Runtime (x86, for 32-bit Excel)", RuntimeUrlX86));

        if (missing.Count == 0)
        {
            form.AppendLog(".NET 8 Desktop Runtime found.");
            return true;
        }

        form.AppendLog($"Missing: {string.Join(", ", missing.Select(m => m.Name))}");
        var confirm = MessageBox.Show(
            form,
            "SKSB needs the following Microsoft component(s), which will be downloaded and installed now:\n\n  - " +
            string.Join("\n  - ", missing.Select(m => m.Name)) +
            "\n\nAn administrator permission prompt (UAC) will appear. Continue?",
            "SKSB Setup - Prerequisites", MessageBoxButtons.OKCancel, MessageBoxIcon.Information);
        if (confirm != DialogResult.OK)
        {
            form.AppendLog("Runtime installation declined.");
            return false;
        }

        string? failure = null;
        try
        {
            foreach (var (name, url) in missing)
            {
                form.UpdateStatus($"Downloading {name}...");
                string exe = Path.Combine(Path.GetTempPath(), $"SKSB_Runtime_{Guid.NewGuid():N}.exe");
                try
                {
                    await DownloadFileWithProgressAsync(url, exe, form, $"Downloading {name}...");
                    form.SetIndeterminate();
                    Log(form, $"Installing {name} (UAC prompt may appear)...");
                    form.UpdateStatus($"Installing {name}...", log: false);
                    var psi = new ProcessStartInfo(exe, "/install /quiet /norestart") { UseShellExecute = true, Verb = "runas" };
                    using var proc = Process.Start(psi)!;
                    await proc.WaitForExitAsync();
                    // 0 = ok, 3010 = ok (reboot pending), 1638 = newer version already present
                    if (proc.ExitCode is not (0 or 3010 or 1638))
                        throw new InvalidOperationException($"Installer exited with code {proc.ExitCode}.");
                    Log(form, $"{name} installed.");
                }
                finally { try { File.Delete(exe); } catch { } }
            }
        }
        catch (System.ComponentModel.Win32Exception wex) when (wex.NativeErrorCode == 1223)
        {
            failure = "The administrator permission prompt was cancelled.";
        }
        catch (Exception ex)
        {
            failure = IsServerUnreachable(ex)
                ? $"Could not download the component. Check your internet connection.\n\n{ex.Message}"
                : ex.Message;
        }

        if (failure != null)
        {
            Log(form, $"[Runtime] Install failed: {failure}");
            MessageBox.Show(
                form,
                $"The required .NET 8 Desktop Runtime could not be installed.\n\n{failure}\n\n" +
                "Please install it manually from https://dotnet.microsoft.com/download/dotnet/8.0 and start SKSB again.",
                "SKSB Setup - Prerequisites", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        LogLauncher("[Runtime] .NET 8 Desktop Runtime installed.");
        return true;
    }

    private static void EnsureDirectoryHierarchy()
    {
        FolderRegistry.SKSB_App.EnsureExists();
        FolderRegistry.Templates.EnsureExists();
        FolderRegistry.AddIns.EnsureExists();
        FolderRegistry.Data.EnsureExists();

        try
        {
            foreach (string dir in new[] { RootPath, AddInsFolder, TemplatesFolder })
            {
                if (!Directory.Exists(dir)) continue;
                foreach (string f in Directory.GetFiles(dir, "*.old", SearchOption.TopDirectoryOnly))
                {
                    try { File.Delete(f); } catch { }
                }
            }
        }
        catch { }
    }

    /// <summary>Registers Portal to start in the background at Windows logon (Release only). Never throws.</summary>
    private static void EnsureWindowsStartupRegistration()
    {
#if !DEBUG
        try
        {
            using var key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run");
            if (key == null)
            {
                LogLauncher("[Startup] Could not open HKCU Run key.");
                return;
            }
            key.SetValue("SKSB_App", $"\"{PortalExePath}\" --background", RegistryValueKind.String);
        }
        catch (Exception ex)
        {
            LogLauncher($"[Startup] Run registration failed: {ex.Message}");
        }
#endif
    }

    /// <summary>
    /// Registers RootPath (with subfolders) as an Excel Trusted Location for the current user so
    /// templates/add-ins under it open without security prompts. Never throws or blocks startup.
    /// </summary>
    private static void EnsureExcelTrustedLocation()
    {
        // 16.0 covers Office 2016/2019/2021/365; 15.0 (Office 2013) only if that Excel is present.
        foreach (string ver in new[] { "16.0", "15.0" })
        {
            try
            {
                if (ver != "16.0")
                {
                    using var excelKey = Registry.CurrentUser.OpenSubKey($@"Software\Microsoft\Office\{ver}\Excel");
                    if (excelKey == null) continue;
                }

                string basePath = $@"Software\Microsoft\Office\{ver}\Excel\Security\Trusted Locations";
#if DEBUG
                static void Register(string basePath, string name, string path, string desc)
                {
                    using var k = Registry.CurrentUser.CreateSubKey($@"{basePath}\{name}");
                    if (k == null) return;
                    k.SetValue("Path", path, RegistryValueKind.String);
                    k.SetValue("AllowSubfolders", 1, RegistryValueKind.DWord);
                    k.SetValue("Description", desc, RegistryValueKind.String);
                }

                Register(basePath, "SKSB_App_DebugRepo", RootPath, "SKSB_App Debug Repo");
                string releaseRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App");
                if (Directory.Exists(releaseRoot))
                    Register(basePath, "SKSB_App", releaseRoot, "SKSB_App");
#else
                using var key = Registry.CurrentUser.CreateSubKey($@"{basePath}\SKSB_App");
                if (key == null)
                {
                    LogLauncher($"[TrustedLocation] Could not create registry key for Office {ver}.");
                    continue;
                }

                key.SetValue("Path", RootPath, RegistryValueKind.String);
                key.SetValue("AllowSubfolders", 1, RegistryValueKind.DWord);
                key.SetValue("Description", "SKSB_App", RegistryValueKind.String);
#endif
            }
            catch (Exception ex)
            {
                LogLauncher($"[TrustedLocation] Failed for Office {ver}: {ex.Message}");
            }
        }
    }

    /// <summary>
    /// Registers ReportGenerator-AddIn[64].xll in Excel's HKCU OPEN* list (Release only) so it loads in normal Excel.
    /// SKSB manager sessions suppress it via SKSB_MANAGER_SESSION. Never throws.
    /// </summary>
    private static void EnsureReportGeneratorAutoOpenRegistration()
    {
#if !DEBUG
        string xllPath;
        try
        {
            xllPath = Path.Combine(AddInsFolder, ModuleRegistry.ReportGenerator.AddIn());
            if (!File.Exists(xllPath))
            {
                LogLauncher($"[ReportAutoOpen] Add-in not found: {xllPath}");
                return;
            }
        }
        catch (Exception ex)
        {
            LogLauncher($"[ReportAutoOpen] Resolve failed: {ex.Message}");
            return;
        }

        var openRegex = new System.Text.RegularExpressions.Regex(
            @"^OPEN(\d*)$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);

        foreach (string ver in new[] { "16.0", "15.0" })
        {
            try
            {
                if (ver != "16.0")
                {
                    using var excelKey = Registry.CurrentUser.OpenSubKey($@"Software\Microsoft\Office\{ver}\Excel");
                    if (excelKey == null) continue;
                }

                using var key = Registry.CurrentUser.CreateSubKey($@"Software\Microsoft\Office\{ver}\Excel\Options");
                if (key == null)
                {
                    LogLauncher($"[ReportAutoOpen] Could not open Options key for Office {ver}.");
                    continue;
                }

                var entries = new List<(int Index, string Name, object Value, RegistryValueKind Kind)>();
                foreach (string name in key.GetValueNames())
                {
                    var m = openRegex.Match(name);
                    if (!m.Success) continue;
                    int idx = m.Groups[1].Value.Length == 0 ? 0 : (int.TryParse(m.Groups[1].Value, out var n) ? n : int.MaxValue);
                    object? val = key.GetValue(name);
                    if (val == null) continue;
                    entries.Add((idx, name, val, key.GetValueKind(name)));
                }
                entries.Sort((a, b) => a.Index.CompareTo(b.Index));

                string newValue = $"\"{xllPath}\"";
                var desired = entries
                    .Where(e => !(e.Value is string s && s.Contains("ReportGenerator-AddIn", StringComparison.OrdinalIgnoreCase)))
                    .Select(e => (e.Value, e.Kind))
                    .ToList();
                desired.Add((newValue, RegistryValueKind.String));

                bool unchanged = desired.Count == entries.Count;
                for (int i = 0; unchanged && i < desired.Count; i++)
                {
                    string expectedName = i == 0 ? "OPEN" : $"OPEN{i}";
                    unchanged = string.Equals(entries[i].Name, expectedName, StringComparison.Ordinal)
                        && Equals(entries[i].Value, desired[i].Value);
                }
                if (unchanged) continue;

                foreach (var e in entries) key.DeleteValue(e.Name, throwOnMissingValue: false);
                for (int i = 0; i < desired.Count; i++)
                    key.SetValue(i == 0 ? "OPEN" : $"OPEN{i}", desired[i].Value, desired[i].Kind);

                LogLauncher($"[ReportAutoOpen] Registered {xllPath} for Office {ver}.");
            }
            catch (Exception ex)
            {
                LogLauncher($"[ReportAutoOpen] Failed for Office {ver}: {ex.Message}");
            }
        }
#endif
    }

    /// <summary>
    /// Removes stale Excel OPEN* auto-load entries pointing at the legacy PhotoReportAddIn.xll and
    /// re-packs the survivors gap-free. Never throws or blocks startup.
    /// </summary>
    private static void RemoveLegacyPhotoReportAddInRegistration()
    {
        var openRegex = new System.Text.RegularExpressions.Regex(
            @"^OPEN(\d*)$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);

        foreach (string ver in new[] { "16.0", "15.0" })
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey($@"Software\Microsoft\Office\{ver}\Excel\Options", writable: true);
                if (key == null) continue;

                var entries = new List<(int Index, string Name, object Value, RegistryValueKind Kind)>();
                foreach (string name in key.GetValueNames())
                {
                    var m = openRegex.Match(name);
                    if (!m.Success) continue;
                    int idx = m.Groups[1].Value.Length == 0 ? 0 : (int.TryParse(m.Groups[1].Value, out var n) ? n : int.MaxValue);
                    object? val = key.GetValue(name);
                    if (val == null) continue;
                    entries.Add((idx, name, val, key.GetValueKind(name)));
                }
                if (entries.Count == 0) continue;
                entries.Sort((a, b) => a.Index.CompareTo(b.Index));

                var survivors = entries
                    .Where(e => !(e.Value is string s && s.Contains("PhotoReportAddIn.xll", StringComparison.OrdinalIgnoreCase)))
                    .ToList();
                if (survivors.Count == entries.Count) continue;

                foreach (var e in entries) key.DeleteValue(e.Name, throwOnMissingValue: false);
                for (int i = 0; i < survivors.Count; i++)
                    key.SetValue(i == 0 ? "OPEN" : $"OPEN{i}", survivors[i].Value, survivors[i].Kind);

                LogLauncher($"[LegacyCleanup] Removed PhotoReportAddIn.xll from Office {ver} OPEN* ({entries.Count - survivors.Count} entry).");
            }
            catch (Exception ex)
            {
                LogLauncher($"[LegacyCleanup] Failed for Office {ver}: {ex.Message}");
            }
        }
    }

    private static async Task RunFullInstallationAsync(InstallationProgressForm progress)
    {
        progress.UpdateStatus($"Connecting to SKSB server ({ServerIp})...");
        progress.SetIndeterminate();

        KillExistingProcesses();

        var (downloaded, error) = await DownloadAndExtractFromServerAsync(progress);

        if (!downloaded)
        {
            Log(progress, $"[Install] Download failed: {error}");
            progress.UpdateStatus("Server unreachable. Resolving local dependencies...");
            CopyLocalFolderArtifacts();

            if (!File.Exists(PortalExePath))
            {
                // Do NOT write version.json: the next launch must retry a full install.
                if (error.StartsWith(ServerOfflinePrefix, StringComparison.Ordinal))
                    throw new InstallServerOfflineException(error);
                throw new InvalidOperationException(
                    $"Could not install SKSB: no local Portal.exe is available and the package could not be downloaded.\n\n{error}\n\nLog: {LogFilePath}");
            }
        }

        if (!File.Exists(VersionFilePath))
        {
            var defaultVer = new LauncherPackageManifest { Version = "1.0.0", LastUpdatedUtc = DateTime.UtcNow };
            WriteVersionManifest(defaultVer);
        }

        progress.UpdateStatus("Ready!");
        await Task.Delay(400);
    }

    private static async Task<(bool Success, string Error)> DownloadAndExtractFromServerAsync(InstallationProgressForm? progress, Func<bool>? beforeDispatch = null)
    {
        string tempZip = Path.Combine(Path.GetTempPath(), $"SKSB_Setup_{Guid.NewGuid():N}.zip");
        string tempExtract = Path.Combine(Path.GetTempPath(), $"SKSB_Unpack_{Guid.NewGuid():N}");

        try
        {
            progress?.UpdateStatus("Downloading update package...");
            string packageUrl = $"{ServerHost}/api/update/download";

            await DownloadFileWithProgressAsync(packageUrl, tempZip, progress, "Downloading update package...");

            progress?.SetIndeterminate();
            progress?.UpdateStatus("Unpacking modules and Excel add-ins...");
            await Task.Run(() => ZipFile.ExtractToDirectory(tempZip, tempExtract, overwriteFiles: true));

            if (beforeDispatch != null)
            {
                if (Directory.GetFiles(tempExtract, "Portal.exe", SearchOption.AllDirectories).Length == 0)
                    return (false, "Downloaded package is invalid (Portal.exe missing).");
                if (!beforeDispatch())
                    return (false, "ABORTED_BEFORE_DISPATCH");
            }
            else
            {
                // Interactive mode: re-clear Portal/Excel in case one reopened during the download.
                KillExistingProcesses();
            }

            progress?.UpdateStatus("Configuring application environment...");
            await Task.Run(() => DispatchFilesToDestination(tempExtract));

            return (true, string.Empty);
        }
        catch (Exception ex)
        {
            return (false, DescribeServerError(ex));
        }
        finally
        {
            try { if (File.Exists(tempZip)) File.Delete(tempZip); } catch { }
            try { if (Directory.Exists(tempExtract)) Directory.Delete(tempExtract, recursive: true); } catch { }
        }
    }

    private static void DispatchFilesToDestination(string sourceFolder)
    {
        if (Directory.GetFiles(sourceFolder, "Portal.exe", SearchOption.AllDirectories).Length == 0)
            throw new InvalidDataException("The downloaded package does not contain Portal.exe.");

        static void CopyWithRetry(string src, string dst, string label)
        {
            const int maxAttempts = 5;
            for (int i = 0; i < maxAttempts; i++)
            {
                try
                {
                    File.Copy(src, dst, overwrite: true);
                    return;
                }
                catch (Exception ex) when (i < maxAttempts - 1)
                {
                    int delayMs = 250 * (i + 1);
                    LogLauncher($"[Dispatch] Retry {i + 1}/{maxAttempts - 1} copying {label} in {delayMs}ms: {ex.Message}");
                    Thread.Sleep(delayMs);
                }
                catch (Exception ex) when (i == maxAttempts - 1 && (ex is IOException or UnauthorizedAccessException) && File.Exists(dst))
                {
                    // On Windows, a loaded .xll/.exe/.dll can often be renamed aside even when overwrite fails.
                    string oldPath = dst + ".old";
                    try { if (File.Exists(oldPath)) File.Delete(oldPath); } catch { }
                    if (File.Exists(oldPath)) oldPath = $"{dst}.{DateTime.UtcNow.Ticks}.old";
                    try
                    {
                        File.Move(dst, oldPath);
                        try
                        {
                            File.Copy(src, dst, overwrite: true);
                        }
                        catch
                        {
                            // Restore the original file if copying the replacement fails so dst is never left missing.
                            if (!File.Exists(dst) && File.Exists(oldPath))
                                try { File.Move(oldPath, dst); } catch { }
                            throw;
                        }
                        LogLauncher($"[Dispatch] Renamed locked {label} aside to {Path.GetFileName(oldPath)} and installed replacement.");
                        return;
                    }
                    catch (Exception moveEx)
                    {
                        LogLauncher($"[Dispatch] FAILED copying {label} -> {dst} (rename-aside also failed: {moveEx.Message}): {ex.Message}");
                        throw;
                    }
                }
                catch (Exception ex)
                {
                    LogLauncher($"[Dispatch] FAILED copying {label} -> {dst}: {ex.Message}");
                    throw;
                }
            }
        }

        string? deferredVersionSource = null;

        foreach (string file in Directory.GetFiles(sourceFolder, "*.*", SearchOption.AllDirectories))
        {
            string fileName = Path.GetFileName(file);
            string ext = Path.GetExtension(file).ToLowerInvariant();

            string relative = Path.GetRelativePath(sourceFolder, file);
            if (string.Equals(relative, "version.json", StringComparison.OrdinalIgnoreCase))
            {
                // Commit version.json strictly last so a mid-update failure never stamps a partial install as current.
                deferredVersionSource = file;
                continue;
            }

            string topDir = relative.Split(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)[0];

            string destinationPath;
            if (relative.Contains(Path.DirectorySeparatorChar) && topDir.Equals("templates", StringComparison.OrdinalIgnoreCase))
                destinationPath = Path.Combine(TemplatesFolder, fileName);
            else if (relative.Contains(Path.DirectorySeparatorChar) && topDir.Equals("addins", StringComparison.OrdinalIgnoreCase))
                destinationPath = Path.Combine(AddInsFolder, fileName);
            else
                destinationPath = ext switch
                {
                    ".xltx" or ".xltm" => Path.Combine(TemplatesFolder, fileName),
                    ".xll" or ".dna" => Path.Combine(AddInsFolder, fileName),
                    _ => Path.Combine(RootPath, relative)
                };

            string? destDir = Path.GetDirectoryName(destinationPath);
            if (!string.IsNullOrEmpty(destDir)) Directory.CreateDirectory(destDir);

            bool isSelf = false;
            try
            {
                string? self = Environment.ProcessPath;
                isSelf = !string.IsNullOrEmpty(self)
                    && string.Equals(Path.GetFullPath(destinationPath), Path.GetFullPath(self), StringComparison.OrdinalIgnoreCase);
            }
            catch { }

            if (isSelf && File.Exists(destinationPath))
            {
                string oldPath = destinationPath + ".old";
                try { if (File.Exists(oldPath)) File.Delete(oldPath); } catch { }
                if (File.Exists(oldPath)) oldPath = $"{destinationPath}.{DateTime.UtcNow.Ticks}.old";
                File.Move(destinationPath, oldPath);
                LogLauncher($"[Dispatch] Renamed running {fileName} aside to {Path.GetFileName(oldPath)}.");
            }

            CopyWithRetry(file, destinationPath, relative);
        }

        if (!File.Exists(PortalExePath))
            throw new FileNotFoundException("Portal.exe was not installed after extraction.", PortalExePath);

        if (deferredVersionSource != null)
            CopyWithRetry(deferredVersionSource, VersionFilePath, "version.json");
    }

    private static void CopyLocalFolderArtifacts()
    {
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        foreach (string file in Directory.GetFiles(baseDir, "*.*"))
        {
            string name = Path.GetFileName(file);
            string ext = Path.GetExtension(file).ToLowerInvariant();

            if (ext is ".exe" or ".dll" or ".json")
            {
                try { File.Copy(file, Path.Combine(RootPath, name), overwrite: true); } catch { }
            }
        }
    }

    private static void KillExistingProcesses()
    {
        bool killedAny = false;
        try
        {
            foreach (var p in Process.GetProcessesByName("Portal"))
            {
                try { p.Kill(); p.WaitForExit(3000); killedAny = true; } catch { }
            }
            foreach (var p in Process.GetProcessesByName("excel"))
            {
                try { p.Kill(); p.WaitForExit(3000); killedAny = true; } catch { }
            }
        }
        catch { }
        if (killedAny) Thread.Sleep(200);
    }

    private static void LaunchOperationsPortal(IWin32Window? owner = null, bool background = false)
    {
#if DEBUG
        string localDebugPortal = Path.GetFullPath(Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            @"..\..\..\..\Portal\bin\Debug\net8.0-windows\Portal.exe"
        ));
        if (!File.Exists(localDebugPortal))
        {
            localDebugPortal = Path.Combine(FolderRegistry.SKSB_App.GetPath(), "Portal", "bin", "Debug", "net8.0-windows", "Portal.exe");
        }
        string portalExe = File.Exists(localDebugPortal) ? localDebugPortal : PortalExePath;
#else
        string portalExe = PortalExePath;
        if (!File.Exists(portalExe))
        {
            string localFallback = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Portal.exe");
            portalExe = File.Exists(localFallback) ? localFallback : portalExe;
        }
#endif

        if (!File.Exists(portalExe))
        {
            if (background)
            {
                LogLauncher($"[Silent] Portal not found at: {portalExe}");
                return;
            }
            MessageBox.Show(
                owner,
                $"Operations Portal was not found at:\n{portalExe}\n\n" +
                $"Please verify server deployment or run the installer again.",
                "Application Missing",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
            return;
        }

        var portalStart = new ProcessStartInfo
        {
            FileName = portalExe,
            WorkingDirectory = Path.GetDirectoryName(portalExe) ?? RootPath,
            UseShellExecute = true
        };
        string? launcherPath = System.Environment.ProcessPath;
        string bgArg = background ? "--background " : "";
        if (!string.IsNullOrWhiteSpace(launcherPath))
            portalStart.Arguments = $"{bgArg}--launcher-path \"{launcherPath}\"";
        else if (background)
            portalStart.Arguments = "--background";
        Process.Start(portalStart);
    }

    private static LauncherPackageManifest? ReadVersionManifest()
    {
        if (!File.Exists(VersionFilePath)) return null;
        try
        {
            string json = File.ReadAllText(VersionFilePath);
            return JsonSerializer.Deserialize<LauncherPackageManifest>(json);
        }
        catch { return null; }
    }

    private static void WriteVersionManifest(LauncherPackageManifest ver)
    {
        try
        {
            string json = JsonSerializer.Serialize(ver, new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText(VersionFilePath, json);
        }
        catch { }
    }

    private static bool IsNewerVersion(string remote, string local)
    {
        if (Version.TryParse(remote, out var r) && Version.TryParse(local, out var l))
            return r > l;
        return !string.Equals(remote, local, StringComparison.OrdinalIgnoreCase);
    }
}
