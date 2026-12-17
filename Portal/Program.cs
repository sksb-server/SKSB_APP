namespace SKSB_App.Portal;

using System.Diagnostics;
using SKSB_App.Core.RuntimeUI.BugReport;
#if DEBUG
using System.Text;
using System.Text.Json;
using SKSB_App.Core.Localization;
#endif

static class Program
{
    private const string PortalMutexName = "Global\\SKSB_App_Portal_SingleInstance_Mutex";
    private const string PortalShowEventName = "Global\\SKSB_App_Portal_Show_Event";

    [STAThread]
    static int Main(string[] args)
    {
#if DEBUG
        if (args.Length >= 2 && string.Equals(args[0], "--export-dict-state", StringComparison.OrdinalIgnoreCase))
        {
            return RunExportDictStateCli(args[1]);
        }

        if (args.Length >= 2 && string.Equals(args[0], "--submit-dict-suggestions", StringComparison.OrdinalIgnoreCase))
        {
            string? outJsonPath = args.Length >= 3 ? args[2] : null;
            return RunSubmitDictSuggestionsCli(args[1], outJsonPath);
        }

        if (TryRelaunchFromShadow(args)) return 0;
#endif
#if DEBUG
        string mutexName = GetPortalMutexName();
#else
        string mutexName = PortalMutexName;
#endif
        bool startInBackground = args.Any(a => string.Equals(a, "--background", StringComparison.OrdinalIgnoreCase));
#if DEBUG
        string showEventName = $"Global\\SKSB_App_Portal_Debug_{GetDebugFolderHash()}_Show_Event";
        string? debugHash = GetDebugFolderHash();
        string shutdownEventName = debugHash == null
            ? "Global\\SKSB_App_Portal_Debug_Shutdown_Event"
            : $"Global\\SKSB_App_Portal_Debug_{debugHash}_Shutdown_Event";
        long currentBuildTicks = GetCurrentBuildStampTicks();
        string stampPath = Path.Combine(PortalRouter.DebugShadowRoot, $"portal_build_{debugHash ?? "default"}.stamp");
#else
        string showEventName = PortalShowEventName;
#endif
        using var mutex = new Mutex(true, mutexName, out bool isInitialInstance);
        if (!isInitialInstance)
        {
#if DEBUG
            if (startInBackground) return 0;
            bool shouldReplace = Debugger.IsAttached || IsNewerBuildThanRunning(stampPath, currentBuildTicks);
            bool acquired = false;
            if (shouldReplace)
            {
                try
                {
                    if (EventWaitHandle.TryOpenExisting(shutdownEventName, out var existingShutdown))
                    {
                        using (existingShutdown) existingShutdown.Set();
                    }
                }
                catch { }
                try { acquired = mutex.WaitOne(4000); }
                catch (AbandonedMutexException) { acquired = true; }
            }
            if (!acquired)
            {
                bool dbgSignaled = false;
                try
                {
                    if (EventWaitHandle.TryOpenExisting(showEventName, out var existingEvent))
                    {
                        using (existingEvent) dbgSignaled = existingEvent.Set();
                    }
                }
                catch { }
                if (!dbgSignaled)
                {
                    try { FocusExistingPortal(); } catch { }
                }
                return 0;
            }
#else
            if (startInBackground) return 0;
            bool signaled = false;
            try
            {
                if (EventWaitHandle.TryOpenExisting(showEventName, out var existingEvent))
                {
                    using (existingEvent) signaled = existingEvent.Set();
                }
            }
            catch { }
            if (!signaled)
            {
                try { FocusExistingPortal(); } catch { }
            }
            return 0;
#endif
        }

        using var showEvent = new EventWaitHandle(false, EventResetMode.AutoReset, showEventName);
#if DEBUG
        using var shutdownEvent = new EventWaitHandle(false, EventResetMode.AutoReset, shutdownEventName);
        try
        {
            Directory.CreateDirectory(PortalRouter.DebugShadowRoot);
            File.WriteAllText(stampPath, currentBuildTicks.ToString());
        }
        catch { }
        try
        {
            string repoDebugPortal = Path.Combine(
                SKSB_App.Core.Bootstrap.Storage.FolderRegistry.SKSB_App.GetPath(),
                "Portal", "bin", "Debug", "net8.0-windows", "Portal.exe");
            if (File.Exists(repoDebugPortal))
            {
                using var runKey = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run");
                runKey?.SetValue("SKSB_App_Debug", $"\"{repoDebugPortal}\" --background", Microsoft.Win32.RegistryValueKind.String);
            }
        }
        catch { }
#endif
#if !DEBUG
        try
        {
            using var runKey = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run");
            runKey?.SetValue("SKSB_App",
                $"\"{Path.Combine(SKSB_App.Core.Bootstrap.Storage.FolderRegistry.SKSB_App.GetPath(), "Portal.exe")}\" --background",
                Microsoft.Win32.RegistryValueKind.String);
        }
        catch { }
#endif

        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        AutoBugReporter.InstallForPortal();
        try { SKSB_App.Core.Integration.Ai.AiPopupErrorObserver.Start(); } catch { }
#if !DEBUG
        string? runningLauncherPath = null;
        try
        {
            foreach (Process p in Process.GetProcessesByName("SKSB_App"))
            {
                try { runningLauncherPath ??= p.MainModule?.FileName; } catch { }
                p.Dispose();
            }
        }
        catch { }
        LauncherSelfUpdater.RunInBackground(ParseLauncherPath(args), runningLauncherPath);
#endif
        // Login gate: Portal is never shown until a login is accepted.
        SKSB_App.Core.Integration.Database.ClientVersionGuard.RegisterLauncherPath(ParseLauncherPath(args));
        bool bg = startInBackground;
        while (true)
        {
            var initialAuth = PortalForm.ResolveInitialSession(bg);
            if (initialAuth == null) return 0;
#if DEBUG
            using var form = new PortalForm(initialAuth, bg, showEvent, shutdownEvent);
#else
            using var form = new PortalForm(initialAuth, bg, showEvent);
#endif
            Application.Run(form);
            if (!form.RelaunchLoginOnExit) break;
            bg = false;
        }
        return 0;
    }

    private static string? ParseLauncherPath(string[] args)
    {
        for (int i = 0; i < args.Length - 1; i++)
        {
            if (string.Equals(args[i], "--launcher-path", StringComparison.OrdinalIgnoreCase))
                return string.IsNullOrWhiteSpace(args[i + 1]) ? null : args[i + 1];
        }
        return null;
    }

#if DEBUG
    private static readonly UTF8Encoding Utf8NoBom = new(encoderShouldEmitUTF8Identifier: false);

    private static void WriteCliOutputFile(string outJsonPath, string content)
    {
        string? dir = Path.GetDirectoryName(outJsonPath);
        if (!string.IsNullOrEmpty(dir))
            Directory.CreateDirectory(dir);
        File.WriteAllText(outJsonPath, content, Utf8NoBom);
    }

    private static int RunExportDictStateCli(string outJsonPath)
    {
        try
        {
            var export = CollectiveDictionaryRepository.ExportStateForReview();
            string json = JsonSerializer.Serialize(export, new JsonSerializerOptions { WriteIndented = true });
            WriteCliOutputFile(outJsonPath, json);
            return 0;
        }
        catch (Exception ex)
        {
            string errJson = JsonSerializer.Serialize(new { error = ex.Message });
            try { WriteCliOutputFile(outJsonPath, errJson); } catch { }
            return 1;
        }
    }

    private static int RunSubmitDictSuggestionsCli(string jsonPath, string? outJsonPath)
    {
        try
        {
            string json = File.ReadAllText(jsonPath, Encoding.UTF8);
            var options = new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true,
                ReadCommentHandling = JsonCommentHandling.Skip,
                AllowTrailingCommas = true
            };
            var items = JsonSerializer.Deserialize<List<CollectiveSuggestionInput>>(json, options)
                ?? new List<CollectiveSuggestionInput>();
            var result = CollectiveDictionaryRepository.SubmitAiSuggestions(items);
            string outputJson = JsonSerializer.Serialize(result);
            Console.WriteLine(outputJson);
            if (!string.IsNullOrWhiteSpace(outJsonPath))
                WriteCliOutputFile(outJsonPath, outputJson);
            return 0;
        }
        catch (Exception ex)
        {
            string errJson = JsonSerializer.Serialize(new { error = ex.Message });
            Console.WriteLine(errJson);
            if (!string.IsNullOrWhiteSpace(outJsonPath))
            {
                try { WriteCliOutputFile(outJsonPath, errJson); } catch { }
            }
            return 1;
        }
    }
    private static string? GetDebugFolderHash()
    {
        try
        {
            string root = SKSB_App.Core.Bootstrap.Storage.FolderRegistry.SKSB_App.GetPath();
            string normalized = Path.GetFullPath(root).TrimEnd('\\', '/').ToLowerInvariant();
            byte[] hash = System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(normalized));
            return Convert.ToHexString(hash)[..12];
        }
        catch
        {
            return null;
        }
    }

    private static long GetCurrentBuildStampTicks()
    {
        long max = 0;
        foreach (string name in new[] { "Portal.dll", "Core.dll" })
        {
            try
            {
                string p = Path.Combine(AppContext.BaseDirectory, name);
                if (File.Exists(p)) max = Math.Max(max, File.GetLastWriteTimeUtc(p).Ticks);
            }
            catch { }
        }
        return max;
    }

    private static bool IsNewerBuildThanRunning(string stampPath, long currentTicks)
    {
        try
        {
            if (!File.Exists(stampPath)) return false;
            return long.TryParse(File.ReadAllText(stampPath).Trim(), out long running) && currentTicks > running;
        }
        catch { return false; }
    }

    private static string GetPortalMutexName()
    {
        string? shortHash = GetDebugFolderHash();
        return shortHash == null ? PortalMutexName : $"Global\\SKSB_App_Portal_Debug_{shortHash}_Mutex";
    }

    private static bool TryRelaunchFromShadow(string[] args)
    {
        try
        {
            if (Debugger.IsAttached) return false;

            string baseDir = AppContext.BaseDirectory;
            if (baseDir.StartsWith(PortalRouter.DebugShadowRoot, StringComparison.OrdinalIgnoreCase)) return false;

            string targetDir = PortalRouter.StageDebugShadowDirectory(
                $"Portal_{DateTime.UtcNow:yyyyMMdd_HHmmss_fff}_{Environment.ProcessId}",
                "Portal_*",
                registerExcelTrustedLocations: false,
                baseDir);

            var psi = new ProcessStartInfo
            {
                FileName = Path.Combine(targetDir, "Portal.exe"),
                WorkingDirectory = targetDir,
                UseShellExecute = false
            };
            foreach (string a in args) psi.ArgumentList.Add(a);
            return Process.Start(psi) != null;
        }
        catch
        {
            return false;
        }
    }
#endif

    private static void FocusExistingPortal()
    {
        Process current = Process.GetCurrentProcess();
        foreach (Process process in Process.GetProcessesByName(current.ProcessName))
        {
            if (process.Id != current.Id && process.MainWindowHandle != IntPtr.Zero)
            {
                PortalRouter.FocusWindow(process.MainWindowHandle);
                break;
            }
        }
    }
}