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

        if (TryRelaunchFromShadow()) return 0;
#endif
#if DEBUG
        string mutexName = GetPortalMutexName();
#else
        string mutexName = PortalMutexName;
#endif
        using var mutex = new Mutex(true, mutexName, out bool isInitialInstance);
        if (!isInitialInstance)
        {
            FocusExistingPortal();
            return 0;
        }

        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        AutoBugReporter.InstallForPortal();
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
        var initialAuth = PortalForm.ResolveInitialSession();
        if (initialAuth == null) return 0;
        Application.Run(new PortalForm(initialAuth));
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
    private static string GetPortalMutexName()
    {
        try
        {
            string root = SKSB_App.Core.Bootstrap.Storage.FolderRegistry.SKSB_App.GetPath();
            string normalized = Path.GetFullPath(root).TrimEnd('\\', '/').ToLowerInvariant();
            byte[] hash = System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(normalized));
            string shortHash = Convert.ToHexString(hash)[..12];
            return $"Global\\SKSB_App_Portal_Debug_{shortHash}_Mutex";
        }
        catch
        {
            return PortalMutexName;
        }
    }

    private static bool TryRelaunchFromShadow()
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