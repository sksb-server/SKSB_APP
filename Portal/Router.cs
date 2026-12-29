namespace SKSB_App.Portal;

using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;
using SKSB_App.Core.Bootstrap.Environment;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Progress;

public static class PortalRouter
{
    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(
        ref Guid rclsid,
        IntPtr pvReserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object ppunk
    );

    [DllImport("ole32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void CLSIDFromProgID(
        [MarshalAs(UnmanagedType.LPWStr)] string progId,
        out Guid clsid
    );

    private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

    [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
    private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
    private static extern int GetWindowTextLength(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsIconic(IntPtr hWnd);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    private const int SW_RESTORE = 9;
    private static readonly TimeSpan LaunchGracePeriod = TimeSpan.FromSeconds(15);

    private static readonly object _launchLock = new();
    private static readonly Dictionary<string, (Process Process, DateTime LaunchedAtUtc)> _activeLaunches
        = new(StringComparer.OrdinalIgnoreCase);

    public enum LaunchOutcome { Started, FocusedExisting, AlreadyLaunching, Failed }

    public readonly record struct LaunchResult(LaunchOutcome Outcome, Process? Process);

    public static void Launch(TemplateAddInPair pair, bool editTemplate = false) => _ = LaunchWithTracking(pair, editTemplate);

    public static LaunchResult LaunchWithTracking(TemplateAddInPair pair, bool editTemplate = false, string? handoffEventName = null, string? startupGuidePipeName = null, string? startupGuideClosedEventName = null)
    {
        string excelPath = ExcelRegistry.ExcelPath;
        if (string.IsNullOrEmpty(excelPath) || !File.Exists(excelPath))
        {
            MessageBox.Show("Excel installation could not be detected on this workstation.",
                            "Missing Excel", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return new LaunchResult(LaunchOutcome.Failed, null);
        }

        try
        {
            lock (_launchLock)
            {
            string templateFileName = pair.Template();
            string templateBaseName = Path.GetFileNameWithoutExtension(templateFileName);

            string launchKey = editTemplate ? $"{templateBaseName}::edit" : templateBaseName;

            // 1. Check if an Excel window with this specific workbook is already open
            if (TryFocusExistingWorkbook(templateBaseName, editTemplate))
            {
                return new LaunchResult(LaunchOutcome.FocusedExisting, null); // already active, brought to front
            }

            // 1b. Guard against a launch still booting (workbook window not yet visible)
            if (_activeLaunches.TryGetValue(launchKey, out var entry))
            {
                bool exited;
                try { exited = entry.Process.HasExited; }
                catch { exited = true; }

                if (!exited && (DateTime.UtcNow - entry.LaunchedAtUtc) < LaunchGracePeriod)
                {
                    try
                    {
                        entry.Process.Refresh();
                        if (entry.Process.MainWindowHandle != IntPtr.Zero)
                            FocusWindow(entry.Process.MainWindowHandle);
                    }
                    catch { }
                    return new LaunchResult(LaunchOutcome.AlreadyLaunching, null);
                }

                try { entry.Process.Dispose(); } catch { }
                _activeLaunches.Remove(launchKey);
            }

            // 2. Resolve Template & Target Add-In paths
            string templatePath = ResolveTemplatePath(templateFileName, editTemplate);
            string addInPath = TemplateAddInPair.ResolveAddInPath(pair.AddIn());

            // 3. Resolve Core Add-In path so it loads alongside every manager
            string coreAddInName = ExcelRegistry.OfficeBitness.Equals(Bitness.Win32)
                ? "Core-AddIn.xll"
                : "Core-AddIn64.xll";
            string coreAddInPath = TemplateAddInPair.ResolveAddInPath(coreAddInName);

            if (!File.Exists(templatePath))
                throw new FileNotFoundException($"Template file not found at:\n{templatePath}", templatePath);
            if (!File.Exists(addInPath))
                throw new FileNotFoundException($"Module Add-in not found at:\n{addInPath}", addInPath);
            if (!File.Exists(coreAddInPath))
                throw new FileNotFoundException($"Core Add-in not found at:\n{coreAddInPath}", coreAddInPath);

#if DEBUG
            (coreAddInPath, addInPath) = StageDebugShadowAddIns(coreAddInPath, addInPath, templateBaseName);
#endif

            // 4. Use /x to force an isolated Excel process, preventing add-in cross-contamination
            var startInfo = new ProcessStartInfo
            {
                FileName = excelPath,
                Arguments = editTemplate
                    ? $"/x \"{templatePath}\" \"{coreAddInPath}\" \"{addInPath}\""
                    : $"/x /t \"{templatePath}\" \"{coreAddInPath}\" \"{addInPath}\"",
                UseShellExecute = false
            };
            if (!string.IsNullOrEmpty(handoffEventName))
                startInfo.Environment[LoadingOverlay.LaunchHandoffEnvVar] = handoffEventName;
            if (!string.IsNullOrEmpty(startupGuidePipeName))
                startInfo.Environment[StartupGuideIpc.PipeEnvVar] = startupGuidePipeName;
            if (!string.IsNullOrEmpty(startupGuideClosedEventName))
                startInfo.Environment[StartupGuideIpc.ClosedEventEnvVar] = startupGuideClosedEventName;
            startInfo.Environment["SKSB_MANAGER_SESSION"] = "1";

            Process? started = Process.Start(startInfo);
            if (started == null) return new LaunchResult(LaunchOutcome.Failed, null);
            _activeLaunches[launchKey] = (started, DateTime.UtcNow);
            return new LaunchResult(LaunchOutcome.Started, started);
            }
        }
        catch (FileNotFoundException fnf)
        {
            MessageBox.Show($"File missing:\n{fnf.FileName}",
                            "Launch Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return new LaunchResult(LaunchOutcome.Failed, null);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Failed to dispatch module:\n{ex.Message}",
                            "Execution Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return new LaunchResult(LaunchOutcome.Failed, null);
        }
    }

#if DEBUG
    // =========================================================================
    // DEBUG SHADOW COPY (shared by module add-ins and the Portal relaunch)
    // =========================================================================
    internal static string DebugShadowRoot => Path.Combine(Path.GetTempPath(), "SKSB_Debug_Shadow");

    /// <summary>
    /// Copies every file of <paramref name="sourceDirectories"/> into a fresh <c>SKSB_Debug_Shadow\{sessionFolderName}</c>
    /// folder (so builds never hit locked binaries) and returns that folder. Throws on failure; callers fall back.
    /// </summary>
    internal static string StageDebugShadowDirectory(
        string sessionFolderName, string cleanupPattern, bool registerExcelTrustedLocations, params string[] sourceDirectories)
    {
        string shadowRoot = DebugShadowRoot;
        string solutionRoot = FolderRegistry.SKSB_App.GetPath();
        Environment.SetEnvironmentVariable("SKSB_SOLUTION_ROOT", solutionRoot);
        Directory.CreateDirectory(shadowRoot);

        if (registerExcelTrustedLocations) EnsureDebugTrustedLocations(shadowRoot, solutionRoot);

        // Best-effort sweep: folders in use by running Excel/Portal are locked and skipped.
        CleanupUnusedShadowDirectories(shadowRoot, cleanupPattern);

        string sessionDir = Path.Combine(shadowRoot, sessionFolderName);
        Directory.CreateDirectory(sessionDir);

        foreach (string srcDir in sourceDirectories.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            foreach (string file in Directory.GetFiles(srcDir))
            {
                File.Copy(file, Path.Combine(sessionDir, Path.GetFileName(file)), overwrite: true);
            }
        }

        File.WriteAllText(Path.Combine(sessionDir, ".sksb_solution_root"), solutionRoot);
        return sessionDir;
    }

    private static (string CoreAddInPath, string ModuleAddInPath) StageDebugShadowAddIns(
        string coreAddInPath, string moduleAddInPath, string moduleBaseName)
    {
        try
        {
            string sessionDir = StageDebugShadowDirectory(
                $"{moduleBaseName}_{DateTime.UtcNow:yyyyMMdd_HHmmss_fff}_{Guid.NewGuid().ToString("N")[..6]}",
                cleanupPattern: "*",
                registerExcelTrustedLocations: true,
                Path.GetDirectoryName(coreAddInPath)!,
                Path.GetDirectoryName(moduleAddInPath)!);

            return (Path.Combine(sessionDir, Path.GetFileName(coreAddInPath)),
                    Path.Combine(sessionDir, Path.GetFileName(moduleAddInPath)));
        }
        catch
        {
            return (coreAddInPath, moduleAddInPath);
        }
    }

    internal static void CleanupUnusedShadowDirectories(string shadowRoot, string searchPattern = "*")
    {
        if (!Directory.Exists(shadowRoot)) return;

        string[] dirs;
        try { dirs = Directory.GetDirectories(shadowRoot, searchPattern); }
        catch { return; }

        foreach (string dir in dirs)
        {
            try
            {
                // Deletion is not atomic: skip the whole directory if any file is in use.
                foreach (string file in Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories))
                {
                    using (File.Open(file, FileMode.Open, FileAccess.Read, FileShare.None)) { }
                }

                string trashDir = dir.EndsWith(".deleting", StringComparison.OrdinalIgnoreCase) ? dir : $"{dir}.deleting";
                if (!string.Equals(dir, trashDir, StringComparison.OrdinalIgnoreCase)) Directory.Move(dir, trashDir);
                Directory.Delete(trashDir, recursive: true);
            }
            catch { }
        }
    }

    private static void EnsureDebugTrustedLocations(string shadowRoot, string solutionRoot)
    {
        foreach (string ver in new[] { "16.0", "15.0" })
        {
            try
            {
                if (ver == "15.0")
                {
                    using var probe = Registry.CurrentUser.OpenSubKey($@"Software\Microsoft\Office\{ver}\Excel");
                    if (probe == null) continue;
                }

                string basePath = $@"Software\Microsoft\Office\{ver}\Excel\Security\Trusted Locations";
                RegisterTrustedLocation(basePath, "SKSB_App_DebugShadow", shadowRoot, "SKSB_App Debug Shadow");
                RegisterTrustedLocation(basePath, "SKSB_App_DebugRepo", solutionRoot, "SKSB_App Debug Repo");
                string releaseRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App");
                if (Directory.Exists(releaseRoot))
                    RegisterTrustedLocation(basePath, "SKSB_App", releaseRoot, "SKSB_App");
            }
            catch { }
        }
    }

    private static void RegisterTrustedLocation(string basePath, string name, string path, string description)
    {
        using var key = Registry.CurrentUser.CreateSubKey($@"{basePath}\{name}");
        key?.SetValue("Path", path, RegistryValueKind.String);
        key?.SetValue("AllowSubfolders", 1, RegistryValueKind.DWord);
        key?.SetValue("Description", description, RegistryValueKind.String);
    }
#endif

    private static string ResolveTemplatePath(string templateFileName, bool editTemplate)
    {
#if DEBUG
        // 1. Check Codes Root: Documents\codes\SKSB_App\Templates\<file>
        string codesTemplates = Path.Combine(FolderRegistry.SKSB_App.GetPath(), "Templates", templateFileName);
        if (File.Exists(codesTemplates)) return codesTemplates;

        // 2. Check explicit MyDocuments\codes\SKSB_App\Templates
        string directCodes = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "codes", "SKSB_App", "Templates", templateFileName);
        if (File.Exists(directCodes)) return directCodes;

        // 3. Check AppContext.BaseDirectory\Templates
        string binTemplates = Path.Combine(AppContext.BaseDirectory, "Templates", templateFileName);
        if (File.Exists(binTemplates)) return binTemplates;

        return codesTemplates;
#else
        // Release: personal copy in Templates\Custom overrides the company default.
        string defaultPath = FolderRegistry.Templates.GetFilePath(templateFileName, mustExist: true);
        string customDir = CustomTemplatesDirectory;
        string customPath = Path.Combine(customDir, templateFileName);
        if (editTemplate)
        {
            Directory.CreateDirectory(customDir);
            if (!File.Exists(customPath) && File.Exists(defaultPath))
                File.Copy(defaultPath, customPath);
            return customPath;
        }
        return File.Exists(customPath) ? customPath : defaultPath;
#endif
    }

    /// <summary>Per-user roaming folder when signed in; legacy shared Templates\Custom only when unauthenticated.</summary>
    public static string CustomTemplatesDirectory
    {
        get
        {
            string? user = AuthContext.CurrentSession?.Username;
            return string.IsNullOrWhiteSpace(user)
                ? Path.Combine(FolderRegistry.Templates.GetPath(), "Custom")
                : TemplateSyncService.GetUserTemplatesDirectory(user);
        }
    }

    public static bool HasAnyCustomTemplates()
    {
#if DEBUG
        return false;
#else
        try
        {
            return Directory.Exists(CustomTemplatesDirectory)
                && Directory.EnumerateFiles(CustomTemplatesDirectory, "*.xlt*").Any();
        }
        catch { return false; }
#endif
    }

    public static int ResetCustomTemplates(out string? error)
    {
        error = null;
        int deleted = 0;
        bool locked = false;
        try
        {
            if (!Directory.Exists(CustomTemplatesDirectory)) return 0;
            foreach (string file in Directory.GetFiles(CustomTemplatesDirectory, "*.xlt*"))
            {
                try { File.Delete(file); deleted++; }
                catch (IOException) { locked = true; }
                catch (UnauthorizedAccessException) { locked = true; }
            }
        }
        catch (Exception ex)
        {
            error = $"Could not reset templates:\n{ex.Message}";
            return deleted;
        }
        if (locked)
            error = "Some templates are in use and could not be reset. Please close Excel and try again.";
        else
        {
            var session = AuthContext.CurrentSession;
            if (session != null && !ServerEnvironment.IsOffline)
            {
                try { TemplateSyncService.DeleteAllUserTemplates(session.UserId, session.Username); }
                catch { /* local reset succeeded; roaming copy clears on next online reset */ }
            }
        }
        return deleted;
    }

    // =========================================================================
    // OPEN MANAGER DETECTION / CLOSE (Switch User)
    // =========================================================================
    private const uint WM_CLOSE = 0x0010;

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

    private static readonly (string Key, string Display, string Needle)[] ManagerWindowNames =
    [
        (ManagerKeys.Schedule, "Schedule Manager", StripTemplateSuffix(Path.GetFileNameWithoutExtension(ModuleRegistry.ScheduleManager.Template()))),
        (ManagerKeys.Project, "Project Manager", StripTemplateSuffix(Path.GetFileNameWithoutExtension(ModuleRegistry.ProjectManager.Template()))),
        (ManagerKeys.Staff, "Staff Manager", StripTemplateSuffix(Path.GetFileNameWithoutExtension(ModuleRegistry.StaffManager.Template()))),
        (ManagerKeys.Vehicle, "Vehicle Manager", StripTemplateSuffix(Path.GetFileNameWithoutExtension(ModuleRegistry.VehicleManager.Template()))),
        (ManagerKeys.Claim, "Claim Manager", StripTemplateSuffix(Path.GetFileNameWithoutExtension(ModuleRegistry.ClaimManager.Template()))),
        (ManagerKeys.Company, "Company Manager", StripTemplateSuffix(Path.GetFileNameWithoutExtension(ModuleRegistry.CompanyManager.Template()))),
        (ManagerKeys.Inventory, "Inventory Manager", StripTemplateSuffix(Path.GetFileNameWithoutExtension(ModuleRegistry.InventoryManager.Template()))),
    ];

    private static string StripTemplateSuffix(string name) =>
        name.EndsWith("_Template", StringComparison.OrdinalIgnoreCase) ? name[..^"_Template".Length] : name;

    private static (string Key, string Display)? MatchManager(string title)
    {
        foreach (var (key, display, needle) in ManagerWindowNames)
            if (title.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0) return (key, display);
        return null;
    }

    private static List<(IntPtr Hwnd, string Key, string Manager, bool IsTemplate)> FindManagerWindows()
    {
        var found = new List<(IntPtr, string, string, bool)>();
        EnumWindows((hWnd, _) =>
        {
            if (!IsWindowVisible(hWnd)) return true;
            int len = GetWindowTextLength(hWnd);
            if (len <= 0) return true;
            var sb = new StringBuilder(len + 1);
            GetWindowText(hWnd, sb, sb.Capacity);
            string title = sb.ToString();
            var mgr = MatchManager(title);
            if (mgr == null) return true;
            try
            {
                GetWindowThreadProcessId(hWnd, out uint pid);
                using var p = Process.GetProcessById((int)pid);
                if (p.ProcessName.Equals("EXCEL", StringComparison.OrdinalIgnoreCase)) found.Add((hWnd, mgr.Value.Key, mgr.Value.Display, IsTemplateWindowName(title)));
            }
            catch { }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    public static List<string> GetOpenSksbManagerNames()
    {
        var names = FindManagerWindows().Select(w => w.Manager).ToList();
        lock (_launchLock)
        {
            foreach (var (key, launch) in _activeLaunches)
            {
                try
                {
                    if (launch.Process.HasExited) continue;
                    var mgr = MatchManager(key);
                    if (mgr != null) names.Add(mgr.Value.Display);
                }
                catch { }
            }
        }
        return names.Distinct().ToList();
    }

    /// <summary>Manager keys with a visible Excel window (workbook vs template per <paramref name="editTemplate"/>). EnumWindows only, no COM.</summary>
    public static HashSet<string> GetOpenManagerKeys(bool editTemplate = false) =>
        new(FindManagerWindows().Where(w => w.IsTemplate == editTemplate).Select(w => w.Key), StringComparer.OrdinalIgnoreCase);

    public static bool CloseAllOpenManagers(out List<string> failedNames)
    {
        failedNames = new List<string>();
        foreach (var w in FindManagerWindows())
            PostMessage(w.Hwnd, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);

        var deadline = DateTime.UtcNow.AddSeconds(4);
        List<string> remaining;
        do
        {
            Thread.Sleep(250);
            remaining = FindManagerWindows().Select(w => w.Manager).Distinct().ToList();
        } while (remaining.Count > 0 && DateTime.UtcNow < deadline);

        failedNames = remaining;
        return remaining.Count == 0;
    }

    private static bool IsTemplateWindowName(string name) =>
        name.IndexOf(".xltx", StringComparison.OrdinalIgnoreCase) >= 0
        || name.IndexOf(".xltm", StringComparison.OrdinalIgnoreCase) >= 0;

    private static bool TryFocusExistingWorkbook(string targetWorkbookName, bool editTemplate)
    {
        string captionStem = StripTemplateSuffix(targetWorkbookName);
        bool Matches(string name) =>
            IsTemplateWindowName(name) == editTemplate
            && (name.IndexOf(targetWorkbookName, StringComparison.OrdinalIgnoreCase) >= 0
                || (!editTemplate && name.IndexOf(captionStem, StringComparison.OrdinalIgnoreCase) >= 0));

        try
        {
            object? xlAppObj = GetActiveObjectHelper("Excel.Application");
            if (xlAppObj != null)
            {
                dynamic xlApp = xlAppObj;
                object? workbooks = null;
                try
                {
                    workbooks = xlApp.Workbooks;
                    foreach (dynamic wb in (System.Collections.IEnumerable)workbooks!)
                    {
                        try
                        {
                            string wbName = wb.Name?.ToString() ?? string.Empty;
                            if (Matches(wbName))
                            {
                                wb.Activate();
                                xlApp.Visible = true;
                                IntPtr hwnd = new IntPtr((int)xlApp.Hwnd);
                                if (hwnd != IntPtr.Zero)
                                {
                                    FocusWindow(hwnd);
                                    return true;
                                }
                            }
                        }
                        finally
                        {
                            object? wbObj = wb;
                            if (wbObj != null && Marshal.IsComObject(wbObj)) Marshal.ReleaseComObject(wbObj);
                        }
                    }
                }
                finally
                {
                    if (workbooks != null && Marshal.IsComObject(workbooks)) Marshal.ReleaseComObject(workbooks);
                    if (Marshal.IsComObject(xlAppObj)) Marshal.ReleaseComObject(xlAppObj);
                }
            }
        }
        catch { }

        IntPtr foundHwnd = IntPtr.Zero;
        EnumWindows((hWnd, lParam) =>
        {
            if (!IsWindowVisible(hWnd)) return true;
            int length = GetWindowTextLength(hWnd);
            if (length > 0)
            {
                var sb = new StringBuilder(length + 1);
                GetWindowText(hWnd, sb, sb.Capacity);
                string title = sb.ToString();

                if (Matches(title))
                {
                    bool isExcel = false;
                    try
                    {
                        GetWindowThreadProcessId(hWnd, out uint pid);
                        isExcel = Process.GetProcessById((int)pid).ProcessName
                            .Equals("EXCEL", StringComparison.OrdinalIgnoreCase);
                    }
                    catch { }

                    if (isExcel)
                    {
                        foundHwnd = hWnd;
                        return false;
                    }
                }
            }
            return true;
        }, IntPtr.Zero);

        if (foundHwnd != IntPtr.Zero)
        {
            FocusWindow(foundHwnd);
            return true;
        }

        return false;
    }

    internal static void FocusWindow(IntPtr hWnd)
    {
        if (hWnd == IntPtr.Zero) return;
        if (IsIconic(hWnd)) ShowWindow(hWnd, SW_RESTORE);
        SetForegroundWindow(hWnd);
    }

    private static object? GetActiveObjectHelper(string progId)
    {
        try
        {
            CLSIDFromProgID(progId, out Guid clsid);
            GetActiveObject(ref clsid, IntPtr.Zero, out object obj);
            return obj;
        }
        catch
        {
            return null;
        }
    }
}