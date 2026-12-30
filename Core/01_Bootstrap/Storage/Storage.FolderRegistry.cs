namespace SKSB_App.Core.Bootstrap.Storage;

using System;
using System.Text.RegularExpressions;

public static class FolderRegistry
{
    // Canonical deployed runtime path for clients / Release
    private static readonly string ReleaseRootPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "SKSB_App"
    );

    // Development source repository root for Debug
    private static readonly string CodesRootPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
        "codes",
        "SKSB_App"
    );

#if DEBUG
    // In Debug: Root is strictly the active solution codebase root (Documents\codes\SKSB_App)
    private static readonly string SolutionRoot = ResolveDebugSolutionRoot();
    public static AppFolder SKSB_App { get; } = new AppFolder(SolutionRoot);
    public static AppFolder Templates { get; } = new AppFolder(ResolveFolder("Templates"));
    public static AppFolder AddIns { get; } = new AppFolder(ResolveFolder("AddIns"));
    public static AppFolder Data { get; } = new AppFolder(ResolveFolder("Data", ReleaseRootPath));
#else
    // In Release: Root is strictly the client deployment directory (%LOCALAPPDATA%\SKSB_App)
    public static AppFolder SKSB_App { get; } = new AppFolder(ReleaseRootPath);
    public static AppFolder AddIns { get; } = new AppFolder(Path.Combine(ReleaseRootPath, "AddIns"));
    public static AppFolder Templates { get; } = new AppFolder(Path.Combine(ReleaseRootPath, "Templates"));
    public static AppFolder Data { get; } = new AppFolder(Path.Combine(ReleaseRootPath, "Data"));
#endif

    private static string ResolveFolder(string subFolder, string? fallbackRoot = null)
    {
#if DEBUG
        if (!string.IsNullOrEmpty(SolutionRoot) && Directory.Exists(SolutionRoot))
        {
            string slnPath = Path.Combine(SolutionRoot, subFolder);
            if (Directory.Exists(slnPath)) return slnPath;
        }

        string directCodesPath = Path.Combine(CodesRootPath, subFolder);
        if (Directory.Exists(directCodesPath)) return directCodesPath;

        return Path.Combine(fallbackRoot ?? AppContext.BaseDirectory, subFolder);
#else
        return Path.Combine(ReleaseRootPath, subFolder);
#endif
    }

#if DEBUG
    private static string ResolveDebugSolutionRoot()
    {
        string? envRoot = Environment.GetEnvironmentVariable("SKSB_SOLUTION_ROOT");
        if (!string.IsNullOrWhiteSpace(envRoot) && Directory.Exists(envRoot))
        {
            return envRoot;
        }

        try
        {
            string markerPath = Path.Combine(AppContext.BaseDirectory, ".sksb_solution_root");
            if (File.Exists(markerPath))
            {
                string? markerRoot = File.ReadLines(markerPath).FirstOrDefault()?.Trim();
                if (!string.IsNullOrWhiteSpace(markerRoot) && Directory.Exists(markerRoot))
                {
                    return markerRoot;
                }
            }
        }
        catch { }

        var startDirs = new List<string?>();
        try { startDirs.Add(Path.GetDirectoryName(ExcelDna.Integration.ExcelDnaUtil.XllPath)); } catch { }
        startDirs.Add(AppContext.BaseDirectory);

        foreach (var startDir in startDirs)
        {
            if (string.IsNullOrWhiteSpace(startDir)) continue;
            try
            {
                var dir = new DirectoryInfo(startDir);
                while (dir != null)
                {
                    if (dir.GetFiles("*.sln").Length > 0 ||
                        dir.GetFiles("*.slnx").Length > 0 ||
                        dir.GetDirectories(".git").Length > 0 ||
                        dir.GetFiles(".git").Length > 0)
                    {
                        return dir.FullName;
                    }
                    dir = dir.Parent;
                }
            }
            catch { }
        }

        // Hard fallback to codes repository root
        if (Directory.Exists(CodesRootPath))
        {
            return CodesRootPath;
        }

        return AppContext.BaseDirectory;
    }
#endif
}

public static class ModuleRegistry
{
    public static TemplateAddInPair ScheduleManager { get; } = CreateDefault("ScheduleManager");
    public static TemplateAddInPair StaffManager { get; } = CreateDefault("StaffManager");
    public static TemplateAddInPair ProjectManager { get; } = CreateDefault("ProjectManager");
    public static TemplateAddInPair VehicleManager { get; } = CreateDefault("VehicleManager");
    public static TemplateAddInPair ClaimManager { get; } = CreateDefault("ClaimManager");
    public static TemplateAddInPair CompanyManager { get; } = CreateDefault("CompanyManager");
    public static TemplateAddInPair InventoryManager { get; } = CreateDefault("InventoryManager");
    public static TemplateAddInPair FinanceManager { get; } = CreateDefault("FinanceManager");
    public static TemplateAddInPair LedgerManager { get; } = CreateDefault("LedgerManager");
    public static TemplateAddInPair ReportGenerator { get; } = new("iJob_Report_Template.xltx", "ReportGenerator-AddIn");

    public static TemplateAddInPair CreateDefault(string moduleName)
    {
        string snake = Regex.Replace(moduleName, "([a-z])([A-Z])", "$1_$2");
        return new TemplateAddInPair(
            template: $"{snake}_Template.xltx",
            addIn: $"{moduleName}-AddIn"
        );
    }
}