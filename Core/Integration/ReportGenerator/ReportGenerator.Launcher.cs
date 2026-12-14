namespace SKSB_App.Core.Integration.ReportGenerator;

using System.Diagnostics;
using Microsoft.Win32;
using SKSB_App.Core.Bootstrap.Environment;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Diagnostics;

public sealed record ReportLaunchContext(
    string ProjectCode,
    long? FileId = null,
    string Category = "Report",
    string SourceModule = "ProjectManager");

public static class ReportGeneratorLauncher
{
    private const string TemplateFileName = "iJob_Report_Template.xltx";

    private static readonly string[] EditableExtensions = { ".xlsx", ".xlsm", ".xls", ".xltx" };

    public static bool IsEditableExcelFile(string filePath, bool isReadOnly = false)
    {
        if (isReadOnly || string.IsNullOrWhiteSpace(filePath)) return false;

        string ext = Path.GetExtension(filePath);
        if (!EditableExtensions.Contains(ext, StringComparer.OrdinalIgnoreCase)) return false;

        try
        {
            if (File.Exists(filePath) && (File.GetAttributes(filePath) & FileAttributes.ReadOnly) != 0)
                return false;
        }
        catch { return false; }

        return true;
    }

    public static void OpenFile(string workbookPath, ReportLaunchContext context)
    {
        if (string.IsNullOrWhiteSpace(workbookPath) || !File.Exists(workbookPath))
            throw new FileNotFoundException($"Workbook not found at:\n{workbookPath}", workbookPath);

        string excelPath = ResolveExcel();
        string addInPath = ResolveAddIn();

        Launch(excelPath, $"/x \"{workbookPath}\" \"{addInPath}\"", context);
        AppLogger.Info($"[ReportGenerator] Opened '{workbookPath}' (project={context.ProjectCode}, fileId={context.FileId}, source={context.SourceModule}).");
    }

    public static void OpenNewReport(ReportLaunchContext context, string? customTemplatePath = null)
    {
        string excelPath = ResolveExcel();
        string templatePath = ResolveTemplate(customTemplatePath);
        string addInPath = ResolveAddIn();

        Launch(excelPath, $"/x /t \"{templatePath}\" \"{addInPath}\"", context);
        AppLogger.Info($"[ReportGenerator] New report from '{templatePath}' (project={context.ProjectCode}, source={context.SourceModule}).");
    }

    // =========================================================================
    // Helpers
    // =========================================================================
    private static void Launch(string excelPath, string arguments, ReportLaunchContext context)
    {
        var startInfo = new ProcessStartInfo
        {
            FileName = excelPath,
            Arguments = arguments,
            UseShellExecute = false
        };
        startInfo.Environment.Remove("SKSB_MANAGER_SESSION");
        startInfo.Environment["SKSB_REPORT_PROJECT_CODE"]= context.ProjectCode ?? string.Empty;
        startInfo.Environment["SKSB_REPORT_FILE_ID"] = context.FileId?.ToString() ?? string.Empty;
        startInfo.Environment["SKSB_REPORT_CATEGORY"] = context.Category ?? string.Empty;
        startInfo.Environment["SKSB_REPORT_SOURCE_MODULE"] = context.SourceModule ?? string.Empty;

        Process.Start(startInfo);
    }

    private static string ResolveExcel()
    {
        string excelPath = ExcelRegistry.ExcelPath;
        if (string.IsNullOrEmpty(excelPath) || !File.Exists(excelPath))
            throw new FileNotFoundException("Excel installation could not be detected on this workstation.", excelPath);
        return excelPath;
    }

    private static string ResolveAddIn()
    {
        string addInPath = TemplateAddInPair.ResolveAddInPath(ModuleRegistry.ReportGenerator.AddIn());
        if (!File.Exists(addInPath))
            throw new FileNotFoundException($"Report Generator add-in not found at:\n{addInPath}", addInPath);

#if DEBUG
        addInPath = StageDebugShadow(addInPath);
#endif
        return addInPath;
    }

    private static string ResolveTemplate(string? customTemplatePath)
    {
        if (!string.IsNullOrWhiteSpace(customTemplatePath) && File.Exists(customTemplatePath))
            return customTemplatePath;

#if !DEBUG
        string custom = Path.Combine(FolderRegistry.Templates.GetPath(), "Custom", TemplateFileName);
        if (File.Exists(custom)) return custom;
#endif

        string standard = FolderRegistry.Templates.GetFilePath(TemplateFileName);
        if (!File.Exists(standard))
            throw new FileNotFoundException($"Template file not found at:\n{standard}", standard);
        return standard;
    }

#if DEBUG
    private static string StageDebugShadow(string addInPath)
    {
        try
        {
            string shadowRoot = Path.Combine(Path.GetTempPath(), "SKSB_Debug_Shadow");
            string solutionRoot = FolderRegistry.SKSB_App.GetPath();
            Directory.CreateDirectory(shadowRoot);
            EnsureDebugTrustedLocations(shadowRoot, solutionRoot);

            string sessionDir = Path.Combine(shadowRoot,
                $"ReportGenerator_{DateTime.UtcNow:yyyyMMdd_HHmmss_fff}_{Guid.NewGuid().ToString("N")[..6]}");
            Directory.CreateDirectory(sessionDir);

            foreach (string file in Directory.GetFiles(Path.GetDirectoryName(addInPath)!))
                File.Copy(file, Path.Combine(sessionDir, Path.GetFileName(file)), overwrite: true);

            File.WriteAllText(Path.Combine(sessionDir, ".sksb_solution_root"), solutionRoot);
            return Path.Combine(sessionDir, Path.GetFileName(addInPath));
        }
        catch
        {
            return addInPath;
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
}
