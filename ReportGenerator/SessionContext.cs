namespace SKSB_App.ReportGenerator;

using System;
using System.IO;
using System.Reflection;
using System.Text.Json;
using SKSB_App.Core.Bootstrap.Storage;

/// <summary>Launch context handed over by the Portal / other modules via environment variables.</summary>
public static class ReportSessionContext
{
    public static string ProjectCode { get; private set; } = string.Empty;
    public static string FileId { get; private set; } = string.Empty;
    public static string Category { get; private set; } = string.Empty;
    public static string SourceModule { get; private set; } = string.Empty;

    public static void Load()
    {
        ProjectCode = Read("SKSB_REPORT_PROJECT_CODE");
        FileId = Read("SKSB_REPORT_FILE_ID");
        Category = Read("SKSB_REPORT_CATEGORY");
        SourceModule = Read("SKSB_REPORT_SOURCE_MODULE");
        Logger.Log($"[ReportSession] Project='{ProjectCode}' FileId='{FileId}' Category='{Category}' Source='{SourceModule}'");
    }

    private static string Read(string name) => Environment.GetEnvironmentVariable(name)?.Trim() ?? string.Empty;

    /// <summary>App version from version.json in the SKSB_App root; falls back to the assembly version.</summary>
    public static string ResolveVersion()
    {
        try
        {
            string file = Path.Combine(FolderRegistry.SKSB_App.GetPath(), "version.json");
            if (File.Exists(file))
            {
                using var doc = JsonDocument.Parse(File.ReadAllText(file));
                if (doc.RootElement.TryGetProperty("version", out var prop))
                {
                    string? ver = prop.GetString();
                    if (!string.IsNullOrWhiteSpace(ver)) return ver.Trim().TrimStart('v');
                }
            }
        }
        catch { }
        return Assembly.GetExecutingAssembly().GetName().Version?.ToString(3) ?? "unknown";
    }
}
