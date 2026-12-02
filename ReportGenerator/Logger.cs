namespace SKSB_App.ReportGenerator;

using System;
using System.Diagnostics;
using System.IO;
using SKSB_App.Core.Diagnostics;

/// <summary>Thin adapter over the shared SKSB runtime trace log.</summary>
internal static class Logger
{
    public static void Log(string message) => AppLogger.Info(message);

    public static void LogException(string context, Exception ex)
    {
        AppLogger.Error($"{context}: {ex.GetType().Name} - {ex.Message}{Environment.NewLine}{ex.StackTrace}");
        if (ex.InnerException != null)
            AppLogger.Error($"{context} [inner]: {ex.InnerException.GetType().Name} - {ex.InnerException.Message}");
    }

    public static void OpenLog()
    {
        try
        {
            string path = AppLogger.LogFilePath;
            if (!File.Exists(path)) File.WriteAllText(path, $"--- Log started {DateTime.Now} ---{Environment.NewLine}");
            Process.Start(new ProcessStartInfo { FileName = path, UseShellExecute = true });
        }
        catch { }
    }
}
