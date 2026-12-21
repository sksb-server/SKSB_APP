namespace SKSB_App.Core.Integration.Files;

using System.Diagnostics;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// TEMP-FILE PREVIEW, SHELL OPEN AND FILE PICKER HELPERS
// =========================================================================
public static class FileShellHelper
{
    public const string DefaultFilter = "All supported (*.*)|*.*";

    /// <summary>Strips invalid file-name characters; returns <paramref name="fallback"/> when nothing remains.</summary>
    public static string SafeFileName(string? raw, string fallback = "file")
    {
        string safe = string.Concat((raw ?? string.Empty).Split(Path.GetInvalidFileNameChars())).Trim();
        return safe.Length == 0 ? fallback : safe;
    }

    /// <summary>Writes bytes to <c>%TEMP%\subFolder\prefix_name</c> (deterministic path) and returns it.</summary>
    public static string WriteTempPreviewFile(string subFolder, string prefix, string? fileName, byte[] bytes)
    {
        string dir = Path.Combine(Path.GetTempPath(), subFolder);
        Directory.CreateDirectory(dir);
        string path = Path.Combine(dir, $"{SafeFileName(prefix, "file")}_{SafeFileName(fileName)}");
        if (File.Exists(path))
        {
            try { File.SetAttributes(path, File.GetAttributes(path) & ~FileAttributes.ReadOnly); } catch { }
        }
        File.WriteAllBytes(path, bytes);
        return path;
    }

    public static void OpenWithShell(string path)
        => Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });

    /// <summary>Downloads bytes, writes them to a temp file and opens it. Shows a message box when nothing could be downloaded.</summary>
    public static async Task OpenBytesInShellAsync(string subFolder, string prefix, string? fileName,
        Func<Task<byte[]?>> downloader, string logTag, string unavailableTitle = "Source File")
    {
        try
        {
            byte[]? bytes = await downloader().ConfigureAwait(false);
            if (bytes == null || bytes.Length == 0)
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show("The file could not be downloaded from the server.", unavailableTitle,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            OpenWithShell(WriteTempPreviewFile(subFolder, prefix, fileName, bytes));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{logTag}] Open file failed: {ex.Message}");
            SheetOperations.UnfreezeForModal();
            MessageBox.Show($"Could not open the file: {ex.Message}", unavailableTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    public static string? PickSingleFile(string title, string filter = DefaultFilter)
    {
        SheetOperations.UnfreezeForModal();
        using var dlg = new OpenFileDialog { Title = title, Filter = filter };
        return dlg.ShowDialog() == DialogResult.OK ? dlg.FileName : null;
    }

    public static string[] PickMultipleFiles(string title, string filter = DefaultFilter)
    {
        SheetOperations.UnfreezeForModal();
        using var dlg = new OpenFileDialog { Title = title, Filter = filter, Multiselect = true };
        return dlg.ShowDialog() == DialogResult.OK ? dlg.FileNames : Array.Empty<string>();
    }

    public static bool SaveBytesWithDialog(string suggestedFileName, byte[] bytes, string title = "Save File Copy")
    {
        SheetOperations.UnfreezeForModal();
        using var dlg = new SaveFileDialog { Title = title, FileName = SafeFileName(suggestedFileName), OverwritePrompt = true };
        if (dlg.ShowDialog() != DialogResult.OK) return false;
        File.WriteAllBytes(dlg.FileName, bytes);
        return true;
    }
}
