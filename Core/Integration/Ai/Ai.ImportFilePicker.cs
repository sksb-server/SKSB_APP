namespace SKSB_App.Core.Integration.Ai;

using System.IO;

/// <summary>Folder-based file picker shared by the bulk AI import flows.</summary>
public static class ImportFilePicker
{
    public static string[] PickFolderFiles(string dialogTitle, string messageBoxTitle, string itemNounPlural)
    {
        string root;
        using (var dlg = new FolderBrowserDialog
        {
            Description = dialogTitle,
            UseDescriptionForTitle = true,
            ShowNewFolderButton = false
        })
        {
            if (dlg.ShowDialog() != DialogResult.OK || string.IsNullOrWhiteSpace(dlg.SelectedPath))
                return Array.Empty<string>();
            root = dlg.SelectedPath;
        }

        bool recursive = false;
        if (HasVisibleSubdirectories(root))
        {
            var answer = MessageBox.Show(
                "The selected folder contains subfolders. Include supported files in subfolders as well?\n\n• Yes — Include subfolders\n• No — Top-level folder only",
                messageBoxTitle, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Cancel) return Array.Empty<string>();
            recursive = answer == DialogResult.Yes;
        }

        var found = new List<string>();
        var pending = new Stack<string>();
        pending.Push(root);
        while (pending.Count > 0)
        {
            var dir = pending.Pop();
            try
            {
                foreach (var f in Directory.EnumerateFiles(dir))
                {
                    try
                    {
                        var name = Path.GetFileName(f);
                        if (name.StartsWith("~$", StringComparison.Ordinal)) continue;
                        var attrs = File.GetAttributes(f);
                        if ((attrs & (FileAttributes.Hidden | FileAttributes.System)) != 0) continue;
                        if (GeminiClient.GetDocumentMimeType(f) == null) continue;
                        found.Add(f);
                    }
                    catch (UnauthorizedAccessException) { }
                    catch (IOException) { }
                }
                if (recursive)
                {
                    foreach (var sub in Directory.EnumerateDirectories(dir))
                    {
                        try
                        {
                            if ((File.GetAttributes(sub) & (FileAttributes.Hidden | FileAttributes.System)) != 0) continue;
                            pending.Push(sub);
                        }
                        catch (UnauthorizedAccessException) { }
                        catch (IOException) { }
                    }
                }
            }
            catch (UnauthorizedAccessException) { }
            catch (IOException) { }
        }

        var files = found.OrderBy(p => p, StringComparer.OrdinalIgnoreCase).ToArray();
        var folderName = Path.GetFileName(root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
        if (string.IsNullOrEmpty(folderName)) folderName = root;

        if (files.Length == 0)
        {
            MessageBox.Show(
                $"No supported PDF or image files (.pdf, .jpg, .jpeg, .png, .webp) were found in '{folderName}'.",
                messageBoxTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return Array.Empty<string>();
        }

        int pdfs = files.Count(f => string.Equals(Path.GetExtension(f), ".pdf", StringComparison.OrdinalIgnoreCase));
        int images = files.Length - pdfs;
        var parts = new List<string>();
        if (pdfs > 0) parts.Add($"{pdfs} PDF{(pdfs == 1 ? "" : "s")}");
        if (images > 0) parts.Add($"{images} image{(images == 1 ? "" : "s")}");
        var summary = string.Join(", ", parts);

        var msg = $"Found {files.Length} supported file(s) in '{folderName}' ({summary}).";
        if (files.Length > 50)
            msg += "\n\nNote: This folder contains many files and may take several minutes to process.";
        msg += $"\n\nImport these {itemNounPlural} now?";

        return MessageBox.Show(msg, messageBoxTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes
            ? files
            : Array.Empty<string>();
    }

    private static bool HasVisibleSubdirectories(string root)
    {
        try
        {
            foreach (var sub in Directory.EnumerateDirectories(root))
            {
                try
                {
                    if ((File.GetAttributes(sub) & (FileAttributes.Hidden | FileAttributes.System)) == 0) return true;
                }
                catch (UnauthorizedAccessException) { }
                catch (IOException) { }
            }
        }
        catch (UnauthorizedAccessException) { }
        catch (IOException) { }
        return false;
    }
}
