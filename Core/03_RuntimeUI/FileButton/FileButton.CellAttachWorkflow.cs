namespace SKSB_App.Core.RuntimeUI.FileButton;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// SHARED MODAL ATTACH / OPEN / REPLACE / DETACH WORKFLOW FOR A FILE CELL
// =========================================================================
/// <summary>Per-click callbacks that bind <see cref="FileCellAttachWorkflow"/> to one manager's row identity and coordinator.</summary>
public sealed class FileCellAttachOptions
{
    public string Title { get; init; } = "Source File";
    public string PickerTitle { get; init; } = "Select source file";
    public string PickerFilter { get; init; } = FileShellHelper.DefaultFilter;
    public string LogTag { get; init; } = "Files";

    /// <summary>Server link of the clicked row (FileId null/0 = none).</summary>
    public required Func<(long? FileId, string Name)> GetServerFile { get; init; }
    public required Func<bool> HasPending { get; init; }
    public required Func<bool> IsSavedRow { get; init; }

    /// <summary>When false and nothing is linked/queued, the click is ignored.</summary>
    public required Func<bool> HasRowIdentity { get; init; }

    /// <summary>Returns false (after showing its own message) when attaching is not yet allowed.</summary>
    public Func<bool>? PreAttachCheck { get; init; }

    public required Action<long, string> OpenServerFile { get; init; }

    /// <summary>Detaches the server file from the row; returns success.</summary>
    public required Func<bool> DetachServerFile { get; init; }

    public required Action RemovePending { get; init; }

    /// <summary>Label after the queued file is removed: <see cref="FileButtonCellStyler.DraftAttachLabel"/> or <see cref="FileButtonCellStyler.AttachLabel"/>.</summary>
    public required Func<string> LabelAfterRemovePending { get; init; }

    /// <summary>Saved row + online: upload and link; returns ok/error.</summary>
    public required Func<string, (bool Ok, string Error)> UploadAndLink { get; init; }

    /// <summary>Queues the file locally (unsaved or offline row).</summary>
    public required Action<string> QueueLocal { get; init; }

    public required Action<string> WriteLabel { get; init; }
}

public static class FileCellAttachWorkflow
{
    /// <summary>Handles one double-click on a file cell. Always call on the Excel macro thread.</summary>
    public static void Run(FileCellAttachOptions o)
    {
        var (fileId, name) = o.GetServerFile();
        bool pending = o.HasPending();

        SheetOperations.UnfreezeForModal();
        if (fileId is > 0)
        {
            var r = MessageBox.Show($"'{name}'\n\nYes = Open file\nNo = Detach file from this row\nCancel = Do nothing",
                o.Title, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (r == DialogResult.Yes) o.OpenServerFile(fileId.Value, name);
            else if (r == DialogResult.No) Detach(o);
        }
        else if (pending)
        {
            var r = MessageBox.Show("A file is queued for upload on this row.\n\nYes = Remove the queued file\nNo = Replace it with another file",
                o.Title, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (r == DialogResult.Yes)
            {
                o.RemovePending();
                o.WriteLabel(o.LabelAfterRemovePending());
            }
            else if (r == DialogResult.No) Attach(o);
        }
        else if (o.HasRowIdentity())
        {
            Attach(o);
        }
    }

    private static void Detach(FileCellAttachOptions o)
    {
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show("Detaching a file requires a server connection.", o.Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        bool ok;
        try { ok = o.DetachServerFile(); }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{o.LogTag}] Detach failed: {ex.Message}");
            ok = false;
        }
        if (!ok)
        {
            MessageBox.Show("Could not detach the file from this row.", o.Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        o.WriteLabel(FileButtonCellStyler.AttachLabel);
    }

    private static void Attach(FileCellAttachOptions o)
    {
        if (o.PreAttachCheck != null && !o.PreAttachCheck()) return;

        string? path = FileShellHelper.PickSingleFile(o.PickerTitle, o.PickerFilter);
        if (path == null) return;

        string label;
        if (o.IsSavedRow() && !ServerEnvironment.IsOffline)
        {
            var (ok, err) = o.UploadAndLink(path);
            if (!ok)
            {
                MessageBox.Show($"Could not attach the file: {err}", o.Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var (fileId, name) = o.GetServerFile();
            label = "▸ " + (string.IsNullOrWhiteSpace(name) ? $"File #{fileId}" : name);
        }
        else
        {
            o.QueueLocal(path);
            label = FileButtonCellStyler.PendingLabel;
        }
        o.WriteLabel(label);
    }
}
