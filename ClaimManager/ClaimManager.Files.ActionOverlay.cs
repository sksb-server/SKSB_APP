namespace SKSB_App.ClaimManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// ClaimsTable[Receipt File] CELLS -> SELECT IN SERVER FILE TREE
// =========================================================================
internal static class ClaimFileActionOverlay
{
    private static readonly FileActionOverlayHost OverlayHost = new("ClaimFiles", TryMatchDoubleClick, OnSelectionChange)
    {
        WorkbookGuard = sh => SheetOperations.IsModuleWorkbook((object)sh.Parent, Events.ClaimSyncDescriptor)
    };

    public static void Register() => OverlayHost.Register();

    public static void Unregister() => OverlayHost.Unregister();

    // Runs on the macro thread (queued by FileActionOverlayHost).
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        if (TryResolveReceiptCell(target, out long claimId, out string projectId))
            OpenInTree(claimId, projectId, focusTree: false);
    }

    private static Action? TryMatchDoubleClick(dynamic sh, dynamic target)
    {
        if (!TryResolveReceiptCell(target, out long claimId, out string projectId)) return null;
        return () => OnDoubleClick(target, claimId, projectId);
    }

    // Macro thread: linked file -> focus tree; unlinked + not pending + writable -> pick & attach.
    private static void OnDoubleClick(dynamic target, long claimId, string projectId)
    {
        try
        {
            bool hasServerFile = claimId > 0 && ClaimFilesCoordinator.GetServerFiles(claimId).Any(f => f.FileId > 0);
            string text = (Convert.ToString(target.Text) ?? string.Empty).Trim();
            bool unlinked = !hasServerFile
                && (claimId > 0 ? !ClaimFilesCoordinator.HasPendingFor(claimId)
                                : text.Length == 0 || text == FileButtonCellStyler.AttachLabel || text == FileButtonCellStyler.DraftAttachLabel);
            if (unlinked && !AuthContext.IsCurrentWorkbookReadOnly) SheetMapper.PromptAttachClaimFiles(target);
            else OpenInTree(claimId, projectId, focusTree: true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Double-click failed for claim {claimId}: {ex.Message}");
        }
    }

    /// <summary>Opens (and focuses) the Folder Tree for the claim file cell <paramref name="target"/> (used by the Claim Files dropdown).</summary>
    internal static void OpenCellInTree(dynamic target)
    {
        try
        {
            if (TryResolveReceiptCell(target, out long claimId, out string projectId))
                ExcelAsyncUtil.QueueAsMacro(() => OpenInTree(claimId, projectId, focusTree: true));
            else
                ExcelAsyncUtil.QueueAsMacro(() => ManagerRibbonBase.OpenDefaultFileTreeIfSupported());
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Open in tree failed: {ex.Message}");
        }
    }

    /// <summary>True when <paramref name="target"/> is one data-body cell in a claims table's file column.</summary>
    private static bool TryResolveReceiptCell(dynamic target, out long claimId, out string projectId)
    {
        claimId = 0;
        projectId = string.Empty;
        if (!TableMapper.TryResolveDataCell((object)target, name => SheetMapper.IsClaimTable(name),
                ClaimFilesCoordinator.IsFileColumnHeader, out ResolvedTableCell cell))
            return false;

        var read = cell.ReadRow();
        claimId = TableMapper.ConvertValue(read("Claim ID"), typeof(long)) is long l ? l : 0;
        projectId = RowDelta.NormUpperKey(SheetMapperHelper.CleanString(read("Project Code") ?? read("Project ID")));
        return true;
    }

    // Always on the Excel macro thread.
    private static void OpenInTree(long claimId, string projectId, bool focusTree)
    {
        try
        {
            long firstFileId = 0;
            if (claimId > 0)
            {
                foreach (var f in ClaimFilesCoordinator.GetServerFiles(claimId))
                    if (f.FileId > 0) { firstFileId = f.FileId; break; }
            }

            if (firstFileId > 0) ManagerRibbonBase.FocusFileTreeEntity(firstFileId.ToString(), focusTree: focusTree);
            else if (!string.IsNullOrWhiteSpace(projectId)) ManagerRibbonBase.FocusFileTreeEntity(projectId, focusTree: focusTree);
            else ManagerRibbonBase.OpenDefaultFileTreeIfSupported();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Open in file tree failed for claim {claimId}: {ex.Message}");
        }
    }
}
