namespace SKSB_App.CompanyManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.FileTree;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// COMPANY TABLES [Source] CELLS -> SELECT IN SERVER FILE TREE / ATTACH
// =========================================================================
internal static class CompanyFileActionOverlay
{
    private static readonly string[] CompanyTables =
    {
        SheetMapper.AllCompaniesTableName, SheetMapper.InternalCompaniesTableName,
        SheetMapper.ClientsTableName, SheetMapper.VendorsTableName
    };

    private static readonly FileActionOverlayHost OverlayHost = new("CompanyFiles", TryMatchDoubleClick, OnSelectionChange)
    {
        WorkbookGuard = sh => SheetOperations.IsModuleWorkbook((object)sh.Parent, Events.CompanySyncDescriptor)
    };

    public static void Register() => OverlayHost.Register();

    public static void Unregister() => OverlayHost.Unregister();

    // Runs on the macro thread (queued by FileActionOverlayHost).
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        if (TryResolveSourceCell(target, out long companyId, out string _)) FocusTree(companyId, focusTree: false);
    }

    private static Action? TryMatchDoubleClick(dynamic sh, dynamic target)
    {
        if (!TryResolveSourceCell(target, out long companyId, out string text)) return null;
        bool unlinked = text.Length == 0 || text == FileButtonCellStyler.AttachLabel;
        if (!unlinked) return () => FocusTree(companyId, focusTree: true);
        if (AuthContext.IsCurrentWorkbookReadOnly) return () => FocusTree(companyId, focusTree: true);
        return () => AttachSource(target, companyId);
    }

    private static bool TryResolveSourceCell(dynamic target, out long companyId, out string text)
    {
        companyId = 0;
        text = string.Empty;
        string sourceHeader = TableMapper.NormalizeHeader("Source");
        if (!TableMapper.TryResolveDataCell((object)target, name => CompanyTables.Contains(name, StringComparer.OrdinalIgnoreCase),
                h => string.Equals(h, sourceHeader, StringComparison.OrdinalIgnoreCase), out ResolvedTableCell cell))
            return false;

        companyId = TableMapper.ConvertValue(cell.ReadRow()("Company ID"), typeof(long)) is long l ? l : 0;
        text = (Convert.ToString(cell.ReadRowCell("Source")) ?? string.Empty).Trim();
        return true;
    }

    // Always on the Excel macro thread.
    private static void FocusTree(long companyId, bool focusTree)
    {
        try
        {
            if (companyId > 0) ManagerRibbonBase.FocusFileTreeEntity(companyId.ToString(), focusTree: focusTree);
            else ManagerRibbonBase.OpenDefaultFileTreeIfSupported();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyFiles] Open in file tree failed for company {companyId}: {ex.Message}");
        }
    }

    private static void AttachSource(dynamic target, long companyId)
    {
        try
        {
            SheetOperations.UnfreezeForModal();
            if (companyId <= 0 || ServerEnvironment.IsOffline)
            {
                MessageBox.Show("Save the company to the system first (or go online) to upload a source file.",
                    "Company Source", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string localPath;
            using (var dlg = new OpenFileDialog { Title = "Select source file", Multiselect = false, CheckFileExists = true })
            {
                if (dlg.ShowDialog() != DialogResult.OK) return;
                localPath = dlg.FileName;
            }

            var resp = Task.Run(() => FileTreeClient.UploadFilesAsync("company",
                new[] { (localPath, Path.GetFileName(localPath)) },
                targetFolder: $"Companies/{companyId}/Source", autoEvaluate: false)).GetAwaiter().GetResult();
            var uploaded = resp.Items.FirstOrDefault();
            if (uploaded == null || string.IsNullOrWhiteSpace(uploaded.RelativePath))
            {
                MessageBox.Show(resp.Failures.FirstOrDefault()?.Reason ?? "Upload failed.", "Company Source", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            target.Value2 = uploaded.RelativePath;
            FileButtonCellStyler.StyleSingleCell(target, FileButtonCellStyler.ClassifyDefault(uploaded.RelativePath));
            FileTreeTaskPaneManager.RefreshActiveIfVisible();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyFiles] Attach failed for company {companyId}: {ex.Message}");
            MessageBox.Show($"Upload failed: {ex.Message}", "Company Source", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
