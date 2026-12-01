namespace SKSB_App.ProjectManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookSave.Entry;

[ComVisible(true)]
public class RibbonController : ManagerRibbonBase
{
    // =========================================================================
    // 1. MODULE DESCRIPTOR
    // =========================================================================
    protected override ISaveContract Contract => Events.ProjectSyncDescriptor;
    protected override string TabId => "tabProjectManager";
    protected override string TabLabel => "Project Manager";

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpProjectPersistence",
        groupLabel: "Project Database Sync",
        loadId: "btnLoadProjects",
        loadScreentip: "Load Project Records",
        loadSupertip: "Fetches project masters, daily summaries and companies from PostgreSQL or offline storage.",
        saveId: "btnSaveProjects",
        saveScreentip: "Save Project Records",
        saveSupertip: "Validates and commits all project sheets, daily summaries and companies.");

    protected override string GetCustomGroupsXml() => @"
                <group id='grpProjectImport' getLabel='GetCustomLabel'>
                  <button id='btnImportProjectPdf'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='ImportExcel'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnImportProjectPdfClicked' />
                </group>";

    // An empty fetch still populates (clears) the worksheets and reloads the Companies table.
    protected override bool PopulateWhenEmpty => true;
    protected override bool ShowEmptyLoadDialog => false;

    // =========================================================================
    // 2. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();

    // =========================================================================
    // 3. PROJECT LETTER (PDF) AI IMPORT CALLBACK
    // =========================================================================
    public void OnImportProjectPdfClicked(IRibbonControl control)
    {
        string[] selectedFiles;
        try
        {
            using var openFileDialog = new OpenFileDialog
            {
                Title = "Select Project Letter(s) (PDF)",
                Filter = "PDF Files (*.pdf)|*.pdf",
                FilterIndex = 1,
                RestoreDirectory = true,
                CheckFileExists = true,
                Multiselect = true
            };
            if (openFileDialog.ShowDialog() != DialogResult.OK) return;
            selectedFiles = openFileDialog.FileNames;
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ProjectPdfImport] File picker failed", ex);
            MessageBox.Show($"Could not open the file picker:\n\n{ex.Message}", "Import Project (PDF)",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        if (selectedFiles.Length == 0) return;
        if (selectedFiles.Length > 1)
        {
            ExcelAsyncUtil.QueueAsMacro(() => RunBulkPdfImport(selectedFiles));
            return;
        }

        string selectedFilePath = selectedFiles[0];
        string fileNameOnly = Path.GetFileName(selectedFilePath);

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                ProjectPdfImportResult result;
                using (LoadingOverlay.BeginScope(
                    $"{ModuleDisplayName} — Import Project (PDF)",
                    $"Reading '{fileNameOnly}' with AI…",
                    operationKey: "Project Manager — Importing Project PDF"))
                {
                    var ctx = ProjectPdfImporter.ReadWorkbookContext();
                    result = Task.Run(() => ProjectPdfImporter.ExtractFromPdfAsync(selectedFilePath, ctx)).GetAwaiter().GetResult();
                }

                // Overlay scope ended (Excel state restored) before showing the modal.
                DialogResult choice;
                using (var dialog = new ProjectPdfImportDialog(result))
                {
                    choice = dialog.ShowDialog();
                }
                if (choice != DialogResult.OK) return;

                // Queue before insert so the row is labelled 'Pending Upload'; uploads on 'Save to System'.
                ProjectFilesCoordinator.QueuePdfImportUpload(result.Record.ProjectCode, selectedFilePath);
                string sheetName = ProjectPdfImporter.InsertExtractedProject(result.Record);

                MessageBox.Show(
                    $"Project '{result.Record.ProjectCode}' was added to '{sheetName}'.\n\n" +
                    "Review or edit any cell if needed, then click 'Save to System' to commit it.\n" +
                    "The PDF letter will be uploaded automatically when you click 'Save to System'.",
                    "Project Imported", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Error($"[ProjectPdfImport] Import of '{fileNameOnly}' failed", root);
                MessageBox.Show($"The project letter could not be imported.\n\n{root.Message}", "Import Project (PDF)",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        });
    }

    /// <summary>Multi-PDF flow (runs on the Excel STA macro thread via QueueAsMacro).</summary>
    private void RunBulkPdfImport(string[] selectedFiles)
    {
        try
        {
            List<ProjectPdfBatchItem> items;
            using (LoadingOverlay.BeginScope(
                $"{ModuleDisplayName} — Bulk Import Projects (PDF)",
                $"Reading {selectedFiles.Length} PDFs with AI…",
                operationKey: "Project Manager — Bulk Importing Project PDFs"))
            {
                var ctx = ProjectPdfImporter.ReadWorkbookContext();
                items = Task.Run(() => ProjectPdfImporter.ExtractBatchFromPdfsAsync(
                        selectedFiles, ctx,
                        (done, total, fileName) => LoadingOverlay.Report($"Reading PDFs with AI… ({done}/{total} done)", fileName)))
                    .GetAwaiter().GetResult();
            }

            // Overlay scope ended (Excel state restored) before showing the modal.
            // All-failed batches still open the dialog (Insert disabled) so each error can be inspected.
            List<ProjectRecord> selected;
            using (var dialog = new ProjectPdfBulkImportDialog(items))
            {
                if (dialog.ShowDialog() != DialogResult.OK) return;
                var selectedItems = dialog.SelectedItems;
                selected = selectedItems.Select(i => i.Result!.Record).ToList();
                // Queue before insert so rows are labelled 'Pending Upload'; uploads on 'Save to System'.
                foreach (var item in selectedItems)
                    ProjectFilesCoordinator.QueuePdfImportUpload(item.Result!.Record.ProjectCode, item.FilePath);
            }
            if (selected.Count == 0) return;

            var (genCount, intCount) = ProjectPdfImporter.InsertExtractedProjects(selected);

            var parts = new List<string>();
            if (genCount > 0) parts.Add($"{genCount} into '{SheetMapper.GeneralSheet.DefaultSheetName}'");
            if (intCount > 0) parts.Add($"{intCount} into '{SheetMapper.InternalSheet.DefaultSheetName}'");
            int total = genCount + intCount;

            MessageBox.Show(
                $"{total} project{(total == 1 ? string.Empty : "s")} inserted: {string.Join(" and ", parts)}.\n\n" +
                "Review or edit any cell if needed, then click 'Save to System' to commit them.\n" +
                "The PDF letters will be uploaded automatically when you click 'Save to System'.",
                "Projects Imported", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
            AppLogger.Error($"[ProjectPdfImport] Bulk import of {selectedFiles.Length} PDFs failed", root);
            MessageBox.Show($"The project letters could not be imported.\n\n{root.Message}", "Bulk Import Projects (PDF)",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
