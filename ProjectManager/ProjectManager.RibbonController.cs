namespace SKSB_App.ProjectManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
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
                          getEnabled='GetEditActionEnabled'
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
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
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
        ExcelAsyncUtil.QueueAsMacro(() => RunBulkPdfImport(selectedFiles));
    }

    /// <summary>Single / multi-PDF flow (runs on the Excel STA macro thread via QueueAsMacro).</summary>
    private void RunBulkPdfImport(string[] selectedFiles)
    {
        try
        {
            List<ProjectPdfBatchItem> items;
            using (LoadingOverlay.BeginScope(
                $"{ModuleDisplayName} — Import Projects (PDF)",
                selectedFiles.Length == 1 ? $"Reading '{Path.GetFileName(selectedFiles[0])}'…" : $"Reading {selectedFiles.Length} PDFs…",
                operationKey: "Project Manager — Importing Project PDFs"))
            {
                var ctx = ProjectPdfImporter.ReadWorkbookContext();
                items = Task.Run(() => ProjectPdfImporter.ExtractBatchFromPdfsAsync(
                        selectedFiles, ctx,
                        (done, total, fileName) => LoadingOverlay.Report($"Reading PDFs… ({done}/{total} done)", fileName)))
                    .GetAwaiter().GetResult();
            }

            // Overlay scope ended (Excel state restored) before showing the modal.
            if (items.Count == 1)
            {
                var only = items[0];
                if (!only.Succeeded)
                {
                    MessageBox.Show($"The project letter could not be imported.\n\n{only.ErrorMessage}", "Import Project (PDF)",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                DialogResult choice;
                using (var dialog = new ProjectPdfImportDialog(only.Result!))
                {
                    choice = dialog.ShowDialog();
                }
                if (choice != DialogResult.OK) return;

                // Queue before insert so the row is labelled 'Pending Upload'; uploads on 'Save to System'.
                ProjectFilesCoordinator.QueuePdfImportUpload(only.Result!.Record.ProjectCode, only.FilePath);
                string sheetName = ProjectPdfImporter.InsertExtractedProject(only.Result.Record);
                LearnFromImport(only.Result);

                MessageBox.Show(
                    $"Project '{only.Result.Record.ProjectCode}' was added to '{sheetName}'.\n\n" +
                    "Review or edit any cell if needed, then click 'Save to System' to commit it.\n" +
                    "The PDF letter will be uploaded automatically when you click 'Save to System'.",
                    "Project Imported", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // All-failed batches still open the dialog (Insert disabled) so each error can be inspected.
            List<ProjectRecord> selected;
            List<ProjectPdfBatchItem> importedItems;
            using (var dialog = new ProjectPdfBulkImportDialog(items))
            {
                if (dialog.ShowDialog() != DialogResult.OK) return;
                var selectedItems = dialog.SelectedItems;
                importedItems = selectedItems.ToList();
                selected = selectedItems.Select(i => i.Result!.Record).ToList();
                // Queue before insert so rows are labelled 'Pending Upload'; uploads on 'Save to System'.
                foreach (var item in selectedItems)
                    ProjectFilesCoordinator.QueuePdfImportUpload(item.Result!.Record.ProjectCode, item.FilePath);
            }
            if (selected.Count == 0) return;

            var (genCount, intCount) = ProjectPdfImporter.InsertExtractedProjects(selected);
            foreach (var item in importedItems) LearnFromImport(item.Result!);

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

    /// <summary>Remembers the imported category (for correction detection on save) and records the pattern; best-effort.</summary>
    private static void LearnFromImport(ProjectPdfImportResult r)
    {
        try
        {
            var rec = r.Record;
            ProjectPdfImporter.RememberImportedProject(rec.ProjectCode, r.DocumentType, rec.Category);
            AiLearningRepository.RecordProjectPattern(rec.ProjectDetails.CompanyID, r.DocumentType,
                rec.ProjectDetails.ReferenceNo, rec.Category, rec.ProjectDetails.ProjectType, isCorrection: false);
        }
        catch (Exception ex) { AppLogger.Warn($"[ProjectPdfImport] Learning skipped: {ex.Message}"); }
    }
}
