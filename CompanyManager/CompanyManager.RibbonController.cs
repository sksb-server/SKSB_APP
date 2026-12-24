namespace SKSB_App.CompanyManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Entry;

[ComVisible(true)]
public class RibbonController : ManagerRibbonBase
{
    // =========================================================================
    // 1. MODULE DESCRIPTOR
    // =========================================================================
    protected override ISaveContract Contract => Events.CompanySyncDescriptor;
    protected override string TabId => "tabCompanyManager";
    protected override string TabLabel => Loc.T("module.company.name");

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpCompanyPersistence",
        groupLabel: Loc.T("ribbon.company.dbGroup"),
        loadId: "btnLoadCompanies",
        loadScreentip: Loc.T("ribbon.company.loadScreentip"),
        loadSupertip: Loc.T("ribbon.company.loadSupertip"),
        saveId: "btnSaveCompanies",
        saveScreentip: Loc.T("ribbon.company.saveScreentip"),
        saveSupertip: Loc.T("ribbon.company.saveSupertip"));

    protected override string GetCustomGroupsXml() => @"
                <group id='grpCompanyErp' getLabel='GetCustomLabel'>
                  <button id='btnSyncCompanyErp'
                          getEnabled='GetErpSyncEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='RefreshAll'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnSyncCompanyErpClicked' />
                </group>";

    protected override string ResolveCustomControlText(IRibbonControl control, string kind) => (control?.Id, kind) switch
    {
        ("grpCompanyErp", "label") => Loc.T("ribbon.company.erpGroup"),
        ("btnSyncCompanyErp", "label") => Loc.T("ribbon.company.syncLabel"),
        ("btnSyncCompanyErp", "screentip") => Loc.T("ribbon.company.syncScreentip"),
        ("btnSyncCompanyErp", "supertip") => Loc.T("ribbon.company.syncSupertip"),
        _ => base.ResolveCustomControlText(control!, kind)
    };

    // =========================================================================
    // 2. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();

    // =========================================================================
    // 3. SYNC FROM SQL ACCOUNTING
    // =========================================================================
    private static bool CanSyncErp => AuthContext.IsAdmin || (AuthContext.CanViewSensitive(ManagerKeys.Company) && AuthContext.CanEdit(ManagerKeys.Company));

    public bool GetErpSyncEnabled(IRibbonControl control) => CanSyncErp;

    public void OnSyncCompanyErpClicked(IRibbonControl control)
    {
        if (!CanSyncErp) return;
        ExcelAsyncUtil.QueueAsMacro(RunErpSync);
    }

    private static void RunErpSync()
    {
        try
        {
            // Start from the sheet (keeps unsaved edits); fall back to the server copy when the sheet is empty.
            var (sheetData, _, _) = SheetMapper.ExtractCompanyDatasetWithDiagnostics();
            var existing = sheetData is { Companies.Count: > 0 } ? sheetData : ServerSyncCommands.FetchCompanyDataset();

            var result = ErpImporter.Run(existing);
            SheetMapper.PopulateWorksheet(result.Merged);

            var report = new ImportSummaryReport
            {
                SourceSystemName = "SQL Accounting",
                EntityLabel = "Companies",
                SuccessfullyImportedCount = result.Added + result.Updated,
                Title = "Company Sync Completed",
                SkippedSectionTitle = "Data Advisories",
                AdvisoryBanner = result.Advisories.Count > 0
                    ? $"{result.Advisories.Count} record(s) have dirty data in SQL Accounting. Fix them there; the dirty values were not imported."
                    : null,
                FooterHint = $"Added {result.Added}, updated {result.Updated}, AR/AP overlaps merged {result.OverlapMerged}, " +
                             $"bank accounts {result.BankAccountsSynced}. Review the sheets, then click 'Save to System'.",
                SkippedErrors = result.Advisories.Select((a, i) => new ImportSkippedRecord
                {
                    Identifier = (i + 1).ToString(),
                    Reason = a,
                    Category = "Advisory",
                    GroupKey = a.Contains("ATTENTION") ? "attention" : "email",
                    SummaryTitle = a.Contains("ATTENTION") ? "ATTENTION holds a bank account" : "EMAIL is malformed",
                    FixGuidance = "Correct the field in SQL Accounting, then sync again."
                }).ToList()
            };

            SheetOperations.UnfreezeForModal();
            using var dlg = new ImportResultDialog(report, "SQL Accounting");
            dlg.ShowDialog();
        }
        catch (Exception ex)
        {
            AppLogger.Error("[CompanyManager] SQL Accounting sync failed", ex);
            SheetOperations.UnfreezeForModal();
            System.Windows.Forms.MessageBox.Show($"Could not sync from SQL Accounting:\n\n{ex.Message}", "Company Manager",
                System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
        }
    }
}
