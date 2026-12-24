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

    protected override string FileTreeManagerKey => "company";

    protected override string GetCustomGroupsXml() => @"
                <group id='grpCompanyFiles' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree'
                                getLabel='GetCustomLabel'
                                size='large'
                                imageMso='Folder'
                                getScreentip='GetCustomScreentip'
                                getSupertip='GetCustomSupertip'
                                getPressed='GetFileTreePanelPressed'
                                onAction='OnToggleFileTreePanelClicked' />
                </group>
                <group id='grpCompanyErp' getLabel='GetCustomLabel'>
                  <button id='btnSyncCompanyErp'
                          getEnabled='GetErpSyncEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='RefreshAll'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnSyncCompanyErpClicked' />
                  <button id='btnManageBankAccounts'
                          getEnabled='GetSensitiveViewEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='AccountMenu'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnManageBankAccountsClicked' />
                </group>";

    protected override string ResolveCustomControlText(IRibbonControl control, string kind) => (control?.Id, kind) switch
    {
        ("grpCompanyFiles", "label") => "Company Files",
        ("btnToggleFileTree", "label") => "Server Files",
        ("btnToggleFileTree", "screentip") => "Server Files",
        ("btnToggleFileTree", "supertip") => "Show or hide the Server Files pane to browse company certificates, SSM, CIDB, SPAN, MOF, and bank statements.",
        ("grpCompanyErp", "label") => Loc.T("ribbon.company.erpGroup"),
        ("btnSyncCompanyErp", "label") => Loc.T("ribbon.company.syncLabel"),
        ("btnSyncCompanyErp", "screentip") => Loc.T("ribbon.company.syncScreentip"),
        ("btnSyncCompanyErp", "supertip") => Loc.T("ribbon.company.syncSupertip"),
        ("btnManageBankAccounts", "label") => "Bank Accounts",
        ("btnManageBankAccounts", "screentip") => "Bank Accounts",
        ("btnManageBankAccounts", "supertip") => "Open the bank accounts of the selected company: add, edit, set the primary account, attach proof files and review.",
        _ => base.ResolveCustomControlText(control!, kind)
    };

    // =========================================================================
    // 2b. BANK ACCOUNTS DIALOG
    // =========================================================================
    public bool GetSensitiveViewEnabled(IRibbonControl control) => AuthContext.CanViewSensitive(ManagerKeys.Company);

    public void OnManageBankAccountsClicked(IRibbonControl control)
    {
        if (!AuthContext.CanViewSensitive(ManagerKeys.Company)) return;
        ExcelAsyncUtil.QueueAsMacro(RunBankAccountsDialog);
    }

    /// <summary>Company ID of the active cell's row when it sits inside a table that has a "Company ID" column.</summary>
    private static bool TryGetSelectedCompany(out long companyId, out string name)
    {
        companyId = 0; name = string.Empty;
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic cell = app.ActiveCell;
            dynamic? lo = cell?.ListObject;
            if (lo == null || lo.DataBodyRange == null) return false;

            int idCol = 0, nameCol = 0, i = 0;
            foreach (dynamic col in lo.ListColumns)
            {
                i++;
                string h = ((string?)col.Name ?? string.Empty).Trim();
                if (h.Equals("Company ID", StringComparison.OrdinalIgnoreCase)) idCol = i;
                else if (h.Equals("Short Company Name", StringComparison.OrdinalIgnoreCase) || (nameCol == 0 && h.Equals("Company", StringComparison.OrdinalIgnoreCase))) nameCol = i;
            }
            if (idCol == 0) return false;

            int row = (int)cell.Row - (int)lo.DataBodyRange.Row + 1;
            if (row < 1 || row > (int)lo.DataBodyRange.Rows.Count) return false;
            string idText = Convert.ToString(lo.DataBodyRange.Cells[row, idCol].Value2, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;
            if (!long.TryParse(idText.Trim(), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out companyId) || companyId <= 0) return false;
            if (nameCol > 0) name = Convert.ToString(lo.DataBodyRange.Cells[row, nameCol].Value2, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyManager] Could not resolve selected company: {ex.Message}");
            return false;
        }
    }

    private static void RunBankAccountsDialog()
    {
        try
        {
            if (!TryGetSelectedCompany(out long id, out string name))
            {
                System.Windows.Forms.MessageBox.Show("Select a company row (in All Companies or Vendors) first.", "Company Manager",
                    System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                return;
            }

            bool canEdit = AuthContext.CanEdit(ManagerKeys.Company) && AuthContext.CanViewSensitive(ManagerKeys.Company);
            bool canApprove = canEdit && (AuthContext.IsAdmin || AuthContext.CanApprove(ManagerKeys.Company));
            SheetOperations.UnfreezeForModal();
            using var dlg = new CompanyBankAccountsDialog(id, name, ServerSyncCommands.GetBaselineBanks(), canEdit, canApprove,
                AuthContext.CurrentSession?.Username ?? string.Empty);
            if (dlg.ShowDialog() != System.Windows.Forms.DialogResult.OK || !(canEdit || canApprove)) return;

            if (!ServerSyncCommands.SaveBankAccounts(id, dlg.Accounts, out string err))
            {
                System.Windows.Forms.MessageBox.Show($"Could not save the bank accounts:\n\n{err}", "Company Manager",
                    System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                return;
            }
            SheetMapper.RefreshInlineBankCells(id);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[CompanyManager] Bank accounts dialog failed", ex);
            System.Windows.Forms.MessageBox.Show($"Could not open the bank accounts:\n\n{ex.Message}", "Company Manager",
                System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
        }
    }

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
