namespace SKSB_App.ClaimManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookSave.Entry;

[ComVisible(true)]
public class RibbonController : ManagerRibbonBase
{
    // =========================================================================
    // 1. MODULE DESCRIPTOR
    // =========================================================================
    protected override ISaveContract Contract => Events.ClaimSyncDescriptor;
    protected override string TabId => "tabClaimManager";
    protected override string TabLabel => "Claim Manager";

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpClaimPersistence",
        groupLabel: "Claim Database Sync",
        loadId: "btnLoadClaims",
        loadScreentip: "Load Claim Records",
        loadSupertip: "Fetches claims and SQL Accounting claim types from PostgreSQL or offline storage.",
        saveId: "btnSaveClaims",
        saveScreentip: "Save Claim Records",
        saveSupertip: "Validates and commits new and edited claims (claims are never deleted; set Status to Rejected instead).");

    protected override string GetCustomGroupsXml() => @"
                <group id='grpClaimOperations' getLabel='GetCustomLabel'>
                  <button id='btnSyncSqlClaimTypes'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='RefreshAll'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnSyncSqlClaimTypesClicked' />
                  <button id='btnExportClaimPv'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='ExportExcel'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnExportClaimPvClicked' />
                  <button id='btnImportClaimReceipt'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='ImportExcel'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnImportClaimReceiptClicked' />
                </group>";

    // An empty fetch still populates the Claim Types table and the summary sheet.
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
    // 3. CLAIM OPERATION CALLBACKS (all COM / dialog work deferred to the macro thread)
    // =========================================================================
    public void OnSyncSqlClaimTypesClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        ExcelAsyncUtil.QueueAsMacro(ServerSyncCommands.SyncSqlClaimTypesInteractive);
    }

    public void OnExportClaimPvClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(ClaimExporter.RunInteractive);

    public void OnImportClaimReceiptClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        ExcelAsyncUtil.QueueAsMacro(ClaimReceiptImporter.RunInteractive);
    }
}
