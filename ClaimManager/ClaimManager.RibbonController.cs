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
                  <splitButton id='sbImportClaimFiles' size='large' getEnabled='GetEditActionEnabled'>
                    <button id='btnImportClaimReceipt' getLabel='GetCustomLabel' imageMso='ImportExcel' getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' onAction='OnImportClaimReceiptClicked' />
                    <menu id='mnuImportClaimFiles'>
                      <button id='btnImportClaimFilesPick' getLabel='GetCustomLabel' imageMso='FileOpen' getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' onAction='OnImportClaimReceiptClicked' />
                      <button id='btnImportClaimFolder' getLabel='GetCustomLabel' imageMso='Folder' getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' onAction='OnImportClaimFolderClicked' />
                    </menu>
                  </splitButton>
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
    public void OnImportClaimReceiptClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        ExcelAsyncUtil.QueueAsMacro(() => ClaimReceiptImporter.RunInteractive(fromFolder: false));
    }

    public void OnImportClaimFolderClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        ExcelAsyncUtil.QueueAsMacro(() => ClaimReceiptImporter.RunInteractive(fromFolder: true));
    }
}
