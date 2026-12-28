namespace SKSB_App.ClaimManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.RuntimeUI.Guide;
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

    protected override WorkflowGuideSpec? WorkflowGuide => WorkflowGuideCatalog.Claim;

    protected override string GetCustomGroupsXml() => @"
                <group id='grpClaimOperations' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree'
                                getLabel='GetCustomLabel'
                                size='large'
                                imageMso='Folder'
                                getScreentip='GetCustomScreentip'
                                getSupertip='GetCustomSupertip'
                                getPressed='GetFileTreePanelPressed'
                                onAction='OnToggleFileTreePanelClicked' />
                  <button id='btnSplitClaim'
                          size='large'
                          imageMso='WindowSplitToggle'
                          label='Split Claim'
                          screentip='Split Claim / Invoice'
                          supertip='Split the selected unsynced claim into multiple editable lines sharing the same attached file(s).'
                          onAction='OnSplitClaimClicked' />
                </group>";

    public void OnSplitClaimClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.RunSplitActiveClaim());

    protected override void RegisterCustomAiCommands() => AiCommandRegistry.RegisterRange(new[]
    {
        AiCommand("claim.split_claim", "Split Claim", "claim", AiCommandTier.Confirm, "Split the selected claim.", ManagerAccessLevel.Edit, () => OnSplitClaimClicked(null!)),
    });
    protected override string FileTreeManagerKey => "claim";

    protected override void OnFileTreeNavigateToEntity(string entityId) => SheetMapper.SelectClaimRow(entityId);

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
}
