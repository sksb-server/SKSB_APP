namespace SKSB_App.ProjectManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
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

    protected override WorkflowGuideSpec? WorkflowGuide => _workflowGuide;

    private static readonly WorkflowGuideSpec _workflowGuide = new(
        WindowTitle: "Project Lifecycle, Files & Cost Guide",
        Subtitle: "Upload project documents in the Folder Tree to create entries automatically — avoid keying in project rows manually whenever a PDF/document is available.",
        Steps: new[]
        {
            new WorkflowGuideStep("Maintain Companies First",
                "Keep client and contractor records up to date on the Companies sheet so they appear in project dropdowns before creating new projects."),
            new WorkflowGuideStep("Upload PO / LOA / Folder in the Folder Tree",
                "Create projects by dropping the PO, LOA, project PDF, folder or .zip into the Folder Tree pane (left side) — AI extracts the details into General Projects (iJob / MWO / PVT / Other) or Internal Projects and links the file. Only when no file exists yet, type a manual row (saved as Draft), then drop the file onto that project's [Draft] folder."),
            new WorkflowGuideStep("Verify SQL Account Project & Required Fields",
                "Check each project is on the right sheet (General Projects vs. Internal Projects) and that its SQL Account Project code (DP21, CHK, PVT 428, SK, etc.) and other required fields are filled. A vehicle plate in Project Specification auto-links the project to that vehicle."),
            new WorkflowGuideStep("Manage & Attach Supporting Files (Folder Tree or OneDrive)",
                "Upload extra supporting documents (reports, claims, site photos) in the Folder Tree, OR simply keep saving files in your existing OneDrive Shortcuts folders (MWO 2026, KERJA PRIVATE IKA, and IJOB current/previous month) — the server automatically syncs new/modified files into the matching project every ~12 minutes (SKSB_Data/Projects_Upload also remains available as an optional drop-box). Click a project's file cell to jump to it in the tree; double-click a project in the tree to jump back to its Excel row."),
            new WorkflowGuideStep("Track Dynamic Costs & Save (Ctrl+S)",
                "Review rolled-up Fuel, Labour, and Claim costs on the project tables and Summary sheet. The Actual Project Cost / Profit / Margin cell dropdown is a view-only toggle for which cost components are included. Then Save (Ctrl+S) to commit."),
        },
        RulesHeading: "Quick Project Manager Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("Upload Files First (Avoid Manual Key-In)",
                "Always upload the project PDF/document via the Folder Tree so the file is archived in the vault and fields are auto-extracted accurately. Manual typing should only be used when no document exists."),
            new WorkflowGuideRule("OneDrive Live Sync (Shortcuts Folders)",
                "Files saved in the existing OneDrive Shortcuts folders (MWO 2026, KERJA PRIVATE IKA, IJOB current/previous month) sync automatically into the matching project every ~12 minutes going forward. Deletions in OneDrive are mirrored to server Trash (after 2 consecutive scans). Use the Folder Tree's OneDrive button to open the clean read-only mirror (SKSB_Data/Projects)."),
            new WorkflowGuideRule("General vs. Internal Projects",
                "Operational revenue projects (iJob, MWO, PVT, Other) belong on General Projects; internal non-operational work belongs on Internal Projects. Project Codes are normalized to uppercase."),
            new WorkflowGuideRule("Umbrella SQL Account Mapping",
                "If SQL Account Project is left blank, Claim Manager cannot auto-post Petty Cash PVs for that project and Schedule Manager cannot tag its worked hours to an umbrella code."),
            new WorkflowGuideRule("Upsert-Only Concurrency",
                "Saves use optimistic row-delta concurrency and never silently wipe other users' rows. Use explicit Delete Row in the SKSB App tab when removing a row."),
        },
        AccentColor: Color.FromArgb(15, 118, 110));

    protected override string GetCustomGroupsXml() => @"
                <group id='grpProjectImport' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree'
                                getLabel='GetCustomLabel'
                                size='large'
                                imageMso='Folder'
                                getScreentip='GetCustomScreentip'
                                getSupertip='GetCustomSupertip'
                                getPressed='GetFileTreePanelPressed'
                                onAction='OnToggleFileTreePanelClicked' />
                </group>";

    protected override string FileTreeManagerKey => "project";

    protected override void OnFileTreeNavigateToEntity(string entityId) => SheetMapper.SelectProjectRow(entityId);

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

}
