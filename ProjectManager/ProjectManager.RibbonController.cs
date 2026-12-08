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
            new WorkflowGuideStep("Upload Project Files to Create Entries (Do Not Key In Manually)",
                "Always create new projects by uploading the work order, award letter, or project PDF in the Folder Tree pane (left side) instead of typing rows by hand. AI automatically extracts the project details into General Projects (iJob / MWO / PVT / Other) or Internal Projects and links the file — just review and adjust if needed. Only key in manually when no source document exists."),
            new WorkflowGuideStep("Map Umbrella SQL Account Project",
                "Fill in the SQL Account Project code (DP21, CHK, PVT 428, SK, etc.) for every active project. Both Schedule Manager payroll staging and Claim Manager PV posting rely on this umbrella code to tag costs in SQL Accounting & SQL Payroll."),
            new WorkflowGuideStep("Manage & Navigate Project Files in the Folder Tree",
                "Use the Folder Tree pane (or click any project's file cell to jump straight to it in the File Tree) to upload additional supporting documents and keep files linked to their project. Double-clicking a project in the tree jumps straight back to its Excel row."),
            new WorkflowGuideStep("Track Dynamic Costs, Margins & Save (Ctrl+S)",
                "Review rolled-up Fuel Cost, Labour Cost, and Claim Cost on the project tables and Summary sheet. Click the Actual Project Cost or Profit / Margin cell dropdown to toggle which cost components are included, then Save (Ctrl+S) to commit changes."),
        },
        RulesHeading: "Quick Project Manager Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("Upload Files First (Avoid Manual Key-In)",
                "Always upload the project PDF/document via the Folder Tree so the file is archived in the vault and fields are auto-extracted accurately. Manual typing should only be used when no document exists."),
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
