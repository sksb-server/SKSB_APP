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
                </group>
                <group id='grpClaimPayroll' label='Payroll'>
                  <button id='btnCalculatePayroll'
                          size='large'
                          imageMso='Calculator'
                          label='Calculate Payroll'
                          screentip='Calculate Monthly Payroll'
                          supertip='Calculates a monthly payroll run (Pending Review) for a company and month and shows it on the Payroll Runs sheet.'
                          onAction='OnCalculatePayrollClicked' />
                  <button id='btnExportClaimPayroll'
                          size='large'
                          imageMso='ExportTextFile'
                          label='Export Statutory / Bank'
                          screentip='Export Payroll Files'
                          supertip='Exports EPF, SOCSO, EIS, HRDF, LHDN and bank IBG files for a saved payroll run.'
                          onAction='OnExportClaimPayrollClicked' />
                  <button id='btnClaimPayrollReports'
                          size='large'
                          imageMso='FileDocumentInspect'
                          label='Payslips, EA &amp; GL'
                          screentip='Export Payslips, Borang EA/CP8D &amp; SQL Accounting GL Journal'
                          supertip='Generates printable HTML/PDF monthly payslips, annual LHDN Borang EA (CP8A) / CP8D / Borang E exports, and balanced SQL Accounting GL journal CSV/JSON.'
                          onAction='OnClaimPayrollReportsClicked' />
                </group>";

    public void OnSplitClaimClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.RunSplitActiveClaim());

    public void OnCalculatePayrollClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.RunCalculatePayroll());

    public void OnExportClaimPayrollClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.RunExportPayrollFiles());

    public void OnClaimPayrollReportsClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => PayrollReports.Run());

    protected override void RegisterCustomAiCommands() => AiCommandRegistry.RegisterRange(new[]
    {
        AiCommand("claim.split_claim", "Split Claim", "claim", AiCommandTier.Confirm, "Split the selected claim.", ManagerAccessLevel.Edit, () => OnSplitClaimClicked(null!)),
        AiCommand("claim.calculate_payroll", "Calculate Payroll", "claim", AiCommandTier.Confirm, "Calculate a monthly payroll run (Pending Review).", ManagerAccessLevel.Edit, () => OnCalculatePayrollClicked(null!)),
        AiCommand("claim.export_payroll", "Export Payroll Files", "claim", AiCommandTier.Confirm, "Export statutory and bank payroll files for a run.", ManagerAccessLevel.Edit, () => OnExportClaimPayrollClicked(null!)),
        AiCommand("claim.payroll_reports", "Payroll Reports & GL Export", "claim", AiCommandTier.Confirm, "Generate payslips, Borang EA/CP8D/Borang E exports and a SQL Accounting GL journal (read-only).", ManagerAccessLevel.ReadOnly, () => OnClaimPayrollReportsClicked(null!)),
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
