namespace SKSB_App.VehicleManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookSave.Entry;

[ComVisible(true)]
public class RibbonController : ManagerRibbonBase
{
    // =========================================================================
    // 1. MODULE DESCRIPTOR
    // =========================================================================
    protected override ISaveContract Contract => Events.VehicleSyncDescriptor;
    protected override string TabId => "tabVehicleManager";
    protected override string TabLabel => "Vehicle Manager";

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpVehiclePersistence",
        groupLabel: "Fleet Database Sync",
        loadId: "btnLoadVehicles",
        loadScreentip: "Load Vehicle Records",
        loadSupertip: "Fetches all vehicle master records and logs from PostgreSQL or offline storage.",
        saveId: "btnSaveVehicles",
        saveScreentip: "Save Vehicle Records",
        saveSupertip: "Validates and commits fleet specifications, maintenance records and insurance claims.");

    // =========================================================================
    // 1a. WORKFLOW GUIDE
    // =========================================================================
    protected override WorkflowGuideSpec? WorkflowGuide => _workflowGuide;

    private static readonly WorkflowGuideSpec _workflowGuide = new(
        WindowTitle: "Fleet, Compliance, Fuel & Cost Guide",
        Subtitle: "Follow this sequence to maintain fleet directories, compliance renewals, fuel reconciliation, and read-only cost rollups.",
        Steps: new[]
        {
            new WorkflowGuideStep("Maintain Reference Directories First",
                "Keep Workshops, Insurance Companies, Fuel Company Names, and Fuel Cards up to date before registering vehicles or logging compliance/fuel records."),
            new WorkflowGuideStep("Register Fleet on All Vehicles & Upload VOC / Geran",
                "Add the vehicle on All Vehicles, set Vehicle Type accurately (km odometer vs. machinery hrs), save (Ctrl+S) first, then double-click Source File (or upload via Folder Tree) to attach the VOC / Geran so Status can leave Draft."),
            new WorkflowGuideStep("Log Maintenance, Compliance & Insurance Claims",
                "Record Services/Maintenance, Permits, Road Taxes, Inspections, Insurances, and Insurance Claims on their sheets. Always add a new row for renewals (never overwrite past records); saving auto-assigns a VEH-<PLATE>-... Project Code for Claim Manager linking."),
            new WorkflowGuideStep("Import Monthly Fuel Statements & Reconcile Odometers",
                "Drop PETRONAS or Shell PDF/CSV/Excel fuel statements into the Folder Tree pane -> reload (Load from System) -> fix any flagged plates -> click Sort & Match Odometers in the Ribbon."),
            new WorkflowGuideStep("Save (Ctrl+S) & Review Vehicle Summary",
                "Click Save (Ctrl+S) to commit changes and review proofs, expiring compliance alerts, or warnings in the Validation pane and Vehicle Summary sheet."),
        },
        RulesHeading: "Quick Vehicle Manager Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("Directories -> Master -> Child Order",
                "Always add Workshops, Insurance Companies, Fuel Companies, and Fuel Cards first, then All Vehicles, then child compliance/service/fuel logs."),
            new WorkflowGuideRule("Costs Are Read-Only",
                "Vehicle cost totals roll up automatically from Claim Manager and fuel imports—submit vehicle expenses in Claim Manager against the VEH-... Project Code."),
            new WorkflowGuideRule("Never Delete Rows & Add New Rows for Renewals",
                "Historical compliance and service rows are audit-tracked (StackedEntryGuard); always append a new row for every renewal instead of overwriting or deleting rows."),
            new WorkflowGuideRule("VOC / Geran Required to Leave Draft",
                "Save the new vehicle first, then upload its VOC / Geran via Source File / Folder Tree so Status can transition out of Draft."),
        },
        AccentColor: Color.FromArgb(30, 64, 175));

    protected override string GetCustomGroupsXml() => @"
                <group id='grpFuelImport' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree'
                                getLabel='GetCustomLabel'
                                size='large'
                                imageMso='Folder'
                                getScreentip='GetCustomScreentip'
                                getSupertip='GetCustomSupertip'
                                getPressed='GetFileTreePanelPressed'
                                onAction='OnToggleFileTreePanelClicked' />
                  <button id='btnSortAndHealOdometers'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='SortAscendingExcel'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnSortAndHealOdometersClick' />
                </group>";

    protected override string FileTreeManagerKey => "vehicle";

    protected override void OnFileTreeNavigateToEntity(string entityId) => SheetMapper.SelectRowBySourceFile(entityId);

    // Original behaviour: an empty fetch still populates (clears) the worksheet.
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
    // 3. SORT & MATCH ODOMETERS CALLBACK
    // =========================================================================
    public void OnSortAndHealOdometersClick(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        // COM work must run on Excel's main thread. The engine restores ScreenUpdating / EnableEvents
        // before returning, so the summary dialogs below are safe to show.
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                SheetMapper.OdometerReconcileResult result;
                using (LoadingOverlay.BeginScope(
                    Loc.T("vehicle.sortOdo.overlayTitle", ModuleDisplayName),
                    Loc.T("vehicle.sortOdo.overlayStep"),
                    operationKey: "Vehicle Manager — Sorting & Matching Odometers"))
                {
                    result = SheetMapper.SortAndHealOdometers();
                }

                if (result.RowsSorted == 0)
                {
                    MessageBox.Show(Loc.T("vehicle.sortOdo.emptyBody"), Loc.T("vehicle.sortOdo.emptyTitle"),
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                string summary = Loc.T(
                    "vehicle.sortOdo.completeBody",
                    result.RowsSorted,
                    result.VehiclesMatched,
                    result.FlaggedPlates,
                    result.HoursNormalized,
                    result.InvalidZeroed);

                if (result.FlaggedPlates > 0)
                    summary += "\n\n" + Loc.T("vehicle.sortOdo.flaggedNote");

                MessageBox.Show(summary, Loc.T("vehicle.sortOdo.completeTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(Loc.T("vehicle.sortOdo.errorBody", ex.Message), Loc.T("vehicle.sortOdo.errorTitle"),
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        });
    }
}
