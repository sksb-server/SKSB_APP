namespace SKSB_App.StaffManager;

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
    protected override ISaveContract Contract => Events.StaffSyncDescriptor;
    protected override string TabId => "tabStaffManager";
    protected override string TabLabel => "Staff Manager";

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpStaffPersistence",
        groupLabel: "Staff Database Sync",
        loadId: "btnLoadStaff",
        loadScreentip: "Load Staff Records",
        loadSupertip: "Resyncs staff profiles and salary history from SQL Payroll, loads licenses from PostgreSQL, and checks thumbprint controller mismatches.",
        saveId: "btnSaveStaff",
        saveScreentip: "Save Staff Records",
        saveSupertip: "Validates and commits employee profiles and licenses.");

    protected override string GetCustomGroupsXml() => @"
                <group id='grpThumbprintTerminal' getLabel='GetCustomLabel'>
                  <button id='btnPushStaffToTerminal'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='AccessRefreshAllLists'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnPushStaffToTerminalClicked' />
                </group>";

    // =========================================================================
    // 1a. WORKFLOW GUIDE
    // =========================================================================
    protected override WorkflowGuideSpec? WorkflowGuide => _workflowGuide;

    private static readonly WorkflowGuideSpec _workflowGuide = new(
        WindowTitle: "Hours & Monthly Payroll Pipeline",
        Subtitle: "Follow this sequence to keep staff records, attendance hours, and SQL Payroll in sync.",
        Steps: new[]
        {
            new WorkflowGuideStep("Maintain Staff, Wages & Leaves in SQL Payroll",
                "Add new employees, update monthly/daily rates (MONTHLY / DW-X), mark resignations, and key in approved leaves (AL, MC, UL, HL, etc.) plus Public Holidays in SQL Payroll first."),
            new WorkflowGuideStep("Load & Sync in Staff Manager",
                "All Staffs, Staff Salaries, and Staff Leaves are read-only mirrors from SQL Payroll — edit staff profiles, departments, short names, salaries, and leaves in SQL Payroll, then click Load from System in Staff Manager to refresh them. What you DO maintain here: add any new category in SkillLicenseTypesTable (Skill Licenses!J:K) first, then add new rows in Vehicle Licenses and Skill Licenses (always add a new row for renewals; never overwrite history), and Save (Ctrl+S)."),
            new WorkflowGuideStep("Sync Staff Names to Thumbprint Terminal",
                "Off-shift, after syncing attendance, click Sync Staff Names to Thumbprint whenever staff join or change names so the biometric terminal matches your Staff IDs."),
            new WorkflowGuideStep("Map Umbrella Projects in Project Manager",
                "Ensure every active SKSB project has its SQL Account Project (DP21, CHK, PVT 428, SK, etc.) filled in Project Manager. SQL Payroll tags worked hours and wages using this umbrella code."),
            new WorkflowGuideStep("Daily Schedule, Punches & Roll-Up (Schedule Manager)",
                "Assign workers to Day/Night slots on the Daily Schedule board (and enter manual Project Start/End times or premix holes when needed). Click Sync Thumbprint Terminal, approve any WhatsApp/manual entries, then click Roll Up Attendance and Save (Ctrl+S). Every online Save automatically recalculates the full month (1st–last day) and stages Pending Wages (PT_WA), Pending Overtime (PT_OT), and Pending Unpaid Leave (PT_UL) into SQL Payroll in the background."),
            new WorkflowGuideStep("Review & Process Monthly Salary in SQL Payroll",
                "Around the 1st of the month, open SQL Payroll → Payroll → Open Pending Payroll to review the auto-staged rows (individual SKSB project codes & dates appear in each row's Description). Click New Payroll → Process so SQL Payroll computes pay rates, EPF, SOCSO, EIS, PCB, HRDF, payslips, and bank GIRO. Once processed, that month is automatically locked against further overwrites."),
        },
        RulesHeading: "Quick Payroll Rules Reference",
        Rules: new[]
        {
            new WorkflowGuideRule("Regular Shift & Paid Leaves",
                "1.0 shift when present on time or on approved paid leave (AL/MC/HL); 0.5 when late or early checkout; 0 when absent or unpaid leave (UL deducted for MONTHLY staff)."),
            new WorkflowGuideRule("Public Holidays",
                "Everyone (including DW-X daily workers) gets 1.0 paid shift if unworked. If scheduled & worked on a Public Holiday → 2 × regular shift (PH 3.0 for DW-X, +1.0 DAY for MONTHLY on time; late 0.5 pays 1.0× base). Any OT on a Public Holiday is still 1.5× (HW1.5)."),
            new WorkflowGuideRule("Overtime & Night Shifts (Workers only)",
                "Office & Admin never earn OT. Regular OT + premix holes → HW1.5 (1.5×). Night-shift-only day (no day shift) → I - NW 1.5 (1.5×). Extra projects beyond 2 in a day → +0.5 shift (DAY)."),
        },
        AccentColor: Color.FromArgb(26, 115, 232));


    // =========================================================================
    // 2. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();

    // =========================================================================
    // 3. THUMBPRINT TERMINAL PUSH CALLBACK
    // =========================================================================
    public void OnPushStaffToTerminalClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        TerminalSync.Run();
    }
}
