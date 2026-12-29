namespace SKSB_App.StaffManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Localization;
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
        loadSupertip: "Loads staff profiles, licenses, work permits, salaries, and leaves from PostgreSQL.",
        saveId: "btnSaveStaff",
        saveScreentip: "Save Staff Records",
        saveSupertip: "Validates and commits employee profiles, licenses, work permits, salaries, and leaves.");

    protected override string GetCustomGroupsXml() => @"
                <group id='grpStaffFiles' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree'
                                getLabel='GetCustomLabel'
                                size='large'
                                imageMso='Folder'
                                getScreentip='GetCustomScreentip'
                                getSupertip='GetCustomSupertip'
                                getPressed='GetFileTreePanelPressed'
                                onAction='OnToggleFileTreePanelClicked' />
                </group>
                <group id='grpThumbprintTerminal' getLabel='GetCustomLabel'>
                  <button id='btnPushStaffToTerminal'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='AccessRefreshAllLists'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnPushStaffToTerminalClicked' />
                </group>
                <group id='grpStaffTelegram' getLabel='GetCustomLabel'>
                  <button id='btnSendTelegramInvite'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='FileSendAsAttachment'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnSendTelegramInviteClicked' />
                </group>
                <group id='grpStaffPayroll' getLabel='GetCustomLabel'>
                  <button id='btnRunShadowPayroll'
                          getEnabled='GetShadowPayrollEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='Calculator'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnRunShadowPayrollClicked' />
                  <button id='btnManagePayrollRuns'
                          getEnabled='GetShadowPayrollEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='Lock'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnManagePayrollRunsClicked' />
                  <button id='btnExportPayrollFiles'
                          getEnabled='GetPayrollExportEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='ExportTextFile'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnExportPayrollFilesClicked' />
                  <button id='btnPayrollReports'
                          getEnabled='GetPayrollExportEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='ReportOutput'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnPayrollReportsClicked' />
                </group>";

    protected override string FileTreeManagerKey => "staff";

    // =========================================================================
    // 1a. WORKFLOW GUIDE
    // =========================================================================
    protected override WorkflowGuideSpec? WorkflowGuide => WorkflowGuideCatalog.Staff;

    // =========================================================================
    // 2. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();

    // =========================================================================
    // 3. AI COMMANDS & CUSTOM RIBBON CALLBACKS
    // =========================================================================
    protected override void RegisterCustomAiCommands() => AiCommandRegistry.RegisterRange(new[]
    {
        AiCommand("staff.push_terminal", "Push to Terminal", "staff", AiCommandTier.HighImpact, "Map active staff to thumbprint terminal UIDs and push updated IDs and names.", ManagerAccessLevel.Edit,
            () => ExcelAsyncUtil.QueueAsMacro(() => OnPushStaffToTerminalClicked(null!)), requireOnline: true),
        AiCommand("staff.send_telegram_invite", "Send Telegram Invite", "staff", AiCommandTier.HighImpact, "Send Telegram bot invites to the selected staff.", ManagerAccessLevel.Edit,
            () => ExcelAsyncUtil.QueueAsMacro(() => OnSendTelegramInviteClicked(null!)), requireOnline: true),
        AiCommand("staff.run_shadow_payroll", "Run Shadow Payroll", "staff", AiCommandTier.HighImpact, "Generate a non-authoritative shadow payroll run for a company and month.", ManagerAccessLevel.Edit,
            () => ExcelAsyncUtil.QueueAsMacro(() => OnRunShadowPayrollClicked(null!)), requireOnline: true),
        AiCommand("staff.manage_payroll_lifecycle", "Manage Payroll Lifecycle", "staff", AiCommandTier.HighImpact, "Review, approve, finalize/lock, or void payroll runs with full audit trail.", ManagerAccessLevel.Edit,
            () => ExcelAsyncUtil.QueueAsMacro(() => OnManagePayrollRunsClicked(null!)), requireOnline: true),
        AiCommand("staff.export_payroll_files", "Export Payroll Files", "staff", AiCommandTier.Confirm, "Export KWSP, PERKESO, EIS, HRDF, LHDN and bank IBG files for a selected payroll run (read-only).", ManagerAccessLevel.ReadOnly,
            () => ExcelAsyncUtil.QueueAsMacro(() => OnExportPayrollFilesClicked(null!)), requireOnline: true),
        AiCommand("staff.payroll_reports", "Payroll Reports & GL Export", "staff", AiCommandTier.Confirm, "Generate payslips, Borang EA/CP8D/Borang E exports and a SQL Accounting GL journal (read-only).", ManagerAccessLevel.ReadOnly,
            () => ExcelAsyncUtil.QueueAsMacro(() => OnPayrollReportsClicked(null!)), requireOnline: true),
    });

    public bool GetPayrollExportEnabled(IRibbonControl control) => AuthContext.CanViewSensitive(ManagerKeys.Staff);

    public void OnExportPayrollFilesClicked(IRibbonControl control)
    {
        if (!AuthContext.CanViewSensitive(ManagerKeys.Staff)) return;
        PayrollExports.Run();
    }

    public void OnPayrollReportsClicked(IRibbonControl control)
    {
        if (!AuthContext.CanViewSensitive(ManagerKeys.Staff)) return;
        PayrollReports.Run();
    }

    protected override string ResolveCustomControlText(IRibbonControl control, string kind) => (control?.Id, kind) switch
    {
        ("btnManagePayrollRuns", "label") => "Payroll\nLifecycle",
        ("btnManagePayrollRuns", "screentip") => "Manage Payroll Lifecycle",
        ("btnManagePayrollRuns", "supertip") => "Review, approve, finalize/lock, or void payroll runs with full audit trail.",
        ("btnExportPayrollFiles", _) when !Loc.TryT($"ribbon.custom.btnExportPayrollFiles.{kind}", out _) => kind switch
        {
            "label" => "Export Payroll\nFiles",
            "screentip" => "Export Statutory & Bank Files",
            "supertip" => "Exports KWSP Form A, PERKESO Form 8A & EIS, HRD Corp Levy, LHDN CP39/e-PCB, and Bank IBG files for a selected payroll run.",
            _ => string.Empty
        },
        ("btnPayrollReports", _) when !Loc.TryT($"ribbon.custom.btnPayrollReports.{kind}", out _) => kind switch
        {
            "label" => "Payslips, EA &\nGL Reports",
            "screentip" => "Export Payslips, Borang EA/CP8D & SQL Accounting GL Journal",
            "supertip" => "Generates printable HTML/PDF monthly payslips, annual LHDN Borang EA (CP8A) / CP8D / Borang E exports, and balanced SQL Accounting GL journal CSV/JSON.",
            _ => string.Empty
        },
        _ => base.ResolveCustomControlText(control!, kind)
    };

    public void OnPushStaffToTerminalClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly || !AuthContext.CanEdit(ManagerKeys.Staff)) return;
        TerminalSync.Run();
    }

    public void OnSendTelegramInviteClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly || !AuthContext.CanEdit(ManagerKeys.Staff)) return;
        TelegramInvite.RunForSelectedStaff();
    }

    public bool GetShadowPayrollEnabled(IRibbonControl control) =>
        !AuthContext.IsCurrentWorkbookReadOnly && AuthContext.CanEdit(ManagerKeys.Staff) && AuthContext.CanViewSensitive(ManagerKeys.Staff);

    public void OnRunShadowPayrollClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        if (!AuthContext.CanEdit(ManagerKeys.Staff) || !AuthContext.CanViewSensitive(ManagerKeys.Staff)) return;
        PayrollShadowRun.Run();
    }

    public void OnManagePayrollRunsClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        if (!AuthContext.CanEdit(ManagerKeys.Staff) || !AuthContext.CanViewSensitive(ManagerKeys.Staff)) return;
        PayrollLifecycle.ManageRuns();
    }
}
