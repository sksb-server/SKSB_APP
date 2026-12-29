namespace SKSB_App.StaffManager;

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
    });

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
}
