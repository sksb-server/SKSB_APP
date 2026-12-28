namespace SKSB_App.ScheduleManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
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
    protected override ISaveContract Contract => Events.ScheduleSyncDescriptor;
    protected override string TabId => "tabScheduleManager";
    protected override string TabLabel => "Schedule Manager";

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpSchedulePersistence",
        groupLabel: "Schedule Database Sync",
        loadId: "btnLoadSchedule",
        loadScreentip: "Load Schedule",
        loadSupertip: "Syncs the thumbprint terminal (when reachable), then fetches the dispatch board, attendance entries, rollup, preferences and teams for the selected date. Unsaved drafts are kept and merged; only conflicting drafts are offered for discard.",
        saveId: "btnSaveSchedule",
        saveScreentip: "Save Schedule",
        saveSupertip: "Validates the board (duplicate workers block the save), rolls punches up into daily attendance and commits everything.");

    protected override WorkflowGuideSpec? WorkflowGuide => WorkflowGuideCatalog.Schedule;

    // An empty day still populates the board and the reference tables.
    protected override bool PopulateWhenEmpty => true;
    protected override bool ShowEmptyLoadDialog => false;

    protected override bool ShouldSumColumnInTotalRow(string header) =>
        header.Contains("Shift", StringComparison.OrdinalIgnoreCase) ||
        header.Contains("Hours", StringComparison.OrdinalIgnoreCase);

    // =========================================================================
    // 2. SCHEDULE GROUPS
    // =========================================================================
    protected override string GetCustomGroupsXml() => @"
                <group id='grpScheduleDay' getLabel='GetCustomLabel'>
                  <box id='boxWorkingDay' boxStyle='vertical'>
                    <labelControl id='lblWorkingDate' getLabel='GetWorkingDateLabel' />
                    <labelControl id='lblWorkingDayOfWeek' getLabel='GetWorkingDayOfWeekLabel' />
                    <labelControl id='lblWorkingDayRelation' getLabel='GetWorkingDayRelationLabel' />
                  </box>
                  <button id='btnPrevDay' getLabel='GetCustomLabel' size='large' imageMso='LeftArrow2' onAction='OnPreviousDayClicked'
                          getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' />
                  <button id='btnToday' getLabel='GetCustomLabel' size='large' imageMso='DateAndTimeInsert' onAction='OnTodayClicked'
                          getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' />
                  <button id='btnNextDay' getLabel='GetCustomLabel' size='large' imageMso='RightArrow2' onAction='OnNextDayClicked'
                          getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' />
                </group>
                <group id='grpScheduleBoard' getLabel='GetCustomLabel'>
                  <menu id='mnuPrintSchedule' getLabel='GetCustomLabel' size='large' imageMso='FilePrintPreview'
                        getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip'>
                    <button id='btnPrintPlannedSchedule' getLabel='GetCustomLabel' imageMso='FilePrintPreview' onAction='OnPrintPlannedScheduleClicked'
                            getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' />
                    <button id='btnPrintRecordSchedule' getLabel='GetCustomLabel' imageMso='FilePrint' onAction='OnPrintRecordScheduleClicked'
                            getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' />
                  </menu>
                  <button id='btnStageStore' getLabel='GetCustomLabel' size='large' imageMso='GroupSmartArtQuickStyles' onAction='OnStageStoreWorkersClicked'
                          getEnabled='GetEditActionEnabled'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip' />
                  <button id='btnPushTelegramSchedule' getLabel='GetCustomLabel' size='large' imageMso='FileSendAsAttachment'
                          getEnabled='GetEditActionEnabled'
                          onAction='OnPushTelegramScheduleClicked'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip' />
                </group>
                <group id='grpScheduleFiles' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree' getLabel='GetCustomLabel' size='large' imageMso='Folder'
                          getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip'
                          getPressed='GetFileTreePanelPressed' onAction='OnToggleFileTreePanelClicked' />
                  <button id='btnCheckInSites' getLabel='GetCustomLabel' size='large' imageMso='OutlookGlobe' onAction='OnCheckInSitesClicked'
                          getScreentip='GetCustomScreentip' getSupertip='GetCustomSupertip' />
                </group>";

    // =========================================================================
    // 3. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();

    // =========================================================================
    // 4. DAY NAVIGATION
    // =========================================================================
    public void OnPreviousDayClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.GoToDate(Events.CurrentDate().AddDays(-1)));

    public void OnNextDayClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.GoToDate(Events.CurrentDate().AddDays(1)));

    public void OnTodayClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.GoToDate(DateOnly.FromDateTime(DateTime.Today)));

    public void OnPrintScheduleClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => BoardPrinter.ExportPrintableSchedulePdf(SchedulePrintMode.Planned));

    public void OnPrintPlannedScheduleClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => BoardPrinter.ExportPrintableSchedulePdf(SchedulePrintMode.Planned));

    public void OnPrintRecordScheduleClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => BoardPrinter.ExportPrintableSchedulePdf(SchedulePrintMode.Record));

    public void OnStageStoreWorkersClicked(IRibbonControl _) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.StageUnassignedWorkersOnBoard());

    public void OnPushTelegramScheduleClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => TelegramPush.Run());

    // =========================================================================
    // 4b. SERVER FILES & CHECK-IN SITES
    // =========================================================================
    protected override void RegisterCustomAiCommands() => AiCommandRegistry.RegisterRange(new[]
    {
        AiCommand("schedule.prev_day", "Previous Day", "schedule", AiCommandTier.Safe, "Go to the previous schedule day.", ManagerAccessLevel.ReadOnly, () => OnPreviousDayClicked(null!)),
        AiCommand("schedule.today", "Go to Today", "schedule", AiCommandTier.Safe, "Go to today's schedule.", ManagerAccessLevel.ReadOnly, () => OnTodayClicked(null!)),
        AiCommand("schedule.next_day", "Next Day", "schedule", AiCommandTier.Safe, "Go to the next schedule day.", ManagerAccessLevel.ReadOnly, () => OnNextDayClicked(null!)),
        AiCommand("schedule.check_in_sites", "Check In Sites", "schedule", AiCommandTier.Safe, "Check in the scheduled sites.", ManagerAccessLevel.ReadOnly, () => OnCheckInSitesClicked(null!)),
        AiCommand("schedule.print", "Print Schedule", "schedule", AiCommandTier.Confirm, "Print the Planned Schedule (1-page Day Work PDF).", ManagerAccessLevel.ReadOnly, () => OnPrintPlannedScheduleClicked(null!)),
        AiCommand("schedule.print_record", "Print Full Record", "schedule", AiCommandTier.Confirm, "Print the Full Record schedule (Project and Duty with Night Work PDF).", ManagerAccessLevel.ReadOnly, () => OnPrintRecordScheduleClicked(null!)),
        AiCommand("schedule.stage_store", "Stage Store", "schedule", AiCommandTier.Confirm, "Stage store items for the schedule.", ManagerAccessLevel.Edit, () => OnStageStoreWorkersClicked(null!)),
        AiCommand("schedule.push_telegram", "Push Schedule to Telegram", "schedule", AiCommandTier.HighImpact, "Send the schedule to workers via Telegram.", ManagerAccessLevel.Edit, () => OnPushTelegramScheduleClicked(null!), requireOnline: true),
    });
    protected override string FileTreeManagerKey => "schedule";

    protected override void OnFileTreeNavigateToEntity(string entityId) => SheetMapper.SelectFromFileTree(entityId);

    protected override bool OnAiNavigateToDate(DateOnly targetDate)
    {
        SheetMapper.GoToDate(targetDate);
        return true;
    }

    public void OnCheckInSitesClicked(IRibbonControl control) => QueueGuarded("Check-in sites", CheckInSitesDialog.ShowInteractive);

    private static void QueueGuarded(string name, Action action) =>
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try { action(); }
            catch (Exception ex) { AppLogger.Error($"[ScheduleRibbon] {name} failed", ex); }
        });

    private static DateOnly DisplayedDate => SheetMapper.LoadedDate ?? DateOnly.FromDateTime(DateTime.Today);

    public string GetWorkingDateLabel(IRibbonControl control)
        => Loc.T("schedule.workingDay.date", DisplayedDate.ToString("dd MMM yyyy"));

    public string GetWorkingDayOfWeekLabel(IRibbonControl control)
    {
        string dayKey = $"schedule.dayOfWeek.{DisplayedDate.DayOfWeek.ToString().ToLowerInvariant()}";
        return Loc.T("schedule.workingDay.day", Loc.T(dayKey));
    }

    public string GetWorkingDayRelationLabel(IRibbonControl control)
    {
        int diff = DisplayedDate.DayNumber - DateOnly.FromDateTime(DateTime.Today).DayNumber;
        return diff switch
        {
            0 => Loc.T("schedule.workingDay.today"),
            -1 => Loc.T("schedule.workingDay.yesterday"),
            < -1 => Loc.T("schedule.workingDay.pastDays", -diff),
            1 => Loc.T("schedule.workingDay.tomorrow"),
            _ => Loc.T("schedule.workingDay.upcomingDays", diff)
        };
    }

    internal static void RefreshWorkingDayDisplay()
    {
        try { RibbonUi?.InvalidateControl("lblWorkingDate"); } catch { }
        try { RibbonUi?.InvalidateControl("lblWorkingDayOfWeek"); } catch { }
        try { RibbonUi?.InvalidateControl("lblWorkingDayRelation"); } catch { }
    }

    /// <summary>Refreshes the draft-count status label (cheap; safe from any macro-thread caller).</summary>
    internal static void RefreshDraftStatus()
    {
        try { RibbonUi?.InvalidateControl("lblServerPending"); } catch { }
    }

    // =========================================================================
    // 5. ROW MANAGEMENT HOOKS
    // =========================================================================
    protected override void OnAfterPurgeSheetData() => ScheduleBoardMapper.ResetSlotCount();

    protected override void OnAfterDuplicateRowsCleaned(int removedCount) => SheetMapper.OnDuplicateRowsCleaned();
}
