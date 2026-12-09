namespace SKSB_App.ScheduleManager;

using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Validation;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.ThumbprintSync;
using SKSB_App.Core.Types;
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
        loadSupertip: "Fetches the dispatch board, attendance entries, rollup, preferences and teams for the selected date from PostgreSQL or offline storage.",
        saveId: "btnSaveSchedule",
        saveScreentip: "Save Schedule",
        saveSupertip: "Validates the board (duplicate workers block the save), rolls punches up into daily attendance and commits everything.");

    protected override WorkflowGuideSpec? WorkflowGuide => _workflowGuide;

    private static readonly WorkflowGuideSpec _workflowGuide = new(
        WindowTitle: "Daily Dispatch, Attendance & Payroll Guide",
        Subtitle: "One-time setup on the Preference sheets (Skills -> Teams -> Worker Preferences -> Project Requirements), then follow this 5-step daily sequence to dispatch crews, reconcile punches, and auto-stage monthly hours into SQL Payroll.",
        Steps: new[]
        {
            new WorkflowGuideStep("Select the Working Day",
                "Click Previous Day, Today, or Next Day in the Ribbon (or change the date in cells A2/B2). Editing past dates is guarded by PastRecordGuard, and staff active status / license validity are evaluated as of the selected Schedule Date."),
            new WorkflowGuideStep("Assign Workers/Teams & Vehicles on the Daily Schedule",
                "Assign workers/teams and vehicles to Day and Night project slots (enter manual Project Start/End times or premix holes when needed). Duplicate worker assignments on the same slot block saving until resolved. Optionally click Print Schedule for a clean PDF for site supervisors."),
            new WorkflowGuideStep("Sync Thumbprint Terminal & Review Attendance Entries",
                "Click Sync Thumbprint Terminal to pull biometric punches into Attendance Entries. Approve WhatsApp rows, void bad punches by setting Is Approved = FALSE, and add an Override Reason on every Manual override."),
            new WorkflowGuideStep("Roll Up Attendance",
                "Click Roll Up Attendance to compute shifts, late/early-out half-shifts, overtime (HW1.5), night-shift (I - NW 1.5), Public Holiday multipliers, and extra-project bonuses into the Daily Attendance table. Check any amber ⚠ fallback rows."),
            new WorkflowGuideStep("Save (Ctrl+S) to Commit & Stage SQL Payroll",
                "Click Save (Ctrl+S) to validate and commit the day's schedule and attendance. Every online Save automatically recalculates the full month (1st–last day) and stages Pending Wages (PT_WA), Pending Overtime (PT_OT), and Pending Unpaid Leave (PT_UL) into SQL Payroll in the background."),
        },
        RulesHeading: "Quick Attendance & Payroll Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("One-Time Preference Setup",
                "Fill the Preference sheets once, in order: Skills -> Teams -> Worker Preferences -> Project Requirements. Revisit only when skills, teams, or project needs change."),
            new WorkflowGuideRule("Regular Shift & Paid Leaves",
                "1.0 shift when present on time or on approved paid leave (AL/MC/HL); 0.5 when late or early checkout; 0 when absent or unpaid leave (UL deducted for MONTHLY staff)."),
            new WorkflowGuideRule("Public Holidays",
                "Everyone (including DW-X daily workers) gets 1.0 paid shift if unworked. If scheduled & worked on a Public Holiday → 2 × regular shift (PH 3.0 for DW-X, +1.0 DAY for MONTHLY on time; late 0.5 pays 1.0× base). Any OT on a Public Holiday is still 1.5× (HW1.5)."),
            new WorkflowGuideRule("Overtime & Night Shifts (Workers only)",
                "Office & Admin never earn OT. Regular OT + premix holes → HW1.5 (1.5×). Night-shift-only day (no day shift) → I - NW 1.5 (1.5×). Extra projects beyond 2 in a day → +0.5 shift (DAY)."),
        },
        AccentColor: Color.FromArgb(26, 115, 232));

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
                  <button id='btnPrintSchedule' getLabel='GetCustomLabel' size='large' imageMso='FilePrintPreview' onAction='OnPrintScheduleClicked'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip' />
                </group>
                <group id='grpScheduleAttendance' getLabel='GetCustomLabel'>
                  <button id='btnRollup' getLabel='GetCustomLabel' size='large' imageMso='Refresh' onAction='OnRollupClicked'
                          getEnabled='GetEditActionEnabled'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip' />
                  <button id='btnSyncTerminal' getLabel='GetCustomLabel' size='large' imageMso='AccessRefreshAllLists' onAction='OnSyncTerminalClicked'
                          getEnabled='GetEditActionEnabled'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip' />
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
        ExcelAsyncUtil.QueueAsMacro(() => BoardPrinter.ExportPrintableSchedulePdf());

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

    // =========================================================================
    // 5. ATTENDANCE
    // =========================================================================
    protected override void OnAfterPurgeSheetData() => ScheduleBoardMapper.ResetSlotCount();

    protected override void OnAfterDuplicateRowsCleaned(int removedCount) => SheetMapper.OnDuplicateRowsCleaned();

    public void OnRollupClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.RefreshDerived(reloadContext: true, rollup: true, ensureAdminEntries: true));
    }

    public void OnSyncTerminalClicked(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        // Read state on the macro thread, talk to the terminal/database on a worker thread, write back on the macro thread.
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            DateOnly date = Events.CurrentDate();
            bool isOnline = ServerEnvironment.IsOnline;
            string? addinDir = null;
            try { addinDir = Path.GetDirectoryName(ExcelDnaUtil.XllPath); } catch { }

            if (!isOnline) { SyncTerminalOffline(date, addinDir); return; }

            var knownStaffIds = Roster.AttendanceStaff.Select(s => s.Id).ToHashSet();
            var sheetThumbprintEntries = SheetMapper.ReadCurrentSheetEntries().Where(e => e.Source == AttendanceSource.Thumbprint).ToList();
            SetStatus(Loc.T("schedule.syncTerminal.statusSyncing", DeviceSyncManager.DefaultIp));
            AppLogger.Info($"[ScheduleManager] Syncing all punches from thumbprint terminal ({DeviceSyncManager.DefaultIp})...");

            Task.Run(async () =>
            {
                try
                {
                    var punches = await DeviceSyncManager.FetchPunchesAsync(since: null, addinDirectory: addinDir);
                    if (punches.Count == 0)
                    {
                        ExcelAsyncUtil.QueueAsMacro(() =>
                        {
                            SetStatus(false);
                            MessageBox.Show(Loc.T("schedule.syncTerminal.zeroPunches", DeviceSyncManager.DefaultIp),
                                Loc.T("schedule.syncTerminal.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                        });
                        return;
                    }

                    DateOnly firstDate = DateOnly.FromDateTime(punches.Min(p => p.Timestamp));
                    DateOnly lastDate = DateOnly.FromDateTime(punches.Max(p => p.Timestamp));
                    // Per-date Day Start Times: each working day runs from its own start to the next date's start.
                    var dayStarts = ServerSyncCommands.FetchDayStartTimesSince(firstDate.AddDays(-1));
                    TimeOnly DayStartFor(DateOnly d) => dayStarts.TryGetValue(d, out var t) ? t : DeviceSyncManager.DefaultDayStartTime;
                    var dbEntries = ServerSyncCommands.FetchThumbprintEntriesSince(firstDate.AddDays(-1));
                    var existing = dbEntries.Concat(sheetThumbprintEntries).ToList();

                    var (newEntries, duplicates, unknown) = DeviceSyncManager.BuildEntries(punches, existing, id => knownStaffIds.Contains(id), DayStartFor);
                    int savedToDb = newEntries.Count > 0 ? ServerDispatcher.InsertAttendanceEntries(newEntries) : 0;

                    int totalDays = punches.Select(p => DeviceSyncManager.WorkingDate(DateOnly.FromDateTime(p.Timestamp), TimeOnly.FromDateTime(p.Timestamp), DayStartFor)).Distinct().Count();
                    int savedDays = newEntries.Select(e => DeviceSyncManager.WorkingDate(e.Date, e.Time, DayStartFor)).Distinct().Count();

                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            var allPersisted = dbEntries.Concat(newEntries).ToList();
                            var (totalAddedToSheet, addedForDate) = SheetMapper.MergePersistedEntries(allPersisted, date);
                            string savedDaysSuffix = savedToDb > 0 ? Loc.T("schedule.syncTerminal.savedDaysSuffix", savedDays) : string.Empty;
                            string refreshedNote = addedForDate > 0 ? " " + Loc.T("schedule.syncTerminal.refreshedNote") : string.Empty;
                            string msg = Loc.T(
                                "schedule.syncTerminal.onlineSummary",
                                DeviceSyncManager.DefaultIp,
                                punches.Count,
                                firstDate.ToString("dd MMM yyyy"),
                                lastDate.ToString("dd MMM yyyy"),
                                totalDays,
                                savedToDb,
                                savedDaysSuffix,
                                totalAddedToSheet,
                                addedForDate,
                                date.ToString("dd MMM yyyy"),
                                duplicates,
                                unknown,
                                refreshedNote);
                            SetStatus(false);
                            MessageBox.Show(msg, Loc.T("schedule.syncTerminal.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        catch (Exception ex2)
                        {
                            AppLogger.Error("[ScheduleManager] Merging terminal punches failed", ex2);
                            MessageBox.Show(Loc.T("schedule.syncTerminal.mergeFailed", ex2.Message), Loc.T("schedule.syncTerminal.title"), MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                        finally { SetStatus(false); }
                    });
                }
                catch (Exception ex)
                {
                    AppLogger.Error("[ScheduleManager] Terminal sync failed", ex);
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        SetStatus(false);
                        MessageBox.Show(Loc.T("schedule.syncTerminal.failed", ex.Message), Loc.T("schedule.syncTerminal.title"), MessageBoxButtons.OK, MessageBoxIcon.Error);
                    });
                }
            });
        });
    }

    private static void SetStatus(object value)
    {
        try { ((dynamic)ExcelDnaUtil.Application).StatusBar = value; } catch { }
    }

    /// <summary>Offline fallback: all punches are read from the terminal and appended to the sheet, filtered to the displayed date. Macro thread.</summary>
    private static void SyncTerminalOffline(DateOnly date, string? addinDir)
    {
        if (date < DateOnly.FromDateTime(DateTime.Today) &&
            !PastRecordGuard.ConfirmPastRecordEdit(SheetMapper.GuardSession, date, "Schedule Manager"))
        {
            SheetOperations.ShowStatusConfirmation(Loc.T("schedule.syncTerminal.cancelled"));
            return;
        }
        AppLogger.Info($"[ScheduleManager] Offline: syncing all punches from thumbprint terminal ({DeviceSyncManager.DefaultIp})...");
        SetStatus(Loc.T("schedule.syncTerminal.statusSyncing", DeviceSyncManager.DefaultIp));
        Task.Run(async () =>
        {
            try
            {
                var punches = await DeviceSyncManager.FetchPunchesAsync(since: null, addinDirectory: addinDir);
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        var (added, duplicates, unknown) = SheetMapper.AppendTerminalPunches(punches, date);
                        SetStatus(false);
                        MessageBox.Show(
                            Loc.T(
                                "schedule.syncTerminal.offlineSummary",
                                DeviceSyncManager.DefaultIp,
                                punches.Count,
                                added,
                                duplicates,
                                unknown,
                                date.ToString("dd MMM yyyy")),
                            Loc.T("schedule.syncTerminal.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex2)
                    {
                        AppLogger.Error("[ScheduleManager] Appending terminal punches failed", ex2);
                        MessageBox.Show(Loc.T("schedule.syncTerminal.appendFailed", ex2.Message), Loc.T("schedule.syncTerminal.title"), MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    finally { SetStatus(false); }
                });
            }
            catch (Exception ex)
            {
                AppLogger.Error("[ScheduleManager] Terminal sync failed", ex);
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    SetStatus(false);
                    MessageBox.Show(Loc.T("schedule.syncTerminal.failed", ex.Message), Loc.T("schedule.syncTerminal.title"), MessageBoxButtons.OK, MessageBoxIcon.Error);
                });
            }
        });
    }
}
