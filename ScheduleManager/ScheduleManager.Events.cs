namespace SKSB_App.ScheduleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.RuntimeUI.Undo;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Entry;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Entry;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Validation;

public class Events : ManagerEventsBase<ScheduleRecord>
{
    // =========================================================================
    // 1. MODULE SAVE CONTRACT
    // =========================================================================
    // Static so it is fully initialised before ManagerEventsBase's constructor reads Contract.
    public static readonly SaveContract<ScheduleRecord> ScheduleSyncDescriptor = new()
    {
        ModuleName = "Schedule Manager",
        ServerTableName = "daily_project_schedules",
        ProvenanceTableKeys = new[] { "DailyProjectSchedule", "AttendanceEntriesTable", "WorkerPreferencesTable", "PublicHolidaysTable", "TeamTable", "SkillsTable", "ProjectRequirementsTable", "DailyDispatchTable" },
        WindowCaption = "Schedule_Manager",
        MasterSheetAliases = SheetMapper.MasterSheetAliases,
        MasterTableName = SheetMapper.MasterTableName,
        EnumsToSync = new[]
        {
            typeof(Shifts),
            typeof(AttendanceStatus),
            typeof(AttendanceEntryType),
            typeof(AttendanceSource),
            typeof(Days),
            typeof(VehicleType),
            typeof(ProjectType),
            typeof(DailyDispatchCategory)
        },
        ExtractAndValidate = () => SheetMapper.ExtractScheduleRecordWithDiagnostics(),
        IsDatasetEmpty = IsEmpty,
        // Reference tables (teams, preferences) and the board must load even before any day has been scheduled.
        PopulateStartupWhenEmpty = true,
        SaveToServer = schedule =>
        {
            bool ok = ServerSyncCommands.SaveScheduleSilent(schedule, out string err);
            if (ok) SheetMapper.MarkSaved(schedule.AttendanceEntries, persistedToServer: true);
            return (ok, err);
        },
        SaveToServerWithConflictCheck = (schedule, force) =>
        {
            bool ok = ServerSyncCommands.SaveScheduleWithDelta(schedule, force, out string err, out var conflicts);
            if (ok) SheetMapper.MarkSaved(schedule.AttendanceEntries, persistedToServer: true);
            return (ok, err, conflicts);
        },
        // "Keep Server Values" in the pane's Conflict Mode: re-baseline only the conflicting rows / date board.
        OnAcceptServerValues = ServerSyncCommands.AcceptServerConflictBaselines,
        SaveToOffline = schedule =>
        {
            OfflineSnapshot.SaveOfflineSnapshot(schedule);
            SheetMapper.MarkSaved(schedule.AttendanceEntries, persistedToServer: false);
        },
        PopulateWorksheet = schedule => SheetMapper.PopulateWorksheet(schedule),
        // Post-save: board + daily attendance only; never rewrites the 10k+ row AttendanceEntriesTable.
        RefreshAfterSave = schedule => SheetMapper.RefreshAfterSave(schedule),
        // Startup / "Load from System": bundled best-effort thumbprint terminal sync (online + editable only), then the
        // schedule; also refreshes the SQL Payroll public holiday calendar for the session.
        FetchFromServer = () => ServerSyncCommands.FetchSchedule(CurrentDate(), refreshPayrollCalendar: true),
        HydrateProvenance = sched =>
        {
            foreach (var e in sched.AttendanceEntries ?? new())
            {
                if (e.EntryId <= 0 || e.Source == AttendanceSource.Manual) continue;
                string ext = e.Source == AttendanceSource.Thumbprint ? SKSB_App.Core.Types.Attributes.ExternalSystems.ZkTeco
                    : SKSB_App.Core.Types.Attributes.ExternalSystems.Telegram;
                SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.SeedRowSource("AttendanceEntriesTable",
                    e.EntryId.ToString(System.Globalization.CultureInfo.InvariantCulture), ext);
            }
        },
        // Ribbon status label: unsaved board slots / dismissals / entries + local draft & pending-upload extras (cached).
        CountUnsavedDrafts = SheetMapper.CountUnsavedDrafts,
        // "Load from System" keeps drafts and only offers to discard the ones that conflict with the server copy.
        FetchWithDraftReconciliation = SheetMapper.FetchWithDraftReconciliation,
        // One-time advisory when SQL Payroll has no public holidays for the current year.
        OnAfterLoad = ServerSyncCommands.ShowPendingHolidayAdvisory,
        ValidateOfflinePayload = schedule => schedule != null && schedule.DailyScheduleDate.Year > 2000,
        ConfirmBeforeSave = ConfirmPastSave,
        // "Proceed with Save": unaccounted active workers default into STOR PJ / STOR KLANG.
        OnProceedWithWarnings = SheetMapper.AutoStageUnaccountedWorkers,
        FormatConflictSummary = (local, server) =>
            $"  Local Offline : {local.DailyScheduleDate:yyyy-MM-dd} - {local.Projects.Count} slot(s), {local.WorkerAttendance.Count} attendance row(s), {local.AttendanceEntries.Count} punch(es)\n" +
            $"  Server Copy   : {server.DailyScheduleDate:yyyy-MM-dd} - {server.Projects.Count} slot(s), {server.WorkerAttendance.Count} attendance row(s), {server.AttendanceEntries.Count} punch(es)"
    };

    protected override SaveContract<ScheduleRecord> Contract => ScheduleSyncDescriptor;

    /// <summary>
    /// Past-record failsafe: only prompts when the user actually changed the board / entries / attendance on a date before
    /// today, so merely viewing history (or closing Excel after viewing it) never nags.
    /// </summary>
    private static bool ConfirmPastSave(ScheduleRecord schedule)
    {
        if (!SheetMapper.HasUnsavedRecordEdits) return true;
        var dates = new[] { schedule.DailyScheduleDate }.Concat(SheetMapper.GetModifiedAttendanceEntryDates(schedule.AttendanceEntries));
        return PastRecordGuard.ConfirmPastRecordsSave(dates, "Schedule Manager");
    }

    private static bool IsEmpty(ScheduleRecord? s) =>
        s == null ||
        (s.Projects.Count == 0 && s.WorkerAttendance.Count == 0 && s.AttendanceEntries.Count == 0 &&
         s.Preferences.Count == 0 && s.Teams.Count == 0 && s.Skills.Count == 0 && s.ProjectSkillRequirements.Count == 0);

    /// <summary>The date typed on the board (today when the cell is empty or no workbook is open).</summary>
    internal static DateOnly CurrentDate()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb != null)
            {
                try
                {
                    object? active = wb.ActiveSheet;
                    if (active != null && ScheduleBoardMapper.IsBoardSheet(active) && ScheduleBoardMapper.ReadDate(active) is { } activeDate)
                        return activeDate;
                }
                catch { }

                dynamic? board = SheetMapperHelper.ResolveSheetSafely((object)wb, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
                if (board != null)
                {
                    DateOnly? d = ScheduleBoardMapper.ReadDate((object)board);
                    if (d.HasValue) return d.Value;
                }
            }
        }
        catch { }
        return DateOnly.FromDateTime(DateTime.Today);
    }

    // =========================================================================
    // 2. ADD-IN LIFECYCLE (board dropdowns + live observer)
    // =========================================================================
    // Pinned in a static field: ParameterCells keeps a reference but the delegate identity is needed to unregister.
    private static readonly Action<dynamic, dynamic> SheetObserver = SheetMapper.OnSheetChanged;
    private static bool _boardHooked;
    private static readonly Func<dynamic, bool> BoardUndoGuard = ws => ScheduleBoardMapper.IsBoardSheet((object)ws);

    public override void AutoOpen()
    {
        base.AutoOpen();
        if (_boardHooked) return;
        ScheduleBoardMapper.RegisterDropdowns();
        SheetMapper.RegisterPreferenceDropdowns();
        ScheduleFilesCoordinator.RegisterProofDropdown();
        ScheduleFilesCoordinator.RegisterSourceTabProvider();
        ScheduleFileActionOverlay.Register();
        ScheduleBoardCellGuide.Register();
        RuleEvaluator.RegisterTodayDefaultProvider(SheetMapper.EntriesTableName, () => SheetMapper.LoadedDate ?? CurrentDate());
        ParameterCells.RegisterChangeObserver(SheetObserver);
        UndoManager.RegisterCustomSheetGuard(BoardUndoGuard);
        _boardHooked = true;
    }

    public override void AutoClose()
    {
        ParameterCells.UnregisterChangeObserver(SheetObserver);
        UndoManager.UnregisterCustomSheetGuard(BoardUndoGuard);
        ScheduleFileActionOverlay.Unregister();
        ScheduleBoardCellGuide.Unregister();
        ScheduleFilesCoordinator.UnregisterSourceTabProvider();
        RuleEvaluator.UnregisterTodayDefaultProvider(SheetMapper.EntriesTableName);
        CustomDropdowns.Clear();
        PastRecordGuard.ResetEditSession(SheetMapper.GuardSession);
        _boardHooked = false;
        base.AutoClose();
    }

    // =========================================================================
    // 2b. READ-ONLY "Check-In Location" COLUMN GUARD
    // =========================================================================
    private const string CheckInLocationHeader = "Check-In Location";
    private static bool _isRevertingLocation;

    /// <summary>
    /// When a user edit touches the Check-In Location column of AttendanceEntriesTable, queues an Undo (events off) and
    /// returns true so the caller skips normal processing. Programmatic writes (frozen/refresh) never reach here.
    /// </summary>
    internal static bool TryRevertCheckInLocationEdit(object sheetObj, object targetObj)
    {
        if (_isRevertingLocation) return true;
        try
        {
            dynamic sheet = sheetObj, target = targetObj;
            dynamic table = sheet.ListObjects[SheetMapper.EntriesTableName];
            dynamic header = table.HeaderRowRange;
            int firstCol = (int)header.Column;
            int colCount = (int)header.Columns.Count;
            int locCol = -1;
            for (int i = 1; i <= colCount; i++)
            {
                if (string.Equals(Convert.ToString(header.Cells[1, i].Value2)?.Trim(), CheckInLocationHeader, StringComparison.OrdinalIgnoreCase))
                { locCol = firstCol + i - 1; break; }
            }
            if (locCol < 0) return false;

            int tFirst = (int)target.Column;
            int tLast = tFirst + (int)target.Columns.Count - 1;
            if (locCol < tFirst || locCol > tLast) return false;
            // Only revert when the edit is confined to that column; mixed pastes are left to normal processing.
            if (tFirst != tLast) return false;
        }
        catch { return false; }

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            dynamic? xlApp = null;
            bool prevEvents = true;
            try
            {
                _isRevertingLocation = true;
                xlApp = ExcelDnaUtil.Application;
                try { prevEvents = (bool)xlApp.EnableEvents; } catch { }
                try { xlApp.EnableEvents = false; } catch { }
                try { xlApp.Undo(); }
                catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Check-In Location undo failed: {ex.Message}"); }
                SheetOperations.ShowStatusConfirmation("Check-In Location is read-only.");
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Check-In Location revert warning: {ex.Message}"); }
            finally
            {
                try { if (xlApp != null) xlApp.EnableEvents = prevEvents; } catch { }
                _isRevertingLocation = false;
            }
        });
        return true;
    }

    // =========================================================================
    // 3. LOOKUP SYNCHRONISATION (runs on the Excel macro thread via the base class)
    // =========================================================================
    protected override void SyncCustomLookups(bool isInteractive)
    {
        try { ServerSyncCommands.SyncLookupLists(CurrentDate()); }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Lookup sync warning: {ex.Message}"); }
    }

    // =========================================================================
    // 4. COMMAND ENTRY POINTS (Excel-DNA only registers commands on non-generic types)
    // =========================================================================
    public static void RunHotKeySave() => ExecuteHotKeySave();

    public static void RunDelayedAutoLoad() => ExecuteDelayedAutoLoad();
}
