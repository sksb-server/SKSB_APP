namespace SKSB_App.ScheduleManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.RuntimeUI.Undo;
using SKSB_App.Core.ThumbprintSync;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Entry;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;

internal static partial class SheetMapper
{
    // =========================================================================
    // 1. SHEET / TABLE IDENTITY
    // =========================================================================
    internal static readonly string[] MasterSheetAliases = { "Daily Attendances", "Daily Attendance", "Attendance" };
    internal const string MasterTableName = "DailyAttendanceTable";
    internal static readonly string[] PreferenceAliases = { "Preference", "Staff Preference", "Preferences" };
    /// <summary>Optional sheet holding <c>DailyDispatchTable</c>; absent in older templates (read / populate become no-ops).</summary>
    internal static readonly string[] DailyDispatchAliases = { "Daily Dispatch", "Daily_Dispatch" };
    private const string DailyDispatchTableName = "DailyDispatchTable";

    /// <summary>Reads <c>DailyDispatchTable</c> when the optional sheet + table exist; empty list otherwise.</summary>
    private static List<DailyDispatchRule> ReadDailyDispatchRules(object wbObj)
    {
        try
        {
            dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, DailyDispatchAliases, "Daily Dispatch");
            if (sheet == null) return new List<DailyDispatchRule>();
            return TableMapper.ExtractFromTable<DailyDispatchRule>((object)sheet!, DailyDispatchTableName)
                .Where(r => !string.IsNullOrWhiteSpace(r.CompanyName))
                .ToList();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Daily Dispatch sheet read skipped: {ex.Message}");
            return new List<DailyDispatchRule>();
        }
    }

    /// <summary>Writes <c>DailyDispatchTable</c> when the optional sheet + table exist (no-op otherwise). Caller owns the freeze.</summary>
    private static void PopulateDailyDispatchRules(object wbObj, List<DailyDispatchRule> rules)
    {
        if (rules == null || rules.Count == 0) return;
        try
        {
            dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, DailyDispatchAliases, "Daily Dispatch");
            if (sheet == null) return;
            TableMapper.PopulateTableSafe<DailyDispatchRule>((object)sheet!, DailyDispatchTableName, rules);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Daily Dispatch sheet populate skipped: {ex.Message}");
        }
    }

    internal const string WorkConfirmationsTableName = "WorkConfirmationsTable";
    private static readonly string[] WorkConfirmationsAliases = { "Work Confirmations", "Work Confirmation", "Confirmations" };

    private static DateOnly? _confirmDate;
    private static IReadOnlyDictionary<long, WorkConfirmStatus>? _confirmByStaffId;

    /// <summary>Work confirmations of the cached date by staff, or null when <paramref name="date"/> is not the cached date.</summary>
    internal static IReadOnlyDictionary<long, WorkConfirmStatus>? WorkConfirmationsFor(DateOnly date) =>
        _confirmDate == date ? _confirmByStaffId : null;

    /// <summary>Caches the date's confirmations for the rollup and writes <c>WorkConfirmationsTable</c> when the optional sheet exists (no-op otherwise).</summary>
    private static void PopulateWorkConfirmations(object wbObj, ScheduleRecord record)
    {
        _confirmDate = record.DailyScheduleDate;
        _confirmByStaffId = record.WorkConfirmations.GroupBy(w => w.StaffID).ToDictionary(g => g.Key, g => g.First().Status);
        try
        {
            dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, WorkConfirmationsAliases, "Work Confirmations");
            if (sheet == null || !SheetMapperHelper.HasListObject(sheet, WorkConfirmationsTableName)) return;
            TableMapper.PopulateTableSafe<DailyWorkConfirmation>((object)sheet!, WorkConfirmationsTableName, record.WorkConfirmations.OrderBy(w => w.StaffName).ToList());
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] WorkConfirmationsTable populate skipped: {ex.Message}"); }
    }

    /// <summary>Optional sheet holding <c>PublicHolidaysTable</c>; absent in older templates (read reports <c>sheetPresent = false</c>).</summary>
    internal static readonly string[] PublicHolidaysAliases = { "Public Holidays", "Public Holiday", "Holidays" };
    private const string PublicHolidaysTableName = "PublicHolidaysTable";

    /// <summary>Reads <c>PublicHolidaysTable</c>; <paramref name="sheetPresent"/> is false when the optional sheet/table is missing.</summary>
    private static List<PublicHolidayRecord> ReadPublicHolidays(object wbObj, out bool sheetPresent)
    {
        sheetPresent = false;
        try
        {
            dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, PublicHolidaysAliases, "Public Holidays");
            if (sheet == null || !SheetMapperHelper.HasListObject(sheet, PublicHolidaysTableName)) return new List<PublicHolidayRecord>();
            sheetPresent = true;
            return TableMapper.ExtractFromTable<PublicHolidayRecord>((object)sheet!, PublicHolidaysTableName)
                .Where(r => r.HolidayDate.Year > 2000 || !string.IsNullOrWhiteSpace(r.Description))
                .ToList();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Public Holidays sheet read skipped: {ex.Message}");
            sheetPresent = false;
            return new List<PublicHolidayRecord>();
        }
    }

    /// <summary>Writes <c>PublicHolidaysTable</c> when the optional sheet exists (no-op otherwise). Caller owns the freeze.</summary>
    private static void PopulatePublicHolidays(object wbObj, List<PublicHolidayRecord> holidays)
    {
        try
        {
            dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, PublicHolidaysAliases, "Public Holidays");
            if (sheet == null) return;
            var sorted = (holidays ?? new List<PublicHolidayRecord>()).OrderBy(h => h.HolidayDate).ToList();
            TableMapper.PopulateTableSafe<PublicHolidayRecord>((object)sheet!, PublicHolidaysTableName, sorted);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Public Holidays sheet populate skipped: {ex.Message}");
        }
    }

    internal static readonly string[] EntriesAliases = { "Attendance Entries", "Attendance_Entries" };
    internal const string EntriesTableName = "AttendanceEntriesTable";

    private static List<AttendanceEntry> SortEntries(IEnumerable<AttendanceEntry> source)
    {
        var list = source.ToList();
        foreach (var e in list) e.StaffName = Roster.NameOf(e.StaffID, e.StaffName);
        return list
            .OrderBy(e => ApprovalGuard.ReviewState(e) == RowApproval.Pending ? 0 : 1)
            .ThenBy(e => e.StaffName ?? string.Empty, StringComparer.OrdinalIgnoreCase)
            .ThenByDescending(e => e.Date)
            .ThenByDescending(e => e.Time)
            .ToList();
    }

    /// <summary>Day Start Time parameter: working-day boundary; punches before it belong to the previous working day.</summary>
    internal const string DayStartCell = "C2";

    /// <summary>Late Checked In Cut Off Time parameter (moved here from the retired 'Daily Salary' sheet).</summary>
    internal const string LateCutOffCell = "D2";

    /// <summary>OT Start Time parameter: day-band time clocked after this counts as overtime.</summary>
    internal const string OtStartCell = "E2";

    private static bool _isRefreshing;
    private static bool _refreshQueued;

    // Fingerprints of the attendance entries as last loaded / saved: PastRecordGuard only flags entries not in this set.
    private static HashSet<string> _loadedEntryFingerprints = new(StringComparer.Ordinal);

    // Fingerprints of entries known to match the PostgreSQL copy (excludes unpersisted Admin auto entries and
    // auto-derived ProjectID changes). Save upserts only entries NOT in this set; without a baseline it upserts all.
    private static HashSet<string> _persistedEntryFingerprints = new(StringComparer.Ordinal);
    private static bool _hasPersistedBaseline;

    // Attendance Entries is a pure punch log: the board never writes Project IDs into it. Blank-project punches are
    // attributed to on-board Planned Projects in memory only (AttendanceRollupService.BuildSpans).

    // Full-precision date/time: the default TimeOnly.ToString() drops seconds, which would let a new punch hide behind an
    // existing one in the same minute and be skipped by the delta upsert.
    private static string EntryFingerprint(AttendanceEntry e) =>
        string.Join("|",
            e.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            e.Time.ToString("HH:mm:ss.FFFFFFF", CultureInfo.InvariantCulture),
            e.StaffID,
            (e.ProjectID ?? string.Empty).Trim().ToUpperInvariant(),
            e.EntryType, e.Source,
            (e.OverrideReason ?? string.Empty).Trim(),
            e.ReviewStatus,
            FileButtonCellStyler.StripAttachPlaceholder(e.WhatsAppPicture),
            (e.CheckInLocation ?? string.Empty).Trim());

    // -------------------------------------------------------------------------
    // can_approve enforcement (EditNoApprove / ApproveOnly) on Attendance Entries
    // -------------------------------------------------------------------------
    private static readonly ApprovalBaseline<string> EntryApprovalBaseline = new();
    private static bool _hasEntryApprovalBaseline;

    /// <summary>Set when the user edits Preference / Lookups tables (not by auto-staging); reset with the unsaved flags.</summary>
    private static bool _preferencesEditedByUser;

    /// <summary>Device-synced punches (Thumbprint) and generated Admin entries are always auto-approved and never subject to can_approve checks.</summary>
    private static bool IsApprovalExempt(AttendanceEntry e) =>
        e.StaffID <= 0 || e.Source is AttendanceSource.Thumbprint or AttendanceSource.Admin;

    /// <summary>Every entry field except the review state / reason / reviewer trail.</summary>
    private static string EntryDataFingerprint(AttendanceEntry e) =>
        string.Join("|",
            e.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            e.Time.ToString("HH:mm:ss.FFFFFFF", CultureInfo.InvariantCulture),
            e.StaffID,
            (e.ProjectID ?? string.Empty).Trim().ToUpperInvariant(),
            e.EntryType, e.Source,
            (e.OverrideReason ?? string.Empty).Trim(),
            FileButtonCellStyler.StripAttachPlaceholder(e.WhatsAppPicture));

    private static void CaptureEntryApprovalBaseline(IEnumerable<AttendanceEntry> entries)
    {
        EntryApprovalBaseline.Capture(entries, ScheduleFilesCoordinator.EntryKey, e => ApprovalGuard.ReviewState(e), EntryDataFingerprint,
            e => !IsApprovalExempt(e));
        _hasEntryApprovalBaseline = true;
    }

    /// <summary>
    /// Applies the user's can_approve rules to the Attendance Entries (may reset edited Approved entries to Pending_Review).
    /// ApproveOnly additionally blocks edits to the dispatch board and Preference tables.
    /// </summary>
    private static void EnforceApprovalPermission(ScheduleRecord record, DateOnly date, List<ValidationIssue> errors)
    {
        var mode = ApprovalGuard.GetMode(ManagerKeys.Schedule);
        if (mode == ApprovalMode.Full) return;
        void Add(string sheet, string table, string header, string msg) =>
            errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, table, 0, 0, header, msg));

        if (_hasEntryApprovalBaseline)
        {
            var rows = (record.AttendanceEntries ?? new List<AttendanceEntry>()).Where(e => e != null && !IsApprovalExempt(e)).ToList();
            ApprovalGuard.Enforce(mode, "Schedule Manager", rows, EntryApprovalBaseline, ScheduleFilesCoordinator.EntryKey,
                e => !EntryApprovalBaseline.TryGet(ScheduleFilesCoordinator.EntryKey(e), out _),
                e => ApprovalGuard.ReviewState(e), EntryDataFingerprint, e => ApprovalGuard.ResetReview(e),
                e => $"Attendance Entries: {e.Date:dd/MM/yyyy} {e.Time:HH:mm} {e.EntryType} (Staff #{e.StaffID})",
                msg => Add("Attendance Entries", EntriesTableName, "Review Status", msg),
                k => $"Attendance Entries: {k.Replace('|', ' ')}");
        }

        if (mode != ApprovalMode.ApproveOnly) return;
        if (_renderedBaselineDate == date)
        {
            var cur = ByKey(record.Projects.Where(s => !IsIgnorableSlot(s))).ToDictionary(kv => kv.Key, kv => SlotSignature(kv.Value), StringComparer.OrdinalIgnoreCase);
            var bas = ByKey(_renderedBaselineProjects.Where(s => !IsIgnorableSlot(s))).ToDictionary(kv => kv.Key, kv => SlotSignature(kv.Value), StringComparer.OrdinalIgnoreCase);
            bool same = cur.Count == bas.Count && cur.All(kv => bas.TryGetValue(kv.Key, out var sig) && sig == kv.Value);
            if (!same)
                Add(ScheduleBoardMapper.DefaultSheetName, string.Empty, "Project", "Project Schedule: you only have Approve permission on Schedule Manager; the dispatch board cannot be edited.");
        }
        if (_preferencesEditedByUser)
            Add("Preference", string.Empty, string.Empty, "Preference: you only have Approve permission on Schedule Manager; Preference / lookup tables cannot be edited.");
    }

    internal static IEnumerable<DateOnly> GetModifiedAttendanceEntryDates(IEnumerable<AttendanceEntry> current) =>
        current.Where(e => !_loadedEntryFingerprints.Contains(EntryFingerprint(e))).Select(e => e.Date).Distinct().ToList();

    /// <param name="persistedToServer">
    /// True when <paramref name="entries"/> were committed to PostgreSQL (becomes the delta-upsert baseline);
    /// false for offline saves, which leave the server baseline untouched.
    /// </param>
    internal static void MarkSaved(IEnumerable<AttendanceEntry> entries, bool persistedToServer = true)
    {
        var list = entries as IList<AttendanceEntry> ?? entries.ToList();
        _loadedEntryFingerprints = new HashSet<string>(list.Select(EntryFingerprint), StringComparer.Ordinal);
        _hasUnsavedRecordEdits = false;
        _hasUnsavedGlobalEdits = false;
        _preferencesEditedByUser = false;

        if (persistedToServer)
        {
            CaptureEntryApprovalBaseline(list);
            _persistedEntryFingerprints = new HashSet<string>(list.Select(EntryFingerprint), StringComparer.Ordinal);
            _hasPersistedBaseline = true;
            _serverBaselineEntryFps = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var e in list.Where(e => e.StaffID > 0))
                _serverBaselineEntryFps[ScheduleFilesCoordinator.EntryKey(e)] = EntryFingerprint(e);
            _hasEntryBaseline = true;
        }

        // Saved entries are no longer drafts; RefreshAfterSave re-baselines the board.
        _cachedEntryDraftCount = 0;
        RibbonController.RefreshDraftStatus();
    }

    private static void ClearTableFilter(dynamic sheet, string tableName)
    {
        try
        {
            dynamic? table = TableMapper.ResolveTable(sheet, tableName);
            if (table?.AutoFilter != null && (bool)table.AutoFilter.FilterMode)
                table.AutoFilter.ShowAllData();
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Could not clear filter on {tableName}: {ex.Message}"); }
    }

    private static void ApplyDateFilter(dynamic sheet, string tableName, DateOnly date)
    {
        try
        {
            dynamic? table = TableMapper.ResolveTable(sheet, tableName);
            if (table == null) return;
            table.ShowAutoFilter = true;
            table.ShowAutoFilterDropDown = true;
            if (table.DataBodyRange == null) return;

            int dateColIndex = -1;
            int idx = 0;
            foreach (dynamic col in table.ListColumns)
            {
                idx++;
                string header = ((string?)col.Name ?? string.Empty).Trim();
                if (header.Equals("Date", StringComparison.OrdinalIgnoreCase)) { dateColIndex = idx; break; }
            }
            if (dateColIndex < 0) return;

            try
            {
                // Show the selected date AND blank rows (new entries) with a plain-string xlOr filter
                // (round-trips cleanly through TableRowManager.WithUnfilteredTable).
                long targetOa = (long)date.ToDateTime(TimeOnly.MinValue).ToOADate();
                object? raw = table.ListColumns[dateColIndex].DataBodyRange?.Value2;
                int firstMatchRow = -1;
                if (raw is object[,] arr)
                {
                    int lo = arr.GetLowerBound(0), hi = arr.GetUpperBound(0);
                    for (int r = lo; r <= hi && firstMatchRow < 0; r++)
                        if (IsTargetDate(arr[r, arr.GetLowerBound(1)], targetOa, date)) firstMatchRow = r - lo + 1;
                }
                else if (raw != null && IsTargetDate(raw, targetOa, date)) firstMatchRow = 1;

                string displayText = string.Empty;
                if (firstMatchRow > 0)
                    displayText = Convert.ToString(table.ListColumns[dateColIndex].DataBodyRange.Cells[firstMatchRow, 1].Text)?.Trim() ?? string.Empty;

                if (!string.IsNullOrEmpty(displayText))
                    table.Range.AutoFilter(dateColIndex, displayText, 2 /* xlOr */, "=");
                else
                    table.Range.AutoFilter(dateColIndex, "=");

                static bool IsTargetDate(object? v, long oa, DateOnly d) => v switch
                {
                    double dv => Math.Floor(dv) == oa,
                    string s => DateOnly.TryParse(s, out var p) ? p == d : DateTime.TryParse(s, out var dt) && DateOnly.FromDateTime(dt) == d,
                    _ => false
                };
            }
            catch (Exception exValues)
            {
                AppLogger.Warn($"[ScheduleManager] Or-filter with blanks failed on {tableName}, using range filter: {exValues.Message}");
                string oa = ((long)date.ToDateTime(TimeOnly.MinValue).ToOADate()).ToString(CultureInfo.InvariantCulture);
                table.Range.AutoFilter(dateColIndex, $">={oa}", 1 /* xlAnd */, $"<={oa}");
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Could not filter {tableName} to {date:yyyy-MM-dd}: {ex.Message}"); }
    }

    /// <summary>Session key for <see cref="PastRecordGuard"/> edit approvals.</summary>
    internal const string GuardSession = "ScheduleManager";

    // True once the user changed a date-bound sheet (board, entries, attendance) since the last load / save.
    // Refresh and populate writes run with events off, so they never set it.
    private static bool _hasUnsavedRecordEdits;
    private static bool _editPromptPending;
    internal static bool HasUnsavedRecordEdits => _hasUnsavedRecordEdits;

    // Edits that are not tied to a single date (preferences / lookups) or rolled-up attendance for the current day.
    private static bool _hasUnsavedGlobalEdits;
    private static bool _isSwitchingDate;
    internal static bool HasUnsavedChanges => _hasUnsavedRecordEdits || _hasUnsavedGlobalEdits;

    /// <summary>Date currently shown on the board; lets a date change be reverted when the user declines.</summary>
    private static DateOnly? _loadedDate;
    internal static DateOnly? LoadedDate => _loadedDate;

    // =========================================================================
    // 2. EXTRACTION & VALIDATION PIPELINE
    // =========================================================================
    internal static (ScheduleRecord? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings) ExtractScheduleRecordWithDiagnostics()
    {
        using var _ = LoadingOverlay.BeginScope("Schedule Manager — Validating Schedule", "Reading dispatch board and attendance tables...");
        var errors = new List<ValidationIssue>();
        var warnings = new List<ValidationIssue>();
        static ValidationIssue GeneralError(string message) =>
            new(ValidationSeverity.Error, string.Empty, string.Empty, 0, 0, string.Empty, message);
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return (null, new List<ValidationIssue> { GeneralError("No active workbook found.") }, warnings);
            object wbObj = wb!;

            dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
            dynamic? attendanceSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, MasterSheetAliases, "Daily Attendances");
            dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, EntriesAliases, "Attendance Entries");
            dynamic? prefSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, PreferenceAliases, "Preference");
            if (board == null || attendanceSheet == null || entriesSheet == null || prefSheet == null)
            {
                errors.Add(GeneralError("The workbook is missing one of: 'Project Schedule', 'Daily Attendances', 'Attendance Entries', 'Preference'."));
                return (null, errors, warnings);
            }

            DateOnly? date = ScheduleBoardMapper.ReadDate((object)board!);
            if (date == null)
            {
                var (dateRow, dateCol) = ParseA1Address(ScheduleBoardMapper.DateCell, defaultRow: 2, defaultCol: 2);
                string boardName = ScheduleBoardMapper.DefaultSheetName;
                try { boardName = Convert.ToString(board!.Name) ?? boardName; } catch { }
                errors.Add(new ValidationIssue(
                    ValidationSeverity.Error, boardName, string.Empty, dateRow, dateCol, "Date",
                    $"Date cell {ScheduleBoardMapper.DateCell} is empty or not a valid date."));
                return (null, errors, warnings);
            }

            var record = new ScheduleRecord
            {
                DailyScheduleDate = date.Value,
                DayStartTime = BoardContext.ReadTimeCell((object)attendanceSheet!, DayStartCell, BoardContext.DefaultDayStartTime),
                NextDayStartTime = BoardContext.NextDayStartTime,
                LateCutOffTime =BoardContext.ReadTimeCell((object)attendanceSheet!, LateCutOffCell, BoardContext.DefaultLateCutOff),
                OTStartTime = BoardContext.ReadTimeCell((object)attendanceSheet!, OtStartCell, BoardContext.DefaultOtStartTime)
            };

            // Entries first: default approvals (WhatsApp starts unapproved) must be on the sheet before it is read.
            NormalizeApprovals(entriesSheet);

            LoadingOverlay.Report("Reading preferences, teams & attendance entries...");
            SheetOperations.RunFrozen(() =>
            {
                record.Preferences = TableMapper.ExtractFromTable<WorkerPreference>((object)prefSheet!, "WorkerPreferencesTable");
                record.Teams = ReadTeamRecords((object)(ResolveTeamsSheet(wbObj) ?? prefSheet!));
                DerivePreferenceTeams(record.Preferences, record.Teams);
                record.Skills = TableMapper.ExtractFromTable<ScheduleSkillRecord>((object)prefSheet!, "SkillsTable");
                record.ProjectSkillRequirements = TableMapper.ExtractFromTable<ProjectSkillRequirement>((object)prefSheet!, "ProjectRequirementsTable");
                record.DailyDispatchRules = ReadDailyDispatchRules(wbObj);
                record.PublicHolidays = ReadPublicHolidays(wbObj, out bool hasHolidaysSheet);
                record.HasPublicHolidaysSheet = hasHolidaysSheet;
                ClearTableFilter(entriesSheet, EntriesTableName);
                try
                {
                    record.AttendanceEntries = ScheduleFilesCoordinator.StripProofPlaceholders(TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, EntriesTableName));
                    ScheduleFilesCoordinator.RestoreProofMetadata(record.AttendanceEntries);
                }
                finally
                {
                    ApplyDateFilter(entriesSheet, EntriesTableName, date.Value);
                }
                var existing = TableMapper.ExtractFromTable<DailyWorkerAttendance>((object)attendanceSheet!, MasterTableName);
                foreach (var e in existing) e.DailyScheduleDate = date.Value;
                record.WorkerAttendance = existing;
            });
            LoadingOverlay.Report("Reading daily schedule board...");
            dynamic? dutyBoard = ResolveDutyBoard(wbObj);
            var projectSlots = ScheduleBoardMapper.Read((object)board!, date.Value);
            var dutySlots = dutyBoard != null ? ScheduleBoardMapper.Read((object)dutyBoard, date.Value) : new List<DailyProjectSchedule>();
            record.Projects = ScheduleBoardMapper.MergeBoardSlots(projectSlots, dutySlots);
            foreach (var slot in record.Projects)
                if (slot.TeamLeaderStaffID is not > 0 && slot.Workers.Count > 0)
                    slot.TeamLeaderStaffID = Roster.FindAttendanceStaff(slot.Workers[0], date.Value)?.Id;
            record.DismissedProjects = ScheduleBoardMapper.GetDismissedProjects();

            // can_approve rules (EditNoApprove / ApproveOnly); before the delta list so reset entries are re-saved.
            EnforceApprovalPermission(record, date.Value, errors);

            // Delta upsert: only entries that differ from the known server copy. No baseline => null => full upsert.
            record.ModifiedAttendanceEntries = _hasPersistedBaseline
                ? record.AttendanceEntries.Where(e => !_persistedEntryFingerprints.Contains(EntryFingerprint(e))).ToList()
                : null;

            BoardContext.SetSkills(record.Skills);
            ServerSyncCommands.EnsureLicensesLoaded();
            PruneOrphanedTeamAndSkillReferences(prefSheet!, record);
            BoardContext.SetPreferences(record.Preferences, record.Teams);
            BoardContext.SetProjectSkillRequirements(record.ProjectSkillRequirements);
            SheetOperations.RunFrozen(() => ServerSyncCommands.SyncSkillList());

            // Dropdown lists strictly match workers employed on the selected date.
            SheetOperations.RunFrozen(() => ServerSyncCommands.SyncStaffLookupLists(date.Value, synchronous: true));

            // ---- table rule validation (required cells, dropdown sources, formats) ----
            var warningDateFilters = new Dictionary<string, Func<DateOnly, TimeOnly?, bool>>(StringComparer.OrdinalIgnoreCase)
            {
                [EntriesTableName] = (entryDate, entryTime) => entryTime.HasValue
                    ? DeviceSyncManager.IsInWorkingDay(entryDate, entryTime.Value, date.Value, record.DayStartTime, record.NextDayStartTime)
                    : entryDate == date.Value
            };
            // These six tables were just healed + deduplicated by TableMapper.ExtractFromTable above: validate only.
            var alreadyHealed = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                EntriesTableName, MasterTableName, "WorkerPreferencesTable", "TeamTable", "SkillsTable", "ProjectRequirementsTable"
            };
            var (ruleErrors, ruleWarnings) = RulesExtractor.ValidateAllWorkbookTables(wbObj, warningDateFilters, alreadyHealed);
            errors.AddRange(ruleErrors);
            warnings.AddRange(ruleWarnings);

            LoadingOverlay.Report("Validating schedule & worker availability...");
            string boardSheetName = ScheduleBoardMapper.DefaultSheetName;
            try { boardSheetName = Convert.ToString(board!.Name) ?? boardSheetName; } catch { }
            string dutyBoardSheetName = "Duty Schedule";
            if (dutyBoard != null) { try { dutyBoardSheetName = Convert.ToString(dutyBoard!.Name) ?? dutyBoardSheetName; } catch { } }

            // MergeBoardSlots re-indexes slots per shift (project board first, then duty board): map each merged slot back to its sheet + original column.
            var ownerMap = new Dictionary<(Shifts Shift, int Index), (object? Ws, string Name, int Index)>();
            foreach (var shift in projectSlots.Concat(dutySlots).Select(s => s.Shift).Distinct())
            {
                int idx = 0;
                foreach (var s in projectSlots.Where(x => x.Shift == shift).OrderBy(x => x.SlotIndex))
                    ownerMap[(shift, idx++)] = ((object)board!, boardSheetName, s.SlotIndex);
                foreach (var s in dutySlots.Where(x => x.Shift == shift).OrderBy(x => x.SlotIndex))
                    ownerMap[(shift, idx++)] = (dutyBoard != null ? (object)dutyBoard : null, dutyBoardSheetName, s.SlotIndex);
            }

            if (dutyBoard != null)
            {
                static string SlotLabel(DailyProjectSchedule s) => $"{(s.Shift == Shifts.Night ? "Night" : "Day")} Work slot {s.SlotIndex + 1}";
                foreach (var s in projectSlots.Where(s => !string.IsNullOrWhiteSpace(s.ProjectID) && ScheduleBoardMapper.IsDutySlot(s)))
                {
                    var (hr, hc) = ScheduleBoardMapper.GetSlotHeaderCell(s.Shift, s.SlotIndex);
                    errors.Add(new ValidationIssue(ValidationSeverity.Error, boardSheetName, string.Empty, hr, hc, "Project Code",
                        $"{SlotLabel(s)}: '{s.ProjectID}' is a Duty or Internal project and must be scheduled on 'Duty Schedule'."));
                }
                foreach (var s in dutySlots.Where(s => !string.IsNullOrWhiteSpace(s.ProjectID) && !ScheduleBoardMapper.IsDutySlot(s)))
                {
                    var (hr, hc) = ScheduleBoardMapper.GetSlotHeaderCell(s.Shift, s.SlotIndex);
                    errors.Add(new ValidationIssue(ValidationSeverity.Error, dutyBoardSheetName, string.Empty, hr, hc, "Project Code",
                        $"{SlotLabel(s)}: '{s.ProjectID}' is a General project and must be scheduled on 'Project Schedule'."));
                }
            }
            ValidateSchedule(record, errors, warnings, wbObj, boardSheetName,
                (shift, index) => ownerMap.TryGetValue((shift, index), out var o) ? o : ((object?)board, boardSheetName, index));

            // ---- roll punches + board up into the daily attendance rows that get persisted ----
            LoadingOverlay.Report("Rolling up daily worker attendance...");
            var punchesForDate = record.AttendanceEntries
                .Where(e => DeviceSyncManager.IsInWorkingDay(e.Date, e.Time, date.Value, record.DayStartTime, record.NextDayStartTime)).ToList();
            ApplyCachedPayrollCalendar(record);
            record.WorkerAttendance = AttendanceRollupService.Run(date.Value, punchesForDate, record.Projects, record.WorkerAttendance, record.DayStartTime, record.LateCutOffTime, record.OTStartTime, record.NextDayStartTime,
                LeavesFor(date.Value), null, WorkConfirmationsFor(date.Value));

            return (record, errors, warnings);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleManager] Failed extracting schedule record", ex);
            return (null, new List<ValidationIssue> { GeneralError($"Failed extracting schedule: {ex.Message}") }, warnings);
        }
    }

    /// <summary>Parses an A1-style address (e.g. "A2") into 1-based row / column; falls back to the defaults.</summary>
    private static (int Row, int Col) ParseA1Address(string? address, int defaultRow, int defaultCol)
    {
        if (string.IsNullOrWhiteSpace(address)) return (defaultRow, defaultCol);
        string a = address.Replace("$", string.Empty).Trim().ToUpperInvariant();
        int i = 0, col = 0;
        while (i < a.Length && a[i] >= 'A' && a[i] <= 'Z')
        {
            col = col * 26 + (a[i] - 'A' + 1);
            i++;
        }
        return col > 0 && i < a.Length && int.TryParse(a.Substring(i), NumberStyles.Integer, CultureInfo.InvariantCulture, out int row) && row > 0
            ? (row, col)
            : (defaultRow, defaultCol);
    }

    /// <summary>Lazily reads table bodies (only when a finding needs an exact cell) and locates rows by cell value. Never throws.</summary>
    private sealed class TableLocator
    {
        private sealed record Snapshot(string Sheet, int StartRow, int StartCol, string[] Headers, object[,] Grid, int Rows);

        private readonly object _wb;
        private readonly Dictionary<string, Snapshot?> _cache = new(StringComparer.OrdinalIgnoreCase);

        public TableLocator(object wb) => _wb = wb;

        public string SheetName(string[] aliases, string defaultName)
        {
            try
            {
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely(_wb, aliases, defaultName);
                if (ws != null) return Convert.ToString(ws.Name) ?? defaultName;
            }
            catch { }
            return defaultName;
        }

        private Snapshot? Load(string[] aliases, string defaultName, string table)
        {
            if (_cache.TryGetValue(table, out var cached)) return cached;
            Snapshot? snap = null;
            try
            {
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely(_wb, aliases, defaultName);
                if (ws != null)
                {
                    dynamic lo = ws.ListObjects[table];
                    dynamic? body = lo.DataBodyRange;
                    if (body != null)
                    {
                        int rows = (int)body.Rows.Count, cols = (int)body.Columns.Count;
                        object[,] headerGrid = TableMapper.GetRange2DValues(lo.HeaderRowRange, 1, cols);
                        object[,] grid = TableMapper.GetRange2DValues(body, rows, cols);
                        var headers = new string[cols];
                        for (int c = 0; c < cols; c++)
                            headers[c] = headerGrid[headerGrid.GetLowerBound(0), headerGrid.GetLowerBound(1) + c]?.ToString()?.Trim() ?? string.Empty;
                        snap = new Snapshot(Convert.ToString(ws.Name) ?? defaultName, (int)body.Row, (int)body.Column, headers, grid, Math.Min(rows, grid.GetLength(0)));
                    }
                }
            }
            catch { }
            _cache[table] = snap;
            return snap;
        }

        private static string CellText(string header, object? v) => v switch
        {
            null => string.Empty,
            DateTime dt => dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            double d when header.Contains("date", StringComparison.OrdinalIgnoreCase) => DateTime.FromOADate(d).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            _ => v.ToString()?.Trim() ?? string.Empty
        };

        /// <summary>Cell (column <paramref name="targetHeader"/>) of the <paramref name="occurrence"/>-th data row whose <paramref name="matchHeader"/> value satisfies <paramref name="match"/>; row 0 when not found.</summary>
        public (string Sheet, int Row, int Col) Find(string[] aliases, string defaultName, string table, string matchHeader, Func<string, bool> match, string targetHeader, int occurrence = 0)
        {
            var snap = Load(aliases, defaultName, table);
            if (snap == null) return (defaultName, 0, 0);
            try
            {
                int mc = Array.FindIndex(snap.Headers, h => h.Equals(matchHeader, StringComparison.OrdinalIgnoreCase));
                int tc = Array.FindIndex(snap.Headers, h => h.Equals(targetHeader, StringComparison.OrdinalIgnoreCase));
                if (mc < 0) return (snap.Sheet, 0, 0);
                int targetCol = snap.StartCol + (tc >= 0 ? tc : mc);
                int r0 = snap.Grid.GetLowerBound(0), c0 = snap.Grid.GetLowerBound(1);
                int seen = 0;
                for (int r = 0; r < snap.Rows; r++)
                {
                    if (!match(CellText(snap.Headers[mc], snap.Grid[r0 + r, c0 + mc]))) continue;
                    if (seen++ < occurrence) continue;
                    return (snap.Sheet, snap.StartRow + r, targetCol);
                }
            }
            catch { }
            return (snap.Sheet, 0, 0);
        }
    }

    private static void ValidateSchedule(
        ScheduleRecord record,
        List<ValidationIssue> errors,
        List<ValidationIssue> warnings,
        object wbObj,
        string boardSheetName,
        Func<Shifts, int, (object? Ws, string Name, int Index)> ownerOf)
    {
        DateOnly scheduleDate = record.DailyScheduleDate;
        var dayEntries = record.AttendanceEntries
            .Where(e => DeviceSyncManager.IsInWorkingDay(e.Date, e.Time, scheduleDate, record.DayStartTime, record.NextDayStartTime)).ToList();
        var tables = new TableLocator(wbObj);

        void Add(bool isError, string sheet, string table, int row, int col, string header, string message) =>
            (isError ? errors : warnings).Add(new ValidationIssue(isError ? ValidationSeverity.Error : ValidationSeverity.Warning, sheet, table, row, col, header, message));
        void AddAt(bool isError, (string Sheet, int Row, int Col) loc, string table, string header, string message) =>
            Add(isError, loc.Sheet, table, loc.Row, loc.Col, header, message);
        static string SlotLabel(DailyProjectSchedule s) => $"{(s.Shift == Shifts.Night ? "Night" : "Day")} Work slot {s.SlotIndex + 1}";
        static string Norm(string s) => s.Replace('_', ' ').Trim();

        // Duplicate workers within a shift band block the save.
        foreach (var c in ScheduleBoardMapper.FindDuplicateWorkerConflicts(record.Projects, record.DailyScheduleDate, record.AttendanceEntries))
        {
            string label = c.Shift == Shifts.Night ? "Night Work" : "Day Work";
            string where = string.Join(", ", c.Slots.Select(s => $"slot {s + 1}"));
            string msg = $"{label}: Worker '{c.Worker}' is assigned more than once ({where}).";
            string sheet = boardSheetName;
            int row = 0, col = 0;
            var occ = c.Occurrences.FirstOrDefault();
            if (occ != default)
            {
                var slot = record.Projects.FirstOrDefault(s => s.Shift == c.Shift && s.SlotIndex == occ.SlotIndex);
                var owner = ownerOf(c.Shift, occ.SlotIndex);
                sheet = owner.Name;
                string cellWorker = slot != null && occ.Index >= 0 && occ.Index < slot.Workers.Count ? slot.Workers[occ.Index] : c.Worker;
                if (owner.Ws != null) ScheduleBoardMapper.TryFindBoardCell(owner.Ws, c.Shift, owner.Index, 'W', cellWorker, out row, out col);
            }
            Add(true, sheet, string.Empty, row, col, "Staff Name", msg);
        }
        errors.AddRange(ScheduleBoardMapper.FindDuplicateProjects(record.Projects)
            .Select(m => ValidationIssue.FromLegacyMessage(ValidationSeverity.Error, m, boardSheetName)));

        // Public Holidays sheet: valid date, description, no duplicate dates.
        if (record.HasPublicHolidaysSheet)
        {
            string[] al = PublicHolidaysAliases;
            foreach (var h in record.PublicHolidays)
            {
                if (h.HolidayDate.Year <= 2000)
                    AddAt(true, tables.Find(al, "Public Holidays", PublicHolidaysTableName, "Description", v => v.Equals(h.Description?.Trim() ?? string.Empty, StringComparison.OrdinalIgnoreCase), "Holiday Date"),
                        PublicHolidaysTableName, "Holiday Date", $"Invalid or missing Holiday Date (description '{h.Description}').");
                else if (string.IsNullOrWhiteSpace(h.Description))
                    AddAt(true, tables.Find(al, "Public Holidays", PublicHolidaysTableName, "Holiday Date", v => v == h.HolidayDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), "Description"),
                        PublicHolidaysTableName, "Description", $"{h.HolidayDate:dd/MM/yyyy} has no Description.");
            }
            foreach (var g in record.PublicHolidays.Where(h => h.HolidayDate.Year > 2000).GroupBy(h => h.HolidayDate).Where(g => g.Count() > 1))
                AddAt(true, tables.Find(al, "Public Holidays", PublicHolidaysTableName, "Holiday Date", v => v == g.Key.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), "Holiday Date", occurrence: 1),
                    PublicHolidaysTableName, "Holiday Date", $"Duplicate Holiday Date {g.Key:dd/MM/yyyy}.");
        }

        foreach (var slot in record.Projects)
        {
            string label = SlotLabel(slot);
            var owner = ownerOf(slot.Shift, slot.SlotIndex);
            var (hRow, hCol) = ScheduleBoardMapper.GetSlotHeaderCell(slot.Shift, owner.Index);
            var (pRow, pCol) = ScheduleBoardMapper.GetSlotHeaderCell(slot.Shift, owner.Index, premixCol: true);

            if (slot.Workers.Count > 0 && slot.ProjectID.Length == 0)
                Add(false, owner.Name, string.Empty, hRow, hCol, "Project Code", $"{label}: workers are assigned but no project code is set.");
            if (slot.ProjectID.Length > 0 && !DailyDispatchTokens.IsPlaceholder(slot.ProjectID) && Roster.FindProject(slot.ProjectID) == null)
                Add(false, owner.Name, string.Empty, hRow, hCol, "Project Code", $"{label}: project '{slot.ProjectID}' was not found in project master.");

            if (slot.PremixHoles > 0 && !Roster.SupportsPremixHoles(slot.ProjectID))
                Add(true, owner.Name, string.Empty, pRow, pCol, "Premix Holes", $"{label}: Premix Holes is only allowed for Road Reinstatement projects.");

            void WorkerIssue(string worker, string message)
            {
                int r = 0, c = 0;
                if (owner.Ws != null) ScheduleBoardMapper.TryFindBoardCell(owner.Ws, slot.Shift, owner.Index, 'W', worker, out r, out c);
                Add(true, owner.Name, string.Empty, r, c, "Staff Name", message);
            }

            // Resolution is against ALL attendance staff (a worker who resigned after this date, or who is already on a
            // historical row, resolves cleanly). Office / Admin staff resolve but cannot be scheduled; only field
            // workers employed on this date pass.
            foreach (var worker in slot.Workers.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                string? invalidMsg = ScheduleBoardMapper.DescribeInvalidWorker(worker, scheduleDate);
                if (invalidMsg != null) WorkerIssue(worker, $"{label}: {invalidMsg}");
            }
            foreach (var plate in slot.Vehicles.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                var vehicle = Roster.FindVehicle(plate);
                string? vehicleMsg = null;
                if (vehicle == null)
                    vehicleMsg = $"{label}: vehicle '{plate}' was not found in vehicle master.";
                else
                {
                    var eval = Roster.EvaluateVehicleOn(vehicle, scheduleDate);
                    if (!eval.IsValid)
                        vehicleMsg = $"{label}: vehicle '{plate}' is invalid on {scheduleDate:dd/MM/yyyy} ({eval.ShortNote}).";
                }
                if (vehicleMsg == null) continue;
                int r = 0, c = 0;
                if (owner.Ws != null) ScheduleBoardMapper.TryFindBoardCell(owner.Ws, slot.Shift, owner.Index, 'V', plate, out r, out c);
                Add(false, owner.Name, string.Empty, r, c, "Vehicle Plate", vehicleMsg);
            }
        }

        const string PrefTable = "WorkerPreferencesTable";
        const string PrefSheetDefault = "Preference";
        ServerSyncCommands.EnsureLicensesLoaded();
        foreach (var p in record.Preferences)
        {
            Func<string, bool> isPref = v => v == p.StaffID.ToString(CultureInfo.InvariantCulture);
            var illegal = p.OtherSkills.Where(s => BoardContext.IsLicensedSkill(s))
                .Select(s => s.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (illegal.Count > 0)
                AddAt(true, tables.Find(PreferenceAliases, PrefSheetDefault, PrefTable, "Staff ID", isPref, "Other Skills"),
                    PrefTable, "Other Skills", $"Staff ID '{p.StaffID}' has licensed skill(s) in 'Other Skills' ({string.Join(", ", illegal)}) — licensed skills are populated automatically in 'Licensed Skills' from Staff Manager.");

            if (!string.IsNullOrWhiteSpace(p.PrimarySkill))
            {
                string primary = p.PrimarySkill.Trim();
                if (BoardContext.IsLicensedSkill(primary))
                {
                    bool held = p.LicensedSkills
                        .Where(s => !s.StartsWith("License ", StringComparison.OrdinalIgnoreCase))
                        .Any(s => BoardContext.SameSkill(s, primary));
                    var inactive = held ? null : BoardContext.DescribeInactivePrimarySkillLicense(p, scheduleDate);
                    if (!held && inactive != null)
                    {
                        if (Roster.IsActiveOn(p.StaffID, scheduleDate))
                            AddAt(false, tables.Find(PreferenceAliases, PrefSheetDefault, PrefTable, "Staff ID", isPref, "Primary Skill"),
                                PrefTable, "Primary Skill", $"Staff ID '{p.StaffID}' has Primary Skill '{primary}', but their {inactive.Value.Detail} — they will not count as a qualified {primary} on {scheduleDate:dd/MM/yyyy}.");
                    }
                    else if (!held)
                        AddAt(true, tables.Find(PreferenceAliases, PrefSheetDefault, PrefTable, "Staff ID", isPref, "Primary Skill"),
                            PrefTable, "Primary Skill", $"Staff ID '{p.StaffID}' has Primary Skill '{primary}', which is not in their 'Licensed Skills'.");
                }
            }
        }

        const string EntriesSheetDefault = "Attendance Entries";
        (string Sheet, int Row, int Col) EntryLoc(string matchHeader, Func<string, bool> match, string target, int occurrence = 0) =>
            tables.Find(EntriesAliases, EntriesSheetDefault, EntriesTableName, matchHeader, match, target, occurrence);
        static Func<string, bool> IsStaff(long id) => v => v == id.ToString(CultureInfo.InvariantCulture);

        if (record.AttendanceEntries.Any(e => e.StaffID <= 0))
            AddAt(true, EntryLoc("Staff ID", v => v.Length == 0 || v == "0", "Staff ID"), EntriesTableName, "Staff ID", "Field 'Staff ID' is required and cannot be empty.");
        foreach (var id in dayEntries.Where(e => e.StaffID > 0).Select(e => e.StaffID).Distinct())
        {
            var staff = Roster.FindAttendanceStaff(id);
            if (staff == null)
                AddAt(false, EntryLoc("Staff ID", IsStaff(id), "Staff ID"), EntriesTableName, "Staff ID", $"Staff ID '{id}' is not a known staff member; those punches are excluded from the attendance rollup.");
            else if (!Roster.IsActiveOn(staff, scheduleDate))
                AddAt(false, EntryLoc("Staff ID", IsStaff(id), "Staff ID"), EntriesTableName, "Staff ID", $"Staff ID '{id}' ({staff.ShortName}) was not employed on {scheduleDate:yyyy-MM-dd} ({Roster.DescribeInactive(staff, scheduleDate)}); those punches are excluded from the attendance rollup.");
        }

        foreach (var g in record.Preferences.Where(p => p.StaffID > 0).GroupBy(p => p.StaffID).Where(g => g.Count() > 1))
            AddAt(true, tables.Find(PreferenceAliases, PrefSheetDefault, PrefTable, "Staff ID", IsStaff(g.Key), "Staff ID", occurrence: 1), PrefTable, "Staff ID", $"Duplicate Staff ID '{g.Key}' in 'WorkerPreferencesTable'.");
        foreach (var g in record.Teams.Where(t => !string.IsNullOrWhiteSpace(t.TeamName)).GroupBy(t => t.TeamName.Trim(), StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1))
            AddAt(true, tables.Find(TeamsAliases.Concat(PreferenceAliases).ToArray(), "Teams", "TeamTable", "Team Name", v => v.Equals(g.Key, StringComparison.OrdinalIgnoreCase), "Team Name", occurrence: 1), "TeamTable", "Team Name", $"Duplicate team '{g.Key}' in 'TeamTable'.");
        foreach (var g in record.Skills.Where(s => !string.IsNullOrWhiteSpace(s.SkillName)).GroupBy(s => s.SkillName.Trim(), StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1))
            AddAt(true, tables.Find(PreferenceAliases, PrefSheetDefault, "SkillsTable", "Skill Name", v => v.Equals(g.Key, StringComparison.OrdinalIgnoreCase), "Skill Name", occurrence: 1), "SkillsTable", "Skill Name", $"Duplicate skill '{g.Key}' in 'SkillsTable'.");
        foreach (var g in record.ProjectSkillRequirements.Where(r => r.ProjectType != ProjectType.None).GroupBy(r => r.ProjectType).Where(g => g.Count() > 1))
            AddAt(true, tables.Find(PreferenceAliases, PrefSheetDefault, "ProjectRequirementsTable", "Project Type", v => Norm(v).Equals(Norm(g.Key.ToString()), StringComparison.OrdinalIgnoreCase), "Project Type", occurrence: 1), "ProjectRequirementsTable", "Project Type", $"Duplicate project type '{g.Key}' in 'ProjectRequirementsTable'.");

        foreach (var g in record.AttendanceEntries.GroupBy(e => (e.Date, e.Time, e.StaffID, e.EntryType, e.Source)).Where(g => g.Count() > 1))
            AddAt(true, EntryLoc("Staff ID", IsStaff(g.Key.StaffID), "Staff ID", occurrence: 1), EntriesTableName, "Staff ID", $"Staff {g.Key.StaffID} has {g.Count()} identical {g.Key.Source} {g.Key.EntryType} punches at {g.Key.Date:dd/MM/yyyy} {g.Key.Time:HH:mm}.");

        foreach (var day in dayEntries.Where(e => e.IsApproved).GroupBy(e => e.StaffID))
        {
            var ordered = day.OrderBy(e => e.Date).ThenBy(e => e.Time).ToList();
            var effective = AttendanceRollupService.EffectiveTimeline(ordered);
            if (effective.Count > 0 && effective[0].EntryType == AttendanceEntryType.CheckOut)
                AddAt(false, EntryLoc("Staff ID", IsStaff(day.Key), "Staff ID"), EntriesTableName, "Staff ID", $"Staff {day.Key} on {scheduleDate:dd/MM/yyyy} starts with a CheckOut and has no earlier CheckIn.");

            foreach (var entryType in new[] { AttendanceEntryType.CheckIn, AttendanceEntryType.CheckOut })
            {
                var ofType = ordered.Where(e => e.EntryType == entryType).ToList();
                if (ofType.Any(AttendanceRollupService.IsManualOverride)) continue;
                if (ofType.Any(e => e.Source == AttendanceSource.Manual && string.IsNullOrWhiteSpace(e.OverrideReason))
                    && ofType.Any(e => e.Source != AttendanceSource.Manual))
                    AddAt(false, EntryLoc("Staff ID", IsStaff(day.Key), "Override Reason"), EntriesTableName, "Override Reason", $"Staff {day.Key} on {scheduleDate:dd/MM/yyyy} has a Manual {entryType} with no 'Override Reason' alongside a non-manual {entryType}; add an Override Reason if it is meant to override the other punch.");
            }
        }

        int pending = dayEntries.Count(e => e.ReviewStatus == ReviewStatus.Pending_Review);
        if (pending > 0)
            AddAt(false, EntryLoc("Review Status", v => Norm(v).StartsWith("Pending", StringComparison.OrdinalIgnoreCase), "Review Status"), EntriesTableName, "Review Status",
                $"{pending} entr{(pending == 1 ? "y is" : "ies are")} pending review and excluded from the attendance rollup until 'Review Status' is Approved.");
        int rejected = dayEntries.Count(e => e.ReviewStatus == ReviewStatus.Rejected);
        if (rejected > 0)
            AddAt(false, EntryLoc("Review Status", v => Norm(v).StartsWith("Rejected", StringComparison.OrdinalIgnoreCase), "Review Status"), EntriesTableName, "Review Status",
                $"{rejected} rejected entr{(rejected == 1 ? "y is" : "ies are")} excluded from the attendance rollup.");

        // Project Start / End auto-filled from fallbacks, inverted windows, and Clock-Outs that fell back to the project End.
        foreach (var w in AttendanceRollupService.CollectTimeWarnings(scheduleDate, record.Projects, record.AttendanceEntries,
                     record.DayStartTime, record.NextDayStartTime, record.OTStartTime))
        {
            string sheet = boardSheetName;
            int row = 0, col = 0;
            var m = TimeWarningTarget.Match(w);
            if (m.Success)
            {
                Shifts? shift = m.Groups["band"].Success ? (m.Groups["band"].Value.StartsWith("Night", StringComparison.OrdinalIgnoreCase) ? Shifts.Night : Shifts.Morning) : null;
                string pid = m.Groups["pid"].Value;
                var slot = record.Projects.FirstOrDefault(s => (shift == null || s.Shift == shift) && s.ProjectID.Equals(pid, StringComparison.OrdinalIgnoreCase));
                if (slot != null)
                {
                    var owner = ownerOf(slot.Shift, slot.SlotIndex);
                    sheet = owner.Name;
                    (row, col) = ScheduleBoardMapper.GetSlotHeaderCell(slot.Shift, owner.Index);
                }
            }
            Add(false, sheet, string.Empty, row, col, row > 0 ? "Project Code" : string.Empty, w);
        }

        // 100% active field-worker accountability: every worker is planned, on approved leave, or has a Project/Duty check-in.
        var activeWorkers = Roster.ActiveOn(scheduleDate);
        var prefsById = PreferencesById(record.Preferences);
        var leaveStaffIds = (LeavesFor(scheduleDate)?.Keys ?? Enumerable.Empty<long>()).ToHashSet();
        var plannedStaffIds = record.Projects
            .SelectMany(p => p.Workers)
            .Select(w => Roster.FindStaff(w, scheduleDate)?.Id ?? 0)
            .Where(id => id > 0)
            .ToHashSet();
        var approvedCheckIns = dayEntries.Where(e => e.IsApproved && e.EntryType == AttendanceEntryType.CheckIn && e.StaffID > 0).ToList();
        var clockedInStaffIds = approvedCheckIns.Select(e => e.StaffID).ToHashSet();
        var checkedInWithProjectStaffIds = approvedCheckIns
            .Where(e => !string.IsNullOrWhiteSpace(e.ProjectID)).Select(e => e.StaffID).ToHashSet();

        foreach (var staff in activeWorkers)
        {
            if (clockedInStaffIds.Contains(staff.Id) && !checkedInWithProjectStaffIds.Contains(staff.Id))
                Add(false, tables.SheetName(MasterSheetAliases, "Daily Attendances"), string.Empty, 0, 0, string.Empty,
                    $"{staff.ShortName} (#{staff.Id}) clocked in on {scheduleDate:dd/MM/yyyy} with no Project/Duty check-in.");
            if (!plannedStaffIds.Contains(staff.Id) && !leaveStaffIds.Contains(staff.Id))
            {
                string targetStore = StoreStaging.ResolveStagingStore(staff.Id, scheduleDate, dayEntries, prefsById);
                Add(false, boardSheetName, string.Empty, 0, 0, string.Empty,
                    $"{staff.ShortName} (#{staff.Id}) is active on {scheduleDate:dd/MM/yyyy} with no Project/Duty assignment and no approved leave — will default to {StoreStaging.FormatStoreLabel(targetStore)} on Proceed with Save.");
            }
        }
    }

    /// <summary>Extracts the shift band and project id from a <c>CollectTimeWarnings</c> line ("[Day Work] PROJ: ..." or "... checked into PROJ at ...").</summary>
    private static readonly System.Text.RegularExpressions.Regex TimeWarningTarget = new(
        @"\[(?<band>Day|Night) Work\]\s+(?<pid>[^\s:]+):|checked into\s+(?<pid>\S+)\s+at\b",
        System.Text.RegularExpressions.RegexOptions.Compiled);

    // =========================================================================
    // 2a. STORE STAGING (STOR PJ / STOR KLANG)
    // =========================================================================
    private static Dictionary<long, WorkerPreference> PreferencesById(IEnumerable<WorkerPreference>? prefs) =>
        (prefs ?? Enumerable.Empty<WorkerPreference>()).Where(p => p.StaffID > 0)
            .GroupBy(p => p.StaffID).ToDictionary(g => g.Key, g => g.First());

    /// <summary>
    /// Places every active field worker of <paramref name="date"/> who is not on approved leave and not assigned in any slot
    /// of <paramref name="slots"/> (or <paramref name="alsoAssigned"/>) into the Day Work STOR PJ / STOR KLANG slot resolved by
    /// <see cref="StoreStaging.ResolveStagingStore"/>, creating that slot when missing. Returns the number of workers staged.
    /// </summary>
    internal static int StageUnassignedWorkersIntoSlots(DateOnly date, List<DailyProjectSchedule> slots, IReadOnlyList<AttendanceEntry> entries,
        IReadOnlyList<WorkerPreference> prefs, IEnumerable<DailyProjectSchedule>? alsoAssigned = null)
    {
        var leaveStaffIds = (LeavesFor(date)?.Keys ?? Enumerable.Empty<long>()).ToHashSet();
        var assignedIds = slots.Concat(alsoAssigned ?? Enumerable.Empty<DailyProjectSchedule>())
            .SelectMany(s => s.Workers)
            .Select(w => Roster.FindStaff(w, date)?.Id ?? 0)
            .Where(id => id > 0)
            .ToHashSet();

        var prefsById = PreferencesById(prefs);
        var dayEntries = (entries ?? Array.Empty<AttendanceEntry>())
            .Where(e => DeviceSyncManager.IsInWorkingDay(e.Date, e.Time, date, BoardContext.DayStartTime, BoardContext.NextDayStartTime))
            .ToList();

        int staged = 0;
        foreach (var staff in Roster.ActiveOn(date).OrderBy(s => s.ShortName, StringComparer.OrdinalIgnoreCase))
        {
            if (assignedIds.Contains(staff.Id) || leaveStaffIds.Contains(staff.Id)) continue;
            if (string.IsNullOrWhiteSpace(staff.ShortName)) continue;

            string targetStore = StoreStaging.ResolveStagingStore(staff.Id, date, dayEntries, prefsById);
            var slot = slots.FirstOrDefault(s => s.Shift == Shifts.Morning &&
                s.ProjectID.Trim().Equals(targetStore, StringComparison.OrdinalIgnoreCase));
            if (slot == null)
            {
                int nextIndex = slots.Where(s => s.Shift == Shifts.Morning).Select(s => s.SlotIndex + 1).DefaultIfEmpty(0).Max();
                slot = new DailyProjectSchedule { DailyScheduleDate = date, Shift = Shifts.Morning, SlotIndex = nextIndex, ProjectID = targetStore };
                slots.Add(slot);
            }
            if (slot.Workers.Contains(staff.ShortName, StringComparer.OrdinalIgnoreCase)) continue;
            slot.Workers.Add(staff.ShortName);
            assignedIds.Add(staff.Id);
            staged++;
        }
        return staged;
    }

    /// <summary>
    /// "Proceed with Save": stages every unaccounted active worker into STOR PJ / STOR KLANG, renumbers SlotIndex per shift
    /// (project slots first, then Duty slots) and re-runs the attendance rollup exactly as the extraction did.
    /// </summary>
    internal static void AutoStageUnaccountedWorkers(ScheduleRecord record)
    {
        try
        {
            DateOnly date = record.DailyScheduleDate;
            int staged = StageUnassignedWorkersIntoSlots(date, record.Projects, record.AttendanceEntries, record.Preferences);
            if (staged == 0) return;

            record.Projects = ScheduleBoardMapper.MergeBoardSlots(
                record.Projects.Where(s => !ScheduleBoardMapper.IsDutySlot(s)).ToList(),
                record.Projects.Where(ScheduleBoardMapper.IsDutySlot).ToList());

            var punchesForDate = record.AttendanceEntries
                .Where(e => DeviceSyncManager.IsInWorkingDay(e.Date, e.Time, date, record.DayStartTime, record.NextDayStartTime)).ToList();
            record.WorkerAttendance = AttendanceRollupService.Run(date, punchesForDate, record.Projects, record.WorkerAttendance, record.DayStartTime, record.LateCutOffTime, record.OTStartTime, record.NextDayStartTime,
                LeavesFor(date), null, WorkConfirmationsFor(date));
            AppLogger.Info($"[ScheduleManager] Proceed with Save: staged {staged} unaccounted worker(s) into Store staging slots.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] auto-staging unaccounted workers failed: {ex.Message}");
        }
    }

    /// <summary>Ribbon "Auto-Assign to Store": stages every unassigned active, non-leave worker on the current boards. Macro thread.</summary>
    internal static void StageUnassignedWorkersOnBoard()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            object wbObj = wb!;

            dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
            dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, EntriesAliases, "Attendance Entries");
            if (board == null) return;
            dynamic? dutyBoard = ResolveDutyBoard(wbObj);
            DateOnly? date = ScheduleBoardMapper.ReadDate((object)board!);
            if (date == null) { SheetOperations.ShowStatusConfirmation("Enter a valid date first."); return; }

            int staged = 0;
            SheetOperations.RunFrozen(() =>
            {
                var projectSlots = ScheduleBoardMapper.Read((object)board!, date.Value);
                var dutySlots = dutyBoard != null ? ScheduleBoardMapper.Read((object)dutyBoard!, date.Value) : new List<DailyProjectSchedule>();
                var entries = entriesSheet != null
                    ? ScheduleFilesCoordinator.StripProofPlaceholders(TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, EntriesTableName))
                    : new List<AttendanceEntry>();
                var prefs = BoardContext.Preferences.ToList();

                if (dutyBoard != null)
                {
                    staged = StageUnassignedWorkersIntoSlots(date.Value, dutySlots, entries, prefs, alsoAssigned: projectSlots);
                    if (staged > 0) ScheduleBoardMapper.Render((object)dutyBoard!, date.Value, dutySlots, entries, otherBoardSlots: projectSlots);
                }
                else
                {
                    staged = StageUnassignedWorkersIntoSlots(date.Value, projectSlots, entries, prefs);
                    if (staged > 0) ScheduleBoardMapper.Render((object)board!, date.Value, projectSlots, entries);
                }
            });

            if (staged == 0)
            {
                SheetOperations.ShowStatusConfirmation("Every active worker is already assigned or on approved leave.");
                return;
            }
            RefreshDerived(reloadContext: false, rollup: true);
            RegisterRecordEdit();
            SheetOperations.ShowStatusConfirmation($"Staged {staged} unassigned worker(s) into STOR PJ / STOR KLANG.");
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleManager] Staging unassigned workers failed", ex);
        }
    }

    // =========================================================================
    // 2b. PRIMARY SKILL DROPDOWN (per-row: Licensed Skills + Other Skills)
    // =========================================================================
    internal static void RegisterPreferenceDropdowns()
    {
        CustomDropdowns.Register(IsPrimarySkillCell, BuildPrimarySkillDropdown);
        CustomDropdowns.Register(IsHomeStoreCell, BuildHomeStoreDropdown);
        CustomDropdowns.Register(IsTeamColourCell, BuildTeamColourDropdown);
    }

    private static bool IsHomeStoreCell(dynamic cell) => IsWorkerPreferenceColumn(cell, "Home Store");

    private static CustomDropdownResult? BuildHomeStoreDropdown(dynamic cell)
    {
        var options = StoreStaging.HomeStoreOptions
            .Select((s, i) => new DropdownOption { Display = s, Raw = s, Section = i, IsValid = true })
            .ToList();
        return new CustomDropdownResult(options, (c, opt) => c.Value2 = opt.Raw);
    }

    private static bool IsPrimarySkillCell(dynamic cell) => IsWorkerPreferenceColumn(cell, "Primary Skill");

    private static bool IsWorkerPreferenceColumn(dynamic cell, string columnName)
    {
        try
        {
            string sheetName = cell.Worksheet.Name?.ToString() ?? string.Empty;
            if (!PreferenceAliases.Any(a => a.Equals(sheetName, StringComparison.OrdinalIgnoreCase))) return false;

            dynamic? table = cell.ListObject;
            if (table == null) return false;
            if (!string.Equals((string?)table.Name, "WorkerPreferencesTable", StringComparison.OrdinalIgnoreCase)) return false;
            dynamic? body = table.DataBodyRange;
            if (body == null) return false;

            int row = (int)cell.Row;
            int bodyRow = (int)body.Row;
            int bodyRows = (int)body.Rows.Count;
            if (row < bodyRow || row >= bodyRow + bodyRows) return false;

            int colIndex = (int)cell.Column - (int)table.Range.Column + 1;
            string header = ((string?)table.ListColumns[colIndex].Name ?? string.Empty).Trim();
            return header.Equals(columnName, StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }

    private static CustomDropdownResult? BuildPrimarySkillDropdown(dynamic cell)
    {
        try
        {
            dynamic table = cell.ListObject;
            dynamic sheet = cell.Worksheet;
            int row = (int)cell.Row;
            int licCol = -1, otherCol = -1;
            foreach (dynamic col in table.ListColumns)
            {
                string name = ((string?)col.Name ?? string.Empty).Trim();
                int abs = (int)col.Range.Column;
                if (name.Equals("Licensed Skills", StringComparison.OrdinalIgnoreCase)) licCol = abs;
                else if (name.Equals("Other Skills", StringComparison.OrdinalIgnoreCase)) otherCol = abs;
            }

            string licensed = licCol > 0 ? sheet.Cells[row, licCol].Value2?.ToString() ?? string.Empty : string.Empty;
            string other = otherCol > 0 ? sheet.Cells[row, otherCol].Value2?.ToString() ?? string.Empty : string.Empty;

            var options = new List<DropdownOption>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            void Add(string s, int sec)
            {
                if (!seen.Add(s)) return;
                options.Add(new DropdownOption { Display = s, Raw = s, Section = sec, IsValid = true });
            }

            foreach (var s in RuleEvaluator.SplitMultiSelectTokens(licensed)
                         .Where(s => !s.StartsWith("License ", StringComparison.OrdinalIgnoreCase)))
                Add(s, 0);
            foreach (var s in RuleEvaluator.SplitMultiSelectTokens(other))
                Add(s, 1);

            return new CustomDropdownResult(options, (c, opt) => c.Value2 = opt.Raw);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Primary Skill dropdown failed: {ex.Message}");
            return null;
        }
    }

    // =========================================================================
    // 3. REVIEW DEFAULTS (Thumbprint/Manual/SKSB_App/Admin => Approved, WhatsApp/Telegram => Pending_Review until an admin confirms;
    //    Thumbprint is always Approved. Legacy "Is Approved" boolean workbooks fall back to TRUE/FALSE.)
    // =========================================================================
    private static void NormalizeApprovals(dynamic entriesSheet)
    {
        try
        {
            dynamic? table = TableMapper.ResolveTable(entriesSheet, EntriesTableName);
            dynamic? body = table?.DataBodyRange;
            if (table == null || body == null) return;

            int rows = (int)body!.Rows.Count;
            int cols = (int)table!.ListColumns.Count;
            object[,] header = TableMapper.GetRange2DValues(table.HeaderRowRange, 1, cols);
            int sourceCol = -1, approvedCol = -1;
            bool legacyBool = false;
            for (int c = 1; c <= cols; c++)
            {
                string h = header[1, c]?.ToString()?.Trim() ?? string.Empty;
                if (h.Equals("Source", StringComparison.OrdinalIgnoreCase)) sourceCol = c;
                else if (h.Equals("Review Status", StringComparison.OrdinalIgnoreCase)) { approvedCol = c; legacyBool = false; }
                else if (approvedCol < 0 && h.Equals("Is Approved", StringComparison.OrdinalIgnoreCase)) { approvedCol = c; legacyBool = true; }
            }
            if (sourceCol < 0 || approvedCol < 0) return;

            object[,] data = TableMapper.GetRange2DValues(body, rows, cols);
            var column = new object?[rows, 1];
            bool dirty = false;
            bool noApprove = ApprovalGuard.GetMode(ManagerKeys.Schedule) == ApprovalMode.EditNoApprove;
            for (int r = 1; r <= rows; r++)
            {
                object? current = data[r, approvedCol];
                string source = data[r, sourceCol]?.ToString()?.Trim() ?? string.Empty;
                bool rowHasData = Enumerable.Range(1, cols).Any(c => c != approvedCol && !string.IsNullOrWhiteSpace(data[r, c]?.ToString()));

                if ((current == null || string.IsNullOrWhiteSpace(current.ToString())) && rowHasData && source.Length > 0)
                {
                    // Users with Edit but no Approve permission cannot self-approve: their manual entries start Pending (Thumbprint stays Approved).
                    bool approved = source.Equals(nameof(AttendanceSource.Thumbprint), StringComparison.OrdinalIgnoreCase)
                        || (!noApprove && !(source.Equals(nameof(AttendanceSource.WhatsApp), StringComparison.OrdinalIgnoreCase) ||
                                            source.Equals(nameof(AttendanceSource.Telegram), StringComparison.OrdinalIgnoreCase)));
                    column[r - 1, 0] = legacyBool ? approved : (approved ? nameof(ReviewStatus.Approved) : nameof(ReviewStatus.Pending_Review));
                    dirty = true;
                }
                else if (!legacyBool && source.Equals(nameof(AttendanceSource.Thumbprint), StringComparison.OrdinalIgnoreCase)
                         && !string.Equals(current?.ToString()?.Trim(), nameof(ReviewStatus.Approved), StringComparison.OrdinalIgnoreCase))
                {
                    column[r - 1, 0] = nameof(ReviewStatus.Approved);   // Thumbprint is always auto-approved
                    dirty = true;
                }
                else
                {
                    column[r - 1, 0] = current;
                }
            }

            if (!dirty) return;
            SheetOperations.RunFrozen(() =>
            {
                dynamic target = entriesSheet.Range[body.Cells[1, approvedCol], body.Cells[rows, approvedCol]];
                target.Value2 = column;
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] NormalizeApprovals warning: {ex.Message}");
        }
    }

    // =========================================================================
    // 3b. SQL PAYROLL CALENDAR CACHE (loaded date's holiday flag + leaves)
    // =========================================================================
    // Leaves / holiday are not on any sheet: they are cached for the loaded date so every rollup (load, date switch,
    // punch edit, Roll Up, save extraction) keeps the exact leave status instead of "Absence".
    private static DateOnly? _calendarDate;
    private static bool _calendarIsHoliday;
    private static string _calendarHolidayDescription = string.Empty;
    private static List<StaffLeaveEntry> _calendarLeaves = new();
    private static Dictionary<long, StaffLeaveEntry> _calendarLeavesByStaffId = new();

    private static void CachePayrollCalendar(ScheduleRecord record)
    {
        _calendarDate = record.DailyScheduleDate;
        _calendarIsHoliday = record.IsHoliday;
        _calendarHolidayDescription = record.HolidayDescription ?? string.Empty;
        _calendarLeaves = (record.Leaves ?? new List<StaffLeaveEntry>()).Where(l => l != null && l.StaffID > 0).ToList();
        foreach (var l in _calendarLeaves) l.MappedStatus = PayrollLeaveMapper.MapLeaveType(l.LeaveType);

        _calendarLeavesByStaffId = BuildLeavesByStaff(_calendarLeaves);
    }

    // Several applications on one day (e.g. two half days): the largest portion wins, then the latest document.
    internal static Dictionary<long, StaffLeaveEntry> BuildLeavesByStaff(IEnumerable<StaffLeaveEntry> leaves)
    {
        var valid = leaves.Where(l => l != null && l.StaffID > 0).ToList();
        foreach (var l in valid) l.MappedStatus = PayrollLeaveMapper.MapLeaveType(l.LeaveType);
        return valid
            .Where(l => PayrollLeaveMapper.IsLeave(l.MappedStatus))
            .GroupBy(l => l.StaffID)
            .ToDictionary(g => g.Key, g => g.OrderByDescending(l => l.LeaveDay).ThenByDescending(l => l.DocKey).First());
    }

    /// <summary>Refreshes the cached leaves when <paramref name="date"/> is the cached date.</summary>
    internal static void UpdateCachedLeaves(DateOnly date, List<StaffLeaveEntry> leaves)
    {
        if (_calendarDate != date) return;
        _calendarLeaves = leaves.Where(l => l != null && l.StaffID > 0).ToList();
        _calendarLeavesByStaffId = BuildLeavesByStaff(_calendarLeaves);
    }

    /// <summary>Leaves of the cached date by staff, or null when <paramref name="date"/> is not the cached date.</summary>
    internal static IReadOnlyDictionary<long, StaffLeaveEntry>? LeavesFor(DateOnly date) =>
        _calendarDate == date ? _calendarLeavesByStaffId : null;

    private static bool IsHolidayFor(DateOnly date) => _calendarDate == date && _calendarIsHoliday;

    /// <summary>Copies the cached calendar onto an extracted record so the save persists daily_schedule_settings.is_holiday.</summary>
    private static void ApplyCachedPayrollCalendar(ScheduleRecord record)
    {
        if (_calendarDate != record.DailyScheduleDate) return;
        record.IsHoliday = _calendarIsHoliday;
        record.HolidayDescription = _calendarHolidayDescription;
        record.Leaves = _calendarLeaves.ToList();
    }

    /// <summary>Writes the holiday flag on 'Daily Schedule' and 'Daily Attendances'. Call inside RunFrozen.</summary>
    private static void WriteHolidayCells(object? board, object? dutyBoard, object? attendanceSheet)
    {
        if (board != null) ScheduleBoardMapper.WriteIsHolidayCell(board, _calendarIsHoliday, _calendarHolidayDescription);
        if (dutyBoard != null) ScheduleBoardMapper.WriteIsHolidayCell(dutyBoard, _calendarIsHoliday, _calendarHolidayDescription);
        if (attendanceSheet != null) ScheduleBoardMapper.WriteIsHolidayCell(attendanceSheet, _calendarIsHoliday, _calendarHolidayDescription);
    }

    /// <summary>The optional 'Duty Schedule' sheet (null for older templates without it).</summary>
    private static dynamic? ResolveDutyBoard(object wbObj) =>
        SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.DutySheetAliases, ScheduleBoardMapper.DutyDefaultSheetName);

    /// <summary>Writes the date + day name to 'Daily Schedule' and (if present) 'Duty Schedule'. Call inside RunFrozen.</summary>
    private static void WriteDateOnBoards(object wbObj, DateOnly date)
    {
        dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
        dynamic? dutyBoard = ResolveDutyBoard(wbObj);
        if (board != null) ScheduleBoardMapper.WriteDate((object)board!, date);
        if (dutyBoard != null) ScheduleBoardMapper.WriteDate((object)dutyBoard!, date);
    }

    /// <summary>
    /// Renders 'Daily Schedule' (+ 'Duty Schedule' when present) from a full merged record. Seeds the manual times once.
    /// Without a Duty sheet the single board shows everything (legacy template).
    /// </summary>
    private static void RenderBoards(object? board, object? dutyBoard, DateOnly date, List<DailyProjectSchedule> projects, IReadOnlyList<AttendanceEntry> dayEntries)
    {
        ScheduleBoardMapper.SeedManualTimes(projects);
        if (dutyBoard != null)
        {
            if (board != null)
                ScheduleBoardMapper.Render(board, date, projects, dayEntries, autoPopulate: true,
                    modeOverride: ScheduleBoardMapper.BoardMode.ProjectsOnly,
                    otherBoardSlots: projects.Where(ScheduleBoardMapper.IsDutySlot).ToList(), seedManualTimes: false);
            ScheduleBoardMapper.Render(dutyBoard, date, projects, dayEntries, autoPopulate: true,
                modeOverride: ScheduleBoardMapper.BoardMode.DutiesOnly,
                otherBoardSlots: projects.Where(s => !ScheduleBoardMapper.IsDutySlot(s)).ToList(), seedManualTimes: false);
        }
        else if (board != null)
        {
            ScheduleBoardMapper.Render(board, date, projects, dayEntries, autoPopulate: true,
                modeOverride: ScheduleBoardMapper.BoardMode.All, seedManualTimes: false);
        }
    }

    // =========================================================================
    // 4. POPULATE
    // =========================================================================
    internal static void PopulateWorksheet(ScheduleRecord record)
    {
        using var _ = LoadingOverlay.BeginScope($"Schedule Manager — Loading {record.DailyScheduleDate:dd MMM yyyy}", "Synchronizing staff & vehicle lookup lists...");
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            object wbObj = wb!;

            dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
            dynamic? attendanceSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, MasterSheetAliases, "Daily Attendances");
            dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, EntriesAliases, "Attendance Entries");
            dynamic? prefSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, PreferenceAliases, "Preference");
            if (board == null) { AppLogger.Warn("[ScheduleManager] Populate skipped: 'Project Schedule' sheet not found."); return; }
            dynamic? dutyBoard = ResolveDutyBoard(wbObj);

            SheetOperations.RunFrozen(() =>
            {
                Roster.Invalidate();
                DateOnly date = record.DailyScheduleDate;
                WriteDateOnBoards(wbObj, date);
                CachePayrollCalendar(record);
                WriteHolidayCells((object)board!, (object?)dutyBoard, (object?)attendanceSheet);
                if (_loadedDate != date) PastRecordGuard.ResetEditSession(GuardSession);   // edit approvals are per date
                _loadedDate = date;
                _hasUnsavedRecordEdits = false;
                _hasUnsavedGlobalEdits = false;
                _preferencesEditedByUser = false;

                // SkillsTable: an empty record (first load / fresh server) keeps the template-seeded rows instead of wiping them.
                bool writeSkills = record.Skills.Count > 0;
                if (!writeSkills && prefSheet != null)
                    record.Skills = TableMapper.ExtractFromTable<ScheduleSkillRecord>((object)prefSheet!, "SkillsTable");
                BoardContext.SetSkills(record.Skills);   // StaffSkillList below includes these
                bool writeProjectSkillReqs = record.ProjectSkillRequirements.Count > 0;
                if (!writeProjectSkillReqs && prefSheet != null)
                    record.ProjectSkillRequirements = TableMapper.ExtractFromTable<ProjectSkillRequirement>((object)prefSheet!, "ProjectRequirementsTable");
                BoardContext.SetProjectSkillRequirements(record.ProjectSkillRequirements);
                ServerSyncCommands.SyncLookupLists(date);

                // Licensed skills are derived from licences; drop stale copies from Other Skills (not a user edit).
                foreach (var p in record.Preferences) p.OtherSkills.RemoveAll(s => BoardContext.IsLicensedSkill(s));

                // Preferences & teams (names are UI-only helpers resolved from the roster)
                // Preferences are global, not dated: resigned field workers are kept visible and preserved on save.
                foreach (var p in record.Preferences) p.StaffName = Roster.NameOf(p.StaffID, p.StaffName);
                foreach (var t in record.Teams)
                    if (t.TeamLeaderStaffID > 0) t.TeamLeader = Roster.NameOf(t.TeamLeaderStaffID, t.TeamLeader);

                LoadingOverlay.Report("Populating teams & worker preferences...");
                if (prefSheet != null)
                {
                    if (writeSkills)
                        TableMapper.PopulateTableSafe<ScheduleSkillRecord>((object)prefSheet!, "SkillsTable", record.Skills);
                    if (writeProjectSkillReqs)
                        TableMapper.PopulateTableSafe<ProjectSkillRequirement>((object)prefSheet!, "ProjectRequirementsTable", record.ProjectSkillRequirements);
                    if (record.Teams.Any(t => t.MemberStaffIDs.Count > 0 || t.TeamLeaderStaffID > 0))
                        DerivePreferenceTeams(record.Preferences, record.Teams);
                    dynamic? teamsSheet = ResolveTeamsSheet(wbObj) ?? prefSheet;
                    TableMapper.PopulateTableSafe<TeamRecord>((object)teamsSheet!, "TeamTable", ToTeamDisplayRows(record.Teams));
                    TableMapper.PopulateTableSafe<WorkerPreference>((object)prefSheet!, "WorkerPreferencesTable", record.Preferences);
                    ApplyTeamColoursAndDerivedColumn(wbObj, record.Teams, record.Preferences);
                }
                PopulateDailyDispatchRules(wbObj, record.DailyDispatchRules);
                PopulatePublicHolidays(wbObj, record.PublicHolidays);
                PopulateWorkConfirmations(wbObj, record);

                // The loaded date's day start / cut-off / OT start go on the sheet first so Reload (and the rollup below) use them.
                if (attendanceSheet != null) WriteAttendanceParameters((object)attendanceSheet!, record.DayStartTime, record.LateCutOffTime, record.OTStartTime);

                // Context (requirements, icons, day start, cut-off, OT start) comes from the workbook; prefs/teams from the record just loaded.
                BoardContext.Reload(wbObj);
                BoardContext.SetNextDayStartTime(record.NextDayStartTime);
                BoardContext.SetPreferences(record.Preferences, record.Teams);

                // Draft baselines: pure server slots / entries (a merged draft load passes the server copy separately so
                // preserved drafts stay counted as unsaved until saved). Captured BEFORE auto-staging / Admin auto entries.
                var baselineOverride = _pendingBaselineOverride;
                var serverEntries = baselineOverride?.ServerEntries ?? record.AttendanceEntries;
                CaptureServerBaseline(date, baselineOverride?.ServerProjects ?? record.Projects, serverEntries);

                // Server baseline for the delta upsert: captured BEFORE Admin auto entries, so they still count as
                // changes on the next save. Offline / pending-upload data is never a server baseline.
                if (ServerEnvironment.IsOnline && !OfflineSnapshot.HasPendingSnapshot<ScheduleRecord>())
                {
                    _persistedEntryFingerprints = new HashSet<string>(serverEntries.Select(EntryFingerprint), StringComparer.Ordinal);
                    _hasPersistedBaseline = true;
                }
                else
                {
                    _persistedEntryFingerprints.Clear();
                    _hasPersistedBaseline = false;
                }

                // Active Admin staff with no punch that working day get approved auto CheckIn/CheckOut entries.
                // They are fingerprinted as loaded below, and _hasUnsavedGlobalEdits stays false, so merely browsing
                // dates never triggers a save; they persist with the next real save of this date.
                var adminAutoEntries = AttendanceRollupService.BuildAdminAutoEntries(date, record.AttendanceEntries, BoardContext.DayStartTime, BoardContext.OTStartTime, BoardContext.NextDayStartTime,
                    LeavesFor(date), IsHolidayFor(date));
                if (adminAutoEntries.Count > 0) record.AttendanceEntries.AddRange(adminAutoEntries);

                var entries = SortEntries(record.AttendanceEntries);
                var dayEntries = entries
                    .Where(e => DeviceSyncManager.IsInWorkingDay(e.Date, e.Time, date, BoardContext.DayStartTime, BoardContext.NextDayStartTime)).ToList();
                _loadedEntryFingerprints = baselineOverride == null
                    ? new HashSet<string>(entries.Select(EntryFingerprint), StringComparer.Ordinal)
                    : new HashSet<string>(baselineOverride.ServerEntries.Concat(adminAutoEntries).Select(EntryFingerprint), StringComparer.Ordinal);
                LoadingOverlay.Report("Populating attendance entries...");
                if (entriesSheet != null)
                {
                    ScheduleFilesCoordinator.RememberServerEntries(entries);
                    ClearTableFilter(entriesSheet, EntriesTableName);
                    TableMapper.PopulateTableSafe<AttendanceEntry>((object)entriesSheet!, EntriesTableName, entries);
                    using (AppLogger.Scope($"ApplyDateFilter({date:yyyy-MM-dd})"))
                        ApplyDateFilter(entriesSheet, EntriesTableName, date);
                    using (AppLogger.Scope("StyleProofColumn"))
                        ScheduleFilesCoordinator.StyleProofColumn(entriesSheet);
                }

                LoadingOverlay.Report("Rendering daily schedule board...");
                ScheduleBoardMapper.SetDismissedProjects(record.DismissedProjects);
                // Fresh unscheduled date: every unassigned active, non-leave worker starts in STOR PJ / STOR KLANG.
                var autoStagedKeys = new List<string>();
                if (record.Projects.Count == 0)
                {
                    StageUnassignedWorkersIntoSlots(date, record.Projects, record.AttendanceEntries, record.Preferences);
                    autoStagedKeys.AddRange(record.Projects.Select(SlotKey));
                }
                using (AppLogger.Scope($"RenderBoards({date:yyyy-MM-dd}, slots={record.Projects.Count})"))
                    RenderBoards((object)board!, (object?)dutyBoard, date, record.Projects, dayEntries);
                List<DailyProjectSchedule> rendered;
                using (AppLogger.Scope("CaptureRenderedBaseline"))
                    rendered = CaptureRenderedBaseline((object)board!, (object?)dutyBoard, date, autoStagedKeys, baselineOverride);

                if (attendanceSheet != null)
                {
                    LoadingOverlay.Report("Rolling up daily attendances...");
                    List<DailyWorkerAttendance> rows;
                    using (AppLogger.Scope($"AttendanceRollupService.Run({date:yyyy-MM-dd})"))
                        rows = AttendanceRollupService.Run(date,
                            dayEntries,
                            record.Projects, record.WorkerAttendance, BoardContext.DayStartTime, BoardContext.LateCutOff, BoardContext.OTStartTime, BoardContext.NextDayStartTime,
                            LeavesFor(date), ScheduleBoardMapper.GetAutoAddedWorkerKeys(), WorkConfirmationsFor(date));
                    WriteAttendanceRows(attendanceSheet, rows, record.Projects, date, dayEntries);
                }

                RecomputeDraftCount(date, rendered, entries);
            });
            RibbonController.RefreshWorkingDayDisplay();
            ResetBoardUndoBaseline();
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleManager] Failed populating schedule workbook", ex);
        }
    }

    /// <summary>
    /// Lightweight post-save refresh: re-renders the board and rewrites <c>DailyAttendanceTable</c> from the saved record.
    /// Deliberately leaves <c>AttendanceEntriesTable</c> (10k+ historical rows, already current on the sheet) and the
    /// Preference tables untouched.
    /// </summary>
    internal static void RefreshAfterSave(ScheduleRecord record)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            object wbObj = wb!;

            dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
            dynamic? attendanceSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, MasterSheetAliases, "Daily Attendances");
            dynamic? dutyBoard = ResolveDutyBoard(wbObj);

            SheetOperations.RunFrozen(() =>
            {
                var dayEntries = record.AttendanceEntries
                    .Where(e => DeviceSyncManager.IsInWorkingDay(e.Date, e.Time, record.DailyScheduleDate, record.DayStartTime, record.NextDayStartTime))
                    .ToList();

                ScheduleBoardMapper.SetDismissedProjects(record.DismissedProjects);
                ScheduleBoardMapper.ClearAutoAddedHighlights();
                // Saved copy becomes the draft baseline (server baseline only when it really reached PostgreSQL).
                if (ServerEnvironment.IsOnline && !OfflineSnapshot.HasPendingSnapshot<ScheduleRecord>())
                    CaptureServerBaseline(record.DailyScheduleDate, record.Projects, null);
                RenderBoards((object?)board, (object?)dutyBoard, record.DailyScheduleDate, record.Projects, dayEntries);
                var rendered = CaptureRenderedBaseline((object?)board, (object?)dutyBoard, record.DailyScheduleDate, null, null);
                if (attendanceSheet != null) WriteAttendanceRows(attendanceSheet, record.WorkerAttendance, record.Projects, record.DailyScheduleDate, dayEntries);
                if (record.HasPublicHolidaysSheet)
                {
                    _calendarIsHoliday = record.IsHoliday;
                    _calendarHolidayDescription = record.HolidayDescription;
                    WriteHolidayCells((object?)board, (object?)dutyBoard, (object?)attendanceSheet);
                }
                RecomputeDraftCount(record.DailyScheduleDate, rendered, null);
            });
            RibbonController.RefreshWorkingDayDisplay();
            ResetBoardUndoBaseline();
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleManager] Failed refreshing schedule workbook after save", ex);
        }
    }

    /// <summary>
    /// Writes the per-date Day Start (C2), Late Cut-Off (D2) and OT Start (E2) times as Excel time serials in strict
    /// 24-hour "hh:mm". Call inside RunFrozen.
    /// </summary>
    private static void WriteAttendanceParameters(dynamic attendanceSheet, TimeOnly dayStart, TimeOnly lateCutOff, TimeOnly otStart)
    {
        WriteTimeParameter(attendanceSheet, DayStartCell, dayStart);
        WriteTimeParameter(attendanceSheet, LateCutOffCell, lateCutOff);
        WriteTimeParameter(attendanceSheet, OtStartCell, otStart);
    }

    private static void WriteTimeParameter(dynamic attendanceSheet, string cellAddress, TimeOnly value)
    {
        try
        {
            dynamic cell = attendanceSheet.Range[cellAddress];
            cell.Value2 = value.ToTimeSpan().TotalDays;
            cell.NumberFormat = "hh:mm";
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Writing {cellAddress} failed: {ex.Message}"); }
    }

    /// <summary>Re-evaluates WorkerPreferencesTable[Licensed Skills] from the cached StaffManager licences (bulk read/write).</summary>
    private static void RefreshLicensedSkills(object wbObj, DateOnly scheduleDate)
    {
        try
        {
            ServerSyncCommands.EnsureLicensesLoaded();

            dynamic? prefSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, PreferenceAliases, "Preference");
            if (prefSheet == null) return;

            dynamic? table = null;
            try { table = prefSheet.ListObjects["WorkerPreferencesTable"]; } catch { }
            if (table == null || table.DataBodyRange == null) return;

            dynamic? idCol = null, nameCol = null, licCol = null;
            foreach (dynamic col in table.ListColumns)
            {
                string header = ((string?)col.Name ?? string.Empty).Trim();
                if (header.Equals("Staff ID", StringComparison.OrdinalIgnoreCase)) idCol = col;
                else if (header.Equals("Staff Name", StringComparison.OrdinalIgnoreCase)) nameCol = col;
                else if (header.Equals("Licensed Skills", StringComparison.OrdinalIgnoreCase)) licCol = col;
            }
            if (idCol == null || licCol == null || idCol.DataBodyRange == null || licCol.DataBodyRange == null) return;

            int rowCount = (int)table.DataBodyRange.Rows.Count;
            if (rowCount <= 0) return;

            object[,] ids = TableMapper.GetRange2DValues(idCol.DataBodyRange, rowCount, 1);
            object[,] lics = TableMapper.GetRange2DValues(licCol.DataBodyRange, rowCount, 1);
            object[,]? names = nameCol != null && nameCol.DataBodyRange != null
                ? TableMapper.GetRange2DValues(nameCol.DataBodyRange, rowCount, 1)
                : null;

            var skillsByStaff = ServerSyncCommands.BuildLicensedSkillsMap(BoardContext.VehicleLicenses, BoardContext.SkillLicenses, scheduleDate);
            var grid = new object[rowCount, 1];
            bool anyChanged = false;

            for (int r = 1; r <= rowCount; r++)
            {
                object? rawId = ids[r, 1];
                long staffId = 0;
                if (rawId is double d) staffId = (long)d;
                else if (rawId != null) long.TryParse(rawId.ToString()?.Trim(), out staffId);

                if (staffId <= 0 && names != null)
                {
                    string staffName = (names[r, 1]?.ToString() ?? string.Empty).Trim();
                    if (staffName.Length > 0) staffId = Roster.FindStaff(staffName, scheduleDate)?.Id ?? 0;
                }

                string expected = staffId > 0 && skillsByStaff.TryGetValue(staffId, out var list) ? string.Join(", ", list) : string.Empty;
                string current = (lics[r, 1]?.ToString() ?? string.Empty).Trim();
                grid[r - 1, 0] = expected;
                if (!string.Equals(current, expected, StringComparison.Ordinal)) anyChanged = true;
            }

            if (anyChanged) licCol.DataBodyRange.Value2 = grid;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] RefreshLicensedSkills failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Strips Team / Skill references that no longer exist in TeamTable / SkillsTable (and licensed skills) from
    /// WorkerPreferencesTable and ProjectRequirementsTable, both in the record and on the sheet (bulk column writes).
    /// </summary>
    private static void PruneOrphanedTeamAndSkillReferences(dynamic prefSheet, ScheduleRecord record)
    {
        try
        {
            var validTeams = new HashSet<string>(
                record.Teams.Select(t => (t.TeamName ?? string.Empty).Trim()).Where(n => n.Length > 0),
                StringComparer.OrdinalIgnoreCase);
            var validSkills = new HashSet<string>(BoardContext.AllConfiguredSkills(), StringComparer.OrdinalIgnoreCase);
            var validOtherSkills = new HashSet<string>(BoardContext.UnlicensedSkills(), StringComparer.OrdinalIgnoreCase);
            bool pruneSkills = record.Skills.Any(s => !string.IsNullOrWhiteSpace(s.SkillName));
            if (!pruneSkills) return;

            int removed = 0;

            // ---- in-memory record ----
            foreach (var p in record.Preferences)
            {
                if (pruneSkills)
                {
                    removed += p.OtherSkills.RemoveAll(s => !validOtherSkills.Contains(s.Trim()));
                    removed += p.BlacklistedSkills.RemoveAll(s => !validSkills.Contains(s.Trim()));
                    if (!string.IsNullOrWhiteSpace(p.PrimarySkill) && !validSkills.Contains(p.PrimarySkill.Trim()))
                    {
                        p.PrimarySkill = string.Empty;
                        removed++;
                    }
                }
            }
            if (pruneSkills)
                foreach (var r in record.ProjectSkillRequirements)
                    removed += r.Skills.RemoveAll(s => !validSkills.Contains(s.Trim()));

            // ---- worksheet (bulk 2D column writes) ----
            int sheetRemoved = 0;
            SheetOperations.RunFrozen(() =>
            {
                if (pruneSkills)
                {
                    sheetRemoved += PruneMultiSelectColumn(prefSheet, "WorkerPreferencesTable", "Other Skills", validOtherSkills);
                    sheetRemoved += PruneMultiSelectColumn(prefSheet, "WorkerPreferencesTable", "Blacklisted Skills", validSkills);
                    sheetRemoved += PruneSingleValueColumn(prefSheet, "WorkerPreferencesTable", "Primary Skill", validSkills);
                    sheetRemoved += PruneMultiSelectColumn(prefSheet, "ProjectRequirementsTable", "Required Skills", validSkills);
                }
            });

            removed = Math.Max(removed, sheetRemoved);
            if (removed > 0)
            {
                AppLogger.Info($"[ScheduleManager] Cleaned {removed} orphaned team/skill reference(s) from Preference tables.");
                SheetOperations.ShowStatusConfirmation($"Cleaned {removed} orphaned team/skill reference(s) from Preference tables.");
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] PruneOrphanedTeamAndSkillReferences failed: {ex.Message}");
        }
    }

    private static dynamic? GetTableColumnBody(dynamic sheet, string tableName, string header, out int rowCount)
    {
        rowCount = 0;
        dynamic? table = null;
        try { table = sheet.ListObjects[tableName]; } catch { }
        if (table == null) return null;
        dynamic tbl = table!;
        if (tbl.DataBodyRange == null) return null;
        foreach (dynamic col in tbl.ListColumns)
        {
            string name = ((string?)col.Name ?? string.Empty).Trim();
            if (!name.Equals(header, StringComparison.OrdinalIgnoreCase)) continue;
            if (col.DataBodyRange == null) return null;
            rowCount = (int)tbl.DataBodyRange.Rows.Count;
            return col.DataBodyRange;
        }
        return null;
    }

    private static int PruneMultiSelectColumn(dynamic sheet, string tableName, string header, HashSet<string> valid)
    {
        try
        {
            dynamic? body = GetTableColumnBody(sheet, tableName, header, out int rowCount);
            if (body == null || rowCount <= 0) return 0;
            object[,] values = TableMapper.GetRange2DValues(body, rowCount, 1);
            var grid = new object[rowCount, 1];
            int removed = 0;
            bool anyChanged = false;
            for (int r = 1; r <= rowCount; r++)
            {
                object? raw = values[r, 1];
                string current = raw?.ToString() ?? string.Empty;
                var tokens = RuleEvaluator.SplitMultiSelectTokens(current);
                var kept = tokens.Where(t => valid.Contains(t.Trim())).ToList();
                if (kept.Count != tokens.Count)
                {
                    removed += tokens.Count - kept.Count;
                    anyChanged = true;
                    grid[r - 1, 0] = string.Join(", ", kept);
                }
                else grid[r - 1, 0] = raw ?? string.Empty;
            }
            if (anyChanged) ((dynamic)body!).Value2 = grid;
            return removed;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Pruning {tableName}[{header}] failed: {ex.Message}");
            return 0;
        }
    }

    private static int PruneSingleValueColumn(dynamic sheet, string tableName, string header, HashSet<string> valid)
    {
        try
        {
            dynamic? body = GetTableColumnBody(sheet, tableName, header, out int rowCount);
            if (body == null || rowCount <= 0) return 0;
            object[,] values = TableMapper.GetRange2DValues(body, rowCount, 1);
            var grid = new object[rowCount, 1];
            int removed = 0;
            for (int r = 1; r <= rowCount; r++)
            {
                object? raw = values[r, 1];
                string current = (raw?.ToString() ?? string.Empty).Trim();
                if (current.Length > 0 && !valid.Contains(current))
                {
                    grid[r - 1, 0] = string.Empty;
                    removed++;
                }
                else grid[r - 1, 0] = raw ?? string.Empty;
            }
            if (removed > 0) ((dynamic)body!).Value2 = grid;
            return removed;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Pruning {tableName}[{header}] failed: {ex.Message}");
            return 0;
        }
    }

    private static void WriteAttendanceRows(dynamic attendanceSheet, List<DailyWorkerAttendance> rows, IReadOnlyList<DailyProjectSchedule> slots,
        DateOnly date, IReadOnlyList<AttendanceEntry> dayEntries)
    {
        foreach (var r in rows)
        {
            r.StaffName = Roster.NameOf(r.StaffID, r.StaffName);
            r.Department = Roster.DepartmentOf(r.StaffID, r.Department);
        }
        rows = rows
            .OrderBy(r => r.Department, StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.StaffName, StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.StaffID)
            .ToList();
        TableMapper.PopulateTableSafe<DailyWorkerAttendance>((object)attendanceSheet!, MasterTableName, rows);
        try { GreyOffBoardPlannedProjects(attendanceSheet, rows, slots); }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Planned Projects greying failed: {ex.Message}"); }
        try { StyleAttendanceTimeAndOtCells(attendanceSheet, rows); }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Clock-In / Clock-Out styling failed: {ex.Message}"); }
        try { HighlightUnscheduledProjectCheckIns(attendanceSheet, rows); }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Unscheduled check-in highlight failed: {ex.Message}"); }
    }

    /// <summary>Yellow-flags "Project Check-Ins" cells whose worker checked into a project that is not scheduled / not yet saved.</summary>
    private static void HighlightUnscheduledProjectCheckIns(dynamic attendanceSheet, List<DailyWorkerAttendance> rows)
    {
        dynamic? table = null;
        try { table = attendanceSheet.ListObjects[MasterTableName]; } catch { }
        if (table == null) return;

        dynamic? body = null;
        try
        {
            foreach (dynamic lc in table.ListColumns)
            {
                if (string.Equals((string)lc.Name, "Project Check-Ins", StringComparison.OrdinalIgnoreCase)) { body = lc.DataBodyRange; break; }
            }
        }
        catch { }
        if (body == null) return;

        try { body.Interior.ColorIndex = -4142; } catch { }
        try { body.Font.ColorIndex = -4105; } catch { }
        try { body.ClearComments(); } catch { }

        int bodyRows = 0;
        try { bodyRows = (int)body.Rows.Count; } catch { }
        int count = Math.Min(rows.Count, bodyRows);
        for (int i = 0; i < count; i++)
        {
            if (rows[i].UnscheduledCheckInProjects.Count == 0) continue;
            try
            {
                dynamic cell = body.Cells[i + 1, 1];
                cell.Interior.Color = 10284031;   // RGB(255,235,156)
                cell.Font.Color = 22428;          // RGB(156,87,0)
                ScheduleBoardMapper.ApplySizedComment(cell,
                    $"⚠ Unscheduled check-in: {string.Join(", ", rows[i].UnscheduledCheckInProjects)} (not in Planned Projects).\nAuto-added to Schedule Whiteboard — save to confirm.");
            }
            catch { }
        }
    }

    /// <summary>
    /// 'Daily Attendances' Clock-In / Clock-Out: per-row source-icon NumberFormat (default "hh:mm"), amber font on auto-fallback
    /// times, and the equation notes as comments; OT Hours gets its OT equation comment. Rows match the table order written
    /// by <see cref="TableMapper.PopulateTableSafe{T}"/>. Caller owns the Excel freeze.
    /// </summary>
    private static void StyleAttendanceTimeAndOtCells(dynamic attendanceSheet, List<DailyWorkerAttendance> rows)
    {
        dynamic? table = null;
        try { table = attendanceSheet.ListObjects[MasterTableName]; } catch { }
        if (table == null) return;

        dynamic? inBody = null, outBody = null, otBody = null;
        try
        {
            foreach (dynamic lc in table.ListColumns)
            {
                string name = (string)lc.Name;
                dynamic? body = null;
                try { body = lc.DataBodyRange; } catch { }
                if (string.Equals(name, "Clock-In Time", StringComparison.OrdinalIgnoreCase)) inBody = body;
                else if (string.Equals(name, "Clock-Out Time", StringComparison.OrdinalIgnoreCase)) outBody = body;
                else if (string.Equals(name, "OT Hours", StringComparison.OrdinalIgnoreCase)) otBody = body;
            }
        }
        catch { }

        if (inBody != null) { try { inBody.Font.ColorIndex = -4105; } catch { } try { inBody.ClearComments(); } catch { } }
        if (outBody != null) { try { outBody.Font.ColorIndex = -4105; } catch { } try { outBody.ClearComments(); } catch { } }
        if (otBody != null) { try { otBody.ClearComments(); } catch { } }

        int bodyRows = 0;
        dynamic? anyBody = inBody ?? outBody ?? otBody;
        if (anyBody == null) return;
        try { bodyRows = (int)anyBody.Rows.Count; } catch { }
        int count = Math.Min(rows.Count, bodyRows);

        for (int i = 0; i < count; i++)
        {
            var r = rows[i];
            if (inBody != null)
            {
                try
                {
                    dynamic cell = inBody.Cells[i + 1, 1];
                    ScheduleBoardMapper.StyleTimeCell(cell, r.ClockInDisplayFormat, r.ClockInIsFallback);
                    if (!string.IsNullOrEmpty(r.ClockInNote)) ScheduleBoardMapper.ApplySizedComment(cell, r.ClockInNote);
                }
                catch { }
            }
            if (outBody != null)
            {
                try
                {
                    dynamic cell = outBody.Cells[i + 1, 1];
                    ScheduleBoardMapper.StyleTimeCell(cell, r.ClockOutDisplayFormat, r.ClockOutIsFallback);
                    if (!string.IsNullOrEmpty(r.ClockOutNote)) ScheduleBoardMapper.ApplySizedComment(cell, r.ClockOutNote);
                }
                catch { }
            }
            if (otBody != null && !string.IsNullOrEmpty(r.OTHoursNote))
            {
                try { ScheduleBoardMapper.ApplySizedComment(otBody.Cells[i + 1, 1], r.OTHoursNote); } catch { }
            }
        }
    }

    private static void GreyOffBoardPlannedProjects(dynamic attendanceSheet, List<DailyWorkerAttendance> rows, IReadOnlyList<DailyProjectSchedule> slots)
    {
        const int Grey = 0x8C8C8C;
        dynamic? table = null;
        try { table = attendanceSheet.ListObjects[MasterTableName]; } catch { }
        if (table == null) return;

        dynamic? column = null;
        try
        {
            foreach (dynamic lc in table.ListColumns)
            {
                if (string.Equals((string)lc.Name, "Planned Projects", StringComparison.OrdinalIgnoreCase)) { column = lc; break; }
            }
        }
        catch { }
        if (column == null) return;

        dynamic? body = null;
        try { body = column.DataBodyRange; } catch { }
        if (body == null) return;
        try { body.Font.ColorIndex = -4105; } catch { }

        var onBoard = new HashSet<string>(
            slots.Select(s => AttendanceRollupService.NormalizeProjectId(s.ProjectID)).Where(id => id.Length > 0),
            StringComparer.OrdinalIgnoreCase);

        for (int i = 0; i < rows.Count; i++)
        {
            string text = rows[i].PlannedProjects ?? string.Empty;
            if (string.IsNullOrWhiteSpace(text)) continue;

            var tokens = new List<(int Start, int Length, bool OnBoard)>();
            int pos = 0;
            foreach (var raw in text.Split(','))
            {
                string token = raw.Trim();
                if (token.Length > 0)
                {
                    int start = pos + (raw.Length - raw.TrimStart().Length);
                    tokens.Add((start, token.Length, onBoard.Contains(AttendanceRollupService.NormalizeProjectId(token))));
                }
                pos += raw.Length + 1;
            }
            if (tokens.Count == 0 || tokens.All(t => t.OnBoard)) continue;

            try
            {
                dynamic cell = body.Cells[i + 1, 1];
                if (tokens.All(t => !t.OnBoard))
                {
                    cell.Font.Color = Grey;
                }
                else
                {
                    foreach (var t in tokens.Where(t => !t.OnBoard))
                        cell.Characters[t.Start + 1, t.Length].Font.Color = Grey;
                }
            }
            catch { }
        }
    }

    // =========================================================================
    // 5. LIVE REFRESH (board render + attendance rollup)
    // =========================================================================
    /// <summary>
    /// Re-renders the board (team expansion, icons, check-in/out, project windows, requirement flags) and,
    /// optionally, refreshes the Daily Attendances rollup from the current punches. Safe to call repeatedly:
    /// events are suppressed while it writes and it never re-enters itself.
    /// With <paramref name="ensureAdminEntries"/> (explicit Roll Up) the roster is reloaded and missing Admin auto
    /// CheckIn / CheckOut entries are added; newly generated entries mark the day as unsaved so a date switch persists them.
    /// </summary>
    internal static void RefreshDerived(bool reloadContext, bool rollup, bool ensureAdminEntries = false)
    {
        if (_isRefreshing) return;
        _isRefreshing = true;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null || SheetOperations.IsMasterTemplateFile() || SheetOperations.IsTemplateEditMode) return;
            object wbObj = wb!;

            dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
            dynamic? attendanceSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, MasterSheetAliases, "Daily Attendances");
            dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, EntriesAliases, "Attendance Entries");
            if (board == null) return;
            dynamic? dutyBoard = ResolveDutyBoard(wbObj);

            DateOnly? date = ScheduleBoardMapper.ReadDate((object)board!);
            if (date == null) return;

            if (entriesSheet != null) NormalizeApprovals(entriesSheet);

            SheetOperations.RunFrozen(() =>
            {
                if (ensureAdminEntries)
                {
                    Roster.Invalidate();
                    ServerSyncCommands.SyncStaffLookupLists(date.Value, synchronous: true);
                    // The next date's Day Start Time (end of this working day) may have been edited elsewhere.
                    if (ServerEnvironment.IsOnline)
                        BoardContext.SetNextDayStartTime(ServerSyncCommands.FetchDayStartTime(date.Value.AddDays(1)));
                }

                if (reloadContext)
                {
                    RefreshLicensedSkills(wbObj, date.Value);
                    BoardContext.Reload(wbObj);
                    ApplyTeamColoursAndDerivedColumn(wbObj, BoardContext.Teams, BoardContext.Preferences);
                    // A SkillsTable edit must show up in the StaffSkillList dropdowns straight away.
                    ServerSyncCommands.SyncSkillList();
                }

                var projectSlots = ScheduleBoardMapper.Read((object)board!, date.Value);
                var dutySlots = dutyBoard != null ? ScheduleBoardMapper.Read((object)dutyBoard!, date.Value) : new List<DailyProjectSchedule>();
                string? teamNotice = null;
                if (ScheduleBoardMapper.ExpandTeams(projectSlots, out string? notice) && notice != null) teamNotice = notice;
                if (ScheduleBoardMapper.ExpandTeams(dutySlots, out string? dutyNotice) && dutyNotice != null) teamNotice ??= dutyNotice;
                if (teamNotice != null) SheetOperations.ShowStatusConfirmation(teamNotice);
                var slots = ScheduleBoardMapper.MergeBoardSlots(projectSlots, dutySlots);

                var entries = entriesSheet != null
                    ? ScheduleFilesCoordinator.StripProofPlaceholders(TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, EntriesTableName))
                    : new List<AttendanceEntry>();

                if (ensureAdminEntries && rollup && entriesSheet != null)
                {
                    var adminAutoEntries = AttendanceRollupService.BuildAdminAutoEntries(date.Value, entries, BoardContext.DayStartTime, BoardContext.OTStartTime, BoardContext.NextDayStartTime,
                        LeavesFor(date.Value), IsHolidayFor(date.Value));
                    if (adminAutoEntries.Count > 0)
                    {
                        entries.AddRange(adminAutoEntries);
                        entries = SortEntries(entries);
                        ClearTableFilter(entriesSheet, EntriesTableName);
                        TableMapper.PopulateTableSafe<AttendanceEntry>((object)entriesSheet!, EntriesTableName, entries);
                        ApplyDateFilter(entriesSheet, EntriesTableName, date.Value);
                        ScheduleFilesCoordinator.RememberServerEntries(entries);
                        ScheduleFilesCoordinator.StyleProofColumn(entriesSheet);
                        foreach (var e in adminAutoEntries) _loadedEntryFingerprints.Add(EntryFingerprint(e));
                        // Generated entries are not in the database yet: persist them on the next date switch.
                        _hasUnsavedGlobalEdits = true;
                    }
                }

                ScheduleBoardMapper.Render((object)board!, date.Value, projectSlots, entries, otherBoardSlots: dutySlots);
                if (dutyBoard != null)
                    ScheduleBoardMapper.Render((object)dutyBoard!, date.Value, dutySlots, entries, otherBoardSlots: projectSlots);

                if (rollup && attendanceSheet != null)
                {
                    var existing = TableMapper.ExtractFromTable<DailyWorkerAttendance>((object)attendanceSheet!, MasterTableName);
                    var dayEntries = entries.Where(e => DeviceSyncManager.IsInWorkingDay(e.Date, e.Time, date.Value, BoardContext.DayStartTime, BoardContext.NextDayStartTime)).ToList();
                    var rows = AttendanceRollupService.Run(date.Value,
                        dayEntries,
                        slots, existing, BoardContext.DayStartTime, BoardContext.LateCutOff, BoardContext.OTStartTime, BoardContext.NextDayStartTime,
                        LeavesFor(date.Value), ScheduleBoardMapper.GetAutoAddedWorkerKeys(), WorkConfirmationsFor(date.Value));
                    if (Signature(rows) != Signature(existing)) WriteAttendanceRows(attendanceSheet, rows, slots, date.Value, dayEntries);
                    else
                    {
                        // A removed / re-added slot can change only the grey styling, not the row values.
                        try { GreyOffBoardPlannedProjects(attendanceSheet, rows, slots); }
                        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Planned Projects greying failed: {ex.Message}"); }
                        try { HighlightUnscheduledProjectCheckIns(attendanceSheet, rows); }
                        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Unscheduled check-in highlight failed: {ex.Message}"); }
                    }
                }

                // Board + entries were just read: refresh the cached draft count for the Ribbon status label.
                RecomputeDraftCount(date.Value, slots, entriesSheet != null ? entries : null);
            });
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleManager] RefreshDerived failed", ex);
        }
        finally
        {
            _isRefreshing = false;
        }
    }

    private static string Signature(IEnumerable<DailyWorkerAttendance> rows) =>
        string.Join("|", rows.OrderBy(r => r.StaffID).Select(r =>
            $"{r.StaffID}:{r.Department}:{r.AttendanceStatus}:{r.ClockInTime:HH:mm}:{r.ClockOutTime:HH:mm}:{r.ClockInDisplayFormat}:{r.ClockOutDisplayFormat}:{r.ClockInIsFallback}:{r.ClockOutIsFallback}:{r.ProjectCheckIns}:{r.PlannedProjects}:{r.RegularShift}:{r.AdditionalShifts}:{r.OTHours}:{r.AdditionalOTHours}:{r.TotalFlattenedHours}:{r.IsAllocated}"));

    private static string? _queuedUndoDescription;

    internal static void QueueRefresh(bool reloadContext, bool rollup, string? undoDescription = null)
    {
        if (undoDescription != null) _queuedUndoDescription ??= undoDescription;
        if (_refreshQueued) return;
        _refreshQueued = true;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            _refreshQueued = false;
            string? desc = _queuedUndoDescription;
            _queuedUndoDescription = null;
            RefreshDerived(reloadContext, rollup);
            if (desc != null) CommitBoardUndo(desc);   // after the mutation + refresh
        });
    }

    // =========================================================================
    // 5b. BOARD UNDO / REDO (snapshot based; see UndoManager.PushCustomEntry)
    // =========================================================================
    private static ScheduleBoardMapper.BoardUndoSnapshot? _boardUndoBaseline;

    private static ScheduleBoardMapper.BoardUndoSnapshot? CaptureCurrentBoardSnapshot()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return null;
            object wbObj = wb!;
            dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
            if (board == null) return null;
            DateOnly? date = ScheduleBoardMapper.ReadDate((object)board!);
            if (date == null) return null;
            dynamic? dutyBoard = ResolveDutyBoard(wbObj);
            return ScheduleBoardMapper.CaptureUndoSnapshot((object)board!, (object?)dutyBoard, date.Value);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] board undo capture failed: {ex.Message}");
            return null;
        }
    }

    /// <summary>Re-baselines the undo snapshot after a clean date load / post-save render (null when no date is loaded).</summary>
    internal static void ResetBoardUndoBaseline()
    {
        try { _boardUndoBaseline = CaptureCurrentBoardSnapshot(); }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] board undo reset failed: {ex.Message}"); _boardUndoBaseline = null; }
    }

    /// <summary>Call AFTER a board edit and its RefreshDerived finished. Pushes one undo entry when the board really changed.</summary>
    internal static void CommitBoardUndo(string description)
    {
        try
        {
            if (UndoManager.IsApplyingUndoRedo || SheetOperations.IsMasterTemplateFile() || SheetOperations.IsTemplateEditMode) return;
            var after = CaptureCurrentBoardSnapshot();
            if (after == null) return;
            if (_boardUndoBaseline == null || _boardUndoBaseline.Date != after.Date) { _boardUndoBaseline = after; return; }
            if (ScheduleBoardMapper.SnapshotsEqual(_boardUndoBaseline, after)) return;

            var before = _boardUndoBaseline;
            _boardUndoBaseline = after;

            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            Func<bool> undo = () => RestoreBoardUndo(before);
            Func<bool> redo = () => RestoreBoardUndo(after);
            UndoManager.PushCustomEntry((object)wb!, ScheduleBoardMapper.DefaultSheetName, description, undo, redo);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] CommitBoardUndo failed: {ex.Message}");
        }
    }

    private static bool RestoreBoardUndo(ScheduleBoardMapper.BoardUndoSnapshot snap)
    {
        if (!ScheduleBoardMapper.RestoreUndoSnapshot(snap)) return false;
        _boardUndoBaseline = snap;
        return true;
    }

    // =========================================================================
    // 6. SHEET-CHANGE OBSERVER (registered once through ParameterCells)
    // =========================================================================
    internal static void OnSheetChanged(dynamic sheet, dynamic target)
    {
        try
        {
            if (SheetOperations.IsMasterTemplateFile() || SheetOperations.IsTemplateEditMode || _isRefreshing) return;

            // The observer is global: ignore every workbook that is not a Schedule Manager workbook.
            if (!SheetOperations.IsModuleWorkbook(null, Events.ScheduleSyncDescriptor)) return;

            string name = sheet.Name?.ToString() ?? string.Empty;
            int row = (int)target.Row;
            int col = (int)target.Column;

            if (ScheduleBoardMapper.IsBoardSheet((object)sheet))
            {
                // Top bar: A2 (date) and B2 (day) drive each other. Only decide here; the work is queued for the macro thread.
                dynamic xlApp = ExcelDnaUtil.Application;
                bool hitsDate = SheetOperations.Hits(xlApp, target,sheet.Range[ScheduleBoardMapper.DateCell]);
                bool hitsDay = SheetOperations.Hits(xlApp, target,sheet.Range[ScheduleBoardMapper.DayCell]);
                if (hitsDate || hitsDay) { QueueDateChange(hitsDate ? DateSource.Date : DateSource.Day, (object)sheet); return; }
                RegisterRecordEdit();

                // Clearing Staff Skills / Vehicle Type clears its Staff Name / Vehicle Plate (queued: COM writes belong on the macro thread).
                if (ScheduleBoardMapper.IsClearedHelperCell((object)target, out int clearRow, out int clearCol))
                {
                    object boardObj = sheet;
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { SheetOperations.RunFrozen(() => ScheduleBoardMapper.ClearLeadCell(boardObj, clearRow, clearCol)); }
                        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] clearing linked cell failed: {ex.Message}"); }
                        RefreshDerived(reloadContext: false, rollup: true);
                        CommitBoardUndo("Clear linked cell");
                    });
                    return;
                }

                // Project Start / End typed or cleared: commit the manual time (blank = auto fallback), then re-render.
                long cellCount = Convert.ToInt64((object)target.CountLarge);
                if (cellCount == 1 && ScheduleBoardMapper.IsProjectTimeCell((object)sheet, row, col, out _))
                {
                    object timeObj = sheet; int timeRow = row, timeCol = col;
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        ScheduleBoardMapper.CommitManualTimeEdit(timeObj, timeRow, timeCol);
                        RefreshDerived(reloadContext: false, rollup: true);
                        CommitBoardUndo("Edit project time");
                    });
                    return;
                }

                if (cellCount == 1 && ScheduleBoardMapper.IsPremixCell((object)sheet, row, col))
                {
                    object premixObj = sheet; int premixRow = row, premixCol = col;
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        string? notice = ScheduleBoardMapper.GetRejectedPremixNotice(premixObj, premixRow, premixCol);
                        RefreshDerived(reloadContext: false, rollup: true);
                        CommitBoardUndo("Edit premix");
                        if (notice != null) SheetOperations.ShowStatusConfirmation(notice);
                    });
                    return;
                }

                if (cellCount == 1 && ScheduleBoardMapper.IsWorkerCell((object)sheet, row, col))
                {
                    object workerObj = sheet; int workerRow = row, workerCol = col;
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { SheetOperations.RunFrozen(() => ScheduleBoardMapper.TryAutoCompleteWorkerCell(workerObj, workerRow, workerCol)); }
                        catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] worker auto-complete failed: {ex.Message}"); }
                        // Keep the one-way Store auto-pull (it reads the now-completed name and queues its own refresh).
                        if (!TryQueueStorePull(workerObj, ((dynamic)workerObj).Cells[workerRow, workerCol], "Edit worker"))
                        {
                            RefreshDerived(reloadContext: false, rollup: true);
                            CommitBoardUndo("Edit worker");
                        }
                    });
                    return;
                }

                if (cellCount <= MaxPullScanCells && TryQueueStorePull((object)sheet, target, "Edit board")) return;
                if (ScheduleBoardMapper.IsBoardArea(row, col) || cellCount > 1) QueueRefresh(reloadContext: false, rollup: true, undoDescription: "Edit board");
                return;
            }

            bool isEntries = EntriesAliases.Any(a => a.Equals(name, StringComparison.OrdinalIgnoreCase));
            bool isAttendance = MasterSheetAliases.Any(a => a.Equals(name, StringComparison.OrdinalIgnoreCase));

            // C2 (Day Start) / D2 (Late Cut-Off) / E2 (OT Start): per-date parameters. Decide here; confirm + refresh on the macro thread.
            if (isAttendance && row <= 2)
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                bool hitsDayStart = SheetOperations.Hits(xlApp, target,sheet.Range[DayStartCell]);
                bool hitsLate = SheetOperations.Hits(xlApp, target,sheet.Range[LateCutOffCell]);
                bool hitsOt = SheetOperations.Hits(xlApp, target,sheet.Range[OtStartCell]);
                if (hitsDayStart || hitsLate || hitsOt)
                {
                    object attObj = sheet;
                    ExcelAsyncUtil.QueueAsMacro(() => OnAttendanceParameterChanged(attObj, hitsDayStart, hitsLate, hitsOt));
                    return;
                }
            }

            if (isEntries || (isAttendance && row >= 4)) RegisterRecordEdit();

            if (isEntries && Events.TryRevertCheckInLocationEdit((object)sheet, (object)target)) return;

            if (isEntries)
            {
                object entriesObj = sheet;
                object targetObj = target;
                ExcelAsyncUtil.QueueAsMacro(() => ScheduleFilesCoordinator.RestyleEditedProofCells(entriesObj, targetObj));
                QueueRefresh(reloadContext: false, rollup: true);
            }
            else if (PreferenceAliases.Any(a => a.Equals(name, StringComparison.OrdinalIgnoreCase)) ||
                     TeamsAliases.Any(a => a.Equals(name, StringComparison.OrdinalIgnoreCase)) ||
                     name.Equals("Lookups", StringComparison.OrdinalIgnoreCase))
            {
                _hasUnsavedGlobalEdits = true;
                _preferencesEditedByUser = true;
                QueueRefresh(reloadContext: true, rollup: false);
            }
            else if (MasterSheetAliases.Any(a => a.Equals(name, StringComparison.OrdinalIgnoreCase)) && row <= 2) QueueRefresh(reloadContext: true, rollup: true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] OnSheetChanged warning: {ex.Message}");
        }
    }

    /// <summary>Largest edit (cells) inspected for the one-way Store auto-pull; bigger pastes just refresh.</summary>
    private const int MaxPullScanCells = 400;

    /// <summary>
    /// One-way auto-pull: worker names written into worker cells of a non-Store slot are removed from STOR PJ / STOR KLANG
    /// of the same shift (queued on the macro thread, before the refresh). Editing a Store slot itself never pulls.
    /// Returns true when the pull + refresh were queued.
    /// </summary>
    private static bool TryQueueStorePull(object sheetObj, dynamic target, string? undoDescription = null)
    {
        try
        {
            var byShift = new Dictionary<Shifts, List<string>>();
            foreach (dynamic c in target.Cells)
            {
                int r = (int)c.Row, cc = (int)c.Column;
                if (!ScheduleBoardMapper.IsBoardArea(r, cc)) continue;
                if (ScheduleBoardMapper.IsStoreCell(sheetObj, r, cc)) continue;
                var loc = ScheduleBoardMapper.Locate(sheetObj, r, cc);
                if (loc.Kind != ScheduleBoardMapper.CellKind.Worker) continue;
                string name = ((c.Value2 as object)?.ToString() ?? string.Empty).Trim();
                if (name.Length == 0) continue;
                if (!byShift.TryGetValue(loc.Shift, out var list)) byShift[loc.Shift] = list = new List<string>();
                list.Add(name);
            }
            if (byShift.Count == 0) return false;

            object wbObj = ((dynamic)sheetObj).Parent;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                foreach (var kv in byShift)
                    ScheduleBoardMapper.PullWorkersFromStoreStaging(wbObj, kv.Key, kv.Value);
                RefreshDerived(reloadContext: false, rollup: true);
                if (undoDescription != null) CommitBoardUndo(undoDescription);
            });
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Store auto-pull scan failed: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Macro thread. A non-default day start / cut-off / OT start is confirmed first (with a stronger note on past dates);
    /// declining restores the previous values. Accepted changes mark the record edited (past-record guard) and
    /// re-run the rollup. Blank / unreadable input falls back to the previous value.
    /// </summary>
    private static void OnAttendanceParameterChanged(object attendanceObj, bool hitsDayStart, bool hitsLate, bool hitsOt)
    {
        try
        {
            object attendanceSheet = attendanceObj;
            TimeOnly prevDayStart = BoardContext.DayStartTime;
            TimeOnly prevLate = BoardContext.LateCutOff;
            TimeOnly prevOt = BoardContext.OTStartTime;
            TimeOnly newDayStart = hitsDayStart ? BoardContext.ReadTimeCell(attendanceSheet, DayStartCell, prevDayStart) : prevDayStart;
            TimeOnly newLate = hitsLate ? BoardContext.ReadTimeCell(attendanceSheet, LateCutOffCell, prevLate) : prevLate;
            TimeOnly newOt = hitsOt ? BoardContext.ReadTimeCell(attendanceSheet, OtStartCell, prevOt) : prevOt;

            if (newDayStart == prevDayStart && newLate == prevLate && newOt == prevOt)
            {
                // Same value (or junk / blank): just put the normalized times back.
                SheetOperations.RunFrozen(() => WriteAttendanceParameters(attendanceSheet, prevDayStart, prevLate, prevOt));
                return;
            }

            var notes = new List<string>();
            if (newDayStart != prevDayStart && newDayStart != BoardContext.DefaultDayStartTime)
                notes.Add($"  Day Start Time: {newDayStart:HH:mm} (default {BoardContext.DefaultDayStartTime:HH:mm})");
            if (newLate != prevLate && newLate != BoardContext.DefaultLateCutOff)
                notes.Add($"  Late Cut-Off Time: {newLate:HH:mm} (default {BoardContext.DefaultLateCutOff:HH:mm})");
            if (newOt != prevOt && newOt != BoardContext.DefaultOtStartTime)
                notes.Add($"  OT Start Time: {newOt:HH:mm} (default {BoardContext.DefaultOtStartTime:HH:mm})");

            if (notes.Count > 0)
            {
                bool isPast = _loadedDate.HasValue && _loadedDate.Value < DateOnly.FromDateTime(DateTime.Today);
                string when = _loadedDate.HasValue ? _loadedDate.Value.ToString("dddd, dd MMM yyyy") : "this date";
                string pastNote = isPast
                    ? $"\n\nWARNING: {when} is a PAST record. Saving will recalculate Late status and OT Hours for every worker on that day."
                    : string.Empty;

                SheetOperations.UnfreezeForModal();
                var answer = MessageBox.Show(
                    $"You set a non-default value for {when}:\n\n{string.Join("\n", notes)}{pastNote}\n\nKeep this value?",
                    "Schedule Manager", MessageBoxButtons.YesNo, isPast ? MessageBoxIcon.Warning : MessageBoxIcon.Question);

                if (answer != DialogResult.Yes)
                {
                    SheetOperations.RunFrozen(() => WriteAttendanceParameters(attendanceSheet, prevDayStart, prevLate, prevOt));
                    SheetOperations.ShowStatusConfirmation("Attendance parameter change reverted.");
                    return;
                }
            }

            SheetOperations.RunFrozen(() => WriteAttendanceParameters(attendanceSheet, newDayStart, newLate, newOt));
            RegisterRecordEdit();
            RefreshDerived(reloadContext: true, rollup: true);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleManager] Attendance parameter change failed", ex);
        }
    }

    /// <summary>Moves the board to the target date (confirming first) and loads that day.</summary>
    // =========================================================================
    // 6a. TOP BAR: DATE (A2) <-> DAY (B2)
    // =========================================================================
    private enum DateSource { Date, Day }

    private static bool _dateChangeQueued;
    private static DateSource _pendingDateSource;

    /// <summary>Coalesces A2 / B2 edits into one macro. A date edit wins over a day edit made in the same burst.</summary>
    private static object? _pendingDateBoard;

    private static void QueueDateChange(DateSource source, object? sourceBoardObj = null)
    {
        if (!_dateChangeQueued || source == DateSource.Date)
        {
            _pendingDateSource = source;
            _pendingDateBoard = sourceBoardObj;
        }
        if (_dateChangeQueued) return;
        _dateChangeQueued = true;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            _dateChangeQueued = false;
            var src = _pendingDateBoard;
            _pendingDateBoard = null;
            OnDateCellChanged(_pendingDateSource, src);
        });
    }

    /// <summary>Writes date + day on both boards of the workbook that owns <paramref name="boardObj"/>. Call inside RunFrozen.</summary>
    private static void WriteDateOnBoardsOf(object boardObj, DateOnly date)
    {
        try { WriteDateOnBoards(((dynamic)boardObj).Parent, date); }
        catch { ScheduleBoardMapper.WriteDate(boardObj, date); }
    }

    /// <summary>
    /// B2 holds a weekday. It resolves to that weekday inside the Monday-Sunday week of the date currently shown
    /// (the loaded date), so picking "Friday" while viewing Tuesday 18 Nov moves to Friday 21 Nov.
    /// </summary>
    private static DateOnly? ResolveDayPick(object boardObj)
    {
        dynamic board = boardObj;
        DayOfWeek? picked = ParseDayName((board.Range[ScheduleBoardMapper.DayCell].Value2 as object)?.ToString());
        if (picked == null) return null;

        DateOnly anchor = _loadedDate ?? ScheduleBoardMapper.ReadDate(boardObj) ?? DateOnly.FromDateTime(DateTime.Today);
        return WeekdayInWeekOf(anchor, picked.Value);
    }

    /// <summary>The given weekday inside the Monday-Sunday week that contains <paramref name="anchor"/>.</summary>
    internal static DateOnly WeekdayInWeekOf(DateOnly anchor, DayOfWeek picked)
    {
        DateOnly monday = anchor.AddDays(-(((int)anchor.DayOfWeek + 6) % 7));
        return monday.AddDays(((int)picked + 6) % 7);
    }

    private static DayOfWeek? ParseDayName(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        string t = text.Trim();
        // Days enum: None = 0, Monday = 1 .. Sunday = 7  =>  modulo 7 is DayOfWeek (Sunday = 0).
        if (Enum.TryParse<Days>(t, true, out var d) && d != Days.None) return (DayOfWeek)((int)d % 7);
        var fmt = CultureInfo.CurrentCulture.DateTimeFormat;
        for (int i = 0; i < 7; i++)
        {
            var dow = (DayOfWeek)i;
            if (t.Equals(fmt.GetDayName(dow), StringComparison.CurrentCultureIgnoreCase) ||
                t.Equals(fmt.GetAbbreviatedDayName(dow), StringComparison.CurrentCultureIgnoreCase)) return dow;
        }
        return null;
    }

    internal static void GoToDate(DateOnly target)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;
        dynamic? board = SheetMapperHelper.ResolveSheetSafely((object)wb!, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
        if (board == null) return;

        try { SwitchToDate((object)board!, target); }
        catch (Exception ex) { AppLogger.Error("[ScheduleManager] Date change failed", ex); }
    }

    // =========================================================================
    // 6a-1. SERVER FILES PANE -> "JUMP TO ROW IN EXCEL"
    // =========================================================================
    private static readonly string[] FileTreeDateFormats = { "yyyy-MM-dd", "dd-MM-yyyy", "yyyyMMdd" };

    private static DateOnly? ParseFileTreeDate(string? text)
    {
        string t = (text ?? string.Empty).Trim();
        return DateOnly.TryParseExact(t, FileTreeDateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var d) ? d : null;
    }

    /// <summary>
    /// Navigates to a Server Files entity: <c>AttendanceProofs/&lt;yyyy&gt;/&lt;yyyy-MM&gt;/&lt;yyyy-MM-dd&gt;/&lt;staffId&gt;_...</c>,
    /// <c>ScheduleSheets/&lt;yyyy&gt;/&lt;yyyy-MM&gt;/&lt;yyyy-MM-dd&gt;/...</c>, a <c>yyyy-MM-dd</c> date, an attendance EntryId or a StaffID.
    /// Switches the board date first when needed. Queued onto the macro thread.
    /// </summary>
    internal static void SelectFromFileTree(string entityId)
    {
        string id = (entityId ?? string.Empty).Trim();
        if (id.Length == 0) return;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try { SelectFromFileTreeCore(id); }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Jump to row '{id}' failed: {ex.Message}"); }
        });
    }

    private static void SelectFromFileTreeCore(string id)
    {
        string path = id.Replace('\\', '/').Trim('/');
        string[] parts = path.Split('/', StringSplitOptions.RemoveEmptyEntries);
        DateOnly? date = null;
        long staffId = 0;
        AttendanceEntry? entry = null;
        bool scheduleSheet = false;

        if (parts.Length >= 2 && (parts[0].Equals("AttendanceProofs", StringComparison.OrdinalIgnoreCase) ||
                                  parts[0].Equals("ScheduleSheets", StringComparison.OrdinalIgnoreCase)))
        {
            scheduleSheet = parts[0].Equals("ScheduleSheets", StringComparison.OrdinalIgnoreCase);
            date = parts.Skip(1).Select(ParseFileTreeDate).FirstOrDefault(d => d.HasValue);
            if (!scheduleSheet)
            {
                int di = Array.FindIndex(parts, 1, p => ParseFileTreeDate(p).HasValue);
                if (di >= 0 && di + 1 < parts.Length)
                {
                    string next = parts[di + 1];
                    int us = next.IndexOf('_');
                    // New flat layout: <staffId>_<file>; legacy layout: numeric <staffId> subfolder.
                    string idText = us > 0 ? next.Substring(0, us) : next;
                    if (long.TryParse(idText, NumberStyles.Integer, CultureInfo.InvariantCulture, out long sid) && sid > 0) staffId = sid;
                }
            }
        }
        else if (ParseFileTreeDate(path) is { } plainDate)
        {
            date = plainDate;
        }
        else if (long.TryParse(path, NumberStyles.Integer, CultureInfo.InvariantCulture, out long numeric) && numeric > 0)
        {
            entry = ScheduleFilesCoordinator.TryFindCachedEntryById(numeric);
            if (entry != null)
            {
                date = DeviceSyncManager.WorkingDate(entry.Date, entry.Time, BoardContext.DayStartTime);
                staffId = entry.StaffID;
            }
            else staffId = numeric;
        }
        if (date == null && staffId <= 0)
        {
            SheetOperations.ShowStatusConfirmation($"'{id}' does not point to a schedule date, worker or entry.");
            return;
        }

        if (date.HasValue && date != _loadedDate) GoToDate(date.Value);
        if (date.HasValue && _loadedDate != date) return;   // switch blocked (unsaved changes kept on the outgoing date)

        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;
        object wbObj = wb!;

        if (entry != null && SelectEntryRow(wbObj, entry)) return;
        if (staffId > 0 && SelectDailyAttendanceRow(wbObj, staffId)) return;

        // Date-only (or schedule sheet): show the board.
        dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
        if (board == null) return;
        board.Activate();
        try { board.Range[ScheduleBoardMapper.DateCell].Select(); } catch { }
        if (staffId > 0) SheetOperations.ShowStatusConfirmation($"Staff #{staffId} has no row on Daily Attendances for {_loadedDate:yyyy-MM-dd}.");
    }

    /// <summary>Activates 'Daily Attendances' and selects the worker's Staff ID cell. Bulk read of the Staff ID column.</summary>
    private static bool SelectDailyAttendanceRow(object wbObj, long staffId)
    {
        dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, MasterSheetAliases, "Daily Attendances");
        if (sheet == null) return false;
        dynamic? table = TableMapper.ResolveTable(sheet, MasterTableName);
        dynamic? body = table?.DataBodyRange;
        if (table == null || body == null) return false;

        int rows = (int)body.Rows.Count;
        int cols = (int)table.ListColumns.Count;
        object[,] header = TableMapper.GetRange2DValues(table.HeaderRowRange, 1, cols);
        int idCol = 0;
        for (int c = 1; c <= cols; c++)
        {
            string h = TableMapper.NormalizeHeader(header[1, c]?.ToString() ?? string.Empty);
            if (h.Equals(TableMapper.NormalizeHeader("Staff ID"), StringComparison.OrdinalIgnoreCase)) { idCol = c; break; }
        }
        if (idCol == 0) return false;

        object[,] ids = TableMapper.GetRange2DValues(body.Columns[idCol], rows, 1);
        for (int r = 1; r <= rows; r++)
        {
            object? raw = ids[r, 1];
            long v = raw is double d ? (long)d : long.TryParse(raw?.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var l) ? l : 0;
            if (v != staffId) continue;
            sheet.Activate();
            body.Cells[r, idCol].Select();
            return true;
        }
        return false;
    }

    /// <summary>Activates 'Attendance Entries' and selects the entry's Photo / Proof cell (natural-key match).</summary>
    private static bool SelectEntryRow(object wbObj, AttendanceEntry target)
    {
        dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, EntriesAliases, "Attendance Entries");
        if (sheet == null) return false;
        DateOnly workingDate = _loadedDate ?? target.Date;
        foreach (var (row, e) in ScheduleFilesCoordinator.FindWorkerDayRows((object)sheet!, target.StaffID, workingDate))
        {
            if (ScheduleFilesCoordinator.EntryKey(e) != ScheduleFilesCoordinator.EntryKey(target)) continue;
            ScheduleFilesCoordinator.TryReadRowAt((object)sheet, row, out AttendanceEntry _, out int proofCol, out int _);
            sheet.Activate();
            if (proofCol > 0) sheet.Cells[row, proofCol].Select();
            else sheet.Rows[row].Select();
            return true;
        }
        return false;
    }

    // =========================================================================
    // 6a. PAST-RECORD EDIT FAILSAFE
    // =========================================================================
    /// <summary>
    /// Marks the loaded date as edited and, for a date before today, asks once (per workbook + date) whether the user
    /// really wants to change history. Declining discards the edit by reloading the saved copy.
    /// </summary>
    internal static void RegisterRecordEdit()
    {
        _hasUnsavedRecordEdits = true;
        RibbonController.RefreshDraftStatus();

        DateOnly? loaded = _loadedDate;
        if (loaded == null || loaded.Value >= DateOnly.FromDateTime(DateTime.Today) || _editPromptPending) return;

        DateOnly day = loaded.Value;
        _editPromptPending = true;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                if (PastRecordGuard.ConfirmPastRecordEdit(GuardSession, day, "Schedule Manager")) return;

                PopulateWorksheet(ServerSyncCommands.FetchSchedule(day));
                SheetOperations.ShowStatusConfirmation($"Edit of past schedule {day:yyyy-MM-dd} discarded.");
            }
            catch (Exception ex) { AppLogger.Error("[ScheduleManager] Past-record edit guard failed", ex); }
            finally { _editPromptPending = false; }
        });
    }

    private static void OnDateCellChanged(DateSource source, object? sourceBoardObj = null)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            // The board whose A2 / B2 the user edited (Daily or Duty); falls back to 'Daily Schedule'.
            dynamic? board = sourceBoardObj != null && ScheduleBoardMapper.IsBoardSheet(sourceBoardObj)
                ? sourceBoardObj
                : SheetMapperHelper.ResolveSheetSafely((object)wb!, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
            if (board == null) return;

            DateOnly? date = source == DateSource.Day ? ResolveDayPick((object)board!) : ScheduleBoardMapper.ReadDate((object)board!);
            if (date == null)
            {
                // Unreadable date / unknown weekday: put the loaded date back rather than leave junk in the top bar.
                if (_loadedDate.HasValue) SheetOperations.RunFrozen(() => WriteDateOnBoardsOf((object)board!, _loadedDate.Value));
                SheetOperations.ShowStatusConfirmation(source == DateSource.Day ? "Pick a day of the week (Monday - Sunday)." : "Enter a valid date.");
                return;
            }

            if (date == _loadedDate)
            {
                // A2 and B2 always mirror each other. Events are off inside RunFrozen, so this write cannot re-enter the observer.
                SheetOperations.RunFrozen(() => WriteDateOnBoardsOf((object)board!, date.Value));
                return;
            }

            SwitchToDate((object)board!, date.Value);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleManager] Date change failed", ex);
        }
    }

    /// <summary>
    /// Switches the board to <paramref name="target"/>. Unsaved changes on the outgoing date are saved first through the
    /// normal save pipeline (errors / warnings / past-record guard / offline conflicts); a blocked save keeps the outgoing date.
    /// </summary>
    private static void SwitchToDate(object boardObj, DateOnly target)
    {
        if (_isSwitchingDate) return;
        _isSwitchingDate = true;
        try
        {
            if (target == _loadedDate)
            {
                SheetOperations.RunFrozen(() => WriteDateOnBoardsOf(boardObj, target));
                return;
            }

            DateOnly? previousDate = _loadedDate;
            bool savedPrevious = false;

            if (HasUnsavedChanges && previousDate.HasValue && !SKSB_App.Core.Integration.Auth.AuthContext.IsCurrentWorkbookReadOnly)
            {
                // Extraction reads A2/B2, so put the outgoing date back first or it would be saved under the new date.
                SheetOperations.RunFrozen(() => WriteDateOnBoardsOf(boardObj, previousDate.Value));

                bool saved = SaveEntry.TrySave(Events.ScheduleSyncDescriptor, showSuccessNotification: false, repopulateAfterSave: false);
                if (!saved)
                {
                    SheetOperations.RunFrozen(() => WriteDateOnBoardsOf(boardObj, previousDate.Value));
                    SheetOperations.ShowStatusConfirmation($"Could not switch to {target:yyyy-MM-dd}; stayed on {previousDate.Value:yyyy-MM-dd}.");
                    return;
                }
                savedPrevious = true;
            }

            using (LoadingOverlay.BeginScope($"Schedule Manager — Loading {target:dd MMM yyyy}", "Fetching schedule from system..."))
            {
                var record = ServerSyncCommands.FetchSchedule(target);
                PopulateWorksheet(record);
            }
            SheetOperations.ShowStatusConfirmation(savedPrevious && previousDate.HasValue
                ? $"Saved {previousDate.Value:yyyy-MM-dd} and loaded {target:yyyy-MM-dd}."
                : $"Schedule for {target:yyyy-MM-dd} loaded.");
        }
        finally { _isSwitchingDate = false; }
    }

    // =========================================================================
    // 6b. THUMBPRINT TERMINAL APPEND
    // =========================================================================
    /// <summary>
    /// Appends terminal punches for the board date to the entries table (Source = Thumbprint), skipping punches
    /// already present. Must run on the macro thread. Returns (added, duplicates, unknown or other-date).
    /// Punches from any attendance staff (Worker, Office, Admin) are accepted.
    /// </summary>
    internal static (int Added, int Duplicates, int Unknown) AppendTerminalPunches(IReadOnlyList<TerminalPunch> punches, DateOnly? targetDate = null)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return (0, 0, punches.Count);
        object wbObj = wb!;

        dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
        dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, EntriesAliases, "Attendance Entries");
        DateOnly? date = targetDate ?? (board != null ? ScheduleBoardMapper.ReadDate((object)board!) : null);
        if (entriesSheet == null || date == null) return (0, 0, punches.Count);

        DateOnly day = date!.Value;
        TimeOnly dayStart = DeviceSyncManager.DefaultDayStartTime;
        int added = 0, duplicates = 0, unknown = 0;
        bool wrote = false;

        NormalizeApprovals(entriesSheet);
        SheetOperations.RunFrozen(() =>
        {
            var existing = ScheduleFilesCoordinator.StripProofPlaceholders(TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, EntriesTableName));
            var (clean, removedExistingDuplicates) = DeviceSyncManager.DeduplicateExisting(existing, dayStart);
            var result = DeviceSyncManager.BuildEntries(punches, clean, id => Roster.FindAttendanceStaff(id) != null, dayStart);
            added = result.NewEntries.Count;
            duplicates = result.Duplicates + removedExistingDuplicates;
            unknown += result.UnknownStaff;
            if (added == 0 && removedExistingDuplicates == 0) { ApplyDateFilter(entriesSheet, EntriesTableName, day); return; }

            ServerSyncCommands.SyncLookupLists(day);
            var all = SortEntries(clean.Concat(result.NewEntries));
            ClearTableFilter(entriesSheet, EntriesTableName);
            TableMapper.PopulateTableSafe<AttendanceEntry>((object)entriesSheet!, EntriesTableName, all);
            ApplyDateFilter(entriesSheet, EntriesTableName, day);
            wrote = true;
        });

        if (wrote)
        {
            RegisterRecordEdit();
            RefreshDerived(reloadContext: false, rollup: true);
        }
        return (added, duplicates, unknown);
    }

    /// <summary>Thumbprint/any entries currently on the Attendance Entries sheet. Macro thread only.</summary>
    internal static List<AttendanceEntry> ReadCurrentSheetEntries()
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return new List<AttendanceEntry>();
        dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely((object)wb!, EntriesAliases, "Attendance Entries");
        if (entriesSheet == null) return new List<AttendanceEntry>();
        return ScheduleFilesCoordinator.StripProofPlaceholders(TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, EntriesTableName));
    }

    /// <summary>
    /// Merges already-persisted terminal entries (all dates) into the open sheet and filters the Date column to
    /// <paramref name="selectedDate"/>. Does not mark the record edited (rows are already in the database). Macro thread only.
    /// Returns (rows added in total, rows added within the selected working day).
    /// </summary>
    internal static (int TotalAdded, int AddedForSelectedDate) MergePersistedEntries(IReadOnlyList<AttendanceEntry> persistedEntries, DateOnly selectedDate)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return (0, 0);
        dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely((object)wb!, EntriesAliases, "Attendance Entries");
        if (entriesSheet == null) return (0, 0);

        if (persistedEntries.Count == 0)
        {
            SheetOperations.RunFrozen(() => ApplyDateFilter(entriesSheet, EntriesTableName, selectedDate));
            return (0, 0);
        }

        int totalAdded = 0, addedForDate = 0;
        bool wrote = false;
        NormalizeApprovals(entriesSheet);
        SheetOperations.RunFrozen(() =>
        {
            var existing = ScheduleFilesCoordinator.StripProofPlaceholders(TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, EntriesTableName));
            var (clean, removedExistingDuplicates) = DeviceSyncManager.DeduplicateExisting(existing, DeviceSyncManager.DefaultDayStartTime);
            var toAdd = persistedEntries.Where(n => !clean.Any(c =>
                (c.Date == n.Date && c.Time == n.Time && c.StaffID == n.StaffID && c.EntryType == n.EntryType && c.Source == n.Source) ||
                (c.Source == AttendanceSource.Thumbprint && n.Source == AttendanceSource.Thumbprint && c.StaffID == n.StaffID &&
                 Math.Abs((c.Date.ToDateTime(c.Time) - n.Date.ToDateTime(n.Time)).TotalSeconds) <= 60))).ToList();
            if (toAdd.Count == 0 && removedExistingDuplicates == 0)
            {
                ApplyDateFilter(entriesSheet, EntriesTableName, selectedDate);
                return;
            }

            ServerSyncCommands.SyncLookupLists(selectedDate);
            var all = SortEntries(clean.Concat(toAdd));
            ClearTableFilter(entriesSheet, EntriesTableName);
            TableMapper.PopulateTableSafe<AttendanceEntry>((object)entriesSheet!, EntriesTableName, all);
            ApplyDateFilter(entriesSheet, EntriesTableName, selectedDate);
            // Already persisted: keep PastRecordGuard from treating them as unsaved manual edits.
            foreach (var e in toAdd)
            {
                string fp = EntryFingerprint(e);
                _loadedEntryFingerprints.Add(fp);
                _persistedEntryFingerprints.Add(fp);
            }
            totalAdded = toAdd.Count;
            addedForDate = toAdd.Count(e => DeviceSyncManager.IsInWorkingDay(e.Date, e.Time, selectedDate, BoardContext.DayStartTime, BoardContext.NextDayStartTime));
            wrote = true;
        });

        if (wrote) RefreshDerived(reloadContext: false, rollup: true);
        // Rolled-up attendance for the current day changed: persist on date switch without tripping PastRecordGuard.
        if (addedForDate > 0) _hasUnsavedGlobalEdits = true;
        return (totalAdded, addedForDate);
    }

    /// <summary>Called after the ribbon's "Remove Duplicates" deleted rows: mark the record edited and rebuild the derived views.</summary>
    internal static void OnDuplicateRowsCleaned()
    {
        RegisterRecordEdit();
        RefreshDerived(reloadContext: true, rollup: true);
    }
}
