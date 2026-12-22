namespace SKSB_App.ScheduleManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.ThumbprintSync;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Entry;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;

/// <summary>
/// Unsaved-draft tracking for "Load from System": draft counting (Ribbon status label), draft vs. server conflict
/// detection, conflict-only discard and the merge of preserved drafts into the freshly fetched server copy.
/// </summary>
internal static partial class SheetMapper
{
    // =========================================================================
    // 1. BASELINES (set by PopulateWorksheet / RefreshAfterSave only — never by RefreshDerived)
    // =========================================================================
    /// <summary>Server copy of the board as last loaded / saved (conflict reference).</summary>
    private static DateOnly? _serverBaselineDate;
    private static List<DailyProjectSchedule> _serverBaselineProjects = new();

    /// <summary>Board as first rendered after load / save (includes auto-populated + auto-staged slots).</summary>
    private static DateOnly? _renderedBaselineDate;
    private static List<DailyProjectSchedule> _renderedBaselineProjects = new();
    private static HashSet<string> _initialAutoStagedKeys = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Server entry fingerprint per natural EntryKey (conflict reference for modified / new entries).</summary>
    private static Dictionary<string, string> _serverBaselineEntryFps = new(StringComparer.Ordinal);
    private static bool _hasEntryBaseline;

    /// <summary>Last computed counts: Ribbon callbacks only ever read these (COM-idle safe).</summary>
    private static int _cachedBoardDraftCount;
    private static int _cachedEntryDraftCount;
    private static int _cachedFileDraftCount;

    /// <summary>Optional override used when a merged (server + preserved drafts) record is populated.</summary>
    private sealed record DraftBaselineOverride(
        List<DailyProjectSchedule> ServerProjects,
        List<AttendanceEntry> ServerEntries,
        HashSet<string> PreservedSlotKeys);

    private static DraftBaselineOverride? _pendingBaselineOverride;

    // =========================================================================
    // 2. SLOT IDENTITY / SIGNATURE
    // =========================================================================
    private static string NormalizePid(string? pid) => AttendanceRollupService.NormalizeProjectId(pid ?? string.Empty);

    private static string SlotKey(DailyProjectSchedule s)
    {
        string pid = NormalizePid(s.ProjectID);
        return pid.Length > 0 ? $"{s.Shift}|{pid}" : $"{s.Shift}|#{s.SlotIndex}";
    }

    private static string SlotSignature(DailyProjectSchedule s) =>
        string.Join("|",
            s.Shift,
            NormalizePid(s.ProjectID),
            string.Join(",", s.Workers.Select(w => w.Trim()).Where(w => w.Length > 0).OrderBy(w => w, StringComparer.OrdinalIgnoreCase)).ToUpperInvariant(),
            string.Join(",", s.Vehicles.Select(v => v.Trim()).Where(v => v.Length > 0).OrderBy(v => v, StringComparer.OrdinalIgnoreCase)).ToUpperInvariant(),
            s.PremixHoles.ToString(CultureInfo.InvariantCulture),
            (s.Remarks ?? string.Empty).Trim(),
            s.ActualStartTime?.ToString("HH:mm", CultureInfo.InvariantCulture) ?? string.Empty,
            s.ActualEndTime?.ToString("HH:mm", CultureInfo.InvariantCulture) ?? string.Empty);

    private static bool IsBlankSlot(DailyProjectSchedule s) =>
        NormalizePid(s.ProjectID).Length == 0 && s.Workers.Count == 0 && s.Vehicles.Count == 0;

    /// <summary>Unedited empty <c>DISPATCH:</c> placeholders are template scaffolding, never drafts.</summary>
    private static bool IsEmptyPlaceholder(DailyProjectSchedule s) =>
        DailyDispatchTokens.IsPlaceholder(s.ProjectID) && s.Workers.Count == 0 && s.Vehicles.Count == 0;

    private static bool IsIgnorableSlot(DailyProjectSchedule s) => IsBlankSlot(s) || IsEmptyPlaceholder(s);

    private static DailyProjectSchedule CloneSlot(DailyProjectSchedule s) =>
        s with { Workers = new List<string>(s.Workers), Vehicles = new List<string>(s.Vehicles) };

    private static Dictionary<string, DailyProjectSchedule> ByKey(IEnumerable<DailyProjectSchedule> slots)
    {
        var map = new Dictionary<string, DailyProjectSchedule>(StringComparer.OrdinalIgnoreCase);
        foreach (var s in slots)
            if (!IsBlankSlot(s)) map.TryAdd(SlotKey(s), s);
        return map;
    }

    private static string DescribeSlot(DailyProjectSchedule s)
    {
        string pid = string.IsNullOrWhiteSpace(s.ProjectID) ? $"slot {s.SlotIndex + 1}" : s.ProjectID.Trim();
        string band = s.Shift == Shifts.Night ? "Night" : "Day";
        string workers = s.Workers.Count == 0 ? "no workers" : string.Join(", ", s.Workers);
        return $"{band} {pid} ({workers})";
    }

    // =========================================================================
    // 3. BASELINE CAPTURE (called from PopulateWorksheet / RefreshAfterSave on the macro thread)
    // =========================================================================
    /// <summary>Server baseline: pure server slots + entries BEFORE auto-staging / Admin auto entries.</summary>
    private static void CaptureServerBaseline(DateOnly date, IEnumerable<DailyProjectSchedule> serverProjects, IEnumerable<AttendanceEntry>? serverEntries)
    {
        _serverBaselineDate = date;
        _serverBaselineProjects = serverProjects.Select(CloneSlot).ToList();
        if (serverEntries != null)
        {
            _serverBaselineEntryFps = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var e in serverEntries.Where(e => e.StaffID > 0))
                _serverBaselineEntryFps[ScheduleFilesCoordinator.EntryKey(e)] = EntryFingerprint(e);
            _hasEntryBaseline = true;
            CaptureEntryApprovalBaseline(serverEntries.Where(e => e.StaffID > 0));
        }
    }

    /// <summary>
    /// Rendered baseline: reads the boards back right after rendering. Preserved draft slots keep their server version.
    /// Returns the slots exactly as rendered (for the draft recount).
    /// </summary>
    private static List<DailyProjectSchedule> CaptureRenderedBaseline(object? board, object? dutyBoard, DateOnly date, IEnumerable<string>? autoStagedKeys,
        DraftBaselineOverride? baselineOverride)
    {
        var asRendered = new List<DailyProjectSchedule>();
        try
        {
            var project = board != null ? ScheduleBoardMapper.Read(board, date) : new List<DailyProjectSchedule>();
            var duty = dutyBoard != null ? ScheduleBoardMapper.Read(dutyBoard, date) : new List<DailyProjectSchedule>();
            var rendered = ScheduleBoardMapper.MergeBoardSlots(project, duty);
            asRendered = rendered.Select(CloneSlot).ToList();

            if (baselineOverride != null && baselineOverride.PreservedSlotKeys.Count > 0)
            {
                var serverByKey = ByKey(baselineOverride.ServerProjects);
                rendered = rendered.Where(s => !baselineOverride.PreservedSlotKeys.Contains(SlotKey(s))).ToList();
                foreach (var key in baselineOverride.PreservedSlotKeys)
                    if (serverByKey.TryGetValue(key, out var serverSlot)) rendered.Add(CloneSlot(serverSlot));
            }

            _renderedBaselineDate = date;
            _renderedBaselineProjects = rendered;
            _initialAutoStagedKeys = new HashSet<string>(autoStagedKeys ?? Enumerable.Empty<string>(), StringComparer.OrdinalIgnoreCase);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Rendered baseline capture failed: {ex.Message}");
            _renderedBaselineDate = date;
            _renderedBaselineProjects = new List<DailyProjectSchedule>();
        }
        return asRendered;
    }

    // =========================================================================
    // 4. DRAFT COUNTING
    // =========================================================================
    private sealed record BoardDraftState(
        List<DailyProjectSchedule> DraftSlots,
        List<DailyProjectSchedule> RemovedBaselineSlots);

    private static BoardDraftState ComputeBoardDrafts(DateOnly date, IReadOnlyList<DailyProjectSchedule> currentSlots)
    {
        var drafts = new List<DailyProjectSchedule>();
        var removed = new List<DailyProjectSchedule>();
        bool hasBaseline = _renderedBaselineDate == date;
        var baseByKey = hasBaseline ? ByKey(_renderedBaselineProjects) : new Dictionary<string, DailyProjectSchedule>(StringComparer.OrdinalIgnoreCase);
        var currentByKey = ByKey(currentSlots);

        foreach (var (key, slot) in currentByKey)
        {
            if (IsIgnorableSlot(slot)) continue;
            if (baseByKey.TryGetValue(key, out var b) && SlotSignature(b) == SlotSignature(slot)) continue;
            drafts.Add(slot);
        }
        if (hasBaseline)
        {
            foreach (var (key, slot) in baseByKey)
                if (!IsIgnorableSlot(slot) && !currentByKey.ContainsKey(key)) removed.Add(slot);
        }
        return new BoardDraftState(drafts, removed);
    }

    private static List<AttendanceEntry> ComputeEntryDrafts(IEnumerable<AttendanceEntry> sheetEntries) =>
        _hasEntryBaseline
            ? sheetEntries.Where(e => e.StaffID > 0 && !_loadedEntryFingerprints.Contains(EntryFingerprint(e))).ToList()
            : new List<AttendanceEntry>();

    /// <summary>Extra drafts only held in local files (WorkbookDraft / pending offline upload), deduplicated against the board.</summary>
    private static int CountFileDrafts(DateOnly date, ICollection<string> boardDraftKeys, ICollection<string> boardProjectIds, int boardDraftCount)
    {
        int extra = 0;
        try
        {
            var draftIds = ReadWorkbookDraftProjectIds(date);
            extra += draftIds.Count(id => !boardProjectIds.Contains(id));

            var pending = LoadPendingSlotsCached(date);
            var serverByKey = _serverBaselineDate == date ? ByKey(_serverBaselineProjects) : new Dictionary<string, DailyProjectSchedule>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in pending.Where(p => !IsIgnorableSlot(p)))
            {
                string key = SlotKey(p);
                if (boardDraftKeys.Contains(key) || draftIds.Contains(NormalizePid(p.ProjectID))) continue;
                if (serverByKey.TryGetValue(key, out var s) && SlotSignature(s) == SlotSignature(p)) continue;
                if (boardProjectIds.Contains(NormalizePid(p.ProjectID))) continue;
                extra++;
            }

            if (WorkbookDraft.HasDraft<ScheduleRecord>() && boardDraftCount + extra == 0) extra = 1;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Local draft file count failed: {ex.Message}");
        }
        return extra;
    }

    private static DateTime _workbookDraftStamp;
    private static HashSet<string> _workbookDraftIds = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Project IDs on the saved WorkbookDraft board (header rows of each band), cached by file timestamp.</summary>
    private static HashSet<string> ReadWorkbookDraftProjectIds(DateOnly date)
    {
        string path = WorkbookDraft.GetDraftPath<ScheduleRecord>();
        if (!File.Exists(path)) { _workbookDraftStamp = default; _workbookDraftIds.Clear(); return _workbookDraftIds; }
        DateTime stamp = File.GetLastWriteTimeUtc(path);
        if (stamp == _workbookDraftStamp) return _workbookDraftIds;

        var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var payload = WorkbookDraft.Load<ScheduleRecord>();
        var grid = payload?.ScheduleBoard?.Grid;
        if (grid != null && grid.Count > 0)
        {
            // Day Work header = first grid row; Night Work header follows the Day band's worker + vehicle rows.
            int nightHeader = 1 + ScheduleBoardMapper.WorkerRowsPerBand + ScheduleBoardMapper.VehicleRowsPerBand + 1;
            foreach (int r in new[] { 0, nightHeader })
            {
                if (r >= grid.Count || grid[r] == null) continue;
                var row = grid[r];
                for (int c = 0; c < row.Count; c += ScheduleBoardMapper.SlotWidth)
                {
                    string text = NormalizePid(row[c]?.ToString());
                    if (text.Length > 0 && !DailyDispatchTokens.IsPlaceholder(text)) ids.Add(text);
                }
            }
        }
        _workbookDraftStamp = stamp;
        _workbookDraftIds = ids;
        return ids;
    }

    private static DateTime _pendingStamp;
    private static List<DailyProjectSchedule> _pendingSlots = new();

    /// <summary>Pending offline-upload slots for <paramref name="date"/>, cached by file timestamp (the snapshot can be large).</summary>
    private static List<DailyProjectSchedule> LoadPendingSlotsCached(DateOnly date)
    {
        if (!OfflineSnapshot.HasPendingSnapshot<ScheduleRecord>()) { _pendingStamp = default; _pendingSlots = new(); return _pendingSlots; }
        string path = OfflineSnapshot.GetPendingUploadPath<ScheduleRecord>();
        DateTime stamp = File.Exists(path) ? File.GetLastWriteTimeUtc(path) : default;
        if (stamp != _pendingStamp)
        {
            var pending = OfflineSnapshot.LoadPendingSnapshot<ScheduleRecord>();
            _pendingSlots = pending?.Projects?.Select(CloneSlot).ToList() ?? new();
            // The pending snapshot is one working date: stamp every slot with it.
            foreach (var p in _pendingSlots) p.DailyScheduleDate = pending!.DailyScheduleDate;
            _pendingStamp = stamp;
        }
        return _pendingSlots.Where(p => p.DailyScheduleDate == date).ToList();
    }

    /// <summary>
    /// Recomputes and caches the draft count from already-read board slots / entries (macro thread). Pass null
    /// <paramref name="sheetEntries"/> to keep the last entry count (avoids re-reading the 10k-row entries table).
    /// </summary>
    private static void RecomputeDraftCount(DateOnly date, IReadOnlyList<DailyProjectSchedule> currentSlots, IEnumerable<AttendanceEntry>? sheetEntries)
    {
        try
        {
            var board = ComputeBoardDrafts(date, currentSlots);
            _cachedBoardDraftCount = board.DraftSlots.Count + board.RemovedBaselineSlots.Count;
            if (sheetEntries != null) _cachedEntryDraftCount = ComputeEntryDrafts(sheetEntries).Count;

            var draftKeys = board.DraftSlots.Select(SlotKey).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var boardIds = currentSlots.Select(s => NormalizePid(s.ProjectID)).Where(p => p.Length > 0).ToHashSet(StringComparer.OrdinalIgnoreCase);
            _cachedFileDraftCount = CountFileDrafts(date, draftKeys, boardIds, _cachedBoardDraftCount + _cachedEntryDraftCount);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Draft count failed (keeping last count): {ex.Message}");
        }
        RibbonController.RefreshDraftStatus();
    }

    /// <summary>Reads the boards (bulk) and recomputes the board / file draft counts; entry count stays cached. Macro thread.</summary>
    internal static void RecomputeDraftCountFromBoard()
    {
        try
        {
            if (_isRefreshing || _isSwitchingDate) return;
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null || !SheetOperations.IsModuleWorkbook(null, Events.ScheduleSyncDescriptor)) return;
            var (date, slots) = ReadCurrentBoardSlots((object)wb!);
            if (date == null) return;
            RecomputeDraftCount(date.Value, slots, null);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Board draft recount skipped: {ex.Message}");
        }
    }

    private static (DateOnly? Date, List<DailyProjectSchedule> Slots) ReadCurrentBoardSlots(object wbObj)
    {
        dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
        if (board == null) return (null, new List<DailyProjectSchedule>());
        dynamic? dutyBoard = ResolveDutyBoard(wbObj);
        DateOnly? date = ScheduleBoardMapper.ReadDate((object)board!);
        if (date == null) return (null, new List<DailyProjectSchedule>());
        var project = ScheduleBoardMapper.Read((object)board!, date.Value);
        var duty = dutyBoard != null ? ScheduleBoardMapper.Read((object)dutyBoard!, date.Value) : new List<DailyProjectSchedule>();
        return (date, ScheduleBoardMapper.MergeBoardSlots(project, duty));
    }

    /// <summary>Contract hook for the Ribbon status label: cached, never touches COM, never throws.</summary>
    internal static int CountUnsavedDrafts()
    {
        try
        {
            int total = _cachedBoardDraftCount + _cachedEntryDraftCount + _cachedFileDraftCount;
            if (total == 0 && WorkbookDraft.HasDraft<ScheduleRecord>()) total = 1;
            return Math.Max(0, total);
        }
        catch { return 0; }
    }

    private static void ResetDraftCounts()
    {
        _cachedBoardDraftCount = 0;
        _cachedEntryDraftCount = 0;
        _cachedFileDraftCount = 0;
    }

    // =========================================================================
    // 5. LOAD FROM SYSTEM — RECONCILIATION (macro thread, inside the Ribbon's LoadingOverlay scope)
    // =========================================================================
    private sealed record DraftConflict(string Kind, string Detail, string SlotKey, string? EntryKey);

    internal enum DraftConflictChoice { KeepMine, DiscardConflicting, Cancel }

    internal static ReconciledLoadResult FetchWithDraftReconciliation()
    {
        DateOnly targetDate = Events.CurrentDate();

        // ---- 1. capture the user's drafts BEFORE fetching (nothing is discarded) ----
        var draftSlots = new List<DailyProjectSchedule>();
        var removedSlots = new List<DailyProjectSchedule>();
        var draftEntries = new List<AttendanceEntry>();
        var currentDismissed = ScheduleBoardMapper.GetDismissedProjects();
        bool hadWorkbookDraft = WorkbookDraft.HasDraft<ScheduleRecord>();
        WorkbookDraftPayload? existingDraft = hadWorkbookDraft ? WorkbookDraft.Load<ScheduleRecord>() : null;
        bool readOnly = AuthContext.IsCurrentWorkbookReadOnly;

        if (!readOnly)
        {
            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                dynamic? wb = xlApp.ActiveWorkbook;
                if (wb != null)
                {
                    object wbObj = wb!;
                    LoadingOverlay.Report(Loc.T("schedule.drafts.capturing"));
                    var (boardDate, slots) = ReadCurrentBoardSlots(wbObj);
                    if (boardDate == targetDate)
                    {
                        var state = ComputeBoardDrafts(targetDate, slots);
                        draftSlots = state.DraftSlots.Select(CloneSlot).ToList();
                        removedSlots = state.RemovedBaselineSlots.Select(CloneSlot).ToList();
                    }
                    dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, EntriesAliases, "Attendance Entries");
                    if (entriesSheet != null && _hasEntryBaseline)
                    {
                        List<AttendanceEntry> sheetEntries = new();
                        SheetOperations.RunFrozen(() =>
                        {
                            ClearTableFilter(entriesSheet, EntriesTableName);
                            try { sheetEntries = TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, EntriesTableName); }
                            finally { ApplyDateFilter(entriesSheet, EntriesTableName, targetDate); }
                        });
                        ScheduleFilesCoordinator.RestoreProofMetadata(sheetEntries);
                        draftEntries = ComputeEntryDrafts(sheetEntries);
                    }
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ScheduleManager] Draft capture before load failed (drafts treated as none): {ex.Message}");
            }
        }

        // ---- 2. fetch the server copy (bundled terminal sync + payroll calendar refresh) ----
        LoadingOverlay.Report(Loc.T("ribbon.load.fetching"));
        var incoming = ServerSyncCommands.FetchSchedule(targetDate, refreshPayrollCalendar: true);
        var pureServerProjects = incoming.Projects.Select(CloneSlot).ToList();
        var pureServerEntries = incoming.AttendanceEntries.ToList();

        if (_renderedBaselineDate != targetDate && draftSlots.Count > 0)
        {
            var incomingByKey = ByKey(incoming.Projects);
            draftSlots = draftSlots
                .Where(d => !(incomingByKey.TryGetValue(SlotKey(d), out var incSlot) && SlotSignature(incSlot) == SlotSignature(d)))
                .ToList();
        }

        int totalDraftCount = draftSlots.Count + removedSlots.Count + draftEntries.Count;
        if (totalDraftCount == 0 && hadWorkbookDraft) totalDraftCount = 1;

        // ---- 3. conflicts ----
        var conflicts = FindConflicts(targetDate, incoming, draftSlots, removedSlots, draftEntries);
        var choice = DraftConflictChoice.KeepMine;

        if (conflicts.Count > 0)
        {
            int conflictingItems = conflicts.Select(c => c.EntryKey ?? c.SlotKey).Distinct(StringComparer.OrdinalIgnoreCase).Count();
            int keptAutomatically = Math.Max(0, totalDraftCount - conflictingItems);
            using (LoadingOverlay.Suspend())
            {
                SheetOperations.UnfreezeForModal();
                using var dlg = new ScheduleDraftConflictDialog(targetDate, totalDraftCount, keptAutomatically,
                    conflicts.Select(c => (c.Kind, c.Detail)).ToList());
                dlg.ShowDialog(ExcelOwnerWindow.TryCreate());
                choice = dlg.Choice;
            }
            if (choice == DraftConflictChoice.Cancel)
            {
                AppLogger.Info($"[ScheduleManager] Load from System cancelled at draft conflict dialog ({conflicts.Count} conflict(s)).");
                return new ReconciledLoadResult(Cancelled: true, IsEmpty: false, Populate: null);
            }
        }

        // ---- 4. merge ----
        var conflictSlotKeys = choice == DraftConflictChoice.DiscardConflicting
            ? conflicts.Where(c => c.EntryKey == null).Select(c => c.SlotKey).ToHashSet(StringComparer.OrdinalIgnoreCase)
            : new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var conflictEntryKeys = choice == DraftConflictChoice.DiscardConflicting
            ? conflicts.Where(c => c.EntryKey != null).Select(c => c.EntryKey!).ToHashSet(StringComparer.Ordinal)
            : new HashSet<string>(StringComparer.Ordinal);

        var keptSlots = draftSlots.Where(d => !conflictSlotKeys.Contains(SlotKey(d))).ToList();
        var keptRemoved = removedSlots.Where(r => !conflictSlotKeys.Contains(SlotKey(r))).ToList();
        var keptEntries = draftEntries.Where(e => !conflictEntryKeys.Contains(ScheduleFilesCoordinator.EntryKey(e))).ToList();
        int discarded = totalDraftCount - keptSlots.Count - keptRemoved.Count - keptEntries.Count - (hadWorkbookDraft && draftSlots.Count + removedSlots.Count + draftEntries.Count == 0 ? 1 : 0);
        int keptCount = keptSlots.Count + keptRemoved.Count + keptEntries.Count;

        bool hasDraftsToMerge = keptCount > 0;
        if (hasDraftsToMerge) MergeDraftsInto(incoming, keptSlots, keptRemoved, keptEntries, currentDismissed);

        if (conflicts.Count == 0 && totalDraftCount > 0)
        {
            using (LoadingOverlay.Suspend())
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(ExcelOwnerWindow.TryCreate(),
                    Loc.T("schedule.drafts.preservedBody", totalDraftCount, targetDate.ToString("dd MMM yyyy")),
                    Loc.T("schedule.drafts.preservedTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        var baselineOverride = hasDraftsToMerge
            ? new DraftBaselineOverride(pureServerProjects, pureServerEntries,
                keptSlots.Select(SlotKey).Concat(keptRemoved.Select(SlotKey)).ToHashSet(StringComparer.OrdinalIgnoreCase))
            : null;

        string? status = keptCount > 0
            ? (discarded > 0
                ? Loc.T("schedule.drafts.statusMerged", keptCount, discarded)
                : Loc.T("schedule.drafts.statusPreserved", keptCount))
            : choice == DraftConflictChoice.DiscardConflicting && discarded > 0
                ? Loc.T("schedule.drafts.statusDiscarded", discarded)
                : null;

        bool keepWorkbookDraft = hadWorkbookDraft && (choice == DraftConflictChoice.KeepMine || keptCount > 0);
        bool isEmpty = incoming.Projects.Count == 0 && incoming.WorkerAttendance.Count == 0 && incoming.AttendanceEntries.Count == 0 &&
                       incoming.Preferences.Count == 0 && incoming.Teams.Count == 0;

        void Populate()
        {
            _pendingBaselineOverride = baselineOverride;
            try { PopulateWorksheet(incoming); }
            finally { _pendingBaselineOverride = null; }

            if (hasDraftsToMerge) _hasUnsavedRecordEdits = true;

            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                object? wbObj = xlApp.ActiveWorkbook;
                if (keepWorkbookDraft && wbObj != null)
                    WorkbookDraft.Save<ScheduleRecord>(wbObj, Events.ScheduleSyncDescriptor.ModuleName,
                        existingDraft?.ErrorCount ?? 0, existingDraft?.WarningCount ?? 0);
                else if (hadWorkbookDraft && choice == DraftConflictChoice.DiscardConflicting && keptCount == 0)
                    WorkbookDraft.Clear<ScheduleRecord>();
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ScheduleManager] Local draft refresh after load failed: {ex.Message}");
            }
            RecomputeDraftCountFromBoard();
        }

        return new ReconciledLoadResult(Cancelled: false, IsEmpty: isEmpty, Populate: Populate, PostLoadStatusMessage: status);
    }

    private static List<DraftConflict> FindConflicts(DateOnly date, ScheduleRecord incoming,
        IReadOnlyList<DailyProjectSchedule> draftSlots, IReadOnlyList<DailyProjectSchedule> removedSlots, IReadOnlyList<AttendanceEntry> draftEntries)
    {
        var conflicts = new List<DraftConflict>();
        var serverBase = _serverBaselineDate == date ? ByKey(_serverBaselineProjects) : null;
        var incomingByKey = ByKey(incoming.Projects);
        var draftByKey = ByKey(draftSlots);
        var removedKeys = removedSlots.Select(SlotKey).ToHashSet(StringComparer.OrdinalIgnoreCase);

        foreach (var d in draftSlots)
        {
            string key = SlotKey(d);
            incomingByKey.TryGetValue(key, out var inc);
            DailyProjectSchedule? baseSlot = null;
            serverBase?.TryGetValue(key, out baseSlot);

            if (baseSlot != null)
            {
                // (a) server modified / deleted a slot we both started from, and it differs from our edit.
                bool serverChanged = inc == null || SlotSignature(inc) != SlotSignature(baseSlot);
                if (serverChanged && (inc == null || SlotSignature(inc) != SlotSignature(d)))
                    conflicts.Add(new DraftConflict(Loc.T("schedule.drafts.kind.serverChanged"),
                        inc == null
                            ? Loc.T("schedule.drafts.detail.serverDeleted", DescribeSlot(d))
                            : Loc.T("schedule.drafts.detail.serverModified", DescribeSlot(d), DescribeSlot(inc)),
                        key, null));
            }
            else if (!_initialAutoStagedKeys.Contains(key) && inc != null && SlotSignature(inc) != SlotSignature(d))
            {
                // (b) user-added (or restored without baseline) slot; server now has a different schedule for it.
                conflicts.Add(new DraftConflict(Loc.T("schedule.drafts.kind.bothAdded"),
                    Loc.T("schedule.drafts.detail.serverModified", DescribeSlot(d), DescribeSlot(inc)), key, null));
            }

            // (c) a draft worker is also assigned (in the merged result) to another slot of the same band on the server.
            foreach (var w in d.Workers.Select(x => x.Trim()).Where(x => x.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                foreach (var s in incoming.Projects.Where(s => s.Shift == d.Shift && !IsBlankSlot(s)))
                {
                    string otherKey = SlotKey(s);
                    if (string.Equals(otherKey, key, StringComparison.OrdinalIgnoreCase) || removedKeys.Contains(otherKey)) continue;
                    // Our own draft of the other slot overrides the server copy: no collision when we moved the worker out.
                    if (draftByKey.TryGetValue(otherKey, out var mine)) continue;
                    if (!s.Workers.Contains(w, StringComparer.OrdinalIgnoreCase)) continue;
                    // Already there in the baseline we started from: a local duplicate (validation flags it), not a server change.
                    if (serverBase != null && serverBase.TryGetValue(otherKey, out var otherBase) &&
                        otherBase.Workers.Contains(w, StringComparer.OrdinalIgnoreCase)) continue;
                    conflicts.Add(new DraftConflict(Loc.T("schedule.drafts.kind.workerCollision"),
                        Loc.T("schedule.drafts.detail.workerCollision", w, DescribeSlot(d), DescribeSlot(s)), key, null));
                    break;
                }
            }
        }

        // (d) user dismissed a server slot that was modified on the server since the baseline.
        foreach (var r in removedSlots)
        {
            string key = SlotKey(r);
            if (!incomingByKey.TryGetValue(key, out var inc)) continue;
            DailyProjectSchedule? baseSlot = null;
            serverBase?.TryGetValue(key, out baseSlot);
            if (baseSlot != null && SlotSignature(inc) != SlotSignature(baseSlot))
                conflicts.Add(new DraftConflict(Loc.T("schedule.drafts.kind.dismissedChanged"),
                    Loc.T("schedule.drafts.detail.dismissedChanged", DescribeSlot(r), DescribeSlot(inc)), key, null));
        }

        // (e) modified / new attendance entry whose natural key has different fields on the server.
        if (draftEntries.Count > 0)
        {
            var serverByKey = new Dictionary<string, AttendanceEntry>(StringComparer.Ordinal);
            foreach (var e in incoming.AttendanceEntries.Where(e => e.StaffID > 0)) serverByKey.TryAdd(ScheduleFilesCoordinator.EntryKey(e), e);
            foreach (var e in draftEntries)
            {
                string ek = ScheduleFilesCoordinator.EntryKey(e);
                if (!serverByKey.TryGetValue(ek, out var server)) continue;
                string serverFp = EntryFingerprint(server);
                if (serverFp == EntryFingerprint(e)) continue;
                if (_serverBaselineEntryFps.TryGetValue(ek, out var baseFp) && baseFp == serverFp) continue;   // server unchanged: our edit wins
                conflicts.Add(new DraftConflict(Loc.T("schedule.drafts.kind.entryChanged"),
                    Loc.T("schedule.drafts.detail.entryChanged", Roster.NameOf(e.StaffID, e.StaffName), e.StaffID,
                        e.Date.ToString("dd MMM", CultureInfo.InvariantCulture), e.Time.ToString("HH:mm", CultureInfo.InvariantCulture), e.EntryType, e.Source),
                    string.Empty, ek));
            }
        }
        return conflicts;
    }

    /// <summary>Drafts win: kept slots replace / add, kept dismissals remove, kept entries replace by natural key.</summary>
    private static void MergeDraftsInto(ScheduleRecord incoming, IReadOnlyList<DailyProjectSchedule> keptSlots,
        IReadOnlyList<DailyProjectSchedule> keptRemoved, IReadOnlyList<AttendanceEntry> keptEntries, IReadOnlyList<string> currentDismissed)
    {
        var replaceKeys = keptSlots.Select(SlotKey).Concat(keptRemoved.Select(SlotKey)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var merged = incoming.Projects.Where(s => !replaceKeys.Contains(SlotKey(s))).Select(CloneSlot).ToList();

        // Workers moved into a kept draft slot leave every other slot of the same band (drafts win on collisions).
        foreach (var d in keptSlots)
        {
            var workers = d.Workers.Select(w => w.Trim()).Where(w => w.Length > 0).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var s in merged.Where(s => s.Shift == d.Shift))
                s.Workers.RemoveAll(w => workers.Contains(w.Trim()));
        }
        foreach (var d in keptSlots)
        {
            var clone = CloneSlot(d);
            clone.DailyScheduleDate = incoming.DailyScheduleDate;
            clone.SlotIndex = merged.Where(s => s.Shift == d.Shift).Select(s => s.SlotIndex + 1).DefaultIfEmpty(0).Max();
            merged.Add(clone);
        }
        incoming.Projects = ScheduleBoardMapper.MergeBoardSlots(
            merged.Where(s => !ScheduleBoardMapper.IsDutySlot(s)).ToList(),
            merged.Where(ScheduleBoardMapper.IsDutySlot).ToList());

        if (keptRemoved.Count > 0)
        {
            var dismissed = new HashSet<string>(incoming.DismissedProjects ?? new List<string>(), StringComparer.OrdinalIgnoreCase);
            foreach (var p in currentDismissed) dismissed.Add(p);
            foreach (var r in keptRemoved)
            {
                string pid = NormalizePid(r.ProjectID);
                if (pid.Length > 0) dismissed.Add(pid);
            }
            incoming.DismissedProjects = dismissed.OrderBy(p => p, StringComparer.OrdinalIgnoreCase).ToList();
        }

        if (keptEntries.Count > 0)
        {
            var keptKeys = keptEntries.Select(ScheduleFilesCoordinator.EntryKey).ToHashSet(StringComparer.Ordinal);
            incoming.AttendanceEntries = incoming.AttendanceEntries
                .Where(e => !keptKeys.Contains(ScheduleFilesCoordinator.EntryKey(e)))
                .Concat(keptEntries)
                .ToList();
        }
    }
}

// =========================================================================
// DRAFT CONFLICT DIALOG
// =========================================================================
internal sealed class ScheduleDraftConflictDialog : Form
{
    internal SheetMapper.DraftConflictChoice Choice { get; private set; } = SheetMapper.DraftConflictChoice.Cancel;

    public ScheduleDraftConflictDialog(DateOnly date, int totalDrafts, int keptAutomatically, IReadOnlyList<(string Kind, string Detail)> conflicts)
    {
        Text = Loc.T("schedule.drafts.conflictTitle", date.ToString("dd MMM yyyy"));
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(640, 420);
        MinimumSize = new Size(520, 340);
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        Font = new Font("Segoe UI", 9f);

        var header = new Label
        {
            Dock = DockStyle.Top,
            AutoSize = false,
            Height = 76,
            Padding = new Padding(12, 10, 12, 4),
            Text = Loc.T("schedule.drafts.conflictBody", totalDrafts, conflicts.Count, keptAutomatically)
        };

        var list = new ListView
        {
            Dock = DockStyle.Fill,
            View = View.Details,
            FullRowSelect = true,
            HeaderStyle = ColumnHeaderStyle.Nonclickable,
            GridLines = true
        };
        list.Columns.Add(Loc.T("schedule.drafts.colKind"), 170);
        list.Columns.Add(Loc.T("schedule.drafts.colDetail"), 440);
        foreach (var (kind, detail) in conflicts)
        {
            var item = new ListViewItem(kind) { ToolTipText = detail };
            item.SubItems.Add(detail);
            list.Items.Add(item);
        }
        list.ShowItemToolTips = true;
        list.Resize += (_, _) => { if (list.Columns.Count == 2) list.Columns[1].Width = Math.Max(200, list.ClientSize.Width - list.Columns[0].Width - 4); };

        var keep = new Button { Text = Loc.T("schedule.drafts.btnKeep"), AutoSize = true, Padding = new Padding(6, 2, 6, 2) };
        var discard = new Button { Text = Loc.T("schedule.drafts.btnDiscardConflicts"), AutoSize = true, Padding = new Padding(6, 2, 6, 2) };
        var cancel = new Button { Text = Loc.T("schedule.drafts.btnCancel"), AutoSize = true, Padding = new Padding(6, 2, 6, 2), DialogResult = DialogResult.Cancel };
        keep.Click += (_, _) => { Choice = SheetMapper.DraftConflictChoice.KeepMine; DialogResult = DialogResult.OK; };
        discard.Click += (_, _) => { Choice = SheetMapper.DraftConflictChoice.DiscardConflicting; DialogResult = DialogResult.OK; };
        cancel.Click += (_, _) => { Choice = SheetMapper.DraftConflictChoice.Cancel; };

        var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Height = 48, Padding = new Padding(8) };
        bar.Controls.Add(cancel);
        bar.Controls.Add(discard);
        bar.Controls.Add(keep);

        Controls.Add(list);
        Controls.Add(header);
        Controls.Add(bar);
        AcceptButton = keep;
        CancelButton = cancel;
    }
}
