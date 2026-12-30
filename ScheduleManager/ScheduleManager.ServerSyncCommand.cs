namespace SKSB_App.ScheduleManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.ThumbprintSync;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.Storage;

internal static class ServerSyncCommands
{
    private const string Module = "ScheduleManager";

    // =========================================================================
    // 1. SAVE (delta-only, optimistic concurrency, single PostgreSQL transaction)
    // =========================================================================
    /// <summary>
    /// Non-interactive save (startup pending upload / contracts without conflict checks). Without baselines every
    /// reference row is upserted and the board is written; with baselines only changed rows are written, overwriting the server.
    /// </summary>
    internal static bool SaveScheduleSilent(ScheduleRecord schedule, out string errorMessage) =>
        SaveScheduleWithDelta(schedule, forceOverwrite: true, out errorMessage, out _);

    /// <summary>
    /// Delta save: only reference rows that differ from the last server load are written (never hard-deleted); the
    /// date-scoped board / settings / daily attendance are written only when they changed. Modified rows and the
    /// board are checked against their server <c>updated_at</c>; on conflict nothing is saved and
    /// <paramref name="conflicts"/> lists the affected rows.
    /// </summary>
    internal static bool SaveScheduleWithDelta(ScheduleRecord schedule, bool forceOverwrite, out string errorMessage, out IReadOnlyList<ConcurrencyConflict>? conflicts)
    {
        return ServerSyncHelper.ExecuteDeltaSave(Module, "SaveScheduleWithDelta", out errorMessage, out conflicts, setError =>
        {
            DateOnly date = schedule.DailyScheduleDate;
            bool hasDateBaseline = _baselineDate == date && _baselineBoardFingerprint != null;
            bool boardChanged = !hasDateBaseline ||
                                !string.Equals(_baselineBoardFingerprint, BoardFingerprint(schedule), StringComparison.Ordinal);

            var payload = new ScheduleDeltaPayload
            {
                Schedule = schedule,
                HasDateBaseline = hasDateBaseline,
                BoardOrAttendanceChanged = boardChanged,
                ExpectedBoardMaxUpdatedAt = hasDateBaseline ? _baselineBoardMaxUpdatedAt : null,
                Preferences = PrefBaseline.Diff(schedule.Preferences.Where(p => p.StaffID > 0), p => p.StaffID, PrefFingerprint),
                Teams = TeamBaseline.Diff(schedule.Teams.Where(t => !string.IsNullOrWhiteSpace(t.TeamName)), TeamKey, TeamFingerprint),
                Skills = SkillBaseline.Diff((schedule.Skills ?? new List<ScheduleSkillRecord>()).Where(s => !string.IsNullOrWhiteSpace(s.SkillName)), SkillKey, SkillFingerprint),
                ProjectSkillRequirements = ProjSkillReqBaseline.Diff(
                    (schedule.ProjectSkillRequirements ?? new List<ProjectSkillRequirement>()).Where(r => r.ProjectType != ProjectType.None),
                    r => r.ProjectType, ProjSkillReqFingerprint)
            };
            bool boardWritten = !payload.HasDateBaseline || payload.BoardOrAttendanceChanged || forceOverwrite;

            AppLogger.Info(
                $"[{Module}.SaveScheduleWithDelta] {date:yyyy-MM-dd} force={forceOverwrite}: dateBaseline={hasDateBaseline}, boardChanged={boardChanged}, " +
                $"slots={schedule.Projects.Count}, attendances={schedule.WorkerAttendance.Count}, entries={schedule.AttendanceEntries.Count}, " +
                $"prefs={schedule.Preferences.Count}, teams={schedule.Teams.Count}, skills={schedule.Skills?.Count ?? 0}, projSkillReqs={schedule.ProjectSkillRequirements?.Count ?? 0}");

            // 1. PostgreSQL: single transaction, rolled back on any conflict.
            int draftsCreated;
            using (PostgreSqlService.UseAuditSource("Schedule Manager"))
                draftsCreated = ServerDispatcher.PersistScheduleDelta(payload, forceOverwrite);
            if (draftsCreated > 0)
            {
                // New iJob codes replaced DISPATCH:* placeholders: reload project_master on next roster access.
                Roster.Invalidate();
                AppLogger.Info($"[{Module}.SaveScheduleWithDelta] {draftsCreated} Daily Dispatch placeholder(s) promoted to iJob project(s).");
            }

            // 2. Local offline snapshot (only after the server commit succeeded).
            OfflineSnapshot.Save(schedule, writeToDatabase: false);

            // 3. Move the baselines to what was just written (only the written rows / board, so concurrent server
            //    edits to rows this workbook never touched are still detected on the next save).
            RefreshBaselinesAfterSave(payload, boardWritten);
            UpdateHolidayCacheFromSave(schedule);
            if (boardWritten) PayrollExporter.QueueAutoSyncMonth(date.Year, date.Month);
            if (boardWritten && date == DateOnly.FromDateTime(DateTime.Today))
            {
                try { NotificationsRepository.EvaluateScheduleMissingNotification(force: true); } catch { }
            }
            return true;
        });
    }

    private static void RefreshBaselinesAfterSave(ScheduleDeltaPayload payload, bool boardWritten)
    {
        try
        {
            var db = new PostgreSqlService();

            static List<T> Written<T>(TableDelta<T> d) =>
                d.Added.Concat(d.Modified.Select(m => m.Record)).Concat(d.FallbackUpsert).ToList();

            // key (normalised exactly like the baseline key) -> server updated_at
            Dictionary<string, DateTime?> UpdatedAtByKey(string sql, object param, string keyColumn)
            {
                var map = new Dictionary<string, DateTime?>(StringComparer.Ordinal);
                foreach (var row in db.Query<dynamic>(sql, param))
                {
                    var r = (IDictionary<string, object>)row;
                    string key = RowDelta.NormUpperKey(Convert.ToString(r[keyColumn], CultureInfo.InvariantCulture));
                    map[key] = RowDelta.ToUtcDateTime(r["updated_at"]);
                }
                return map;
            }

            var prefs = Written(payload.Preferences);
            if (prefs.Count > 0)
            {
                var ts = UpdatedAtByKey("SELECT staff_id, updated_at FROM worker_preferences WHERE staff_id = ANY(@Ids);",
                    new { Ids = prefs.Select(p => p.StaffID).Distinct().ToArray() }, "staff_id");
                foreach (var p in prefs)
                    if (ts.TryGetValue(p.StaffID.ToString(CultureInfo.InvariantCulture), out DateTime? u)) PrefBaseline.UpsertEntry(p.StaffID, PrefFingerprint(p), u);
            }

            var teams = Written(payload.Teams);
            if (teams.Count > 0)
            {
                var ts = UpdatedAtByKey("SELECT team_name, updated_at FROM teams_master WHERE UPPER(TRIM(team_name)) = ANY(@Keys);",
                    new { Keys = teams.Select(TeamKey).Distinct().ToArray() }, "team_name");
                foreach (var t in teams)
                    if (ts.TryGetValue(TeamKey(t), out DateTime? u)) TeamBaseline.UpsertEntry(TeamKey(t), TeamFingerprint(t), u);
            }

            var skills = Written(payload.Skills);
            if (skills.Count > 0)
            {
                var ts = UpdatedAtByKey("SELECT skill_name, updated_at FROM lookup_schedule_skills WHERE UPPER(TRIM(skill_name)) = ANY(@Keys);",
                    new { Keys = skills.Select(SkillKey).Distinct().ToArray() }, "skill_name");
                foreach (var s in skills)
                    if (ts.TryGetValue(SkillKey(s), out DateTime? u)) SkillBaseline.UpsertEntry(SkillKey(s), SkillFingerprint(s), u);
            }

            var reqs = Written(payload.ProjectSkillRequirements);
            if (reqs.Count > 0)
            {
                var ts = UpdatedAtByKey("SELECT project_type, updated_at FROM project_skill_requirements WHERE project_type = ANY(@Keys);",
                    new { Keys = reqs.Select(r => r.ProjectType.ToString()).Distinct().ToArray() }, "project_type");
                foreach (var r in reqs)
                    if (ts.TryGetValue(r.ProjectType.ToString().ToUpperInvariant(), out DateTime? u)) ProjSkillReqBaseline.UpsertEntry(r.ProjectType, ProjSkillReqFingerprint(r), u);
            }

            if (boardWritten)
            {
                var schedule = payload.Schedule;
                _baselineDate = schedule.DailyScheduleDate;
                _baselineBoardFingerprint = BoardFingerprint(schedule);
                _baselineBoardMaxUpdatedAt = QueryBoardMaxUpdatedAt(db, schedule.DailyScheduleDate);
                schedule.BoardServerUpdatedAt = _baselineBoardMaxUpdatedAt;
            }
        }
        catch (Exception ex)
        {
            // The save itself committed: a stale baseline only costs an extra (harmless) concurrency check next time.
            AppLogger.Warn($"[{Module}] Post-save baseline refresh failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 1b. DELTA BASELINES & FINGERPRINTS
    // =========================================================================
    // Rows as last loaded from (or saved to) the server; diffing the sheet against them yields the delta to save.
    private static readonly TableBaseline<long> PrefBaseline = new();
    private static readonly TableBaseline<string> TeamBaseline = new();
    private static readonly TableBaseline<string> SkillBaseline = new();
    private static readonly TableBaseline<ProjectType> ProjSkillReqBaseline = new();

    // Date-scoped board / settings / daily attendance baseline (one working date at a time).
    private static DateOnly? _baselineDate;
    private static string? _baselineBoardFingerprint;
    private static DateTime? _baselineBoardMaxUpdatedAt;

    // Fingerprint invariant: NormTime (whole seconds, not RowDelta's "HH:mm") and NormList stay local so board and
    // reference fingerprints remain bit-for-bit identical to the baselines captured before the RowDelta refactor.
    private static string NormList(IEnumerable<string>? items, bool upper = false) =>
        string.Join(",", (items ?? Enumerable.Empty<string>())
            .Where(s => !string.IsNullOrWhiteSpace(s))
            .Select(s => upper ? s.Trim().ToUpperInvariant() : s.Trim()));

    /// <summary>Whole seconds (Excel serial times carry floating-point noise).</summary>
    private static string NormTime(TimeOnly? t) =>
        t.HasValue ? ((long)Math.Round(t.Value.ToTimeSpan().TotalSeconds)).ToString(CultureInfo.InvariantCulture) : string.Empty;

    private static string TeamKey(TeamRecord t) => RowDelta.NormUpperKey(t.TeamName);
    private static string SkillKey(ScheduleSkillRecord s) => RowDelta.NormUpperKey(s.SkillName);

    private static string PrefFingerprint(WorkerPreference p) => RowDelta.JoinFields(
        p.StaffID.ToString(CultureInfo.InvariantCulture),
        NormList(p.Team),
        RowDelta.Norm(p.PrimarySkill),
        NormList(p.OtherSkills),
        NormList(p.BlacklistedSkills),
        p.PreferredVehicleType.ToString(),
        RowDelta.NormUpperKey(p.DedicatedVehiclePlate),
        Math.Max(0, p.MaxDaysPerWeek).ToString(CultureInfo.InvariantCulture),
        p.RestDayPreference.ToString(),
        StoreStaging.NormalizeHomeStore(p.HomeStore));

    private static string TeamFingerprint(TeamRecord t) => RowDelta.JoinFields(
        RowDelta.Norm(t.TeamName),
        t.TeamLeaderStaffID.ToString(CultureInfo.InvariantCulture),
        NormList(t.DefaultVehicles, upper: true),
        (t.TeamColour ?? string.Empty).Trim().ToUpperInvariant(),
        string.Join(",", (t.MemberStaffIDs ?? new List<long>()).Where(i => i > 0).Distinct().OrderBy(i => i)));

    private static string SkillFingerprint(ScheduleSkillRecord s) => RowDelta.JoinFields(
        RowDelta.Norm(s.SkillName),
        RowDelta.Norm(s.DisplayIcon));

    private static string ProjSkillReqFingerprint(ProjectSkillRequirement r) => RowDelta.JoinFields(
        r.ProjectType.ToString(),
        NormList(r.Skills),
        string.Join(",", (r.Vehicles ?? new List<VehicleType>()).Where(v => v != VehicleType.None).Distinct().Select(v => v.ToString())));

    /// <summary>
    /// Fingerprint of everything written for one working date: settings, persisted board slots (same filter as the
    /// dispatcher) and daily attendance rows. Derived / display-only fields (project names, staff names, ProjectsDone,
    /// Total Flattened Hours, Next Day Start Time) are excluded.
    /// </summary>
    private static string BoardFingerprint(ScheduleRecord s)
    {
        var parts = new List<string>
        {
            s.DailyScheduleDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            NormTime(s.DayStartTime), NormTime(s.LateCutOffTime), NormTime(s.OTStartTime)
        };

        foreach (var p in s.Projects
                     .Where(p => p.SlotIndex >= 0 &&
                                 !(DailyDispatchTokens.IsPlaceholder(p.ProjectID) && p.Workers.Count == 0 && !Roster.IsDutyPlaceholder(p.ProjectID)) &&
                                 (p.Workers.Count > 0 || p.Vehicles.Count > 0 || p.PremixHoles > 0
                                  || p.ActualStartTime.HasValue || p.ActualEndTime.HasValue))
                     .OrderBy(p => p.Shift.ToString(), StringComparer.Ordinal).ThenBy(p => p.SlotIndex))
        {
            parts.Add(string.Join("|",
                p.Shift.ToString(), p.SlotIndex.ToString(CultureInfo.InvariantCulture),
                RowDelta.NormUpperKey(p.ProjectID), Math.Max(0, p.PremixHoles).ToString(CultureInfo.InvariantCulture),
                NormList(p.Workers), NormList(p.Vehicles, upper: true), RowDelta.Norm(p.Remarks),
                NormTime(p.ActualStartTime), NormTime(p.ActualEndTime),
                p.TeamLeaderStaffID is > 0 ? p.TeamLeaderStaffID.Value.ToString(CultureInfo.InvariantCulture) : string.Empty,
                RowDelta.NormUpperKey(p.RefProjectID)));
        }

        foreach (var a in s.WorkerAttendance.Where(a => a.StaffID > 0).OrderBy(a => a.StaffID))
        {
            parts.Add(string.Join("|",
                a.StaffID.ToString(CultureInfo.InvariantCulture), a.AttendanceStatus.ToString(),
                NormTime(a.ClockInTime), NormTime(a.ClockOutTime), RowDelta.Norm(a.ProjectCheckIns), RowDelta.Norm(a.PlannedProjects),
                RowDelta.Norm(a.RegularShift), RowDelta.Norm(a.AdditionalShifts), RowDelta.Norm(a.OTHours), RowDelta.Norm(a.AdditionalOTHours),
                a.IsAllocated ? "1" : "0"));
        }

        parts.Add("dismissed:" + NormList(s.DismissedProjects ?? new List<string>(), upper: true));

        return string.Join(RowDelta.FieldSeparator, parts);
    }

    private static DateTime? QueryBoardMaxUpdatedAt(PostgreSqlService db, DateOnly date) =>
        RowDelta.ToUtcDateTime(db.Query<DateTime?>(ServerDispatcher.SqlScheduleBoardMaxUpdatedAt, new { ScheduleDate = date.ToDateTime(TimeOnly.MinValue) })
            .FirstOrDefault());

    // =========================================================================
    // 1c. CONCURRENCY CONFLICT RESOLUTION ("Keep Server Values")
    // =========================================================================
    /// <summary>
    /// After the pane wrote the server's values into the conflicting cells, re-reads ONLY the conflicting reference
    /// rows and moves their baselines to the server's fingerprint + <c>updated_at</c>. A board conflict re-fetches the
    /// date and re-renders the board + Daily Attendances (never the AttendanceEntriesTable) from the server copy.
    /// Runs on the Excel macro thread (the pane wraps the action).
    /// </summary>
    internal static void AcceptServerConflictBaselines(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        ServerSyncHelper.RefreshConflictBaselines(Module, conflicts, db =>
        {
            string[] reqKeys = RowDelta.ConflictKeysFor(conflicts, "project_skill_requirements");
            var boardDates = RowDelta.ConflictKeysFor(conflicts, "daily_project_schedules")
                .Select(k => DateOnly.TryParseExact(k, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d) ? (DateOnly?)d : null)
                .Where(d => d.HasValue).Select(d => d!.Value).Distinct().ToList();

            int prefCount = RowDelta.RefreshByIds(db, conflicts, "worker_preferences", "staff_id",
                PrefBaseline, MapPreference, p => p.StaffID, PrefFingerprint, p => p.ServerUpdatedAt);

            int teamCount = RowDelta.RefreshByStringKeys(db, conflicts, "teams_master",
                "SELECT * FROM teams_master WHERE UPPER(TRIM(team_name)) = ANY(@Keys);", upperCaseKeys: true,
                TeamBaseline, MapTeam, TeamKey, TeamFingerprint, t => t.ServerUpdatedAt);

            int skillCount = RowDelta.RefreshByStringKeys(db, conflicts, "lookup_schedule_skills",
                "SELECT skill_name, display_icon, updated_at FROM lookup_schedule_skills WHERE UPPER(TRIM(skill_name)) = ANY(@Keys);", upperCaseKeys: true,
                SkillBaseline, MapSkill, SkillKey, SkillFingerprint, s => s.ServerUpdatedAt);

            int refreshed = prefCount + teamCount + skillCount;

            refreshed += RowDelta.RefreshByQuery(db, reqKeys,
                "SELECT project_type, required_skills, required_vehicles, updated_at FROM project_skill_requirements WHERE project_type = ANY(@Keys);",
                ProjSkillReqBaseline, (Func<dynamic, ProjectSkillRequirement?>)(r => MapProjectSkillRequirement(r)), req => req.ProjectType, ProjSkillReqFingerprint, req => req.ServerUpdatedAt);

            foreach (var date in boardDates)
            {
                // Reference baselines are NOT re-captured here: the Preference sheet is not repopulated, so its
                // untouched rows must keep their original baselines.
                var fresh = BuildFromServer(db, date, captureReferenceBaselines: false);
                Hydrate(fresh);
                SheetMapper.RefreshAfterSave(fresh);
                refreshed++;
            }

            AppLogger.Info($"[{Module}] Keep Server Values: refreshed {refreshed} conflict baseline(s) " +
                $"(prefs {prefCount}, teams {teamCount}, skills {skillCount}, projSkillReqs {reqKeys.Length}, board dates {boardDates.Count}).");
        });
    }

    // =========================================================================
    // 2. FETCH ONE WORKING DATE WITH OFFLINE FALLBACK
    // =========================================================================
    /// <param name="refreshPayrollCalendar">
    /// True on startup / "Load from System": re-reads the SQL Payroll public holiday calendar (otherwise the session
    /// cache is reused). Leaves are always read for <paramref name="date"/> only.
    /// </param>
    internal static ScheduleRecord FetchSchedule(DateOnly date, bool refreshPayrollCalendar = false)
    {
        // Startup / "Load from System": pull new terminal punches into attendance_entries BEFORE BuildFromServer reads them.
        if (refreshPayrollCalendar) SyncThumbprintTerminalBestEffort();
        var record = FetchScheduleCore(date);
        ApplyPayrollCalendar(record, refreshPayrollCalendar);
        return record;
    }

    // =========================================================================
    // 2a. BUNDLED THUMBPRINT TERMINAL SYNC (best effort, never fails Load)
    // =========================================================================
    private const int TerminalProbeTimeoutMs = 1200;

    /// <summary>Fast TCP reachability probe so off-LAN / powered-off terminals never stall Load.</summary>
    private static bool IsTerminalReachable(string ip, int port, int timeoutMs)
    {
        try
        {
            using var client = new System.Net.Sockets.TcpClient();
            var connect = client.ConnectAsync(ip, port);
            return connect.Wait(timeoutMs) && client.Connected;
        }
        catch { return false; }
    }

    /// <summary>
    /// Online + editable only: pulls every punch from the thumbprint terminal and inserts the new ones into
    /// attendance_entries. Any failure is logged as a warning and Load continues with the stored entries.
    /// </summary>
    internal static void SyncThumbprintTerminalBestEffort()
    {
        if (!ServerEnvironment.IsOnline || SKSB_App.Core.Integration.Auth.AuthContext.IsCurrentWorkbookReadOnly) return;
        try
        {
            if (!IsTerminalReachable(DeviceSyncManager.DefaultIp, DeviceSyncManager.DefaultPort, TerminalProbeTimeoutMs))
            {
                AppLogger.Info($"[{Module}] Thumbprint terminal {DeviceSyncManager.DefaultIp}:{DeviceSyncManager.DefaultPort} unreachable; Load continues without terminal sync.");
                return;
            }

            string? addinDir = null;
            try { addinDir = Path.GetDirectoryName(ExcelDnaUtil.XllPath); } catch { }
            try { SKSB_App.Core.RuntimeUI.Progress.LoadingOverlay.Report(Loc.T("schedule.syncTerminal.statusSyncing", DeviceSyncManager.DefaultIp)); } catch { }

            var punches = Task.Run(() => DeviceSyncManager.FetchPunchesAsync(since: null, addinDirectory: addinDir)).GetAwaiter().GetResult();
            if (punches.Count == 0) return;

            var knownStaffIds = Roster.AttendanceStaff.Select(s => s.Id).ToHashSet();
            DateOnly firstDate = DateOnly.FromDateTime(punches.Min(p => p.Timestamp));
            var dayStarts = FetchDayStartTimesSince(firstDate.AddDays(-1));
            TimeOnly DayStartFor(DateOnly d) => dayStarts.TryGetValue(d, out var t) ? t : DeviceSyncManager.DefaultDayStartTime;
            var existing = FetchThumbprintEntriesSince(firstDate.AddDays(-1));

            var (newEntries, duplicates, unknown) = DeviceSyncManager.BuildEntries(punches, existing, id => knownStaffIds.Contains(id), DayStartFor);
            int saved = newEntries.Count > 0 ? ServerDispatcher.InsertAttendanceEntries(newEntries) : 0;
            int exported = 0;
            if (saved > 0)
            {
                try
                {
                    var affectedDates = newEntries.Select(e => DeviceSyncManager.WorkingDate(e.Date, e.Time, DayStartFor)).Distinct().ToList();
                    var allThumbprint = existing.Concat(newEntries).ToList();
                    using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(15));
                    exported = Task.Run(() => ThumbprintProofExporter.ExportAndAttachAsync(allThumbprint, affectedDates, DayStartFor, cts.Token)).GetAwaiter().GetResult();
                }
                catch (Exception pex)
                {
                    AppLogger.Warn($"[{Module}] Thumbprint proof export skipped: {pex.Message}");
                }
            }
            AppLogger.Info($"[{Module}] Terminal sync on Load: {punches.Count} punch(es), {saved} new saved, {duplicates} duplicate(s), {unknown} unknown/other, {exported} proof PDF(s) uploaded.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Terminal sync on Load skipped: {ex.Message}");
        }
    }

    private static ScheduleRecord FetchScheduleCore(DateOnly date)
    {
        var record = ServerSyncHelper.FetchWithOfflineFallback<ScheduleRecord>(
            $"{Module}.Fetch schedule {date:yyyy-MM-dd}",
            db => BuildFromServer(db, date),
            debugFormatter: r =>
                $"  date={r.DailyScheduleDate:yyyy-MM-dd} slots={r.Projects.Count} attendances={r.WorkerAttendance.Count} " +
                $"entries={r.AttendanceEntries.Count} prefs={r.Preferences.Count} teams={r.Teams.Count}");

        if (record == null) return new ScheduleRecord { DailyScheduleDate = date };

        // The local snapshot holds whichever date was fetched last: keep the reference tables and all-time attendance entries, drop foreign-date rows.
        if (record.DailyScheduleDate != date)
        {
            AppLogger.Warn($"[{Module}] Offline snapshot is for {record.DailyScheduleDate:yyyy-MM-dd}; showing {date:yyyy-MM-dd} without date-scoped rows.");
            record = new ScheduleRecord { DailyScheduleDate = date, AttendanceEntries = record.AttendanceEntries, Preferences = record.Preferences, Teams = record.Teams, Skills = record.Skills, ProjectSkillRequirements = record.ProjectSkillRequirements, DailyDispatchRules = record.DailyDispatchRules, PublicHolidays = record.PublicHolidays };
        }

        // Offline Mode only: Online Mode already got LicensedSkills from staff_vehicle_licenses / staff_skill_licenses
        // in BuildFromServer. Licence validity is date-effective: re-derived for every date the board is moved to.
        if (ServerEnvironment.IsOffline)
        {
            DeriveLicensedSkills(record.Preferences, date);
            BoardContext.SetSkillLicenseTypes(LoadOfflineSkillLicenseTypes());
        }
        BoardContext.SetSkills(record.Skills);
        BoardContext.SetProjectSkillRequirements(record.ProjectSkillRequirements);
        Hydrate(record);
        return record;
    }

    // =========================================================================
    // 2b. SQL PAYROLL CALENDAR (public holidays + date-scoped leaves)
    // =========================================================================
    // Public holidays: SQL Payroll LV_CALENDAR_DAYS (DAYTYPE = 2), cached once per session (refreshed on Load from
    // System) and mirrored into PostgreSQL public_holidays. Leaves: SQL Payroll LV_APP for the loaded date only,
    // mirrored into staff_leaves. When SQL Payroll is unreachable both fall back to the PostgreSQL mirror.
    private static readonly object _calendarSync = new();
    private static Dictionary<DateOnly, string>? _holidaysByDate;
    private static bool _holidayAdvisoryShown;
    private static string? _pendingHolidayAdvisory;

    /// <summary>Sets <see cref="ScheduleRecord.IsHoliday"/> / <see cref="ScheduleRecord.HolidayDescription"/> / <see cref="ScheduleRecord.Leaves"/>.</summary>
    private static void ApplyPayrollCalendar(ScheduleRecord record, bool refreshHolidays)
    {
        DateOnly date = record.DailyScheduleDate;
        try
        {
            EnsurePublicHolidays(force: refreshHolidays);

            Dictionary<DateOnly, string>? holidays;
            lock (_calendarSync) holidays = _holidaysByDate;
            if (holidays != null)
            {
                record.IsHoliday = holidays.TryGetValue(date, out string? description);
                record.HolidayDescription = record.IsHoliday ? (description ?? string.Empty) : string.Empty;

                if (ServerEnvironment.IsOnline)
                {
                    try { ServerDispatcher.UpdateScheduleHolidayFlag(date, record.IsHoliday); }
                    catch (Exception ex) { AppLogger.Warn($"[{Module}] daily_schedule_settings.is_holiday update failed: {ex.Message}"); }
                }
            }
            // holidays == null: neither SQL Payroll nor PostgreSQL answered -> keep the offline snapshot's values.

            var leaves = FetchLeavesForDate(date);
            if (leaves != null) record.Leaves = leaves;
            foreach (var l in record.Leaves) l.MappedStatus = PayrollLeaveMapper.MapLeaveType(l.LeaveType);

            AppLogger.Info($"[{Module}] Payroll calendar {date:yyyy-MM-dd}: holiday={record.IsHoliday}" +
                $"{(record.IsHoliday ? $" ({record.HolidayDescription})" : string.Empty)}, leaves={record.Leaves.Count}.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Applying SQL Payroll calendar for {date:yyyy-MM-dd} failed: {ex.Message}");
        }
    }

    /// <summary>Loads the public holiday cache (SQL Payroll first, PostgreSQL mirror second) when empty or forced.</summary>
    private static void EnsurePublicHolidays(bool force)
    {
        lock (_calendarSync)
        {
            if (!force && _holidaysByDate != null) return;
        }

        // Online Mode only, like the Staff Manager payroll sync (respects ServerEnvironment.SimulateOffline).
        if (!ServerEnvironment.IsOnline) return;

        // PostgreSQL public_holidays is the single source of truth (EnsureScheduleSchema seeds 2025-2027 once).
        var map = QueryHolidaysFromDb();
        if (map == null) return;

        lock (_calendarSync) _holidaysByDate = map;

        int year = DateTime.Today.Year;
        if (!map.Keys.Any(d => d.Year == year))
        {
            string advisory = Loc.T("schedule.calendar.noHolidaysBody", year);
            AppLogger.Warn($"[{Module}] public_holidays has 0 public holidays for {year}.");
            lock (_calendarSync)
            {
                if (!_holidayAdvisoryShown) _pendingHolidayAdvisory = advisory;
            }
        }
    }

    /// <summary>Rebuilds the holiday cache from the saved Public Holidays sheet and re-applies the flag for the loaded date.</summary>
    private static void UpdateHolidayCacheFromSave(ScheduleRecord schedule)
    {
        if (!schedule.HasPublicHolidaysSheet) return;
        var map = new Dictionary<DateOnly, string>();
        foreach (var h in schedule.PublicHolidays)
            if (h.HolidayDate.Year > 2000) map[h.HolidayDate] = (h.Description ?? string.Empty).Trim();
        lock (_calendarSync) _holidaysByDate = map;
        schedule.IsHoliday = map.TryGetValue(schedule.DailyScheduleDate, out string? desc);
        schedule.HolidayDescription = schedule.IsHoliday ? (desc ?? string.Empty) : string.Empty;
    }

    private static Dictionary<DateOnly, string>? QueryHolidaysFromDb()
    {
        try
        {
            ServerDispatcher.EnsureScheduleSchema();
            var map = new Dictionary<DateOnly, string>();
            foreach (var r in new PostgreSqlService().Query<dynamic>("SELECT holiday_date, COALESCE(description, '') AS description FROM public_holidays;"))
            {
                DateOnly? d = Date(r.holiday_date);
                if (d.HasValue) map[d.Value] = Text(r.description).Trim();
            }
            return map;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] public_holidays query failed: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Approved leave days on <paramref name="date"/> from PostgreSQL staff_leaves (single source of truth, maintained
    /// by StaffManager). SQL Payroll LV_APP is never queried or mirrored here. Null when the query failed (the caller
    /// keeps the offline snapshot's leaves).
    /// </summary>
    private static List<StaffLeaveEntry>? FetchLeavesForDate(DateOnly date)
    {
        if (!ServerEnvironment.IsOnline) return null;

        const string selectSql =
            "SELECT COALESCE(payroll_dockey, leave_id) AS doc_key, staff_id, leave_date, leave_type, leave_day, COALESCE(description, '') AS description " +
            "FROM staff_leaves WHERE leave_date <= @D AND COALESCE(leave_end_date, leave_date) >= @D";
        const string orderSql = " ORDER BY staff_id, COALESCE(payroll_dockey, leave_id);";

        try
        {
            ServerDispatcher.EnsureScheduleSchema();
            var db = new PostgreSqlService();
            var param = new { D = date.ToDateTime(TimeOnly.MinValue) };
            IEnumerable<dynamic> rows;
            try
            {
                rows = db.Query<dynamic>(selectSql + " AND COALESCE(status, 'Approved') = 'Approved'" + orderSql, param);
            }
            catch (Exception ex) when (IsUndefinedColumn(ex))
            {
                // staff_leaves.status not yet added (StaffManager has not run its DDL): treat every leave as Approved.
                AppLogger.Warn($"[{Module}] staff_leaves.status missing; reading all leaves for {date:yyyy-MM-dd}.");
                rows = db.Query<dynamic>(selectSql + orderSql, param);
            }

            var cached = new List<StaffLeaveEntry>();
            foreach (var r in rows)
            {
                string type = Text(r.leave_type).Trim();
                cached.Add(new StaffLeaveEntry
                {
                    DocKey = r.doc_key != null ? Convert.ToInt64(r.doc_key) : 0,
                    StaffID = Convert.ToInt64(r.staff_id),
                    LeaveDate = date,
                    LeaveType = type,
                    LeaveDay = ServerSyncHelper.Dec(r.leave_day),
                    Description = Text(r.description).Trim(),
                    MappedStatus = PayrollLeaveMapper.MapLeaveType(type)
                });
            }
            return cached;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] staff_leaves query for {date:yyyy-MM-dd} failed: {ex.Message}");
            return null;
        }
    }

    private static bool IsUndefinedColumn(Exception ex)
    {
        for (Exception? e = ex; e != null; e = e.InnerException)
            if (e is Npgsql.PostgresException pg && pg.SqlState == "42703") return true;
        return false;
    }

    /// <summary>
    /// After-load hook (macro thread, Excel state already restored): shows the "no public holidays this year"
    /// advisory once per session. Informational only; the loaded schedule is unaffected.
    /// </summary>
    internal static void ShowPendingHolidayAdvisory()
    {
        string? advisory;
        lock (_calendarSync)
        {
            advisory = _pendingHolidayAdvisory;
            _pendingHolidayAdvisory = null;
            if (advisory != null) _holidayAdvisoryShown = true;
        }
        if (advisory == null) return;

        try
        {
            // Modal dialog exception (CLAUDE.md Rule 5.2): Excel must repaint & respond while the dialog is open.
            SheetOperations.UnfreezeForModal();

            string advisoryTitle = Loc.T("schedule.calendar.advisoryTitle", Loc.ModuleDisplayName(Module));
            IWin32Window? owner = ExcelOwnerWindow.TryCreate();
            if (owner != null) MessageBox.Show(owner, advisory, advisoryTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else MessageBox.Show(advisory, advisoryTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Holiday advisory failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Fills the [JsonIgnore] display columns (staff names, team leader, project label) so a record is complete the
    /// moment it is loaded - from the server or from an offline snapshot - without waiting for the rule engine.
    /// Names resolve for former field workers too, so past dates keep their attendance names.
    /// </summary>
    internal static void Hydrate(ScheduleRecord record)
    {
        foreach (var e in record.AttendanceEntries) e.StaffName = Roster.NameOf(e.StaffID, e.StaffName);
        foreach (var a in record.WorkerAttendance) a.StaffName = Roster.NameOf(a.StaffID, a.StaffName);
        foreach (var p in record.Preferences) p.StaffName = Roster.NameOf(p.StaffID, p.StaffName);
        foreach (var w in record.WorkConfirmations)
        {
            w.StaffName = Roster.NameOf(w.StaffID, w.StaffName);
            if (w.ReplacedByStaffID is > 0) w.ReplacedByStaffName = Roster.NameOf(w.ReplacedByStaffID.Value, w.ReplacedByStaffName);
        }
        foreach (var t in record.Teams)
        {
            if (t.TeamLeaderStaffID > 0) t.TeamLeader = Roster.NameOf(t.TeamLeaderStaffID, t.TeamLeader);
            t.Members = t.MemberStaffIDs.Select(id => Roster.NameOf(id, string.Empty)).Where(n => !string.IsNullOrWhiteSpace(n)).ToList();
        }
        // project_master carries no project name, so the label is the project code itself.
        foreach (var slot in record.Projects)
            slot.ProjectName = Roster.FindProject(slot.ProjectID)?.Id ?? slot.ProjectName;
    }

    /// <param name="captureReferenceBaselines">
    /// False when only the board is re-rendered (Keep Server Values): the reference-table baselines must then keep
    /// matching the Preference sheet, which is not repopulated.
    /// </param>
    private static ScheduleRecord BuildFromServer(PostgreSqlService db, DateOnly date, bool captureReferenceBaselines = true)
    {
        try { ServerDispatcher.EnsureScheduleSchema(); }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Schedule schema bootstrap skipped: {ex.Message}"); }

        DateTime d = date.ToDateTime(TimeOnly.MinValue);
        var record = new ScheduleRecord { DailyScheduleDate = date };

        // Per-date attendance parameters; no row => ScheduleRecord defaults (06:00 / 10:30 / 18:00).
        // The next date's Day Start Time is the exclusive end boundary of this working day.
        DateTime dNext = date.AddDays(1).ToDateTime(TimeOnly.MinValue);
        foreach (var r in db.Query<dynamic>(
            "SELECT * FROM daily_schedule_settings WHERE schedule_date IN (@D, @DNext);",
            new { D = d, DNext = dNext }))
        {
            DateOnly rowDate = DateOnly.FromDateTime(Convert.ToDateTime(r.schedule_date));
            if (rowDate == date)
            {
                record.DayStartTime = Time(r.day_start_time) ?? record.DayStartTime;
                record.LateCutOffTime = Time(r.late_cut_off_time) ?? record.LateCutOffTime;
                record.OTStartTime = Time(r.ot_start_time) ?? record.OTStartTime;
                record.DismissedProjects = Arr(ServerSyncHelper.Col((object)r, "dismissed_projects"));
            }
            else if (rowDate == date.AddDays(1))
            {
                record.NextDayStartTime = Time(r.day_start_time) ?? record.NextDayStartTime;
            }
        }

        foreach (var r in db.Query<dynamic>("SELECT * FROM daily_project_schedules WHERE schedule_date = @D ORDER BY shift, slot_index;", new { D = d }))
        {
            object? leaderRaw = ServerSyncHelper.Col((object)r, "team_leader_staff_id");
            object? refRaw = ServerSyncHelper.Col((object)r, "ref_project_id");
            record.Projects.Add(new DailyProjectSchedule
            {
                DailyScheduleDate = date,
                Shift = Parse(r.shift, Shifts.Morning),
                SlotIndex = Convert.ToInt32(r.slot_index),
                ProjectID = Text(r.project_id),
                PremixHoles = Convert.ToInt32(r.premix_holes),
                Workers = Arr(r.workers),
                Vehicles = Arr(r.vehicles),
                Remarks = Text(r.remarks),
                ActualStartTime = Time((object?)r.actual_start_time),
                ActualEndTime = Time((object?)r.actual_end_time),
                TeamLeaderStaffID = leaderRaw is null or DBNull ? null : Convert.ToInt64(leaderRaw),
                RefProjectID = refRaw is null or DBNull ? string.Empty : Convert.ToString(refRaw)!.Trim().ToUpperInvariant()
            });
        }

        // Windowed load [date-7, date+1] (overnight shifts + 1 week context); older history stays on the server untouched
        // (SaveSchedule upserts only ModifiedAttendanceEntries). Every date switch re-fetches via FetchSchedule.
        // Review state comes from review_status / review_reason / reviewed_by / reviewed_at (legacy is_approved retired).
        const string sqlEntries = @"
        SELECT entry_id, entry_date, entry_time, staff_id, project_id, entry_type, source, override_reason,
               review_status, review_reason, reviewed_by, reviewed_at,
               whatsapp_picture, proof_metadata::text AS proof_metadata, checkin_location
        FROM attendance_entries
        WHERE entry_date >= @EntryStart AND entry_date <= @EntryEnd
        ORDER BY entry_date, entry_time, entry_id;";
        var entryWindow = new
        {
            EntryStart = date.AddDays(-7).ToDateTime(TimeOnly.MinValue),
            EntryEnd = date.AddDays(1).ToDateTime(TimeOnly.MinValue)
        };
        List<dynamic> entryRows = db.Query<dynamic>(sqlEntries, entryWindow).ToList();
        foreach (var r in entryRows)
        {
            string? proofJson = ((IDictionary<string, object>)r).TryGetValue("proof_metadata", out var pm) && pm != null
                ? pm.ToString() : null;
            var entrySource = Parse(r.source, AttendanceSource.Manual);
            record.AttendanceEntries.Add(new AttendanceEntry
            {
                EntryId = Convert.ToInt64(r.entry_id),
                Date = DateOnly.FromDateTime(Convert.ToDateTime(r.entry_date)),
                Time = Time(r.entry_time) ?? TimeOnly.MinValue,
                StaffID = Convert.ToInt64(r.staff_id),
                ProjectID = AttendanceRollupService.NormalizeProjectId(Text(r.project_id)),
                EntryType = Parse(r.entry_type, AttendanceEntryType.CheckIn),
                Source = entrySource,
                CheckInLocation = AttendanceEntry.ResolveDisplayLocation(entrySource, Text(ServerSyncHelper.Col((object)r, "checkin_location")), proofJson),
                OverrideReason = Text(r.override_reason),
                ReviewStatus = ReadReviewStatus((object)r),
                ReviewReason = Text(ServerSyncHelper.Col((object)r, "review_reason")),
                ReviewedBy = Text(ServerSyncHelper.Col((object)r, "reviewed_by")),
                ReviewedAt = ReadReviewedAt((object)r),
                WhatsAppPicture = Text(r.whatsapp_picture),
                ProofMetadataJson = proofJson
            });
        }

        foreach (var r in db.Query<dynamic>("SELECT * FROM daily_attendances WHERE schedule_date = @D ORDER BY staff_id;", new { D = d }))
        {
            record.WorkerAttendance.Add(new DailyWorkerAttendance
            {
                DailyScheduleDate = date,
                StaffID = Convert.ToInt64(r.staff_id),
                AttendanceStatus = Parse(r.attendance_status, AttendanceStatus.Absence),
                ClockInTime = Time(r.clock_in_time),
                ClockOutTime = Time(r.clock_out_time),
                ProjectCheckIns = Text(r.project_check_ins),
                PlannedProjects = Text(ServerSyncHelper.Col((object)r, "planned_projects")),
                ProjectsDone = Arr(r.projects_done),
                RegularShift = ServerSyncHelper.Dec(r.regular_shift),
                AdditionalShifts = ServerSyncHelper.Dec(r.additional_shifts),
                OTHours = ServerSyncHelper.Dec(r.ot_hours),
                AdditionalOTHours = ServerSyncHelper.Dec(r.additional_ot_hours),
                TotalFlattenedHours = ServerSyncHelper.Dec(r.total_flattened_hours),
                IsAllocated = (bool)r.is_allocated
            });
        }

        // Board concurrency token + baseline for this date (fingerprint taken from the rows just loaded).
        record.BoardServerUpdatedAt = QueryBoardMaxUpdatedAt(db, date);
        _baselineDate = date;
        _baselineBoardFingerprint = BoardFingerprint(record);
        _baselineBoardMaxUpdatedAt = record.BoardServerUpdatedAt;

        foreach (var r in db.Query<dynamic>("SELECT * FROM worker_preferences ORDER BY staff_id;"))
            record.Preferences.Add(MapPreference(r));

        foreach (var r in db.Query<dynamic>("SELECT * FROM teams_master ORDER BY team_name;"))
            record.Teams.Add(MapTeam(r));

        // Preference[SkillsTable] (source 3 of the unified skill list).
        foreach (var r in db.Query<dynamic>("SELECT skill_name, display_icon, updated_at FROM lookup_schedule_skills ORDER BY skill_name;"))
            record.Skills.Add(MapSkill(r));
        BoardContext.SetSkillLicenseTypes(QuerySkillLicenseTypes(db));
        BoardContext.SetSkills(record.Skills);

        foreach (var r in db.Query<dynamic>("SELECT project_type, required_skills, required_vehicles, updated_at FROM project_skill_requirements ORDER BY project_type;"))
        {
            ProjectSkillRequirement? req = MapProjectSkillRequirement(r);
            if (req != null) record.ProjectSkillRequirements.Add(req);
        }
        BoardContext.SetProjectSkillRequirements(record.ProjectSkillRequirements);

        // Daily Dispatch templates (optional "Daily Dispatch" sheet).
        try
        {
            foreach (var r in db.Query<dynamic>(
                "SELECT dispatch_order, company_id, company_name, category, shift, default_team, active, dispatch_type, updated_at FROM daily_dispatch_templates ORDER BY dispatch_order, company_name;"))
            {
                object? cid = r.company_id;
                record.DailyDispatchRules.Add(new DailyDispatchRule
                {
                    DispatchOrder = Convert.ToInt32(r.dispatch_order),
                    CompanyID = cid is null or DBNull ? 0 : Convert.ToInt64(cid),
                    CompanyName = Text(r.company_name).Trim(),
                    Category = string.Equals(Text(r.dispatch_type).Trim(), "Duty", StringComparison.OrdinalIgnoreCase)
                        ? DailyDispatchCategory.Duty
                        : Parse(r.category, DailyDispatchCategory.iJob),
                    Shift = Parse(r.shift, Shifts.Morning),
                    DefaultTeam = Text(r.default_team).Trim(),
                    Active = (bool)r.active,
                    ServerUpdatedAt = RowDelta.ToUtcDateTime((object?)r.updated_at)
                });
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] daily_dispatch_templates load skipped: {ex.Message}"); }

        // Daily work confirmations for this date (read-only; optional "WorkConfirmationsTable").
        try
        {
            foreach (var r in db.Query<dynamic>("SELECT * FROM public.daily_work_confirmations WHERE schedule_date = @D ORDER BY staff_id;", new { D = d }))
            {
                DateOnly? cd = Date(r.schedule_date);
                if (!cd.HasValue) continue;
                record.WorkConfirmations.Add(new DailyWorkConfirmation
                {
                    ScheduleDate = cd.Value,
                    StaffID = (long)r.staff_id,
                    Status = Enum.TryParse<WorkConfirmStatus>((string)Text(r.status).Trim(), true, out WorkConfirmStatus st) ? st : WorkConfirmStatus.Pending,
                    PromptedAt = r.prompted_at is DateTime pa ? pa : null,
                    RespondedAt = r.responded_at is DateTime ra ? ra : null,
                    ReplacedByStaffID = r.replaced_by_staff_id is long rb ? rb : null,
                    EditorNotifiedAt = r.editor_notified_at is DateTime en ? en : null
                });
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] daily_work_confirmations load skipped: {ex.Message}"); }

        // Public holidays (optional "Public Holidays" sheet).
        try
        {
            foreach (var r in db.Query<dynamic>("SELECT holiday_date, COALESCE(description, '') AS description FROM public_holidays ORDER BY holiday_date;"))
            {
                DateOnly? hd = Date(r.holiday_date);
                if (hd.HasValue) record.PublicHolidays.Add(new PublicHolidayRecord { HolidayDate = hd.Value, Description = Text(r.description).Trim() });
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] public_holidays load skipped: {ex.Message}"); }

        // Worker Team column is derived from TeamTable (Teams sheet) leader / members.
        if (record.Teams.Any(t => t.MemberStaffIDs.Count > 0 || t.TeamLeaderStaffID > 0))
            SheetMapper.DerivePreferenceTeams(record.Preferences, record.Teams);

        // Only reached when the server answered: an empty result is an authoritative (empty) baseline.
        if (captureReferenceBaselines)
        {
            PrefBaseline.Capture(record.Preferences.Where(p => p.StaffID > 0), p => p.StaffID, PrefFingerprint, p => p.ServerUpdatedAt);
            TeamBaseline.Capture(record.Teams.Where(t => !string.IsNullOrWhiteSpace(t.TeamName)), TeamKey, TeamFingerprint, t => t.ServerUpdatedAt);
            SkillBaseline.Capture(record.Skills.Where(s => !string.IsNullOrWhiteSpace(s.SkillName)), SkillKey, SkillFingerprint, s => s.ServerUpdatedAt);
            ProjSkillReqBaseline.Capture(record.ProjectSkillRequirements, r => r.ProjectType, ProjSkillReqFingerprint, r => r.ServerUpdatedAt);
        }

        // Licensed skills are derived from StaffManager data, never stored with the preference.
        var vehicleLicenses = QueryVehicleLicenses(db);
        var skillLicenses = QuerySkillLicenses(db);
        BoardContext.SetLicenses(vehicleLicenses, skillLicenses);
        ApplyLicensedSkills(record.Preferences, vehicleLicenses, skillLicenses, date);

        return record;
    }

    private static List<VehicleLicense> QueryVehicleLicenses(PostgreSqlService db) =>
        db.Query<dynamic>("SELECT staff_id, vehicle_license_class, renew_date, expiry_date, status FROM staff_vehicle_licenses;")
            .Select(r => new VehicleLicense
            {
                StaffID = Convert.ToInt64(r.staff_id),
                VehicleLicenseClass = Parse(r.vehicle_license_class, VehicleLicenseClass.None),
                RenewDate = DateOnly.FromDateTime(Convert.ToDateTime(r.renew_date)),
                ExpiryDate = DateOnly.FromDateTime(Convert.ToDateTime(r.expiry_date)),
                VehicleLicenseStatus = Parse(r.status, VehicleLicenseStatus.Invalid)
            }).ToList();

    private static List<SkillLicense> QuerySkillLicenses(PostgreSqlService db) =>
        db.Query<dynamic>("SELECT staff_id, skill_license_type, renew_date, expiry_date, status FROM staff_skill_licenses;")
            .Select(r => new SkillLicense
            {
                StaffID = Convert.ToInt64(r.staff_id),
                SkillLicenseType = Text(r.skill_license_type),
                RenewDate = DateOnly.FromDateTime(Convert.ToDateTime(r.renew_date)),
                ExpiryDate = DateOnly.FromDateTime(Convert.ToDateTime(r.expiry_date)),
                SkillLicenseStatus = Parse(r.status, SkillLicenseStatus.Invalid)
            }).ToList();

    /// <summary>StaffManager's skill licence types (source 1), tolerating a database without the display_icon column.</summary>
    private static List<SkillLicenseType> QuerySkillLicenseTypes(PostgreSqlService db)
    {
        try
        {
            return ServerSyncHelper.QuerySkillLicenseTypes(db)
                .Where(t => !string.IsNullOrWhiteSpace(t.SkillLicenseName))
                .ToList();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Skill licence types unavailable: {ex.Message}");
            return new List<SkillLicenseType>();
        }
    }

    private static List<SkillLicenseType> LoadOfflineSkillLicenseTypes()
    {
        try { return OfflineSnapshot.Load<List<SkillLicenseType>>() ?? new List<SkillLicenseType>(); }
        catch { return new List<SkillLicenseType>(); }
    }

    // =========================================================================
    // 3. LICENSED SKILL DERIVATION (StaffManager licences -> WorkerPreference.LicensedSkills)
    // =========================================================================
    /// <summary>Offline path: re-derives LicensedSkills from the local StaffRecord snapshot.</summary>
    private static void DeriveLicensedSkills(List<WorkerPreference> prefs, DateOnly scheduleDate)
    {
        var (veh, skl) = LoadOfflineLicenses();
        BoardContext.SetLicenses(veh, skl);
        if (prefs.Count == 0) return;

        ApplyLicensedSkills(prefs, veh, skl, scheduleDate);
    }

    private static (List<VehicleLicense> Vehicle, List<SkillLicense> Skill) LoadOfflineLicenses()
    {
        var staff = OfflineSnapshot.Load<List<StaffRecord>>();
        if (staff == null || staff.Count == 0) return (new List<VehicleLicense>(), new List<SkillLicense>());

        return (
            staff.SelectMany(s => s.VehicleLicenses.Select(l => { if (l.StaffID == 0) l.StaffID = s.StaffID; return l; })).ToList(),
            staff.SelectMany(s => s.SkillLicenses.Select(l => { if (l.StaffID == 0) l.StaffID = s.StaffID; return l; })).ToList());
    }

    /// <summary>Makes sure the licence cache is populated (server when online, local snapshot otherwise).</summary>
    internal static void EnsureLicensesLoaded()
    {
        if (BoardContext.HasLicensesLoaded)
        {
            if (BoardContext.SkillLicenseTypes.Count == 0)
            {
                if (ServerEnvironment.IsOnline)
                {
                    try { BoardContext.SetSkillLicenseTypes(QuerySkillLicenseTypes(new PostgreSqlService())); }
                    catch (Exception ex) { AppLogger.Warn($"[{Module}] Skill licence types load failed: {ex.Message}"); }
                }
                else BoardContext.SetSkillLicenseTypes(LoadOfflineSkillLicenseTypes());
            }
            return;
        }
        if (ServerEnvironment.IsOnline)
        {
            try
            {
                var db = new PostgreSqlService();
                BoardContext.SetLicenses(QueryVehicleLicenses(db), QuerySkillLicenses(db));
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{Module}] Licence cache load failed: {ex.Message}");
            }
        }
        else
        {
            var (veh, skl) = LoadOfflineLicenses();
            BoardContext.SetLicenses(veh, skl);
        }
    }

    /// <summary>
    /// A licence counts for <c>scheduleDate</c> when it is not Suspended and RenewDate &lt;= scheduleDate &lt;= ExpiryDate
    /// (so a licence that has since expired still counts for past dates, and a future renewal does not apply early).
    /// Any qualifying vehicle licence class grants its role skill (<see cref="SkillCatalog.RoleSkillFor"/>, falling back
    /// to "Driver"); a valid skill licence grants its type name.
    /// </summary>
    internal static void ApplyLicensedSkills(
        IEnumerable<WorkerPreference> prefs,
        IEnumerable<VehicleLicense> vehicleLicenses,
        IEnumerable<SkillLicense> skillLicenses,
        DateOnly scheduleDate)
    {
        var skillsByStaff = BuildLicensedSkillsMap(vehicleLicenses, skillLicenses, scheduleDate);
        foreach (var p in prefs)
            p.LicensedSkills = skillsByStaff.TryGetValue(p.StaffID, out var s) ? s : new List<string>();
    }

    /// <summary>Single source of truth: staffId -> licensed skills valid on <paramref name="scheduleDate"/>.</summary>
    internal static Dictionary<long, List<string>> BuildLicensedSkillsMap(
        IEnumerable<VehicleLicense> vehicleLicenses,
        IEnumerable<SkillLicense> skillLicenses,
        DateOnly scheduleDate)
    {
        var skillsByStaff = new Dictionary<long, List<string>>();

        void Add(long staffId, string skill)
        {
            if (!skillsByStaff.TryGetValue(staffId, out var list)) skillsByStaff[staffId] = list = new List<string>();
            if (!list.Contains(skill, StringComparer.OrdinalIgnoreCase)) list.Add(skill);
        }

        foreach (var l in vehicleLicenses.Where(l => l.VehicleLicenseStatus != VehicleLicenseStatus.Suspended && l.RenewDate <= scheduleDate && scheduleDate <= l.ExpiryDate && l.VehicleLicenseClass != VehicleLicenseClass.None))
            Add(l.StaffID, SkillCatalog.RoleSkillFor(l.VehicleLicenseClass) ?? SkillCatalog.Driver);
        foreach (var l in skillLicenses.Where(l => l.SkillLicenseStatus != SkillLicenseStatus.Suspended && l.RenewDate <= scheduleDate && scheduleDate <= l.ExpiryDate && !string.IsNullOrWhiteSpace(l.SkillLicenseType)))
            Add(l.StaffID, l.SkillLicenseType.Trim());

        return skillsByStaff;
    }

    // =========================================================================
    // 4. LOOKUP LISTS FOR THE 'Data' SHEET
    // =========================================================================
    /// <summary>
    /// StaffIDList/StaffNameList offer strictly the Worker, Office and Admin staff employed on <paramref name="date"/>
    /// (resigned / not-yet-joined excluded; Daily Attendances / Attendance Entries);
    /// AllFieldStaffIDList/AllFieldStaffNameList include every field worker (Office / Admin excluded), resigned included (Preference / Teams).
    /// </summary>
    internal static void SyncLookupLists(DateOnly date)
    {
        Roster.Invalidate();
        SyncStaffLookupLists(date, synchronous: false);
        SyncOtherLookupLists();
    }

    internal static void SyncStaffLookupLists(DateOnly date, bool synchronous = false)
    {
        // StaffIDList and StaffNameList stay index-aligned (Staff ID <-> Staff Name sync).
        var staff = Roster.ActiveAttendanceOn(date)
            .Where(s => s.Id > 0 && s.ShortName.Length > 0)
            .OrderBy(s => s.Id).ToList();
        // AllFieldStaff* lists include resigned workers but never Office / Admin (used by the Preference sheet).
        var allStaff = Roster.Staff
            .Where(s => s.Id > 0 && s.ShortName.Length > 0)
            .OrderBy(s => s.Id).ToList();
        if (staff.Count > 0 || allStaff.Count > 0)
        {
            DataList.SyncAlignedLists(new Dictionary<string, IEnumerable<string>>
            {
                ["StaffIDList"] = staff.Select(s => s.Id.ToString()).ToList(),
                ["StaffNameList"] = staff.Select(s => s.ShortName).ToList(),
                ["AllFieldStaffIDList"] = allStaff.Select(s => s.Id.ToString()).ToList(),
                ["AllFieldStaffNameList"] = allStaff.Select(s => s.ShortName).ToList(),
            }, synchronous);
        }
    }

    private static void SyncOtherLookupLists()
    {
        // VehiclePlateList and VehiclePlateTypeList stay index-aligned ("PLATE — Type" dropdown labels).
        DataList.SyncVehiclePlateLists(Roster.Vehicles.Select(v => (v.Plate, v.Type == VehicleType.None ? string.Empty : v.Type.ToString())));

        var projects = Roster.Projects.Select(p => p.Id).Where(p => p.Length > 0).Distinct().ToList();
        if (!projects.Contains(AttendanceRollupService.OfficeProjectName, StringComparer.OrdinalIgnoreCase))
            projects.Add(AttendanceRollupService.OfficeProjectName);
        DataList.SyncValues("ProjectIDList", projects);

        // Emoji palette behind SkillsTable[Display Icon].
        DataList.SyncValues("DisplayIconList", SkillCatalog.DisplayIcons);

        // Unified skill list: SkillsTable + SkillLicenseTypesTable + VehicleLicenseClass role skills.
        if (BoardContext.SkillLicenseTypes.Count == 0)
        {
            if (ServerEnvironment.IsOnline)
            {
                try { BoardContext.SetSkillLicenseTypes(QuerySkillLicenseTypes(new PostgreSqlService())); }
                catch (Exception ex) { AppLogger.Warn($"[{Module}] Skill licence types fetch skipped: {ex.Message}"); }
            }
            else
            {
                BoardContext.SetSkillLicenseTypes(LoadOfflineSkillLicenseTypes());
            }
        }
        SyncSkillList();
    }

    /// <summary>
    /// Pushes <see cref="BoardContext.AllConfiguredSkills"/> into the 'Data' sheet's StaffSkillList and
    /// <see cref="BoardContext.UnlicensedSkills"/> (no licensed skills) into OtherSkillList.
    /// </summary>
    internal static void SyncSkillList()
    {
        var allSkills = BoardContext.AllConfiguredSkills();
        if (allSkills.Count > 0) DataList.SyncValues("StaffSkillList", allSkills);
        var unlicensedSkills = BoardContext.UnlicensedSkills();
        if (unlicensedSkills.Count > 0) DataList.SyncValues("OtherSkillList", unlicensedSkills);
    }

    /// <summary>All stored Thumbprint entries from <paramref name="minDate"/> onwards (used to dedupe terminal punches).</summary>
    internal static List<AttendanceEntry> FetchThumbprintEntriesSince(DateOnly minDate)
    {
        ServerDispatcher.EnsureScheduleSchema();
        var db = new PostgreSqlService();
        const string sql = @"
        SELECT * FROM attendance_entries
        WHERE source = 'Thumbprint' AND entry_date >= @MinDate
        ORDER BY entry_date, entry_time, entry_id;";
        var list = new List<AttendanceEntry>();
        foreach (var r in db.Query<dynamic>(sql, new { MinDate = minDate.ToDateTime(TimeOnly.MinValue) }))
        {
            list.Add(new AttendanceEntry
            {
                EntryId = Convert.ToInt64(r.entry_id),
                Date = DateOnly.FromDateTime(Convert.ToDateTime(r.entry_date)),
                Time = Time(r.entry_time) ?? TimeOnly.MinValue,
                StaffID = Convert.ToInt64(r.staff_id),
                ProjectID = AttendanceRollupService.NormalizeProjectId(Text(r.project_id)),
                EntryType = Parse(r.entry_type, AttendanceEntryType.CheckIn),
                Source = Parse(r.source, AttendanceSource.Manual),
                OverrideReason = Text(r.override_reason),
                ReviewStatus = ReadReviewStatus((object)r),
                ReviewReason = Text(ServerSyncHelper.Col((object)r, "review_reason")),
                ReviewedBy = Text(ServerSyncHelper.Col((object)r, "reviewed_by")),
                ReviewedAt = ReadReviewedAt((object)r),
                WhatsAppPicture = Text(r.whatsapp_picture)
            });
        }
        return list;
    }

    /// <summary><c>review_status</c> when present and parseable, else <see cref="ReviewStatus.Approved"/>.</summary>
    private static ReviewStatus ReadReviewStatus(object row) =>
        Enum.TryParse<ReviewStatus>(ServerSyncHelper.ColumnText(row, "review_status").Trim(), true, out var rs) ? rs : ReviewStatus.Approved;

    private static DateTime? ReadReviewedAt(object row) => ServerSyncHelper.Col(row, "reviewed_at") switch
    {
        DateTime dt => dt,
        DateTimeOffset dto => dto.LocalDateTime,
        _ => null
    };

    /// <summary>
    /// Day Start Time stored for <paramref name="date"/> (online only); no row, offline or error =>
    /// <see cref="BoardContext.DefaultDayStartTime"/>.
    /// </summary>
    internal static TimeOnly FetchDayStartTime(DateOnly date)
    {
        if (!ServerEnvironment.IsOnline) return BoardContext.DefaultDayStartTime;
        try
        {
            ServerDispatcher.EnsureScheduleSchema();
            var db = new PostgreSqlService();
            foreach (var r in db.Query<dynamic>(
                "SELECT day_start_time FROM daily_schedule_settings WHERE schedule_date = @D;",
                new { D = date.ToDateTime(TimeOnly.MinValue) }))
            {
                TimeOnly? t = Time(r.day_start_time);
                if (t.HasValue) return t.Value;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Day Start Time for {date:yyyy-MM-dd} unavailable: {ex.Message}");
        }
        return BoardContext.DefaultDayStartTime;
    }

    /// <summary>Every stored Day Start Time from <paramref name="minDate"/> onwards (dates without a row are absent).</summary>
    internal static Dictionary<DateOnly, TimeOnly> FetchDayStartTimesSince(DateOnly minDate)
    {
        var result = new Dictionary<DateOnly, TimeOnly>();
        try
        {
            ServerDispatcher.EnsureScheduleSchema();
            var db = new PostgreSqlService();
            foreach (var r in db.Query<dynamic>(
                "SELECT schedule_date, day_start_time FROM daily_schedule_settings WHERE schedule_date >= @MinDate;",
                new { MinDate = minDate.ToDateTime(TimeOnly.MinValue) }))
            {
                TimeOnly? t = Time(r.day_start_time);
                DateOnly rowDate = DateOnly.FromDateTime(Convert.ToDateTime(r.schedule_date));
                if (t.HasValue) result[rowDate] = t.Value;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Day Start Times since {minDate:yyyy-MM-dd} unavailable: {ex.Message}");
        }
        return result;
    }

    // =========================================================================
    // 5. REFERENCE ROW MAPPERS (shared by the load and the conflict re-query)
    // =========================================================================
    private static string ReadHomeStore(dynamic r)
    {
        try
        {
            if (r is IDictionary<string, object> d && d.TryGetValue("home_store", out var v) && v is not null and not DBNull)
                return StoreStaging.NormalizeHomeStore(Convert.ToString(v, CultureInfo.InvariantCulture));
        }
        catch { /* column missing / unreadable: default below */ }
        return StoreStaging.HomeStoreAuto;
    }

    private static WorkerPreference MapPreference(dynamic r) => new()
    {
        StaffID = Convert.ToInt64(r.staff_id),
        Team = Arr(r.team),
        PrimarySkill = Text(r.primary_skill),
        OtherSkills = Arr(r.other_skills),
        BlacklistedSkills = Arr(r.blacklisted_skills),
        PreferredVehicleType = Parse(r.preferred_vehicle_type, VehicleType.None),
        DedicatedVehiclePlate = Text(r.dedicated_vehicle_plate),
        MaxDaysPerWeek = Convert.ToInt32(r.max_days_per_week),
        RestDayPreference = Parse(r.rest_day_preference, Days.None),
        HomeStore = ReadHomeStore(r),
        ServerUpdatedAt = RowDelta.ToUtcDateTime((object?)r.updated_at)
    };

    private static TeamRecord MapTeam(dynamic r)
    {
        object? leader = r.team_leader_staff_id;
        return new TeamRecord
        {
            TeamName = Text(r.team_name),
            TeamLeaderStaffID = leader != null ? Convert.ToInt64(leader) : 0,
            DefaultVehicles = Arr(r.default_vehicles),
            TeamColour = (ServerSyncHelper.Col((object)r, "team_colour")?.ToString() ?? string.Empty).Trim().ToUpperInvariant(),
            MemberStaffIDs = ServerSyncHelper.Col((object)r, "member_staff_ids") is System.Collections.IEnumerable ids and not string
                ? ids.Cast<object?>().Where(o => o != null && o is not DBNull).Select(o => Convert.ToInt64(o)).Where(i => i > 0).Distinct().OrderBy(i => i).ToList()
                : new List<long>(),
            ServerUpdatedAt = RowDelta.ToUtcDateTime((object?)r.updated_at)
        };
    }

    private static ScheduleSkillRecord MapSkill(dynamic r) => new()
    {
        SkillName = Text(r.skill_name),
        DisplayIcon = Text(r.display_icon),
        ServerUpdatedAt = RowDelta.ToUtcDateTime((object?)r.updated_at)
    };

    /// <summary>Null for an unknown / <c>None</c> project type.</summary>
    private static ProjectSkillRequirement? MapProjectSkillRequirement(dynamic r)
    {
        ProjectType pt = Parse((object?)r.project_type, ProjectType.None);
        if (pt == ProjectType.None) return null;
        return new ProjectSkillRequirement
        {
            ProjectType = pt,
            Skills = Arr((object?)r.required_skills),
            Vehicles = Arr((object?)r.required_vehicles)
                .Select(v => Parse(v, VehicleType.None))
                .Where(v => v != VehicleType.None)
                .Distinct()
                .ToList(),
            ServerUpdatedAt = RowDelta.ToUtcDateTime((object?)r.updated_at)
        };
    }

    // =========================================================================
    // 6. DYNAMIC ROW HELPERS
    // =========================================================================
    private static string Text(object? v) => v?.ToString() ?? string.Empty;

    private static List<string> Arr(object? v) => v switch
    {
        string[] a => a.ToList(),
        IEnumerable<string> e => e.ToList(),
        _ => new List<string>()
    };

    private static DateOnly? Date(object? v) => v switch
    {
        DateOnly d => d,
        DateTime dt => DateOnly.FromDateTime(dt),
        _ => DateOnly.TryParse(v?.ToString(), out var parsed) ? parsed : null
    };

    private static TimeOnly? Time(object? v) => v switch
    {
        TimeSpan ts => TimeOnly.FromTimeSpan(ts),
        TimeOnly t => t,
        DateTime dt => TimeOnly.FromDateTime(dt),
        _ => null
    };

    private static TEnum Parse<TEnum>(object? v, TEnum fallback) where TEnum : struct, Enum =>
        Enum.TryParse<TEnum>(v?.ToString(), true, out var parsed) ? parsed : fallback;
}
