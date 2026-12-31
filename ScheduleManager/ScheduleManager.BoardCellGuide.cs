namespace SKSB_App.ScheduleManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.Types;

/// <summary>
/// Cell's Details (Guide pane) provider for the Daily Schedule Board (Project / Duty Schedule sheets).
/// Board cells live outside any ListObject, so this plugs into <see cref="CellContextInspector"/>'s outside-table hook.
/// Macro thread only; the returned snapshot is pure managed data (no COM references).
/// </summary>
internal static class ScheduleBoardCellGuide
{
    private const string ProviderKey = "ScheduleBoard";
    private const string AttendanceSheet = "Daily Attendances";
    private const string EntriesSheet = "Attendance Entries";

    internal static void Register() => CellContextInspector.RegisterOutsideTableProvider(ProviderKey, TryInspect);
    internal static void Unregister() => CellContextInspector.UnregisterOutsideTableProvider(ProviderKey);

    // Shared tag helpers (all text via Loc.Tip; tone enums unchanged).
    private static ProvenanceTag ReadOnlyTag() => new(Loc.Tip("guide.board.tag.readonly"), ProvenanceTagTone.Locked);
    private static ProvenanceTag DerivedTag() => new(Loc.Tip("guide.board.tag.derived"), ProvenanceTagTone.Derived);
    private static ProvenanceTag DropdownTag() => new(Loc.Tip("guide.board.tag.dropdown"), ProvenanceTagTone.Manual);
    private static ProvenanceTag AutoAddedTag() => new(Loc.Tip("guide.board.tag.autoadded"), ProvenanceTagTone.Auto, Loc.Tip("guide.board.tag.autoadded.tip"));

    private static CellGuideSnapshot? TryInspect(dynamic sheet, dynamic cell, CellGuideSnapshot snap)
    {
        object wsObj = (object)sheet;
        int row = 0, col = 0;
        try { row = Convert.ToInt32(cell.Row); } catch { }
        try { col = Convert.ToInt32(cell.Column); } catch { }
        if (row <= 0 || col <= 0) return null;

        if (!ScheduleBoardMapper.IsBoardSheet(wsObj))
            return TryInspectSettings(sheet, row, col, snap);

        bool isDuty = ScheduleBoardMapper.IsDutyBoardSheet(wsObj);
        string board = Loc.Tip(isDuty ? "guide.board.name.duty" : "guide.board.name.project");

        Action<string, string, string, string> Fill = (column, title, body, rule) =>
        {
            snap.Zone = CellZone.Data;
            snap.TableName = Loc.Tip(isDuty ? "guide.board.table.duty" : "guide.board.table.project");
            snap.ColumnHeader = column;
            snap.WorkflowGuidanceTitle = title;
            snap.WorkflowGuidanceBody = body;
            snap.ProvenanceRuleLine = rule;
        };

        // ---- A2 / B2 ----
        if (row == 2 && col == 1)
        {
            Fill(Loc.Tip("guide.board.date.header"), Loc.Tip("guide.board.date.title"),
                Loc.Tip("guide.board.date.body", board), Loc.Tip("guide.board.date.rule"));
            snap.HasDropdown = true;
            snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.manual"), ProvenanceTagTone.Manual, Loc.Tip("guide.board.tag.manual.tip")));
            AddJump(snap, Loc.Tip("guide.board.jump.attendancebydate"), AttendanceSheet, ScheduleManager.SheetMapper.MasterTableName, null);
            return snap;
        }
        if (row == 2 && col == 2)
        {
            Fill(Loc.Tip("guide.board.dow.header"), Loc.Tip("guide.board.dow.title"), Loc.Tip("guide.board.dow.body"), Loc.Tip("guide.board.dow.rule"));
            snap.IsReadOnly = true;
            snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.derivedA2"), ProvenanceTagTone.Derived));
            snap.ProvenanceTags.Add(ReadOnlyTag());
            return snap;
        }

        if (!ScheduleBoardMapper.TryLocateAny(wsObj, row, col, out var shift, out int slot, out int within, out int bandRow, out char section))
            return null;

        string shiftLabel = Loc.Tip(shift == Shifts.Night ? "guide.board.shift.night" : "guide.board.shift.day");
        string headerText = ScheduleBoardMapper.GetSlotHeaderText(wsObj, bandRow, slot);
        string projectId = ScheduleBoardMapper.ParseProjectCode(headerText);
        snap.RowProvenanceTags.Add(new ProvenanceTag(shiftLabel));
        snap.RowProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.slot", slot + 1)));
        if (!string.IsNullOrWhiteSpace(projectId)) snap.RowProvenanceTags.Add(new ProvenanceTag(projectId));

        string? comment = null;
        try { comment = Convert.ToString(cell.Comment?.Text()); } catch { }
        if (string.IsNullOrWhiteSpace(comment)) comment = null;

        switch (section)
        {
            case 'H': InspectHeader(snap, cell, shift, within, projectId, headerText, comment, isDuty, Fill); break;
            case 'W': InspectWorker(snap, shift, within, projectId, comment, Fill); break;
            default: InspectVehicle(snap, within, Fill); break;
        }

        if (!string.IsNullOrWhiteSpace(projectId))
        {
            try
            {
                DateOnly date = ScheduleManager.SheetMapper.LoadedDate ?? ScheduleManager.Events.CurrentDate();
                snap.HistoryEntries = LoadSlotHistory(
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleTableKey,
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleRowKey(date, projectId, slot))
                    .Take(8).ToList();
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleBoardCellGuide] Slot history load failed: {ex.Message}"); }
        }
        return snap;
    }

    private static string? _slotHistCacheKey;
    private static DateTime _slotHistCacheAt;
    private static List<SKSB_App.Core.WorkbookSave.Provenance.ProvenanceHistoryEntry> _slotHistCache = new();

    /// <summary>One history query per slot per 5 s (same TTL as <see cref="SettingsCacheTtl"/>).</summary>
    private static List<SKSB_App.Core.WorkbookSave.Provenance.ProvenanceHistoryEntry> LoadSlotHistory(string tk, string rk)
    {
        if (SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.IsDisabled) return new();
        string key = tk + "|" + rk;
        if (key == _slotHistCacheKey && DateTime.UtcNow - _slotHistCacheAt < SettingsCacheTtl) return _slotHistCache;
        _slotHistCache = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.LoadHistory(tk, rk, fieldKey: null, limit: 30);
        _slotHistCacheKey = key;
        _slotHistCacheAt = DateTime.UtcNow;
        return _slotHistCache;
    }

    /// <summary>Daily Attendances C2/D2/E2: Day Start / Late Cut-Off / OT Start settings with their change history.</summary>
    private static CellGuideSnapshot? TryInspectSettings(dynamic sheet, int row, int col, CellGuideSnapshot snap)
    {
        if (row != 2 || col < 3 || col > 5) return null;
        string name;
        try { name = Convert.ToString(sheet.Name) ?? string.Empty; } catch { return null; }
        if (!ScheduleManager.SheetMapper.MasterSheetAliases.Any(a => string.Equals(a, name, StringComparison.OrdinalIgnoreCase))) return null;

        string fieldKey, body, rule;
        switch (col)
        {
            case 3:
                fieldKey = "Day Start Time";
                body = "Time the working day starts. Workers clocking in at or before this time are on time.";
                rule = "You type this value (HH:mm). Default 06:00.";
                break;
            case 4:
                fieldKey = "Late Cut-Off Time";
                body = "Clock-ins after this time are treated as late.";
                rule = "You type this value (HH:mm). Default 10:30.";
                break;
            default:
                fieldKey = "OT Start Time";
                body = "Hours worked after this time count as overtime.";
                rule = "You type this value (HH:mm). Default 18:00.";
                break;
        }

        snap.Zone = CellZone.Data;
        snap.TableName = AttendanceSheet;
        snap.ColumnHeader = fieldKey;
        snap.WorkflowGuidanceTitle = fieldKey;
        snap.WorkflowGuidanceBody = body;
        snap.ProvenanceRuleLine = rule;

        try
        {
            DateOnly date = ScheduleManager.SheetMapper.LoadedDate ?? ScheduleManager.Events.CurrentDate();
            string tk = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleSettingsTableKey;
            string rk = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ScheduleSettingsRowKey(date);
            var (rec, allHistory) = LoadSettingsProvenance(tk, rk);
            if (rec != null)
            {
                if (rec.Fields.TryGetValue(fieldKey, out var fe))
                {
                    snap.LiveOriginKind = fe.Origin;
                    snap.ProvenanceTags.Add(new ProvenanceTag(fe.Origin, ProvenanceTagTone.Manual));
                }
                snap.RowProvenanceLine = $"Created by {rec.CreatedBy ?? "?"}; last updated by {rec.UpdatedBy ?? "?"}";
                snap.RowProvenanceTags.Add(new ProvenanceTag(date.ToString("yyyy-MM-dd")));
            }
            snap.HistoryEntries = allHistory
                .Where(h => string.Equals(h.FieldKey, fieldKey, StringComparison.OrdinalIgnoreCase))
                .Take(8).ToList();
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoardCellGuide] Settings provenance/history load failed: {ex.Message}"); }
        return snap;
    }

    private static readonly TimeSpan SettingsCacheTtl = TimeSpan.FromSeconds(5);
    private static string? _settingsCacheKey;
    private static DateTime _settingsCacheAt;
    private static (SKSB_App.Core.WorkbookSave.Provenance.RowProvenanceRecord? Rec, List<SKSB_App.Core.WorkbookSave.Provenance.ProvenanceHistoryEntry> History) _settingsCache;

    /// <summary>One PostgreSQL round-trip per date per 5 s; C2/D2/E2 selection changes filter the cached history in memory.</summary>
    private static (SKSB_App.Core.WorkbookSave.Provenance.RowProvenanceRecord? Rec, List<SKSB_App.Core.WorkbookSave.Provenance.ProvenanceHistoryEntry> History) LoadSettingsProvenance(string tk, string rk)
    {
        if (SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.IsDisabled) return (null, new());
        string key = tk + "|" + rk;
        if (key == _settingsCacheKey && DateTime.UtcNow - _settingsCacheAt < SettingsCacheTtl) return _settingsCache;
        var rec = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.LoadRow(tk, rk);
        var hist = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.LoadHistory(tk, rk, fieldKey: null, limit: 30);
        _settingsCache = (rec, hist);
        _settingsCacheKey = key;
        _settingsCacheAt = DateTime.UtcNow;
        return _settingsCache;
    }

    private static void InspectHeader(CellGuideSnapshot snap, dynamic cell, Shifts shift, int within, string projectId,
        string headerText, string? comment, bool isDuty, Action<string, string, string, string> fill)
    {
        string text = (headerText ?? string.Empty).Trim();
        bool placeholder = text.StartsWith("DISPATCH:", StringComparison.OrdinalIgnoreCase) || text.StartsWith("iJob", StringComparison.OrdinalIgnoreCase);
        ScheduleBoardMapper.ParseHeaderWithSpillover(text, out int chunk, out int total);
        bool spill = total > 1;

        int fontColor = -1;
        try { fontColor = Convert.ToInt32(cell.Font.Color); } catch { }

        switch (within)
        {
            case 0:
            {
                bool draft = fontColor == ScheduleBoardMapper.DraftHeaderAmberColor;
                fill(Loc.Tip("guide.board.hdr.code.header"), Loc.Tip(isDuty ? "guide.board.hdr.code.title.duty" : "guide.board.hdr.code.title.project"),
                    Loc.Tip("guide.board.hdr.code.body"),
                    Loc.Tip("guide.board.rule.dropdown"));
                snap.HasDropdown = true;
                snap.ProvenanceTags.Add(DropdownTag());
                if (placeholder)
                {
                    snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.placeholder"), ProvenanceTagTone.Draft, Loc.Tip("guide.board.tag.placeholder.tip")));
                    snap.ProvenanceHeadline = Loc.Tip("guide.board.hdr.placeholder.headline");
                }
                if (draft) snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.draft"), ProvenanceTagTone.Draft, Loc.Tip("guide.board.tag.draft.tip")));
                if (spill) snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.spillover", chunk, total), ProvenanceTagTone.Neutral));
                if (!string.IsNullOrWhiteSpace(projectId) && ScheduleBoardMapper.IsAutoAddedSlot(shift, projectId))
                    snap.ProvenanceTags.Add(AutoAddedTag());
                if (comment != null) snap.ProvenanceDetail = comment;
                AddJump(snap, Loc.Tip("guide.board.jump.entries"), EntriesSheet, ScheduleManager.SheetMapper.EntriesTableName, null);
                break;
            }
            case 1:
                fill(Loc.Tip("guide.board.hdr.premix.header"), Loc.Tip("guide.board.hdr.premix.title"),
                    Loc.Tip("guide.board.hdr.premix.body"),
                    Loc.Tip("guide.board.hdr.premix.rule"));
                snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.editableholes"), ProvenanceTagTone.Manual));
                snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.typeicon"), ProvenanceTagTone.Derived));
                break;
            default:
            {
                bool start = within == 2;
                var manual = string.IsNullOrWhiteSpace(projectId) ? (Start: (TimeOnly?)null, End: (TimeOnly?)null)
                    : ScheduleBoardMapper.GetManualTimesFor(shift, projectId);
                bool isManual = (start ? manual.Start : manual.End) != null;
                bool blue = fontColor == ScheduleBoardMapper.AutoFallbackBlueColor;
                fill(Loc.Tip(start ? "guide.board.hdr.time.header.start" : "guide.board.hdr.time.header.end"),
                    Loc.Tip(start ? "guide.board.hdr.time.title.start" : "guide.board.hdr.time.title.end"),
                    Loc.Tip("guide.board.hdr.time.body"),
                    Loc.Tip(isManual ? "guide.board.hdr.time.rule.manual" : "guide.board.hdr.time.rule.auto"));
                snap.HasDropdown = true;
                snap.AllowManualOverride = true;
                if (isManual) snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.manualoverride"), ProvenanceTagTone.Manual));
                else if (blue) snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.autofallback"), ProvenanceTagTone.Auto, Loc.Tip("guide.board.tag.autofallback.tip")));
                else snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.auto"), ProvenanceTagTone.Default));
                snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.board.tag.overridable"), ProvenanceTagTone.Overridable));
                try { snap.ProvenanceDetail = Loc.Tip("guide.board.hdr.time.detail", BoardContext.DayStartTime, BoardContext.OTStartTime); } catch { }
                AddJump(snap, Loc.Tip("guide.board.jump.entries"), EntriesSheet, ScheduleManager.SheetMapper.EntriesTableName, null);
                break;
            }
        }
    }

    private static void InspectWorker(CellGuideSnapshot snap, Shifts shift, int within, string projectId, string? comment,
        Action<string, string, string, string> fill)
    {
        switch (within)
        {
            case 0:
            {
                fill(Loc.Tip("guide.board.worker.name.header"), Loc.Tip("guide.board.worker.name.title"),
                    Loc.Tip("guide.board.worker.name.body"),
                    Loc.Tip("guide.board.rule.dropdown"));
                snap.HasDropdown = true;
                snap.ProvenanceTags.Add(DropdownTag());
                string name = snap.CurrentValuePreview ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(projectId) && !string.IsNullOrWhiteSpace(name) && ScheduleBoardMapper.IsAutoAddedWorker(shift, projectId, name))
                {
                    snap.ProvenanceTags.Add(AutoAddedTag());
                    snap.ProvenanceHeadline = Loc.Tip("guide.board.worker.autoadded.headline");
                }
                if (comment != null) snap.ProvenanceDetail = comment;
                AddJump(snap, Loc.Tip("guide.board.jump.attendances"), AttendanceSheet, ScheduleManager.SheetMapper.MasterTableName, null);
                break;
            }
            case 1:
                fill(Loc.Tip("guide.board.worker.skills.header"), Loc.Tip("guide.board.worker.skills.title"),
                    Loc.Tip("guide.board.worker.skills.body"), Loc.Tip("guide.board.worker.skills.rule"));
                snap.IsReadOnly = true;
                snap.ProvenanceTags.Add(DerivedTag());
                snap.ProvenanceTags.Add(ReadOnlyTag());
                break;
            default:
            {
                bool inTime = within == 2;
                fill(Loc.Tip(inTime ? "guide.board.worker.in.header" : "guide.board.worker.out.header"),
                    Loc.Tip(inTime ? "guide.board.worker.in.title" : "guide.board.worker.out.title"),
                    Loc.Tip("guide.board.worker.time.body"),
                    Loc.Tip("guide.board.worker.time.rule"));
                snap.IsReadOnly = true;
                snap.ProvenanceTags.Add(DerivedTag());
                snap.ProvenanceTags.Add(ReadOnlyTag());
                AddJump(snap, Loc.Tip("guide.board.jump.entries"), EntriesSheet, ScheduleManager.SheetMapper.EntriesTableName, null);
                AddJump(snap, Loc.Tip("guide.board.jump.attendances"), AttendanceSheet, ScheduleManager.SheetMapper.MasterTableName, null);
                break;
            }
        }
    }

    private static void InspectVehicle(CellGuideSnapshot snap, int within, Action<string, string, string, string> fill)
    {
        switch (within)
        {
            case 0:
                fill(Loc.Tip("guide.board.vehicle.plate.header"), Loc.Tip("guide.board.vehicle.plate.title"),
                    Loc.Tip("guide.board.vehicle.plate.body"), Loc.Tip("guide.board.rule.dropdown"));
                snap.HasDropdown = true;
                snap.ProvenanceTags.Add(DropdownTag());
                break;
            case 1:
                fill(Loc.Tip("guide.board.vehicle.type.header"), Loc.Tip("guide.board.vehicle.type.title"),
                    Loc.Tip("guide.board.vehicle.type.body"), Loc.Tip("guide.board.vehicle.type.rule"));
                snap.IsReadOnly = true;
                snap.ProvenanceTags.Add(DerivedTag());
                snap.ProvenanceTags.Add(ReadOnlyTag());
                break;
            case 2:
                fill(Loc.Tip("guide.board.vehicle.odo.header"), Loc.Tip("guide.board.vehicle.odo.title"),
                    Loc.Tip("guide.board.vehicle.odo.body"), Loc.Tip("guide.board.vehicle.odo.rule"));
                snap.IsReadOnly = true;
                snap.ProvenanceTags.Add(DerivedTag());
                snap.ProvenanceTags.Add(ReadOnlyTag());
                break;
            default:
                fill(Loc.Tip("guide.board.spacer.header"), Loc.Tip("guide.board.spacer.title"),
                    Loc.Tip("guide.board.spacer.body"), Loc.Tip("guide.board.spacer.rule"));
                snap.IsReadOnly = true;
                snap.ProvenanceTags.Add(ReadOnlyTag());
                break;
        }
    }

    private static void AddJump(CellGuideSnapshot snap, string label, string sheet, string table, string? header)
        => snap.SourceJumps.Add(new SourceJumpItem(label, null, sheet, table, header));
}
