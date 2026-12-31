namespace SKSB_App.ScheduleManager;

using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>
/// Reads and renders the 'Daily Schedule' dispatch board: a dynamic number of four-column slots (B:E, F:I, J:M, ...),
/// one per active project of the shown date, for Day Work (rows 4-18) and Night Work (rows 20-34).
///   row 4 / 20 : Col 0 Project Code (+ requirement flag) | Col 1 Premix Hole Amount / Type icons | Col 2 Project Start Time | Col 3 Project End Time
///   workers    : Col 0 Staff Name | Col 1 Staff Skills (icons) | Col 2 Effective Check-In | Col 3 Effective Check-Out   (10 rows: 5-14 / 21-30)
///   vehicles   : Col 0 Vehicle Plate | Col 1 Vehicle Type (icon) | Col 2 Current Odometer | Col 3 blank                   (4 rows: 15-18 / 31-34)
/// Project Start / End are real Excel time values: a manual time typed / picked by the user (kept in <see cref="_manualTimes"/>,
/// persisted as <see cref="DailyProjectSchedule.ActualStartTime"/> / <see cref="DailyProjectSchedule.ActualEndTime"/>), else an
/// auto fallback (latest check-in / earliest exit) drawn in blue with a "⚠" prefix that is never read back as manual.
/// The template carries its own static labels; the board only writes the header row and the data blocks.
/// The board is not a ListObject, so reads and writes are single 2D-array COM calls per block.
/// </summary>
internal static class ScheduleBoardMapper
{
    // =========================================================================
    // 1. LAYOUT
    // =========================================================================
    internal static readonly string[] SheetAliases = { "Project Schedule", "Project_Schedule", "Daily Schedule", "Daily_Schedule", "Schedule" };
    internal const string DefaultSheetName = "Project Schedule";
    internal static readonly string[] DutySheetAliases = { "Duty Schedule", "Duty_Schedule" };
    internal const string DutyDefaultSheetName = "Duty Schedule";

    /// <summary>Which dispatch slots a board sheet shows: everything (legacy single board), projects only, or Duty slots only.</summary>
    internal enum BoardMode { All, ProjectsOnly, DutiesOnly }
    internal const string DateCell = "A2";
    internal const string DayCell = "B2";

    internal const int SlotWidth = 4;
    internal const int FirstSlotColumn = 2;                 // B
    internal const int WorkerRowsPerBand = 10;
    internal const int VehicleRowsPerBand = 4;
    private const int FirstBoardRow = 4;                    // Day Work project header row
    private const int LastBoardRow = 34;
    private const int MaxScanSlots = 100;                   // upper bound when detecting the rendered board width
    private const string EmptyHeaderText = "Project Code";
    private static readonly HashSet<string> PlaceholderTexts = new(StringComparer.OrdinalIgnoreCase) { "Staff Name", "Vehicle Plate" };

    /// <summary>Slots currently drawn across the board (refreshed by <see cref="Read"/> / <see cref="Render"/>).</summary>
    private static readonly Dictionary<string, int> _slotCounts = new(StringComparer.OrdinalIgnoreCase);

    private static string SheetKey(object wsObj)
    {
        try { return (((dynamic)wsObj).Name?.ToString() as string) ?? string.Empty; }
        catch { return string.Empty; }
    }

    private static int GetSlotCount(object wsObj) => _slotCounts.TryGetValue(SheetKey(wsObj), out int n) ? n : 1;
    private static void SetSlotCount(object wsObj, int count) => _slotCounts[SheetKey(wsObj)] = Math.Max(1, count);
    private static int LastBoardColumnFor(object wsObj) => FirstSlotColumn + (GetSlotCount(wsObj) * SlotWidth) - 1;

    internal static void ResetSlotCount()
    {
        _slotCounts.Clear();
        ClearManualTimes();
    }

    /// <summary>OLE (BGR) colour of auto-fallback times: shared app-wide auto-default blue (#1D4ED8).</summary>
    internal static readonly int AutoFallbackBlueColor = SKSB_App.Core.RuntimeUI.RuleEngine.RuleEvaluator.AutoDefaultFontOle;
    /// <summary>OLE (BGR) amber header font for <see cref="HeaderStyle.Draft"/> projects.</summary>
    internal const int DraftHeaderAmberColor = 0x0065B4;

    private const string TimeFormat = "hh:mm";
    private static readonly string FallbackTimeFormat = $"\"{AttendanceRollupService.FallbackIcon} \"hh:mm";
    private const string ClearTimeToken = "__CLEAR_TIME__";
    private const string ClearTimeDisplay = "✕ Clear (Use Auto Fallback)";
    private const string NoStartTimeText = "No Start Time";
    private const string NoEndTimeText = "No End Time";

    /// <summary>
    /// Manual project Start / End per (band, project) for the shown date. The board cells also show auto-fallback times,
    /// so <see cref="Read"/> takes manual times from here only - an amber fallback is never promoted to a manual override.
    /// Hydrated on a date load (<see cref="Render"/> with autoPopulate), edited by <see cref="CommitManualTimeEdit"/> /
    /// <see cref="ApplyProjectTimePick"/>.
    /// </summary>
    private static readonly Dictionary<(Shifts Shift, string ProjectId), (TimeOnly? Start, TimeOnly? End)> _manualTimes = new();

    private static string TimeKey(string? projectId) => (projectId ?? string.Empty).Trim().ToUpperInvariant();

    internal static void ClearManualTimes() => _manualTimes.Clear();

    private static (TimeOnly? Start, TimeOnly? End) ManualTimesFor(Shifts shift, string projectId) =>
        _manualTimes.TryGetValue((shift, TimeKey(projectId)), out var t) ? t : (null, null);

    /// <summary>Read-only accessor for the Cell Guide: manual project Start / End for the shown date.</summary>
    internal static (TimeOnly? Start, TimeOnly? End) GetManualTimesFor(Shifts shift, string projectId) => ManualTimesFor(shift, projectId);

    /// <summary>Read-only accessor for the Cell Guide: project slot was auto-added from an approved check-in this session.</summary>
    internal static bool IsAutoAddedSlot(Shifts shift, string projectId) =>
        _sessionAutoAddedSlots.Contains((shift, (projectId ?? string.Empty).Trim()));

    /// <summary>Cell Guide helper: resolves band / slot / column-within-slot for any board cell (Locate stays unchanged).</summary>
    internal static bool TryLocateAny(object wsObj, int row, int column, out Shifts shift, out int slot, out int within, out int bandRow, out char section)
    {
        shift = Shifts.None; slot = 0; within = 0; bandRow = 0; section = ' ';
        if (column < FirstSlotColumn || column > LastBoardColumnFor(wsObj)) return false;
        slot = (column - FirstSlotColumn) / SlotWidth;
        within = (column - FirstSlotColumn) % SlotWidth;
        foreach (var b in Bands)
        {
            if (row == b.HeaderRow) { shift = b.Shift; bandRow = b.HeaderRow; section = 'H'; return true; }
            if (row >= b.FirstWorkerRow && row <= b.LastWorkerRow) { shift = b.Shift; bandRow = b.HeaderRow; section = 'W'; return true; }
            if (row >= b.FirstVehicleRow && row <= b.LastVehicleRow) { shift = b.Shift; bandRow = b.HeaderRow; section = 'V'; return true; }
        }
        return false;
    }

    /// <summary>Header text of a slot (macro thread); empty on failure.</summary>
    internal static string GetSlotHeaderText(object wsObj, int bandHeaderRow, int slot)
    {
        try { return Convert.ToString(((dynamic)wsObj).Cells[bandHeaderRow, SlotColumn(slot)].Value2) ?? string.Empty; }
        catch { return string.Empty; }
    }

    private static void SetManualTime(Shifts shift, string projectId, bool isStart, TimeOnly? value)
    {
        var key = (shift, TimeKey(projectId));
        var current = _manualTimes.TryGetValue(key, out var t) ? t : (Start: (TimeOnly?)null, End: (TimeOnly?)null);
        current = isStart ? (value, current.End) : (current.Start, value);
        if (current.Start == null && current.End == null) _manualTimes.Remove(key);
        else _manualTimes[key] = current;
    }

    /// <summary>Raw value of the "✕ Remove Slot" Project Header option.</summary>
    private const string RemoveSlotToken = "__REMOVE_SLOT__";
    private const string RemoveSlotDisplay = "✕ Remove Slot";

    /// <summary>Raw value of the "+ Add Spillover Slot" Project Header option (blank "(k/n)" continuation slot).</summary>
    private const string AddSpilloverToken = "__ADD_SPILLOVER__";
    private const string AddSpilloverDisplay = "+ Add Spillover Slot";
    private const string AddTeamSlotToken = "__ADD_TEAM_SLOT__";
    private const string AddTeamSlotDisplay = "+ Add Team Slot";
    private const string SetRefPrefix = "__SET_REF__:";
    private const string ClearRefToken = "__CLEAR_REF__";
    private const string ClearRefDisplay = "Clear Project Tag";

    /// <summary>
    /// Auto-scheduled projects removed from the shown date's board ("✕ Remove Slot"). Persisted per date as
    /// <see cref="ScheduleRecord.DismissedProjects"/> so a date load never auto-populates them again.
    /// </summary>
    private static HashSet<string> _dismissedProjects = new(StringComparer.OrdinalIgnoreCase);

    internal static void SetDismissedProjects(IEnumerable<string>? projects) =>
        _dismissedProjects = new HashSet<string>(
            (projects ?? Enumerable.Empty<string>()).Where(p => !string.IsNullOrWhiteSpace(p)).Select(p => p.Trim().ToUpperInvariant()),
            StringComparer.OrdinalIgnoreCase);

    internal static List<string> GetDismissedProjects() =>
        _dismissedProjects.OrderBy(p => p, StringComparer.OrdinalIgnoreCase).ToList();

    private sealed record Band(Shifts Shift, string Label, int HeaderRow, int FirstWorkerRow, int FirstVehicleRow)
    {
        public int LastWorkerRow => FirstWorkerRow + WorkerRowsPerBand - 1;
        public int LastVehicleRow => FirstVehicleRow + VehicleRowsPerBand - 1;
    }

    private static Band MakeBand(Shifts shift, string label, int offset) =>
        new(shift, label, 4 + offset, 5 + offset, 15 + offset);

    private static readonly Band[] Bands = { MakeBand(Shifts.Morning, "Day Work", 0), MakeBand(Shifts.Night, "Night Work", 16) };

    internal static int SlotColumn(int slot) => FirstSlotColumn + (slot * SlotWidth);

    private static readonly Regex HeaderCode = new(@"^\s*(\S+)", RegexOptions.Compiled);
    private static readonly Regex LeadingInt = new(@"^\s*(\d+)", RegexOptions.Compiled);

    /// <summary>Premix header cell keeps a numeric value when &gt; 0 ("1 Hole", "5 Holes"); when 0 it displays the project type instead. Numeric premix holes only apply on <c>Road_Reinstatement</c> projects.</summary>
    private const string PremixHoleFormat = "[=1]0 \"Hole\";0 \"Holes\"";
    private const string EmptyOdometerDash = "—";

    internal enum CellKind { None, Header, Premix, Worker, WorkerSkill, Vehicle, VehicleType, ProjectStart, ProjectEnd }
    internal readonly record struct CellLocation(CellKind Kind, Shifts Shift, int Slot, int Row);

    internal static CellLocation Locate(object wsObj, int row, int column)
    {
        var none = new CellLocation(CellKind.None, Shifts.None, 0, row);
        if (column < FirstSlotColumn || column > LastBoardColumnFor(wsObj)) return none;
        int slot = (column - FirstSlotColumn) / SlotWidth;
        int within = (column - FirstSlotColumn) % SlotWidth;

        foreach (var b in Bands)
        {
            if (row == b.HeaderRow)
            {
                if (within == 0) return new(CellKind.Header, b.Shift, slot, row);
                if (within == 1) return new(CellKind.Premix, b.Shift, slot, row);
                if (within == 2) return new(CellKind.ProjectStart, b.Shift, slot, row);
                if (within == 3) return new(CellKind.ProjectEnd, b.Shift, slot, row);
            }
            if (row >= b.FirstWorkerRow && row <= b.LastWorkerRow)
            {
                if (within == 0) return new(CellKind.Worker, b.Shift, slot, row);
                if (within == 1) return new(CellKind.WorkerSkill, b.Shift, slot, row);
            }
            if (row >= b.FirstVehicleRow && row <= b.LastVehicleRow)
            {
                if (within == 0) return new(CellKind.Vehicle, b.Shift, slot, row);
                if (within == 1) return new(CellKind.VehicleType, b.Shift, slot, row);
            }
        }
        return none;
    }

    /// <summary>Any cell right of the date column inside the board rows (the width is dynamic, so there is no upper column bound).</summary>
    internal static bool IsBoardArea(int row, int column) =>
        row >= FirstBoardRow && row <= LastBoardRow && column >= FirstSlotColumn;

    /// <summary>
    /// Counts the slots actually drawn on the sheet: last populated project header cell (starting at B) on the
    /// header row of either band. Always at least 1.
    /// </summary>
    private static int DetectSlotCount(object wsObj)
    {
        int best = 1;
        try
        {
            dynamic ws = wsObj;
            int cols = MaxScanSlots * SlotWidth;
            foreach (var band in Bands)
            {
                dynamic range = ws.Range[ws.Cells[band.HeaderRow, FirstSlotColumn], ws.Cells[band.HeaderRow, FirstSlotColumn + cols - 1]];
                object[,] v = TableMapper.GetRange2DValues(range, 1, cols);
                // Last populated header wins, so a header the user just cleared does not truncate the board.
                for (int slot = MaxScanSlots - 1; slot >= best; slot--)
                    if (!string.IsNullOrWhiteSpace(v[1, (slot * SlotWidth) + 1]?.ToString())) { best = slot + 1; break; }
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] slot detection failed: {ex.Message}"); }
        return best;
    }

    private static bool NameIn(object sheetObj, string[] aliases)
    {
        try
        {
            dynamic sheet = sheetObj;
            string name = sheet.Name?.ToString() ?? string.Empty;
            return aliases.Any(a => a.Equals(name, StringComparison.OrdinalIgnoreCase));
        }
        catch { return false; }
    }

    /// <summary>Temporary cloned board sheets used by the past-sheet PDF archiver (behave like the real boards).</summary>
    internal const string ArchiveProjectSheetName = "__SKSB_ArchProj";
    internal const string ArchiveDutySheetName = "__SKSB_ArchDuty";

    internal static bool IsProjectBoardSheet(object sheetObj) => NameIn(sheetObj, SheetAliases) || NameIn(sheetObj, ArchiveProjectAlias);
    internal static bool IsDutyBoardSheet(object sheetObj) => NameIn(sheetObj, DutySheetAliases) || NameIn(sheetObj, ArchiveDutyAlias);
    private static readonly string[] ArchiveProjectAlias = { ArchiveProjectSheetName };
    private static readonly string[] ArchiveDutyAlias = { ArchiveDutySheetName };
    internal static bool IsBoardSheet(object sheetObj) => IsProjectBoardSheet(sheetObj) || IsDutyBoardSheet(sheetObj);

    /// <summary>Duty board -> DutiesOnly; any other board -> ProjectsOnly when the workbook also has a Duty board, else All (legacy template).</summary>
    internal static BoardMode ResolveBoardMode(object wsObj)
    {
        if (IsDutyBoardSheet(wsObj)) return BoardMode.DutiesOnly;
        try
        {
            object wb = ((dynamic)wsObj).Parent;
            return SheetMapperHelper.ResolveSheetSafely(wb, DutySheetAliases, DutyDefaultSheetName) != null
                ? BoardMode.ProjectsOnly : BoardMode.All;
        }
        catch { return BoardMode.All; }
    }

    internal static bool IsDutyOrInternalProjectId(string? projectId) =>
        Roster.IsDutyPlaceholder(projectId) || Roster.FindProject(projectId)?.Category == ProjectCategory.Internal;
    internal static bool IsDutySlot(DailyProjectSchedule slot) => IsDutyOrInternalProjectId(slot.ProjectID);

    /// <summary>Sibling board (Daily &lt;-&gt; Duty) of the same workbook, or null.</summary>
    private static object? SiblingBoard(object wsObj)
    {
        try
        {
            object wb = ((dynamic)wsObj).Parent;
            bool isDuty = IsDutyBoardSheet(wsObj);
            if (!isDuty && !IsProjectBoardSheet(wsObj)) return null;
            if (NameIn(wsObj, ArchiveProjectAlias) || NameIn(wsObj, ArchiveDutyAlias))
            {
                try { return (object?)((dynamic)wb).Worksheets[isDuty ? ArchiveProjectSheetName : ArchiveDutySheetName]; }
                catch { return null; }
            }
            dynamic? sib = isDuty
                ? SheetMapperHelper.ResolveSheetSafely(wb, SheetAliases, DefaultSheetName)
                : SheetMapperHelper.ResolveSheetSafely(wb, DutySheetAliases, DutyDefaultSheetName);
            return sib == null ? null : (object)sib;
        }
        catch { return null; }
    }

    /// <summary>Merges both boards' slots; SlotIndex is renumbered 0..n per shift (project slots first) so the (date, shift, slot_index) PK never collides.</summary>
    internal static List<DailyProjectSchedule> MergeBoardSlots(IReadOnlyList<DailyProjectSchedule> projectSlots, IReadOnlyList<DailyProjectSchedule> dutySlots)
    {
        var result = new List<DailyProjectSchedule>();
        foreach (var shift in projectSlots.Concat(dutySlots).Select(s => s.Shift).Distinct().OrderBy(s => s))
        {
            int idx = 0;
            foreach (var s in projectSlots.Where(x => x.Shift == shift).OrderBy(x => x.SlotIndex)
                         .Concat(dutySlots.Where(x => x.Shift == shift).OrderBy(x => x.SlotIndex)))
            {
                var clone = CloneSlot(s);
                clone.SlotIndex = idx++;
                result.Add(clone);
            }
        }
        return result;
    }

    private static DailyProjectSchedule CloneSlot(DailyProjectSchedule s) =>
        s with { Workers = new List<string>(s.Workers), Vehicles = new List<string>(s.Vehicles) };

    // =========================================================================
    // 2. DATE CELL
    // =========================================================================
    internal static DateOnly? ReadDate(object wsObj)
    {
        dynamic ws = wsObj;
        try
        {
            object? raw = ws.Range[DateCell].Value2;
            if (raw is double d && d > 1) return DateOnly.FromDateTime(DateTime.FromOADate(d));
            if (raw != null && DateTime.TryParse(raw.ToString(), CultureInfo.CurrentCulture, DateTimeStyles.None, out var dt))
                return DateOnly.FromDateTime(dt);
        }
        catch { }
        return null;
    }

    internal static void WriteDate(object wsObj, DateOnly date)
    {
        dynamic ws = wsObj;
        ws.Range[DateCell].Value2 = date.ToDateTime(TimeOnly.MinValue).ToOADate();
        try { ws.Range[DateCell].NumberFormat = "dd/mm/yyyy"; } catch { }
        ws.Range[DayCell].Value2 = DayName(date);
    }

    private const string IsHolidayHeader = "Is Holiday";
    private const int IsHolidayScanColumns = 26; // A1:Z1

    /// <summary>
    /// Writes the SQL Payroll public-holiday flag under the Row 1 "Is Holiday" header (A1:Z1, case-insensitive) of
    /// <paramref name="ws"/> ('Daily Schedule' / 'Daily Attendances'): TRUE / FALSE in Row 2, the holiday description
    /// as a cell comment, and a read-only <c>=FALSE</c> validation (auto-evaluated, never typed). No-op when the sheet
    /// has no such header. Call inside the caller's Excel freeze (macro thread); never selects or activates.
    /// </summary>
    internal static void WriteIsHolidayCell(dynamic ws, bool isHoliday, string holidayDescription)
    {
        try
        {
            object[,] header = TableMapper.GetRange2DValues(ws.Range["A1"].Resize[1, IsHolidayScanColumns], 1, IsHolidayScanColumns);
            int r0 = header.GetLowerBound(0), c0 = header.GetLowerBound(1);
            int column = 0;
            for (int c = 0; c < IsHolidayScanColumns; c++)
            {
                string text = (Convert.ToString(header[r0, c0 + c], CultureInfo.InvariantCulture) ?? string.Empty).Trim();
                if (text.Equals(IsHolidayHeader, StringComparison.OrdinalIgnoreCase)) { column = c + 1; break; }
            }
            if (column == 0)
            {
                string sheetName = string.Empty;
                try { sheetName = Convert.ToString(ws.Name) ?? string.Empty; } catch { }
                AppLogger.Info($"[ScheduleManager] '{sheetName}' has no '{IsHolidayHeader}' header in A1:Z1; holiday flag not written.");
                return;
            }

            dynamic cell = ws.Cells[2, column];
            cell.Value2 = isHoliday;

            try { cell.ClearComments(); } catch { }
            if (isHoliday)
            {
                string note = string.IsNullOrWhiteSpace(holidayDescription) ? "Public holiday" : holidayDescription.Trim();
                try { cell.AddComment($"{note}\n(Public holiday calendar)"); } catch { }
            }

            // Read-only: auto-evaluated from public_holidays (template locking convention: custom validation "=FALSE").
            try
            {
                cell.Validation.Delete();
                cell.Validation.Add(7 /* xlValidateCustom */, 1 /* xlValidAlertStop */, 1 /* xlBetween */, "=FALSE");
                cell.Validation.ErrorTitle = IsHolidayHeader;
                cell.Validation.ErrorMessage = Loc.T("schedule.calendar.isHolidayLocked");
            }
            catch { }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] Writing '{IsHolidayHeader}' failed: {ex.Message}");
        }
    }

    /// <summary>English day name (Monday..Sunday) - exactly the values of the <see cref="Days"/> enum list that backs the B2 dropdown.</summary>
    internal static string DayName(DateOnly date) => date.DayOfWeek.ToString();

    private static bool IsDateCell(dynamic cell) => (int)cell.Row == 2 && (int)cell.Column == 1;
    private static bool IsDayCell(dynamic cell) => (int)cell.Row == 2 && (int)cell.Column == 2;

    // =========================================================================
    // 3. READ (one COM call)
    // =========================================================================
    private static object[,] ReadGrid(object wsObj)
    {
        dynamic ws = wsObj;
        int lastColumn = LastBoardColumnFor(wsObj);
        dynamic range = ws.Range[ws.Cells[FirstBoardRow, FirstSlotColumn], ws.Cells[LastBoardRow, lastColumn]];
        return TableMapper.GetRange2DValues(range, LastBoardRow - FirstBoardRow + 1, lastColumn - FirstSlotColumn + 1);
    }

    private static string Text(object[,] grid, int row, int col) =>
        grid[row - FirstBoardRow + 1, col - FirstSlotColumn + 1]?.ToString()?.Trim() ?? string.Empty;

    // ---- Multi-slot spillover ("STOR PJ (1/3)", "STOR PJ (2/3)", ...) ---------------------------------
    /// <summary>Trailing " (k/n)" chunk suffix of a spillover slot header.</summary>
    private static readonly Regex SpilloverSuffix = new(@"\s*\((\d+)/(\d+)\)\s*$", RegexOptions.Compiled);

    /// <summary>Strips a trailing " (k/n)" suffix; chunkIndex / chunkTotal are 0 when absent.</summary>
    private static string StripSpilloverSuffix(string raw, out int chunkIndex, out int chunkTotal)
    {
        chunkIndex = 0; chunkTotal = 0;
        if (string.IsNullOrEmpty(raw)) return raw ?? string.Empty;
        var m = SpilloverSuffix.Match(raw);
        if (!m.Success) return raw;
        if (!int.TryParse(m.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int k) ||
            !int.TryParse(m.Groups[2].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) ||
            k < 1 || n < 1)
            return raw;
        chunkIndex = k; chunkTotal = n;
        return raw[..m.Index];
    }

    /// <summary>Project code of a header cell plus its spillover chunk (k/n); chunkIndex / chunkTotal are 0 for a plain header.</summary>
    internal static string ParseHeaderWithSpillover(string raw, out int chunkIndex, out int chunkTotal) =>
        ParseHeaderParts(raw, out _, out chunkIndex, out chunkTotal);

    /// <summary>Trailing " (Team T)" suffix: a separate logical slot of the same project in the same shift band.</summary>
    private static readonly Regex TeamSlotSuffix = new(@"\s*\(Team\s+(\d+)\)\s*$", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    /// <summary>Strips a trailing " (Team T)" suffix; teamIndex is 0 when absent.</summary>
    private static string StripTeamSuffix(string raw, out int teamIndex)
    {
        teamIndex = 0;
        if (string.IsNullOrEmpty(raw)) return raw ?? string.Empty;
        var m = TeamSlotSuffix.Match(raw);
        if (!m.Success) return raw;
        if (!int.TryParse(m.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int t) || t < 1) return raw;
        teamIndex = t;
        return raw[..m.Index];
    }

    /// <summary>"<paramref name="baseHeader"/> (Team T)" when the project has more than one team slot in the band, else the base header.</summary>
    internal static string FormatTeamHeader(string baseHeader, int teamIndex, int teamCount) =>
        teamCount <= 1 || teamIndex < 1 ? baseHeader : $"{baseHeader} (Team {teamIndex})";

    /// <summary>Project code plus team (T) and spillover chunk (k/n) of a header cell; each is 0 when absent. Grammar: [ (Team T)][ (k/n)].</summary>
    internal static string ParseHeaderParts(string raw, out int teamIndex, out int chunkIndex, out int chunkTotal) =>
        ParseHeaderParts(raw, out _, out teamIndex, out chunkIndex, out chunkTotal);

    /// <summary>Trailing " [REF]" linked-project tag of a Duty header ("Duty — STOR PJ [DP30]"). Written header cells only.</summary>
    private static readonly Regex RefProjectSuffix = new(@"\s*\[([A-Za-z0-9\-_/.]+)\]\s*$", RegexOptions.Compiled);

    /// <summary>True when the header text is a Daily Dispatch placeholder ("DISPATCH:X" or "Duty — X").</summary>
    private static bool IsPlaceholderHeaderText(string text)
    {
        string t = (text ?? string.Empty).Trim().TrimEnd('⚠').Trim();
        return t.Length > 0 && (DailyDispatchTokens.IsPlaceholder(t) || DispatchHeader.IsMatch(t));
    }

    /// <summary>Strips a trailing " [REF]" tag when the remaining base is a placeholder header; refProjectId is upper-cased, else empty.</summary>
    private static string StripRefProjectSuffix(string raw, out string refProjectId)
    {
        refProjectId = string.Empty;
        if (string.IsNullOrEmpty(raw)) return raw ?? string.Empty;
        var m = RefProjectSuffix.Match(raw);
        if (!m.Success) return raw;
        string baseText = raw[..m.Index];
        if (!IsPlaceholderHeaderText(baseText)) return raw;
        refProjectId = m.Groups[1].Value.Trim().ToUpperInvariant();
        return baseText;
    }

    /// <summary>"<paramref name="baseHeader"/> [REF]" when a linked project is set, else the base header.</summary>
    internal static string FormatRefProjectHeader(string baseHeader, string? refProjectId) =>
        string.IsNullOrWhiteSpace(refProjectId) ? baseHeader : $"{baseHeader} [{refProjectId.Trim().ToUpperInvariant()}]";

    /// <summary>Project code plus linked ref, team (T) and spillover chunk (k/n). Grammar: base[ [REF]][ (Team T)][ (k/n)].</summary>
    internal static string ParseHeaderParts(string raw, out string refProjectId, out int teamIndex, out int chunkIndex, out int chunkTotal)
    {
        string stripped = StripSpilloverSuffix(raw ?? string.Empty, out chunkIndex, out chunkTotal);   // (k/n) first
        stripped = StripTeamSuffix(stripped, out teamIndex);                                           // then (Team T)
        stripped = StripRefProjectSuffix(stripped, out refProjectId);                                  // then [REF]
        return ParseProjectCode(stripped);
    }

    /// <summary>Key part identifying a logical slot: project code plus its optional linked ref (distinct refs never merge).</summary>
    private static string SlotKeyOf(string? projectId, string? refProjectId)
    {
        string p = (projectId ?? string.Empty).Trim().ToUpperInvariant();
        string r = (refProjectId ?? string.Empty).Trim().ToUpperInvariant();
        return r.Length == 0 ? p : $"{p}\u0001{r}";
    }

    /// <summary>"<paramref name="baseHeader"/> (k/n)" when the project spans more than one slot, else the base header.</summary>
    internal static string FormatSpilloverHeader(string baseHeader, int chunkIndex, int chunkTotal) =>
        chunkTotal <= 1 ? baseHeader : $"{baseHeader} ({chunkIndex}/{chunkTotal})";

    /// <summary>
    /// Spillover chunk columns seen by the last <see cref="Read"/> per (sheet, shift, project), so a live refresh keeps a
    /// blank continuation slot added with "+ Add Spillover Slot".
    /// </summary>
    private static readonly Dictionary<(string Sheet, Shifts Shift, string ProjectId, int TeamIndex), int> _drawnSpilloverChunks = new();

    internal static string ParseProjectCode(string headerText)
    {
        if (string.IsNullOrWhiteSpace(headerText) || headerText.StartsWith("Project Code", StringComparison.OrdinalIgnoreCase)) return string.Empty;
        headerText = StripRefProjectSuffix(StripTeamSuffix(StripSpilloverSuffix(headerText, out _, out _), out _), out _);
        if (string.IsNullOrWhiteSpace(headerText)) return string.Empty;

        // Daily Dispatch placeholders: raw "DISPATCH:<Company>" or the rendered "iJob — <Company>" header.
        string trimmed = headerText.Trim().TrimEnd('⚠').Trim();
        if (DailyDispatchTokens.IsPlaceholder(trimmed))
        {
            string company = DailyDispatchTokens.ExtractCompanyName(trimmed);
            return company.Length > 0 ? DailyDispatchTokens.MakePlaceholder(company) : string.Empty;
        }
        var dm = DispatchHeader.Match(trimmed);
        if (dm.Success) return DailyDispatchTokens.MakePlaceholder(dm.Groups[2].Value);

        var m = HeaderCode.Match(headerText);
        return m.Success ? m.Groups[1].Value.Trim().ToUpperInvariant() : string.Empty;
    }

    // ---- Daily Dispatch placeholders ("DISPATCH:<COMPANY>" <-> "iJob — <Company>") --------------------
    private static readonly Regex DispatchHeader = new(
        @"^\s*(?:\+\s*New\s+)?(Duty|iJob|MWO|PVT|Other)\s+—\s+(.+?)\s*$", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    /// <summary>Grey font for unstaffed Daily Dispatch placeholder headers.</summary>
    private const int MutedHeaderColor = 0x808080;

    private static DailyDispatchRule? DispatchRuleFor(string? projectId)
    {
        string company = DailyDispatchTokens.ExtractCompanyName(projectId);
        if (company.Length == 0) return null;
        return Roster.DailyDispatchRules.FirstOrDefault(r =>
            string.Equals((r.CompanyName ?? string.Empty).Trim(), company, StringComparison.OrdinalIgnoreCase));
    }

    private static string DispatchCompanyLabel(string projectId) =>
        DispatchRuleFor(projectId)?.CompanyName.Trim() is { Length: > 0 } n ? n : DailyDispatchTokens.ExtractCompanyName(projectId);

    private static string DispatchCategoryLabel(string projectId) =>
        (DispatchRuleFor(projectId)?.Category is { } c && c != DailyDispatchCategory.None ? c : DailyDispatchCategory.iJob).ToString();

    /// <summary>Readable header for a placeholder ("iJob — SKSB A"); real project codes are returned unchanged.</summary>
    private static string HeaderValueFor(string projectId) =>
        DailyDispatchTokens.IsPlaceholder(projectId)
            ? $"{DispatchCategoryLabel(projectId)} — {DispatchCompanyLabel(projectId)}"
            : projectId;

    /// <summary>Reads every non-empty slot of the rendered width. Rank prefixes ("[95%] ") pasted into a cell are stripped.</summary>
    internal static List<DailyProjectSchedule> Read(object wsObj, DateOnly date)
    {
        int slotCountNow = DetectSlotCount(wsObj);
        SetSlotCount(wsObj, slotCountNow);
        object[,] grid = ReadGrid(wsObj);
        var result = new List<DailyProjectSchedule>();

        string sheetKey = SheetKey(wsObj);
        foreach (var k in _drawnSpilloverChunks.Keys.Where(k => k.Sheet.Equals(sheetKey, StringComparison.OrdinalIgnoreCase)).ToList())
            _drawnSpilloverChunks.Remove(k);

        foreach (var band in Bands)
        {
            // Spillover chunks of one (project, team) merge into the first chunk found in the band (the primary);
            // "(Team 1)" / "(Team 2)" of the same project stay distinct records.
            var primaries = new Dictionary<(string Project, int Team), (DailyProjectSchedule Record, int Chunk)>();

            for (int slot = 0; slot < slotCountNow; slot++)
            {
                int col = SlotColumn(slot);
                string projectId = ParseHeaderParts(Text(grid, band.HeaderRow, col), out string refProjectId, out int teamIndex, out int chunkIndex, out int chunkTotal);
                var record = new DailyProjectSchedule
                {
                    DailyScheduleDate = date,
                    Shift = band.Shift,
                    SlotIndex = slot,
                    ProjectID = projectId,
                    RefProjectID = refProjectId,
                    PremixHoles = Roster.SupportsPremixHoles(projectId) ? ParsePremixHoles(Text(grid, band.HeaderRow, col + 1)) : 0
                };
                if (projectId.Length > 0)
                {
                    // Manual times only (never the blue auto-fallback values drawn in the cells).
                    var manual = ManualTimesFor(band.Shift, projectId);
                    record.ActualStartTime = manual.Start;
                    record.ActualEndTime = manual.End;
                }

                for (int r = band.FirstWorkerRow; r <= band.LastWorkerRow; r++)
                {
                    string worker = ScheduleMatchEngine.StripPercent(Text(grid, r, col));
                    if (worker.Length > 0 && !PlaceholderTexts.Contains(worker)) record.Workers.Add(worker);
                }
                for (int r = band.FirstVehicleRow; r <= band.LastVehicleRow; r++)
                {
                    string plate = Text(grid, r, col).ToUpperInvariant();
                    if (plate.Length > 0 && !PlaceholderTexts.Contains(plate)) record.Vehicles.Add(plate);
                }

                if (chunkTotal > 1 && projectId.Length > 0)
                {
                    string slotKey = SlotKeyOf(projectId, refProjectId);
                    var drawnKey = (sheetKey, band.Shift, slotKey, teamIndex);
                    _drawnSpilloverChunks[drawnKey] = _drawnSpilloverChunks.GetValueOrDefault(drawnKey) + 1;

                    var pkey = (slotKey, teamIndex);
                    if (primaries.TryGetValue(pkey, out var primary))
                    {
                        MergeSpilloverChunk(primary.Record, record, prepend: chunkIndex == 1 && primary.Chunk != 1);
                        if (chunkIndex == 1 && primary.Chunk != 1)
                            primaries[pkey] = (primary.Record, 1);
                        continue;
                    }
                    primaries[pkey] = (record, chunkIndex);
                }

                if (record.ProjectID.Length > 0 || record.Workers.Count > 0 || record.Vehicles.Count > 0 || record.PremixHoles > 0
                    || record.ActualStartTime.HasValue || record.ActualEndTime.HasValue)
                    result.Add(record);
            }
        }

        // Row 1 = Team Leader (primary Telegram contact), resolved after spillover chunks are merged.
        foreach (var record in result)
            record.TeamLeaderStaffID = record.Workers.Count > 0 && Roster.FindAttendanceStaff(record.Workers[0], date) is { } leader
                ? leader.Id : null;
        return result;
    }

    /// <summary>
    /// Folds a spillover chunk into its primary slot: workers / vehicles de-duplicated within the merged project. With
    /// <paramref name="prepend"/> (chunk 1 found right of a later chunk) chunk 1's rows go first and its premix wins.
    /// Times are per project (<see cref="_manualTimes"/>), so they are identical on every chunk.
    /// </summary>
    private static void MergeSpilloverChunk(DailyProjectSchedule primary, DailyProjectSchedule chunk, bool prepend)
    {
        static List<string> Union(IEnumerable<string> first, IEnumerable<string> second) =>
            first.Concat(second).Where(s => !string.IsNullOrWhiteSpace(s)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();

        if (prepend)
        {
            primary.Workers = Union(chunk.Workers, primary.Workers);
            primary.Vehicles = Union(chunk.Vehicles, primary.Vehicles);
            if (chunk.PremixHoles > 0) primary.PremixHoles = chunk.PremixHoles;
        }
        else
        {
            primary.Workers = Union(primary.Workers, chunk.Workers);
            primary.Vehicles = Union(primary.Vehicles, chunk.Vehicles);
        }
        primary.ActualStartTime ??= chunk.ActualStartTime;
        primary.ActualEndTime ??= chunk.ActualEndTime;
    }

    /// <summary>Visual slots one logical slot occupies (&gt;10 workers or &gt;4 vehicles spill into continuation slots).</summary>
    private static int ChunksNeeded(DailyProjectSchedule s) =>
        Math.Max(1, Math.Max((s.Workers.Count + WorkerRowsPerBand - 1) / WorkerRowsPerBand,
                             (s.Vehicles.Count + VehicleRowsPerBand - 1) / VehicleRowsPerBand));

    /// <summary>Skills / vehicle types of every worker / vehicle of a logical slot (header requirement check across all chunks).</summary>
    private static (List<string> Skills, List<VehicleType> VehicleTypes) RequirementInputs(DailyProjectSchedule s)
    {
        var skills = new List<string>();
        foreach (var name in s.Workers)
        {
            var staff = Roster.FindStaff(name);
            skills.AddRange(SkillsFor(staff, staff != null ? BoardContext.PreferenceFor(staff.Id) : null));
        }
        var types = s.Vehicles.Select(p => Roster.FindVehicle(p)).Where(v => v != null).Select(v => v!.Type).ToList();
        return (skills, types);
    }

    /// <summary>One drawn slot column: a chunk (1-based <paramref name="Chunk"/> of <paramref name="Total"/>) of logical slot <paramref name="Logical"/>.</summary>
    private sealed record VisualSlot(DailyProjectSchedule Data, DailyProjectSchedule Source, int Logical, int Chunk, int Total, int TeamIndex = 1, int TeamCount = 1);

    /// <summary>
    /// Expands logical slots into visual chunks. A live refresh keeps (at most) one blank trailing continuation chunk that
    /// is already drawn on the sheet ("+ Add Spillover Slot"); <paramref name="collapseSpillover"/> drops it.
    /// </summary>
    private static List<VisualSlot> ExpandSpillover(object wsObj, Shifts shift, List<DailyProjectSchedule> layout, bool keepDrawnChunks)
    {
        string sheetKey = SheetKey(wsObj);
        var result = new List<VisualSlot>();

        // Several logical slots of one project are team slots: "(Team 1)", "(Team 2)", ... in layout (SlotIndex) order.
        var teamCounts = layout.Where(x => x.ProjectID.Trim().Length > 0)
            .GroupBy(x => SlotKeyOf(x.ProjectID, x.RefProjectID)).ToDictionary(g => g.Key, g => g.Count());
        var teamSeen = new Dictionary<string, int>();

        for (int li = 0; li < layout.Count; li++)
        {
            var s = layout[li];
            string pkey = s.ProjectID.Trim().Length > 0 ? SlotKeyOf(s.ProjectID, s.RefProjectID) : string.Empty;
            int teamCount = pkey.Length > 0 ? teamCounts[pkey] : 1;
            int teamIndex = 1;
            if (pkey.Length > 0) teamIndex = teamSeen[pkey] = teamSeen.GetValueOrDefault(pkey) + 1;

            int needed = ChunksNeeded(s);
            int total = needed;
            if (keepDrawnChunks && s.ProjectID.Length > 0 &&
                _drawnSpilloverChunks.TryGetValue((sheetKey, shift, pkey, teamCount > 1 ? teamIndex : 0), out int drawn))
                total = Math.Max(needed, Math.Min(drawn, needed + 1));

            for (int k = 1; k <= total; k++)
            {
                var chunk = s with
                {
                    Workers = s.Workers.Skip((k - 1) * WorkerRowsPerBand).Take(WorkerRowsPerBand).ToList(),
                    Vehicles = s.Vehicles.Skip((k - 1) * VehicleRowsPerBand).Take(VehicleRowsPerBand).ToList(),
                    PremixHoles = k == 1 ? s.PremixHoles : 0,
                    ActualStartTime = k == 1 ? s.ActualStartTime : null,
                    ActualEndTime = k == 1 ? s.ActualEndTime : null
                };
                result.Add(new VisualSlot(chunk, s, li, k, total, teamIndex, teamCount));
            }
        }
        return result;
    }

    /// <summary>Accepts a raw number ("5") or typed text with a unit ("5 Holes"); anything else is 0.</summary>
    private static int ParsePremixHoles(string text)
    {
        if (int.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out int holes)) return Math.Max(0, holes);
        var m = LeadingInt.Match(text);
        return m.Success && int.TryParse(m.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out holes) ? Math.Max(0, holes) : 0;
    }

    /// <summary>One duplicated worker inside a shift band: the slots involved and the exact worker cells (slot, index in slot.Workers).</summary>
    private sealed record WorkerConflict(Shifts Shift, string Worker, List<int> Slots, List<(int Slot, int Index)> Cells);

    /// <summary>
    /// Two check-in spans conflict when they start together, are both still open, or their time ranges overlap.
    /// Back-to-back spans (08:00-12:00, 12:00-17:00) do not conflict. Times are compared as exact (date-aware) offsets
    /// from the working-day start so night spans crossing midnight (22:00-02:00) and >24 h working days compare correctly.
    /// </summary>
    private static bool SpansConflict(WorkerProjectSpan a, WorkerProjectSpan b)
    {
        TimeSpan aIn = a.InOffset;
        TimeSpan bIn = b.InOffset;
        if (aIn == bIn) return true;
        if (a.OutOffset == null && b.OutOffset == null) return true;
        if (a.OutOffset == null) return aIn < b.OutOffset!.Value;
        TimeSpan aOut = a.OutOffset.Value;
        if (b.OutOffset == null) return bIn < aOut;
        TimeSpan bOut = b.OutOffset.Value;
        return aIn < bOut && bIn < aOut;
    }

    private static List<WorkerProjectSpan> SpansFor(Dictionary<(long StaffId, string ProjectId), List<WorkerProjectSpan>> spans, long staffId, string projectId) =>
        spans.TryGetValue((staffId, projectId.Trim().ToUpperInvariant()), out var list) ? list : new List<WorkerProjectSpan>();

    /// <summary>
    /// Time-aware worker duplicates per band. The same worker twice in one slot always counts; across slots of a band
    /// only when both slots have check-in spans for them and any pair of spans conflicts.
    /// </summary>
    private static List<WorkerConflict> ComputeWorkerConflicts(
        IEnumerable<DailyProjectSchedule> slots,
        Dictionary<(long StaffId, string ProjectId), List<WorkerProjectSpan>> spans,
        DateOnly? scheduleDate = null)
    {
        var result = new List<WorkerConflict>();
        var all = slots.ToList();
        foreach (var band in Bands)
        {
            var groups = all.Where(s => s.Shift == band.Shift)
                .SelectMany(s => s.Workers.Select((w, i) => (Slot: s, Name: w, Index: i)))
                .Where(x => !string.IsNullOrWhiteSpace(x.Name))
                .GroupBy(x => Roster.FindStaff(x.Name, scheduleDate) is { } st ? $"#{st.Id}" : "n:" + x.Name.Trim().ToUpperInvariant());

            foreach (var g in groups)
            {
                long? staffId = Roster.FindStaff(g.First().Name, scheduleDate)?.Id;
                var bySlot = g.GroupBy(x => x.Slot.SlotIndex).ToList();
                var hit = new HashSet<int>(bySlot.Where(s => s.Count() > 1).Select(s => s.Key));

                if (staffId.HasValue)
                {
                    var withSpans = bySlot
                        .Select(s => (Slot: s.Key, Spans: SpansFor(spans, staffId.Value, s.First().Slot.ProjectID)))
                        .Where(x => x.Spans.Count > 0).ToList();
                    for (int i = 0; i < withSpans.Count; i++)
                        for (int j = i + 1; j < withSpans.Count; j++)
                            if (withSpans[i].Spans.Any(a => withSpans[j].Spans.Any(b => SpansConflict(a, b))))
                            {
                                hit.Add(withSpans[i].Slot);
                                hit.Add(withSpans[j].Slot);
                            }
                }

                if (hit.Count == 0) continue;
                result.Add(new WorkerConflict(band.Shift, g.First().Name, hit.OrderBy(x => x).ToList(),
                    g.Where(x => hit.Contains(x.Slot.SlotIndex)).Select(x => (x.Slot.SlotIndex, x.Index)).ToList()));
            }
        }
        return result;
    }

    /// <summary>Workers double-booked within a shift band (time-aware, see <see cref="ComputeWorkerConflicts"/>), as save-blocking messages.</summary>
    internal static List<string> FindDuplicateWorkers(IEnumerable<DailyProjectSchedule> slots, DateOnly date, IEnumerable<AttendanceEntry> entries)
    {
        var list = slots.ToList();
        var spans = AttendanceRollupService.BuildSpans(entries, date, BoardContext.DayStartTime, BoardContext.NextDayStartTime, list, BoardContext.OTStartTime);
        var messages = new List<string>();
        foreach (var c in ComputeWorkerConflicts(list, spans, date))
        {
            string label = Bands.First(b => b.Shift == c.Shift).Label;
            string where = string.Join(", ", c.Slots.Select(s => $"slot {s + 1}"));
            messages.Add($"  [Project Schedule - {label}]: Worker '{c.Worker}' is assigned more than once ({where}).");
        }
        return messages;
    }

    /// <summary>Structured duplicate-worker conflicts: shift, worker, slot indexes and exact worker cells (slot index, index in <c>slot.Workers</c>).</summary>
    internal static List<(Shifts Shift, string Worker, List<int> Slots, List<(int SlotIndex, int Index)> Occurrences)> FindDuplicateWorkerConflicts(
        IEnumerable<DailyProjectSchedule> slots, DateOnly date, IEnumerable<AttendanceEntry> entries)
    {
        var list = slots.ToList();
        var spans = AttendanceRollupService.BuildSpans(entries, date, BoardContext.DayStartTime, BoardContext.NextDayStartTime, list, BoardContext.OTStartTime);
        return ComputeWorkerConflicts(list, spans, date)
            .Select(c => (c.Shift, c.Worker, c.Slots, c.Cells.Select(x => (x.Slot, x.Index)).ToList()))
            .ToList();
    }

    /// <summary>Exact header cell of a slot on a board sheet (the Premix Holes cell is one column right); (0, 0) when unknown.</summary>
    internal static (int Row, int Col) GetSlotHeaderCell(Shifts shift, int slotIndex, bool premixCol = false)
    {
        var band = Bands.FirstOrDefault(b => b.Shift == shift);
        if (band == null || slotIndex < 0) return (0, 0);
        return (band.HeaderRow, SlotColumn(slotIndex) + (premixCol ? 1 : 0));
    }

    /// <summary>
    /// Locates a board cell: section 'H' = project header, 'P' = premix cell, 'W' = worker named <paramref name="matchValue"/>,
    /// 'V' = vehicle plate. Worker / vehicle fall back to the first row of the section (e.g. merged spillover chunks). Never throws.
    /// </summary>
    internal static bool TryFindBoardCell(object wsObj, Shifts shift, int slotIndex, char section, string? matchValue, out int row, out int col)
    {
        row = 0; col = 0;
        try
        {
            var band = Bands.FirstOrDefault(b => b.Shift == shift);
            if (band == null || slotIndex < 0) return false;
            col = SlotColumn(slotIndex);
            switch (char.ToUpperInvariant(section))
            {
                case 'H': row = band.HeaderRow; return true;
                case 'P': row = band.HeaderRow; col += 1; return true;
                case 'W':
                case 'V':
                    bool worker = char.ToUpperInvariant(section) == 'W';
                    int first = worker ? band.FirstWorkerRow : band.FirstVehicleRow;
                    int last = worker ? band.LastWorkerRow : band.LastVehicleRow;
                    row = first;
                    if (!string.IsNullOrWhiteSpace(matchValue))
                    {
                        dynamic ws = wsObj;
                        string target = matchValue.Trim();
                        bool CellMatches(int r, int c)
                        {
                            string text = ((object?)ws.Cells[r, c].Value2)?.ToString()?.Trim() ?? string.Empty;
                            if (worker) text = ScheduleMatchEngine.StripPercent(text);
                            return text.Equals(target, StringComparison.OrdinalIgnoreCase);
                        }

                        for (int r = first; r <= last; r++)
                            if (CellMatches(r, col)) { row = r; return true; }

                        // Spillover continuation slots ("(2/6)", ...) of the same logical slot hold the remaining rows.
                        string baseProject = ParseHeaderParts(GetSlotHeaderText(wsObj, band.HeaderRow, slotIndex), out int baseTeam, out _, out _);
                        if (baseProject.Length > 0)
                        {
                            for (int s = slotIndex + 1; s < MaxScanSlots; s++)
                            {
                                int colS = SlotColumn(s);
                                string project = ParseHeaderParts(GetSlotHeaderText(wsObj, band.HeaderRow, s), out int team, out int chunk, out _);
                                if (chunk <= 1 || team != baseTeam || !project.Equals(baseProject, StringComparison.OrdinalIgnoreCase)) break;
                                for (int r = first; r <= last; r++)
                                    if (CellMatches(r, colS)) { row = r; col = colS; return true; }
                            }
                        }
                    }
                    return true;
            }
        }
        catch { }
        row = 0; col = 0;
        return false;
    }

    /// <summary>
    /// Slots flagged as duplicate projects. Always empty: the same project in several slots of one band is a valid
    /// "+ Add Team Slot" ("(Team 1)", "(Team 2)") layout. Kept so the highlight plumbing stays intact.
    /// </summary>
    private static HashSet<(Shifts Shift, int Slot)> DuplicateProjectSlots(IEnumerable<DailyProjectSchedule> slots) => new();

    /// <summary>Save-blocking duplicate-project messages. Always empty: several slots of one project are team slots.</summary>
    internal static List<string> FindDuplicateProjects(IEnumerable<DailyProjectSchedule> slots) => new();

    // =========================================================================
    // 4. TEAM AUTO-EXPANSION
    // =========================================================================
    /// <summary>
    /// Replaces any worker entry that names a team (and is not a staff short name) with the team leader plus every
    /// member whose Team list contains it, and copies the team's default vehicles into free vehicle rows.
    /// Duplicates across slots are intentionally allowed here; they are highlighted and block the save instead.
    /// </summary>
    internal static bool ExpandTeams(List<DailyProjectSchedule> slots, out string? notice)
    {
        notice = null;
        bool changed = false;
        var teams = BoardContext.Teams.Where(t => !string.IsNullOrWhiteSpace(t.TeamName)).ToList();
        if (teams.Count == 0) return false;

        foreach (var slot in slots)
        {
            var expanded = new List<string>();
            foreach (var entry in slot.Workers)
            {
                var team = Roster.FindStaff(entry) == null
                    ? teams.FirstOrDefault(t => t.TeamName.Trim().Equals(entry, StringComparison.OrdinalIgnoreCase))
                    : null;
                if (team == null) { expanded.Add(entry); continue; }

                changed = true;
                var members = new List<string>();
                if (!string.IsNullOrWhiteSpace(team.TeamLeader) && Roster.FindStaff(team.TeamLeader) is { } lead &&
                    Roster.IsActiveOn(lead, slot.DailyScheduleDate))
                    members.Add(lead.ShortName);
                members.AddRange(BoardContext.Preferences
                    .Where(p => p.Team.Contains(team.TeamName.Trim(), StringComparer.OrdinalIgnoreCase))
                    .Where(p => Roster.IsActiveOn(p.StaffID, slot.DailyScheduleDate))   // employed on the slot's date
                    .Select(p => Roster.NameOf(p.StaffID))
                    .Where(n => !string.IsNullOrWhiteSpace(n))
                    .OrderBy(n => n, StringComparer.OrdinalIgnoreCase));
                expanded.AddRange(members);

                foreach (var plate in team.DefaultVehicles)
                {
                    string p = plate.Trim().ToUpperInvariant();
                    if (p.Length > 0 && !slot.Vehicles.Contains(p, StringComparer.OrdinalIgnoreCase))   // >4 spill into continuation chunks
                        slot.Vehicles.Add(p);
                }
            }

            // De-duplicate inside the slot only (same worker twice in one slot is never meaningful).
            // No row cap: >10 workers / >4 vehicles expand into "(k/n)" spillover chunks (see ExpandSpillover).
            slot.Workers = expanded.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }
        return changed;
    }

    // =========================================================================
    // 5. RENDER (2D array writes, caller owns the Excel freeze)
    // =========================================================================
    /// <summary>
    /// Slots to draw for one band, left to right. With <paramref name="autoPopulate"/> (a date load) every project that is
    /// Active on the date gets a slot (iJob -> MWO -> PVT -> Other) merged with its saved row; saved rows for other projects
    /// follow. Auto-scheduled projects the user removed for this date (<see cref="_dismissedProjects"/>) are skipped.
    /// Without it (a live refresh) the slots the user currently has are kept in place.
    /// </summary>
    private static List<DailyProjectSchedule> LayoutSlots(Shifts shift, DateOnly date, IReadOnlyList<DailyProjectSchedule> slots, bool autoPopulate, BoardMode mode)
    {
        var saved = slots.Where(s => s.Shift == shift).OrderBy(s => s.SlotIndex).ToList();
        if (!autoPopulate) return saved;

        var result = new List<DailyProjectSchedule>();
        var used = new HashSet<int>();

        if (mode == BoardMode.DutiesOnly)
        {
            saved = saved.Where(IsDutySlot).ToList();
            foreach (var rule in Roster.ActiveDailyDispatchRules(shift).Where(r => r.IsDuty))
            {
                string placeholder = DailyDispatchTokens.MakePlaceholder(rule.CompanyName);
                int idx = saved.FindIndex(s => s.ProjectID.Trim().Equals(placeholder, StringComparison.OrdinalIgnoreCase));
                if (idx >= 0 && !used.Contains(idx)) { used.Add(idx); result.Add(saved[idx]); continue; }
                if (_dismissedProjects.Contains(placeholder)) continue;
                result.Add(new DailyProjectSchedule { DailyScheduleDate = date, Shift = shift, ProjectID = placeholder });
            }
            for (int i = 0; i < saved.Count; i++)
                if (!used.Contains(i)) result.Add(saved[i]);
            return result;
        }

        if (mode == BoardMode.ProjectsOnly) saved = saved.Where(s => !IsDutySlot(s)).ToList();
        var activeProjects = Roster.AutoScheduledProjectsOn(date);

        // a. Daily Dispatch slots first (LEFT of the board): saved slots for the rule's company / category (placeholder or
        //    real project, Draft included) keep their place; otherwise an unstaffed DISPATCH:<Company> placeholder is shown
        //    unless the company already has an Active matching project or the placeholder was dismissed for this date.
        foreach (var rule in Roster.ActiveDailyDispatchRules(shift).Where(r => mode != BoardMode.ProjectsOnly || !r.IsDuty))
        {
            string placeholder = DailyDispatchTokens.MakePlaceholder(rule.CompanyName);
            bool found = false;
            for (int i = 0; i < saved.Count; i++)
            {
                if (used.Contains(i)) continue;
                string id = saved[i].ProjectID.Trim();
                bool matches = id.Equals(placeholder, StringComparison.OrdinalIgnoreCase) ||
                               (Roster.FindProject(id) is { } p && Roster.MatchesDispatchRule(p, rule));
                if (!matches) continue;
                used.Add(i);
                result.Add(saved[i]);
                found = true;
            }
            if (found) continue;
            if (activeProjects.Any(p => Roster.MatchesDispatchRule(p, rule))) continue;
            if (_dismissedProjects.Contains(placeholder)) continue;
            result.Add(new DailyProjectSchedule { DailyScheduleDate = date, Shift = shift, ProjectID = placeholder });
        }

        // b. Saved unconfirmed iJobs (Pending_Proof / Draft) stay on the left too, in their saved order.
        for (int i = 0; i < saved.Count; i++)
        {
            if (used.Contains(i)) continue;
            if (DailyDispatchTokens.IsPlaceholder(saved[i].ProjectID) ||
                IsUnconfirmedStatus(Roster.FindProject(saved[i].ProjectID)?.Status))
            {
                used.Add(i);
                result.Add(saved[i]);
            }
        }

        foreach (var project in activeProjects)
        {
            if (_dismissedProjects.Contains(project.Id)) continue;
            if (result.Any(r => r.ProjectID.Trim().Equals(project.Id, StringComparison.OrdinalIgnoreCase))) continue;

            int idx = -1;
            for (int i = 0; i < saved.Count && idx < 0; i++)
                if (!used.Contains(i) && saved[i].ProjectID.Trim().Equals(project.Id, StringComparison.OrdinalIgnoreCase)) idx = i;
            if (idx >= 0) { used.Add(idx); result.Add(saved[idx]); }
            else result.Add(new DailyProjectSchedule { DailyScheduleDate = date, Shift = shift, ProjectID = project.Id });
        }
        for (int i = 0; i < saved.Count; i++)
            if (!used.Contains(i)) result.Add(saved[i]);
        return GroupTeamSlots(result);
    }

    /// <summary>Keeps the team slots of one project side by side (extra slots follow the project's first slot, in saved order).</summary>
    private static List<DailyProjectSchedule> GroupTeamSlots(List<DailyProjectSchedule> slots)
    {
        if (slots.Count < 2) return slots;
        var ordered = new List<DailyProjectSchedule>(slots.Count);
        var done = new HashSet<int>();
        for (int i = 0; i < slots.Count; i++)
        {
            if (done.Contains(i)) continue;
            ordered.Add(slots[i]);
            string id = slots[i].ProjectID.Trim();
            if (id.Length == 0) continue;
            for (int j = i + 1; j < slots.Count; j++)
                if (!done.Contains(j) && slots[j].ProjectID.Trim().Equals(id, StringComparison.OrdinalIgnoreCase)) { done.Add(j); ordered.Add(slots[j]); }
        }
        return ordered;
    }

    /// <summary>Re-seeds the in-memory manual project times from saved rows (a date load).</summary>
    internal static void SeedManualTimes(IReadOnlyList<DailyProjectSchedule> slots)
    {
        ClearManualTimes();
        foreach (var s in slots.Where(s => !string.IsNullOrWhiteSpace(s.ProjectID)))
        {
            if (s.ActualStartTime.HasValue) SetManualTime(s.Shift, s.ProjectID, isStart: true, s.ActualStartTime);
            if (s.ActualEndTime.HasValue) SetManualTime(s.Shift, s.ProjectID, isStart: false, s.ActualEndTime);
        }
    }

    /// <summary>Other-board slots get an index offset so they never collide with the current board's slot positions.</summary>
    private const int OtherBoardSlotOffset = 1000;

    private static List<DailyProjectSchedule> WithOtherBoard(List<DailyProjectSchedule> board, IReadOnlyList<DailyProjectSchedule>? other) =>
        other == null || other.Count == 0
            ? board
            : board.Concat(other.Select(s => s with { SlotIndex = OtherBoardSlotOffset + s.SlotIndex })).ToList();

    // =========================================================================
    // AUTO-ADDED UNSCHEDULED CHECK-INS (session-level, yellow until saved)
    // =========================================================================
    private sealed class AutoAddedWorkerComparer : IEqualityComparer<(Shifts Shift, string ProjectId, string WorkerName)>
    {
        public bool Equals((Shifts Shift, string ProjectId, string WorkerName) a, (Shifts Shift, string ProjectId, string WorkerName) b) =>
            a.Shift == b.Shift
            && string.Equals(a.ProjectId, b.ProjectId, StringComparison.OrdinalIgnoreCase)
            && string.Equals(a.WorkerName, b.WorkerName, StringComparison.OrdinalIgnoreCase);
        public int GetHashCode((Shifts Shift, string ProjectId, string WorkerName) k) =>
            HashCode.Combine(k.Shift, StringComparer.OrdinalIgnoreCase.GetHashCode(k.ProjectId), StringComparer.OrdinalIgnoreCase.GetHashCode(k.WorkerName));
    }

    private sealed class AutoAddedSlotComparer : IEqualityComparer<(Shifts Shift, string ProjectId)>
    {
        public bool Equals((Shifts Shift, string ProjectId) a, (Shifts Shift, string ProjectId) b) =>
            a.Shift == b.Shift && string.Equals(a.ProjectId, b.ProjectId, StringComparison.OrdinalIgnoreCase);
        public int GetHashCode((Shifts Shift, string ProjectId) k) =>
            HashCode.Combine(k.Shift, StringComparer.OrdinalIgnoreCase.GetHashCode(k.ProjectId));
    }

    private static readonly HashSet<(Shifts Shift, string ProjectId, string WorkerName)> _sessionAutoAddedWorkers = new(new AutoAddedWorkerComparer());
    private static readonly HashSet<(Shifts Shift, string ProjectId)> _sessionAutoAddedSlots = new(new AutoAddedSlotComparer());

    private const string AutoAddedNote = "⚠ Auto-added from approved check-in (unscheduled) — save to confirm.";

    internal static void ClearAutoAddedHighlights()
    {
        _sessionAutoAddedWorkers.Clear();
        _sessionAutoAddedSlots.Clear();
    }

    internal static bool IsAutoAddedWorker(Shifts shift, string projectId, string workerName) =>
        _sessionAutoAddedWorkers.Contains((shift, projectId.Trim(), workerName.Trim()));

    /// <summary>(StaffId, normalized ProjectId) of board workers that are still unconfirmed auto-adds.</summary>
    internal static HashSet<(long StaffId, string ProjectId)> GetAutoAddedWorkerKeys()
    {
        var keys = new HashSet<(long, string)>();
        foreach (var (_, projectId, workerName) in _sessionAutoAddedWorkers)
        {
            long? id = Roster.FindStaff(workerName)?.Id;
            if (id.HasValue) keys.Add((id.Value, AttendanceRollupService.NormalizeProjectId(projectId)));
        }
        return keys;
    }

    private static void PruneAutoAdded(Dictionary<Shifts, List<DailyProjectSchedule>> layouts)
    {
        _sessionAutoAddedWorkers.RemoveWhere(k =>
            !layouts.TryGetValue(k.Shift, out var list)
            || !list.Any(s => s.ProjectID.Trim().Equals(k.ProjectId, StringComparison.OrdinalIgnoreCase)
                              && s.Workers.Contains(k.WorkerName, StringComparer.OrdinalIgnoreCase)));
        _sessionAutoAddedSlots.RemoveWhere(k =>
            !layouts.TryGetValue(k.Shift, out var list)
            || !list.Any(s => s.ProjectID.Trim().Equals(k.ProjectId, StringComparison.OrdinalIgnoreCase)));
    }

    private static void AutoAddUnscheduledCheckIns(Dictionary<Shifts, List<DailyProjectSchedule>> layouts, DateOnly date,
        IReadOnlyList<AttendanceEntry> entries, IReadOnlyList<DailyProjectSchedule>? otherBoardSlots)
    {
        try
        {
            TimeSpan otOffset = AttendanceRollupService.ShiftOffset(BoardContext.OTStartTime, BoardContext.DayStartTime);
            foreach (var e in AttendanceRollupService.ApprovedFor(entries, date, BoardContext.DayStartTime, BoardContext.NextDayStartTime)
                         .Where(x => x.EntryType == AttendanceEntryType.CheckIn))
            {
                if (Roster.IsOfficeStaff(e.StaffID) || Roster.IsAdminStaff(e.StaffID)) continue;
                string project = AttendanceRollupService.EffectiveEntryProject(e);
                if (project.Length == 0
                    || project.Equals(AttendanceRollupService.OfficeProjectName, StringComparison.OrdinalIgnoreCase)
                    || StoreStaging.IsStoreStagingSlot(project)) continue;
                string workerName = Roster.NameOf(e.StaffID);
                if (string.IsNullOrWhiteSpace(workerName)) continue;

                bool Lists(DailyProjectSchedule s) =>
                    s.ProjectID.Trim().Equals(project, StringComparison.OrdinalIgnoreCase)
                    && s.Workers.Contains(workerName, StringComparer.OrdinalIgnoreCase);
                if (layouts.Values.Any(l => l.Any(Lists)) || (otherBoardSlots?.Any(Lists) ?? false)) continue;

                Shifts shift = AttendanceRollupService.ShiftOffset(e.Date, e.Time, date, BoardContext.DayStartTime) >= otOffset
                    ? Shifts.Night : Shifts.Morning;

                Shifts targetShift = shift;
                int idx = layouts[shift].FindIndex(s => s.ProjectID.Trim().Equals(project, StringComparison.OrdinalIgnoreCase));
                if (idx < 0)
                {
                    Shifts other = shift == Shifts.Night ? Shifts.Morning : Shifts.Night;
                    if (layouts.TryGetValue(other, out var otherList))
                    {
                        int oi = otherList.FindIndex(s => s.ProjectID.Trim().Equals(project, StringComparison.OrdinalIgnoreCase));
                        if (oi >= 0) { targetShift = other; idx = oi; }
                    }
                }

                if (idx >= 0)
                {
                    var list = layouts[targetShift];
                    list[idx] = list[idx] with { Workers = new List<string>(list[idx].Workers) { workerName } };
                }
                else
                {
                    layouts[shift].Add(new DailyProjectSchedule
                    {
                        DailyScheduleDate = date, Shift = shift, ProjectID = project,
                        Workers = new List<string> { workerName }
                    });
                    _sessionAutoAddedSlots.Add((shift, project));
                }
                _sessionAutoAddedWorkers.Add((targetShift, project, workerName));
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] auto-add unscheduled check-ins failed: {ex.Message}"); }
    }

    // =========================================================================
    // UNDO / REDO SNAPSHOTS (whole-board, driven by SheetMapper.CommitBoardUndo)
    // =========================================================================
    internal sealed record BoardUndoSnapshot(
        DateOnly Date,
        List<DailyProjectSchedule> ProjectSlots,
        List<DailyProjectSchedule> DutySlots,
        Dictionary<(Shifts Shift, string ProjectId), (TimeOnly? Start, TimeOnly? End)> ManualTimes,
        List<string> DismissedProjects,
        Dictionary<(string Sheet, Shifts Shift, string ProjectId, int TeamIndex), int> DrawnSpilloverChunks,
        List<(Shifts Shift, string ProjectId, string WorkerName)> AutoAddedWorkers,
        List<(Shifts Shift, string ProjectId)> AutoAddedSlots);

    private static List<DailyProjectSchedule> CloneSlots(IEnumerable<DailyProjectSchedule> src) => src.Select(CloneSlot).ToList();

    /// <summary>Deep snapshot of the live board(s) + the in-memory board state. <paramref name="dutyBoard"/> is null for legacy single-board templates.</summary>
    internal static BoardUndoSnapshot? CaptureUndoSnapshot(object? projectBoard, object? dutyBoard, DateOnly date)
    {
        if (projectBoard == null) return null;
        try
        {
            var projectSlots = CloneSlots(Read(projectBoard, date));
            var dutySlots = dutyBoard != null ? CloneSlots(Read(dutyBoard, date)) : new List<DailyProjectSchedule>();
            ExpandTeams(projectSlots, out _);
            ExpandTeams(dutySlots, out _);
            return new BoardUndoSnapshot(
                date, projectSlots, dutySlots,
                new Dictionary<(Shifts, string), (TimeOnly?, TimeOnly?)>(_manualTimes),
                _dismissedProjects.ToList(),
                new Dictionary<(string, Shifts, string, int), int>(_drawnSpilloverChunks),
                _sessionAutoAddedWorkers.ToList(),
                _sessionAutoAddedSlots.ToList());
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] undo snapshot capture failed: {ex.Message}");
            return null;
        }
    }

    private static bool SlotsEqual(List<DailyProjectSchedule> a, List<DailyProjectSchedule> b)
    {
        if (a.Count != b.Count) return false;
        for (int i = 0; i < a.Count; i++)
        {
            var x = a[i]; var y = b[i];
            if (x.Shift != y.Shift || x.SlotIndex != y.SlotIndex || x.PremixHoles != y.PremixHoles ||
                !string.Equals(x.ProjectID, y.ProjectID, StringComparison.Ordinal) ||
                !string.Equals(x.Remarks, y.Remarks, StringComparison.Ordinal) ||
                !string.Equals(x.RefProjectID, y.RefProjectID, StringComparison.OrdinalIgnoreCase) ||
                x.ActualStartTime != y.ActualStartTime || x.ActualEndTime != y.ActualEndTime ||
                x.TeamLeaderStaffID != y.TeamLeaderStaffID ||
                !x.Workers.SequenceEqual(y.Workers) || !x.Vehicles.SequenceEqual(y.Vehicles)) return false;
        }
        return true;
    }

    internal static bool SnapshotsEqual(BoardUndoSnapshot a, BoardUndoSnapshot b) =>
        a.Date == b.Date &&
        SlotsEqual(a.ProjectSlots, b.ProjectSlots) && SlotsEqual(a.DutySlots, b.DutySlots) &&
        a.ManualTimes.Count == b.ManualTimes.Count &&
        a.ManualTimes.All(kv => b.ManualTimes.TryGetValue(kv.Key, out var v) && v.Start == kv.Value.Start && v.End == kv.Value.End) &&
        a.DismissedProjects.ToHashSet(StringComparer.OrdinalIgnoreCase).SetEquals(b.DismissedProjects) &&
        a.DrawnSpilloverChunks.Count == b.DrawnSpilloverChunks.Count &&
        a.DrawnSpilloverChunks.All(kv => b.DrawnSpilloverChunks.TryGetValue(kv.Key, out int n) && n == kv.Value) &&
        a.AutoAddedWorkers.ToHashSet().SetEquals(b.AutoAddedWorkers) &&
        a.AutoAddedSlots.ToHashSet().SetEquals(b.AutoAddedSlots);

    /// <summary>Restores the in-memory board state and re-renders the Project (+ Duty) board(s). Returns false when the board is on another date.</summary>
    internal static bool RestoreUndoSnapshot(BoardUndoSnapshot snap)
    {
        try
        {
            dynamic xlApp = ExcelDna.Integration.ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return false;
            object wbObj = wb!;
            dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, SheetAliases, DefaultSheetName);
            dynamic? dutyBoard = SheetMapperHelper.ResolveSheetSafely(wbObj, DutySheetAliases, DutyDefaultSheetName);
            if (board == null) return false;
            if (ReadDate((object)board!) != snap.Date)
            {
                SheetOperations.ShowStatusConfirmation("Undo skipped: the board is showing a different date.");
                return false;
            }

            _manualTimes.Clear();
            foreach (var kv in snap.ManualTimes) _manualTimes[kv.Key] = kv.Value;
            _dismissedProjects = new HashSet<string>(snap.DismissedProjects, StringComparer.OrdinalIgnoreCase);
            _drawnSpilloverChunks.Clear();
            foreach (var kv in snap.DrawnSpilloverChunks) _drawnSpilloverChunks[kv.Key] = kv.Value;
            _sessionAutoAddedWorkers.Clear();
            foreach (var w in snap.AutoAddedWorkers) _sessionAutoAddedWorkers.Add(w);
            _sessionAutoAddedSlots.Clear();
            foreach (var s in snap.AutoAddedSlots) _sessionAutoAddedSlots.Add(s);

            var projectSlots = CloneSlots(snap.ProjectSlots);
            var dutySlots = CloneSlots(snap.DutySlots);
            SheetOperations.RunFrozen(() =>
            {
                Render((object)board!, snap.Date, projectSlots, ReadEntries((object)board!), otherBoardSlots: dutySlots);
                if (dutyBoard != null)
                    Render((object)dutyBoard!, snap.Date, dutySlots, ReadEntries((object)dutyBoard!), otherBoardSlots: projectSlots);
            });
            SheetMapper.RefreshDerived(reloadContext: false, rollup: true);
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] undo restore failed: {ex.Message}");
            return false;
        }
    }

    internal static void Render(object wsObj, DateOnly date, IReadOnlyList<DailyProjectSchedule> slots, IReadOnlyList<AttendanceEntry> entries,
        bool autoPopulate = false, BoardMode? modeOverride = null, IReadOnlyList<DailyProjectSchedule>? otherBoardSlots = null, bool seedManualTimes = true)
    {
        dynamic ws = wsObj;

        // A date load re-seeds the manual project times from the saved rows (live refreshes keep the in-memory edits).
        if (autoPopulate && seedManualTimes) SeedManualTimes(slots);

        BoardMode mode = modeOverride ?? ResolveBoardMode(wsObj);
        var layouts = Bands.ToDictionary(b => b.Shift, b => LayoutSlots(b.Shift, date, slots, autoPopulate, mode));

        // Unscheduled approved check-ins are auto-added to the board (yellow until saved).
        if (mode != BoardMode.DutiesOnly)
        {
            if (autoPopulate) { _sessionAutoAddedWorkers.Clear(); _sessionAutoAddedSlots.Clear(); }
            else PruneAutoAdded(layouts);
            AutoAddUnscheduledCheckIns(layouts, date, entries, otherBoardSlots);
        }

        // Logical slots expand into visual chunks (>10 workers or >4 vehicles spill into "(k/n)" continuation slots).
        var visuals = Bands.ToDictionary(b => b.Shift, b => ExpandSpillover(wsObj, b.Shift, layouts[b.Shift], keepDrawnChunks: !autoPopulate));

        // Always keep one blank slot on the right so a new project can be picked without widening the board by hand.
        // Only the board's rightmost column counts (a shorter band already has blank slots on its right).
        int maxCount = visuals.Values.Max(l => l.Count);
        bool lastOccupied = visuals.Values.Any(l => l.Count > 0 && l.Count == maxCount &&
            (!string.IsNullOrWhiteSpace(l[^1].Data.ProjectID) || l[^1].Data.Workers.Count > 0 || l[^1].Data.Vehicles.Count > 0));
        int slotCount = Math.Max(1, lastOccupied ? maxCount + 1 : maxCount);

        // Laid-out board (position = visual slot): feeds per-worker match breakdowns and the conflict checks below.
        var board = new List<DailyProjectSchedule>();
        var continuationSlots = new HashSet<(Shifts Shift, int Slot)>();
        foreach (var band in Bands)
        {
            var visual = visuals[band.Shift];
            for (int i = 0; i < visual.Count; i++)
            {
                var v = visual[i];
                var manual = ManualTimesFor(band.Shift, v.Data.ProjectID);
                if (v.Chunk > 1) continuationSlots.Add((band.Shift, i));
                board.Add(new DailyProjectSchedule
                {
                    DailyScheduleDate = date, Shift = band.Shift, SlotIndex = i, ProjectID = v.Data.ProjectID,
                    Workers = v.Data.Workers, Vehicles = v.Data.Vehicles,
                    ActualStartTime = manual.Start ?? v.Source.ActualStartTime,
                    ActualEndTime = manual.End ?? v.Source.ActualEndTime
                });
            }
        }

        // Blank-project (thumbprint-only) punches are attributed in memory to the worker's on-board planned project.
        var spans = AttendanceRollupService.BuildSpans(entries, date, BoardContext.DayStartTime, BoardContext.NextDayStartTime,
            WithOtherBoard(board, otherBoardSlots), BoardContext.OTStartTime);

        int drawn = DetectSlotCount(wsObj);
        int previous = Math.Max(drawn, GetSlotCount(wsObj));

        // Live refresh: snapshot the current board (old bounds, before PrepareColumns widens it) so a pending
        // Staff Skills filter on an empty worker row survives the rewrite.
        object[,]? existingGrid = null;
        int existingLastColumn = LastBoardColumnFor(wsObj);
        if (!autoPopulate)
        {
            try { existingGrid = ReadGrid(wsObj); }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] reading pending skill filters failed: {ex.Message}"); }
        }

        SetSlotCount(wsObj, slotCount);
        PrepareColumns(ws, slotCount, drawn, previous);

        int cols = slotCount * SlotWidth;
        var autoAddedWorkerCells = new HashSet<(int Row, int Col)>();
        var invalidWorkerCells = new HashSet<(int Row, int Col)>();
        var autoAddedHeaderCells = new HashSet<(int Row, int Col)>();
        foreach (var band in Bands)
        {
            var visual = visuals[band.Shift];
            var header = new object?[1, cols];
            var workers = new object?[WorkerRowsPerBand, cols];
            var vehicles = new object?[VehicleRowsPerBand, cols];
            var headerComments = new string?[slotCount];
            var typeComments = new string?[slotCount];
            var startComments = new string?[slotCount];
            var endComments = new string?[slotCount];
            var startFallback = new bool[slotCount];
            var endFallback = new bool[slotCount];
            var workerComments = new string?[WorkerRowsPerBand, slotCount];
            var vehicleComments = new string?[VehicleRowsPerBand, slotCount];
            var odoFormats = new string?[VehicleRowsPerBand, slotCount];
            var inFormats = new string?[WorkerRowsPerBand, slotCount];
            var outFormats = new string?[WorkerRowsPerBand, slotCount];
            var inFallback = new bool[WorkerRowsPerBand, slotCount];
            var outFallback = new bool[WorkerRowsPerBand, slotCount];
            var inNotes = new string?[WorkerRowsPerBand, slotCount];
            var outNotes = new string?[WorkerRowsPerBand, slotCount];
            var headerStyles = new HeaderStyle[slotCount];
            var leaderBold = new bool[slotCount];

            for (int slot = 0; slot < slotCount; slot++)
            {
                var vis = slot < visual.Count ? visual[slot] : null;
                var data = vis?.Data ?? new DailyProjectSchedule { DailyScheduleDate = date, Shift = band.Shift };
                var src = vis?.Source ?? data;
                int chunk = vis?.Chunk ?? 1;
                int chunkTotal = vis?.Total ?? 1;
                int c0 = slot * SlotWidth;

                // Same manual-time resolution as the laid-out board above (in-memory edits win over the loaded row).
                var manual = ManualTimesFor(band.Shift, data.ProjectID);
                ProjectWindow? window = data.ProjectID.Length > 0
                    ? AttendanceRollupService.WindowFor(data.ProjectID, spans, manual.Start ?? src.ActualStartTime, manual.End ?? src.ActualEndTime, BoardContext.DayStartTime)
                    : null;
                SlotContext? slotContext = data.Workers.Count > 0
                    ? ReadSlotContext(board, otherBoardSlots, date, new CellLocation(CellKind.Worker, band.Shift, slot, 0))
                    : null;

                var assignedSkills = new List<string>();
                for (int i = 0; i < WorkerRowsPerBand && i < data.Workers.Count; i++)
                {
                    string name = data.Workers[i];
                    var staff = Roster.FindStaff(name);
                    var pref = staff != null ? BoardContext.PreferenceFor(staff.Id) : null;

                    var skills = SkillsFor(staff, pref);
                    assignedSkills.AddRange(skills);

                    if (staff != null && slotContext != null)
                    {
                        var profile = new WorkerProfile(staff, pref, BoardContext.DaysWorkedEarlierThisWeek(staff.Id, date), false);
                        workerComments[i, slot] = ScheduleMatchEngine.FormatBreakdown(profile, slotContext);
                    }

                    if (_sessionAutoAddedWorkers.Contains((band.Shift, data.ProjectID.Trim(), name.Trim())))
                    {
                        autoAddedWorkerCells.Add((band.FirstWorkerRow + i, SlotColumn(slot)));
                        workerComments[i, slot] = string.IsNullOrEmpty(workerComments[i, slot])
                            ? AutoAddedNote
                            : AutoAddedNote + "\n\n" + workerComments[i, slot];
                    }

                    if (name.Length > 0)
                    {
                        string? invalidMsg = DescribeInvalidWorker(name, date);
                        if (invalidMsg != null)
                        {
                            invalidWorkerCells.Add((band.FirstWorkerRow + i, SlotColumn(slot)));
                            workerComments[i, slot] = string.IsNullOrEmpty(workerComments[i, slot])
                                ? $"⚠ {invalidMsg}"
                                : $"⚠ {invalidMsg}\n\n{workerComments[i, slot]}";
                        }
                    }

                    workers[i, c0] = name;
                    workers[i, c0 + 1] = string.Join(" ", skills.Select(BoardContext.IconFor).Where(s => s.Length > 0));
                    var resolved = staff != null && window != null
                        ? AttendanceRollupService.ResolveWorkerProjectSpan(staff.Id, data.ProjectID, spans, window)
                        : null;
                    if (resolved != null)
                    {
                        workers[i, c0 + 2] = resolved.EffectiveIn.ToTimeSpan().TotalDays;
                        workers[i, c0 + 3] = resolved.EffectiveOut.HasValue ? resolved.EffectiveOut.Value.ToTimeSpan().TotalDays : null;
                        inFormats[i, slot] = resolved.InFormat;
                        outFormats[i, slot] = resolved.OutFormat;
                        inFallback[i, slot] = resolved.InIsFallback;
                        outFallback[i, slot] = resolved.OutIsFallback;
                        inNotes[i, slot] = resolved.InNote;
                        outNotes[i, slot] = resolved.OutNote;
                        if (band.Shift == Shifts.Morning && resolved.EffectiveIn > BoardContext.LateCutOff)
                        {
                            var lateNote = $"[Yellow highlight] Late Day Work check-in (after {BoardContext.LateCutOff:HH:mm} Late Cut-Off — counts as 0.5 day).";
                            inNotes[i, slot] = string.IsNullOrEmpty(inNotes[i, slot]) ? lateNote : inNotes[i, slot] + "\n" + lateNote;
                        }
                    }
                }

                // Row 1 = Team Leader (primary Telegram contact): bold name + note on top of the match breakdown (chunk 1 only).
                if (chunk == 1 && data.Workers.Count > 0 && !string.IsNullOrWhiteSpace(data.Workers[0]))
                {
                    leaderBold[slot] = true;
                    workerComments[0, slot] = string.IsNullOrEmpty(workerComments[0, slot])
                        ? TeamLeaderNote
                        : TeamLeaderNote + "\n\n" + workerComments[0, slot];
                }

                // Keep pending skill filters (Staff Skills set, Staff Name still empty) on unassigned rows,
                // even when no worker currently matches them.
                if (existingGrid != null && SlotColumn(slot) + 1 <= existingLastColumn)
                {
                    for (int i = data.Workers.Count; i < WorkerRowsPerBand; i++)
                    {
                        int r = band.FirstWorkerRow + i;
                        if (Text(existingGrid, r, SlotColumn(slot)).Length > 0) continue;
                        string pending = Text(existingGrid, r, SlotColumn(slot) + 1);
                        if (pending.Length > 0) workers[i, c0 + 1] = pending;
                    }
                }

                var vehicleTypes = new List<VehicleType>();
                for (int i = 0; i < VehicleRowsPerBand && i < data.Vehicles.Count; i++)
                {
                    var v = Roster.FindVehicle(data.Vehicles[i]);
                    vehicles[i, c0] = data.Vehicles[i];
                    if (v != null)
                    {
                        vehicleTypes.Add(v.Type);
                        vehicles[i, c0 + 1] = BoardContext.IconFor(v.Type);
                        vehicles[i, c0 + 2] = v.Odometer > 0 ? (double)v.Odometer : EmptyOdometerDash;
                        if (v.Odometer > 0)
                            odoFormats[i, slot] = VehicleRecord.IsHourMeterType(v.Type)
                                ? RuleRegistry.OdometerHoursFormat
                                : RuleRegistry.OdometerKmFormat;
                        var eval = Roster.EvaluateVehicleOn(v, date);
                        if (!eval.IsValid) vehicleComments[i, slot] = eval.FormatComment(date);
                    }
                    else
                    {
                        vehicles[i, c0 + 2] = EmptyOdometerDash;
                        vehicleComments[i, slot] = $"⚠ Vehicle '{data.Vehicles[i]}' was not found in vehicle master.";
                    }
                }

                // Keep pending type filters (Vehicle Type set, Vehicle Plate still empty) on unassigned rows,
                // even when no vehicle currently matches them.
                if (existingGrid != null && SlotColumn(slot) + 1 <= existingLastColumn)
                {
                    for (int i = data.Vehicles.Count; i < VehicleRowsPerBand; i++)
                    {
                        int r = band.FirstVehicleRow + i;
                        if (Text(existingGrid, r, SlotColumn(slot)).Length > 0) continue;
                        string pendingType = Text(existingGrid, r, SlotColumn(slot) + 1);
                        if (pendingType.Length > 0) vehicles[i, c0 + 1] = pendingType;
                    }
                }

                // Requirements are judged on the whole logical slot (every chunk), not only this chunk's rows.
                var (reqSkills, reqTypes) = chunkTotal > 1 ? RequirementInputs(src) : (assignedSkills, vehicleTypes);
                var h = BuildHeader(data, date, reqSkills, reqTypes);
                header[0, c0] = data.ProjectID.Length > 0 ? FormatSpilloverHeader(FormatTeamHeader(h.Text, vis?.TeamIndex ?? 1, vis?.TeamCount ?? 1), chunk, chunkTotal) : h.Text;
                headerStyles[slot] = h.Style;
                if (chunk > 1)
                {
                    // Continuation chunk: blank Premix / Start / End; the project's details live on chunk 1.
                    headerComments[slot] = $"Spillover slot {chunk}/{chunkTotal} of {HeaderValueFor(data.ProjectID)} — continues the workers / vehicles of slot 1/{chunkTotal}.";
                    continue;
                }
                header[0, c0 + 1] = FormatPremixCell(data);
                headerComments[slot] = h.Comment;
                if (_sessionAutoAddedSlots.Contains((band.Shift, data.ProjectID.Trim())))
                {
                    autoAddedHeaderCells.Add((band.HeaderRow, SlotColumn(slot)));
                    headerComments[slot] = string.IsNullOrEmpty(headerComments[slot])
                        ? AutoAddedNote
                        : AutoAddedNote + "\n\n" + headerComments[slot];
                }
                typeComments[slot] = BuildProjectTypeComment(data);
                if (window != null)
                {
                    header[0, c0 + 2] = window.Start.HasValue ? window.Start.Value.ToTimeSpan().TotalDays : NoStartTimeText;
                    header[0, c0 + 3] = window.End.HasValue ? window.End.Value.ToTimeSpan().TotalDays : NoEndTimeText;
                    startComments[slot] = window.StartNote;
                    endComments[slot] = window.EndNote;
                    startFallback[slot] = window.StartIsFallback;
                    endFallback[slot] = window.EndIsFallback;
                }
            }

            WriteBlock(ws, band.HeaderRow, band.HeaderRow, header);
            WriteBlock(ws, band.FirstWorkerRow, band.LastWorkerRow, workers);
            WriteBlock(ws, band.FirstVehicleRow, band.LastVehicleRow, vehicles);

            // Team Leader row: bold only on an assigned Row 1; every other name cell is reset so formatting never bleeds.
            for (int slot = 0; slot < slotCount; slot++)
            {
                try { ws.Range[ws.Cells[band.FirstWorkerRow, SlotColumn(slot)], ws.Cells[band.LastWorkerRow, SlotColumn(slot)]].Font.Bold = false; } catch { }
                if (leaderBold[slot])
                    try { ws.Cells[band.FirstWorkerRow, SlotColumn(slot)].Font.Bold = true; } catch { }
            }

            // Header font: muted grey italic for Daily Dispatch placeholders, amber for Draft projects, automatic otherwise.
            for (int slot = 0; slot < slotCount; slot++)
            {
                try
                {
                    dynamic hc = ws.Cells[band.HeaderRow, SlotColumn(slot)];
                    switch (headerStyles[slot])
                    {
                        case HeaderStyle.Placeholder: hc.Font.Color = MutedHeaderColor; hc.Font.Italic = true; break;
                        case HeaderStyle.Draft: hc.Font.Color = DraftHeaderAmberColor; hc.Font.Italic = false; break;
                        default: hc.Font.ColorIndex = -4105; hc.Font.Italic = false; break;
                    }
                }
                catch { }
            }

            try { ws.Range[ws.Cells[band.FirstWorkerRow, FirstSlotColumn], ws.Cells[band.LastWorkerRow, FirstSlotColumn + cols - 1]].ClearComments(); } catch { }
            for (int slot = 0; slot < slotCount; slot++)
                for (int i = 0; i < WorkerRowsPerBand; i++)
                {
                    if (!string.IsNullOrEmpty(workerComments[i, slot]))
                        try { ApplySizedComment(ws.Cells[band.FirstWorkerRow + i, SlotColumn(slot)], workerComments[i, slot]!); } catch { }
                    if (!string.IsNullOrEmpty(inNotes[i, slot]))
                        try { ApplySizedComment(ws.Cells[band.FirstWorkerRow + i, SlotColumn(slot) + 2], inNotes[i, slot]!); } catch { }
                    if (!string.IsNullOrEmpty(outNotes[i, slot]))
                        try { ApplySizedComment(ws.Cells[band.FirstWorkerRow + i, SlotColumn(slot) + 3], outNotes[i, slot]!); } catch { }
                }

            // Effective check-in / check-out: source-icon NumberFormats, blue font on auto-fallback times.
            for (int slot = 0; slot < slotCount; slot++)
            {
                try
                {
                    dynamic timeBlock = ws.Range[ws.Cells[band.FirstWorkerRow, SlotColumn(slot) + 2], ws.Cells[band.LastWorkerRow, SlotColumn(slot) + 3]];
                    SetTimeFormat(timeBlock, TimeFormat, "worker time block");
                    try { timeBlock.Font.ColorIndex = -4105; } catch { }
                }
                catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] worker time block format failed: {ex.Message}"); }
                for (int i = 0; i < WorkerRowsPerBand; i++)
                {
                    if (!string.IsNullOrEmpty(inFormats[i, slot]) || inFallback[i, slot])
                        StyleTimeCell(ws.Cells[band.FirstWorkerRow + i, SlotColumn(slot) + 2], inFormats[i, slot], inFallback[i, slot]);
                    if (!string.IsNullOrEmpty(outFormats[i, slot]) || outFallback[i, slot])
                        StyleTimeCell(ws.Cells[band.FirstWorkerRow + i, SlotColumn(slot) + 3], outFormats[i, slot], outFallback[i, slot]);
                }
            }

            try { ws.Range[ws.Cells[band.FirstVehicleRow, FirstSlotColumn], ws.Cells[band.LastVehicleRow, FirstSlotColumn + cols - 1]].ClearComments(); } catch { }
            for (int slot = 0; slot < slotCount; slot++)
            {
                try { ws.Range[ws.Cells[band.FirstVehicleRow, SlotColumn(slot) + 2], ws.Cells[band.LastVehicleRow, SlotColumn(slot) + 2]].NumberFormat = "General"; } catch { }
                for (int i = 0; i < VehicleRowsPerBand; i++)
                {
                    if (!string.IsNullOrEmpty(odoFormats[i, slot]))
                        try { ws.Cells[band.FirstVehicleRow + i, SlotColumn(slot) + 2].NumberFormat = odoFormats[i, slot]; } catch { }
                    if (!string.IsNullOrEmpty(vehicleComments[i, slot]))
                        try { ApplySizedComment(ws.Cells[band.FirstVehicleRow + i, SlotColumn(slot)], vehicleComments[i, slot]!); } catch { }
                }
            }

            try { ws.Range[ws.Cells[band.HeaderRow, FirstSlotColumn], ws.Cells[band.HeaderRow, FirstSlotColumn + cols - 1]].ClearComments(); } catch { }
            for (int slot = 0; slot < slotCount; slot++)
            {
                try { ws.Cells[band.HeaderRow, SlotColumn(slot) + 1].NumberFormat = PremixHoleFormat; } catch { }
                if (!string.IsNullOrEmpty(headerComments[slot]))
                    try { ApplySizedComment(ws.Cells[band.HeaderRow, SlotColumn(slot)], headerComments[slot]!); } catch { /* comments are advisory */ }
                if (!string.IsNullOrEmpty(typeComments[slot]))
                    try { ApplySizedComment(ws.Cells[band.HeaderRow, SlotColumn(slot) + 1], typeComments[slot]!); } catch { }

                // Project Start / End: plain "hh:mm" when manual (or empty), "⚠ hh:mm" in blue when auto-filled.
                StyleTimeCell(ws.Cells[band.HeaderRow, SlotColumn(slot) + 2], startFallback[slot] ? FallbackTimeFormat : TimeFormat, startFallback[slot]);
                StyleTimeCell(ws.Cells[band.HeaderRow, SlotColumn(slot) + 3], endFallback[slot] ? FallbackTimeFormat : TimeFormat, endFallback[slot]);
                if (!string.IsNullOrEmpty(startComments[slot]))
                    try { ApplySizedComment(ws.Cells[band.HeaderRow, SlotColumn(slot) + 2], startComments[slot]!); } catch { }
                if (!string.IsNullOrEmpty(endComments[slot]))
                    try { ApplySizedComment(ws.Cells[band.HeaderRow, SlotColumn(slot) + 3], endComments[slot]!); } catch { }
            }
        }

        // Conflicts are computed from the laid-out board (position = slot), reusing the save-time logic.
        var workerCells = new HashSet<(int Row, int Col)>();
        foreach (var c in ComputeWorkerConflicts(board, spans))
        {
            var band = Bands.First(b => b.Shift == c.Shift);
            foreach (var (slot, index) in c.Cells)
                if (index < WorkerRowsPerBand) workerCells.Add((band.FirstWorkerRow + index, SlotColumn(slot)));
        }
        // Spillover chunks of one project ("STOR PJ (1/3)", "STOR PJ (2/3)") are never duplicate projects.
        var headerCells = new HashSet<(int Row, int Col)>(DuplicateProjectSlots(board.Where(b => !continuationSlots.Contains((b.Shift, b.SlotIndex))))
            .Select(d => (Bands.First(b => b.Shift == d.Shift).HeaderRow, SlotColumn(d.Slot))));

        EnsureConditionalFormats(ws, slotCount, workerCells, headerCells, autoAddedWorkerCells, autoAddedHeaderCells, invalidWorkerCells);
        EnsureWorkerListValidation(ws, date, slotCount);
    }

    /// <summary>Returns a user-facing error message when <paramref name="worker"/> cannot be assigned on <paramref name="date"/>, or null if valid.</summary>
    internal static string? DescribeInvalidWorker(string worker, DateOnly date)
    {
        var staff = Roster.FindAttendanceStaff(worker, date);
        if (staff == null)
        {
            bool isTeam = BoardContext.Teams.Any(t => t.TeamName.Trim().Equals(worker.Trim(), StringComparison.OrdinalIgnoreCase));
            return isTeam
                ? $"team '{worker}' has not been expanded into workers yet."
                : $"'{worker}' does not match any field worker or team. Check the spelling or pick a worker from the dropdown.";
        }
        if (!Roster.IsFieldDepartment(staff.Department))
            return $"'{worker}' is {staff.Department} staff and cannot be assigned to Project Schedule (only field workers can be scheduled).";
        if (!Roster.IsActiveOn(staff, date))
            return $"'{worker}' was not employed on {date:yyyy-MM-dd} ({Roster.DescribeInactive(staff, date)}).";
        return null;
    }

    /// <summary>One shared very-hidden list sheet + workbook name feeding a non-blocking list validation on every worker-name column (Excel 365 AutoComplete).</summary>
    private static void EnsureWorkerListValidation(dynamic ws, DateOnly date, int slotCount)
    {
        try
        {
            var names = Roster.ActiveOn(date)
                .Where(s => s.ShortName.Length > 0 && Roster.IsFieldDepartment(s.Department))
                .Select(s => s.ShortName)
                .Concat(BoardContext.Teams.Where(t => !string.IsNullOrWhiteSpace(t.TeamName)).Select(t => t.TeamName.Trim()))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
                .ToList();
            int count = names.Count;

            dynamic wb = ws.Parent;
            dynamic? listWs = null;
            foreach (dynamic s in wb.Worksheets)
                if (string.Equals((string)s.Name, "_ScheduleWorkerList", StringComparison.OrdinalIgnoreCase)) { listWs = s; break; }

            if (count > 0 && listWs == null)
            {
                dynamic? active = null;
                try { active = wb.ActiveSheet; } catch { }
                listWs = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
                listWs.Name = "_ScheduleWorkerList";
                listWs.Visible = 2; // xlSheetVeryHidden
                try { if (active != null) active.Activate(); } catch { }
            }

            if (listWs != null) listWs.Columns[1].ClearContents();

            if (count == 0)
            {
                foreach (var band in Bands)
                    for (int slot = 0; slot < slotCount; slot++)
                    {
                        try
                        {
                            string c = ColumnLetter(SlotColumn(slot));
                            ws.Range[$"{c}{band.FirstWorkerRow}:{c}{band.LastWorkerRow}"].Validation.Delete();
                        }
                        catch { }
                    }
                return;
            }

            var arr = new object[count, 1];
            for (int i = 0; i < count; i++) arr[i, 0] = names[i];
            listWs!.Range[listWs.Cells[1, 1], listWs.Cells[count, 1]].Value2 = arr;
            wb.Names.Add("SKSB_BoardWorkers", $"='_ScheduleWorkerList'!$A$1:$A${count}");

            foreach (var band in Bands)
            {
                for (int slot = 0; slot < slotCount; slot++)
                {
                    string nameCol = ColumnLetter(SlotColumn(slot));
                    dynamic range = ws.Range[$"{nameCol}{band.FirstWorkerRow}:{nameCol}{band.LastWorkerRow}"];
                    range.Validation.Delete();
                    range.Validation.Add(3 /* xlValidateList */, 3 /* xlValidAlertInformation */, 1 /* xlBetween */, "=SKSB_BoardWorkers");
                    range.Validation.IgnoreBlank = true;
                    range.Validation.InCellDropdown = true;
                    range.Validation.ShowInput = false;
                    range.Validation.ShowError = false;
                }
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] worker list validation failed: {ex.Message}"); }
    }

    /// <summary>Applies a time NumberFormat; if a custom (icon) format throws, retries plain "hh:mm" then NumberFormatLocal. Logs failures.</summary>
    private static void SetTimeFormat(dynamic range, string format, string what)
    {
        try { range.NumberFormat = format; return; }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] NumberFormat '{format}' failed on {what}: {ex.Message}"); }
        if (format != TimeFormat)
        {
            try { range.NumberFormat = TimeFormat; return; }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] NumberFormat '{TimeFormat}' fallback failed on {what}: {ex.Message}"); }
        }
        try { range.NumberFormatLocal = TimeFormat; }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] NumberFormatLocal '{TimeFormat}' failed on {what}: {ex.Message}"); }
    }

    /// <summary>Sets a time cell's NumberFormat (default "hh:mm") and its font: blue when auto-fallback, automatic otherwise.</summary>
    internal static void StyleTimeCell(dynamic cell, string? numberFormat, bool isFallback)
    {
        SetTimeFormat(cell, string.IsNullOrEmpty(numberFormat) ? TimeFormat : numberFormat, "time cell");
        if (isFallback) { try { cell.Font.Color = AutoFallbackBlueColor; } catch { } }
        else { try { cell.Font.ColorIndex = -4105; } catch { } }
    }

    // Excel does not reflow AutoSize for hidden comments while ScreenUpdating = false, so the box
    // is sized deterministically from text metrics (points), padded for >100% DPI font scaling.
    internal static void ApplySizedComment(dynamic cell, string text)
    {
        string normalized = text.Replace("\r\n", "\n");
        dynamic comment = cell.AddComment(normalized);

        double maxLinePt = 0.0;
        var linePts = new List<double>();
        double maxLineHeightPt = 0.0;

        // Exact GDI measurement with Excel's classic Note font (Tahoma 9pt).
        using (var bmp = new System.Drawing.Bitmap(1, 1))
        using (var g = System.Drawing.Graphics.FromImage(bmp))
        using (var noteFont = new System.Drawing.Font("Tahoma", 9f))
        {
            double ptPerPxX = 72.0 / (g.DpiX > 0 ? g.DpiX : 96f);
            double ptPerPxY = 72.0 / (g.DpiY > 0 ? g.DpiY : 96f);
            var unbounded = new System.Drawing.Size(int.MaxValue, int.MaxValue);
            const System.Windows.Forms.TextFormatFlags flags =
                System.Windows.Forms.TextFormatFlags.NoPrefix | System.Windows.Forms.TextFormatFlags.SingleLine;

            foreach (string line in normalized.Split('\n'))
            {
                string sample = line.Length == 0 ? " " : line;
                var measured = System.Windows.Forms.TextRenderer.MeasureText(g, sample, noteFont, unbounded, flags);
                double linePt = measured.Width * ptPerPxX * 1.08;
                linePts.Add(linePt);
                if (linePt > maxLinePt) maxLinePt = linePt;
                maxLineHeightPt = Math.Max(maxLineHeightPt, measured.Height * ptPerPxY);
            }
        }

        double lineHeightPt = Math.Max(11.5, maxLineHeightPt);
        const double padX = 16.0, padY = 12.0;
        double targetWidth = Math.Clamp(maxLinePt + padX, 110.0, 380.0);
        double innerWidth = Math.Max(90.0, targetWidth - padX);
        int wrappedLines = 0;
        foreach (double lp in linePts)
            wrappedLines += Math.Max(1, (int)Math.Ceiling(lp / innerWidth));
        double targetHeight = Math.Max(36.0, (wrappedLines * lineHeightPt * 1.12) + padY);

        try
        {
            dynamic shape = comment.Shape;
            shape.TextFrame.AutoSize = false;
            shape.Width = targetWidth;
            shape.Height = targetHeight;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] ApplySizedComment sizing failed: {ex.Message}");
        }
    }

    private static void WriteBlock(dynamic ws, int firstRow, int lastRow, object?[,] values)
    {
        dynamic range = ws.Range[ws.Cells[firstRow, FirstSlotColumn], ws.Cells[lastRow, LastBoardColumnFor((object)ws)]];
        range.Value2 = values;
    }

    /// <summary>
    /// Clones the prototype B:D formatting / widths (Range B4:D18 and B20:D34) into slots that are not drawn yet and
    /// clears columns left over from a previously loaded date that had more slots.
    /// </summary>
    private static void PrepareColumns(dynamic ws, int slotCount, int drawn, int previous)
    {
        try
        {
            for (int slot = Math.Max(1, drawn); slot < slotCount; slot++)
            {
                foreach (var band in Bands)
                {
                    dynamic proto = ws.Range[ws.Cells[band.HeaderRow, FirstSlotColumn], ws.Cells[band.LastVehicleRow, FirstSlotColumn + SlotWidth - 1]];
                    proto.Copy(ws.Cells[band.HeaderRow, SlotColumn(slot)]);
                }
            }
            try { dynamic xlApp = ExcelDna.Integration.ExcelDnaUtil.Application; xlApp.CutCopyMode = false; } catch { }

            try
            {
                var protoWidths = new object[SlotWidth];
                for (int k = 0; k < SlotWidth; k++)
                    protoWidths[k] = ws.Cells[1, FirstSlotColumn + k].ColumnWidth;
                for (int slot = 1; slot < slotCount; slot++)
                    for (int k = 0; k < SlotWidth; k++)
                        ws.Cells[1, SlotColumn(slot) + k].ColumnWidth = protoWidths[k];
            }
            catch (Exception wex)
            {
                AppLogger.Warn($"[ScheduleBoard] applying slot column widths failed: {wex.Message}");
            }

            if (previous > slotCount)
            {
                dynamic leftover = ws.Range[ws.Cells[FirstBoardRow, SlotColumn(slotCount)], ws.Cells[LastBoardRow, SlotColumn(previous) - 1]];
                try { leftover.ClearComments(); } catch { }
                leftover.Clear();
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] preparing board columns failed: {ex.Message}");
        }
    }

    private static object? FormatPremixCell(DailyProjectSchedule data)
    {
        if (data.ProjectID.Length == 0) return null;
        var info = Roster.FindProject(data.ProjectID);
        bool allowsPremix = info != null && info.Types.Contains(ProjectType.Road_Reinstatement);
        if (allowsPremix && data.PremixHoles > 0) return data.PremixHoles;
        if (info != null && info.Types.Count > 0)
        {
            var icons = string.Join(" ", info.Types.Select(BoardContext.IconFor).Where(s => s.Length > 0));
            if (icons.Length > 0) return icons;
        }
        return null;
    }

    private static string TypeText(VehicleType type) =>
        $"{BoardContext.IconFor(type)} {type.ToString().Replace('_', ' ')}".Trim();

    internal static List<string> SkillsOf(WorkerPreference? pref)
    {
        if (pref == null) return new List<string>();
        var list = new List<string>();
        string? primary = BoardContext.EffectivePrimarySkill(pref);
        if (primary != null) list.Add(primary);
        list.AddRange(pref.LicensedSkills);
        list.AddRange(pref.OtherSkills);
        return list.Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
    }

    /// <summary>
    /// Skills from the worker's preference row; when that row is missing or lists no skills, falls back to the
    /// default skill of their staff_master department so every field worker has at least one skill.
    /// </summary>
    internal static List<string> SkillsFor(StaffInfo? staff, WorkerPreference? pref)
    {
        var skills = SkillsOf(pref);
        if (skills.Count == 0 && staff != null)
            skills.Add(SkillCatalog.GeneralWorker);
        return skills;
    }

    // ---- header: "CODE ⚠" + requirements note (Start / End live in their own columns) -----------
    private enum HeaderStyle { Normal, Placeholder, Draft }

    private const string TeamLeaderNote = "★ Team Leader (primary Telegram contact)";

    private static (string Text, string? Comment, HeaderStyle Style) BuildHeader(
        DailyProjectSchedule data, DateOnly date, List<string> assignedSkills, List<VehicleType> assignedVehicleTypes)
    {
        if (data.ProjectID.Length == 0) return (EmptyHeaderText, null, HeaderStyle.Normal);

        if (DailyDispatchTokens.IsPlaceholder(data.ProjectID))
        {
            string company = DispatchCompanyLabel(data.ProjectID);
            if (Roster.IsDutyPlaceholder(data.ProjectID))
            {
                // Duty slots never convert into an iJob on Save: staffed = normal, unstaffed = placeholder.
                string baseText = FormatRefProjectHeader(HeaderValueFor(data.ProjectID), data.RefProjectID);
                string forRef = string.IsNullOrWhiteSpace(data.RefProjectID) ? string.Empty : $" — for {data.RefProjectID.Trim().ToUpperInvariant()}";
                return data.Workers.Count > 0 || data.Vehicles.Count > 0
                    ? (baseText, $"Duty slot ({company}){forRef}", HeaderStyle.Normal)
                    : (baseText, $"Duty slot ({company}){forRef} — assign staff or vehicles.", HeaderStyle.Placeholder);
            }
            return (HeaderValueFor(data.ProjectID),
                $"Daily Dispatch slot ({company}) — assign staff to create an iJob on Save.",
                HeaderStyle.Placeholder);
        }

        var (text, comment) = BuildProjectHeader(data, assignedSkills, assignedVehicleTypes);
        if (!IsUnconfirmedStatus(Roster.FindProject(data.ProjectID)?.Status)) return (text, comment, HeaderStyle.Normal);

        var draft = new StringBuilder("Status: Pending Proof (Unconfirmed — excluded from payroll bonuses until Pending_Claim / Completed)");
        if (date < DateOnly.FromDateTime(DateTime.Today).AddDays(-3)) draft.Append("\n⚠ Overdue Confirmation (>3 days)");
        if (!string.IsNullOrEmpty(comment)) draft.Append("\n\n").Append(comment);
        return (text, draft.ToString(), HeaderStyle.Draft);
    }

    /// <summary>Unconfirmed iJob statuses rendered with the amber badge.</summary>
    private static bool IsUnconfirmedStatus(ProjectStatus? status) =>
        status is ProjectStatus.Pending_Proof or ProjectStatus.Pending_Schedule or ProjectStatus.Draft;

    private static (string Text, string? Comment) BuildProjectHeader(
        DailyProjectSchedule data, List<string> assignedSkills, List<VehicleType> assignedVehicleTypes)
    {
        var info = Roster.FindProject(data.ProjectID);
        var (reqSkills, reqVehicles) = BoardContext.RequirementsFor(info?.Types ?? Array.Empty<ProjectType>());
        var missingSkills = reqSkills.Where(r => !assignedSkills.Contains(r, StringComparer.OrdinalIgnoreCase)).ToList();
        var missingVehicles = reqVehicles.Where(r => !assignedVehicleTypes.Contains(r)).ToList();
        bool unmet = missingSkills.Count > 0 || missingVehicles.Count > 0;

        string? comment = null;
        if (reqSkills.Count > 0 || reqVehicles.Count > 0)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"Requirements ({string.Join(", ", info?.Types ?? Array.Empty<ProjectType>())})");
            sb.AppendLine("Skills:   " + (reqSkills.Count == 0 ? "-" : string.Join(", ", reqSkills.Select(r => $"{BoardContext.IconFor(r)} {r} {(missingSkills.Contains(r) ? "✘" : "✔")}"))));
            sb.Append("Vehicles: " + (reqVehicles.Count == 0 ? "-" : string.Join(", ", reqVehicles.Select(r => $"{BoardContext.IconFor(r)} {r.ToString().Replace('_', ' ')} {(missingVehicles.Contains(r) ? "✘" : "✔")}"))));
            comment = sb.ToString();
        }

        return ($"{data.ProjectID}{(unmet ? " ⚠" : string.Empty)}", comment);
    }

    private static string? BuildProjectTypeComment(DailyProjectSchedule data)
    {
        var info = data.ProjectID.Length > 0 ? Roster.FindProject(data.ProjectID) : null;
        var types = (info?.Types ?? Array.Empty<ProjectType>()).Where(t => t != ProjectType.None).ToList();
        bool showPremix = types.Contains(ProjectType.Road_Reinstatement) && data.PremixHoles > 0;
        if (types.Count == 0 && !showPremix) return null;

        var lines = new List<string>();
        if (types.Count > 0)
        {
            lines.Add(types.Count == 1 ? "Project Type:" : "Project Types:");
            foreach (var t in types)
            {
                string icon = BoardContext.IconFor(t);
                string name = t.ToString().Replace('_', ' ');
                lines.Add(icon.Length > 0 ? $"{icon} {name}" : name);
            }
        }
        if (showPremix)
            lines.Add($"Premix Holes: {data.PremixHoles} {(data.PremixHoles == 1 ? "Hole" : "Holes")}");
        return string.Join("\n", lines);
    }

    // =========================================================================
    // 6. CONDITIONAL FORMATS (duplicate worker = red, late check-in = amber)
    // =========================================================================
    private static void AddDuplicateHighlight(dynamic ws, int row, int col)
    {
        try
        {
            dynamic fc = ws.Cells[row, col].FormatConditions.Add(2, Type.Missing, "=TRUE");   // xlExpression
            fc.Interior.Color = 13551615;   // RGB(255,199,206)
            fc.Font.Color = 393372;         // RGB(156,0,6)
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] duplicate highlight rule failed: {ex.Message}"); }
    }

    private static void AddUnscheduledHighlight(dynamic ws, int row, int col)
    {
        try
        {
            dynamic fc = ws.Cells[row, col].FormatConditions.Add(2, Type.Missing, "=TRUE");   // xlExpression
            fc.Interior.Color = 10284031;   // RGB(255,235,156)
            fc.Font.Color = 22428;          // RGB(156,87,0)
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] unscheduled highlight rule failed: {ex.Message}"); }
    }

    private static void EnsureConditionalFormats(dynamic ws, int slotCount,
        HashSet<(int Row, int Col)> workerCells, HashSet<(int Row, int Col)> headerCells,
        HashSet<(int Row, int Col)> autoAddedWorkerCells, HashSet<(int Row, int Col)> autoAddedHeaderCells,
        HashSet<(int Row, int Col)> invalidWorkerCells)
    {
        const int xlExpression = 2;
        var cutOff = BoardContext.LateCutOff;
        foreach (var band in Bands)
        {
            // Duplicate project headers: clear the header row rules, then flag only the conflicting header cells.
            try
            {
                dynamic headers = ws.Range[ws.Cells[band.HeaderRow, FirstSlotColumn], ws.Cells[band.HeaderRow, FirstSlotColumn + (slotCount * SlotWidth) - 1]];
                headers.FormatConditions.Delete();
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] clearing header rules failed: {ex.Message}"); }
            for (int slot = 0; slot < slotCount; slot++)
            {
                var hk = (band.HeaderRow, SlotColumn(slot));
                if (headerCells.Contains(hk)) AddDuplicateHighlight(ws, hk.HeaderRow, hk.Item2);
                else if (autoAddedHeaderCells.Contains(hk)) AddUnscheduledHighlight(ws, hk.HeaderRow, hk.Item2);
            }

            for (int slot = 0; slot < slotCount; slot++)
            {
                string nameCol = ColumnLetter(SlotColumn(slot));
                string inCol = ColumnLetter(SlotColumn(slot) + 2);
                string outCol = ColumnLetter(SlotColumn(slot) + 3);

                // Duplicate worker: clear stale rules, then flag only the conflicting name cells.
                try
                {
                    dynamic names = ws.Range[$"{nameCol}{band.FirstWorkerRow}:{nameCol}{band.LastWorkerRow}"];
                    names.FormatConditions.Delete();
                }
                catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] clearing duplicate rules failed: {ex.Message}"); }
                for (int r = band.FirstWorkerRow; r <= band.LastWorkerRow; r++)
                {
                    if (workerCells.Contains((r, SlotColumn(slot))) || invalidWorkerCells.Contains((r, SlotColumn(slot)))) AddDuplicateHighlight(ws, r, SlotColumn(slot));
                    else if (autoAddedWorkerCells.Contains((r, SlotColumn(slot)))) AddUnscheduledHighlight(ws, r, SlotColumn(slot));
                }

                // Effective In / Out are real time values now: clear stale rules on both (also left over from the
                // 3-column layout), then flag a late Day Work check-in on the In column only. A late check-in always
                // keeps the worker's own punch, so this never overlaps the blue auto-fallback font.
                try { ws.Range[$"{inCol}{band.FirstWorkerRow}:{outCol}{band.LastWorkerRow}"].FormatConditions.Delete(); }
                catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] clearing time rules failed: {ex.Message}"); }

                if (band.Shift != Shifts.Morning) continue;
                try
                {
                    dynamic times = ws.Range[$"{inCol}{band.FirstWorkerRow}:{inCol}{band.LastWorkerRow}"];
                    string first = $"{inCol}{band.FirstWorkerRow}";
                    dynamic late = times.FormatConditions.Add(xlExpression, Type.Missing,
                        $"=AND(ISNUMBER({first}),{first}>TIME({cutOff.Hour},{cutOff.Minute},0))");
                    late.Interior.Color = 10284031;  // RGB(255,235,156)
                    late.Font.Color = 22428;         // RGB(156,87,0)
                }
                catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] late highlight rule failed: {ex.Message}"); }
            }
        }
    }

    internal static string ColumnLetter(int column)
    {
        var sb = new StringBuilder();
        for (int c = column; c > 0; c = (c - 1) / 26) sb.Insert(0, (char)('A' + ((c - 1) % 26)));
        return sb.ToString();
    }

    // =========================================================================
    // 7. MATCH-% RANKED DROPDOWNS
    // =========================================================================
    internal static void RegisterDropdowns()
    {
        CustomDropdowns.Register(AppliesTo, BuildDropdown);
    }

    private static bool AppliesTo(dynamic cell)
    {
        if (!IsBoardSheet((object)cell.Worksheet)) return false;
        if (IsDateCell(cell) || IsDayCell(cell)) return true;   // A2: quick date picker, B2: day-of-week list

        int row = (int)cell.Row, col = (int)cell.Column;
        // The board width is dynamic: re-detect when the cell lies right of what we last saw.
        object wsCell = cell.Worksheet;
        if (col > LastBoardColumnFor(wsCell) && IsBoardArea(row, col)) SetSlotCount(wsCell, Math.Max(GetSlotCount(wsCell), DetectSlotCount(wsCell)));

        var loc = Locate(wsCell, row, col);
        return loc.Kind is CellKind.Header or CellKind.Worker or CellKind.WorkerSkill or CellKind.Vehicle or CellKind.VehicleType
            or CellKind.ProjectStart or CellKind.ProjectEnd;
    }

    private static CustomDropdownResult? BuildDropdown(dynamic cell)
    {
        object ws = cell.Worksheet;
        var loc = Locate(ws, (int)cell.Row, (int)cell.Column);
        DateOnly date = ReadDate(ws) ?? DateOnly.FromDateTime(DateTime.Today);

        if (IsDateCell(cell)) return BuildDateDropdown(date);
        if (IsDayCell(cell)) return BuildDayDropdown();

        switch (loc.Kind)
        {
            case CellKind.Header:
                return BuildHeaderDropdown(cell, date, loc);

            case CellKind.Vehicle:
                return BuildVehicleDropdown(ws, date, loc, (int)cell.Row, (int)cell.Column);

            case CellKind.Worker:
                return BuildWorkerDropdown(ws, date, loc, (int)cell.Row, (int)cell.Column);

            case CellKind.WorkerSkill:
                return BuildSkillDropdown(ws, date, loc);

            case CellKind.VehicleType:
                return BuildVehicleTypeDropdown(ws, date, loc);

            case CellKind.ProjectStart:
            case CellKind.ProjectEnd:
                return BuildProjectTimeDropdown(ws, date, loc, loc.Kind == CellKind.ProjectStart);

            default:
                return null;
        }
    }

    // ---- Project Start / End -------------------------------------------------------------------
    /// <summary>
    /// Project Start / End picks: "✕ Clear (Use Auto Fallback)" (only while a manual time is set), the punch times of the
    /// staff checked into the project (latest check-in / earliest exit marked), then the band's default and standard
    /// 30-minute times. Returns null for a slot without a project.
    /// </summary>
    private static CustomDropdownResult? BuildProjectTimeDropdown(object wsObj, DateOnly date, CellLocation loc, bool isStart)
    {
        var band = Bands.FirstOrDefault(b => b.Shift == loc.Shift);
        if (band == null) return null;
        string projectId = SlotProjectId(wsObj, band, loc.Slot);
        if (projectId.Length == 0) return null;

        var options = new List<DropdownOption>();
        var listed = new HashSet<TimeOnly>();
        int rank = 0;

        var manual = ManualTimesFor(loc.Shift, projectId);
        if ((isStart ? manual.Start : manual.End).HasValue)
            options.Add(new DropdownOption { Display = ClearTimeDisplay, Raw = ClearTimeToken, Section = rank++ });

        // Section 1: punch times of the staff on this project.
        try
        {
            var spans = AttendanceRollupService.BuildSpans(ReadEntries(wsObj), date, BoardContext.DayStartTime,
                BoardContext.NextDayStartTime, Read(wsObj, date), BoardContext.OTStartTime);
            string key = AttendanceRollupService.NormalizeProjectId(projectId);
            var punches = spans.Where(kv => kv.Key.ProjectId.Equals(key, StringComparison.OrdinalIgnoreCase))
                .SelectMany(kv => kv.Value.Select(sp => (Name: Roster.NameOf(kv.Key.StaffId, $"#{kv.Key.StaffId}"), Span: sp)))
                .ToList();

            var times = isStart
                ? punches.Select(p => (Time: p.Span.In, Offset: p.Span.InOffset, p.Name)).ToList()
                : punches.Where(p => p.Span.Out.HasValue && p.Span.OutOffset.HasValue)
                         .Select(p => (Time: p.Span.Out!.Value, Offset: p.Span.OutOffset!.Value, p.Name)).ToList();

            if (times.Count > 0)
            {
                // Start: latest check-in first (the auto fallback); End: earliest exit first.
                var groups = times.GroupBy(t => t.Time)
                    .Select(g => (Time: g.Key, Offset: g.Min(x => x.Offset), Names: g.Select(x => x.Name).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(n => n, StringComparer.OrdinalIgnoreCase).ToList()))
                    .ToList();
                groups = isStart ? groups.OrderByDescending(g => g.Offset).ToList() : groups.OrderBy(g => g.Offset).ToList();
                for (int i = 0; i < groups.Count; i++)
                {
                    var g = groups[i];
                    string tag = i == 0 ? (isStart ? " (latest)" : " (earliest)") : string.Empty;
                    if (listed.Add(g.Time))
                        options.Add(new DropdownOption { Display = $"{Hm(g.Time)} — {string.Join(", ", g.Names)}{tag}", Raw = Hm(g.Time), Section = rank++ });
                }
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] project time punch options failed: {ex.Message}"); }

        // Section 2: band default, then standard 30-minute times.
        bool night = loc.Shift == Shifts.Night;
        (TimeOnly def, int fromMin, int toMin) = (night, isStart) switch
        {
            (false, true) => (new TimeOnly(9, 0), 7 * 60, 12 * 60),
            (false, false) => (new TimeOnly(18, 0), 16 * 60, (23 * 60) + 30),
            (true, true) => (new TimeOnly(20, 0), 19 * 60, (23 * 60) + 30),
            (true, false) => (new TimeOnly(6, 0), 0, 8 * 60)
        };
        if (listed.Add(def))
            options.Add(new DropdownOption { Display = $"{Hm(def)} (Default)", Raw = Hm(def), Section = rank++ });
        for (int m = fromMin; m <= toMin; m += 30)
        {
            var t = new TimeOnly(m / 60, m % 60);
            if (listed.Add(t))
                options.Add(new DropdownOption { Display = Hm(t), Raw = Hm(t), Section = rank++ });
        }

        return new CustomDropdownResult(options, (c, opt) => ApplyProjectTimePick(c, loc, projectId, isStart, opt.Raw));
    }

    /// <summary>Stores the picked manual time (or clears it) and writes the time value so the change observer refreshes cleanly.</summary>
    private static void ApplyProjectTimePick(dynamic cell, CellLocation loc, string projectId, bool isStart, string raw)
    {
        if (raw == ClearTimeToken)
        {
            SetManualTime(loc.Shift, projectId, isStart, null);
            cell.Value2 = null;
            return;
        }
        if (!TryParseTime(raw, out var t)) return;
        SetManualTime(loc.Shift, projectId, isStart, t);
        cell.Value2 = t.ToTimeSpan().TotalDays;
        SetTimeFormat(cell, TimeFormat, "manual time cell");
    }

    /// <summary>True when (row, col) is a project-header Start / End cell (re-detects the board width when needed).</summary>
    internal static bool IsProjectTimeCell(object wsObj, int row, int col, out CellLocation loc)
    {
        if (col > LastBoardColumnFor(wsObj) && IsBoardArea(row, col)) SetSlotCount(wsObj, Math.Max(GetSlotCount(wsObj), DetectSlotCount(wsObj)));
        loc = Locate(wsObj, row, col);
        return loc.Kind is CellKind.ProjectStart or CellKind.ProjectEnd;
    }

    /// <summary>
    /// Commits a typed / cleared Project Start / End cell into <see cref="_manualTimes"/> (macro thread). Blank reverts
    /// that side to the auto fallback; an unparseable value is ignored. False when the cell is not a time cell or the
    /// slot has no project.
    /// </summary>
    internal static bool CommitManualTimeEdit(object wsObj, int row, int col)
    {
        try
        {
            if (!IsProjectTimeCell(wsObj, row, col, out var loc)) return false;
            var band = Bands.FirstOrDefault(b => b.Shift == loc.Shift);
            if (band == null) return false;
            string projectId = SlotProjectId(wsObj, band, loc.Slot);
            if (projectId.Length == 0) return false;

            bool isStart = loc.Kind == CellKind.ProjectStart;
            dynamic ws = wsObj;
            object? raw = ws.Cells[row, col].Value2;
            string? rawText = raw?.ToString()?.Trim();
            if (raw == null || string.IsNullOrWhiteSpace(rawText)
                || string.Equals(rawText, NoStartTimeText, StringComparison.OrdinalIgnoreCase)
                || string.Equals(rawText, NoEndTimeText, StringComparison.OrdinalIgnoreCase))
            {
                SetManualTime(loc.Shift, projectId, isStart, null);
                return true;
            }

            TimeOnly t;
            bool ok = raw is double d ? TryFromOADate(d, out t) : TryParseTime(raw.ToString()!, out t);
            if (ok) SetManualTime(loc.Shift, projectId, isStart, t);
            else AppLogger.Warn($"[ScheduleBoard] '{raw}' is not a valid time for {projectId} {(isStart ? "Start" : "End")}; ignored.");
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] committing project time failed: {ex.Message}");
            return false;
        }
    }

    private static string SlotProjectId(object wsObj, Band band, int slot) => ParseProjectCode(SlotHeaderText(wsObj, band, slot));

    private static string SlotHeaderText(object wsObj, Band band, int slot)
    {
        try
        {
            dynamic ws = wsObj;
            return (ws.Cells[band.HeaderRow, SlotColumn(slot)].Value2 as object)?.ToString() ?? string.Empty;
        }
        catch { return string.Empty; }
    }

    // ---- Store staging: one-way auto-pull (Store -> Project only) --------------------------------
    /// <summary>True when (row, col) lies in a slot whose header is a Store staging slot (STOR PJ / STOR KLANG).</summary>
    internal static bool IsStoreCell(object wsObj, int row, int col)
    {
        try
        {
            if (col > LastBoardColumnFor(wsObj) && IsBoardArea(row, col)) SetSlotCount(wsObj, Math.Max(GetSlotCount(wsObj), DetectSlotCount(wsObj)));
            var loc = Locate(wsObj, row, col);
            if (loc.Kind == CellKind.None) return false;
            var band = Bands.FirstOrDefault(b => b.Shift == loc.Shift);
            return band != null && StoreStaging.IsStoreStagingSlot(SlotProjectId(wsObj, band, loc.Slot));
        }
        catch { return false; }
    }

    /// <summary>
    /// Removes <paramref name="assignedWorkerNames"/> from the Store staging slots (STOR PJ / STOR KLANG) of
    /// <paramref name="shift"/> on the Duty Schedule (Daily Schedule on a legacy single-board workbook) and re-renders that
    /// board, which compacts the remaining Store workers and collapses emptied spillover columns. Returns true when any
    /// worker was pulled. Macro thread; runs inside its own Excel freeze.
    /// </summary>
    internal static bool PullWorkersFromStoreStaging(object wbObj, Shifts shift, IReadOnlyCollection<string> assignedWorkerNames)
    {
        try
        {
            if (assignedWorkerNames == null || assignedWorkerNames.Count == 0) return false;
            dynamic? dutySheet = SheetMapperHelper.ResolveSheetSafely(wbObj, DutySheetAliases, DutyDefaultSheetName);
            dynamic? target = dutySheet ?? SheetMapperHelper.ResolveSheetSafely(wbObj, SheetAliases, DefaultSheetName);
            if (target == null) return false;
            object wsObj = target!;
            DateOnly? date = ReadDate(wsObj);
            if (date == null) return false;

            var ids = new HashSet<long>();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var n in assignedWorkerNames)
            {
                string name = ScheduleMatchEngine.StripPercent((n ?? string.Empty).Trim());
                if (name.Length == 0 || PlaceholderTexts.Contains(name)) continue;
                names.Add(name);
                if (Roster.FindStaff(name) is { } st) ids.Add(st.Id);
            }
            if (names.Count == 0) return false;

            bool changed = false;
            SheetOperations.RunFrozen(() =>
            {
                var slots = Read(wsObj, date.Value);
                var pulledStores = new List<string>();
                foreach (var slot in slots.Where(s => s.Shift == shift && StoreStaging.IsStoreStagingSlot(s.ProjectID)))
                {
                    int removed = slot.Workers.RemoveAll(w =>
                        names.Contains(w.Trim()) || (Roster.FindStaff(w) is { } st && ids.Contains(st.Id)));
                    if (removed == 0) continue;
                    changed = true;
                    pulledStores.Add(slot.ProjectID.Trim().ToUpperInvariant());
                }
                if (!changed) return;

                // Collapse emptied spillover columns of the pulled Store slots (no blank continuation chunk is kept).
                string sheetKey = SheetKey(wsObj);
                foreach (var key in pulledStores)
                    foreach (var dk in _drawnSpilloverChunks.Keys.Where(k => k.Sheet == sheetKey && k.Shift == shift && (k.ProjectId == key || k.ProjectId.StartsWith(key + "\u0001", StringComparison.Ordinal))).ToList())
                        _drawnSpilloverChunks.Remove(dk);

                var sibling = SiblingBoard(wsObj) is { } sib ? Read(sib, date.Value) : null;
                Render(wsObj, date.Value, slots, ReadEntries(wsObj), otherBoardSlots: sibling);
            });
            return changed;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] pulling workers from Store staging failed: {ex.Message}");
            return false;
        }
    }

    private static List<AttendanceEntry> ReadEntries(object wsObj)
    {
        dynamic ws = wsObj;
        object wbObj = ws.Parent;
        dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, SheetMapper.EntriesAliases, "Attendance Entries");
        return entriesSheet != null
            ? ScheduleFilesCoordinator.StripProofPlaceholders(TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, SheetMapper.EntriesTableName))
            : new List<AttendanceEntry>();
    }

    private static string Hm(TimeOnly t) => t.ToString("HH:mm", CultureInfo.InvariantCulture);

    /// <summary>Time of day from an Excel serial (the fractional day; the date part is ignored).</summary>
    private static bool TryFromOADate(double d, out TimeOnly time)
    {
        time = default;
        double frac = d - Math.Floor(d);
        if (double.IsNaN(frac) || frac < 0 || frac >= 1) return false;
        long ticks = (long)Math.Round(frac * TimeSpan.TicksPerDay / TimeSpan.TicksPerMinute) * TimeSpan.TicksPerMinute;
        time = new TimeOnly(ticks % TimeSpan.TicksPerDay);
        return true;
    }

    /// <summary>Accepts "HH:mm", "H:mm", "HHmm" ("0900", "1800"), and anything <see cref="TimeOnly"/> / <see cref="DateTime"/> can parse.</summary>
    private static bool TryParseTime(string text, out TimeOnly time)
    {
        time = default;
        string s = text.Trim();
        if (s.Length == 0) return false;
        if (s.Length is 3 or 4 && s.All(char.IsDigit))
        {
            int v = int.Parse(s, CultureInfo.InvariantCulture);
            int h = v / 100, m = v % 100;
            if (h > 23 || m > 59) return false;
            time = new TimeOnly(h, m);
            return true;
        }
        if (TimeOnly.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out time)) return true;
        if (TimeOnly.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, out time)) return true;
        if (DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, out var dt)) { time = TimeOnly.FromDateTime(dt); return true; }
        return false;
    }

    private static string FormatProjectDisplay(ProjectInfo p) =>
        string.IsNullOrWhiteSpace(p.Name) ? p.Id : $"{p.Id} — {p.Name}";

    /// <summary>
    /// Project Header options, in order: "✕ Remove Slot" (only when the slot holds a project), auto-scheduled projects
    /// Active on the date, manual-only Active projects (Internal), then every other project
    /// greyed out. Section is a running rank so the order above is preserved.
    /// </summary>
    private static CustomDropdownResult BuildHeaderDropdown(dynamic cell, DateOnly date, CellLocation loc)
    {
        var options = new List<DropdownOption>();
        int rank = 0;

        string currentCode = string.Empty, currentRef = string.Empty;
        try { currentCode = ParseHeaderParts((cell.Value2 as object)?.ToString() ?? string.Empty, out currentRef, out _, out _, out _); } catch { }
        if (currentCode.Length > 0)
        {
            options.Add(new DropdownOption { Display = RemoveSlotDisplay, Raw = RemoveSlotToken, Section = rank++, IsValid = true });
            options.Add(new DropdownOption { Display = AddSpilloverDisplay, Raw = AddSpilloverToken, Section = rank++, IsValid = true });
            options.Add(new DropdownOption { Display = AddTeamSlotDisplay, Raw = AddTeamSlotToken, Section = rank++, IsValid = true });
        }

        BoardMode mode = ResolveBoardMode((object)cell.Worksheet);

        // Duty slots can carry an optional linked project tag ("Duty — STOR PJ [DP30]"); ProjectID stays "DISPATCH:STOR PJ".
        if (currentCode.Length > 0 && Roster.IsDutyPlaceholder(currentCode))
        {
            if (currentRef.Length > 0)
                options.Add(new DropdownOption { Display = ClearRefDisplay, Raw = ClearRefToken, Section = rank++, IsValid = true });
            var tagged = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in Roster.SchedulableReadyProjectsOn(date)
                         .Concat(Roster.ActiveManualProjectsOn(date).Where(p => p.Category != ProjectCategory.Internal)))
                if (tagged.Add(p.Id))
                    options.Add(new DropdownOption { Display = $"Tag Project: {FormatProjectDisplay(p)}", Raw = SetRefPrefix + p.Id, Section = rank++, IsValid = true });
        }

        // "New Daily Dispatch (Draft)": one "+ New iJob — <Company>" placeholder per active rule of this band.
        foreach (var rule in Roster.ActiveDailyDispatchRules(loc.Shift).Where(r => mode switch
                 {
                     BoardMode.DutiesOnly => r.IsDuty,
                     BoardMode.ProjectsOnly => !r.IsDuty,
                     _ => true
                 }))
        {
            string cat = (rule.Category == DailyDispatchCategory.None ? DailyDispatchCategory.iJob : rule.Category).ToString();
            options.Add(new DropdownOption
            {
                Display = $"+ New {cat} — {rule.CompanyName.Trim()}",
                Raw = DailyDispatchTokens.MakePlaceholder(rule.CompanyName),
                Section = rank++,
                IsValid = true
            });
        }

        var listed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void AddProjects(IEnumerable<ProjectInfo> projects, bool isValid, Func<ProjectInfo, string>? format = null)
        {
            foreach (var p in projects)
                if (listed.Add(p.Id))
                    options.Add(new DropdownOption { Display = (format ?? FormatProjectDisplay)(p), Raw = p.Id, Section = rank++, IsValid = isValid });
        }

        if (mode != BoardMode.DutiesOnly)
        {
            AddProjects(Roster.SchedulableReadyProjectsOn(date), isValid: true,
                p => p.ScheduleMode == ProjectScheduleMode.Ready ? $"{FormatProjectDisplay(p)} [Ready]" : FormatProjectDisplay(p));
            if (mode == BoardMode.All) AddProjects(Roster.ActiveManualProjectsOn(date), isValid: true);
            AddProjects(Roster.SchedulableOffProjectsOn(date), isValid: false, p => $"{FormatProjectDisplay(p)} (Off)");
            AddProjects(Roster.ExceptionProjectsOn(date).Where(p => mode == BoardMode.All || p.Category != ProjectCategory.Internal), isValid: false,
                p => $"{FormatProjectDisplay(p)} [⚠ {p.Status.ToString().Replace('_', ' ')}]");
        }
        else
        {
            AddProjects(Roster.ActiveManualProjectsOn(date), isValid: true);
            AddProjects(Roster.ExceptionProjectsOn(date).Where(p => p.Category == ProjectCategory.Internal), isValid: false,
                p => $"{FormatProjectDisplay(p)} [⚠ {p.Status.ToString().Replace('_', ' ')}]");
        }

        return new CustomDropdownResult(options, (c, opt) => ApplyHeaderPick(c, loc, opt.Raw, currentCode));
    }

    /// <summary>
    /// Project Header pick. "✕ Remove Slot" removes the slot (see <see cref="RemoveSlot"/>). When the picked project already
    /// sits in another slot of the same band, the two whole slot columns (header, premix, window, workers, vehicles) are
    /// swapped with two bulk 2D writes instead of creating a duplicate. Otherwise the project is written and, when the slot
    /// has no workers yet, the workers whose Planned Projects still list it (removed earlier) are restored.
    /// Runs inside the dropdown commit (events suppressed; observers are notified afterwards).
    /// </summary>
    private static void ApplyHeaderPick(dynamic cell, CellLocation loc, string pickedProjectId, string currentCode = "")
    {
        object wsObj = cell.Worksheet;
        dynamic ws = wsObj;
        var band = Bands.FirstOrDefault(b => b.Shift == loc.Shift);

        if (pickedProjectId == RemoveSlotToken)
        {
            if (band != null) RemoveSlot(ws, band, loc);
            return;
        }

        if (pickedProjectId == AddSpilloverToken)
        {
            if (band != null && currentCode.Length > 0) AddSpilloverSlot(ws, band, loc, currentCode);
            return;
        }

        if (pickedProjectId == AddTeamSlotToken)
        {
            if (band != null && currentCode.Length > 0) AddTeamSlot(ws, band, loc, currentCode);
            return;
        }

        // Linked project tag: rewrite only the header text (workers / vehicles stay), keeping (Team T) / (k/n) suffixes.
        if (pickedProjectId == ClearRefToken || pickedProjectId.StartsWith(SetRefPrefix, StringComparison.Ordinal))
        {
            if (band != null && currentCode.Length > 0)
                RetagHeaders(cell, band, loc, currentCode,
                    pickedProjectId == ClearRefToken ? string.Empty : pickedProjectId[SetRefPrefix.Length..].Trim().ToUpperInvariant());
            return;
        }

        pickedProjectId = pickedProjectId.Trim();
        _dismissedProjects.Remove(pickedProjectId);
        if (band == null) { cell.Value2 = HeaderValueFor(pickedProjectId); return; }

        int otherSlot = -1;
        try
        {
            SetSlotCount(wsObj, Math.Max(GetSlotCount(wsObj), DetectSlotCount(wsObj)));
            int slotCountNow = GetSlotCount(wsObj);
            int cols = slotCountNow * SlotWidth;
            dynamic headerRange = ws.Range[ws.Cells[band.HeaderRow, FirstSlotColumn], ws.Cells[band.HeaderRow, FirstSlotColumn + cols - 1]];
            object[,] headers = TableMapper.GetRange2DValues(headerRange, 1, cols);
            for (int s = 0; s < slotCountNow && otherSlot < 0; s++)
            {
                if (s == loc.Slot) continue;
                string code = ParseHeaderParts(headers[1, (s * SlotWidth) + 1]?.ToString() ?? string.Empty, out string otherRef, out _, out _, out _);
                // A fresh pick is un-tagged: it never swaps with a "[REF]"-tagged slot of the same duty.
                if (code.Equals(pickedProjectId.Trim(), StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(otherRef, string.Empty, StringComparison.OrdinalIgnoreCase)) otherSlot = s;
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] duplicate project lookup failed: {ex.Message}"); }

        if (otherSlot < 0)
        {
            cell.Value2 = HeaderValueFor(pickedProjectId);
            // Skip auto-restoring Planned Projects workers when the project is already on the other band
            // (e.g. creating a Night Work slot for a Day Work project), so staff can assign just one team.
            bool inOtherBand = Bands.Any(b => b.Shift != band.Shift && ProjectSlots(wsObj, b, pickedProjectId).Count > 0);
            if (!inOtherBand)
                RestorePlannedWorkers(ws, band, loc.Slot, pickedProjectId);
            return;
        }

        try
        {
            int rows = band.LastVehicleRow - band.HeaderRow + 1;
            dynamic mine = ws.Range[ws.Cells[band.HeaderRow, SlotColumn(loc.Slot)], ws.Cells[band.LastVehicleRow, SlotColumn(loc.Slot) + SlotWidth - 1]];
            dynamic theirs = ws.Range[ws.Cells[band.HeaderRow, SlotColumn(otherSlot)], ws.Cells[band.LastVehicleRow, SlotColumn(otherSlot) + SlotWidth - 1]];
            object[,] mineValues = TableMapper.GetRange2DValues(mine, rows, SlotWidth);
            object[,] theirValues = TableMapper.GetRange2DValues(theirs, rows, SlotWidth);
            mine.Value2 = theirValues;
            theirs.Value2 = mineValues;
            SheetOperations.ShowStatusConfirmation($"{pickedProjectId} was already in {band.Label} slot {otherSlot + 1}; slots {loc.Slot + 1} and {otherSlot + 1} were swapped.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] slot swap failed: {ex.Message}");
            cell.Value2 = HeaderValueFor(pickedProjectId);
        }
    }

    /// <summary>
    /// "✕ Remove Slot": asks first when workers / vehicles are assigned, records the project as dismissed for the date
    /// (so a reload does not auto-populate it again), then shifts every slot right of it one slot left in this band with a
    /// single bulk 2D read / write and clears the vacated rightmost slot. Workers keep the project in Planned Projects
    /// (grey) so re-adding it restores them (<see cref="RestorePlannedWorkers"/>).
    /// </summary>
    private static void RemoveSlot(dynamic ws, Band band, CellLocation loc)
    {
        try
        {
            SetSlotCount((object)ws, Math.Max(GetSlotCount((object)ws), DetectSlotCount((object)ws)));
            int slots = Math.Max(1, GetSlotCount((object)ws) - loc.Slot);
            int rows = band.LastVehicleRow - band.HeaderRow + 1;
            int cols = slots * SlotWidth;
            dynamic range = ws.Range[ws.Cells[band.HeaderRow, SlotColumn(loc.Slot)], ws.Cells[band.LastVehicleRow, SlotColumn(loc.Slot) + cols - 1]];
            object[,] values = TableMapper.GetRange2DValues(range, rows, cols);

            string Cell(int sheetRow, int c) => values[sheetRow - band.HeaderRow + 1, c]?.ToString()?.Trim() ?? string.Empty;
            bool IsEntry(string s) => s.Length > 0 && !PlaceholderTexts.Contains(s);

            string currentCode = ParseProjectCode(Cell(band.HeaderRow, 1));
            int workerCount = 0, vehicleCount = 0;
            for (int r = band.FirstWorkerRow; r <= band.LastWorkerRow; r++) if (IsEntry(ScheduleMatchEngine.StripPercent(Cell(r, 1)))) workerCount++;
            for (int r = band.FirstVehicleRow; r <= band.LastVehicleRow; r++) if (IsEntry(Cell(r, 1))) vehicleCount++;

            if ((workerCount > 0 || vehicleCount > 0) && !ConfirmRemoveSlot(currentCode, band, workerCount, vehicleCount)) return;

            // A spillover chunk whose project keeps other chunks in this band: remove only this chunk (never dismissed).
            ParseHeaderWithSpillover(Cell(band.HeaderRow, 1), out _, out int removedChunkTotal);
            ParseHeaderParts(Cell(band.HeaderRow, 1), out string removedRef, out int removedTeam, out _, out _);
            bool spilloverChunkOnly = currentCode.Length > 0 && removedChunkTotal > 0 &&
                SpilloverChunkSlots((object)ws, band, currentCode, removedTeam, removedRef).Any(s => s != loc.Slot);
            // Another team slot of the same project stays in the band: remove only this slot (project not dismissed).
            bool otherTeamRemains = currentCode.Length > 0 && !spilloverChunkOnly &&
                ProjectSlots((object)ws, band, currentCode).Any(p => p.Slot != loc.Slot);
            if (currentCode.Length > 0 && !spilloverChunkOnly && !otherTeamRemains) _dismissedProjects.Add(currentCode);

            var shifted = new object?[rows, cols];
            for (int r = 0; r < rows; r++)
                for (int c = 0; c < cols - SlotWidth; c++)
                    shifted[r, c] = values[r + 1, c + SlotWidth + 1];

            try { range.ClearComments(); } catch { }   // comments are re-derived by the refresh that follows the commit
            range.Value2 = shifted;

            if (spilloverChunkOnly)
            {
                RenumberSpilloverHeaders((object)ws, band, currentCode, removedTeam, removedRef);
                SheetOperations.ShowStatusConfirmation($"Removed a spillover slot of {currentCode} from {band.Label}.");
                return;
            }

            if (otherTeamRemains) RenumberTeamHeaders((object)ws, band, currentCode, removedRef);

            SheetOperations.ShowStatusConfirmation(currentCode.Length > 0 && !otherTeamRemains
                ? $"Removed {currentCode} from {band.Label} for this date."
                : $"Removed {band.Label} slot {loc.Slot + 1}.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] remove slot failed: {ex.Message}");
        }
    }

    /// <summary>Every slot of <paramref name="projectId"/> in the band (all teams / chunks), left to right, with its parsed header parts.</summary>
    private static List<(int Slot, int Team, int Chunk, int Total)> ProjectSlots(object wsObj, Band band, string projectId, string? refProjectId = null)
    {
        var result = new List<(int, int, int, int)>();
        try
        {
            dynamic ws = wsObj;
            int slotCountNow = Math.Max(GetSlotCount(wsObj), DetectSlotCount(wsObj));
            int cols = slotCountNow * SlotWidth;
            dynamic headerRange = ws.Range[ws.Cells[band.HeaderRow, FirstSlotColumn], ws.Cells[band.HeaderRow, FirstSlotColumn + cols - 1]];
            object[,] headers = TableMapper.GetRange2DValues(headerRange, 1, cols);
            for (int s = 0; s < slotCountNow; s++)
            {
                string code = ParseHeaderParts(headers[1, (s * SlotWidth) + 1]?.ToString() ?? string.Empty, out string slotRef, out int team, out int k, out int n);
                if (code.Equals(projectId.Trim(), StringComparison.OrdinalIgnoreCase) &&
                    (refProjectId == null || string.Equals(slotRef, refProjectId.Trim(), StringComparison.OrdinalIgnoreCase)))
                    result.Add((s, team, k, n));
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] project slot lookup failed: {ex.Message}"); }
        return result;
    }

    /// <summary>Slot indexes of the band whose header is a "(k/n)" spillover chunk of <paramref name="projectId"/> (and team <paramref name="teamIndex"/>), left to right.</summary>
    private static List<int> SpilloverChunkSlots(object wsObj, Band band, string projectId, int teamIndex, string? refProjectId = null) =>
        ProjectSlots(wsObj, band, projectId, refProjectId).Where(p => p.Total > 0 && p.Team == teamIndex).Select(p => p.Slot).ToList();

    /// <summary>
    /// Sets (or clears, when <paramref name="newRef"/> is empty) the " [REF]" tag of a Duty slot header, preserving its
    /// "(Team T)" / "(k/n)" suffixes; every spillover chunk of the same (project, ref, team) is retagged together.
    /// Workers / vehicles are untouched.
    /// </summary>
    private static void RetagHeaders(dynamic cell, Band band, CellLocation loc, string currentCode, string newRef)
    {
        try
        {
            dynamic ws = cell.Worksheet;
            ParseHeaderParts((cell.Value2 as object)?.ToString() ?? string.Empty, out string oldRef, out int team, out _, out int total);
            var slots = total > 0 ? SpilloverChunkSlots((object)ws, band, currentCode, team, oldRef) : new List<int>();
            if (!slots.Contains(loc.Slot)) slots.Add(loc.Slot);
            foreach (int s in slots)
            {
                dynamic hc = s == loc.Slot ? cell : ws.Cells[band.HeaderRow, SlotColumn(s)];
                ParseHeaderParts((hc.Value2 as object)?.ToString() ?? string.Empty, out _, out int t, out int k, out int n);
                string text = FormatRefProjectHeader(HeaderValueFor(currentCode), newRef);
                hc.Value2 = FormatSpilloverHeader(FormatTeamHeader(text, t, t > 0 ? 2 : 1), k, n);
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] retag header failed: {ex.Message}"); }
    }

    /// <summary>Rewrites the "(k/n)" suffixes of every spillover chunk of one (project, ref, team) in the band (a single chunk loses its suffix); "(Team T)" is kept.</summary>
    private static void RenumberSpilloverHeaders(object wsObj, Band band, string projectId, int teamIndex, string? refProjectId = null)
    {
        dynamic ws = wsObj;
        var chunkSlots = SpilloverChunkSlots(wsObj, band, projectId, teamIndex, refProjectId);
        for (int k = 0; k < chunkSlots.Count; k++)
        {
            try
            {
                dynamic hc = ws.Cells[band.HeaderRow, SlotColumn(chunkSlots[k])];
                string baseHeader = StripTeamSuffix(StripSpilloverSuffix((hc.Value2 as object)?.ToString() ?? string.Empty, out _, out _), out _).TrimEnd();
                if (baseHeader.Length == 0) baseHeader = HeaderValueFor(projectId);
                hc.Value2 = FormatSpilloverHeader(FormatTeamHeader(baseHeader, teamIndex, teamIndex > 0 ? 2 : 1), k + 1, chunkSlots.Count);
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] renumbering spillover headers failed: {ex.Message}"); }
        }
    }

    /// <summary>
    /// Renumbers the "(Team T)" suffixes of every slot of <paramref name="projectId"/> in the band by team order of appearance
    /// (the (k/n) chunk suffix of each slot is preserved). A single remaining team loses its suffix.
    /// </summary>
    private static void RenumberTeamHeaders(object wsObj, Band band, string projectId, string? refProjectId = null)
    {
        dynamic ws = wsObj;
        var slots = ProjectSlots(wsObj, band, projectId, refProjectId);
        var teamOrder = slots.Select(p => p.Team).Distinct().ToList();
        foreach (var p in slots)
        {
            try
            {
                dynamic hc = ws.Cells[band.HeaderRow, SlotColumn(p.Slot)];
                string baseHeader = StripTeamSuffix(StripSpilloverSuffix((hc.Value2 as object)?.ToString() ?? string.Empty, out _, out _), out _).TrimEnd();
                if (baseHeader.Length == 0) baseHeader = HeaderValueFor(projectId);
                hc.Value2 = FormatSpilloverHeader(FormatTeamHeader(baseHeader, teamOrder.IndexOf(p.Team) + 1, teamOrder.Count), p.Chunk, p.Total);
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleBoard] renumbering team headers failed: {ex.Message}"); }
        }
    }

    /// <summary>Widens the board by one slot and inserts a blank slot at <paramref name="insertAt"/> (bulk 2D shift of everything to its right) with header <paramref name="newHeader"/>.</summary>
    private static void InsertBlankSlot(dynamic ws, Band band, int slotCountNow, int insertAt, string newHeader)
    {
        object wsObj = ws;
        int newCount = slotCountNow + 1;
        PrepareColumns(ws, newCount, slotCountNow, slotCountNow);
        SetSlotCount(wsObj, newCount);

        int rows = band.LastVehicleRow - band.HeaderRow + 1;
        int moveSlots = newCount - insertAt;
        int cols = moveSlots * SlotWidth;
        dynamic range = ws.Range[ws.Cells[band.HeaderRow, SlotColumn(insertAt)], ws.Cells[band.LastVehicleRow, SlotColumn(insertAt) + cols - 1]];
        object[,] values = TableMapper.GetRange2DValues(range, rows, cols);
        var shifted = new object?[rows, cols];
        for (int r = 0; r < rows; r++)
            for (int c = SlotWidth; c < cols; c++)
                shifted[r, c] = values[r + 1, c - SlotWidth + 1];
        shifted[0, 0] = newHeader;
        try { range.ClearComments(); } catch { }   // comments are re-derived by the refresh that follows the commit
        range.Value2 = shifted;
    }

    /// <summary>
    /// "+ Add Spillover Slot": inserts a blank continuation chunk right after the last chunk of <paramref name="currentCode"/>
    /// in this band (slots to its right shift one slot right with a single bulk 2D read / write; the board widens by one
    /// slot), then renumbers the "(1/N)..(N/N)" headers. Runs inside the dropdown commit.
    /// </summary>
    private static void AddSpilloverSlot(dynamic ws, Band band, CellLocation loc, string currentCode)
    {
        try
        {
            object wsObj = ws;
            int slotCountNow = Math.Max(GetSlotCount(wsObj), DetectSlotCount(wsObj));
            SetSlotCount(wsObj, slotCountNow);

            // A plain header becomes chunk 1 so it is counted with the new chunk; "(Team T)" is preserved.
            dynamic mineHeader = ws.Cells[band.HeaderRow, SlotColumn(loc.Slot)];
            string rawMine = (mineHeader.Value2 as object)?.ToString() ?? string.Empty;
            string baseHeader = StripTeamSuffix(StripSpilloverSuffix(rawMine, out _, out int mineTotal), out int teamIndex).TrimEnd();
            if (baseHeader.Length == 0) baseHeader = HeaderValueFor(currentCode);
            ParseHeaderParts(rawMine, out string mineRef, out _, out _, out _);   // "[REF]" stays inside baseHeader
            string teamBase = FormatTeamHeader(baseHeader, teamIndex, teamIndex > 0 ? 2 : 1);
            if (mineTotal == 0) mineHeader.Value2 = FormatSpilloverHeader(teamBase, 1, 2);

            var chunkSlots = SpilloverChunkSlots(wsObj, band, currentCode, teamIndex, mineRef);
            int lastSlot = chunkSlots.Count > 0 ? chunkSlots.Max() : loc.Slot;

            InsertBlankSlot(ws, band, slotCountNow, lastSlot + 1, FormatSpilloverHeader(teamBase, chunkSlots.Count + 1, chunkSlots.Count + 1));

            RenumberSpilloverHeaders(wsObj, band, currentCode, teamIndex, mineRef);
            SheetOperations.ShowStatusConfirmation($"Added a spillover slot for {currentCode} in {band.Label}.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] add spillover slot failed: {ex.Message}");
        }
    }

    /// <summary>
    /// "+ Add Team Slot": inserts a blank, separate logical slot for <paramref name="currentCode"/> right after the last slot
    /// (any team / chunk) of that project in this band, then renumbers the "(Team T)" headers (a plain header becomes
    /// "(Team 1)"; each team's "(k/n)" chunk suffix is preserved). Runs inside the dropdown commit.
    /// </summary>
    private static void AddTeamSlot(dynamic ws, Band band, CellLocation loc, string currentCode)
    {
        try
        {
            object wsObj = ws;
            int slotCountNow = Math.Max(GetSlotCount(wsObj), DetectSlotCount(wsObj));
            SetSlotCount(wsObj, slotCountNow);

            dynamic mineHeader = ws.Cells[band.HeaderRow, SlotColumn(loc.Slot)];
            string rawMine = (mineHeader.Value2 as object)?.ToString() ?? string.Empty;
            ParseHeaderParts(rawMine, out string mineRef, out _, out _, out _);   // "[REF]" stays inside baseHeader

            var slots = ProjectSlots(wsObj, band, currentCode, mineRef);
            int lastSlot = slots.Count > 0 ? slots.Max(p => p.Slot) : loc.Slot;
            int nextTeamIndex = Math.Max(1, slots.Select(p => p.Team).Distinct().Count()) + 1;

            string baseHeader = StripTeamSuffix(StripSpilloverSuffix(rawMine, out _, out _), out _).TrimEnd();
            if (baseHeader.Length == 0) baseHeader = HeaderValueFor(currentCode);

            // The new slot gets "(Team N)" (a distinct team value); RenumberTeamHeaders then normalises every team header.
            InsertBlankSlot(ws, band, slotCountNow, lastSlot + 1, FormatTeamHeader(baseHeader, nextTeamIndex, nextTeamIndex));
            RenumberTeamHeaders(wsObj, band, currentCode, mineRef);
            SheetOperations.ShowStatusConfirmation($"Added team slot {nextTeamIndex} for {currentCode} in {band.Label}.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] add team slot failed: {ex.Message}");
        }
    }

    /// <summary>Yes / No confirmation with the modal-dialog exception: screen updating + events on, dropdown arrows hidden.</summary>
    private static bool ConfirmRemoveSlot(string currentCode, Band band, int workerCount, int vehicleCount)
    {
        dynamic xlApp = ExcelDna.Integration.ExcelDnaUtil.Application;
        bool? prevScreen = null, prevEvents = null;
        try { prevScreen = (bool)xlApp.ScreenUpdating; } catch { }
        try { prevEvents = (bool)xlApp.EnableEvents; } catch { }
        try
        {
            try { xlApp.ScreenUpdating = true; } catch { }
            try { xlApp.EnableEvents = true; } catch { }
            try { Arrow.HideAll(); } catch { }

            string label = currentCode.Length > 0 ? currentCode : $"slot {band.Label}";
            var answer = System.Windows.Forms.MessageBox.Show(
                $"Remove '{label}' from {band.Label}?\n({workerCount} worker(s), {vehicleCount} vehicle(s) assigned)\n\n" +
                $"Workers will remain greyed out in Daily Attendances (Planned Projects) so re-adding '{label}' restores them.",
                "Remove Slot",
                System.Windows.Forms.MessageBoxButtons.YesNo,
                System.Windows.Forms.MessageBoxIcon.Question,
                System.Windows.Forms.MessageBoxDefaultButton.Button2);
            return answer == System.Windows.Forms.DialogResult.Yes;
        }
        finally
        {
            if (prevEvents.HasValue) try { xlApp.EnableEvents = prevEvents.Value; } catch { }
            if (prevScreen.HasValue) try { xlApp.ScreenUpdating = prevScreen.Value; } catch { }
        }
    }

    /// <summary>
    /// After a project is (re-)added to an empty slot, writes the workers whose 'Daily Attendances' Planned Projects still
    /// list it (e.g. its slot was removed earlier) into the slot's Staff Name column with one bulk 2D write.
    /// No-op when the slot already has workers or no worker is planned on the project.
    /// </summary>
    private static void RestorePlannedWorkers(dynamic ws, Band band, int slot, string projectId)
    {
        try
        {
            string code = AttendanceRollupService.NormalizeProjectId(projectId);
            if (code.Length == 0) return;

            int col = SlotColumn(slot);
            dynamic workerRange = ws.Range[ws.Cells[band.FirstWorkerRow, col], ws.Cells[band.LastWorkerRow, col]];
            object[,] current = TableMapper.GetRange2DValues(workerRange, WorkerRowsPerBand, 1);
            for (int r = 1; r <= WorkerRowsPerBand; r++)
            {
                string w = ScheduleMatchEngine.StripPercent(current[r, 1]?.ToString()).Trim();
                if (w.Length > 0 && !PlaceholderTexts.Contains(w)) return;
            }

            object wbObj = ws.Parent;
            dynamic? attendanceSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, SheetMapper.MasterSheetAliases, "Daily Attendances");
            if (attendanceSheet == null) return;
            dynamic? table = TableMapper.ResolveTable(attendanceSheet, SheetMapper.MasterTableName);
            dynamic? body = table?.DataBodyRange;
            if (table == null || body == null) return;

            int rowCount = (int)body!.Rows.Count;
            int colCount = (int)table!.ListColumns.Count;
            object[,] header = TableMapper.GetRange2DValues(table.HeaderRowRange, 1, colCount);
            int idCol = -1, nameCol = -1, plannedCol = -1;
            for (int c = 1; c <= colCount; c++)
            {
                string h = header[1, c]?.ToString()?.Trim() ?? string.Empty;
                if (h.Equals("Staff ID", StringComparison.OrdinalIgnoreCase)) idCol = c;
                else if (h.Equals("Staff Name", StringComparison.OrdinalIgnoreCase)) nameCol = c;
                else if (h.Equals("Planned Projects", StringComparison.OrdinalIgnoreCase)) plannedCol = c;
            }
            if (plannedCol < 0 || (idCol < 0 && nameCol < 0)) return;

            object[,] data = TableMapper.GetRange2DValues(body, rowCount, colCount);
            var names = new List<string>();
            for (int r = 1; r <= rowCount && names.Count < WorkerRowsPerBand; r++)
            {
                if (!AttendanceRollupService.SplitProjects(data[r, plannedCol]?.ToString()).Contains(code, StringComparer.OrdinalIgnoreCase)) continue;

                StaffInfo? staff = null;
                if (idCol > 0)
                {
                    object? raw = data[r, idCol];
                    long id = raw is double d ? (long)d : long.TryParse(raw?.ToString()?.Trim(), out long parsed) ? parsed : 0;
                    if (id > 0) staff = Roster.FindStaff(id);
                }
                if (staff == null && nameCol > 0) staff = Roster.FindStaff(data[r, nameCol]?.ToString());
                if (staff == null || staff.ShortName.Length == 0) continue;   // field workers only
                if (!names.Contains(staff.ShortName, StringComparer.OrdinalIgnoreCase)) names.Add(staff.ShortName);
            }
            if (names.Count == 0) return;

            var grid = new object?[WorkerRowsPerBand, 1];
            for (int i = 0; i < names.Count; i++) grid[i, 0] = names[i];
            workerRange.Value2 = grid;
            SheetOperations.ShowStatusConfirmation($"Restored {names.Count} planned worker(s) to {code} ({band.Label}).");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] restoring planned workers failed: {ex.Message}");
        }
    }

    /// <summary>A2 quick picks: the shown date +/- one week and today, oldest first. The pick fires the normal date-change flow.</summary>
    private static CustomDropdownResult BuildDateDropdown(DateOnly shown)
    {
        DateOnly today = DateOnly.FromDateTime(DateTime.Today);
        var options = Enumerable.Range(-7, 15).Select(o => shown.AddDays(o)).Append(today).Distinct().OrderBy(d => d)
            .Select((d, i) => new DropdownOption
            {
                Display = d.ToString("ddd dd MMM yyyy", CultureInfo.InvariantCulture) + (d == today ? "  (Today)" : d == shown ? "  (Shown)" : string.Empty),
                Raw = d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                Section = i
            }).ToList();

        return new CustomDropdownResult(options, (c, opt) =>
            c.Value2 = DateOnly.ParseExact(opt.Raw, "yyyy-MM-dd", CultureInfo.InvariantCulture).ToDateTime(TimeOnly.MinValue).ToOADate());
    }

    /// <summary>B2 picks: Monday..Sunday (the <see cref="Days"/> enum). The pick fires the normal day-change flow.</summary>
    private static CustomDropdownResult BuildDayDropdown()
    {
        var options = Enum.GetValues<Days>().Where(d => d != Days.None)
            .Select((d, i) => new DropdownOption { Display = d.ToString(), Raw = d.ToString(), Section = i }).ToList();
        return new CustomDropdownResult(options, (c, opt) => c.Value2 = opt.Raw);
    }

    /// <summary>
    /// Vehicle Plate picks. Pending type filter: Vehicle Type (col + 1) holds a type while Vehicle Plate is still empty.
    /// Vehicles of another type are greyed out and sorted last, but remain pickable.
    /// </summary>
    private static CustomDropdownResult BuildVehicleDropdown(object wsObj, DateOnly date, CellLocation loc, int row, int col)
    {
        var slot = ReadSlotContext(wsObj, date, loc);

        string? typeFilter = null;
        try
        {
            dynamic ws = wsObj;
            string plateText = ((ws.Cells[row, col].Value2 as object)?.ToString() ?? string.Empty).Trim();
            string typeText = ((ws.Cells[row, col + 1].Value2 as object)?.ToString() ?? string.Empty).Trim();
            if (plateText.Length == 0 && typeText.Length > 0) typeFilter = typeText;
        }
        catch { /* filter is advisory */ }

        var ranked = Roster.Vehicles
            .Select(v =>
            {
                var eval = Roster.EvaluateVehicleOn(v, date);
                string label = v.Plate;
                if (v.Type != VehicleType.None)
                {
                    string typeName = v.Type.ToString().Replace('_', ' ');
                    string icon = BoardContext.IconFor(v.Type);
                    label = icon.Length > 0 ? $"{icon} {v.Plate} — {typeName}" : $"{v.Plate} — {typeName}";
                }
                if (!eval.IsValid) label = $"{label} ({eval.ShortNote})";
                bool isMismatch = typeFilter != null && !MatchesTypeFilter(v.Type, typeFilter);
                return (Vehicle: v, Display: label, IsMismatch: isMismatch, IsInvalid: !eval.IsValid || isMismatch);
            })
            .OrderBy(x => x.IsInvalid ? 1 : 0)
            .ThenBy(x => x.IsMismatch ? 1 : 0)
            .ThenBy(x => slot.RequiredVehicleTypes.Contains(x.Vehicle.Type) ? 0 : 1)
            .ThenBy(x => x.Vehicle.Plate, NaturalStringComparer.Instance)
            .Select((x, i) => new DropdownOption { Display = x.Display, Raw = x.Vehicle.Plate, Section = i, IsValid = !x.IsInvalid })
            .ToList();
        return new CustomDropdownResult(ranked, (c, opt) => c.Value2 = opt.Raw);
    }

    private const string TeamPrefix = "T:";
    private const string StaffPrefix = "S:";

    /// <summary>Icon of the worker's first available skill (falls back to General Worker); used in the Staff Name dropdown.</summary>
    private static string PrimarySkillIconFor(StaffInfo staff, WorkerPreference? pref)
    {
        var skills = SkillsFor(staff, pref);
        string skill = skills.Count > 0 ? skills[0] : SkillCatalog.GeneralWorker;
        string icon = BoardContext.IconFor(skill);
        return icon.Length > 0 ? icon : SkillCatalog.GeneralWorkerIcon;
    }

    private static CustomDropdownResult BuildWorkerDropdown(object wsObj, DateOnly date, CellLocation loc, int row, int col)
    {
        var slot = ReadSlotContext(wsObj, date, loc);
        var scored = new List<(string Display, string Raw, int Percent, bool Blocked, string SortName, int TextRank)>();

        // Pending skill filter: Staff Skills (col + 1) holds a skill while Staff Name is still empty. Workers / teams
        // without that skill are greyed out and sorted last, but remain pickable.
        string? skillFilter = null;
        string nameText = string.Empty;
        try
        {
            dynamic ws = wsObj;
            nameText = ((ws.Cells[row, col].Value2 as object)?.ToString() ?? string.Empty).Trim();
            string skillText = ((ws.Cells[row, col + 1].Value2 as object)?.ToString() ?? string.Empty).Trim();
            if (nameText.Length == 0 && skillText.Length > 0) skillFilter = skillText;
        }
        catch { /* filter is advisory */ }

        var profiles = new Dictionary<long, WorkerProfile>();
        foreach (var s in Roster.ActiveOn(date).Where(s => s.ShortName.Length > 0))
        {
            profiles[s.Id] = new WorkerProfile(s, BoardContext.PreferenceFor(s.Id), BoardContext.DaysWorkedEarlierThisWeek(s.Id, date), false);
            var r = ScheduleMatchEngine.Score(profiles[s.Id], slot);
            bool blocked = r.Blocked || (skillFilter != null && !MatchesSkillFilter(s, skillFilter));
            var inactive = BoardContext.DescribeInactivePrimarySkillLicense(profiles[s.Id].Preference, date);
            string icon = PrimarySkillIconFor(s, profiles[s.Id].Preference);
            string label = icon.Length > 0 ? $"{icon} {s.ShortName}" : s.ShortName;
            string display = ScheduleMatchEngine.WithPercent(label, r.Percent) + (inactive != null ? $" ({inactive.Value.ShortNote})" : string.Empty);
            int textRank = nameText.Length == 0 ? 4 : new[] { s.ShortName, s.FullName, s.DbShortName, s.Nickname }
                .Where(f => !string.IsNullOrWhiteSpace(f)).Select(f => ComputeTextMatchRank(f!, nameText)).DefaultIfEmpty(4).Min();
            scored.Add((display, StaffPrefix + s.ShortName, r.Percent, blocked, s.ShortName, textRank));
        }

        foreach (var team in BoardContext.Teams.Where(t => !string.IsNullOrWhiteSpace(t.TeamName)))
        {
            var members = BoardContext.Preferences
                .Where(p => p.Team.Contains(team.TeamName.Trim(), StringComparer.OrdinalIgnoreCase))
                .Select(p => profiles.TryGetValue(p.StaffID, out var wp) ? wp : null)
                .Where(wp => wp != null).Select(wp => wp!).ToList();
            var r = ScheduleMatchEngine.ScoreTeam(members, slot);
            bool blocked = r.Blocked || (skillFilter != null && !members.Any(m => MatchesSkillFilter(m.Staff, skillFilter)));
            scored.Add((ScheduleMatchEngine.WithPercent(team.TeamName.Trim(), r.Percent), TeamPrefix + team.TeamName.Trim(), r.Percent, blocked, team.TeamName.Trim(),
                nameText.Length == 0 ? 4 : ComputeTextMatchRank(team.TeamName.Trim(), nameText)));
        }

        IEnumerable<(string Display, string Raw, int Percent, bool Blocked, string SortName, int TextRank)> sorted = nameText.Length > 0
            ? scored.OrderBy(x => x.TextRank).ThenBy(x => x.Blocked ? 1 : 0).ThenByDescending(x => x.Percent)
                .ThenBy(x => x.SortName, StringComparer.OrdinalIgnoreCase)
            : scored.OrderBy(x => x.Blocked ? 1 : 0).ThenByDescending(x => x.Percent)
                .ThenBy(x => x.SortName, StringComparer.OrdinalIgnoreCase);

        var ordered = sorted
            .Select((x, i) => new DropdownOption { Display = x.Display, Raw = x.Raw, Section = i, IsValid = !x.Blocked })
            .ToList();

        // Commit strips the "[XX%] " prefix; a team name is expanded by the sheet-change observer.
        return new CustomDropdownResult(ordered, (c, opt) =>
            c.Value2 = ScheduleMatchEngine.StripPercent(opt.Raw.StartsWith(TeamPrefix, StringComparison.Ordinal) || opt.Raw.StartsWith(StaffPrefix, StringComparison.Ordinal)
                ? opt.Raw[2..]
                : opt.Raw));
    }

    /// <summary>0 exact, 1 prefix, 2 word-start (after space - _ /), 3 contains, 4 no match.</summary>
    private static int ComputeTextMatchRank(string candidate, string query)
    {
        if (string.IsNullOrEmpty(candidate) || string.IsNullOrEmpty(query)) return 4;
        if (candidate.Equals(query, StringComparison.OrdinalIgnoreCase)) return 0;
        if (candidate.StartsWith(query, StringComparison.OrdinalIgnoreCase)) return 1;
        if (HasWordStart(candidate, query)) return 2;
        return candidate.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0 ? 3 : 4;
    }

    private static bool HasWordStart(string candidate, string query)
    {
        for (int i = 1; i < candidate.Length; i++)
            if ((candidate[i - 1] is ' ' or '-' or '_' or '/') &&
                string.Compare(candidate, i, query, 0, query.Length, StringComparison.OrdinalIgnoreCase) == 0 &&
                i + query.Length <= candidate.Length)
                return true;
        return false;
    }

    internal static bool IsWorkerCell(object wsObj, int row, int col) => Locate(wsObj, row, col).Kind == CellKind.Worker;

    /// <summary>Completes a typed worker/team name when exactly one active worker or team matches. Returns true when the cell was rewritten.</summary>
    internal static bool TryAutoCompleteWorkerCell(object wsObj, int row, int col)
    {
        var date = ReadDate(wsObj);
        if (date == null) return false;
        dynamic ws = wsObj;
        string text = ((ws.Cells[row, col].Value2 as object)?.ToString() ?? string.Empty).Trim();
        if (text.Length == 0) return false;

        var workers = Roster.ActiveOn(date.Value).Where(s => s.ShortName.Length > 0).ToList();
        var teams = BoardContext.Teams.Where(t => !string.IsNullOrWhiteSpace(t.TeamName)).Select(t => t.TeamName.Trim()).ToList();

        if (workers.Any(s => s.ShortName.Equals(text, StringComparison.OrdinalIgnoreCase)) ||
            teams.Any(t => t.Equals(text, StringComparison.OrdinalIgnoreCase))) return false;

        static IEnumerable<string> Fields(StaffInfo s, bool full, bool db, bool nick)
        {
            yield return s.ShortName;
            if (full) yield return s.FullName;
            if (db) yield return s.DbShortName;
            if (nick) yield return s.Nickname;
        }

        string? Unique(Func<StaffInfo, bool> workerHit, Func<string, bool> teamHit)
        {
            var hits = workers.Where(workerHit).Select(s => s.ShortName)
                .Concat(teams.Where(teamHit))
                .Distinct(StringComparer.OrdinalIgnoreCase).Take(2).ToList();
            return hits.Count == 1 ? hits[0] : null;
        }

        bool Eq(string? f) => !string.IsNullOrWhiteSpace(f) && f.Trim().Equals(text, StringComparison.OrdinalIgnoreCase);
        bool Pre(string? f) => !string.IsNullOrWhiteSpace(f) && f.Trim().StartsWith(text, StringComparison.OrdinalIgnoreCase);
        bool Word(string? f) => !string.IsNullOrWhiteSpace(f) && (Pre(f) || HasWordStart(f.Trim(), text));
        bool Sub(string? f) => !string.IsNullOrWhiteSpace(f) && f.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0;

        string? match =
            Unique(s => Eq(s.DbShortName) || Eq(s.Nickname) || Eq(s.FullName), _ => false)
            ?? Unique(s => Fields(s, false, true, true).Any(Pre), Pre)
            ?? Unique(s => Fields(s, true, true, true).Any(Word), Word)
            ?? Unique(s => Fields(s, true, true, true).Any(Sub), Sub);
        if (match == null) return false;

        dynamic app = ws.Application;
        bool prev = true;
        try { prev = (bool)app.EnableEvents; } catch { }
        try
        {
            try { app.EnableEvents = false; } catch { }
            ws.Cells[row, col].Value2 = match;
        }
        finally
        {
            try { app.EnableEvents = prev; } catch { }
        }
        return true;
    }

    // ---- Staff Skills <-> Staff Name -------------------------------------------------------------
    private static bool HasSkill(StaffInfo staff, string skill) =>
        SkillsFor(staff, BoardContext.PreferenceFor(staff.Id)).Contains(skill, StringComparer.OrdinalIgnoreCase);

    /// <summary>True when the worker holds a skill whose name or unicode icon equals the pending Staff Skills filter text.</summary>
    private static bool MatchesSkillFilter(StaffInfo staff, string filter) =>
        SkillsFor(staff, BoardContext.PreferenceFor(staff.Id)).Any(skill =>
            skill.Equals(filter, StringComparison.OrdinalIgnoreCase) ||
            BoardContext.IconFor(skill).Equals(filter, StringComparison.OrdinalIgnoreCase));

    private static CustomDropdownResult BuildSkillDropdown(object wsObj, DateOnly date, CellLocation loc)
    {
        var slot = ReadSlotContext(wsObj, date, loc);
        var configured = BoardContext.AllConfiguredSkills();
        var allowed = new HashSet<string>(configured, StringComparer.OrdinalIgnoreCase);
        var required = slot.RequiredSkills.Where(s => !string.IsNullOrWhiteSpace(s) && allowed.Contains(s.Trim())).ToList();
        var others = configured
            .Where(s => !required.Contains(s, StringComparer.OrdinalIgnoreCase))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(s => s, StringComparer.OrdinalIgnoreCase);

        var options = required.Concat(others).Distinct(StringComparer.OrdinalIgnoreCase)
            .Select((s, i) => new DropdownOption { Display = $"{BoardContext.IconFor(s)} {s}".Trim(), Raw = s, Section = i })
            .ToList();

        return new CustomDropdownResult(options, (c, opt) => ApplySkillPick(c, opt.Raw));
    }

    /// <summary>
    /// A skill pick never auto-picks a worker. If the Staff Name cell (col - 1) already holds a worker with the skill it
    /// is kept; otherwise Staff Name is cleared and the skill stays as a pending filter for the Staff Name dropdown
    /// (<see cref="BuildWorkerDropdown"/>). The caller's change notification queues the refresh that derives icons.
    /// </summary>
    private static void ApplySkillPick(dynamic cell, string skill)
    {
        _suppressNextHelperClear = true;   // this commit must never be read as the user clearing the row
        object ws = cell.Worksheet;
        int row = (int)cell.Row, col = (int)cell.Column;
        dynamic nameCell = ((dynamic)ws).Cells[row, col - 1];

        string current = ScheduleMatchEngine.StripPercent((nameCell.Value2 as object)?.ToString());
        var existing = Roster.FindStaff(current);
        if (existing == null || !HasSkill(existing, skill))
            nameCell.ClearContents();

        // The clicked cell must stay non-empty or the change observer reads it as "cleared".
        string icon = BoardContext.IconFor(skill);
        cell.Value2 = icon.Length > 0 ? icon : skill;
    }

    // ---- Vehicle Type <-> Vehicle Plate ----------------------------------------------------------
    /// <summary>True when the pending Vehicle Type filter text is the type's unicode icon, its name, or legacy "Icon Name" text.</summary>
    private static bool MatchesTypeFilter(VehicleType type, string filter) =>
        BoardContext.IconFor(type).Equals(filter, StringComparison.OrdinalIgnoreCase) ||
        type.ToString().Replace('_', ' ').Equals(filter.Replace('_', ' '), StringComparison.OrdinalIgnoreCase) ||
        TypeText(type).Equals(filter, StringComparison.OrdinalIgnoreCase);

    private static CustomDropdownResult BuildVehicleTypeDropdown(object wsObj, DateOnly date, CellLocation loc)
    {
        var slot = ReadSlotContext(wsObj, date, loc);
        var options = Enum.GetValues<VehicleType>().Where(t => t != VehicleType.None)
            .OrderBy(t => slot.RequiredVehicleTypes.Contains(t) ? 0 : 1)
            .ThenBy(t => t.ToString(), StringComparer.OrdinalIgnoreCase)
            .Select((t, i) => new DropdownOption { Display = TypeText(t), Raw = t.ToString(), Section = i })
            .ToList();

        return new CustomDropdownResult(options, (c, opt) => ApplyTypePick(c, opt.Raw));
    }

    /// <summary>
    /// Mirrors <see cref="ApplySkillPick"/>: a type pick never auto-picks a vehicle. If the Vehicle Plate cell (col - 1)
    /// already holds a vehicle of that type it is kept; otherwise Vehicle Plate is cleared and the type stays as a
    /// pending filter for the Vehicle Plate dropdown (<see cref="BuildVehicleDropdown"/>).
    /// </summary>
    private static void ApplyTypePick(dynamic cell, string typeName)
    {
        _suppressNextHelperClear = true;   // this commit must never be read as the user clearing the row
        if (!Enum.TryParse<VehicleType>(typeName, true, out var type) || type == VehicleType.None) return;

        object ws = cell.Worksheet;
        int row = (int)cell.Row, col = (int)cell.Column;
        dynamic plateCell = ((dynamic)ws).Cells[row, col - 1];

        string current = ((plateCell.Value2 as object)?.ToString() ?? string.Empty).Trim();
        var existing = Roster.FindVehicle(current);
        if (existing == null || existing.Type != type)
            plateCell.ClearContents();

        // The clicked cell must stay non-empty or the change observer reads it as "cleared".
        string icon = BoardContext.IconFor(type);
        cell.Value2 = icon.Length > 0 ? icon : TypeText(type);
    }

    // ---- clearing a helper cell clears its lead cell ---------------------------------------------
    /// <summary>Set by <see cref="ApplySkillPick"/> / <see cref="ApplyTypePick"/>; the next helper-cell change is a dropdown commit, not a clear.</summary>
    private static bool _suppressNextHelperClear;

    /// <summary>True when (row, col) is a project-header Premix cell on the board.</summary>
    internal static bool IsPremixCell(object wsObj, int row, int col)
    {
        if (col > LastBoardColumnFor(wsObj) && IsBoardArea(row, col)) SetSlotCount(wsObj, Math.Max(GetSlotCount(wsObj), DetectSlotCount(wsObj)));
        return Locate(wsObj, row, col).Kind == CellKind.Premix;
    }

    /// <summary>Notice text when a positive premix value was typed on a project that is not Road_Reinstatement; otherwise null.</summary>
    internal static string? GetRejectedPremixNotice(object wsObj, int row, int col)
    {
        try
        {
            dynamic ws = wsObj;
            string premixText = (ws.Cells[row, col].Value2 as object)?.ToString() ?? string.Empty;
            if (ParsePremixHoles(premixText) <= 0) return null;
            string headerText = (ws.Cells[row, col - 1].Value2 as object)?.ToString() ?? string.Empty;
            string projectId = ParseProjectCode(headerText);
            if (Roster.SupportsPremixHoles(projectId)) return null;
            return projectId.Length > 0
                ? $"Premix Holes is only allowed for Road Reinstatement projects ('{projectId}' is not Road Reinstatement)."
                : "Premix Holes is only allowed for Road Reinstatement projects (select a Road Reinstatement project first).";
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleBoard] premix validation failed: {ex.Message}");
            return null;
        }
    }

    /// <summary>True when a single Staff Skills / Vehicle Type cell was just emptied (the user is clearing the row).</summary>
    internal static bool IsClearedHelperCell(dynamic target, out int row, out int col)
    {
        row = 0; col = 0;
        try
        {
            if (Convert.ToInt64((object)target.CountLarge) != 1) return false;
            row = (int)target.Row; col = (int)target.Column;
            if (Locate((object)target.Worksheet, row, col).Kind is not (CellKind.WorkerSkill or CellKind.VehicleType)) return false;
            if (_suppressNextHelperClear)
            {
                _suppressNextHelperClear = false;
                return false;
            }
            return string.IsNullOrWhiteSpace((target.Value2 as object)?.ToString());
        }
        catch { return false; }
    }

    /// <summary>Empties the Staff Name / Vehicle Plate left of a cleared helper cell. Caller owns the Excel freeze.</summary>
    internal static void ClearLeadCell(object wsObj, int row, int helperColumn)
    {
        dynamic ws = wsObj;
        ws.Cells[row, helperColumn - 1].ClearContents();
    }

    private static SlotContext ReadSlotContext(object wsObj, DateOnly date, CellLocation loc)
    {
        var current = Read(wsObj, date);
        // A spillover continuation column belongs to its merged primary slot (same project, same band).
        var band = Bands.FirstOrDefault(b => b.Shift == loc.Shift);
        if (band != null && !current.Any(s => s.Shift == loc.Shift && s.SlotIndex == loc.Slot))
        {
            string pid = ParseHeaderWithSpillover(SlotHeaderText(wsObj, band, loc.Slot), out _, out int total);
            // Nearest earlier record of the project = the chunk's own team slot (team slots of one project sit side by side).
            if (total > 1 && pid.Length > 0 &&
                current.Where(s => s.Shift == loc.Shift && s.SlotIndex < loc.Slot && s.ProjectID.Equals(pid, StringComparison.OrdinalIgnoreCase))
                       .OrderByDescending(s => s.SlotIndex).FirstOrDefault() is { } primary)
                loc = loc with { Slot = primary.SlotIndex };
        }
        // Workers / vehicles already assigned on the sibling board (Daily <-> Duty) count as assigned here too.
        var sibling = SiblingBoard(wsObj) is { } sib ? Read(sib, date) : null;
        return ReadSlotContext(current, sibling, date, loc);
    }

    private static SlotContext ReadSlotContext(List<DailyProjectSchedule> slots, IReadOnlyList<DailyProjectSchedule>? siblingSlots, DateOnly date, CellLocation loc)
    {
        var mine = slots.FirstOrDefault(s => s.Shift == loc.Shift && s.SlotIndex == loc.Slot) ?? new DailyProjectSchedule { Shift = loc.Shift, SlotIndex = loc.Slot };

        var info = Roster.FindProject(mine.ProjectID);
        var (skills, vehicleTypes) = BoardContext.RequirementsFor(info?.Types ?? Array.Empty<ProjectType>());

        var sameShiftCounts = new Dictionary<long, int>();
        var otherShiftCounts = new Dictionary<long, int>();
        var currentCount = slots.Count;
        foreach (var other in slots.Concat(siblingSlots ?? Array.Empty<DailyProjectSchedule>()).Select((s, i) => (Slot: s, IsSibling: i >= currentCount)))
        {
            var o = other.Slot;
            if (!other.IsSibling && o.Shift == loc.Shift && o.SlotIndex == loc.Slot) continue;   // mine (current board only)
            ScanOther(o);
        }

        void ScanOther(DailyProjectSchedule other)
        {
            var target = other.Shift == loc.Shift ? sameShiftCounts : otherShiftCounts;
            var seenInSlot = new HashSet<long>();
            foreach (var w in other.Workers)
                if (Roster.FindStaff(w) is { } st && seenInSlot.Add(st.Id))
                    target[st.Id] = target.GetValueOrDefault(st.Id) + 1;
        }

        var plates = mine.Vehicles;
        var types = plates.Select(p => Roster.FindVehicle(p)?.Type ?? VehicleType.None).Where(t => t != VehicleType.None).ToList();
        return new SlotContext(date, loc.Shift, skills, vehicleTypes, plates, types, sameShiftCounts, otherShiftCounts);
    }
}
