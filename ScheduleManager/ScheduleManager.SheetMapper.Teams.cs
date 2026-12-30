namespace SKSB_App.ScheduleManager;

using System.Drawing;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// TEAM BUILDER: Teams sheet, pastel palette, derived worker Team column, live colouring
// =========================================================================

/// <summary>Curated pastel presets for <c>TeamTable[Team Colour]</c> (name shown in Excel, hex stored in DB).</summary>
internal static class TeamPalette
{
    internal static readonly (string Name, string Hex)[] Presets =
    {
        ("Soft Blue", "#DCEBFF"),
        ("Mint", "#D9F2E6"),
        ("Peach", "#FFE4CC"),
        ("Lavender", "#EAE2F8"),
        ("Rose", "#FCE0EA"),
        ("Lemon", "#FFF6CC"),
        ("Sage", "#E2EBD8"),
        ("Coral", "#FFD9D2")
    };

    private static bool IsHex(string s) =>
        s.Length == 7 && s[0] == '#' && s.Skip(1).All(Uri.IsHexDigit);

    /// <summary>Preset name when the hex matches a preset; otherwise the trimmed raw text.</summary>
    internal static string ToDisplay(string? rawOrHex)
    {
        string s = (rawOrHex ?? string.Empty).Trim();
        foreach (var (name, hex) in Presets)
            if (hex.Equals(s, StringComparison.OrdinalIgnoreCase)) return name;
        return s;
    }

    /// <summary><c>#RRGGBB</c> (upper-case) for a preset name or a valid hex; empty otherwise.</summary>
    internal static string ToHex(string? displayOrHex)
    {
        string s = (displayOrHex ?? string.Empty).Trim();
        foreach (var (name, hex) in Presets)
            if (name.Equals(s, StringComparison.OrdinalIgnoreCase)) return hex;
        return IsHex(s) ? s.ToUpperInvariant() : string.Empty;
    }

    /// <summary>Excel BGR OLE colour for a preset name / hex.</summary>
    internal static bool TryParseOleColor(string? displayOrHex, out int oleColor)
    {
        oleColor = 0;
        string hex = ToHex(displayOrHex);
        if (hex.Length != 7) return false;
        int r = Convert.ToInt32(hex.Substring(1, 2), 16);
        int g = Convert.ToInt32(hex.Substring(3, 2), 16);
        int b = Convert.ToInt32(hex.Substring(5, 2), 16);
        oleColor = ColorTranslator.ToOle(Color.FromArgb(r, g, b));
        return true;
    }
}

internal static partial class SheetMapper
{
    internal static readonly string[] TeamsAliases = { "Teams", "Team Builder", "Team" };
    private const string TeamTableName = "TeamTable";
    private const string PrefTableName = "WorkerPreferencesTable";

    internal static string TeamColourToDisplay(string? rawOrHex) => TeamPalette.ToDisplay(rawOrHex);
    internal static string TeamColourToHex(string? displayOrHex) => TeamPalette.ToHex(displayOrHex);
    internal static bool TryParseOleColor(string? displayOrHex, out int oleColor) => TeamPalette.TryParseOleColor(displayOrHex, out oleColor);

    /// <summary>Teams sheet; falls back to the Preference sheet only when it still hosts <c>TeamTable</c> (older templates).</summary>
    internal static dynamic? ResolveTeamsSheet(object wbObj)
    {
        dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, TeamsAliases, "Teams");
        if (sheet != null && SheetMapperHelper.HasListObject(sheet, TeamTableName)) return sheet;
        dynamic? prefSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, PreferenceAliases, "Preference");
        if (prefSheet != null && SheetMapperHelper.HasListObject(prefSheet, TeamTableName)) return prefSheet;
        return sheet;
    }

    /// <summary>Reads <c>TeamTable</c> and resolves leader / member IDs and the normalized hex colour.</summary>
    internal static List<TeamRecord> ReadTeamRecords(object sheet)
    {
        var teams = TableMapper.ExtractFromTable<TeamRecord>(sheet, TeamTableName);
        foreach (var t in teams)
        {
            t.TeamColour = TeamColourToHex(t.TeamColour);
            t.TeamLeaderStaffID = Roster.FindStaff(t.TeamLeader)?.Id ?? 0;
            t.MemberStaffIDs = (t.Members ?? new List<string>())
                .Select(n => Roster.FindStaff(n)?.Id ?? 0)
                .Where(id => id > 0).Distinct().OrderBy(id => id).ToList();
        }
        return teams;
    }

    /// <summary>Single source of truth: each worker's <c>Team</c> list = TeamTable rows (in table order) that list them as leader or member.</summary>
    internal static void DerivePreferenceTeams(List<WorkerPreference> prefs, List<TeamRecord> teams)
    {
        foreach (var p in prefs)
        {
            string name = (p.StaffName ?? string.Empty).Trim();
            var result = new List<string>();
            foreach (var t in teams)
            {
                string teamName = (t.TeamName ?? string.Empty).Trim();
                if (teamName.Length == 0) continue;
                bool inTeam =
                    (p.StaffID > 0 && (t.TeamLeaderStaffID == p.StaffID || t.MemberStaffIDs.Contains(p.StaffID))) ||
                    (name.Length > 0 &&
                        ((t.TeamLeaderStaffID == 0 && string.Equals((t.TeamLeader ?? string.Empty).Trim(), name, StringComparison.OrdinalIgnoreCase)) ||
                         (t.MemberStaffIDs.Count == 0 && t.Members.Any(m => string.Equals((m ?? string.Empty).Trim(), name, StringComparison.OrdinalIgnoreCase)))));
                if (inTeam && !result.Contains(teamName, StringComparer.OrdinalIgnoreCase)) result.Add(teamName);
            }
            p.Team = result;
        }
    }

    /// <summary>Copies for the sheet: colour as preset name, leader / member names from IDs.</summary>
    internal static List<TeamRecord> ToTeamDisplayRows(IEnumerable<TeamRecord> teams) =>
        teams.Select(t => t with
        {
            TeamColour = TeamColourToDisplay(t.TeamColour),
            TeamLeader = t.TeamLeaderStaffID > 0 ? Roster.NameOf(t.TeamLeaderStaffID, t.TeamLeader) : t.TeamLeader,
            Members = t.MemberStaffIDs.Count > 0
                ? t.MemberStaffIDs.Select(id => Roster.NameOf(id, string.Empty)).Where(n => !string.IsNullOrWhiteSpace(n)).ToList()
                : t.Members
        }).ToList();

    // -------------------------------------------------------------------------
    // Live colouring + derived Team column
    // -------------------------------------------------------------------------
    internal static void ApplyTeamColoursAndDerivedColumn(object wbObj, IReadOnlyList<TeamRecord> teams, IReadOnlyList<WorkerPreference> prefs)
    {
        try
        {
            SheetOperations.RunFrozen(() =>
            {
                try
                {
                    dynamic? teamsSheet = ResolveTeamsSheet(wbObj);
                    if (teamsSheet != null) PaintTeamSwatches(teamsSheet);
                }
                catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Team swatch paint skipped: {ex.Message}"); }

                try
                {
                    dynamic? prefSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, PreferenceAliases, "Preference");
                    if (prefSheet != null) PaintWorkerRows(prefSheet, teams, prefs);
                }
                catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Worker team colouring skipped: {ex.Message}"); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleManager] ApplyTeamColoursAndDerivedColumn failed: {ex.Message}");
        }
    }

    private static void SetFill(dynamic range, bool hasColour, int ole)
    {
        if (hasColour) { range.Interior.Color = ole; range.Interior.Pattern = 1; }
        else range.Interior.ColorIndex = -4142;
    }

    private static void PaintTeamSwatches(dynamic sheet)
    {
        dynamic? body = GetTableColumnBody(sheet, TeamTableName, "Team Colour", out int rows);
        if (body == null || rows <= 0) return;
        object[,] values = TableMapper.GetRange2DValues(body, rows, 1);
        int r0 = values.GetLowerBound(0), c0 = values.GetLowerBound(1);
        for (int i = 0; i < rows; i++)
        {
            string text = values[r0 + i, c0]?.ToString() ?? string.Empty;
            bool ok = TryParseOleColor(text, out int ole);
            SetFill(body.Cells[i + 1, 1], ok, ole);
        }
    }

    private static void PaintWorkerRows(dynamic prefSheet, IReadOnlyList<TeamRecord> teams, IReadOnlyList<WorkerPreference> prefs)
    {
        dynamic? table = null;
        try { table = prefSheet.ListObjects[PrefTableName]; } catch { }
        if (table == null || table!.DataBodyRange == null) return;
        dynamic tbl = table!;
        int rows = (int)tbl.DataBodyRange.Rows.Count;
        if (rows <= 0) return;

        var colourByTeam = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var t in teams)
        {
            string n = (t.TeamName ?? string.Empty).Trim();
            if (n.Length > 0 && !colourByTeam.ContainsKey(n)) colourByTeam[n] = t.TeamColour ?? string.Empty;
        }
        var prefById = new Dictionary<long, WorkerPreference>();
        foreach (var p in prefs) if (p.StaffID > 0) prefById[p.StaffID] = p;

        dynamic? idBody = GetTableColumnBody(prefSheet, PrefTableName, "Staff ID", out int idRows);
        dynamic? teamBody = GetTableColumnBody(prefSheet, PrefTableName, "Team", out int teamRows);
        if (idBody == null) return;
        object[,] ids = TableMapper.GetRange2DValues(idBody, rows, 1);
        int ir0 = ids.GetLowerBound(0), ic0 = ids.GetLowerBound(1);

        var rowPrefs = new WorkerPreference?[rows];
        for (int i = 0; i < rows; i++)
        {
            object? raw = ids[ir0 + i, ic0];
            if (raw != null && long.TryParse(Convert.ToString(raw, System.Globalization.CultureInfo.InvariantCulture), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out long id0)
                && prefById.TryGetValue(id0, out var wp))
                rowPrefs[i] = wp;
        }

        // Derived Team column: single bulk 2D write, only when something changed.
        if (teamBody != null)
        {
            object[,] current = TableMapper.GetRange2DValues(teamBody, rows, 1);
            int tr0 = current.GetLowerBound(0), tc0 = current.GetLowerBound(1);
            var grid = new object[rows, 1];
            bool changed = false;
            for (int i = 0; i < rows; i++)
            {
                string wanted = rowPrefs[i] != null ? string.Join(", ", rowPrefs[i]!.Team) : string.Empty;
                string have = current[tr0 + i, tc0]?.ToString() ?? string.Empty;
                grid[i, 0] = wanted;
                if (!string.Equals(wanted, have, StringComparison.Ordinal)) changed = true;
            }
            if (changed) teamBody.Value2 = grid;
        }

        // Row colour = first team (in the worker's Team list) with a valid colour; otherwise clear the fill.
        for (int i = 0; i < rows; i++)
        {
            int ole = 0;
            bool has = false;
            if (rowPrefs[i] != null)
                foreach (var team in rowPrefs[i]!.Team)
                    if (colourByTeam.TryGetValue(team.Trim(), out var hex) && TryParseOleColor(hex, out ole)) { has = true; break; }
            SetFill(tbl.ListRows[i + 1].Range, has, ole);
        }
    }

    // -------------------------------------------------------------------------
    // Team Colour dropdown
    // -------------------------------------------------------------------------
    private static bool IsTeamColourCell(dynamic cell)
    {
        try
        {
            string sheetName = cell.Worksheet.Name?.ToString() ?? string.Empty;
            if (!TeamsAliases.Concat(PreferenceAliases).Any(a => a.Equals(sheetName, StringComparison.OrdinalIgnoreCase))) return false;
            dynamic? table = cell.ListObject;
            if (table == null) return false;
            if (!string.Equals((string?)table.Name, TeamTableName, StringComparison.OrdinalIgnoreCase)) return false;
            dynamic? body = table.DataBodyRange;
            if (body == null) return false;
            int row = (int)cell.Row, bodyRow = (int)body.Row, bodyRows = (int)body.Rows.Count;
            if (row < bodyRow || row >= bodyRow + bodyRows) return false;
            int colIndex = (int)cell.Column - (int)table.Range.Column + 1;
            string header = ((string?)table.ListColumns[colIndex].Name ?? string.Empty).Trim();
            return header.Equals("Team Colour", StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }

    private static CustomDropdownResult? BuildTeamColourDropdown(dynamic cell)
    {
        var options = TeamPalette.Presets
            .Select((p, i) => new DropdownOption { Display = $"{p.Name} ({p.Hex})", Raw = p.Name, Section = 0, IsValid = true })
            .ToList();
        return new CustomDropdownResult(options, (c, opt) =>
        {
            c.Value2 = opt.Raw;
            try
            {
                if (TryParseOleColor(opt.Raw, out int ole)) SetFill(c, true, ole);
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleManager] Team colour swatch paint failed: {ex.Message}"); }
            QueueRefresh(reloadContext: true, rollup: false);
        });
    }
}
