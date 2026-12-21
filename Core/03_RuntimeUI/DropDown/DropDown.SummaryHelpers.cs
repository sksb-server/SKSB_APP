namespace SKSB_App.Core.RuntimeUI.DropDown;

using System.Globalization;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// SUMMARY-SHEET CELL HELPERS (top-bar selector cells outside any ListObject)
// =========================================================================

public static class SummaryCellHelper
{
    private static readonly string[] ExactDateFormats = { "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd" };

    /// <summary>Trimmed cell text; COM errors / null become empty. Never throws.</summary>
    public static string ReadText(dynamic ws, string address)
    {
        try { return SheetMapperHelper.CleanString((object?)ws.Range[address].Value2); }
        catch { return string.Empty; }
    }

    /// <summary>Reads a date cell (OA double, DateTime, DateOnly or text); null when empty / unparsable.</summary>
    public static DateOnly? ReadDate(dynamic ws, string address)
    {
        try
        {
            object? raw = ws.Range[address].Value2;
            if (raw is double d && d > 0) return DateOnly.FromDateTime(DateTime.FromOADate(d));
            if (raw is DateTime dtRaw) return DateOnly.FromDateTime(dtRaw);
            if (raw is DateOnly doRaw) return doRaw;
            string text = raw?.ToString()?.Trim() ?? string.Empty;
            if (text.Length == 0) return null;
            if (DateTime.TryParseExact(text, ExactDateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt) ||
                DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.None, out dt))
                return DateOnly.FromDateTime(dt);
        }
        catch { }
        return null;
    }

    /// <summary>Writes the date as an OA serial (+ number format when given); a null date clears the cell. Never throws.</summary>
    public static void WriteDate(dynamic ws, string address, DateOnly? date, string? numberFormat = null)
    {
        try
        {
            dynamic cell = ws.Range[address];
            if (date.HasValue)
            {
                if (!string.IsNullOrEmpty(numberFormat)) cell.NumberFormat = numberFormat;
                cell.Value2 = date.Value.ToDateTime(TimeOnly.MinValue).ToOADate();
            }
            else cell.Value2 = null;
        }
        catch { }
    }

    /// <summary>ClearContents on each address (individually guarded).</summary>
    public static void ClearCells(dynamic ws, params string[] addresses)
    {
        foreach (var address in addresses)
        {
            try { ws.Range[address].ClearContents(); } catch { }
        }
    }
}

// =========================================================================
// DATE PRESET RESOLVER
// =========================================================================

public static class DatePresetRangeResolver
{
    public const string All = "All";
    public const string Custom = "Custom";

    /// <summary>Preset names with a computed range (Monday-based weeks).</summary>
    public static readonly string[] Presets = { "This Week", "Last Week", "This Month", "Last Month", "This Year" };

    /// <summary>True (with a range) for a known preset; false for All / Custom / blank / unknown.</summary>
    public static bool TryResolvePreset(string? preset, DateOnly today, out DateOnly? start, out DateOnly? end)
    {
        start = end = null;
        int offset = ((int)today.DayOfWeek + 6) % 7;
        DateOnly weekStart = today.AddDays(-offset);
        var monthStart = new DateOnly(today.Year, today.Month, 1);
        switch ((preset ?? string.Empty).Trim().ToLowerInvariant())
        {
            case "this week": start = weekStart; end = weekStart.AddDays(6); return true;
            case "last week": start = weekStart.AddDays(-7); end = weekStart.AddDays(-1); return true;
            case "this month": start = monthStart; end = monthStart.AddMonths(1).AddDays(-1); return true;
            case "last month": start = monthStart.AddMonths(-1); end = monthStart.AddDays(-1); return true;
            case "this year": start = new DateOnly(today.Year, 1, 1); end = new DateOnly(today.Year, 12, 31); return true;
            default: return false;
        }
    }
}
