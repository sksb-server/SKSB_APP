namespace SKSB_App.Core.RuntimeUI.TemplateEditor.RulesAudit;

public static class RulesAuditHelper
{
    public class HeaderCellInfo
    {
        public string Address { get; set; } = string.Empty;
        public int Row { get; set; }
        public int Col { get; set; }
        public string Style { get; set; } = "Normal";
        public string NumberFormat { get; set; } = "@";
        public string Formula { get; set; } = string.Empty;
        public string SourceOrFormula { get; set; } = string.Empty;
        public string NativeType { get; set; } = string.Empty;
        public string NativeAlert { get; set; } = "Stop";
        public bool NativeIgnoreBlank { get; set; } = true;
    }

    public static string GetStyleName(dynamic cell)
    {
        try { return cell.Style?.Name?.ToString() ?? "Normal"; }
        catch { return "Normal"; }
    }

    public static string GetCellNumberFormat(dynamic cell)
    {
        try
        {
            string fmt = cell.NumberFormat?.ToString() ?? string.Empty;
            if (string.IsNullOrWhiteSpace(fmt) || fmt.Equals("General", StringComparison.OrdinalIgnoreCase))
                return "General";
            return fmt;
        }
        catch
        {
            return "General";
        }
    }

    public static string EscapePipe(string input) =>
        string.IsNullOrWhiteSpace(input) ? " " : input.Replace("|", "\\|").Replace("\r", "").Replace("\n", " ");

    public static string GetExcelColumnLetter(int colNumber)
    {
        string letter = string.Empty;
        while (colNumber > 0)
        {
            int rem = (colNumber - 1) % 26;
            letter = (char)('A' + rem) + letter;
            colNumber = (colNumber - rem) / 26;
        }
        return letter;
    }

    public static string GetValidationTypeName(int valType) => valType switch
    {
        1 => "WholeNumber",
        2 => "Decimal",
        3 => "List",
        4 => "Date",
        5 => "Time",
        6 => "TextLength",
        7 => "CustomFormula",
        _ => "Unknown"
    };
}
