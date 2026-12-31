namespace SKSB_App.Core.WorkbookSave.Validation;

using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

public enum ValidationSeverity
{
    Error,
    Warning
}

public enum ValidationIssueCategory
{
    ConcurrencyConflict,
    MissingRequired,
    InvalidFormat,
    InvalidOption,
    DuplicateOrConflict,
    PermissionOrApproval,
    HistoryEdit,
    SourceFile,
    Other
}

/// <summary>
/// One structured validation finding. Carries the exact sheet / cell location so the Validation Task Pane
/// can navigate straight to the offending cell. For <see cref="IsConcurrencyConflict"/> issues,
/// <see cref="OriginalValue"/> holds the server's value for that cell (written back by "Keep Server Values").
/// </summary>
public sealed record ValidationIssue(
    ValidationSeverity Severity,
    string SheetName,
    string TableName,
    int ExcelRow,
    int ExcelCol,
    string ColumnHeader,
    string Message,
    bool IsStackedHistoryEdit = false,
    object? OriginalValue = null,
    string? RowKey = null,
    bool IsConcurrencyConflict = false)
{
    // =========================================================================
    // 1. DISPLAY HELPERS
    // =========================================================================
    public string CellAddress =>
        ExcelRow > 0 && ExcelCol > 0 ? $"{ColumnIndexToLetters(ExcelCol)}{ExcelRow}"
        : ExcelRow > 0 ? $"Row {ExcelRow}"
        : "—";

    /// <summary>1 -> A, 26 -> Z, 27 -> AA, 703 -> AAA.</summary>
    public static string ColumnIndexToLetters(int colIndex)
    {
        if (colIndex < 1) return string.Empty;
        var sb = new StringBuilder();
        int n = colIndex;
        while (n > 0)
        {
            int rem = (n - 1) % 26;
            sb.Insert(0, (char)('A' + rem));
            n = (n - 1) / 26;
        }
        return sb.ToString();
    }

    public string ToDisplayString()
    {
        var sb = new StringBuilder();
        sb.Append('[').Append(Severity).Append(']');
        if (!string.IsNullOrWhiteSpace(SheetName)) sb.Append(' ').Append(SheetName);
        if (ExcelRow > 0) sb.Append(" (").Append(CellAddress).Append(')');
        if (!string.IsNullOrWhiteSpace(ColumnHeader)) sb.Append(" '").Append(ColumnHeader).Append('\'');
        sb.Append(": ").Append(Message);
        return sb.ToString();
    }

    public override string ToString() => ToDisplayString();

    // =========================================================================
    // 1b. CATEGORY CLASSIFICATION (computed; does not alter the constructor)
    // =========================================================================
    public ValidationIssueCategory Category => ClassifyCategory();

    private ValidationIssueCategory ClassifyCategory()
    {
        if (IsConcurrencyConflict) return ValidationIssueCategory.ConcurrencyConflict;
        if (IsStackedHistoryEdit) return ValidationIssueCategory.HistoryEdit;

        string m = Message ?? string.Empty;
        if (HasAny(m, "permission", "approval", "not allowed to", "unauthorized", "only admin", "cannot approve", "blocked"))
            return ValidationIssueCategory.PermissionOrApproval;
        if (HasAny(m, "source file", "attachment", "proof", "supporting doc", "document missing", "file not found"))
            return ValidationIssueCategory.SourceFile;
        if (HasAny(m, "is required", "cannot be empty", "required field", "missing required"))
            return ValidationIssueCategory.MissingRequired;
        if (HasAny(m, "not a valid option", "invalid option", "dropdown", "not found in list"))
            return ValidationIssueCategory.InvalidOption;
        if (HasAny(m, "must be a valid number", "cannot be negative", "must be on or after", "must be strictly later",
                "invalid date", "invalid format", "invalid number", "must be a valid date", "must be greater than", "must be less than"))
            return ValidationIssueCategory.InvalidFormat;
        if (HasAny(m, "duplicate", "already exists", "conflict", "overlap"))
            return ValidationIssueCategory.DuplicateOrConflict;
        return ValidationIssueCategory.Other;
    }

    private static bool HasAny(string text, params string[] needles)
    {
        foreach (var n in needles)
            if (text.Contains(n, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    public static string CategoryLocKey(ValidationIssueCategory category) => category switch
    {
        ValidationIssueCategory.ConcurrencyConflict => "valPane.cat.concurrencyConflict",
        ValidationIssueCategory.MissingRequired => "valPane.cat.missingRequired",
        ValidationIssueCategory.InvalidFormat => "valPane.cat.invalidFormat",
        ValidationIssueCategory.InvalidOption => "valPane.cat.invalidOption",
        ValidationIssueCategory.DuplicateOrConflict => "valPane.cat.duplicateOrConflict",
        ValidationIssueCategory.PermissionOrApproval => "valPane.cat.permissionOrApproval",
        ValidationIssueCategory.HistoryEdit => "valPane.cat.historyEdit",
        ValidationIssueCategory.SourceFile => "valPane.cat.sourceFile",
        _ => "valPane.cat.other"
    };

    public static int CategorySortOrder(ValidationIssueCategory category) => category switch
    {
        ValidationIssueCategory.ConcurrencyConflict => 0,
        ValidationIssueCategory.MissingRequired => 1,
        ValidationIssueCategory.InvalidFormat => 2,
        ValidationIssueCategory.InvalidOption => 3,
        ValidationIssueCategory.DuplicateOrConflict => 4,
        ValidationIssueCategory.PermissionOrApproval => 5,
        ValidationIssueCategory.HistoryEdit => 6,
        ValidationIssueCategory.SourceFile => 7,
        _ => 8
    };

    // =========================================================================
    // 2. LEGACY STRING MESSAGE CONVERSION
    // =========================================================================
    private static readonly Regex RowNumberRegex = new(@"\bRow\s+(\d+)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    // "Row 14 [All Staffs]: msg", "[All Staffs]: msg", "[Daily Schedule - Day Work slot 1]: Row 5: msg"
    private static readonly Regex BracketPrefixRegex = new(
        @"^(?:Row\s+\d+\s*)?\[(?<bracket>[^\]]+)\]\s*:?\s*(?:Row\s+\d+\s*:\s*)?",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    // "Row 5: msg" / "Row 5 - msg"
    private static readonly Regex RowPrefixRegex = new(
        @"^Row\s+\d+\s*[:\-–—]\s*",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    /// <summary>
    /// Converts a legacy free-text message (e.g. <c>"  Row 14 [All Staffs]: Field 'X' is required."</c>) into a
    /// structured issue: the row number and leading <c>[SheetName]</c> / <c>[SheetName - context]</c> are lifted
    /// into fields and the redundant prefix is stripped from <see cref="Message"/>.
    /// </summary>
    public static ValidationIssue FromLegacyMessage(
        ValidationSeverity severity,
        string rawMessage,
        string defaultSheetName = "",
        string defaultTableName = "")
    {
        string text = (rawMessage ?? string.Empty).Trim();

        int excelRow = 0;
        var rowMatch = RowNumberRegex.Match(text);
        if (rowMatch.Success && int.TryParse(rowMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedRow))
        {
            excelRow = parsedRow;
        }

        string sheetName = defaultSheetName ?? string.Empty;
        string context = string.Empty;
        string message = text;

        var bracketMatch = BracketPrefixRegex.Match(text);
        if (bracketMatch.Success)
        {
            string bracket = bracketMatch.Groups["bracket"].Value.Trim();
            int sep = bracket.IndexOf(" - ", StringComparison.Ordinal);
            if (sep > 0)
            {
                sheetName = bracket.Substring(0, sep).Trim();
                context = bracket.Substring(sep + 3).Trim();
            }
            else if (bracket.Length > 0)
            {
                sheetName = bracket;
            }
            message = text.Substring(bracketMatch.Length).Trim();
        }
        else
        {
            var rowPrefix = RowPrefixRegex.Match(text);
            if (rowPrefix.Success) message = text.Substring(rowPrefix.Length).Trim();
        }

        if (!string.IsNullOrEmpty(context))
        {
            message = string.IsNullOrEmpty(message) ? context : $"{context}: {message}";
        }
        if (string.IsNullOrEmpty(message)) message = text;

        return new ValidationIssue(
            severity,
            sheetName,
            defaultTableName ?? string.Empty,
            excelRow,
            0,
            string.Empty,
            message);
    }
}
