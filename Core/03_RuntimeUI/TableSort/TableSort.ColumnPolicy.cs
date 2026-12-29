namespace SKSB_App.Core.RuntimeUI.TableSort;

using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>
/// Column visibility policy: hard-gated sensitive columns (hidden/locked/masked unless the user may view sensitive data)
/// and soft-hide defaults (hidden unless the user unhides / saves preferences).
/// </summary>
public static class TableColumnPolicy
{
    public const string Mask = "****";

    private static readonly Dictionary<string, string[]> Sensitive = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AllStaffsTable"] = new[] { "Current Salary", "IC Number", "Passport Number", "Bank Name", "Bank Account", "EPF No", "SOCSO No", "Tax No" },
        ["StaffSalaryTable"] = new[] { "Salary Before", "New Salary Basis", "Salary Rate", "Hourly Rate" },
        ["StaffSummaryTable"] = new[] { "Salary Rate", "Total Salary" },
        ["WorkPermitsTable"] = new[] { "Permit Number" },
        ["ProjectsTable"] = ProjectSensitive(),
        ["InternalProjectsTable"] = ProjectSensitive(),
        ["ProjectSummaryTable"] = ProjectSensitive(),
    };

    private static readonly Dictionary<string, string[]> SoftHide = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AllStaffsTable"] = new[] { "Phone Number", "Email" },
        ["ClaimsOutTable"] = new[] { "Payment Account" },
        ["ClaimsInTable"] = new[] { "Payment Account" },
    };

    private static readonly Dictionary<string, string> ManagerKeys = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AllStaffsTable"] = "staff",
        ["StaffSalaryTable"] = "staff",
        ["StaffSummaryTable"] = "staff",
        ["WorkPermitsTable"] = "staff",
        ["StaffLeavesTable"] = "staff",
        ["ProjectsTable"] = "project",
        ["InternalProjectsTable"] = "project",
        ["ProjectSummaryTable"] = "project",
        ["ClaimsOutTable"] = "claim",
        ["ClaimsInTable"] = "claim",
        ["ClaimSummaryTable"] = "claim",
    };

    private static string[] ProjectSensitive() =>
        new[] { "Estimated Cost", "Promised Return", "Actual Return", "Profit / Margin", "Labour Cost", "Actual Project Cost" };

    private static bool Contains(string[] list, string header)
    {
        string norm = TableMapper.NormalizeHeader(header);
        foreach (var h in list)
        {
            if (string.Equals(h, header, StringComparison.OrdinalIgnoreCase)) return true;
            if (norm.Length > 0 && TableMapper.NormalizeHeader(h) == norm) return true;
        }
        return false;
    }

    public static string? ResolveManagerKey(string? tableName)
    {
        if (!string.IsNullOrWhiteSpace(tableName) && ManagerKeys.TryGetValue(tableName.Trim(), out var key)) return key;
        string active = AuthContext.ActiveModuleKey;
        return string.IsNullOrEmpty(active) ? null : active;
    }

    public static bool IsSensitiveColumn(string? tableName, string? columnHeader) =>
        !string.IsNullOrWhiteSpace(tableName) && !string.IsNullOrWhiteSpace(columnHeader)
        && Sensitive.TryGetValue(tableName.Trim(), out var cols) && Contains(cols, columnHeader.Trim());

    public static bool IsSoftHideColumn(string? tableName, string? columnHeader) =>
        !string.IsNullOrWhiteSpace(tableName) && !string.IsNullOrWhiteSpace(columnHeader)
        && SoftHide.TryGetValue(tableName.Trim(), out var cols) && Contains(cols, columnHeader.Trim());

    public static bool IsColumnRestricted(string? tableName, string? columnHeader) =>
        IsSensitiveColumn(tableName, columnHeader) && !AuthContext.CanViewSensitive(ResolveManagerKey(tableName) ?? string.Empty);

    public static IReadOnlyList<string> GetRestrictedColumns(string? tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName) || !Sensitive.TryGetValue(tableName.Trim(), out var cols)) return Array.Empty<string>();
        return AuthContext.CanViewSensitive(ResolveManagerKey(tableName) ?? string.Empty) ? Array.Empty<string>() : cols;
    }

    public static IReadOnlyList<string> GetSoftHideColumns(string? tableName) =>
        !string.IsNullOrWhiteSpace(tableName) && SoftHide.TryGetValue(tableName.Trim(), out var cols) ? cols : Array.Empty<string>();

    public static string MaskValueForUser(string? tableName, string? columnHeader, string? rawValue) =>
        IsColumnRestricted(tableName, columnHeader) ? Mask : rawValue ?? string.Empty;

    public static string FormatIncompatibilityError(string? tableName, string accessibleLabel, string? accessibleValue,
        string restrictedColumnHeader, string? restrictedValue) =>
        IsColumnRestricted(tableName, restrictedColumnHeader)
            ? $"{accessibleLabel} '{accessibleValue}' is not compatible with restricted {restrictedColumnHeader} ({Mask})."
            : $"{accessibleLabel} '{accessibleValue}' is not compatible with {restrictedColumnHeader} '{restrictedValue}'.";

    public static string MaskValidationMessage(string? tableName, string? columnHeader, string message) =>
        IsColumnRestricted(tableName, columnHeader)
            ? $"{columnHeader} contains restricted data ({Mask})."
            : message;
}
