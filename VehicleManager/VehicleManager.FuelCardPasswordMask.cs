namespace SKSB_App.VehicleManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.WorkbookOpen.Sheet;

internal static class FuelCardPasswordMask
{
    // =========================================================================
    // 1. CONSTANTS
    // =========================================================================
    internal const string TableName = "FuelCardsTable";
    internal const string PasswordHeader = "Password";
    internal const string MaskedFormat = "\"****\";\"****\";\"****\";\"****\"";
    internal const string VisibleFormat = "@";

    // =========================================================================
    // 2. LIFECYCLE REGISTRATION
    // =========================================================================
    internal static void Register()
    {
        CustomDropdowns.Register(AppliesTo, Build, allowOnLockedCell: true);
    }

    // =========================================================================
    // 3. TABLE FORMAT HELPERS
    // =========================================================================
    internal static void PrepareForPopulate(dynamic wsOdometers) => SetColumnFormat(wsOdometers, VisibleFormat);

    internal static void ApplyMaskToTable(dynamic wsOdometers) => SetColumnFormat(wsOdometers, MaskedFormat);

    private static void SetColumnFormat(dynamic ws, string format)
    {
        try
        {
            dynamic? table = null;
            try { table = ws.ListObjects[TableName]; } catch { }
            if (table == null) return;
            SetColumnFormatOnTable(table, format);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[FuelCardPasswordMask] SetColumnFormat failed", ex);
        }
    }

    private static void SetColumnFormatOnTable(dynamic table, string format)
    {
        dynamic? col = null;
        try { col = table.ListColumns[PasswordHeader]; } catch { }
        if (col == null) return;

        dynamic? body = null;
        try { body = col.DataBodyRange; } catch { }
        if (body == null) return;

        try { body.NumberFormat = format; } catch { }
    }

    private static bool IsMaskedFormat(string? fmt) =>
        !string.IsNullOrEmpty(fmt) && fmt.Contains("****", StringComparison.Ordinal);

    // =========================================================================
    // 4. CUSTOM DROPDOWN PROVIDER
    // =========================================================================
    private static bool AppliesTo(dynamic singleCell)
    {
        if (SheetOperations.IsTemplateEditMode) return false;

        try
        {
            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }
            if (table == null) return false;

            string tableName = table.Name?.ToString() ?? string.Empty;
            if (!string.Equals(tableName, TableName, StringComparison.OrdinalIgnoreCase)) return false;

            if (!Commands.IsInsideTableDataBody(singleCell, table)) return false;

            dynamic ws = singleCell.Worksheet;
            int headerRow = (int)table.HeaderRowRange.Row;
            int col = (int)singleCell.Column;
            string header = ws.Cells[headerRow, col].Value2?.ToString()?.Trim() ?? string.Empty;
            return string.Equals(header, PasswordHeader, StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return false;
        }
    }

    private static CustomDropdownResult? Build(dynamic singleCell)
    {
        try
        {
            string? fmt = null;
            try { fmt = singleCell.NumberFormat?.ToString(); } catch { }
            bool isMasked = IsMaskedFormat(fmt);

            var options = new List<DropdownOption>(2);
            if (isMasked)
            {
                options.Add(new DropdownOption { Display = "Show Password", Raw = "SHOW", Section = 1, IsValid = true });
                options.Add(new DropdownOption { Display = "Show All Passwords", Raw = "SHOW_ALL", Section = 2, IsValid = true });
            }
            else
            {
                options.Add(new DropdownOption { Display = "Hide Password", Raw = "HIDE", Section = 1, IsValid = true });
                options.Add(new DropdownOption { Display = "Hide All Passwords", Raw = "HIDE_ALL", Section = 2, IsValid = true });
            }

            return new CustomDropdownResult(
                options,
                (cell, opt) => Commit(cell, opt.Raw),
                AllowOnLockedCell: true);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[FuelCardPasswordMask] Build failed", ex);
            return null;
        }
    }

    private static void Commit(dynamic cell, string raw)
    {
        try
        {
            switch (raw)
            {
                case "SHOW": cell.NumberFormat = VisibleFormat; break;
                case "HIDE": cell.NumberFormat = MaskedFormat; break;
                case "SHOW_ALL":
                case "HIDE_ALL":
                    {
                        dynamic? table = null;
                        try { table = cell.ListObject; } catch { }
                        if (table != null)
                            SetColumnFormatOnTable(table, raw == "SHOW_ALL" ? VisibleFormat : MaskedFormat);
                        break;
                    }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[FuelCardPasswordMask] Commit failed", ex);
        }
    }
}
