namespace SKSB_App.Core.RuntimeUI.DropDown;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// MASKED COLUMN BEHAVIOR (Show / Hide number-format mask on one table column)
// =========================================================================

public sealed class MaskedColumnBehavior
{
    private readonly string _tableName;
    private readonly string _columnHeader;
    private readonly string _singularNoun;
    private readonly string _pluralNoun;
    private readonly string _maskedFormat;
    private readonly string _visibleFormat;
    private readonly string _logTag;

    public MaskedColumnBehavior(
        string tableName,
        string columnHeader,
        string singularNoun = "Password",
        string? pluralNoun = null,
        string maskedFormat = "\"****\";\"****\";\"****\";\"****\"",
        string visibleFormat = "@",
        string? logTag = null)
    {
        _tableName = tableName;
        _columnHeader = columnHeader;
        _singularNoun = singularNoun;
        _pluralNoun = pluralNoun ?? singularNoun + "s";
        _maskedFormat = maskedFormat;
        _visibleFormat = visibleFormat;
        _logTag = logTag ?? "MaskedColumnBehavior";
    }

    // =========================================================================
    // 1. LIFECYCLE REGISTRATION
    // =========================================================================
    public void Register()
    {
        CustomDropdowns.Register(AppliesTo, Build, allowOnLockedCell: true);
    }

    // =========================================================================
    // 2. TABLE FORMAT HELPERS
    // =========================================================================
    public void PrepareForPopulate(dynamic ws) => SetColumnFormat(ws, _visibleFormat);

    public void ApplyMaskToTable(dynamic ws) => SetColumnFormat(ws, _maskedFormat);

    private void SetColumnFormat(dynamic ws, string format)
    {
        try
        {
            dynamic? table = null;
            try { table = ws.ListObjects[_tableName]; } catch { }
            if (table == null) return;
            SetColumnFormatOnTable(table, format);
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{_logTag}] SetColumnFormat failed", ex);
        }
    }

    private void SetColumnFormatOnTable(dynamic table, string format)
    {
        dynamic? col = null;
        try { col = table.ListColumns[_columnHeader]; } catch { }
        if (col == null) return;

        dynamic? body = null;
        try { body = col.DataBodyRange; } catch { }
        if (body == null) return;

        try { body.NumberFormat = format; } catch { }
    }

    private static bool IsMaskedFormat(string? fmt) =>
        !string.IsNullOrEmpty(fmt) && fmt.Contains("****", StringComparison.Ordinal);

    // =========================================================================
    // 3. CUSTOM DROPDOWN PROVIDER
    // =========================================================================
    private bool AppliesTo(dynamic singleCell)
    {
        if (SheetOperations.IsTemplateEditMode) return false;

        try
        {
            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }
            if (table == null) return false;

            string tableName = table.Name?.ToString() ?? string.Empty;
            if (!string.Equals(tableName, _tableName, StringComparison.OrdinalIgnoreCase)) return false;

            if (!Commands.IsInsideTableDataBody(singleCell, table)) return false;

            dynamic ws = singleCell.Worksheet;
            int headerRow = (int)table.HeaderRowRange.Row;
            int col = (int)singleCell.Column;
            string header = ws.Cells[headerRow, col].Value2?.ToString()?.Trim() ?? string.Empty;
            return string.Equals(header, _columnHeader, StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return false;
        }
    }

    private CustomDropdownResult? Build(dynamic singleCell)
    {
        try
        {
            string? fmt = null;
            try { fmt = singleCell.NumberFormat?.ToString(); } catch { }
            bool isMasked = IsMaskedFormat(fmt);

            var options = new List<DropdownOption>(2);
            if (isMasked)
            {
                options.Add(new DropdownOption { Display = $"Show {_singularNoun}", Raw = "SHOW", Section = 1, IsValid = true });
                options.Add(new DropdownOption { Display = $"Show All {_pluralNoun}", Raw = "SHOW_ALL", Section = 2, IsValid = true });
            }
            else
            {
                options.Add(new DropdownOption { Display = $"Hide {_singularNoun}", Raw = "HIDE", Section = 1, IsValid = true });
                options.Add(new DropdownOption { Display = $"Hide All {_pluralNoun}", Raw = "HIDE_ALL", Section = 2, IsValid = true });
            }

            return new CustomDropdownResult(
                options,
                (cell, opt) => Commit(cell, opt.Raw),
                AllowOnLockedCell: true);
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{_logTag}] Build failed", ex);
            return null;
        }
    }

    private void Commit(dynamic cell, string raw)
    {
        try
        {
            switch (raw)
            {
                case "SHOW": cell.NumberFormat = _visibleFormat; break;
                case "HIDE": cell.NumberFormat = _maskedFormat; break;
                case "SHOW_ALL":
                case "HIDE_ALL":
                    {
                        dynamic? table = null;
                        try { table = cell.ListObject; } catch { }
                        if (table != null)
                            SetColumnFormatOnTable(table, raw == "SHOW_ALL" ? _visibleFormat : _maskedFormat);
                        break;
                    }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{_logTag}] Commit failed", ex);
        }
    }
}
