namespace SKSB_App.Core.RuntimeUI.TableSort;

using System.Text;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.TableRowManager;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>Shared table-sort API used by the Ribbon, Load hooks and AI tools. Call on Excel's macro thread.</summary>
public static class TableSortEngine
{
    private const int MaxLevels = 5;
    private const int MaxContextChars = 3500;

    // =========================================================================
    // 1. DISCOVERY
    // =========================================================================
    private static bool IsAuxiliarySheet(string? name) =>
        string.Equals(name, SheetOperations.LookupsSheetName, StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, SheetOperations.DataSheetName, StringComparison.OrdinalIgnoreCase);

    public static dynamic? ResolveActiveTable(dynamic? xlApp = null)
    {
        dynamic? table = null;
        try { table = TableRowManager.ResolveActiveTable(); } catch { }
        if (table is not null) return table;

        try
        {
            dynamic app = xlApp ?? ExcelDnaUtil.Application;
            dynamic? ws = app.ActiveWorkbook?.ActiveSheet;
            if (ws is null || IsAuxiliarySheet((string)ws.Name)) return null;
            if ((int)ws.ListObjects.Count > 0) return ws.ListObjects[1];
        }
        catch { }
        return null;
    }

    private static List<TableSortColumnInfo> ReadColumns(dynamic lo)
    {
        var cols = new List<TableSortColumnInfo>();
        try
        {
            int n = (int)lo.ListColumns.Count;
            for (int i = 1; i <= n; i++)
            {
                string name = string.Empty;
                try { name = Convert.ToString(lo.ListColumns[i].Name) ?? string.Empty; } catch { }
                cols.Add(new TableSortColumnInfo(i, name));
            }
        }
        catch { }
        return cols;
    }

    public static List<SheetTableInfo> GetSheetTables(dynamic? worksheet = null)
    {
        var result = new List<SheetTableInfo>();
        try
        {
            dynamic? ws = worksheet;
            if (ws is null)
            {
                dynamic app = ExcelDnaUtil.Application;
                ws = app.ActiveWorkbook?.ActiveSheet;
            }
            if (ws is null) return result;
            string sheetName = Convert.ToString(ws.Name) ?? string.Empty;
            int count = (int)ws.ListObjects.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic lo = ws.ListObjects[i];
                result.Add(new SheetTableInfo(sheetName, Convert.ToString(lo.Name) ?? string.Empty, ReadColumns(lo)));
            }
        }
        catch { }
        return result;
    }

    public static List<SheetTableInfo> GetWorkbookTables(dynamic? workbook = null)
    {
        var result = new List<SheetTableInfo>();
        try
        {
            dynamic? wb = workbook;
            if (wb is null)
            {
                dynamic app = ExcelDnaUtil.Application;
                wb = app.ActiveWorkbook;
            }
            if (wb is null) return result;
            int n = (int)wb.Worksheets.Count;
            for (int i = 1; i <= n; i++)
            {
                dynamic ws = wb.Worksheets[i];
                if (IsAuxiliarySheet(Convert.ToString(ws.Name))) continue;
                result.AddRange(GetSheetTables((object)ws));
            }
        }
        catch { }
        return result;
    }

    public static string BuildAiWorkbookContext(string? moduleName = null)
    {
        try
        {
            var sb = new StringBuilder();
            string sheet = string.Empty, table = string.Empty;
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                sheet = Convert.ToString(app.ActiveWorkbook?.ActiveSheet?.Name) ?? string.Empty;
                dynamic? t = ResolveActiveTable(app);
                table = t is null ? string.Empty : Convert.ToString(t.Name) ?? string.Empty;
            }
            catch { }

            try
            {
                string key = !string.IsNullOrWhiteSpace(AuthContext.ActiveModuleKey) ? AuthContext.ActiveModuleKey : moduleName ?? string.Empty;
                string access = string.IsNullOrEmpty(key) ? "n/a"
                    : AuthContext.CanApprove(key) ? "Approve" : AuthContext.CanEdit(key) ? "Edit" : "ReadOnly";
                bool offline = SKSB_App.Core.Integration.Database.ServerEnvironment.SimulateOffline
                    || SKSB_App.Core.Integration.Database.ServerEnvironment.IsOffline;
                sb.Append("Location: manager=").Append(key).Append(" | access=").Append(access)
                  .Append(" | mode=").Append(offline ? "Offline" : "Online").Append('\n');

                dynamic app2 = ExcelDnaUtil.Application;
                dynamic? cell = app2.ActiveCell;
                if (cell is not null)
                {
                    string tName = string.Empty, colName = string.Empty;
                    try
                    {
                        dynamic? lo = cell.ListObject;
                        if (lo is not null)
                        {
                            tName = Convert.ToString(lo.Name) ?? string.Empty;
                            int rel = (int)cell.Column - (int)lo.Range.Column + 1;
                            if (rel >= 1 && rel <= (int)lo.ListColumns.Count)
                            {
                                string h = Convert.ToString(lo.ListColumns[rel].Name) ?? string.Empty;
                                if (!TableColumnPolicy.IsColumnRestricted(tName, h)) colName = h;
                            }
                        }
                    }
                    catch { }
                    if (sheet.Length > 0 || tName.Length > 0)
                        sb.Append("Cursor: sheet=").Append(sheet).Append(" | table=").Append(tName)
                          .Append(" | column=").Append(colName).Append('\n');
                }
            }
            catch { }

            sb.Append("Manager: ").Append(moduleName ?? string.Empty)
              .Append(" | Active Sheet: ").Append(sheet)
              .Append(" | Active Table: ").Append(table).Append('\n');

            foreach (var info in GetWorkbookTables())
            {
                var visibleCols = info.Columns.Where(c => !TableColumnPolicy.IsColumnRestricted(info.TableName, c.HeaderName)).Select(c => c.HeaderName);
                string line = $"{info.SheetName} / {info.TableName}: [{string.Join(", ", visibleCols)}]\n";
                if (sb.Length + line.Length > MaxContextChars) break;
                sb.Append(line);
            }
            return sb.ToString().TrimEnd();
        }
        catch
        {
            return string.Empty;
        }
    }

    // =========================================================================
    // 2. CURRENT STATE
    // =========================================================================
    public static List<TableSortCriterion> GetCurrentSort(dynamic table)
    {
        var list = new List<TableSortCriterion>();
        try
        {
            dynamic fields = table.Sort.SortFields;
            int count = (int)fields.Count;
            int baseCol = (int)table.Range.Column;
            for (int i = 1; i <= count; i++)
            {
                try
                {
                    dynamic field = fields[i];
                    int rel = (int)field.Key.Column - baseCol + 1;
                    if (rel < 1 || rel > (int)table.ListColumns.Count) continue;
                    string name = Convert.ToString(table.ListColumns[rel].Name) ?? string.Empty;
                    var dir = Convert.ToInt32(field.Order) == 2 ? SortDirection.Descending : SortDirection.Ascending;
                    list.Add(new TableSortCriterion(name, dir));
                }
                catch { }
            }
        }
        catch { list.Clear(); }
        return list;
    }

    public static (string? SheetName, string? TableName, List<TableSortCriterion> Criteria, bool HasTable) GetActiveTableSortState()
    {
        try
        {
            dynamic? table = ResolveActiveTable();
            if (table is null) return (null, null, new List<TableSortCriterion>(), false);
            string? sheet = null, name = null;
            try { sheet = Convert.ToString(table.Parent.Name); } catch { }
            try { name = Convert.ToString(table.Name); } catch { }
            return (sheet, name, GetCurrentSort(table), true);
        }
        catch
        {
            return (null, null, new List<TableSortCriterion>(), false);
        }
    }

    public static string FormatSortSummary(IReadOnlyList<TableSortCriterion> criteria, int maxItems = 2)
    {
        if (criteria == null || criteria.Count == 0) return Loc.T("ribbon.sort.statusDefault");
        string text = string.Join(", ", criteria.Take(maxItems)
            .Select(c => $"{c.ColumnHeader} {(c.Direction == SortDirection.Descending ? "↓" : "↑")}"));
        if (criteria.Count > maxItems) text += $" (+{criteria.Count - maxItems})";
        return text;
    }

    // =========================================================================
    // 3. APPLY / CLEAR
    // =========================================================================
    private static int ResolveColumnIndex(dynamic table, string header)
    {
        string wanted = (header ?? string.Empty).Trim();
        if (wanted.Length == 0) return 0;
        var names = new List<string>();
        int n = (int)table.ListColumns.Count;
        for (int i = 1; i <= n; i++)
            names.Add((Convert.ToString(table.ListColumns[i].Name) ?? string.Empty).Trim());

        for (int i = 0; i < names.Count; i++)
            if (string.Equals(names[i], wanted, StringComparison.OrdinalIgnoreCase)) return i + 1;

        string token = TableMapper.NormalizeHeader(wanted);
        if (token.Length == 0) return 0;
        for (int i = 0; i < names.Count; i++)
            if (TableMapper.NormalizeHeader(names[i]) == token) return i + 1;

        int found = 0, hits = 0;
        for (int i = 0; i < names.Count; i++)
        {
            if (TableMapper.NormalizeHeader(names[i]).Contains(token, StringComparison.OrdinalIgnoreCase))
            {
                hits++;
                found = i + 1;
            }
        }
        return hits == 1 ? found : 0;
    }

    public static TableSortResult ApplySort(dynamic table, IReadOnlyList<TableSortCriterion> criteria, bool persist = true)
    {
        string? sheetName = null, tableName = null;
        try { sheetName = Convert.ToString(table.Parent.Name); } catch { }
        try { tableName = Convert.ToString(table.Name); } catch { }
        var applied = new List<TableSortCriterion>();
        var resolved = new List<(int Col, SortDirection Dir)>();

        try
        {
            if (table is null || criteria is null)
                return new TableSortResult(false, sheetName, tableName, applied, "No table or criteria.");

            foreach (var c in criteria)
            {
                if (resolved.Count >= MaxLevels) break;
                if (TableColumnPolicy.IsColumnRestricted(tableName, c.ColumnHeader)) continue;
                int idx = ResolveColumnIndex(table, c.ColumnHeader);
                if (idx <= 0 || resolved.Any(r => r.Col == idx)) continue;
                resolved.Add((idx, c.Direction));
                applied.Add(new TableSortCriterion(Convert.ToString(table.ListColumns[idx].Name) ?? c.ColumnHeader, c.Direction));
            }

            if (resolved.Count == 0)
                return new TableSortResult(false, sheetName, tableName, applied, Loc.T("ribbon.sort.noColumns"));

            bool hasRows = false;
            try { hasRows = table.DataBodyRange is not null && (int)table.DataBodyRange.Rows.Count > 1; } catch { }

            if (hasRows)
            {
                using var _ = SheetOperations.Freeze();
                bool hadTotals = false;
                try { hadTotals = (bool)table.ShowTotals; } catch { }
                try
                {
                    if (hadTotals) table.ShowTotals = false;
                    dynamic sort = table.Sort;
                    sort.SortFields.Clear();
                    foreach (var (col, dir) in resolved)
                    {
                        dynamic key = table.ListColumns[col].Range;
                        int order = dir == SortDirection.Descending ? 2 : 1;
                        try { sort.SortFields.Add2(Key: key, SortOn: 0, Order: order, DataOption: 0); }
                        catch { sort.SortFields.Add(Key: key, SortOn: 0, Order: order, DataOption: 0); }
                    }
                    sort.Header = 1;
                    sort.MatchCase = false;
                    sort.Orientation = 1;
                    sort.SortMethod = 1;
                    sort.Apply();
                }
                finally
                {
                    if (hadTotals) { try { table.ShowTotals = true; } catch { } }
                }
            }

            if (persist && !string.IsNullOrWhiteSpace(tableName))
                TableSortPreferences.SaveSort(tableName, applied);

            try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
            return new TableSortResult(true, sheetName, tableName, applied);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ApplySort failed on '{tableName}' ({ex.GetType().Name}: {ex.Message})");
            return new TableSortResult(false, sheetName, tableName, applied, ex.Message);
        }
    }

    public static bool ApplyHiddenColumnsByName(string? sheetName, string? tableName, IReadOnlyList<string>? hiddenColumns,
        bool persist = false, bool activateSheet = false)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            if (wb is null) return false;

            dynamic? targetTable = null;
            dynamic? targetSheet = null;
            string tn = (tableName ?? string.Empty).Trim();
            string sn = (sheetName ?? string.Empty).Trim();
            string tnNorm = TableMapper.NormalizeHeader(tn);

            if (tn.Length > 0)
            {
                for (int pass = 0; pass < 2 && targetTable is null; pass++)
                {
                    int n = (int)wb.Worksheets.Count;
                    for (int i = 1; i <= n && targetTable is null; i++)
                    {
                        dynamic ws = wb.Worksheets[i];
                        string wsName = Convert.ToString(ws.Name) ?? string.Empty;
                        if (IsAuxiliarySheet(wsName)) continue;
                        if (pass == 0 && (sn.Length == 0 || !string.Equals(wsName, sn, StringComparison.OrdinalIgnoreCase))) continue;
                        int lc = (int)ws.ListObjects.Count;
                        for (int j = 1; j <= lc; j++)
                        {
                            dynamic lo = ws.ListObjects[j];
                            string loName = Convert.ToString(lo.Name) ?? string.Empty;
                            if (string.Equals(loName, tn, StringComparison.OrdinalIgnoreCase)
                                || (tnNorm.Length > 0 && TableMapper.NormalizeHeader(loName) == tnNorm))
                            {
                                targetTable = lo;
                                targetSheet = ws;
                                break;
                            }
                        }
                    }
                }
            }
            else if (sn.Length > 0)
            {
                int n = (int)wb.Worksheets.Count;
                for (int i = 1; i <= n; i++)
                {
                    dynamic ws = wb.Worksheets[i];
                    if (!string.Equals(Convert.ToString(ws.Name) ?? string.Empty, sn, StringComparison.OrdinalIgnoreCase)) continue;
                    if ((int)ws.ListObjects.Count > 0) { targetTable = ws.ListObjects[1]; targetSheet = ws; }
                    break;
                }
            }
            else
            {
                targetTable = ResolveActiveTable(app);
                try { targetSheet = targetTable?.Parent; } catch { }
            }

            if (targetTable is null) return false;
            if (activateSheet && targetSheet is not null)
            {
                try { targetSheet.Activate(); } catch { }
            }
            return ApplyHiddenColumns(targetTable, hiddenColumns, persist);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ApplyHiddenColumnsByName failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    public static TableSortResult ApplySortByName(string? sheetName, string? tableName, IReadOnlyList<TableSortCriterion> criteria,
        bool persist = true, bool activateSheet = false)
    {
        dynamic? targetTable = null;
        dynamic? targetSheet = null;
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            if (wb is null)
                return new TableSortResult(false, sheetName, tableName, Array.Empty<TableSortCriterion>(), "No active workbook.");

            if (!string.IsNullOrWhiteSpace(tableName))
            {
                string tn = tableName.Trim();
                string tnNorm = TableMapper.NormalizeHeader(tn);
                // Two passes: preferred sheet first, then any non-auxiliary sheet.
                for (int pass = 0; pass < 2 && targetTable is null; pass++)
                {
                    int n = (int)wb.Worksheets.Count;
                    for (int i = 1; i <= n && targetTable is null; i++)
                    {
                        dynamic ws = wb.Worksheets[i];
                        string wsName = Convert.ToString(ws.Name) ?? string.Empty;
                        if (IsAuxiliarySheet(wsName)) continue;
                        if (pass == 0 && (string.IsNullOrWhiteSpace(sheetName) || !string.Equals(wsName, sheetName.Trim(), StringComparison.OrdinalIgnoreCase))) continue;
                        int lc = (int)ws.ListObjects.Count;
                        for (int j = 1; j <= lc; j++)
                        {
                            dynamic lo = ws.ListObjects[j];
                            string loName = Convert.ToString(lo.Name) ?? string.Empty;
                            if (string.Equals(loName, tn, StringComparison.OrdinalIgnoreCase)
                                || (tnNorm.Length > 0 && TableMapper.NormalizeHeader(loName) == tnNorm))
                            {
                                targetTable = lo;
                                targetSheet = ws;
                                break;
                            }
                        }
                    }
                }
            }
            else if (!string.IsNullOrWhiteSpace(sheetName))
            {
                string sn = sheetName.Trim();
                int n = (int)wb.Worksheets.Count;
                for (int i = 1; i <= n; i++)
                {
                    dynamic ws = wb.Worksheets[i];
                    string wsName = Convert.ToString(ws.Name) ?? string.Empty;
                    if (!string.Equals(wsName, sn, StringComparison.OrdinalIgnoreCase)) continue;
                    if ((int)ws.ListObjects.Count > 0)
                    {
                        targetTable = ws.ListObjects[1];
                        targetSheet = ws;
                    }
                    break;
                }
            }
            else
            {
                targetTable = ResolveActiveTable(app);
                try { targetSheet = targetTable?.Parent; } catch { }
            }

            if (targetTable is null)
                return new TableSortResult(false, sheetName, tableName, Array.Empty<TableSortCriterion>(), Loc.T("ribbon.sort.noTable"));

            if (activateSheet && targetSheet is not null)
            {
                try { targetSheet.Activate(); } catch { }
            }
            return ApplySort(targetTable, criteria, persist);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ApplySortByName failed ({ex.GetType().Name}: {ex.Message})");
            return new TableSortResult(false, sheetName, tableName, Array.Empty<TableSortCriterion>(), ex.Message);
        }
    }

    public static bool ClearSort(dynamic table, bool clearPreference = true)
    {
        if (table is null) return false;
        bool ok = true;
        try
        {
            using var _ = SheetOperations.Freeze();
            try { table.Sort.SortFields.Clear(); } catch { ok = false; }
        }
        catch { ok = false; }

        if (clearPreference)
        {
            try
            {
                string? name = Convert.ToString(table.Name);
                if (!string.IsNullOrWhiteSpace(name)) TableSortPreferences.ClearSavedSort(name);
            }
            catch { }
        }
        try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
        return ok;
    }

    // =========================================================================
    // 3b. DEFAULT FILTER PROVIDERS (e.g. Project Focus)
    // =========================================================================
    private static readonly object _hookSync = new();
    private static readonly Dictionary<string, Func<TableFilterSpec?>> _defaultFilters = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, TableFilterSpec?> _activeFilters = new(StringComparer.OrdinalIgnoreCase);

    public static void RegisterDefaultFilter(string tableName, Func<TableFilterSpec?> defaultFilterProvider)
    {
        if (string.IsNullOrWhiteSpace(tableName) || defaultFilterProvider is null) return;
        lock (_hookSync) _defaultFilters[tableName] = defaultFilterProvider;
    }

    public static void UnregisterDefaultFilter(string tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return;
        lock (_hookSync)
        {
            _defaultFilters.Remove(tableName);
            _activeFilters.Remove(tableName);
        }
    }

    public static TableFilterSpec? GetDefaultFilter(string? tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return null;
        Func<TableFilterSpec?>? provider;
        lock (_hookSync) _defaultFilters.TryGetValue(tableName, out provider);
        if (provider is null) return null;
        try { return provider(); }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] Default filter provider failed on '{tableName}' ({ex.GetType().Name}: {ex.Message})");
            return null;
        }
    }

    private static readonly Dictionary<string, Func<IReadOnlyList<TableFilterPreset>>> _filterPresets = new(StringComparer.OrdinalIgnoreCase);

    public static void RegisterFilterPresets(string tableName, Func<IReadOnlyList<TableFilterPreset>> provider)
    {
        if (string.IsNullOrWhiteSpace(tableName) || provider is null) return;
        lock (_hookSync) _filterPresets[tableName] = provider;
    }

    public static void UnregisterFilterPresets(string tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return;
        lock (_hookSync) _filterPresets.Remove(tableName);
    }

    public static IReadOnlyList<TableFilterPreset> GetFilterPresets(string? tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return Array.Empty<TableFilterPreset>();
        Func<IReadOnlyList<TableFilterPreset>>? provider;
        lock (_hookSync) _filterPresets.TryGetValue(tableName, out provider);
        if (provider is null) return Array.Empty<TableFilterPreset>();
        try { return provider() ?? Array.Empty<TableFilterPreset>(); }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] Filter preset provider failed on '{tableName}' ({ex.GetType().Name}: {ex.Message})");
            return Array.Empty<TableFilterPreset>();
        }
    }

    public static bool HasDefaultFilter(string? tableName) => GetDefaultFilter(tableName) is { IsEmpty: false };

    public static string? GetDefaultFilterSummary(string? tableName) => FormatFilterSummary(GetDefaultFilter(tableName));

    public static TableFilterSpec? GetActiveFilter(dynamic? table)
    {
        if (table is null || !(bool)IsTableFiltered(table)) return null;
        string? name = null;
        try { name = Convert.ToString(table.Name); } catch { }
        return GetActiveFilterByName(name);
    }

    private static TableFilterSpec? GetActiveFilterByName(string? tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return null;
        lock (_hookSync) return _activeFilters.TryGetValue(tableName, out var f) ? f : null;
    }

    private static void SetActiveFilter(string? tableName, TableFilterSpec? filter)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return;
        lock (_hookSync) _activeFilters[tableName] = filter;
    }

    public static string FormatFilterSummary(TableFilterSpec? filter, int maxChars = 60)
    {
        if (filter == null || filter.IsEmpty) return string.Empty;
        string text;
        if (!string.IsNullOrWhiteSpace(filter.DisplaySummary))
        {
            text = filter.DisplaySummary!;
        }
        else
        {
            text = string.Join(" OR ", filter.Groups
                .Where(g => g?.Conditions is { Count: > 0 })
                .Select(g => string.Join(" & ", g.Conditions.Select(c =>
                    $"{c.ColumnHeader}{(c.Mode == FilterMatchMode.Contains ? "~" : "=")}{string.Join(",", c.Values ?? Array.Empty<string>())}"))));
        }
        if (maxChars > 3 && text.Length > maxChars) text = text[..(maxChars - 3)] + "...";
        return text;
    }

    public static bool IsTableFiltered(dynamic? table)
    {
        try { return table?.AutoFilter != null && (bool)table.AutoFilter.FilterMode; }
        catch { return false; }
    }

    // =========================================================================
    // 3c. FILTER APPLY / CLEAR / VIEW
    // =========================================================================
    private static string CellText(object[,] data, int rOff, int cOff, int r, int c)
    {
        try
        {
            int ri = rOff + r - 1, ci = cOff + c - 1;
            if (ri < data.GetLowerBound(0) || ri > data.GetUpperBound(0) || ci < data.GetLowerBound(1) || ci > data.GetUpperBound(1)) return string.Empty;
            return (Convert.ToString(data[ri, ci]) ?? string.Empty).Trim();
        }
        catch { return string.Empty; }
    }

    private static (object[,] Data, int Rows, int Cols, int ROff, int COff) ReadBody(object tableObj)
    {
        dynamic table = tableObj;
        dynamic body = table.DataBodyRange;
        int rows = (int)body.Rows.Count;
        int cols = (int)body.Columns.Count;
        object[,] data = TableMapper.GetRange2DValues(body, rows, cols);
        int rOff = data.GetLength(0) > rows ? 1 : data.GetLowerBound(0);
        int cOff = data.GetLength(1) > cols ? 1 : data.GetLowerBound(1);
        return (data, rows, cols, rOff, cOff);
    }

    private static bool RowMatchesCondition(string cellText, TableFilterCondition cond)
    {
        if (cond.Values == null || cond.Values.Count == 0) return true;
        if (cond.Mode == FilterMatchMode.Contains)
        {
            // Enum-backed values may be shown with '_' or ' ' (e.g. Vehicle_Service / Vehicle Service).
            string normCell = cellText.Replace('_', ' ');
            var tokens = normCell.Split(',').Select(t => t.Trim()).Where(t => t.Length > 0).ToList();
            return cond.Values.Any(v =>
            {
                string want = (v ?? string.Empty).Trim().Replace('_', ' ');
                if (want.Length == 0) return false;
                return tokens.Any(t => string.Equals(t, want, StringComparison.OrdinalIgnoreCase))
                    || normCell.Contains(want, StringComparison.OrdinalIgnoreCase);
            });
        }
        return cond.Values.Any(v => string.Equals(cellText, (v ?? string.Empty).Trim(), StringComparison.OrdinalIgnoreCase));
    }

    public static Dictionary<string, List<string>> GetColumnDistinctValues(dynamic? table, int maxPerCol = 200)
    {
        var result = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        if (table is null) return result;
        try
        {
            var headers = new List<string>();
            int n = (int)table.ListColumns.Count;
            for (int i = 1; i <= n; i++) headers.Add((Convert.ToString(table.ListColumns[i].Name) ?? string.Empty).Trim());
            foreach (var h in headers) if (h.Length > 0) result[h] = new List<string>();
            if (table.DataBodyRange == null) return result;

            var (data, rows, cols, rOff, cOff) = ReadBody((object)table);
            for (int c = 1; c <= Math.Min(cols, headers.Count); c++)
            {
                string h = headers[c - 1];
                if (h.Length == 0) continue;
                var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int r = 1; r <= rows; r++)
                {
                    string text = CellText(data, rOff, cOff, r, c);
                    if (text.Length == 0) continue;
                    set.Add(text);
                    if (text.Contains(", "))
                        foreach (var tok in text.Split(',')) { string t = tok.Trim(); if (t.Length > 0) set.Add(t); }
                }
                result[h] = set.OrderBy(s => s, StringComparer.OrdinalIgnoreCase).Take(Math.Max(1, maxPerCol)).ToList();
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] GetColumnDistinctValues failed ({ex.GetType().Name}: {ex.Message})");
        }
        return result;
    }

    public static bool ApplyFilter(dynamic table, TableFilterSpec? filter, bool persist = true)
    {
        if (table is null) return false;
        if (filter == null || filter.IsEmpty) return (bool)ClearFilter(table, persist);

        string? tableName = null;
        try { tableName = Convert.ToString(table.Name); } catch { }

        try
        {
            // Resolve columns; drop unresolvable conditions / empty groups.
            var resolvedGroups = new List<List<(int Col, TableFilterCondition Cond)>>();
            foreach (var g in filter.Groups)
            {
                if (g?.Conditions == null) continue;
                var conds = new List<(int Col, TableFilterCondition Cond)>();
                foreach (var cond in g.Conditions)
                {
                    if (cond == null) continue;
                    if (TableColumnPolicy.IsColumnRestricted(tableName, cond.ColumnHeader)) continue;
                    int idx = (int)ResolveColumnIndex(table, cond.ColumnHeader);
                    if (idx > 0) conds.Add((idx, cond));
                }
                if (conds.Count > 0) resolvedGroups.Add(conds);
            }
            if (resolvedGroups.Count == 0)
            {
                ClearFilterCore(table, false);
                return false;
            }

            if (table.DataBodyRange == null)
            {
                SetActiveFilter(tableName, filter);
                if (persist && !string.IsNullOrWhiteSpace(tableName)) TableSortPreferences.SaveFilter(tableName!, filter, filterOverridden: true);
                try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
                return true;
            }

            var (data, rows, _, rOff, cOff) = ReadBody((object)table);

            if (resolvedGroups.Count == 1)
            {
                var perColumn = new List<(int Col, object[] Criteria)>();
                foreach (var (colIdx, cond) in resolvedGroups[0])
                {
                    var criteria = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    for (int r = 1; r <= rows; r++)
                    {
                        string text = CellText(data, rOff, cOff, r, colIdx);
                        if (text.Length > 0 && RowMatchesCondition(text, cond)) criteria.Add(text);
                    }
                    criteria.Add("="); // keep blank new-entry rows visible
                    perColumn.Add((colIdx, criteria.Cast<object>().ToArray()));
                }

                using var _ = SheetOperations.Freeze();
                table.ShowAutoFilter = true;
                table.ShowAutoFilterDropDown = true;
                if ((bool)IsTableFiltered(table)) table.AutoFilter.ShowAllData();
                foreach (var (col, crit) in perColumn)
                    table.Range.AutoFilter(col, crit, 7 /* xlFilterValues */);
            }
            else
            {
                int keyCol = (int)ResolveColumnIndex(table, "Project Code");
                if (keyCol <= 0) keyCol = 1;

                var matchedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int r = 1; r <= rows; r++)
                {
                    bool any = false;
                    foreach (var grp in resolvedGroups)
                    {
                        bool all = true;
                        foreach (var (colIdx, cond) in grp)
                        {
                            if (!RowMatchesCondition(CellText(data, rOff, cOff, r, colIdx), cond)) { all = false; break; }
                        }
                        if (all) { any = true; break; }
                    }
                    if (!any) continue;
                    string key = CellText(data, rOff, cOff, r, keyCol);
                    if (key.Length > 0) matchedKeys.Add(key);
                }
                matchedKeys.Add("="); // keep blank new-entry rows visible
                object[] keys = matchedKeys.Cast<object>().ToArray();

                using var _ = SheetOperations.Freeze();
                table.ShowAutoFilter = true;
                table.ShowAutoFilterDropDown = true;
                if ((bool)IsTableFiltered(table)) table.AutoFilter.ShowAllData();
                table.Range.AutoFilter(keyCol, keys, 7 /* xlFilterValues */);
            }

            SetActiveFilter(tableName, filter);
            if (persist && !string.IsNullOrWhiteSpace(tableName)) TableSortPreferences.SaveFilter(tableName!, filter, filterOverridden: true);
            try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ApplyFilter failed on '{tableName}' ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    public static bool ClearFilter(dynamic? table, bool persist = false)
    {
        if (table is null) return false;
        string? gateName = null;
        try { gateName = Convert.ToString(table.Name); } catch { }
        if (AuthContext.IsProjectFocusHardGated && HasDefaultFilter(gateName))
        {
            // Hard-gated Project Focus: "clear" falls back to the mandatory default filter.
            ApplyFilter(table, GetDefaultFilter(gateName), false);
            return false;
        }
        return ClearFilterCore(table, persist);
    }

    private static bool ClearFilterCore(dynamic? table, bool persist)
    {
        if (table is null) return false;
        string? tableName = null;
        try { tableName = Convert.ToString(table.Name); } catch { }
        try
        {
            if ((bool)IsTableFiltered(table))
            {
                using var _ = SheetOperations.Freeze();
                table.AutoFilter.ShowAllData();
            }
            SetActiveFilter(tableName, null);
            if (persist && !string.IsNullOrWhiteSpace(tableName)) TableSortPreferences.SaveFilter(tableName!, null, filterOverridden: true);
            try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ClearFilter failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    public static List<string> GetHiddenColumns(dynamic? table)
    {
        var hidden = new List<string>();
        if (table is null) return hidden;
        try
        {
            int n = (int)table.ListColumns.Count;
            for (int i = 1; i <= n; i++)
            {
                try
                {
                    dynamic col = table.ListColumns[i];
                    if ((bool)col.Range.EntireColumn.Hidden)
                        hidden.Add((Convert.ToString(col.Name) ?? string.Empty).Trim());
                }
                catch { }
            }
        }
        catch { hidden.Clear(); }
        return hidden;
    }

    public static bool ApplyHiddenColumns(dynamic table, IReadOnlyList<string>? hiddenColumns, bool persist = false)
    {
        if (table is null) return false;
        string? tableName = null;
        try { tableName = Convert.ToString(table.Name); } catch { }
        try
        {
            var toHide = new HashSet<int>();
            IEnumerable<string> effectiveHidden = (hiddenColumns ?? Array.Empty<string>())
                .Concat(TableColumnPolicy.GetRestrictedColumns(tableName));
            {
                foreach (var h in effectiveHidden)
                {
                    if (string.IsNullOrWhiteSpace(h)) continue;
                    int idx = 0;
                    try { idx = ResolveColumnIndex(table, h); } catch { }
                    if (idx > 0) toHide.Add(idx);
                }
            }

            bool changed = false;
            using (var _ = SheetOperations.Freeze())
            {
                int n = (int)table.ListColumns.Count;
                for (int i = 1; i <= n; i++)
                {
                    try
                    {
                        dynamic colRange = table.ListColumns[i].Range.EntireColumn;
                        bool shouldHide = toHide.Contains(i);
                        bool currentlyHidden = (bool)colRange.Hidden;
                        if (currentlyHidden != shouldHide)
                        {
                            colRange.Hidden = shouldHide;
                            changed = true;
                        }
                    }
                    catch { }
                }
            }

            if (persist && !string.IsNullOrWhiteSpace(tableName))
                TableSortPreferences.SaveHiddenColumns(tableName!, hiddenColumns);
            try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
            return changed;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ApplyHiddenColumns failed on '{tableName}' ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    public static TableSortResult ApplyView(dynamic table, IReadOnlyList<TableSortCriterion>? sortCriteria, TableFilterSpec? filter, bool persist = true, IReadOnlyList<string>? hiddenColumns = null)
    {
        string? sheetName = null, tableName = null;
        try { sheetName = Convert.ToString(table.Parent.Name); } catch { }
        try { tableName = Convert.ToString(table.Name); } catch { }
        if (table is null)
            return new TableSortResult(false, sheetName, tableName, Array.Empty<TableSortCriterion>(), Loc.T("ribbon.sort.noTable"));

        try
        {
            // Sorting an unfiltered table is safer / faster through Excel COM.
            if ((bool)IsTableFiltered(table)) ClearFilterCore(table, false);

            IReadOnlyList<TableSortCriterion> appliedSort = Array.Empty<TableSortCriterion>();
            string? error = null;
            bool ok = true;
            if (sortCriteria is { Count: > 0 })
            {
                TableSortResult sr = ApplySort(table, sortCriteria, false);
                appliedSort = sr.AppliedCriteria;
                ok = sr.Success;
                error = sr.ErrorMessage;
            }
            else
            {
                ClearSort(table, false);
            }

            if (filter is not { IsEmpty: false } && AuthContext.IsProjectFocusHardGated && HasDefaultFilter(tableName))
                filter = GetDefaultFilter(tableName);
            bool hasFilter = filter is { IsEmpty: false };
            if (hasFilter) ApplyFilter(table, filter, false);
            else SetActiveFilter(tableName, null);

            ApplyHiddenColumns(table, hiddenColumns, persist: false);

            if (persist && !string.IsNullOrWhiteSpace(tableName))
                TableSortPreferences.SaveView(tableName!, appliedSort, hasFilter ? filter : null, filterOverridden: true, hiddenColumns);

            try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
            return new TableSortResult(ok, sheetName, tableName, appliedSort, error);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ApplyView failed on '{tableName}' ({ex.GetType().Name}: {ex.Message})");
            return new TableSortResult(false, sheetName, tableName, Array.Empty<TableSortCriterion>(), ex.Message);
        }
    }

    public static bool ResetToDefault(dynamic? table)
    {
        if (table is null) return false;
        ClearSort(table, false);
        string? tableName = null;
        try { tableName = Convert.ToString(table.Name); } catch { }
        if (!string.IsNullOrWhiteSpace(tableName)) TableSortPreferences.ClearSavedView(tableName!);

        TableFilterSpec? defaultFilter = GetDefaultFilter(tableName);
        if (defaultFilter is { IsEmpty: false }) ApplyFilter(table, defaultFilter, false);
        else ClearFilter(table, false);

        ApplyHiddenColumns(table, TableColumnPolicy.GetSoftHideColumns(tableName), persist: false);

        try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
        return true;
    }

    // =========================================================================
    // 4. REAPPLY SAVED PREFERENCES (SORT + FILTER / DEFAULT FOCUS)
    // =========================================================================
    public static bool ReapplySavedSort(dynamic table, bool skipIfMatching = false)
    {
        try
        {
            string? name = Convert.ToString(table?.Name);
            if (string.IsNullOrWhiteSpace(name)) return false;
            TableViewState? view = TableSortPreferences.GetSavedView(name!);
            bool changed = false;

            var saved = view?.Sort;
            if (saved != null && saved.Count > 0)
            {
                bool same = false;
                if (skipIfMatching)
                {
                    List<TableSortCriterion> current = GetCurrentSort(table);
                    same = current.Count == saved.Count;
                    for (int i = 0; same && i < saved.Count; i++)
                    {
                        same = string.Equals(current[i].ColumnHeader.Trim(), saved[i].ColumnHeader.Trim(), StringComparison.OrdinalIgnoreCase)
                            && current[i].Direction == saved[i].Direction;
                    }
                }
                if (!same)
                {
                    TableSortResult sr = ApplySort(table, saved, false);
                    changed |= sr.Success;
                }
            }

            if (view?.HiddenColumns is { Count: > 0 } savedHidden)
            {
                bool sameHidden = false;
                if (skipIfMatching)
                {
                    List<string> currentHidden = GetHiddenColumns(table);
                    sameHidden = currentHidden.Count == savedHidden.Count
                        && savedHidden.All(h => currentHidden.Contains(h, StringComparer.OrdinalIgnoreCase));
                }
                if (!sameHidden) changed |= ApplyHiddenColumns(table, savedHidden, persist: false);
            }
            else if (!TableSortPreferences.HasSavedView(name!)
                     && (TableColumnPolicy.GetSoftHideColumns(name).Count > 0 || TableColumnPolicy.GetRestrictedColumns(name).Count > 0))
            {
                changed |= ApplyHiddenColumns(table, TableColumnPolicy.GetSoftHideColumns(name), persist: false);
            }

            TableFilterSpec? effective = view?.FilterOverridden == true ? view.Filter : GetDefaultFilter(name);
            bool isFiltered = (bool)IsTableFiltered(table);
            if (effective is { IsEmpty: false })
            {
                bool skipFilter = skipIfMatching && isFiltered && GetActiveFilterByName(name) is { IsEmpty: false };
                if (!skipFilter) changed |= (bool)ApplyFilter(table, effective, false);
            }
            else if (view?.FilterOverridden == true && isFiltered)
            {
                changed |= (bool)ClearFilter(table, false);
            }
            return changed;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ReapplySavedSort failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    public static void ReapplySavedSortsForWorkbook(dynamic? workbook = null)
    {
        try
        {
            dynamic? wb = workbook;
            if (wb is null)
            {
                dynamic app = ExcelDnaUtil.Application;
                wb = app.ActiveWorkbook;
            }
            if (wb is null) return;
            int n = (int)wb.Worksheets.Count;
            for (int i = 1; i <= n; i++)
            {
                dynamic ws = wb.Worksheets[i];
                if (IsAuxiliarySheet(Convert.ToString(ws.Name))) continue;
                int lc = (int)ws.ListObjects.Count;
                for (int j = 1; j <= lc; j++)
                    ReapplySavedSort(ws.ListObjects[j], skipIfMatching: true);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[TableSort] ReapplySavedSortsForWorkbook failed ({ex.GetType().Name}: {ex.Message})");
        }
        try { ManagerRibbonBase.InvalidateSortControls(); } catch { }
    }
}
