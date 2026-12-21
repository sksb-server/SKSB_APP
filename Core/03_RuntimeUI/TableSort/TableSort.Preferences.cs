namespace SKSB_App.Core.RuntimeUI.TableSort;

using System.Text.Json;
using SKSB_App.Core.Localization;

/// <summary>
/// Per-table saved view (sort + filter) in <c>%LOCALAPPDATA%\SKSB_App\Data\table_sort_prefs.json</c>.
/// Backward-compatible with the legacy format where each table maps to a JSON array of <c>{ Column, Descending }</c>.
/// Every operation is exception-safe: a locked or corrupt file never breaks sorting / filtering.
/// </summary>
public static class TableSortPreferences
{
    private static readonly object _ioGate = new();

    private static readonly JsonSerializerOptions _jsonOptions = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true
    };

    public const string FileName = "table_sort_prefs.json";

    public static string FilePath { get; } = Path.Combine(UserPreferences.DirectoryPath, FileName);

    private sealed class StoredCriterion
    {
        public string Column { get; set; } = string.Empty;
        public bool Descending { get; set; }
    }

    private sealed class StoredCondition
    {
        public string Column { get; set; } = string.Empty;
        public List<string> Values { get; set; } = new();
        public string Mode { get; set; } = nameof(FilterMatchMode.Equals);
    }

    private sealed class StoredGroup
    {
        public List<StoredCondition> Conditions { get; set; } = new();
    }

    private sealed class StoredFilter
    {
        public List<StoredGroup> Groups { get; set; } = new();
        public string? DisplaySummary { get; set; }
    }

    private sealed class StoredView
    {
        public List<StoredCriterion> Sort { get; set; } = new();
        public StoredFilter? Filter { get; set; }
        public bool FilterOverridden { get; set; }
        public List<string> HiddenColumns { get; set; } = new();
    }

    // =========================================================================
    // 1. VIEW API (SORT + FILTER)
    // =========================================================================
    public static TableViewState? GetSavedView(string tableName)
    {
        string key = NormKey(tableName);
        if (key.Length == 0) return null;
        var all = Load();
        if (!all.TryGetValue(key, out var stored) || stored == null) return null;
        return ToState(stored);
    }

    public static void SaveView(string tableName, IReadOnlyList<TableSortCriterion>? sort, TableFilterSpec? filter, bool filterOverridden, IReadOnlyList<string>? hiddenColumns = null)
    {
        string key = NormKey(tableName);
        if (key.Length == 0) return;
        var all = Load();
        var view = new StoredView
        {
            Sort = ToStoredSort(sort),
            Filter = ToStoredFilter(filter),
            FilterOverridden = filterOverridden,
            HiddenColumns = ToStoredHidden(hiddenColumns)
        };
        if (view.Sort.Count == 0 && !view.FilterOverridden && view.HiddenColumns.Count == 0)
        {
            if (!all.Remove(key)) return;
        }
        else
        {
            all[key] = view;
        }
        Save(all);
    }

    public static void SaveFilter(string tableName, TableFilterSpec? filter, bool filterOverridden = true)
    {
        string key = NormKey(tableName);
        if (key.Length == 0) return;
        var all = Load();
        all.TryGetValue(key, out var existing);
        SaveViewInternal(all, key, existing?.Sort ?? new List<StoredCriterion>(), ToStoredFilter(filter), filterOverridden, existing?.HiddenColumns);
    }

    public static void SaveHiddenColumns(string tableName, IReadOnlyList<string>? hiddenColumns)
    {
        string key = NormKey(tableName);
        if (key.Length == 0) return;
        var all = Load();
        all.TryGetValue(key, out var existing);
        SaveViewInternal(all, key, existing?.Sort ?? new List<StoredCriterion>(), existing?.Filter,
            existing?.FilterOverridden ?? false, hiddenColumns);
    }

    public static void ClearSavedView(string tableName)
    {
        string key = NormKey(tableName);
        if (key.Length == 0) return;
        var all = Load();
        if (all.Remove(key)) Save(all);
    }

    public static bool HasSavedView(string tableName)
    {
        var view = GetSavedView(tableName);
        return view != null && (view.Sort.Count > 0 || view.FilterOverridden || (view.HiddenColumns?.Count ?? 0) > 0);
    }

    // =========================================================================
    // 2. LEGACY SORT API (preserves any saved filter)
    // =========================================================================
    public static List<TableSortCriterion>? GetSavedSort(string tableName)
    {
        var view = GetSavedView(tableName);
        if (view == null || view.Sort.Count == 0) return null;
        return view.Sort.ToList();
    }

    public static void SaveSort(string tableName, IReadOnlyList<TableSortCriterion> criteria)
    {
        string key = NormKey(tableName);
        if (key.Length == 0) return;
        var all = Load();
        all.TryGetValue(key, out var existing);
        SaveViewInternal(all, key, ToStoredSort(criteria), existing?.Filter, existing?.FilterOverridden ?? false, existing?.HiddenColumns);
    }

    public static void ClearSavedSort(string tableName)
    {
        string key = NormKey(tableName);
        if (key.Length == 0) return;
        var all = Load();
        if (!all.TryGetValue(key, out var existing) || existing == null) return;
        SaveViewInternal(all, key, new List<StoredCriterion>(), existing.Filter, existing.FilterOverridden, existing.HiddenColumns);
    }

    public static bool HasSavedSort(string tableName) => GetSavedSort(tableName) != null;

    // =========================================================================
    // 3. CONVERSION
    // =========================================================================
    private static string NormKey(string? tableName) => (tableName ?? string.Empty).Trim();

    private static void SaveViewInternal(Dictionary<string, StoredView> all, string key, List<StoredCriterion> sort, StoredFilter? filter, bool filterOverridden, IReadOnlyList<string>? hiddenColumns = null)
    {
        var hidden = ToStoredHidden(hiddenColumns);
        if (sort.Count == 0 && !filterOverridden && hidden.Count == 0)
        {
            if (!all.Remove(key)) return;
        }
        else
        {
            all[key] = new StoredView { Sort = sort, Filter = filter, FilterOverridden = filterOverridden, HiddenColumns = hidden };
        }
        Save(all);
    }

    private static List<string> ToStoredHidden(IReadOnlyList<string>? hidden) =>
        hidden == null
            ? new List<string>()
            : hidden.Where(h => !string.IsNullOrWhiteSpace(h))
                    .Select(h => h.Trim())
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

    private static List<StoredCriterion> ToStoredSort(IReadOnlyList<TableSortCriterion>? sort) =>
        sort == null
            ? new List<StoredCriterion>()
            : sort.Where(c => c != null && !string.IsNullOrWhiteSpace(c.ColumnHeader))
                  .Select(c => new StoredCriterion { Column = c.ColumnHeader, Descending = c.Direction == SortDirection.Descending })
                  .ToList();

    private static StoredFilter? ToStoredFilter(TableFilterSpec? filter)
    {
        if (filter == null || filter.IsEmpty) return null;
        var sf = new StoredFilter { DisplaySummary = filter.DisplaySummary };
        foreach (var g in filter.Groups)
        {
            if (g?.Conditions == null || g.Conditions.Count == 0) continue;
            var sg = new StoredGroup();
            foreach (var c in g.Conditions)
            {
                if (c == null || string.IsNullOrWhiteSpace(c.ColumnHeader)) continue;
                sg.Conditions.Add(new StoredCondition
                {
                    Column = c.ColumnHeader,
                    Values = (c.Values ?? Array.Empty<string>()).Where(v => v != null).ToList(),
                    Mode = c.Mode.ToString()
                });
            }
            if (sg.Conditions.Count > 0) sf.Groups.Add(sg);
        }
        return sf.Groups.Count == 0 ? null : sf;
    }

    private static TableViewState ToState(StoredView stored)
    {
        var sort = (stored.Sort ?? new List<StoredCriterion>())
            .Where(s => s != null && !string.IsNullOrWhiteSpace(s.Column))
            .Select(s => new TableSortCriterion(s.Column, s.Descending ? SortDirection.Descending : SortDirection.Ascending))
            .ToList();
        return new TableViewState(sort, ToSpec(stored.Filter), stored.FilterOverridden, ToStoredHidden(stored.HiddenColumns));
    }

    private static TableFilterSpec? ToSpec(StoredFilter? sf)
    {
        if (sf?.Groups == null || sf.Groups.Count == 0) return null;
        var groups = new List<TableFilterGroup>();
        foreach (var sg in sf.Groups)
        {
            if (sg?.Conditions == null) continue;
            var conds = sg.Conditions
                .Where(c => c != null && !string.IsNullOrWhiteSpace(c.Column))
                .Select(c => new TableFilterCondition(
                    c.Column,
                    (c.Values ?? new List<string>()).Where(v => v != null).ToList(),
                    Enum.TryParse<FilterMatchMode>(c.Mode, true, out var m) ? m : FilterMatchMode.Equals))
                .ToList();
            if (conds.Count > 0) groups.Add(new TableFilterGroup(conds));
        }
        if (groups.Count == 0) return null;
        return new TableFilterSpec(groups, sf.DisplaySummary);
    }

    // =========================================================================
    // 4. FILE I/O
    // =========================================================================
    private static Dictionary<string, StoredView> Load()
    {
        var result = new Dictionary<string, StoredView>(StringComparer.OrdinalIgnoreCase);
        try
        {
            lock (_ioGate)
            {
                if (!File.Exists(FilePath)) return result;
                string json;
                using (var fs = new FileStream(FilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var reader = new StreamReader(fs))
                {
                    json = reader.ReadToEnd();
                }
                if (string.IsNullOrWhiteSpace(json)) return result;
                var data = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(json, _jsonOptions);
                if (data == null) return result;
                foreach (var kv in data)
                {
                    try
                    {
                        StoredView? view = null;
                        if (kv.Value.ValueKind == JsonValueKind.Array)
                        {
                            // Legacy: [ { Column, Descending } ]
                            var legacy = kv.Value.Deserialize<List<StoredCriterion>>(_jsonOptions);
                            view = new StoredView { Sort = legacy ?? new List<StoredCriterion>(), Filter = null, FilterOverridden = false };
                        }
                        else if (kv.Value.ValueKind == JsonValueKind.Object)
                        {
                            view = kv.Value.Deserialize<StoredView>(_jsonOptions);
                            if (view != null) view.Sort ??= new List<StoredCriterion>();
                        }
                        if (view != null) result[kv.Key] = view;
                    }
                    catch { }
                }
                return result;
            }
        }
        catch
        {
            return new Dictionary<string, StoredView>(StringComparer.OrdinalIgnoreCase);
        }
    }

    private static bool Save(Dictionary<string, StoredView> data)
    {
        try
        {
            lock (_ioGate)
            {
                Directory.CreateDirectory(UserPreferences.DirectoryPath);
                string json = JsonSerializer.Serialize(data, _jsonOptions);
                string tempPath = FilePath + "." + Environment.ProcessId + ".tmp";
                File.WriteAllText(tempPath, json);
                File.Move(tempPath, FilePath, overwrite: true);
                return true;
            }
        }
        catch
        {
            return false;
        }
    }
}
