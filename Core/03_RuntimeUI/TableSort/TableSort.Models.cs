namespace SKSB_App.Core.RuntimeUI.TableSort;

public enum SortDirection { Ascending, Descending }

public sealed record TableSortCriterion(string ColumnHeader, SortDirection Direction = SortDirection.Ascending);

public sealed record TableSortSpec(string? SheetName, string? TableName, IReadOnlyList<TableSortCriterion> Criteria);

public sealed record TableSortResult(bool Success, string? SheetName, string? TableName, IReadOnlyList<TableSortCriterion> AppliedCriteria, string? ErrorMessage = null);

public sealed record TableSortColumnInfo(int ColumnIndex, string HeaderName);

public sealed record SheetTableInfo(string SheetName, string TableName, IReadOnlyList<TableSortColumnInfo> Columns);

// =========================================================================
// UNIFIED FILTER MODELS (conditions in a group are AND'd; groups are OR'd)
// =========================================================================
public enum FilterMatchMode { Equals, Contains }

public sealed record TableFilterCondition(string ColumnHeader, IReadOnlyList<string> Values, FilterMatchMode Mode = FilterMatchMode.Equals);

public sealed record TableFilterGroup(IReadOnlyList<TableFilterCondition> Conditions);

public sealed record TableFilterSpec(IReadOnlyList<TableFilterGroup> Groups, string? DisplaySummary = null)
{
    public bool IsEmpty => Groups == null || Groups.Count == 0 || Groups.All(g => g.Conditions == null || g.Conditions.Count == 0);
}

public sealed record TableFilterPreset(string Label, TableFilterSpec? Filter);

public sealed record TableViewState(IReadOnlyList<TableSortCriterion> Sort, TableFilterSpec? Filter, bool FilterOverridden, IReadOnlyList<string>? HiddenColumns = null);
