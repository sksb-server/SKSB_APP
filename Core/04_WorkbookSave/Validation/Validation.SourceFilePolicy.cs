namespace SKSB_App.Core.WorkbookSave.Validation;

using System.Text.Json;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;

// =========================================================================
// 1. PROOF LOCATOR (sheet / row / column of a child-table cell, bulk reads)
// =========================================================================

/// <summary>
/// Resolves the sheet / Excel row / column of a child-table cell by its numeric ID column. Each table is indexed once
/// via bulk 2D reads and cached; never selects or activates anything. Falls back to (default sheet, 0, 0).
/// </summary>
public sealed class ProofLocator
{
    private sealed record TableIndex(string Sheet, int BodyTop, int FirstCol, Dictionary<string, int> Cols, Dictionary<long, int> RowById);

    private readonly object? _wb;
    private readonly Dictionary<string, TableIndex?> _cache = new(StringComparer.OrdinalIgnoreCase);

    public ProofLocator(object? wb) { _wb = wb; }

    /// <summary>Creates a locator over Excel's active workbook (null-safe when Excel is unavailable).</summary>
    public static ProofLocator CreateForActiveWorkbook()
    {
        object? wb = null;
        try { wb = (object?)((dynamic)ExcelDnaUtil.Application).ActiveWorkbook; } catch { }
        return new ProofLocator(wb);
    }

    public (string Sheet, int Row, int Col) Locate(string table, string[] aliases, string idHeader, long id, string header)
    {
        string fallbackSheet = aliases.Length > 0 ? aliases[0] : string.Empty;
        var idx = Get(table, aliases, idHeader);
        if (idx == null) return (fallbackSheet, 0, 0);
        if (id <= 0 || !idx.Cols.TryGetValue(TableMapper.NormalizeHeader(header), out int c) || !idx.RowById.TryGetValue(id, out int r))
            return (idx.Sheet, 0, 0);
        return (idx.Sheet, idx.BodyTop + r - 1, idx.FirstCol + c - 1);
    }

    private TableIndex? Get(string table, string[] aliases, string idHeader)
    {
        if (_cache.TryGetValue(table, out var cached)) return cached;
        TableIndex? built = null;
        try
        {
            if (_wb != null && aliases.Length > 0)
            {
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely(_wb, aliases, aliases[0]);
                dynamic? lo = null;
                if (ws != null) { try { lo = ws.ListObjects[table]; } catch { } }
                dynamic? body = lo?.DataBodyRange;
                if (ws != null && lo != null && body != null)
                {
                    int rows = (int)body!.Rows.Count, colCount = (int)lo!.Range.Columns.Count;
                    object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, colCount);
                    var cols = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                    for (int c = 1; c <= colCount; c++)
                        cols.TryAdd(TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty), c);
                    var byId = new Dictionary<long, int>();
                    if (cols.TryGetValue(TableMapper.NormalizeHeader(idHeader), out int idCol))
                    {
                        object[,] grid = TableMapper.GetRange2DValues((object)body, rows, colCount);
                        for (int r = 1; r <= rows; r++)
                            if (TableMapper.ConvertValue(grid[r, idCol], typeof(long)) is long l && l > 0) byId.TryAdd(l, r);
                    }
                    built = new TableIndex((string)ws!.Name, (int)body!.Row, (int)lo!.Range.Column, cols, byId);
                }
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ProofLocator] Locator skipped for {table}: {ex.Message}"); }
        _cache[table] = built;
        return built;
    }
}

// =========================================================================
// 2. DECLARATIVE CHILD-TABLE REQUIRED-FILE RULE
// =========================================================================

/// <summary>
/// Declares how a child history table (salaries, leaves, insurances, ...) enforces its Required Source File and how
/// file-less new rows are kept as personal local Drafts (<see cref="PersonalDraftStore"/> scope <see cref="ScopeKey"/>).
/// </summary>
public sealed class ChildSourceFileRule<TParent, TChild>
{
    public required string ScopeKey { get; init; }
    public required string ExcelTable { get; init; }
    public required string[] SheetAliases { get; init; }
    public required string IdHeader { get; init; }
    public string SourceFileHeader { get; init; } = "Source File";

    public required Func<TParent, List<TChild>> GetCollection { get; init; }
    public required Action<TParent, List<TChild>> SetCollection { get; init; }
    public required Func<TChild, long> GetId { get; init; }
    public required Action<TChild, long> SetId { get; init; }
    public required Func<TParent, string> GetParentKey { get; init; }
    public required Func<TChild, string> GetChildParentKey { get; init; }
    public Action<TParent, TChild>? BackfillFromParent { get; init; }
    public Func<List<TChild>, List<TChild>>? OrderChildren { get; init; }

    /// <summary>False for blank / uninitialized rows (skipped entirely).</summary>
    public required Func<TChild, bool> IsValidRow { get; init; }
    /// <summary>True if the row exists in the server baseline.</summary>
    public required Func<TChild, bool> IsSavedServerRow { get; init; }
    /// <summary>True if a saved server row's core (non-Remarks) fields changed vs the baseline.</summary>
    public required Func<TChild, bool> IsCoreModified { get; init; }
    /// <summary>True if the row does not require a Source File.</summary>
    public Func<TChild, bool>? IsExempt { get; init; }
    /// <summary>True if the row has a server Source File, a server file-cache hit, or a queued pending upload.</summary>
    public required Func<TChild, bool> HasProof { get; init; }
    public required Func<TParent, TChild, string> DescribeRow { get; init; }
    /// <summary>Marks a merged draft row for display (e.g. Source File cell = <c>FileButtonCellStyler.DraftAttachLabel</c>).</summary>
    public Action<TChild>? OnMarkAsLocalDraft { get; init; }

    /// <summary>Lowest temporary ID handed to merged drafts (for tables with high manual-ID floors).</summary>
    public long MinDraftTempId { get; init; } = 1L;
    /// <summary>Optional natural key used to skip a draft already promoted to a proven row of the same parent.</summary>
    public Func<TChild, string>? DraftIdentity { get; init; }
}

// =========================================================================
// 3. SOURCE FILE POLICY (validate / partition drafts / merge drafts)
// =========================================================================
public static class SourceFilePolicy
{
    private static readonly JsonSerializerOptions CloneOptions = new() { PropertyNameCaseInsensitive = true };

    // -------------------------------------------------------------------------
    // 3.1 Validation
    // -------------------------------------------------------------------------
    /// <summary>
    /// Saved server rows without proof: Error when core fields were edited (Remarks-only edits allowed), else Warning.
    /// New rows without proof: Warning (they are kept as local Drafts). Skipped entirely while offline.
    /// </summary>
    public static void ValidateTable<TParent, TChild>(
        IEnumerable<TParent> parents,
        ChildSourceFileRule<TParent, TChild> rule,
        ProofLocator locator,
        List<ValidationIssue> errors,
        List<ValidationIssue> warnings,
        bool isOffline)
    {
        if (isOffline || parents == null) return;

        foreach (var parent in parents)
        {
            if (parent == null) continue;
            var children = rule.GetCollection(parent);
            if (children == null) continue;

            foreach (var child in children)
            {
                if (child == null || !rule.IsValidRow(child)) continue;
                rule.BackfillFromParent?.Invoke(parent, child);

                if (rule.IsExempt?.Invoke(child) == true || rule.HasProof(child)) continue;

                var (sheet, row, col) = locator.Locate(rule.ExcelTable, rule.SheetAliases, rule.IdHeader, rule.GetId(child), rule.SourceFileHeader);
                string desc = rule.DescribeRow(parent, child);

                if (rule.IsSavedServerRow(child))
                {
                    if (rule.IsCoreModified(child))
                        errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, rule.ExcelTable, row, col, rule.SourceFileHeader,
                            $"{desc} requires a Source File before editing — attach a Source File first (Remarks-only edits are allowed)."));
                    else
                        warnings.Add(new ValidationIssue(ValidationSeverity.Warning, sheet, rule.ExcelTable, row, col, rule.SourceFileHeader,
                            $"{desc} has no proof — attach a Source File."));
                }
                else
                {
                    warnings.Add(new ValidationIssue(ValidationSeverity.Warning, sheet, rule.ExcelTable, row, col, rule.SourceFileHeader,
                        $"{desc} has no Source File — kept as a local Draft on this PC until a file is attached."));
                }
            }
        }
    }

    // -------------------------------------------------------------------------
    // 3.2 Partition (save): strip file-less new rows into personal local Drafts
    // -------------------------------------------------------------------------
    /// <summary>
    /// Removes new, non-exempt, file-less child rows from each parent's server-bound collection and persists them as
    /// personal Drafts (IDs reset to 0 in JSON). Returns the number of Drafts kept.
    /// </summary>
    public static int PartitionAndPersistDrafts<TParent, TChild>(
        IEnumerable<TParent> parents,
        ChildSourceFileRule<TParent, TChild> rule,
        bool allowClearDrafts = true)
    {
        var localDrafts = new List<TChild>();
        if (parents != null)
        {
            foreach (var parent in parents)
            {
                if (parent == null) continue;
                var children = rule.GetCollection(parent);
                if (children == null || children.Count == 0) continue;

                var serverChildren = new List<TChild>(children.Count);
                foreach (var child in children)
                {
                    if (child != null && rule.IsValidRow(child)
                        && !rule.IsSavedServerRow(child)
                        && !(rule.IsExempt?.Invoke(child) ?? false)
                        && !rule.HasProof(child))
                    {
                        rule.BackfillFromParent?.Invoke(parent, child);
                        TChild draft = CloneOrSelf(child);
                        rule.SetId(draft, 0);
                        localDrafts.Add(draft);
                        continue;
                    }
                    serverChildren.Add(child);
                }
                rule.SetCollection(parent, serverChildren);
            }
        }

        if (localDrafts.Count > 0 || allowClearDrafts)
            PersonalDraftStore.SaveNamed(rule.ScopeKey, localDrafts);

        if (localDrafts.Count > 0)
            AppLogger.Info($"[SourceFilePolicy] Kept {localDrafts.Count} '{rule.ScopeKey}' row(s) as personal local Drafts.");
        return localDrafts.Count;
    }

    // -------------------------------------------------------------------------
    // 3.3 Merge (load): re-attach persisted Drafts under temporary IDs
    // -------------------------------------------------------------------------
    /// <summary>
    /// Appends persisted personal Drafts to their parents with fresh temporary IDs above the current maximum.
    /// Returns the assigned temporary IDs (so callers can classify them as Drafts, never as server rows).
    /// </summary>
    public static HashSet<long> MergePersistedDrafts<TParent, TChild>(
        IList<TParent> parents,
        ChildSourceFileRule<TParent, TChild> rule)
    {
        var assigned = new HashSet<long>();
        if (parents == null || parents.Count == 0) return assigned;

        var drafts = PersonalDraftStore.LoadNamed<TChild>(rule.ScopeKey);
        if (drafts.Count == 0) return assigned;

        long maxExisting = parents
            .Where(p => p != null)
            .SelectMany(p => rule.GetCollection(p) ?? new List<TChild>())
            .Where(c => c != null)
            .Select(rule.GetId)
            .DefaultIfEmpty(0L)
            .Max();
        long nextTempId = Math.Max(Math.Max(1L, rule.MinDraftTempId), maxExisting + 1L);

        var byKey = new Dictionary<string, TParent>(StringComparer.Ordinal);
        foreach (var p in parents)
        {
            if (p == null) continue;
            byKey.TryAdd(RowDelta.NormUpperKey(rule.GetParentKey(p)), p);
        }

        var affected = new List<TParent>();
        foreach (var d in drafts)
        {
            if (d == null || !rule.IsValidRow(d)) continue;
            if (!byKey.TryGetValue(RowDelta.NormUpperKey(rule.GetChildParentKey(d)), out var parent)) continue;

            var col = rule.GetCollection(parent);
            if (col == null) { col = new List<TChild>(); rule.SetCollection(parent, col); col = rule.GetCollection(parent) ?? col; }

            if (rule.DraftIdentity != null)
            {
                string identity = rule.DraftIdentity(d);
                if (col.Any(e => e != null && rule.HasProof(e) && string.Equals(rule.DraftIdentity(e), identity, StringComparison.Ordinal)))
                    continue; // already promoted to a proven row
            }

            long tempId = nextTempId++;
            rule.SetId(d, tempId);
            assigned.Add(tempId);
            rule.BackfillFromParent?.Invoke(parent, d);
            rule.OnMarkAsLocalDraft?.Invoke(d);
            col.Add(d);
            if (!affected.Contains(parent)) affected.Add(parent);
        }

        if (rule.OrderChildren != null)
        {
            foreach (var parent in affected)
                rule.SetCollection(parent, rule.OrderChildren(rule.GetCollection(parent) ?? new List<TChild>()));
        }

        if (assigned.Count > 0)
            AppLogger.Info($"[SourceFilePolicy] Merged {assigned.Count} personal '{rule.ScopeKey}' Draft(s).");
        return assigned;
    }

    private static TChild CloneOrSelf<TChild>(TChild source)
    {
        try
        {
            if (source == null) return source;
            string json = JsonSerializer.Serialize(source, source.GetType(), CloneOptions);
            if (JsonSerializer.Deserialize(json, source.GetType(), CloneOptions) is TChild clone) return clone;
        }
        catch { }
        return source;
    }
}
