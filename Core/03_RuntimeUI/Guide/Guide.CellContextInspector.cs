namespace SKSB_App.Core.RuntimeUI.Guide;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.RuntimeUI.TableRowManager;
using SKSB_App.Core.Types.Attributes;
using SKSB_App.Core.WorkbookSave.Provenance;
using SKSB_App.Core.WorkbookSave.Validation;
using DropDownCommands = SKSB_App.Core.RuntimeUI.DropDown.Commands;

/// <summary>
/// Reads cell / table / rule / dropdown / formula / validation metadata for the Cell Guide panel.
/// MACRO-THREAD ONLY: every member touches Excel COM. The returned <see cref="CellGuideSnapshot"/> is
/// pure managed data. Every COM read is individually guarded so a protected sheet, a chart sheet or
/// a header-less table degrades gracefully instead of throwing.
/// </summary>
public static class CellContextInspector
{
    // =========================================================================
    // 1. ENTRY POINT
    // =========================================================================
    private const int MaxPreviewLength = 120;

    /// <summary>Module hook returning a (Title, Body) workflow hint for the row of <paramref name="cell"/>, or null.</summary>
    public delegate (string Title, string Body)? RowWorkflowGuideProvider(dynamic sheet, dynamic cell, dynamic table, CellGuideSnapshot snapshot);

    private static readonly object _workflowGuideLock = new();
    private static readonly Dictionary<string, RowWorkflowGuideProvider> _workflowGuides = new(StringComparer.OrdinalIgnoreCase);

    public static void RegisterWorkflowGuideProvider(string tableName, RowWorkflowGuideProvider provider)
    {
        if (string.IsNullOrWhiteSpace(tableName) || provider == null) return;
        lock (_workflowGuideLock) _workflowGuides[tableName] = provider;
    }

    public static void UnregisterWorkflowGuideProvider(string tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return;
        lock (_workflowGuideLock) _workflowGuides.Remove(tableName);
    }

    /// <summary>Module hook that appends extra <see cref="SourceJumpItem"/>s to the Source tab for a table.</summary>
    public delegate void SourceTabProvider(dynamic sheet, dynamic cell, dynamic table, CellGuideSnapshot snapshot);

    private static readonly object _sourceTabLock = new();
    private static readonly Dictionary<string, SourceTabProvider> _sourceTabProviders = new(StringComparer.OrdinalIgnoreCase);

    public static void RegisterSourceTabProvider(string tableName, SourceTabProvider provider)
    {
        if (string.IsNullOrWhiteSpace(tableName) || provider == null) return;
        lock (_sourceTabLock) _sourceTabProviders[tableName] = provider;
    }

    public static void UnregisterSourceTabProvider(string tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return;
        lock (_sourceTabLock) _sourceTabProviders.Remove(tableName);
    }

    /// <summary>Module hook for cells outside any ListObject (e.g. the Schedule board). Return null to fall back to OutsideTable.</summary>
    public delegate CellGuideSnapshot? OutsideTableContextProvider(dynamic sheet, dynamic cell, CellGuideSnapshot baseSnapshot);

    private static readonly object _outsideTableLock = new();
    private static readonly Dictionary<string, OutsideTableContextProvider> _outsideTableProviders = new(StringComparer.OrdinalIgnoreCase);

    public static void RegisterOutsideTableProvider(string key, OutsideTableContextProvider provider)
    {
        if (string.IsNullOrWhiteSpace(key) || provider == null) return;
        lock (_outsideTableLock) _outsideTableProviders[key] = provider;
    }

    public static void UnregisterOutsideTableProvider(string key)
    {
        if (string.IsNullOrWhiteSpace(key)) return;
        lock (_outsideTableLock) _outsideTableProviders.Remove(key);
    }

    public static CellGuideSnapshot Inspect(dynamic? sheet, dynamic? targetRange)
    {
        var snap = new CellGuideSnapshot();
        if (sheet == null || targetRange == null) return snap;

        try { snap.SheetName = Convert.ToString(sheet!.Name) ?? string.Empty; } catch { }

        dynamic? cell = null;
        try { cell = targetRange!.Cells[1, 1]; } catch { }
        if (cell == null) return snap;

        try { snap.SelectedCellCount = Convert.ToInt64(targetRange!.CountLarge); } catch { }
        try { snap.CellAddress = (Convert.ToString(cell.Address) ?? string.Empty).Replace("$", string.Empty); } catch { }

        ReadCellContent(cell, snap);

        dynamic? table = null;
        try { table = cell.ListObject; } catch { }
        if (table == null)
        {
            ReadExcelValidation(cell, snap);
            OutsideTableContextProvider[] providers;
            lock (_outsideTableLock) providers = _outsideTableProviders.Values.ToArray();
            foreach (var p in providers)
            {
                try
                {
                    var custom = p(sheet, cell, snap);
                    if (custom != null) return custom;
                }
                catch { }
            }
            snap.Zone = CellZone.OutsideTable;
            return snap;
        }

        ReadTableContext(sheet, cell, table, snap);
        return snap;
    }

    // =========================================================================
    // 2. CELL CONTENT
    // =========================================================================
    private static void ReadCellContent(dynamic cell, CellGuideSnapshot snap)
    {
        try
        {
            string text = Convert.ToString(cell.Text) ?? string.Empty;
            snap.CurrentValuePreview = Truncate(text.Trim(), MaxPreviewLength);
        }
        catch { }

        try { snap.HasExcelFormula = Convert.ToBoolean(cell.HasFormula); } catch { }
        if (snap.HasExcelFormula)
        {
            try { snap.FormulaHint = Truncate(Convert.ToString(cell.Formula) ?? string.Empty, 220); } catch { }
        }
    }

    // =========================================================================
    // 3. TABLE / ZONE / RULE CONTEXT
    // =========================================================================
    private static void ReadTableContext(dynamic sheet, dynamic cell, dynamic table, CellGuideSnapshot snap)
    {
        string tableName = string.Empty;
        try { tableName = Convert.ToString(table.Name) ?? string.Empty; } catch { }
        snap.TableName = tableName;

        try { snap.TableNature = TableRowManager.GetTableNatureByName(tableName); } catch { }
        try { snap.IsHistoryPreservingTable = StackedEntryGuard.IsStackedTable(tableName); } catch { }

        int row = 0, col = 0, headerRow = -1, totalRow = -1;
        try { row = Convert.ToInt32(cell.Row); } catch { }
        try { col = Convert.ToInt32(cell.Column); } catch { }
        try { headerRow = Convert.ToInt32(table.HeaderRowRange.Row); } catch { }
        try
        {
            if (Convert.ToBoolean(table.ShowTotals))
                totalRow = Convert.ToInt32(table.TotalsRowRange.Row);
        }
        catch { }

        snap.Zone = row == headerRow ? CellZone.Header
                  : row == totalRow ? CellZone.Total
                  : CellZone.Data;

        if (headerRow > 0 && col > 0)
        {
            try { snap.ColumnHeader = (Convert.ToString(sheet.Cells[headerRow, col].Value2) ?? string.Empty).Trim(); } catch { }
        }

        PropertyRuleDescriptor? rule = null;
        if (!string.IsNullOrWhiteSpace(tableName) && !string.IsNullOrWhiteSpace(snap.ColumnHeader))
        {
            try { rule = RuleRegistry.GetRule(tableName, snap.ColumnHeader!); } catch { }
        }

        if (rule != null) ApplyRule(rule, tableName, snap);
        if (rule != null && snap.Zone is CellZone.Header or CellZone.Data)
        {
            try { ReadProvenance(sheet, cell, table, tableName, rule, snap); } catch { }
        }
        if (snap.Zone == CellZone.Data && !string.IsNullOrWhiteSpace(tableName))
        {
            try { ReadSourceTab(sheet, cell, table, tableName, snap); } catch { }
        }

        if (snap.Zone == CellZone.Data)
        {
            if (!snap.HasDropdown && !snap.IsLocked)
            {
                try { snap.HasDropdown = DropDownCommands.IsDropdownCell(cell); } catch { }
            }
            ReadExcelValidation(cell, snap);

            RowWorkflowGuideProvider? provider;
            lock (_workflowGuideLock) _workflowGuides.TryGetValue(tableName, out provider);
            if (provider != null)
            {
                try
                {
                    var guide = provider(sheet, cell, table, snap);
                    if (guide.HasValue)
                    {
                        snap.WorkflowGuidanceTitle = guide.Value.Title;
                        snap.WorkflowGuidanceBody = guide.Value.Body;
                    }
                }
                catch { }
            }
        }
    }

    private static void ApplyRule(PropertyRuleDescriptor rule, string tableName, CellGuideSnapshot snap)
    {
        snap.HasRule = true;
        snap.IsRequired = rule.IsRequired;
        snap.IsWarningOnly = rule.IsWarningOnly;
        snap.IsStrictlyCalculated = rule.IsStrictlyCalculated;
        snap.IsReadOnly = rule.IsReadOnly;
        snap.HasDropdown = rule.HasDropdown;
        snap.IsMultiSelect = rule.IsMultiSelect;

        if (rule.DefaultRule != null && rule.DefaultRule.Kind != DefaultKind.None)
        {
            snap.HasDefaultValue = true;
            snap.DefaultKind = rule.DefaultRule.Kind;
            snap.DefaultLiteral = rule.DefaultRule.LiteralValue;
        }

        snap.SyncTargets = rule.SyncRules
            .Select(s => s.TargetHeader)
            .Where(h => !string.IsNullOrWhiteSpace(h))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        try { snap.SyncedFromSources = RuleRegistry.GetSyncSourcesForColumn(tableName, rule.HeaderName); } catch { }
        try { snap.CalculatedFromSources = RuleRegistry.GetCalculationSources(tableName, rule.HeaderName); } catch { }
        try { snap.AffectedColumns = RuleRegistry.GetAffectedColumnsForInput(tableName, rule.HeaderName); } catch { }
        try
        {
            snap.RollupDescriptions = rule.RollupRules
                .Select(r => r.SourceProperties.Length > 0
                    ? $"{r.CollectionOrTable} ({string.Join(", ", r.SourceProperties)})"
                    : r.CollectionOrTable)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }
        catch { }

        snap.DateMustBeGreaterThanHeader = rule.DateMustBeGreaterThanHeader;
        snap.DateMustBeGreaterThanAllowEqual = rule.DateMustBeGreaterThanAllowEqual;

        snap.FormatKind = rule.EffectiveFormatKind;
        snap.ExcelNumberFormat = rule.ExcelNumberFormat;
        snap.IsDateColumn = rule.IsDateColumn;
        snap.IsNumericColumn = rule.IsNumericColumn;

        if (rule.HasCSharpFormula && rule.DisplayFormula != null)
            snap.FormulaHint = Truncate(rule.DisplayFormula, 220);
    }

    // =========================================================================
    // 3b. PROVENANCE (macro thread; strings localized here so the pane makes zero COM calls)
    // =========================================================================
    private static void ReadProvenance(dynamic sheet, dynamic cell, dynamic table, string tableName, PropertyRuleDescriptor rule, CellGuideSnapshot snap)
    {
        var o = rule.Origin;
        if (o.Kind == DataOriginKind.Unspecified) return;

        snap.StaticOriginKind = o.Kind.ToString();
        snap.ShowSourceFilesCard = !(o.Kind is DataOriginKind.Derived or DataOriginKind.SystemId);
        snap.AllowManualOverride = o.AllowManualOverride;
        var policy = RuleRegistry.GetTablePolicy(tableName);
        snap.RequiredFileHeader = o.SourceFileHeader ?? policy?.RequiredFileHeader;
        snap.SupportsAiOrFileInput = o.Kind == DataOriginKind.FromFile ||
            (policy != null && policy.FileRole == FileAttachmentRole.DataSource && !string.IsNullOrWhiteSpace(policy.RequiredFileHeader)
             && (o.Kind is DataOriginKind.Manual or DataOriginKind.Default)
             && !string.Equals(rule.HeaderName, "Review Status", StringComparison.OrdinalIgnoreCase));
        snap.FileExtractorName = o.Kind == DataOriginKind.FromFile ? o.Extractor : null;
        snap.ProvenanceRuleLine = BuildStaticRuleLine(rule, snap);
        if (snap.Zone != CellZone.Data)
        {
            AddStaticRuleTags(rule, snap);
            return;
        }

        var cr = ProvenanceHooks.TryResolveCell((object)sheet, (object)table, (object)cell);
        FieldProvenanceEntry? entry = null;
        RowProvenanceRecord? rowRec = null;
        if (cr != null)
        {
            if (ProvenanceTracker.TryGetRow(cr.TableName, cr.RowKey, out var rr))
            {
                rowRec = rr;
                rr.Fields.TryGetValue(cr.Header, out entry);
            }
        }

        bool hasValue = !string.IsNullOrWhiteSpace(snap.CurrentValuePreview);
        bool derived = o.Kind == DataOriginKind.Derived;

        if (!derived && cr != null && !string.IsNullOrWhiteSpace(cr.RowKey) &&
            !cr.RowKey.StartsWith(ProvenanceTracker.NewKeyPrefix, StringComparison.Ordinal))
        {
            try
            {
                snap.HistoryEntries = LoadHistoryCached(cr.TableKey, cr.RowKey)
                    .Where(h => string.Equals(h.FieldKey, cr.Header, StringComparison.OrdinalIgnoreCase))
                    .Take(8).ToList();
            }
            catch (Exception ex) { AppLogger.Warn($"[CellGuide] Change history load failed for {cr.TableKey}|{cr.RowKey}: {ex.Message}"); }
        }

        // One 1xN row-slice read serves live upstream inputs and the legacy row-level "Source" fallback.
        string[]? headers = null;
        object?[]? values = null;
        if (derived || (entry == null && hasValue)) ReadRowSlice(sheet, table, cell, out headers, out values);

        if (derived)
        {
            var parts = new List<string>();
            var upstream = snap.CalculatedFromSources.Count > 0 ? snap.CalculatedFromSources : snap.SyncedFromSources;
            if (headers != null && values != null)
            {
                foreach (var h in upstream)
                {
                    int i = RuleEvaluator.FindColumnByHeader(headers, h);
                    if (i >= 1 && i < values.Length)
                        parts.Add($"{h} = {Truncate(values[i]?.ToString()?.Trim() ?? "—", 40)}");
                }
            }
            bool derivedLookup = o.Detail.StartsWith("Looked up", StringComparison.OrdinalIgnoreCase);
            snap.ProvenanceTags.Add(new ProvenanceTag(
                Loc.Tip(derivedLookup ? "guide.prov.tag.lookup" : "guide.prov.tag.calculated"), ProvenanceTagTone.Derived, snap.ProvenanceRuleLine));
            if (headers != null && values != null)
            {
                foreach (var h in upstream.Take(4))
                {
                    int i = RuleEvaluator.FindColumnByHeader(headers, h);
                    if (i >= 1 && i < values.Length)
                        snap.ProvenanceTags.Add(new ProvenanceTag($"{h} = {Truncate(values[i]?.ToString()?.Trim() ?? "—", 24)}"));
                }
                if (upstream.Count > 4)
                    snap.ProvenanceTags.Add(new ProvenanceTag($"+{upstream.Count - 4} more", ProvenanceTagTone.Neutral, string.Join(", ", upstream.Skip(4))));
            }
            if (!string.IsNullOrWhiteSpace(rule.DisplayFormula))
                snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.formula", Truncate(rule.DisplayFormula!, 48)), ProvenanceTagTone.Neutral, rule.DisplayFormula));
            else if (snap.RollupDescriptions.Count > 0)
                snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.rollup", string.Join(", ", snap.RollupDescriptions))));

            var lines = new List<string>();
            if (parts.Count > 0) lines.Add(Loc.Tip("guide.prov.derived.inputs", string.Join(", ", parts)));
            if (!string.IsNullOrWhiteSpace(rule.DisplayFormula)) lines.Add(Loc.Tip("guide.prov.derived.formula", Truncate(rule.DisplayFormula!, 300)));
            else if (snap.RollupDescriptions.Count > 0) lines.Add(Loc.Tip("guide.prov.derived.rollup", string.Join(", ", snap.RollupDescriptions)));
            if (lines.Count > 0) snap.ProvenanceDetail = string.Join("\n", lines);
        }
        else if (entry != null)
        {
            snap.ProvenanceHeadline = BuildLiveHeadline(entry);
            AddLiveEntryTags(entry, snap);
            snap.LiveOriginKind = entry.Origin;
            if (!string.IsNullOrWhiteSpace(rowRec?.RowSource)) snap.LiveRowSource = rowRec!.RowSource;
        }
        else if (hasValue && o.Kind is DataOriginKind.Manual or DataOriginKind.Default or DataOriginKind.FromFile or DataOriginKind.ExternalSystem)
        {
            string? rowSource = null;
            if (headers != null && values != null)
            {
                int si = RuleEvaluator.FindColumnByHeader(headers, "Source");
                if (si >= 1 && si < values.Length) rowSource = values[si]?.ToString()?.Trim();
            }
            if (string.IsNullOrWhiteSpace(rowSource)) rowSource = rowRec?.RowSource;
            if (string.IsNullOrWhiteSpace(rowSource)
                && headers != null && values != null
                && string.Equals(tableName, "StaffSalaryTable", StringComparison.OrdinalIgnoreCase))
            {
                int ri = RuleEvaluator.FindColumnByHeader(headers, "Remarks");
                if (ri >= 1 && ri < values.Length) rowSource = values[ri]?.ToString()?.Trim();
            }
            if (!string.IsNullOrWhiteSpace(rowSource)) snap.LiveRowSource = rowSource;
            snap.ProvenanceHeadline = !string.IsNullOrWhiteSpace(rowSource)
                ? Loc.Tip("guide.prov.legacy.rowSource", rowSource!)
                : Loc.Tip("guide.prov.legacy.manual");
            snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.preTracking"), ProvenanceTagTone.Neutral, snap.ProvenanceHeadline));
            if (!string.IsNullOrWhiteSpace(rowSource))
                snap.ProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.source", rowSource!)));
        }

        if (derived || entry == null) AddStaticRuleTags(rule, snap);

        try
        {
            if (!derived && ProvenanceApprovalStyler.RequiresRowApproval(tableName) && (entry != null || rowRec != null))
            {
                string? approvalLine = null;
                if (!string.IsNullOrWhiteSpace(rowRec?.ApprovedBy))
                    approvalLine = Loc.Tip("guide.prov.approved", rowRec!.ApprovedBy!, FormatWhen(rowRec.ApprovedAt));
                else if (!string.IsNullOrWhiteSpace(entry?.ApprovedBy))
                    approvalLine = Loc.Tip("guide.prov.approved", entry!.ApprovedBy!, FormatWhen(entry.ApprovedAt));
                else if (entry?.Origin == FieldProvenanceEntry.Default)
                    approvalLine = Loc.Tip("guide.prov.unconfirmedDefault");
                else if (entry?.Origin == FieldProvenanceEntry.File)
                    approvalLine = Loc.Tip("guide.prov.pendingApproval");
                else if (entry?.Origin == FieldProvenanceEntry.Manual)
                {
                    if (headers == null || values == null) ReadRowSlice(sheet, table, cell, out headers, out values);
                    bool hasFile = headers == null || values == null || ProvenanceApprovalStyler.RowHasFile(tableName, headers, values);
                    approvalLine = Loc.Tip(hasFile ? "guide.prov.pendingApproval" : "guide.prov.draftNoFile");
                }
                if (approvalLine != null)
                    AddApprovalTags(snap, rowRec, entry, approvalLine);
                if (approvalLine != null)
                    snap.ProvenanceDetail = string.IsNullOrWhiteSpace(snap.ProvenanceDetail) ? approvalLine : snap.ProvenanceDetail + "\n" + approvalLine;
            }
        }
        catch { }

        if (rowRec != null)
        {
            var rl = new List<string>();
            if (!string.IsNullOrWhiteSpace(rowRec.CreatedAt) || !string.IsNullOrWhiteSpace(rowRec.CreatedBy))
            {
                string cby = rowRec.CreatedBy ?? Loc.Tip("guide.prov.unknownUser");
                rl.Add(Loc.Tip("guide.prov.row.created", cby, FormatWhen(rowRec.CreatedAt)));
                snap.RowProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.rowCreated", FormatWhen(rowRec.CreatedAt), cby)));
            }
            if (!string.IsNullOrWhiteSpace(rowRec.UpdatedAt) && rowRec.UpdatedAt != rowRec.CreatedAt)
            {
                string uby = rowRec.UpdatedBy ?? Loc.Tip("guide.prov.unknownUser");
                rl.Add(Loc.Tip("guide.prov.row.updated", uby, FormatWhen(rowRec.UpdatedAt)));
                snap.RowProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.rowUpdated", FormatWhen(rowRec.UpdatedAt), uby)));
            }
            if (!string.IsNullOrWhiteSpace(rowRec.RowSource))
            {
                rl.Add(Loc.Tip("guide.prov.row.source", rowRec.RowSource!));
                snap.RowProvenanceTags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.source", rowRec.RowSource!)));
            }
            if (rl.Count > 0) snap.RowProvenanceLine = string.Join("  •  ", rl);
        }
    }

    private static readonly TimeSpan HistoryCacheTtl = TimeSpan.FromSeconds(5);
    private static string? _historyCacheKey;
    private static DateTime _historyCacheAt = DateTime.MinValue;
    private static List<ProvenanceHistoryEntry> _historyCache = new();

    /// <summary>5s per-row cache so moving across cells of one row issues a single history query.</summary>
    private static List<ProvenanceHistoryEntry> LoadHistoryCached(string tableKey, string rowKey)
    {
        if (SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.IsDisabled) return new();
        string key = $"{tableKey}|{rowKey}";
        if (_historyCacheKey == key && DateTime.UtcNow - _historyCacheAt < HistoryCacheTtl) return _historyCache;
        var list = ProvenanceRepository.LoadHistory(tableKey, rowKey, fieldKey: null, limit: 30);
        _historyCacheKey = key;
        _historyCacheAt = DateTime.UtcNow;
        _historyCache = list;
        return list;
    }

    private static readonly string[] SourceFileHeaders = { "Source", "Claim Files", "Photo / Proof", "Files", "Source File", "Receipt", "Attachment" };

    /// <summary>Populates the Source tab (jump targets, linked/original file, approval state). Macro thread only.</summary>
    private static void ReadSourceTab(dynamic sheet, dynamic cell, dynamic table, string tableName, CellGuideSnapshot snap)
    {
        var cr = ProvenanceHooks.TryResolveCell((object)sheet, (object)table, (object)cell);
        FieldProvenanceEntry? entry = null;
        RowProvenanceRecord? rowRec = null;
        if (cr != null && ProvenanceTracker.TryGetRow(cr.TableName, cr.RowKey, out var rr))
        {
            rowRec = rr;
            rr.Fields.TryGetValue(cr.Header, out entry);
        }

        string[]? headers; object?[]? values;
        ReadRowSlice(sheet, table, cell, out headers, out values);

        // Data source jumps
        foreach (var h in snap.CalculatedFromSources.Concat(snap.SyncedFromSources).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            string? preview = null;
            if (headers != null && values != null)
            {
                int i = RuleEvaluator.FindColumnByHeader(headers, h);
                if (i >= 1 && i < values.Length) preview = Truncate(values[i]?.ToString()?.Trim() ?? "—", 40);
            }
            snap.SourceJumps.Add(new SourceJumpItem(h, preview, snap.SheetName, tableName, h));
        }
        foreach (var d in snap.RollupDescriptions)
            snap.SourceJumps.Add(new SourceJumpItem(d, null, null, null, null));

        // Row file slot
        if (headers != null && values != null)
        {
            var candidates = new List<string>();
            if (!string.IsNullOrWhiteSpace(snap.RequiredFileHeader)) candidates.Add(snap.RequiredFileHeader!);
            candidates.AddRange(SourceFileHeaders);
            foreach (var fh in candidates)
            {
                int i = RuleEvaluator.FindColumnByHeader(headers, fh);
                if (i >= 1 && i < values.Length)
                {
                    snap.RowFileSlotHeader = headers[i];
                    snap.RowFileSlotText = values[i]?.ToString()?.Trim();
                    break;
                }
            }
        }

        if (entry != null && (entry.FileId.HasValue || !string.IsNullOrWhiteSpace(entry.FileName)))
            snap.LinkedFile = new SourceFileItem(entry.FileName ?? $"File #{entry.FileId}", entry.FileId, null, false, null);
        else if (ProvenanceApprovalStyler.IsFileAttachedText(snap.RowFileSlotText))
            snap.LinkedFile = new SourceFileItem(snap.RowFileSlotText!, null, null, false, null);

        if (entry != null && entry.Origin == FieldProvenanceEntry.Manual && !string.IsNullOrWhiteSpace(entry.Previous))
        {
            string summary = entry.Previous!;
            var extra = new List<string>();
            if (!string.IsNullOrWhiteSpace(entry.By)) extra.Add(entry.By!);
            if (!string.IsNullOrWhiteSpace(entry.At)) extra.Add(FormatWhen(entry.At));
            if (!string.IsNullOrWhiteSpace(entry.Via)) extra.Add(entry.Via!);
            snap.EditedFromSummary = extra.Count > 0 ? $"{summary} ({string.Join(" • ", extra)})" : summary;
            if (summary.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
            {
                string prevName = summary.Substring(5).Trim();
                if (prevName.Length > 0)
                    snap.OriginalSourceFile = new SourceFileItem(prevName, entry.PreviousFileId, null, true, "Original file before manual edit");
            }
        }

        // Approval
        try { snap.SupportsRowApproval = ProvenanceApprovalStyler.RequiresRowApproval(tableName); } catch { }
        snap.RowHasRequiredFile = headers == null || values == null || ProvenanceApprovalStyler.RowHasFile(tableName, headers, values);
        bool sheetApproved = false;
        string? sheetApprovedBy = null;
        if (headers != null && values != null)
        {
            string? CellText(string header, out bool found)
            {
                int ci = RuleEvaluator.FindColumnByHeader(headers, header);
                found = ci >= 1 && ci < values.Length;
                return found ? values[ci]?.ToString()?.Trim() : null;
            }
            string? rs = CellText("Review Status", out bool hasReview);
            if (hasReview)
                sheetApproved = string.Equals(rs, "Approved", StringComparison.OrdinalIgnoreCase);
            else
            {
                string? ia = CellText("Is Approved", out bool hasIa);
                if (!hasIa) ia = CellText("Approved", out hasIa);
                if (hasIa && ia != null)
                    sheetApproved = ia.Equals("true", StringComparison.OrdinalIgnoreCase) || ia.Equals("yes", StringComparison.OrdinalIgnoreCase)
                        || ia == "1" || ia.Equals("approved", StringComparison.OrdinalIgnoreCase);
            }
            string? ab = CellText("Approved By", out _);
            if (!string.IsNullOrWhiteSpace(ab)) sheetApprovedBy = ab;
        }
        bool provApproved = !string.IsNullOrWhiteSpace(rowRec?.ApprovedBy) || !string.IsNullOrWhiteSpace(entry?.ApprovedBy);
        snap.IsRowApproved = sheetApproved || provApproved;
        snap.RowApprovedBy = !string.IsNullOrWhiteSpace(rowRec?.ApprovedBy) ? rowRec!.ApprovedBy
            : !string.IsNullOrWhiteSpace(entry?.ApprovedBy) ? entry!.ApprovedBy : sheetApprovedBy;
        snap.RowApprovedAt = !string.IsNullOrWhiteSpace(rowRec?.ApprovedBy) ? rowRec!.ApprovedAt : entry?.ApprovedAt;
        if (string.IsNullOrWhiteSpace(snap.RowApprovedAt)) snap.RowApprovedAt = null;
        else
        {
            string when = FormatWhen(snap.RowApprovedAt);
            snap.RowApprovedAt = when == "?" ? null : when;
        }
        if ((entry != null && (entry.FileId.HasValue || !string.IsNullOrWhiteSpace(entry.FileName))) || snap.OriginalSourceFile != null)
            snap.ShowSourceFilesCard = true;
        bool readOnly = false;
        try { readOnly = SKSB_App.Core.Integration.Auth.AuthContext.IsCurrentWorkbookReadOnly; } catch { }
        snap.CanApproveRow = snap.SupportsRowApproval && !readOnly && (snap.IsRowApproved || snap.RowHasRequiredFile);
        if (snap.SupportsRowApproval && !snap.RowHasRequiredFile && !snap.IsRowApproved)
            snap.RowProvenanceTags.Add(new ProvenanceTag(Loc.T("guide.prov.tag.noSource"), ProvenanceTagTone.Pending, Loc.T("guide.source.draftNoFile")));
        if (snap.SupportsRowApproval && headers != null && values != null && !string.IsNullOrWhiteSpace(snap.ColumnHeader))
        {
            try
            {
                var (colorState, reasonKey) = ProvenanceApprovalStyler.DescribeCellColor(tableName, null, headers, values,
                    snap.ColumnHeader!, null, rowRec, entry);
                if (colorState != CellTextColorState.None && !string.IsNullOrEmpty(reasonKey))
                {
                    snap.CellTextColorState = colorState.ToString();
                    snap.CellTextColorReason = Loc.T(reasonKey);
                }
            }
            catch { }
        }
        snap.RowKeyForApproval = cr?.RowKey;
        // FileTree.FindEntityNode matches: numeric FileId, folder LinkedEntityId, folder name prefix. Prefer FileId, then PK value, then RowKey.
        string? entityId = snap.LinkedFile?.FileId is long lfid ? lfid.ToString() : null;
        if (string.IsNullOrWhiteSpace(entityId) && headers != null && values != null)
        {
            try
            {
                string? pk = RuleRegistry.GetTablePolicy(tableName)?.PrimaryKeyHeader;
                if (!string.IsNullOrWhiteSpace(pk))
                {
                    int pi = RuleEvaluator.FindColumnByHeader(headers, pk!);
                    if (pi >= 1 && pi < values.Length) entityId = values[pi]?.ToString()?.Trim();
                }
            }
            catch { }
        }
        if (string.IsNullOrWhiteSpace(entityId)) entityId = cr?.RowKey;
        snap.EntityIdForFileTree = string.IsNullOrWhiteSpace(entityId) ? null : entityId!.Trim();
        snap.TableNameForApproval = tableName;
        snap.SheetNameForApproval = snap.SheetName;
        try { snap.RowIndexInTable = Convert.ToInt32(cell.Row) - Convert.ToInt32(table.DataBodyRange.Row) + 1; } catch { }

        SourceTabProvider? provider;
        lock (_sourceTabLock) _sourceTabProviders.TryGetValue(tableName, out provider);
        if (provider != null)
        {
            try { provider(sheet, cell, table, snap); }
            catch (Exception ex) { AppLogger.Warn($"[CellGuide] Source tab provider for '{tableName}' failed: {ex.Message}"); }
        }
    }

    private static void AddStaticRuleTags(PropertyRuleDescriptor rule, CellGuideSnapshot snap)
    {
        var o = rule.Origin;
        string? tip = snap.ProvenanceRuleLine;
        bool lookup = o.Detail.StartsWith("Looked up", StringComparison.OrdinalIgnoreCase);
        string sources = string.Join(", ", snap.SyncedFromSources);
        if (string.IsNullOrWhiteSpace(sources) && lookup) sources = ExtractLookupSources(o.Detail);

        void Add(string key, ProvenanceTagTone tone, params object[] args)
        {
            string text = Loc.Tip(key, args);
            if (snap.ProvenanceTags.Any(t => t.Text == text)) return;
            snap.ProvenanceTags.Add(new ProvenanceTag(text, tone, tip));
        }

        if (o.IsSyncLookupPartner && o.SyncPartnerHeaders.Length > 0)
            Add("guide.prov.tag.rule.partner", ProvenanceTagTone.Auto, string.Join(", ", o.SyncPartnerHeaders));
        else
        {
            switch (o.Kind)
            {
                case DataOriginKind.Manual: Add("guide.prov.tag.rule.manual", ProvenanceTagTone.Manual); break;
                case DataOriginKind.Derived when lookup: Add("guide.prov.tag.rule.lookup", ProvenanceTagTone.Derived, sources); break;
                case DataOriginKind.Derived: Add("guide.prov.tag.rule.calculated", ProvenanceTagTone.Derived); break;
                case DataOriginKind.Default when lookup: Add("guide.prov.tag.rule.lookup", ProvenanceTagTone.Default, sources); break;
                case DataOriginKind.Default:
                    Add("guide.prov.tag.rule.default", ProvenanceTagTone.Default, string.IsNullOrWhiteSpace(o.DefaultRuleSummary) ? "—" : o.DefaultRuleSummary!);
                    break;
                case DataOriginKind.FromFile: Add("guide.prov.tag.rule.fromFile", ProvenanceTagTone.File, o.SourceFileHeader ?? "—"); break;
                case DataOriginKind.FileSlot: Add("guide.prov.tag.rule.fileSlot", ProvenanceTagTone.File); break;
                case DataOriginKind.ExternalSystem: Add("guide.prov.tag.rule.external", ProvenanceTagTone.External, o.ExternalSystem ?? "—"); break;
                case DataOriginKind.SystemId: Add("guide.prov.tag.rule.systemId", ProvenanceTagTone.Auto); break;
            }
        }

        bool editabilityApplies = o.Kind is DataOriginKind.Derived or DataOriginKind.FromFile or DataOriginKind.ExternalSystem
            || (o.Kind == DataOriginKind.Default && lookup);
        if (editabilityApplies)
        {
            if (o.AllowManualOverride) Add("guide.prov.tag.overridable", ProvenanceTagTone.Overridable);
            else Add("guide.prov.tag.locked", ProvenanceTagTone.Locked);
        }
    }

    private static void AddLiveEntryTags(FieldProvenanceEntry e, CellGuideSnapshot snap)
    {
        var tags = snap.ProvenanceTags;
        string by = string.IsNullOrWhiteSpace(e.By) ? Loc.Tip("guide.prov.unknownUser") : e.By!;
        string at = FormatWhen(e.At);
        string? tip = snap.ProvenanceHeadline;
        switch (e.Origin)
        {
            case FieldProvenanceEntry.Default:
                tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.default"), ProvenanceTagTone.Default, tip));
                if (!string.IsNullOrWhiteSpace(e.DefaultText)) tags.Add(new ProvenanceTag(e.DefaultText!));
                tags.Add(new ProvenanceTag(at));
                break;
            case FieldProvenanceEntry.File:
                string fn = string.IsNullOrWhiteSpace(e.FileName) ? "—" : e.FileName!;
                tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.file"), ProvenanceTagTone.File, tip));
                tags.Add(new ProvenanceTag(Truncate(fn, 28), ProvenanceTagTone.Neutral, fn));
                tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.by", by)));
                tags.Add(new ProvenanceTag(at));
                break;
            case FieldProvenanceEntry.External:
                tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.external"), ProvenanceTagTone.External, tip));
                tags.Add(new ProvenanceTag(string.IsNullOrWhiteSpace(e.ExternalSystem) ? "—" : e.ExternalSystem!));
                tags.Add(new ProvenanceTag(at));
                break;
            default:
                tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.manual"), ProvenanceTagTone.Manual, tip));
                tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.by", by)));
                tags.Add(new ProvenanceTag(at));
                string? prev = e.Previous;
                if (!string.IsNullOrWhiteSpace(prev))
                {
                    int i = prev!.IndexOf(':');
                    string kind = i > 0 ? prev.Substring(0, i) : prev;
                    string detail = i > 0 ? prev.Substring(i + 1) : string.Empty;
                    if (detail.Length > 0 && kind is FieldProvenanceEntry.Default or FieldProvenanceEntry.File or FieldProvenanceEntry.External)
                        tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.replaced", Truncate(detail, 24)), ProvenanceTagTone.Pending, detail));
                }
                break;
        }
        if (!string.IsNullOrWhiteSpace(e.Via))
        {
            string via = e.Via!.Trim();
            tags.Add(new ProvenanceTag(Truncate(via, 32), ProvenanceTagTone.Neutral, via));
        }
    }

    private static string ExtractLookupSources(string detail)
    {
        string s = detail.Trim();
        if (s.StartsWith("Looked up from", StringComparison.OrdinalIgnoreCase)) s = s.Substring("Looked up from".Length);
        else if (s.StartsWith("Looked up", StringComparison.OrdinalIgnoreCase)) s = s.Substring("Looked up".Length);
        return s.TrimStart(':', '-', ' ', '\t').Trim();
    }

    private static void AddApprovalTags(CellGuideSnapshot snap, RowProvenanceRecord? rowRec, FieldProvenanceEntry? entry, string approvalLine)
    {
        var tags = snap.ProvenanceTags;
        string? approvedBy = !string.IsNullOrWhiteSpace(rowRec?.ApprovedBy) ? rowRec!.ApprovedBy
            : !string.IsNullOrWhiteSpace(entry?.ApprovedBy) ? entry!.ApprovedBy : null;
        if (approvedBy != null)
        {
            string? when = !string.IsNullOrWhiteSpace(rowRec?.ApprovedBy) ? rowRec!.ApprovedAt : entry?.ApprovedAt;
            tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.approved"), ProvenanceTagTone.Approved, approvalLine));
            tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.by", approvedBy)));
            tags.Add(new ProvenanceTag(FormatWhen(when)));
        }
        else if (entry?.Origin == FieldProvenanceEntry.Default)
            tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.unconfirmedDefault"), ProvenanceTagTone.Default, approvalLine));
        else if (approvalLine == Loc.Tip("guide.prov.draftNoFile"))
            tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.draftNoFile"), ProvenanceTagTone.Draft, approvalLine));
        else
            tags.Add(new ProvenanceTag(Loc.Tip("guide.prov.tag.pendingApproval"), ProvenanceTagTone.Pending, approvalLine));
    }

    private static void ReadRowSlice(dynamic sheet, dynamic table, dynamic cell, out string[]? headers, out object?[]? values)
    {
        headers = null; values = null;
        try
        {
            dynamic hdr = table.HeaderRowRange;
            int startCol = Convert.ToInt32(hdr.Column);
            int n = Convert.ToInt32(hdr.Columns.Count);
            int row = Convert.ToInt32(cell.Row);
            object? hraw = hdr.Value2;
            object? vraw = sheet.Range[sheet.Cells[row, startCol], sheet.Cells[row, startCol + n - 1]].Value2;

            var h = new string[n + 1];
            var v = new object?[n + 1];
            for (int i = 1; i <= n; i++)
            {
                h[i] = (hraw is object[,] hm ? hm[hm.GetLowerBound(0), hm.GetLowerBound(1) + i - 1] : hraw)?.ToString()?.Trim() ?? string.Empty;
                v[i] = vraw is object[,] vm ? vm[vm.GetLowerBound(0), vm.GetLowerBound(1) + i - 1] : vraw;
            }
            headers = h; values = v;
        }
        catch { }
    }

    private static string FormatWhen(string? iso)
    {
        if (!string.IsNullOrWhiteSpace(iso) &&
            DateTimeOffset.TryParse(iso, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.RoundtripKind, out var dto))
            return dto.ToLocalTime().ToString("dd MMM yyyy HH:mm", System.Globalization.CultureInfo.InvariantCulture);
        return "?";
    }

    private static string BuildLiveHeadline(FieldProvenanceEntry e)
    {
        string headline = BuildLiveHeadlineCore(e);
        return string.IsNullOrWhiteSpace(e.Via) ? headline : $"{headline} ({e.Via!.Trim()})";
    }

    private static string BuildLiveHeadlineCore(FieldProvenanceEntry e)
    {
        string by = string.IsNullOrWhiteSpace(e.By) ? Loc.Tip("guide.prov.unknownUser") : e.By!;
        string at = FormatWhen(e.At);
        switch (e.Origin)
        {
            case FieldProvenanceEntry.Manual:
                string? prev = e.Previous;
                if (!string.IsNullOrWhiteSpace(prev))
                {
                    int i = prev!.IndexOf(':');
                    string kind = i > 0 ? prev.Substring(0, i) : prev;
                    string detail = i > 0 ? prev.Substring(i + 1) : string.Empty;
                    if (detail.Length > 0)
                    {
                        string key = kind switch
                        {
                            FieldProvenanceEntry.Default => "guide.prov.manual.replacingDefault",
                            FieldProvenanceEntry.File => "guide.prov.manual.replacingFile",
                            FieldProvenanceEntry.External => "guide.prov.manual.replacingExternal",
                            _ => string.Empty
                        };
                        if (key.Length > 0) return Loc.Tip(key, by, at, detail);
                    }
                }
                return Loc.Tip("guide.prov.manual", by, at);
            case FieldProvenanceEntry.Default:
                return Loc.Tip("guide.prov.default", string.IsNullOrWhiteSpace(e.DefaultText) ? "—" : e.DefaultText!, at);
            case FieldProvenanceEntry.File:
                return Loc.Tip("guide.prov.file", string.IsNullOrWhiteSpace(e.FileName) ? "—" : e.FileName!, by, at);
            case FieldProvenanceEntry.External:
                return Loc.Tip("guide.prov.external", string.IsNullOrWhiteSpace(e.ExternalSystem) ? "—" : e.ExternalSystem!, at);
            default:
                return Loc.Tip("guide.prov.manual", by, at);
        }
    }

    private static string? BuildStaticRuleLine(PropertyRuleDescriptor rule, CellGuideSnapshot snap)
    {
        var o = rule.Origin;
        bool lookup = o.Detail.StartsWith("Looked up", StringComparison.OrdinalIgnoreCase);
        string sources = string.Join(", ", snap.SyncedFromSources);
        if (string.IsNullOrWhiteSpace(sources) && lookup) sources = ExtractLookupSources(o.Detail);

        if (o.IsSyncLookupPartner && o.SyncPartnerHeaders.Length > 0)
            return Loc.Tip("guide.prov.static.partner", string.Join(", ", o.SyncPartnerHeaders));
        return o.Kind switch
        {
            DataOriginKind.Manual => Loc.Tip("guide.prov.static.manual"),
            DataOriginKind.Derived when lookup => Loc.Tip("guide.prov.static.lookup", sources),
            DataOriginKind.Derived => Loc.Tip("guide.prov.static.derived"),
            DataOriginKind.Default when lookup => Loc.Tip("guide.prov.static.lookupOverridable", sources),
            DataOriginKind.Default => Loc.Tip("guide.prov.static.default",
                string.IsNullOrWhiteSpace(o.DefaultRuleSummary) ? "—" : o.DefaultRuleSummary!),
            DataOriginKind.FromFile when o.AllowManualOverride => Loc.Tip("guide.prov.static.fromFile", o.SourceFileHeader ?? "—"),
            DataOriginKind.FromFile => Loc.Tip("guide.prov.static.fromFileLocked", o.SourceFileHeader ?? "—"),
            DataOriginKind.FileSlot => Loc.Tip("guide.prov.static.fileSlot"),
            DataOriginKind.ExternalSystem when o.AllowManualOverride => Loc.Tip("guide.prov.static.external", o.ExternalSystem ?? "—"),
            DataOriginKind.ExternalSystem => Loc.Tip("guide.prov.static.externalLocked", o.ExternalSystem ?? "—"),
            DataOriginKind.SystemId => Loc.Tip("guide.prov.static.systemId"),
            _ => null
        };
    }

    private static void ReadExcelValidation(dynamic cell, CellGuideSnapshot snap)
    {
        // Throws when the cell carries no Data Validation: that is the normal case.
        try
        {
            dynamic validation = cell.Validation;
            string title = Convert.ToString(validation.InputTitle) ?? string.Empty;
            string message = Convert.ToString(validation.InputMessage) ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(title)) snap.ExcelValidationTitle = title.Trim();
            if (!string.IsNullOrWhiteSpace(message)) snap.ExcelValidationMessage = message.Trim();
        }
        catch { }
    }

    private static string Truncate(string value, int max)
        => value.Length <= max ? value : value.Substring(0, max - 1) + "…";
}
