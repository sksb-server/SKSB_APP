namespace SKSB_App.Core.RuntimeUI.Guide;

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
        snap.AllowManualOverride = o.AllowManualOverride;
        var policy = RuleRegistry.GetTablePolicy(tableName);
        snap.RequiredFileHeader = o.SourceFileHeader ?? policy?.RequiredFileHeader;
        snap.ProvenanceRuleLine = BuildStaticRuleLine(rule, snap);
        if (snap.Zone != CellZone.Data) return;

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
                foreach (var h in upstream.Take(4))
                {
                    int i = RuleEvaluator.FindColumnByHeader(headers, h);
                    if (i >= 1 && i < values.Length)
                        parts.Add($"{h} = {Truncate(values[i]?.ToString()?.Trim() ?? "—", 40)}");
                }
            }
            var lines = new List<string>();
            if (parts.Count > 0) lines.Add(Loc.Tip("guide.prov.derived.inputs", string.Join(", ", parts)));
            if (!string.IsNullOrWhiteSpace(rule.DisplayFormula)) lines.Add(Loc.Tip("guide.prov.derived.formula", Truncate(rule.DisplayFormula!, 160)));
            else if (snap.RollupDescriptions.Count > 0) lines.Add(Loc.Tip("guide.prov.derived.rollup", string.Join(", ", snap.RollupDescriptions)));
            if (lines.Count > 0) snap.ProvenanceDetail = string.Join("\n", lines);
        }
        else if (entry != null)
        {
            snap.ProvenanceHeadline = BuildLiveHeadline(entry);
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
            snap.ProvenanceHeadline = !string.IsNullOrWhiteSpace(rowSource)
                ? Loc.Tip("guide.prov.legacy.rowSource", rowSource!)
                : Loc.Tip("guide.prov.legacy.manual");
        }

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
            }
            if (!string.IsNullOrWhiteSpace(rowRec.UpdatedAt) && rowRec.UpdatedAt != rowRec.CreatedAt)
                rl.Add(Loc.Tip("guide.prov.row.updated", rowRec.UpdatedBy ?? Loc.Tip("guide.prov.unknownUser"), FormatWhen(rowRec.UpdatedAt)));
            if (!string.IsNullOrWhiteSpace(rowRec.RowSource))
                rl.Add(Loc.Tip("guide.prov.row.source", rowRec.RowSource!));
            if (rl.Count > 0) snap.RowProvenanceLine = string.Join("  •  ", rl);
        }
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
        if (string.IsNullOrWhiteSpace(sources) && lookup) sources = o.Detail.Substring("Looked up from".Length).Trim();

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
