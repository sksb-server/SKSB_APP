namespace SKSB_App.Core.WorkbookSave.Provenance;

using System.Globalization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.RuntimeUI.Undo;
using SKSB_App.Core.Types.Attributes;

/// <summary>Resolved identity of one data cell for provenance lookups.</summary>
public sealed record ProvenanceCellRef(
    string TableName,
    string TableKey,
    string RowKey,
    string Header,
    int ExcelRow,
    PropertyRuleDescriptor Rule,
    string[] Headers,
    int StartCol);

/// <summary>
/// Macro-thread bridges from sheet events / evaluator writes into <see cref="ProvenanceTracker"/>.
/// All methods swallow exceptions: provenance must never break editing.
/// </summary>
public static class ProvenanceHooks
{
    private const int MaxRangeCells = 500;

    private static string User => AuthContext.ResolvedUsername;

    // =========================================================================
    // TABLE / ROW RESOLUTION
    // =========================================================================

    private sealed class TableCtx
    {
        public string TableName = string.Empty;
        public string TableKey = string.Empty;
        public string PkHeader = string.Empty;
        public string[] Headers = Array.Empty<string>(); // 1-based
        public int StartCol;
        public int HeaderRow;
        public int PkAbsCol;
    }

    private static TableCtx? BuildCtx(dynamic table)
    {
        if (table == null) return null;
        string tableName = (string?)(table.Name?.ToString()) ?? string.Empty;
        var policy = RuleRegistry.GetTablePolicy(tableName);
        if (policy == null || !policy.IsPersisted || string.IsNullOrWhiteSpace(policy.PrimaryKeyHeader)) return null;

        dynamic hdr = table.HeaderRowRange;
        int startCol = (int)hdr.Column;
        int n = (int)hdr.Columns.Count;
        var headers = new string[n + 1];
        object? raw = hdr.Value2;
        if (raw is object[,] m)
        {
            int lb = m.GetLowerBound(1);
            for (int i = 1; i <= n; i++) headers[i] = m[1, lb + i - 1]?.ToString()?.Trim() ?? string.Empty;
        }
        else if (n >= 1) headers[1] = raw?.ToString()?.Trim() ?? string.Empty;

        int pkRel = RuleEvaluator.FindColumnByHeader(headers, policy.PrimaryKeyHeader!);
        return new TableCtx
        {
            TableName = tableName,
            TableKey = policy.CanonicalTableKey,
            PkHeader = policy.PrimaryKeyHeader!,
            Headers = headers,
            StartCol = startCol,
            HeaderRow = (int)hdr.Row,
            PkAbsCol = pkRel >= 1 ? startCol + pkRel - 1 : 0
        };
    }

    private static string ReadRowKey(dynamic sheet, TableCtx ctx, int excelRow)
    {
        string temp = ProvenanceTracker.NewKeyPrefix + excelRow.ToString(CultureInfo.InvariantCulture);
        if (ctx.PkAbsCol < 1) return temp;
        try { return ProvenanceTracker.NormalizeRowKey((object?)sheet.Cells[excelRow, ctx.PkAbsCol].Value2) ?? temp; }
        catch { return temp; }
    }

    private static bool Trackable(PropertyRuleDescriptor? rule) =>
        rule != null && !rule.IsLocked && rule.Origin.AllowManualOverride &&
        rule.Origin.Kind is not (DataOriginKind.Derived or DataOriginKind.SystemId or DataOriginKind.FileSlot or DataOriginKind.Unspecified);

    private static bool IsLookupTarget(PropertyRuleDescriptor rule) =>
        rule.DefaultRule == null && rule.CalculateRule == null && rule.RollupRules.Count == 0 &&
        (rule.Origin.IsSyncLookupPartner ||
         rule.Origin.Detail.StartsWith("Looked up", StringComparison.OrdinalIgnoreCase));

    private static string? FormatHistoryValue(object? val)
    {
        switch (val)
        {
            case null:
            case DBNull:
                return null;
            case string str when string.IsNullOrWhiteSpace(str):
                return null;
            case bool b:
                return b ? "true" : "false";
            case DateTime dt:
                return dt.TimeOfDay == TimeSpan.Zero
                    ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                    : dt.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture);
            case IFormattable f:
                return f.ToString(null, CultureInfo.InvariantCulture);
        }
        string? text = val.ToString()?.Trim();
        if (string.IsNullOrEmpty(text)) return null;
        return text.Length > 200 ? text[..200] : text;
    }

    private static string? SafeSheetName(dynamic sheet)
    {
        try { return (string?)(sheet.Name?.ToString()); } catch { return null; }
    }

    private static void ApplyEdit(string tableName, string rowKey, string header, object? value, object? oldValue = null, bool hasOldValue = false)
    {
        if (hasOldValue)
            ProvenanceTracker.RecordValueChange(tableName, rowKey, header, FormatHistoryValue(oldValue), FormatHistoryValue(value), User, AuthContext.GetAccessSignature());
        bool empty = value == null || (value is string s && string.IsNullOrWhiteSpace(s));
        if (empty) ProvenanceTracker.ClearField(tableName, rowKey, header);
        else ProvenanceTracker.RecordManual(tableName, rowKey, header, User, DateTimeOffset.UtcNow, AuthContext.GetAccessSignature());
    }

    /// <summary>Resolves (table, row key, header, rule) of a data cell; null for header/non-tracked tables.</summary>
    public static ProvenanceCellRef? TryResolveCell(dynamic sheet, dynamic table, dynamic cell)
    {
        try
        {
            var ctx = BuildCtx(table);
            if (ctx == null) return null;
            int row = (int)cell.Row;
            if (row <= ctx.HeaderRow) return null;
            int rel = (int)cell.Column - ctx.StartCol + 1;
            if (rel < 1 || rel >= ctx.Headers.Length) return null;
            string header = ctx.Headers[rel];
            var rule = RuleRegistry.GetRule(ctx.TableName, header);
            if (rule == null) return null;
            return new ProvenanceCellRef(ctx.TableName, ctx.TableKey, ReadRowKey(sheet, ctx, row), header, row, rule, ctx.Headers, ctx.StartCol);
        }
        catch { return null; }
    }

    // =========================================================================
    // USER EDITS
    // =========================================================================

    public static void OnUserEdit(dynamic sheet, dynamic table, dynamic cell)
    {
        try
        {
            if (ProvenanceTracker.IsDisabled) return;
            var ctx = BuildCtx(table);
            if (ctx == null) return;
            int row = (int)cell.Row;
            if (row <= ctx.HeaderRow) return;
            int rel = (int)cell.Column - ctx.StartCol + 1;
            if (rel < 1 || rel >= ctx.Headers.Length) return;

            string header = ctx.Headers[rel];

            // "Is Approved" / "Approved" toggled: file guard + ApproveRow/UnapproveRow + recolour (never a data edit).
            if ((string.Equals(header, "Is Approved", StringComparison.OrdinalIgnoreCase) || string.Equals(header, "Approved", StringComparison.OrdinalIgnoreCase)) &&
                ProvenanceApprovalStyler.RequiresRowApproval(ctx.TableName))
            {
                if (ProvenanceApprovalStyler.OnApprovalCellEdited(sheet, table, cell)) return;
            }

            string rowKey = ReadRowKey(sheet, ctx, row);

            // User typed the primary key itself: migrate anything captured under the temporary client key.
            if (string.Equals(header, ctx.PkHeader, StringComparison.OrdinalIgnoreCase) && !rowKey.StartsWith(ProvenanceTracker.NewKeyPrefix, StringComparison.Ordinal))
                ProvenanceTracker.RemapKey(ctx.TableKey, ProvenanceTracker.NewKeyPrefix + row.ToString(CultureInfo.InvariantCulture), rowKey);

            var rule = RuleRegistry.GetRule(ctx.TableName, header);
            if (!Trackable(rule)) return;
            bool hasOld = UndoManager.TryPeekBeforeValue(SafeSheetName(sheet), row, (int)cell.Column, out object? beforeVal);
            ApplyEdit(ctx.TableName, rowKey, header, (object?)cell.Value2, beforeVal, hasOld);
            if (ProvenanceApprovalStyler.RequiresRowApproval(ctx.TableName))
                ProvenanceApprovalStyler.OnDataEdited(sheet, table, row);
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceHooks] OnUserEdit: {ex.Message}"); }
    }

    public static void OnUserEditRange(dynamic sheet, dynamic table, dynamic range)
    {
        try
        {
            if (ProvenanceTracker.IsDisabled) return;
            if (Convert.ToInt64((object)range.CountLarge) > MaxRangeCells) return;
            var ctx = BuildCtx(table);
            if (ctx == null) return;

            string? sheetName = SafeSheetName(sheet);
            bool requiresApproval = ProvenanceApprovalStyler.RequiresRowApproval(ctx.TableName);
            var touched = new HashSet<int>();
            var dataTouched = new HashSet<int>();
            var approvalTouched = new HashSet<int>();

            foreach (dynamic area in range.Areas)
            {
                int r0 = (int)area.Row, c0 = (int)area.Column;
                int rows = (int)area.Rows.Count, cols = (int)area.Columns.Count;
                object? raw = area.Value2;
                var rowKeys = new Dictionary<int, string>();

                // Does this area include the PK column? If so, remap temp keys BEFORE any data column of the row is written.
                int pkRel = RuleEvaluator.FindColumnByHeader(ctx.Headers, ctx.PkHeader);
                int pkAbs = pkRel >= 1 ? ctx.StartCol + pkRel - 1 : -1;
                bool pkInArea = pkAbs >= c0 && pkAbs < c0 + cols;

                for (int r = 0; r < rows; r++)
                {
                    int excelRow = r0 + r;
                    if (excelRow <= ctx.HeaderRow) continue;

                    if (pkInArea && !rowKeys.ContainsKey(excelRow))
                    {
                        string pk = ReadRowKey(sheet, ctx, excelRow);
                        rowKeys[excelRow] = pk;
                        if (!pk.StartsWith(ProvenanceTracker.NewKeyPrefix, StringComparison.Ordinal))
                            ProvenanceTracker.RemapKey(ctx.TableKey, ProvenanceTracker.NewKeyPrefix + excelRow.ToString(CultureInfo.InvariantCulture), pk);
                    }

                    for (int c = 0; c < cols; c++)
                    {
                        int rel = c0 + c - ctx.StartCol + 1;
                        if (rel < 1 || rel >= ctx.Headers.Length) continue;
                        string header = ctx.Headers[rel];
                        touched.Add(excelRow);

                        if (requiresApproval &&
                            (string.Equals(header, "Is Approved", StringComparison.OrdinalIgnoreCase) || string.Equals(header, "Approved", StringComparison.OrdinalIgnoreCase)))
                        {
                            ProvenanceApprovalStyler.OnApprovalCellEdited(sheet, table, sheet.Cells[excelRow, c0 + c]);
                            approvalTouched.Add(excelRow);
                            continue;
                        }

                        var rule = RuleRegistry.GetRule(ctx.TableName, header);
                        if (!Trackable(rule)) continue;

                        if (!rowKeys.TryGetValue(excelRow, out string? rk))
                            rowKeys[excelRow] = rk = ReadRowKey(sheet, ctx, excelRow);

                        object? v = raw is object[,] m ? m[m.GetLowerBound(0) + r, m.GetLowerBound(1) + c] : raw;
                        bool hasOld = UndoManager.TryPeekBeforeValue(sheetName, excelRow, c0 + c, out object? beforeVal);
                        ApplyEdit(ctx.TableName, rk, header, v, beforeVal, hasOld);
                        dataTouched.Add(excelRow);
                    }
                }
            }

            if (requiresApproval)
            {
                foreach (int r in touched)
                {
                    // A row whose approval cell was also pasted must not have OnDataEdited flip its approval back to false.
                    if (dataTouched.Contains(r) && !approvalTouched.Contains(r)) ProvenanceApprovalStyler.OnDataEdited(sheet, table, r);
                    ProvenanceApprovalStyler.ApplyRowColors(sheet, table, r);
                }
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceHooks] OnUserEditRange: {ex.Message}"); }
    }

    /// <summary>
    /// After <see cref="RuleEvaluator.EvaluateAndHealRow"/>: [ColumnSync] partners auto-filled from the edited column
    /// are no longer "typed by user", so drop any stale manual entry (Cell Guide then shows "Looked up from ...").
    /// </summary>
    public static void AfterRowEvaluated(dynamic sheet, dynamic table, int excelRow, int editedAbsoluteCol)
    {
        try
        {
            if (ProvenanceTracker.IsDisabled) return;
            var ctx = BuildCtx(table);
            if (ctx == null) return;
            if (ProvenanceApprovalStyler.RequiresRowApproval(ctx.TableName))
                ProvenanceApprovalStyler.ApplyRowColors(sheet, table, excelRow);
            int rel = editedAbsoluteCol - ctx.StartCol + 1;
            if (rel < 1 || rel >= ctx.Headers.Length) return;
            var rule = RuleRegistry.GetRule(ctx.TableName, ctx.Headers[rel]);
            if (rule == null || rule.SyncRules.Count == 0) return;

            string rowKey = ReadRowKey(sheet, ctx, excelRow);
            foreach (var sync in rule.SyncRules)
            {
                if (sync.OnlyWhenTargetBlank) continue;
                int t = RuleEvaluator.FindColumnByHeader(ctx.Headers, sync.TargetHeader);
                if (t < 1) continue;
                var targetRule = RuleRegistry.GetRule(ctx.TableName, ctx.Headers[t]);
                if (targetRule == null || !IsLookupTarget(targetRule)) continue;
                ProvenanceTracker.ClearField(ctx.TableName, rowKey, ctx.Headers[t]);
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceHooks] AfterRowEvaluated: {ex.Message}"); }
    }

    // =========================================================================
    // PROGRAMMATIC WRITES (evaluator pipeline; no COM reads)
    // =========================================================================

    /// <summary>
    /// Called from the evaluator's writeCell paths. Records defaults, clears stale manual entries on
    /// sync-lookup targets, and remaps a temporary row key when the primary key itself gets assigned.
    /// <paramref name="colHeaders"/> / <paramref name="rowValues"/> are the evaluator's 1-based row buffers.
    /// </summary>
    public static void OnDefaultApplied(
        string tableName, string[] colHeaders, string[] rowValues, int excelRow, int relCol,
        PropertyRuleDescriptor? rule, object? value, bool isAutoDefault)
    {
        try
        {
            if (rule == null || ProvenanceTracker.IsDisabled) return;
            var policy = RuleRegistry.GetTablePolicy(tableName);
            if (policy == null || !policy.IsPersisted || string.IsNullOrWhiteSpace(policy.PrimaryKeyHeader)) return;

            int pkRel = RuleEvaluator.FindColumnByHeader(colHeaders, policy.PrimaryKeyHeader!);
            string temp = ProvenanceTracker.NewKeyPrefix + excelRow.ToString(CultureInfo.InvariantCulture);

            if (relCol == pkRel)
            {
                string? assigned = ProvenanceTracker.NormalizeRowKey(value);
                if (assigned != null) ProvenanceTracker.RemapKey(policy.CanonicalTableKey, temp, assigned);
                return;
            }

            var kind = rule.Origin.Kind;
            if (kind is DataOriginKind.Derived or DataOriginKind.SystemId or DataOriginKind.FileSlot or DataOriginKind.Unspecified) return;

            string rowKey = pkRel >= 1 && pkRel < rowValues.Length
                ? ProvenanceTracker.NormalizeRowKey(rowValues[pkRel]) ?? temp
                : temp;
            string header = relCol >= 1 && relCol < colHeaders.Length ? colHeaders[relCol] : rule.HeaderName;

            if (IsLookupTarget(rule))
            {
                ProvenanceTracker.ClearField(tableName, rowKey, header);
                return;
            }
            if (!isAutoDefault) return;
            ProvenanceTracker.RecordDefault(tableName, rowKey, header, BuildDefaultText(rule, value));
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceHooks] OnDefaultApplied: {ex.Message}"); }
    }

    /// <summary>Cell-based variant for UI paths that accept a default / suggested value (e.g. DropDown 1-click).</summary>
    public static void OnDefaultAccepted(dynamic sheet, dynamic table, dynamic cell, object? value)
    {
        try
        {
            var cr = TryResolveCell(sheet, table, cell);
            if (cr == null || !Trackable(cr.Rule)) return;
            ProvenanceTracker.RecordDefault(cr.TableName, cr.RowKey, cr.Header, BuildDefaultText(cr.Rule, value));
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceHooks] OnDefaultAccepted: {ex.Message}"); }
    }

    // =========================================================================
    // DEFAULT TEXT
    // =========================================================================

    private static string FormatValue(object? v) => v switch
    {
        null => string.Empty,
        DateOnly d => d.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
        DateTime dt => dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
        double n => n.ToString("0.##", CultureInfo.InvariantCulture),
        decimal m => m.ToString("0.##", CultureInfo.InvariantCulture),
        _ => v.ToString() ?? string.Empty
    };

    internal static string BuildDefaultText(PropertyRuleDescriptor rule, object? value)
    {
        string valText = FormatValue(value);
        var dr = rule.DefaultRule;
        string? summary = rule.Origin.DefaultRuleSummary;

        if (dr != null && dr.Kind != DefaultKind.None && dr.Kind != DefaultKind.AutoIncrement)
        {
            switch (dr.Kind)
            {
                case DefaultKind.Literal: return dr.LiteralValue?.ToString() is { Length: > 0 } lit ? lit : valText;
                case DefaultKind.Today: return "Today";
                case DefaultKind.DateOffsetDays:
                case DefaultKind.DateOffsetMonths:
                    return string.IsNullOrWhiteSpace(summary) ? valText : $"{summary} ({valText})";
            }
        }
        if (rule.CalculateRule != null || rule.RollupRules.Count > 0)
            return rule.DisplayFormula ?? summary ?? valText;
        return summary ?? (string.IsNullOrWhiteSpace(rule.Origin.Detail) ? valText : rule.Origin.Detail);
    }
}
