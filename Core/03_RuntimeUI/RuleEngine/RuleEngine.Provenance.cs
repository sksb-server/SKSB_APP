namespace SKSB_App.Core.RuntimeUI.RuleEngine;

using System.Reflection;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.TableRowManager;
using SKSB_App.Core.Types.Attributes;
using SKSB_App.Core.WorkbookSave.Validation;

// =========================================================================
// PROVENANCE DTOs
// =========================================================================

/// <summary>Immutable, resolved static origin of one column (Layer 1).</summary>
public sealed record ColumnOriginInfo(
    DataOriginKind Kind,
    string Detail,
    string? SourceFileHeader,
    string? Extractor,
    string? ExternalSystem,
    bool AllowManualOverride,
    bool IsSyncLookupPartner,
    string[] SyncPartnerHeaders,
    string? DefaultRuleSummary)
{
    public static readonly ColumnOriginInfo Unspecified = new(
        DataOriginKind.Unspecified, string.Empty, null, null, null, true, false, Array.Empty<string>(), null);
}

/// <summary>Immutable, resolved table policy (Layer 1).</summary>
public sealed record TablePolicyInfo(
    string TableName,
    string CanonicalTableKey,
    TableNature Nature,
    bool HistoryGuard,
    bool IsPersisted,
    string? PrimaryKeyHeader,
    string? RequiredFileHeader,
    FileAttachmentRole FileRole = FileAttachmentRole.None);

public static partial class RuleRegistry
{
    // =========================================================================
    // STATE
    // =========================================================================

    private static readonly Dictionary<string, TablePolicyInfo> _tablePolicies = new(StringComparer.OrdinalIgnoreCase);
    private static readonly List<(string TableName, Type RootType)> _registeredTables = new();

    private static readonly HashSet<string> FileSlotHeaders = new(StringComparer.OrdinalIgnoreCase)
    {
        "sourcefile", "files", "claimfiles", "proof", "photo/proof", "photoproof"
    };

    private static bool IsFileSlotHeader(string header)
    {
        string norm = NormalizeIdentifier(header).Replace("/", string.Empty);
        return FileSlotHeaders.Contains(norm);
    }

    /// <summary>Policy registered for the given [ExcelTable] name (null when none).</summary>
    public static TablePolicyInfo? GetTablePolicy(string? tableName)
    {
        EnsureInitialized();
        if (string.IsNullOrWhiteSpace(tableName)) return null;
        return _tablePolicies.TryGetValue(tableName!, out var p) ? p : null;
    }

    // =========================================================================
    // TABLE POLICY REGISTRATION
    // =========================================================================

    // =========================================================================
    // ROW APPROVAL (file-backed tables) + SYNTHETIC "Is Approved" COLUMN
    // =========================================================================

    public const string SyntheticApprovalHeader = "Is Approved";

    private sealed class SyntheticApprovalHolder
    {
        [System.Text.Json.Serialization.JsonIgnore] public bool IsApproved { get; set; }
    }

    /// <summary>True for the auto-provisioned (non-domain) "Is Approved" descriptor.</summary>
    public static bool IsSyntheticApprovalRule(PropertyRuleDescriptor? rule) =>
        rule?.Property?.DeclaringType == typeof(SyntheticApprovalHolder);

    private static bool RequiresRowApprovalCore(string tableName)
    {
        if (string.IsNullOrWhiteSpace(tableName)) return false;
        if (tableName.Equals("ClaimsOutTable", StringComparison.OrdinalIgnoreCase) ||
            tableName.Equals("ClaimsInTable", StringComparison.OrdinalIgnoreCase) ||
            tableName.Equals("AttendanceEntriesTable", StringComparison.OrdinalIgnoreCase)) return true;
        if (!_tablePolicies.TryGetValue(tableName, out var policy) || !policy.IsPersisted) return false;
        if (!string.IsNullOrWhiteSpace(policy.RequiredFileHeader)) return true;
        return TryResolveTableDictionary(tableName, out var dict) &&
               dict.Values.Any(d => d.Origin.Kind == DataOriginKind.FromFile);
    }

    /// <summary>True for persisted tables whose rows must be verified against an attached source file.</summary>
    public static bool RequiresRowApproval(string? tableName)
    {
        EnsureInitialized();
        return !string.IsNullOrWhiteSpace(tableName) && RequiresRowApprovalCore(tableName!);
    }

    /// <summary>True for tables that approve rows via Status/Approved By/Approved Date instead of an "Is Approved" column.</summary>
    public static bool UsesWorkflowStatusApproval(string? tableName) =>
        string.Equals(tableName?.Trim(), "StaffLeavesTable", StringComparison.OrdinalIgnoreCase);

    private static void RegisterSyntheticApprovalColumns()
    {
        var prop = typeof(SyntheticApprovalHolder).GetProperty(nameof(SyntheticApprovalHolder.IsApproved))!;
        foreach (var (tableName, _) in _registeredTables)
        {
            try
            {
                if (UsesWorkflowStatusApproval(tableName)) continue;
                if (!RequiresRowApprovalCore(tableName) ||!TryResolveTableDictionary(tableName, out var dict)) continue;
                if (dict.ContainsKey(NormalizeIdentifier("Is Approved")) || dict.ContainsKey(NormalizeIdentifier("Approved")) || dict.ContainsKey(NormalizeIdentifier("Review Status"))) continue;
                dict[NormalizeIdentifier(SyntheticApprovalHeader)] = new PropertyRuleDescriptor
                {
                    TableName = tableName,
                    HeaderName = SyntheticApprovalHeader,
                    NormalizedHeader = NormalizeIdentifier(SyntheticApprovalHeader),
                    Property = prop,
                    PropertyType = typeof(bool),
                    IsRequired = false,
                    IsWarningOnly = true,
                    EffectiveFormatKind = ColumnFormatKind.General,
                    Origin = new ColumnOriginInfo(DataOriginKind.Manual, string.Empty, null, null, null, true, false, Array.Empty<string>(), null)
                };
            }
            catch (Exception ex) { AppLogger.Warn($"[RuleRegistry] Synthetic approval column skipped for {tableName}: {ex.Message}"); }
        }
    }

    private static void RegisterTablePolicy(Type rootType, string tableName)
    {
        _registeredTables.Add((tableName, rootType));

        var policies = rootType.GetCustomAttributes<TablePolicyAttribute>(true).ToList();
        var policy =
            policies.FirstOrDefault(p => !string.IsNullOrWhiteSpace(p.TableName) &&
                                         string.Equals(p.TableName, tableName, StringComparison.OrdinalIgnoreCase))
            ?? policies.FirstOrDefault(p => string.IsNullOrWhiteSpace(p.TableName));
        if (policy == null) return;

        _tablePolicies[tableName] = new TablePolicyInfo(
            tableName,
            string.IsNullOrWhiteSpace(policy.CanonicalTableKey) ? tableName : policy.CanonicalTableKey!,
            policy.IsAdditive ? TableNature.Additive : TableNature.Absolute,
            policy.HistoryGuard,
            policy.IsPersisted,
            string.IsNullOrWhiteSpace(policy.PrimaryKeyHeader) ? null : policy.PrimaryKeyHeader,
            string.IsNullOrWhiteSpace(policy.RequiredFileHeader) ? null : policy.RequiredFileHeader,
            policy.FileRole);
    }

    // =========================================================================
    // ORIGIN RESOLUTION (two-pass, per table)
    // =========================================================================

    private static void ResolveOriginsForTable(
        Type rootType,
        Dictionary<string, PropertyRuleDescriptor> colDict)
    {
        // Pass 1: collect [ColumnSync] source -> target relationships across the whole table.
        var incoming = new Dictionary<PropertyRuleDescriptor, List<(PropertyRuleDescriptor Source, ColumnSyncAttribute Rule)>>();
        var outgoing = new Dictionary<PropertyRuleDescriptor, HashSet<PropertyRuleDescriptor>>();
        foreach (var src in colDict.Values)
        {
            foreach (var rule in src.SyncRules)
            {
                if (string.IsNullOrWhiteSpace(rule.TargetHeader)) continue;
                var target = ResolveHeaderInDictionary(colDict, rule.TargetHeader);
                if (target == null || ReferenceEquals(target, src)) continue;

                if (!incoming.TryGetValue(target, out var list))
                    incoming[target] = list = new();
                list.Add((src, rule));

                if (!outgoing.TryGetValue(src, out var set))
                    outgoing[src] = set = new();
                set.Add(target);
            }
        }

        // Pass 2: apply the precedence matrix.
        foreach (var d in colDict.Values)
        {
            // Bidirectional partners: X syncs to Y AND Y syncs back to X.
            var partners = new List<string>();
            if (incoming.TryGetValue(d, out var inc) && outgoing.TryGetValue(d, out var outs))
            {
                foreach (var (source, _) in inc)
                    if (outs.Contains(source) && !partners.Contains(source.HeaderName, StringComparer.OrdinalIgnoreCase))
                        partners.Add(source.HeaderName);
            }
            bool isBidirectional = partners.Count > 0;

            var origin = ResolveOrigin(d, rootType, incoming, isBidirectional);
            if (isBidirectional)
                origin = origin with { IsSyncLookupPartner = true, SyncPartnerHeaders = partners.ToArray() };
            d.Origin = origin;
        }
    }

    private static ColumnOriginInfo ResolveOrigin(
        PropertyRuleDescriptor d,
        Type rootType,
        Dictionary<PropertyRuleDescriptor, List<(PropertyRuleDescriptor Source, ColumnSyncAttribute Rule)>> incoming,
        bool isBidirectional)
    {
        var prop = d.Property;
        static ColumnOriginInfo Make(
            DataOriginKind kind, string detail = "", bool allowOverride = true,
            string? fileHeader = null, string? extractor = null, string? system = null, string? defaultRule = null) =>
            new(kind, detail, fileHeader, extractor, system, allowOverride, false, Array.Empty<string>(), defaultRule);

        // 1. Explicit [ColumnOrigin] on the property
        var explicitOrigin = prop.GetCustomAttribute<ColumnOriginAttribute>(true);
        if (explicitOrigin != null)
            return Make(explicitOrigin.Kind, explicitOrigin.Detail, explicitOrigin.AllowManualOverride,
                defaultRule: explicitOrigin.Kind == DataOriginKind.Default ? BuildDefaultRuleSummary(d, incoming) : null);

        // 2. External system
        var ext = prop.GetCustomAttribute<ColumnExternalSourceAttribute>(true);
        if (ext != null)
            return Make(DataOriginKind.ExternalSystem, ext.Detail, ext.AllowManualOverride, system: ext.System);

        // 3. From file
        var ff = prop.GetCustomAttribute<ColumnFromFileAttribute>(true);
        if (ff != null)
            return Make(DataOriginKind.FromFile, string.Empty, ff.AllowManualOverride,
                fileHeader: ff.SourceFileHeader, extractor: ff.Extractor);

        // 4. File-slot column
        if (IsFileSlotHeader(d.HeaderName))
            return Make(DataOriginKind.FileSlot, allowOverride: false);

        // 5. Strict calculation / rollup
        if (d.IsStrictlyCalculated)
            return Make(DataOriginKind.Derived, d.DisplayFormula ?? string.Empty, allowOverride: false);

        // 6. DefaultOnly calculation / rollup
        if (d.HasCSharpFormula)
            return Make(DataOriginKind.Default, d.DisplayFormula ?? string.Empty, defaultRule: BuildDefaultRuleSummary(d, incoming));

        // 7. AutoIncrement key
        if (d.DefaultRule?.Kind == DefaultKind.AutoIncrement &&
            (d.IsReadOnly || d.HeaderName.EndsWith("ID", StringComparison.OrdinalIgnoreCase)))
            return Make(DataOriginKind.SystemId, allowOverride: false);

        // 8. Any other default
        if (d.DefaultRule != null && d.DefaultRule.Kind != DefaultKind.None)
            return Make(DataOriginKind.Default, defaultRule: BuildDefaultRuleSummary(d, incoming));

        // 9-11. [ColumnSync] target
        if (incoming.TryGetValue(d, out var inc) && inc.Count > 0)
        {
            string sources = string.Join(", ", inc.Select(i => i.Source.HeaderName).Distinct(StringComparer.OrdinalIgnoreCase));
            if (isBidirectional)
                return Make(DataOriginKind.Manual, $"Lookup partner of {sources}");
            if (inc.All(i => i.Rule.OnlyWhenTargetBlank))
                return Make(DataOriginKind.Default, $"Looked up from {sources}", defaultRule: $"Looked up from {sources}");
            return Make(DataOriginKind.Derived, $"Looked up from {sources}", allowOverride: false);
        }

        // 12a. Class-level [ColumnOrigin] fallback (summary / rollup row DTOs)
        var classOrigin = prop.ReflectedType?.GetCustomAttribute<ColumnOriginAttribute>(true)
                          ?? prop.DeclaringType?.GetCustomAttribute<ColumnOriginAttribute>(true)
                          ?? rootType.GetCustomAttribute<ColumnOriginAttribute>(true);
        if (classOrigin != null)
            return Make(classOrigin.Kind, classOrigin.Detail, classOrigin.AllowManualOverride);

        // 12. Read-only with no explanation -> audit failure
        if (d.IsReadOnly)
            return ColumnOriginInfo.Unspecified;

        // 13. Plain user-typed column
        return Make(DataOriginKind.Manual);
    }

    private static string? BuildDefaultRuleSummary(
        PropertyRuleDescriptor d,
        Dictionary<PropertyRuleDescriptor, List<(PropertyRuleDescriptor Source, ColumnSyncAttribute Rule)>> incoming)
    {
        var rule = d.DefaultRule;
        if (rule != null && rule.Kind != DefaultKind.None && rule.Kind != DefaultKind.AutoIncrement)
        {
            switch (rule.Kind)
            {
                case DefaultKind.Literal:
                    return $"\"{rule.LiteralValue}\"";
                case DefaultKind.Today:
                    return "Today";
                case DefaultKind.DateOffsetDays:
                    return $"{(string.IsNullOrWhiteSpace(rule.ReferenceHeader) ? "Today" : rule.ReferenceHeader)} {FormatOffset(rule.Offset)}d";
                case DefaultKind.DateOffsetMonths:
                    return $"{(string.IsNullOrWhiteSpace(rule.ReferenceHeader) ? "Today" : rule.ReferenceHeader)} {FormatOffset(rule.Offset)}m";
            }
        }

        if (d.CalculateRule != null)
            return d.CalculateRule.Expression;
        if (d.RollupRules.Count > 0)
            return d.DisplayFormula;
        if (incoming.TryGetValue(d, out var inc) && inc.Count > 0)
            return $"Looked up from {string.Join(", ", inc.Select(i => i.Source.HeaderName).Distinct(StringComparer.OrdinalIgnoreCase))}";
        return null;
    }

    private static string FormatOffset(int offset) => offset < 0 ? $"- {-offset}" : $"+ {offset}";

    // =========================================================================
    // AUDIT
    // =========================================================================

    /// <summary>
    /// Verifies Layer 1 provenance: every column has a resolved origin, FromFile/External references are valid,
    /// and every [ExcelTable] has a [TablePolicy] consistent with TableRowManager / StackedEntryGuard.
    /// </summary>
    public static IReadOnlyList<string> AuditOrigins()
    {
        EnsureInitialized();
        var issues = new List<string>();

        foreach (var (tableNorm, colDict) in _tableMap)
        {
            foreach (var d in colDict.Values)
            {
                string where = $"{d.Property.DeclaringType?.Name}.{d.Property.Name} ({d.TableName}[{d.HeaderName}])";
                var o = d.Origin;

                if (o.Kind == DataOriginKind.Unspecified)
                {
                    issues.Add($"Unspecified origin: {where}");
                    continue;
                }

                if (o.Kind == DataOriginKind.FromFile)
                {
                    if (string.IsNullOrWhiteSpace(o.Extractor))
                        issues.Add($"FromFile without extractor: {where}");
                    if (string.IsNullOrWhiteSpace(o.SourceFileHeader) ||
                        ResolveHeaderInDictionary(colDict, o.SourceFileHeader!) == null)
                        issues.Add($"FromFile source header '{o.SourceFileHeader}' not found on table: {where}");
                }

                if (o.Kind == DataOriginKind.ExternalSystem &&
                    (string.IsNullOrWhiteSpace(o.ExternalSystem) ||
                     !ExternalSystems.All.Contains(o.ExternalSystem!, StringComparer.OrdinalIgnoreCase)))
                    issues.Add($"Unknown external system '{o.ExternalSystem}': {where}");
            }
        }

        foreach (var (tableName, rootType) in _registeredTables)
        {
            if (!_tablePolicies.TryGetValue(tableName, out var policy))
            {
                issues.Add($"Missing [TablePolicy]: {rootType.Name} ({tableName})");
                continue;
            }

            try
            {
                var nature = TableRowManager.GetTableNatureByName(tableName);
                if (nature != policy.Nature)
                    issues.Add($"TableNature mismatch for {tableName}: policy={policy.Nature}, TableRowManager={nature}");

                bool stacked = StackedEntryGuard.IsStackedTable(tableName);
                if (stacked != policy.HistoryGuard)
                    issues.Add($"HistoryGuard mismatch for {tableName}: policy={policy.HistoryGuard}, StackedEntryGuard={stacked}");
            }
            catch (Exception ex)
            {
                issues.Add($"Policy cross-check failed for {tableName}: {ex.Message}");
            }

            // PrimaryKeyHeader is optional (e.g. AttendanceEntry keys on a non-sheet surrogate), but when declared it must exist.
            if (!string.IsNullOrWhiteSpace(policy.PrimaryKeyHeader) &&
                (!TryResolveTableDictionary(tableName, out var pkDict) ||
                 ResolveHeaderInDictionary(pkDict, policy.PrimaryKeyHeader!) == null))
                issues.Add($"PrimaryKeyHeader '{policy.PrimaryKeyHeader}' not found on table {tableName}");
            if (!policy.IsPersisted && !string.IsNullOrWhiteSpace(policy.PrimaryKeyHeader))
                issues.Add($"Non-persisted table must not declare PrimaryKeyHeader: {tableName}");
        }

        return issues;
    }

    private static void RunStartupOriginAudit()
    {
        try
        {
            var issues = AuditOrigins();
            if (issues.Count == 0)
            {
                int cols = _tableMap.Values.Sum(t => t.Count);
                AppLogger.Info($"[RuleRegistry] Origin audit OK: {cols} column descriptors, {_registeredTables.Count} tables, 0 issues.");
                return;
            }

            foreach (var issue in issues)
            {
#if DEBUG
                AppLogger.Error($"[RuleRegistry] Origin audit: {issue}");
#else
                AppLogger.Warn($"[RuleRegistry] Origin audit: {issue}");
#endif
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[RuleRegistry] Origin audit failed: {ex.Message}");
        }
    }
}
