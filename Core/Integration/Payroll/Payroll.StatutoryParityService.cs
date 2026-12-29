namespace SKSB_App.Core.Integration.Payroll;

using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;

/// <summary>One sample wage row comparing current vs proposed statutory contributions.</summary>
public sealed record StatutoryParitySampleRow(string ResidencyGroup, decimal MonthlyWage, decimal CurrentEe, decimal ProposedEe, decimal DeltaEe, decimal CurrentEr, decimal ProposedEr, decimal DeltaEr);

/// <summary>Deterministic parity report for a single proposed statutory configuration change.</summary>
public sealed record StatutoryParityReport(string Scheme, string ResidencyGroup, IReadOnlyList<decimal> SampleWages, IReadOnlyList<StatutoryParitySampleRow> Rows,
    decimal MaxAbsDeltaEe, decimal MaxAbsDeltaEr, bool HasImpact, string DiffSummary, string ShadowImpactJson);

/// <summary>A top-level parameter difference between current and proposed config JSON. Null side = key absent.</summary>
public sealed record StatutoryProposalConfigDiff(string Key, string? CurrentValue, string? ProposedValue);

/// <summary>
/// Pure deterministic parity verification for proposed Malaysian statutory configs (no DB/COM/Excel).
/// Parses the same params JSON shape as <c>PayrollShadowRunService</c> and falls back to engine defaults for missing keys.
/// </summary>
public static class PayrollStatutoryParityService
{
    private static readonly string[] SupportedSchemes = { "EPF", "SOCSO", "EIS", "HRDF", "PCB" };

    public static readonly decimal[] DefaultSampleWages = new[] { 1700m, 3500m, 5500m, 7500m, 15000m };

    // ---- Residency ----

    public static PayrollResidencyGroup ParseResidencyGroup(string? residencyGroup)
    {
        var key = (residencyGroup ?? string.Empty).Trim();
        if (key.Equals("LOCAL_60_PLUS", StringComparison.OrdinalIgnoreCase) || key.Equals("Local60Plus", StringComparison.OrdinalIgnoreCase))
            return PayrollResidencyGroup.Local60Plus;
        if (key.Equals("FOREIGN", StringComparison.OrdinalIgnoreCase) || key.Equals("Foreign", StringComparison.OrdinalIgnoreCase))
            return PayrollResidencyGroup.Foreign;
        return PayrollResidencyGroup.LocalUnder60;
    }

    // ---- Params parsers (null/whitespace JSON = empty object => all engine defaults) ----

    public static EpfRuleConfig ParseEpfParams(string paramsJson, PayrollResidencyGroup group)
    {
        using var doc = ParseObject(paramsJson, nameof(paramsJson));
        var e = doc.RootElement;
        var d = PayrollStatutoryEngine.GetDefaultEpfConfig(group);
        return new EpfRuleConfig(
            Dec(e, "ee_rate", d.EeRate), Dec(e, "er_rate_low", d.ErRateLow), Dec(e, "er_rate_high", d.ErRateHigh), Dec(e, "high_threshold", d.HighThreshold),
            Dec(e, "min_wage", d.MinWage), Dec(e, "bracket_step_low", d.BracketStepLow), Dec(e, "bracket_step_high", d.BracketStepHigh));
    }

    public static SocsoRuleConfig ParseSocsoParams(string paramsJson, PayrollResidencyGroup group)
    {
        using var doc = ParseObject(paramsJson, nameof(paramsJson));
        var e = doc.RootElement;
        var d = PayrollStatutoryEngine.GetDefaultSocsoConfig(group);
        return new SocsoRuleConfig((int)Dec(e, "category", d.Category), Dec(e, "ee_rate", d.EeRate), Dec(e, "er_rate", d.ErRate), Dec(e, "wage_ceiling", d.WageCeiling),
            Dec(e, "max_assumed_wage", d.MaxAssumedWage), Bool(e, "er_half_down_5sen", d.ErHalfDown5Sen));
    }

    public static EisRuleConfig ParseEisParams(string paramsJson, PayrollResidencyGroup group)
    {
        using var doc = ParseObject(paramsJson, nameof(paramsJson));
        var e = doc.RootElement;
        var d = PayrollStatutoryEngine.GetDefaultEisConfig(group);
        return new EisRuleConfig(Dec(e, "ee_rate", d.EeRate), Dec(e, "er_rate", d.ErRate), Dec(e, "wage_ceiling", d.WageCeiling), Dec(e, "max_assumed_wage", d.MaxAssumedWage),
            Dec(e, "max_contribution", d.MaxContribution), Bool(e, "exempt", d.Exempt));
    }

    public static HrdfRuleConfig ParseHrdfParams(string paramsJson, PayrollResidencyGroup group)
    {
        using var doc = ParseObject(paramsJson, nameof(paramsJson));
        var e = doc.RootElement;
        var d = PayrollStatutoryEngine.GetDefaultHrdfConfig(group);
        return new HrdfRuleConfig(Dec(e, "er_rate", d.ErRate), Bool(e, "exempt", d.Exempt));
    }

    public static PcbRuleConfig ParsePcbParams(string paramsJson)
    {
        using var doc = ParseObject(paramsJson, nameof(paramsJson));
        var e = doc.RootElement;
        var d = PayrollStatutoryEngine.GetDefaultPcbConfig();
        var bands = new List<PcbBracket>();
        if (e.TryGetProperty("bands", out var arr) && arr.ValueKind == JsonValueKind.Array)
            foreach (var b in arr.EnumerateArray())
                if (b.ValueKind == JsonValueKind.Array && b.GetArrayLength() >= 2
                    && TryReadDecimal(b[0], out var upper) && TryReadDecimal(b[1], out var rate))
                    bands.Add(new PcbBracket(upper, rate));
        return new PcbRuleConfig(Dec(e, "personal_relief", d.PersonalRelief), Dec(e, "epf_relief_cap", d.EpfReliefCap), Dec(e, "spouse_relief", d.SpouseRelief),
            Dec(e, "child_relief", d.ChildRelief), Dec(e, "rebate_threshold", d.RebateThreshold), Dec(e, "rebate_amount", d.RebateAmount),
            bands.Count > 0 ? bands : d.Brackets);
    }

    // ---- Diff & comparison ----

    /// <summary>Top-level key diff (case-insensitive keys, sorted). Values compared numerically when both are numbers, otherwise by raw JSON text.</summary>
    public static IReadOnlyList<StatutoryProposalConfigDiff> BuildConfigDiff(string currentParamsJson, string proposedParamsJson)
    {
        using var curDoc = ParseObject(currentParamsJson, nameof(currentParamsJson));
        using var propDoc = ParseObject(proposedParamsJson, nameof(proposedParamsJson));
        var cur = ToPropertyMap(curDoc.RootElement);
        var prop = ToPropertyMap(propDoc.RootElement);

        var keys = new SortedSet<string>(cur.Keys.Concat(prop.Keys), StringComparer.OrdinalIgnoreCase);
        var diffs = new List<StatutoryProposalConfigDiff>();
        foreach (var key in keys)
        {
            bool hasCur = cur.TryGetValue(key, out var curValue);
            bool hasProp = prop.TryGetValue(key, out var propValue);
            if (hasCur && hasProp && SameValue(curValue, propValue)) continue;
            diffs.Add(new StatutoryProposalConfigDiff(key, hasCur ? curValue.GetRawText() : null, hasProp ? propValue.GetRawText() : null));
        }
        return diffs;
    }

    public static StatutoryParityReport CompareProposal(string scheme, string residencyGroup, string currentParamsJson, string proposedParamsJson, IReadOnlyList<decimal>? sampleWages = null)
    {
        var normScheme = (scheme ?? string.Empty).Trim().ToUpperInvariant();
        if (Array.IndexOf(SupportedSchemes, normScheme) < 0)
            throw new ArgumentException($"Unsupported statutory scheme '{scheme}'. Expected one of: {string.Join(", ", SupportedSchemes)}.", nameof(scheme));

        var wages = (sampleWages ?? DefaultSampleWages).ToArray();
        if (wages.Length == 0) throw new ArgumentException("At least one sample wage is required.", nameof(sampleWages));

        var group = ParseResidencyGroup(residencyGroup);
        var groupKey = ToResidencyKey(group);
        var currentCalc = BuildCalculator(normScheme, group, currentParamsJson);
        var proposedCalc = BuildCalculator(normScheme, group, proposedParamsJson);

        var rows = new List<StatutoryParitySampleRow>(wages.Length);
        foreach (var wage in wages)
        {
            var (curEe, curEr) = currentCalc(wage);
            var (propEe, propEr) = proposedCalc(wage);
            rows.Add(new StatutoryParitySampleRow(groupKey, wage, curEe, propEe, propEe - curEe, curEr, propEr, propEr - curEr));
        }

        var maxRowEe = rows.MaxBy(r => Math.Abs(r.DeltaEe))!;
        var maxRowEr = rows.MaxBy(r => Math.Abs(r.DeltaEr))!;
        var maxAbsEe = Math.Abs(maxRowEe.DeltaEe);
        var maxAbsEr = Math.Abs(maxRowEr.DeltaEr);
        bool hasImpact = maxAbsEe > 0m || maxAbsEr > 0m;

        var minWage = wages.Min();
        var maxWage = wages.Max();
        var range = $"(RM{FormatWhole(minWage)}-RM{FormatWhole(maxWage)})";
        var diffSummary = hasImpact
            ? $"Max delta: EE {SignedRm(maxRowEe.DeltaEe)}, ER {SignedRm(maxRowEr.DeltaEr)} across {wages.Length} sample wages {range}."
            : $"No RM impact across {wages.Length} sample wages {range}.";

        var dto = new ShadowImpactDto(
            normScheme, groupKey, hasImpact, maxAbsEe, maxAbsEr, diffSummary,
            rows.Select(r => new ShadowImpactRowDto(r.MonthlyWage, r.CurrentEe, r.ProposedEe, r.DeltaEe, r.CurrentEr, r.ProposedEr, r.DeltaEr)).ToList());

        return new StatutoryParityReport(normScheme, groupKey, wages, rows, maxAbsEe, maxAbsEr, hasImpact, diffSummary, JsonSerializer.Serialize(dto));
    }

    // ---- Internals ----

    private sealed record ShadowImpactRowDto(
        [property: JsonPropertyName("monthly_wage")] decimal MonthlyWage,
        [property: JsonPropertyName("current_ee")] decimal CurrentEe,
        [property: JsonPropertyName("proposed_ee")] decimal ProposedEe,
        [property: JsonPropertyName("delta_ee")] decimal DeltaEe,
        [property: JsonPropertyName("current_er")] decimal CurrentEr,
        [property: JsonPropertyName("proposed_er")] decimal ProposedEr,
        [property: JsonPropertyName("delta_er")] decimal DeltaEr);

    private sealed record ShadowImpactDto(
        [property: JsonPropertyName("scheme")] string Scheme,
        [property: JsonPropertyName("residency_group")] string ResidencyGroup,
        [property: JsonPropertyName("has_impact")] bool HasImpact,
        [property: JsonPropertyName("max_abs_delta_ee")] decimal MaxAbsDeltaEe,
        [property: JsonPropertyName("max_abs_delta_er")] decimal MaxAbsDeltaEr,
        [property: JsonPropertyName("diff_summary")] string DiffSummary,
        [property: JsonPropertyName("rows")] IReadOnlyList<ShadowImpactRowDto> Rows);

    /// <summary>Returns (EE, ER) calculator for one scheme; params are parsed once up front.</summary>
    private static Func<decimal, (decimal Ee, decimal Er)> BuildCalculator(string scheme, PayrollResidencyGroup group, string paramsJson)
    {
        switch (scheme)
        {
            case "EPF":
            {
                var cfg = ParseEpfParams(paramsJson, group);
                return wage => PayrollStatutoryEngine.CalculateEpf(wage, cfg);
            }
            case "SOCSO":
            {
                var cfg = ParseSocsoParams(paramsJson, group);
                return wage => PayrollStatutoryEngine.CalculateSocso(wage, cfg);
            }
            case "EIS":
            {
                var cfg = ParseEisParams(paramsJson, group);
                return wage => PayrollStatutoryEngine.CalculateEis(wage, cfg);
            }
            case "HRDF":
            {
                var cfg = ParseHrdfParams(paramsJson, group);
                return wage => (0m, PayrollStatutoryEngine.CalculateHrdf(wage, cfg));
            }
            case "PCB":
            {
                var cfg = ParsePcbParams(paramsJson);
                var baselineEpf = PayrollStatutoryEngine.GetDefaultEpfConfig(PayrollResidencyGroup.LocalUnder60);
                var sampleEmp = new PayrollEmployeeInput(0, "ParitySample", false, 30);
                return wage =>
                {
                    var baselineEe = PayrollStatutoryEngine.CalculateEpf(wage, baselineEpf).Employee;
                    return (PayrollStatutoryEngine.CalculateMonthlyPcb(wage, baselineEe, sampleEmp, cfg), 0m);
                };
            }
            default:
                throw new ArgumentException($"Unsupported statutory scheme '{scheme}'.", nameof(scheme));
        }
    }

    /// <summary>Parses a params object; null/whitespace => empty object. Throws ArgumentException on invalid JSON or non-object root.</summary>
    private static JsonDocument ParseObject(string? json, string paramName)
    {
        if (string.IsNullOrWhiteSpace(json)) return JsonDocument.Parse("{}");
        JsonDocument doc;
        try { doc = JsonDocument.Parse(json); }
        catch (JsonException ex) { throw new ArgumentException("Invalid JSON.", paramName, ex); }
        if (doc.RootElement.ValueKind != JsonValueKind.Object)
        {
            doc.Dispose();
            throw new ArgumentException("JSON root must be an object.", paramName);
        }
        return doc;
    }

    private static Dictionary<string, JsonElement> ToPropertyMap(JsonElement root)
    {
        var map = new Dictionary<string, JsonElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in root.EnumerateObject()) map[p.Name] = p.Value;
        return map;
    }

    private static bool SameValue(JsonElement a, JsonElement b)
    {
        if (a.ValueKind == JsonValueKind.Number && b.ValueKind == JsonValueKind.Number
            && a.TryGetDecimal(out var da) && b.TryGetDecimal(out var db))
            return da == db;
        return string.Equals(a.GetRawText(), b.GetRawText(), StringComparison.Ordinal);
    }

    private static decimal Dec(JsonElement e, string key, decimal fallback) =>
        e.TryGetProperty(key, out var v) && TryReadDecimal(v, out var d) ? d : fallback;

    private static bool TryReadDecimal(JsonElement v, out decimal d)
    {
        switch (v.ValueKind)
        {
            case JsonValueKind.Number:
                return v.TryGetDecimal(out d);
            case JsonValueKind.String:
                return decimal.TryParse(v.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out d);
            default:
                d = 0m;
                return false;
        }
    }

    private static bool Bool(JsonElement e, string key, bool fallback) =>
        e.TryGetProperty(key, out var v) && (v.ValueKind == JsonValueKind.True || v.ValueKind == JsonValueKind.False) ? v.GetBoolean() : fallback;

    private static string ToResidencyKey(PayrollResidencyGroup group) => group switch
    {
        PayrollResidencyGroup.LocalUnder60 => "LOCAL_UNDER_60",
        PayrollResidencyGroup.Local60Plus => "LOCAL_60_PLUS",
        PayrollResidencyGroup.Foreign => "FOREIGN",
        _ => group.ToString(),
    };

    private static string FormatWhole(decimal value) => value.ToString("N0", CultureInfo.InvariantCulture);

    private static string SignedRm(decimal value)
    {
        var r = Math.Round(value, 2, MidpointRounding.AwayFromZero);
        var sign = r > 0m ? "+" : r < 0m ? "-" : string.Empty;
        return $"RM{sign}{Math.Abs(r).ToString("0.00", CultureInfo.InvariantCulture)}";
    }
}
