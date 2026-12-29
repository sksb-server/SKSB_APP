namespace SKSB_App.Core.Localization;

using System.Collections.Concurrent;
using System.Text;
using System.Text.RegularExpressions;
using SKSB_App.Core.RuntimeUI.Dictionary;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.RuntimeUI.SheetTooltip;
using SKSB_App.Core.RuntimeUI.TableRowManager;
using SKSB_App.Core.Types.Attributes;

/// <summary>One dictionary entry that a "Pick Text on Screen" capture (or Excel cell) resolved to.</summary>
public sealed class DictionaryPickerMatch
{
    public string DictType { get; init; } = CollectiveDictionaryRepository.DictTypeUi;
    public string EntryKey { get; init; } = string.Empty;
    public string FriendlyLocation { get; init; } = string.Empty;
    public string EnglishText { get; init; } = string.Empty;
    public string CurrentText { get; init; } = string.Empty;
    public string MatchReason { get; init; } = string.Empty;
    public int Score { get; init; }
}

/// <summary>
/// Resolves on-screen text (UI Automation name / WinForms tag) or an Excel cell context back to the
/// Collective Dictionary entries that produced it, plus plain-English location / category labels.
/// </summary>
public static class LocalizationTextMatcher
{
    // =========================================================================
    // 1. CONSTANTS & CACHES
    // =========================================================================
    private const string UiTagPrefix = "ui::";
    private const string TooltipTagPrefix = "tooltips::";

    private const int ScoreDirectTag = 1000;
    private const int ScoreExactActive = 820;
    private const int ScoreExactEnglish = 800;
    private const int ScoreTemplateBase = 600;
    private const int ScoreSibling = 500;
    private const int ScoreSubstring = 200;
    private const int MaxSubstringMatches = 8;
    private const int MaxProximityMatches = 50;
    private const int MaxProximitySubstringCandidates = 3;

    private static readonly string[] RibbonRoleSuffixes = { ".label", ".labelOnline", ".labelOffline", ".screentip", ".supertip" };

    private static readonly Regex PlaceholderRegex = new(@"\{[0-9]+\}", RegexOptions.Compiled);
    private static readonly Regex WhitespaceRegex = new(@"\s+", RegexOptions.Compiled);

    /// <summary>Template text -> compiled regex (null when the template is too generic to match safely).</summary>
    private static readonly ConcurrentDictionary<string, Regex?> _templateCache = new(StringComparer.Ordinal);

    /// <summary>Per-call snapshot of effective + English dictionaries for both dict types.</summary>
    private sealed class DictSet
    {
        public Dictionary<string, string> UiActive = new(StringComparer.Ordinal);
        public Dictionary<string, string> UiEnglish = new(StringComparer.Ordinal);
        public Dictionary<string, string> TipActive = new(StringComparer.Ordinal);
        public Dictionary<string, string> TipEnglish = new(StringComparer.Ordinal);

        public Dictionary<string, string> Active(string dictType) => IsTooltip(dictType) ? TipActive : UiActive;
        public Dictionary<string, string> English(string dictType) => IsTooltip(dictType) ? TipEnglish : UiEnglish;

        public bool Contains(string dictType, string key) => Active(dictType).ContainsKey(key) || English(dictType).ContainsKey(key);

        /// <summary>Normalized (key, raw, normalized, hasPlaceholder) rows per source dictionary, built once per DictSet.</summary>
        private readonly Dictionary<Dictionary<string, string>, List<NormalizedEntry>> _normalized = new(ReferenceEqualityComparer.Instance);

        public List<NormalizedEntry> GetNormalized(Dictionary<string, string> source)
        {
            if (_normalized.TryGetValue(source, out var rows)) return rows;
            rows = new List<NormalizedEntry>(source.Count);
            foreach (var kv in source)
            {
                if (string.IsNullOrWhiteSpace(kv.Value)) continue;
                string norm = Normalize(kv.Value);
                if (norm.Length == 0) continue;
                bool hasPlaceholder = kv.Value.IndexOf('{') >= 0 && PlaceholderRegex.IsMatch(kv.Value);
                rows.Add(new NormalizedEntry(kv.Key, norm, hasPlaceholder));
            }
            _normalized[source] = rows;
            return rows;
        }
    }

    private readonly record struct NormalizedEntry(string Key, string Norm, bool HasPlaceholder);

    // =========================================================================
    // 2. SCREEN PICK MATCHING
    // =========================================================================
    /// <summary>
    /// Resolves a click plus its proximity samples in strict priority order: Excel cell, exact clicked element,
    /// then nearby elements by ascending distance. Deduplicated (first occurrence wins) and capped.
    /// </summary>
    public static List<DictionaryPickerMatch> MatchFromProximityPick(
        ScreenPickResult pick,
        CellGuideSnapshot? excelCell,
        string langCode,
        string? activeModuleName = null,
        CellGuideSnapshot? activeGuideSnapshot = null,
        string? activeSpotlightTipKey = null)
    {
        var ordered = new List<DictionaryPickerMatch>();
        if (pick == null) return ordered;

        var dicts = LoadDicts(langCode);
        var seen = new HashSet<(string, string)>();

        bool AddRange(IEnumerable<DictionaryPickerMatch> matches)
        {
            foreach (var m in matches)
            {
                if (ordered.Count >= MaxProximityMatches) return false;
                if (seen.Add((m.DictType.ToLowerInvariant(), m.EntryKey))) ordered.Add(m);
            }
            return ordered.Count < MaxProximityMatches;
        }

        // Tier 0: Sheet tab / Sheet Tooltip popup.
        if (!string.IsNullOrWhiteSpace(pick.SheetDescriptionKey))
        {
            AddSheetTooltipMatches(dicts, AddRange, pick.SheetTabName, pick.SheetDescriptionKey, pick.SheetBadgeKey);
            if (ordered.Count > 0) return ordered;
        }

        // Tier 1: Excel cell / header metadata. When it resolves anything, no pixel-nearby noise is added.
        if (excelCell != null)
        {
            AddRange(MatchFromExcelCellCore(dicts, excelCell));
            if (ordered.Count > 0) return ordered;
        }

        // Tier 1b: sheet tab picked via UIA text only (safety net when MSAA resolution did not fire).
        if (SheetTooltipCatalog.TryGet(pick.CapturedText, out var catalogSheet))
        {
            AddSheetTooltipMatches(dicts, AddRange, catalogSheet.SheetName, catalogSheet.DescriptionKey,
                catalogSheet.Mode == SheetMode.Input ? "sheet.badge.input" : "sheet.badge.readonly");
            if (ordered.Count > 0) return ordered;
        }

        // Tier 1c: Excel grid UIA fallback (no cell resolver, e.g. Dictionary opened from Portal).
        if (pick.IsExcelGridCell && ordered.Count == 0)
        {
            string? extracted = TryExtractExcelUiaCellText(pick.CapturedText);
            if (!string.IsNullOrWhiteSpace(extracted))
            {
                string tipType = CollectiveDictionaryRepository.DictTypeTooltips;
                string normCol = NormalizeKeyPart(extracted);
                if (normCol.Length > 0)
                {
                    var colMatches = new List<DictionaryPickerMatch>();
                    int[] scores = { 920, 900, 880 };
                    for (int i = 0; i < ColumnKinds.Length; i++)
                    {
                        string key = $"col.{normCol}.{ColumnKinds[i]}";
                        if (dicts.Contains(tipType, key))
                            colMatches.Add(BuildMatch(dicts, tipType, key, scores[i], "excel-header"));
                    }
                    if (normCol.Length >= 2)
                    {
                        var scoped = new Regex($@"^col\.[^.]+\.{Regex.Escape(normCol)}\.(?<kind>name|desc|source)$", RegexOptions.Compiled);
                        var scopedKeys = dicts.TipActive.Keys.Concat(dicts.TipEnglish.Keys)
                            .Distinct(StringComparer.Ordinal)
                            .Where(k => scoped.IsMatch(k))
                            .OrderBy(k => k, StringComparer.Ordinal)
                            .ToList();
                        int s = 870;
                        foreach (var k in scopedKeys)
                            colMatches.Add(BuildMatch(dicts, tipType, k, Math.Max(850, s--), "excel-header"));
                    }
                    AddRange(colMatches);
                }

                var results = new Dictionary<(string, string), DictionaryPickerMatch>();
                foreach (var m in MatchFromScreenPickCore(dicts, null, extracted, pick.HelpText, allowSubstringFallback: false))
                    AddOrUpgrade(results, m);
                ExpandContextualSiblings(results, dicts);
                AddRange(Rank(results.Values));
                if (ordered.Count > 0) return ordered;
            }
        }

        // Tier 2: exact clicked element (+ contextual siblings, Ribbon Group, active Cell Guide for its title bar).
        var exact = MatchExactContextual(dicts, pick.ControlTag, pick.CapturedText, pick.HelpText,
            allowSubstringFallback: true, activeModuleName, activeGuideSnapshot, activeSpotlightTipKey, out bool matchedRibbonGroup);
        if (!AddRange(exact)) return ordered;
        if (matchedRibbonGroup) return ordered; // never leak neighbouring Ribbon Groups

        // Tier 3: contextual WinForms container candidates, or (external / unmapped UI only) nearby candidates.
        var nearby = (pick.NearbyCandidates ?? new List<ScreenPickCandidate>())
            .OrderBy(c => c.DistancePx)
            .ToList();
        if (pick.IsInProcessWinForms || ordered.Count == 0)
        {
            var seenCandidates = new HashSet<(string, string, string)>();
            foreach (var cand in nearby)
            {
                var candId = ((cand.DirectTag ?? string.Empty).Trim().ToLowerInvariant(),
                              Normalize(cand.ElementName).ToLowerInvariant(),
                              Normalize(cand.ElementHelpText).ToLowerInvariant());
                if (!seenCandidates.Add(candId)) continue;

                var matches = MatchExactContextual(dicts, cand.DirectTag, cand.ElementName, cand.ElementHelpText,
                    allowSubstringFallback: false, activeModuleName, activeGuideSnapshot, activeSpotlightTipKey, out _);
                if (!AddRange(matches)) return ordered;
            }
        }

        // Last resort: substring fallback on the closest named neighbours.
        if (ordered.Count == 0)
        {
            foreach (var cand in nearby.Where(c => !string.IsNullOrWhiteSpace(c.ElementName)).Take(MaxProximitySubstringCandidates))
            {
                string norm = Normalize(cand.ElementName);
                if (norm.Length < 4) continue;
                var results = new Dictionary<(string, string), DictionaryPickerMatch>();
                RunSubstringFallback(results, dicts, norm);
                if (!AddRange(Rank(results.Values))) break;
            }
        }

        return ordered;
    }

    private static void AddSheetTooltipMatches(DictSet dicts, Func<IEnumerable<DictionaryPickerMatch>, bool> addRange,
        string? sheetName, string? descKey, string? badgeKey)
    {
        string tip = CollectiveDictionaryRepository.DictTypeTooltips;
        string sheetLoc = Loc.T("dict.loc.cellGuide")
            + (!string.IsNullOrWhiteSpace(sheetName) ? $" · {sheetName}" : "");
        if (!string.IsNullOrWhiteSpace(descKey) && dicts.Contains(tip, descKey))
            addRange(new[] { BuildMatch(dicts, tip, descKey, 950, "sheet-tooltip", sheetLoc) });
        if (!string.IsNullOrWhiteSpace(badgeKey) && dicts.Contains(tip, badgeKey))
            addRange(new[] { BuildMatch(dicts, tip, badgeKey, 920, "sheet-badge", sheetLoc) });
    }

    private static readonly Regex ExcelUiaCellRefRegex = new(@"^""?(?<text>.+?)""?\s+\$?[A-Z]{1,3}\$?[0-9]+$", RegexOptions.Compiled);

    /// <summary>Strips Excel UIA cell formatting (<c>"Project Code" A8</c> -> <c>Project Code</c>).</summary>
    private static string? TryExtractExcelUiaCellText(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        string text = raw.Trim();
        var m = ExcelUiaCellRefRegex.Match(text);
        if (m.Success) text = m.Groups["text"].Value.Trim();
        if (text.Length >= 2 && text[0] == '"' && text[^1] == '"') text = text[1..^1].Trim();
        return text.Length == 0 ? null : text;
    }

    /// <summary>
    /// Exact match for one element, then contextual expansion: key siblings, the whole Ribbon Group (clicked control
    /// first), and - for the "Cell Guide" title - the active cell's guide entries.
    /// </summary>
    private static List<DictionaryPickerMatch> MatchExactContextual(
        DictSet dicts,
        string? controlTag,
        string? primaryText,
        string? helpText,
        bool allowSubstringFallback,
        string? activeModuleName,
        CellGuideSnapshot? activeGuideSnapshot,
        string? activeSpotlightTipKey,
        out bool matchedRibbonGroup)
    {
        var results = new Dictionary<(string, string), DictionaryPickerMatch>();
        foreach (var m in MatchFromScreenPickCore(dicts, controlTag, primaryText, helpText, allowSubstringFallback))
            AddOrUpgrade(results, m);

        ExpandContextualSiblings(results, dicts);
        matchedRibbonGroup = ExpandRibbonGroups(results, dicts, activeModuleName);

        string tip = CollectiveDictionaryRepository.DictTypeTooltips;
        if (activeGuideSnapshot != null
            && results.TryGetValue((tip.ToLowerInvariant(), "guide.pane.title"), out var title))
        {
            int i = 0;
            foreach (var m in MatchFromExcelCellCore(dicts, activeGuideSnapshot))
            {
                AddOrUpgrade(results, Rescore(m, title.Score - 1 - i));
                i++;
            }
            if (!string.IsNullOrWhiteSpace(activeSpotlightTipKey) && dicts.Contains(tip, activeSpotlightTipKey))
                AddOrUpgrade(results, BuildMatch(dicts, tip, activeSpotlightTipKey, title.Score - 1 - i, "guide-tip"));
        }

        return Rank(results.Values);
    }

    private static DictionaryPickerMatch Rescore(DictionaryPickerMatch m, int score) => new()
    {
        DictType = m.DictType,
        EntryKey = m.EntryKey,
        FriendlyLocation = m.FriendlyLocation,
        EnglishText = m.EnglishText,
        CurrentText = m.CurrentText,
        MatchReason = m.MatchReason,
        Score = score
    };

    // =========================================================================
    // 2b. CONTEXTUAL SIBLINGS (name/desc/source, nature, module, note title/body)
    // =========================================================================
    private static readonly string[] ColumnKinds = { "name", "desc", "source" };
    private static readonly string[] NameDescKinds = { "name", "desc" };
    private static readonly string[] TitleBodyKinds = { "title", "body" };

    private static readonly Regex ColumnKeyRegex = new(@"^col\.(?<prefix>.+)\.(?<kind>name|desc|source)$", RegexOptions.Compiled);
    private static readonly Regex NatureKeyRegex = new(@"^guide\.nature\.(?<prefix>[^.]+)\.(?<kind>name|desc)$", RegexOptions.Compiled);
    private static readonly Regex ModuleKeyRegex = new(@"^module\.(?<prefix>[^.]+)\.(?<kind>name|desc)$", RegexOptions.Compiled);
    private static readonly Regex NoteKeyRegex = new(@"^note\.(?<prefix>.+)\.(?<kind>title|body)$", RegexOptions.Compiled);

    private static void ExpandContextualSiblings(Dictionary<(string, string), DictionaryPickerMatch> results, DictSet dicts)
    {
        string tip = CollectiveDictionaryRepository.DictTypeTooltips;
        string ui = CollectiveDictionaryRepository.DictTypeUi;

        foreach (var seed in results.Values.ToList())
        {
            bool seedIsTip = IsTooltip(seed.DictType);
            int next = 1;

            void AddSibling(string dictType, string key)
            {
                if (string.Equals(key, seed.EntryKey, StringComparison.Ordinal) && string.Equals(dictType, seed.DictType, StringComparison.OrdinalIgnoreCase)) return;
                if (!dicts.Contains(dictType, key)) return;
                AddOrUpgrade(results, BuildMatch(dicts, dictType, key, seed.Score - next, "sibling"));
                next++;
            }

            if (seedIsTip)
            {
                var col = ColumnKeyRegex.Match(seed.EntryKey);
                if (col.Success)
                {
                    string prefix = col.Groups["prefix"].Value;
                    foreach (string kind in ColumnKinds) AddSibling(tip, $"col.{prefix}.{kind}");

                    // Table-scoped key: fall back to the global column entries (col.<column>.<kind>).
                    int dot = prefix.IndexOf('.');
                    if (dot > 0)
                    {
                        string colPart = prefix.Substring(dot + 1);
                        foreach (string kind in ColumnKinds) AddSibling(tip, $"col.{colPart}.{kind}");
                    }
                    continue;
                }

                var nature = NatureKeyRegex.Match(seed.EntryKey);
                if (nature.Success)
                {
                    foreach (string kind in NameDescKinds) AddSibling(tip, $"guide.nature.{nature.Groups["prefix"].Value}.{kind}");
                    continue;
                }

                var note = NoteKeyRegex.Match(seed.EntryKey);
                if (note.Success)
                {
                    foreach (string kind in TitleBodyKinds) AddSibling(tip, $"note.{note.Groups["prefix"].Value}.{kind}");
                }
            }
            else
            {
                var module = ModuleKeyRegex.Match(seed.EntryKey);
                if (module.Success)
                {
                    foreach (string kind in NameDescKinds) AddSibling(ui, $"module.{module.Groups["prefix"].Value}.{kind}");
                }
            }
        }
    }

    // =========================================================================
    // 2c. RIBBON GROUP EXPANSION
    // =========================================================================
    private sealed record RibbonGroupDefinition(string Id, string? Module, string[] Keys);

    private static string[] Ctl(string baseKey) => new[] { baseKey + ".label", baseKey + ".screentip", baseKey + ".supertip" };

    private static string[] Flat(params object[] parts)
    {
        var list = new List<string>();
        foreach (object p in parts)
        {
            if (p is string s) list.Add(s);
            else if (p is string[] arr) list.AddRange(arr);
        }
        return list.ToArray();
    }

    private static RibbonGroupDefinition Persistence(string id, string module, string load, string save)
        => new(id, module, Flat(
            $"ribbon.{id}.label",
            "ribbon.load.label", $"ribbon.{load}.screentip", $"ribbon.{load}.supertip",
            "ribbon.save.label", $"ribbon.{save}.screentip", $"ribbon.{save}.supertip",
            "ribbon.validate.label", "ribbon.validate.screentip", "ribbon.validate.supertip"));

    private static readonly RibbonGroupDefinition[] RibbonGroupDefinitions =
    {
        new("grpServerStatus", null, Flat(
            "ribbon.status.group", "ribbon.status.groupOffline", "ribbon.status.modeOnline", "ribbon.status.modeOffline",
            "ribbon.status.sourceOffline", "ribbon.status.sourceDebug", "ribbon.status.sourceServer",
            "ribbon.status.pendingYes", "ribbon.status.pendingNone", "ribbon.status.localDraft",
            "ribbon.status.localDraftCount", "ribbon.status.draftCount",
            "ribbon.ping.labelOnline", "ribbon.ping.labelOffline", "ribbon.ping.screentip", "ribbon.ping.supertip")),
        Persistence("grpSchedulePersistence", "schedule", "btnLoadSchedule", "btnSaveSchedule"),
        Persistence("grpProjectPersistence", "project", "btnLoadProjects", "btnSaveProjects"),
        Persistence("grpStaffPersistence", "staff", "btnLoadStaff", "btnSaveStaff"),
        Persistence("grpVehiclePersistence", "vehicle", "btnLoadVehicles", "btnSaveVehicles"),
        new("grpRowDirection", null, Flat(
            "ribbon.rows.group", Ctl("ribbon.rows.insert"), Ctl("ribbon.rows.insertTop"), Ctl("ribbon.rows.trim"),
            Ctl("ribbon.rows.dedupe"), Ctl("ribbon.rows.delete"), Ctl("ribbon.rows.total"))),
        new("grpSupport", null, Flat(
            "ribbon.support.group", Ctl("ribbon.support.bug"), Ctl("ribbon.support.guide"),
            Ctl("ribbon.support.dictionary"), Ctl("language"))),
        new("grpThumbprintTerminal", null, Flat(
            "ribbon.custom.grpThumbprintTerminal.label", Ctl("ribbon.custom.btnPushStaffToTerminal"))),
        new("grpStaffTelegram", null, Flat(
            "ribbon.custom.grpStaffTelegram.label", Ctl("ribbon.custom.btnSendTelegramInvite"))),
        new("grpFuelImport", null, Flat(
            "ribbon.custom.grpFuelImport.label", Ctl("ribbon.custom.btnToggleFileTree"),
            Ctl("ribbon.custom.btnSortAndHealOdometers"))),
        new("grpProjectImport", null, Flat(
            "ribbon.custom.grpProjectImport.label", Ctl("ribbon.custom.btnToggleFileTree"),
            Ctl("ribbon.custom.btnProjectPortalSync"))),
        new("grpScheduleDay", null, Flat(
            "ribbon.custom.grpScheduleDay.label",
            "schedule.workingDay.date", "schedule.workingDay.day", "schedule.workingDay.today", "schedule.workingDay.yesterday",
            "schedule.workingDay.pastDays", "schedule.workingDay.tomorrow", "schedule.workingDay.upcomingDays",
            Ctl("ribbon.custom.btnPrevDay"), Ctl("ribbon.custom.btnToday"), Ctl("ribbon.custom.btnNextDay"))),
        new("grpScheduleBoard", null, Flat(
            "ribbon.custom.grpScheduleBoard.label", Ctl("ribbon.custom.btnPrintSchedule"),
            Ctl("ribbon.custom.btnStageStore"), Ctl("ribbon.custom.btnPushTelegramSchedule"))),
        new("grpScheduleFiles", null, Flat(
            "ribbon.custom.grpScheduleFiles.label", Ctl("ribbon.custom.schedule.btnToggleFileTree"), Ctl("ribbon.custom.btnCheckInSites")))
    };

    /// <summary>"Schedule Manager" -> "schedule"; empty when unknown.</summary>
    private static string NormalizeModuleId(string? moduleName)
    {
        string squashed = NormalizeKeyPart(moduleName);
        if (squashed.EndsWith("manager", StringComparison.Ordinal)) squashed = squashed[..^"manager".Length];
        return squashed is "schedule" or "project" or "staff" or "vehicle" ? squashed : string.Empty;
    }

    /// <summary>
    /// Adds every dictionary entry of the Ribbon Group(s) the exact matches belong to, in the group's own order,
    /// scored just below <see cref="ScoreSibling"/>. Ambiguous (shared Load/Save/Validate) keys resolve via the active module.
    /// </summary>
    private static bool ExpandRibbonGroups(Dictionary<(string, string), DictionaryPickerMatch> results, DictSet dicts, string? activeModuleName)
    {
        string ui = CollectiveDictionaryRepository.DictTypeUi;
        string module = NormalizeModuleId(activeModuleName);

        var seeds = results.Values
            .Where(m => string.Equals(m.DictType, ui, StringComparison.OrdinalIgnoreCase) && m.Score >= ScoreTemplateBase)
            .OrderByDescending(m => m.Score)
            .ToList();

        var groups = new List<RibbonGroupDefinition>();
        foreach (var seed in seeds)
        {
            var candidates = RibbonGroupDefinitions.Where(g => Array.IndexOf(g.Keys, seed.EntryKey) >= 0).ToList();
            RibbonGroupDefinition? chosen = candidates.Count switch
            {
                0 => null,
                1 => candidates[0],
                _ => module.Length == 0 ? null : candidates.FirstOrDefault(g => string.Equals(g.Module, module, StringComparison.Ordinal))
            };
            if (chosen != null && !groups.Contains(chosen)) groups.Add(chosen);
        }

        for (int gi = 0; gi < groups.Count; gi++)
        {
            string[] keys = groups[gi].Keys;
            for (int i = 0; i < keys.Length; i++)
            {
                if (!dicts.Contains(ui, keys[i])) continue;
                AddOrUpgrade(results, BuildMatch(dicts, ui, keys[i], Math.Max(1, ScoreSibling - 50 - gi * 100 - i), "ribbon-group"));
            }
        }
        return groups.Count > 0;
    }

    private static List<DictionaryPickerMatch> MatchFromScreenPickCore(
        DictSet dicts,
        string? controlTag,
        string? primaryText,
        string? helpText,
        bool allowSubstringFallback)
    {
        var results = new Dictionary<(string, string), DictionaryPickerMatch>();

        // Tier 1: direct WinForms tag ("ui::key" / "tooltips::key").
        if (TryParseTag(controlTag, out string tagType, out string tagKey) && dicts.Contains(tagType, tagKey))
        {
            AddOrUpgrade(results, BuildMatch(dicts, tagType, tagKey, ScoreDirectTag, "tag"));
        }

        string normPrimary = Normalize(primaryText);
        string normHelp = Normalize(helpText);
        var candidates = new List<string>(2);
        if (normPrimary.Length > 0) candidates.Add(normPrimary);
        if (normHelp.Length > 0 && !string.Equals(normHelp, normPrimary, StringComparison.OrdinalIgnoreCase)) candidates.Add(normHelp);

        if (candidates.Count > 0)
        {
            foreach (string dictType in new[] { CollectiveDictionaryRepository.DictTypeUi, CollectiveDictionaryRepository.DictTypeTooltips })
            {
                ScanExactAndTemplates(results, dicts, dictType, dicts.Active(dictType), candidates, isEnglish: false);
                if (!ReferenceEquals(dicts.Active(dictType), dicts.English(dictType)))
                    ScanExactAndTemplates(results, dicts, dictType, dicts.English(dictType), candidates, isEnglish: true);
            }
        }

        // Tier 4a: Ribbon sibling expansion (label <-> screentip <-> supertip).
        ExpandRibbonSiblings(results, dicts);

        // Tier 4b: safe substring fallback when nothing else matched.
        if (allowSubstringFallback && results.Count == 0 && normPrimary.Length >= 4)
        {
            RunSubstringFallback(results, dicts, normPrimary);
        }

        return Rank(results.Values);
    }

    private static void ScanExactAndTemplates(
        Dictionary<(string, string), DictionaryPickerMatch> results,
        DictSet dicts,
        string dictType,
        Dictionary<string, string> source,
        List<string> candidates,
        bool isEnglish)
    {
        foreach (var row in dicts.GetNormalized(source))
        {
            string normValue = row.Norm;
            bool hasPlaceholder = row.HasPlaceholder;

            foreach (string candidate in candidates)
            {
                // Tier 2: exact normalized match.
                if (string.Equals(normValue, candidate, StringComparison.OrdinalIgnoreCase))
                {
                    AddOrUpgrade(results, BuildMatch(dicts, dictType, row.Key,
                        isEnglish ? ScoreExactEnglish : ScoreExactActive, isEnglish ? "exact-en" : "exact"));
                    break;
                }

                // Tier 3: {0} placeholder template match.
                if (hasPlaceholder)
                {
                    var rx = GetTemplateRegex(normValue, out int literalChars);
                    if (rx != null && SafeIsMatch(rx, candidate))
                    {
                        int score = ScoreTemplateBase + Math.Min(150, literalChars) - (isEnglish ? 5 : 0);
                        AddOrUpgrade(results, BuildMatch(dicts, dictType, row.Key, score, "template"));
                        break;
                    }
                }
            }
        }
    }

    private static Regex? GetTemplateRegex(string normTemplate, out int literalChars)
    {
        literalChars = CountLiteralChars(normTemplate);
        int literal = literalChars;
        return _templateCache.GetOrAdd(normTemplate, t =>
        {
            if (literal < 3) return null;
            try
            {
                var sb = new StringBuilder("^");
                int last = 0;
                foreach (Match m in PlaceholderRegex.Matches(t))
                {
                    sb.Append(Regex.Escape(t.Substring(last, m.Index - last)));
                    sb.Append("(.+?)");
                    last = m.Index + m.Length;
                }
                sb.Append(Regex.Escape(t.Substring(last)));
                sb.Append('$');
                return new Regex(sb.ToString(), RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant,
                    TimeSpan.FromMilliseconds(50));
            }
            catch
            {
                return null;
            }
        });
    }

    private static bool SafeIsMatch(Regex rx, string input)
    {
        try { return rx.IsMatch(input); }
        catch (RegexMatchTimeoutException) { return false; }
    }

    private static int CountLiteralChars(string template)
    {
        string stripped = PlaceholderRegex.Replace(template, string.Empty);
        int count = 0;
        foreach (char ch in stripped)
            if (!char.IsWhiteSpace(ch)) count++;
        return count;
    }

    private static void ExpandRibbonSiblings(Dictionary<(string, string), DictionaryPickerMatch> results, DictSet dicts)
    {
        var seeds = results.Values
            .Where(m => string.Equals(m.DictType, CollectiveDictionaryRepository.DictTypeUi, StringComparison.OrdinalIgnoreCase))
            .ToList();

        foreach (var seed in seeds)
        {
            string? basePrefix = TryGetRibbonBasePrefix(seed.EntryKey);
            if (basePrefix == null) continue;

            foreach (string suffix in RibbonRoleSuffixes)
            {
                string siblingKey = basePrefix + suffix;
                if (string.Equals(siblingKey, seed.EntryKey, StringComparison.Ordinal)) continue;
                if (!dicts.Contains(CollectiveDictionaryRepository.DictTypeUi, siblingKey)) continue;

                var match = BuildMatch(dicts, CollectiveDictionaryRepository.DictTypeUi, siblingKey,
                    Math.Min(seed.Score - 1, ScoreSibling), "sibling");
                AddOrUpgrade(results, match);
            }
        }
    }

    private static string? TryGetRibbonBasePrefix(string key)
    {
        bool isRibbon = key.StartsWith("ribbon.", StringComparison.Ordinal);
        bool isLanguage = key.StartsWith("language.", StringComparison.Ordinal);
        if (!isRibbon && !isLanguage) return null;

        foreach (string suffix in RibbonRoleSuffixes)
        {
            if (key.EndsWith(suffix, StringComparison.Ordinal) && key.Length > suffix.Length)
                return key.Substring(0, key.Length - suffix.Length);
        }
        return null;
    }

    private static void RunSubstringFallback(Dictionary<(string, string), DictionaryPickerMatch> results, DictSet dicts, string normCaptured)
    {
        var hits = new List<DictionaryPickerMatch>();
        var seen = new HashSet<(string, string)>();

        void Scan(string dictType, Dictionary<string, string> source)
        {
            foreach (var kv in source)
            {
                if (seen.Contains((dictType, kv.Key))) continue;
                string normValue = Normalize(kv.Value);
                if (normValue.Length < 4) continue;

                bool hit = normValue.IndexOf(normCaptured, StringComparison.OrdinalIgnoreCase) >= 0
                        || normCaptured.IndexOf(normValue, StringComparison.OrdinalIgnoreCase) >= 0;
                if (!hit) continue;

                seen.Add((dictType, kv.Key));
                // Closer lengths rank higher.
                int diff = Math.Abs(normValue.Length - normCaptured.Length);
                int score = ScoreSubstring - Math.Min(150, diff);
                hits.Add(BuildMatch(dicts, dictType, kv.Key, score, "substring"));
            }
        }

        Scan(CollectiveDictionaryRepository.DictTypeUi, dicts.UiActive);
        Scan(CollectiveDictionaryRepository.DictTypeTooltips, dicts.TipActive);
        Scan(CollectiveDictionaryRepository.DictTypeUi, dicts.UiEnglish);
        Scan(CollectiveDictionaryRepository.DictTypeTooltips, dicts.TipEnglish);

        foreach (var m in hits.OrderByDescending(h => h.Score).Take(MaxSubstringMatches))
            AddOrUpgrade(results, m);
    }

    // =========================================================================
    // 3. EXCEL CELL MATCHING
    // =========================================================================
    private static List<DictionaryPickerMatch> MatchFromExcelCellCore(DictSet dicts, CellGuideSnapshot snap)
    {
        var results = new Dictionary<(string, string), DictionaryPickerMatch>();
        if (snap == null) return new List<DictionaryPickerMatch>();

        string tip = CollectiveDictionaryRepository.DictTypeTooltips;
        string normTable = NormalizeKeyPart(snap.TableName);
        string normCol = NormalizeKeyPart(snap.ColumnHeader);

        if (normCol.Length > 0)
        {
            string header = (snap.ColumnHeader ?? string.Empty).Trim();
            string nameKey = ResolveColumnKey(dicts, normTable, normCol, "name");
            if (dicts.Contains(tip, nameKey))
            {
                string loc = Loc.T("dict.picker.role.colName");
                if (header.Length > 0) loc = $"{loc} · {header}";
                AddOrUpgrade(results, BuildMatch(dicts, tip, nameKey, 920, "excel-col-name", loc));
            }

            string descKey = ResolveColumnKey(dicts, normTable, normCol, "desc");
            if (dicts.Contains(tip, descKey))
            {
                string loc = Loc.T("dict.picker.role.colDesc");
                if (header.Length > 0) loc = $"{loc} · {header}";
                AddOrUpgrade(results, BuildMatch(dicts, tip, descKey, 900, "excel-col-desc", loc));
            }

            string sourceKey = ResolveColumnKey(dicts, normTable, normCol, "source");
            if (dicts.Contains(tip, sourceKey))
            {
                string loc = Loc.T("dict.loc.cellGuide") + (header.Length > 0 ? $" · {header}" : "");
                AddOrUpgrade(results, BuildMatch(dicts, tip, sourceKey, 880, "excel-col-source", loc));
            }

            string cellGuideLoc = Loc.T("dict.loc.cellGuide") + (header.Length > 0 ? $" · {header}" : "");

            // Header hover tooltip (note.*) for this column.
            string noteLoc = Loc.T("dict.loc.columnTooltip") + (header.Length > 0 ? $" · {header}" : "");
            List<string> noteKeys = new();
            try { noteKeys = RuleRegistry.GetColumnTooltipKeys(snap.TableName, snap.ColumnHeader, snap.HasExcelFormula); }
            catch { }
            for (int i = 0; i < noteKeys.Count; i++)
            {
                if (dicts.Contains(tip, noteKeys[i]))
                    AddOrUpgrade(results, BuildMatch(dicts, tip, noteKeys[i], 840 - i, "excel-col-note", noteLoc));
            }

            // Zone banners / tips.
            var zoneKeys = snap.Zone switch
            {
                CellZone.Header => new[] { "guide.banner.header", "guide.tip.header.sort" },
                CellZone.Total => new[] { "guide.banner.total" },
                _ => Array.Empty<string>()
            };
            for (int i = 0; i < zoneKeys.Length; i++)
            {
                if (dicts.Contains(tip, zoneKeys[i]))
                    AddOrUpgrade(results, BuildMatch(dicts, tip, zoneKeys[i], 830 - i, "excel-zone", cellGuideLoc));
            }

            // Cell Guide card content for the column (header + data cells).
            if (snap.Zone == CellZone.Header || snap.Zone == CellZone.Data)
            {
                var guideKeys = BuildCellGuideKeys(dicts, snap, normTable, normCol);
                for (int i = 0; i < guideKeys.Count; i++)
                {
                    if (dicts.Contains(tip, guideKeys[i]))
                        AddOrUpgrade(results, BuildMatch(dicts, tip, guideKeys[i], Math.Max(710, 820 - i), "excel-cell-guide", cellGuideLoc));
                }
            }
        }

        if (snap.Zone == CellZone.OutsideTable && dicts.Contains(tip, "guide.banner.outside"))
            AddOrUpgrade(results, BuildMatch(dicts, tip, "guide.banner.outside", 830, "excel-zone"));

        if (snap.Zone is CellZone.Header or CellZone.Data or CellZone.OutsideTable or CellZone.Total)
        {
            string? spotlight = ResolveContextSpotlightKey(snap);
            if (spotlight != null && dicts.Contains(tip, spotlight))
                AddOrUpgrade(results, BuildMatch(dicts, tip, spotlight, 705, "excel-spotlight"));
        }

        if (normTable.Length > 0)
        {
            string tableKey = $"table.{normTable}.name";
            if (dicts.Contains(tip, tableKey))
            {
                AddOrUpgrade(results, BuildMatch(dicts, tip, tableKey, 700, "excel-table", Loc.T("dict.picker.role.tableName")));
            }
        }

        if (snap.TableNature.HasValue && snap.Zone != CellZone.OutsideTable && snap.Zone != CellZone.None)
        {
            string nature = snap.TableNature.Value == TableNature.Additive ? "additive" : "absolute";
            string[] natureKeys = { $"guide.nature.{nature}.name", $"guide.nature.{nature}.desc",
                                    snap.IsHistoryPreservingTable ? "guide.nature.history.desc" : string.Empty };
            for (int i = 0; i < natureKeys.Length; i++)
            {
                if (natureKeys[i].Length > 0 && dicts.Contains(tip, natureKeys[i]))
                    AddOrUpgrade(results, BuildMatch(dicts, tip, natureKeys[i], 680 - i, "excel-table-nature"));
            }
        }

        string normSheet = NormalizeKeyPart(snap.SheetName);
        if (normSheet.Length > 0)
        {
            string sheetKey = $"sheet.{normSheet}.desc";
            if (dicts.Contains(tip, sheetKey))
                AddOrUpgrade(results, BuildMatch(dicts, tip, sheetKey, 660, "excel-sheet"));
        }

        return Rank(results.Values);
    }

    /// <summary>Ordered Cell Guide keys (role, friendly guidance, badges, tips, default, format, example) for one column.</summary>
    private static List<string> BuildCellGuideKeys(DictSet dicts, CellGuideSnapshot s, string normTable, string normCol)
    {
        var keys = new List<string>();
        void Add(string? k)
        {
            if (k != null && !keys.Contains(k)) keys.Add(k);
        }

        // Role pill.
        if (s.IsStrictlyCalculated || s.IsReadOnly || s.HasExcelFormula) Add("guide.role.readonly");
        else if (s.IsRequired) Add("guide.role.required");
        else Add("guide.role.input");

        // Friendly guidance.
        bool isOutput = s.IsLocked || s.HasExcelFormula || s.SyncedFromSources.Count > 0;
        if (isOutput)
        {
            string sourceKey = ResolveColumnKey(dicts, normTable, normCol, "source");
            if (dicts.Contains(CollectiveDictionaryRepository.DictTypeTooltips, sourceKey))
            {
                Add(normCol is "staffid" or "staffname" ? "guide.friendly.howFilled" : "guide.friendly.howCalculated");
            }
            else
            {
                bool isCalculated = s.IsStrictlyCalculated || s.HasExcelFormula
                    || s.CalculatedFromSources.Count > 0 || s.RollupDescriptions.Count > 0;
                Add(isCalculated ? "guide.friendly.howCalculated" : "guide.friendly.howFilled");
                if (s.CalculatedFromSources.Count > 0) Add("guide.friendly.calcFrom");
                else if (s.RollupDescriptions.Count > 0) Add("guide.friendly.rollupFrom");
                else if (s.SyncedFromSources.Count > 0) Add("guide.friendly.syncedFrom");
                else if (!string.IsNullOrWhiteSpace(s.FormulaHint)) Add("guide.friendly.formula");
                else Add("guide.friendly.autoManaged");
            }
        }
        else
        {
            Add("guide.friendly.howToEnter");
            var enter = new List<string>(3);
            if (s.IsMultiSelect) enter.Add("guide.friendly.enter.multiselect");
            else if (s.HasDropdown) enter.Add("guide.friendly.enter.dropdown");
            else if (GuideTaskPaneControl.FormatExampleKey(s) != null) enter.Add("guide.friendly.enter.example");

            if (!string.IsNullOrWhiteSpace(s.DateMustBeGreaterThanHeader))
                enter.Add(s.DateMustBeGreaterThanAllowEqual ? "guide.friendly.enter.dateOnOrAfter" : "guide.friendly.enter.dateAfter");

            if (s.HasDefaultValue) enter.Add("guide.friendly.enter.autoDefault");
            else if (s.IsRequired) enter.Add("guide.friendly.enter.required");
            else if (s.HasRule) enter.Add("guide.friendly.enter.optional");

            if (enter.Count == 0) enter.Add("guide.friendly.enter.free");
            foreach (string k in enter.Take(3)) Add(k);

            if (s.AffectedColumns.Count > 0)
            {
                Add("guide.friendly.whatAffects");
                Add("guide.friendly.affects");
            }
        }

        // Badges.
        if (s.IsStrictlyCalculated || s.IsReadOnly) Add("guide.badge.readonly");
        else if (s.HasRule)
        {
            if (s.IsRequired) Add("guide.badge.required");
            else if (s.IsWarningOnly) Add("guide.badge.warning");
            else Add("guide.badge.optional");
        }
        if (!s.IsLocked && s.IsMultiSelect) Add("guide.badge.multiselect");
        else if (!s.IsLocked && s.HasDropdown) Add("guide.badge.dropdown");
        if (s.SyncedFromSources.Count > 0) Add("guide.badge.autosync");
        if (s.HasDefaultValue && !s.IsLocked) Add("guide.badge.default");
        if (s.IsDateColumn) Add("guide.badge.date");
        else if (s.IsNumericColumn) Add("guide.badge.number");

        // Field tips.
        if (s.IsStrictlyCalculated || s.IsReadOnly) Add("guide.tip.readonly");
        else if (s.HasRule)
        {
            if (s.IsRequired) Add("guide.tip.required");
            else if (s.IsWarningOnly) Add("guide.tip.warningOnly");
            else Add("guide.tip.optional");
        }
        if (!s.IsLocked && s.HasDropdown) Add("guide.tip.dropdown");
        if (!s.IsLocked && s.IsMultiSelect) Add("guide.tip.multiselect");
        if (s.SyncedFromSources.Count > 0) Add("guide.tip.syncTarget");
        if (s.SyncTargets.Count > 0) Add("guide.tip.syncSource");
        if (s.HasExcelFormula && !s.IsStrictlyCalculated) Add("guide.tip.excelFormula");
        if (!string.IsNullOrWhiteSpace(s.DateMustBeGreaterThanHeader))
            Add(s.DateMustBeGreaterThanAllowEqual ? "guide.tip.dateRuleEqual" : "guide.tip.dateRule");

        // Default, format, example.
        if (s.HasDefaultValue && !s.IsLocked)
        {
            Add(s.DefaultKind switch
            {
                DefaultKind.Literal => "guide.default.literal",
                DefaultKind.Today => "guide.default.today",
                DefaultKind.DateOffsetDays or DefaultKind.DateOffsetMonths => "guide.default.dateOffset",
                DefaultKind.AutoIncrement => "guide.default.autoIncrement",
                _ => "guide.default.generic"
            });
        }
        Add(GuideTaskPaneControl.FormatDescriptionKey(s));
        if (!s.IsLocked) Add(GuideTaskPaneControl.FormatExampleKey(s));
        return keys;
    }

    /// <summary>Mirror of <c>GuideTaskPaneControl.ResolveSpotlightTip</c>'s built-in contextual key for a snapshot (null when none).</summary>
    private static string? ResolveContextSpotlightKey(CellGuideSnapshot s)
    {
        string table = s.TableName ?? string.Empty;
        bool Is(string name) => string.Equals(table, name, StringComparison.OrdinalIgnoreCase);
        bool dateHeader = string.Equals(s.ColumnHeader, "Date", StringComparison.OrdinalIgnoreCase);

        if (Is("DailyAttendanceTable")) return "guide.spotlight.ctx.daily_attendance";
        if (Is("StaffSummaryTable")) return "guide.spotlight.ctx.staff_summary";
        if (Is("VehicleSummaryTable")) return "guide.spotlight.ctx.vehicle_summary";
        if (Is("ProjectSummaryTable")) return "guide.spotlight.ctx.project_summary";
        if (Is("ClaimSummaryTable")) return "guide.spotlight.ctx.claim_summary";
        if (Is("ClaimTypesTable")) return "guide.spotlight.ctx.claim_types";
        if (Is("AttendanceEntriesTable") && (s.Zone == CellZone.Data || (s.Zone == CellZone.Header && dateHeader)))
            return dateHeader ? "guide.spotlight.ctx.attendance_entries_filter" : "guide.spotlight.ctx.attendance_entries_add";
        if (s.Zone == CellZone.OutsideTable && (string.Equals(s.SheetName, "Daily Schedule", StringComparison.OrdinalIgnoreCase) ||
                                                    string.Equals(s.SheetName, "Duty Schedule", StringComparison.OrdinalIgnoreCase) ||
                                                    string.Equals(s.SheetName, "Project Schedule", StringComparison.OrdinalIgnoreCase)))
            return "guide.spotlight.ctx.schedule_board";
        if (s.Zone == CellZone.Total) return "guide.spotlight.gen.total_row_filter";
        if (s.Zone == CellZone.Header) return "guide.spotlight.gen.header_sort";
        if (s.Zone != CellZone.Data) return null;

        if (string.Equals(s.ColumnHeader, "Actual Project Cost", StringComparison.OrdinalIgnoreCase)
            && (Is("GeneralProjectsTable") || Is("InternalProjectsTable")))
            return "guide.spotlight.ctx.dynamic_cost";
        if ((Is("ClaimsOutTable") || Is("ClaimsInTable") || Is("StaffClaimsTable")) && (string.Equals(s.ColumnHeader, "Source", StringComparison.OrdinalIgnoreCase)
            || string.Equals(s.ColumnHeader, "Claim Files", StringComparison.OrdinalIgnoreCase)
            || string.Equals(s.ColumnHeader, "Receipt File", StringComparison.OrdinalIgnoreCase)))
            return "guide.spotlight.ctx.receipt_file";
        if ((Is("GeneralProjectsTable") || Is("InternalProjectsTable"))
            && (string.Equals(s.ColumnHeader, "Source", StringComparison.OrdinalIgnoreCase)
                || string.Equals(s.ColumnHeader, "Files", StringComparison.OrdinalIgnoreCase)))
            return "guide.spotlight.ctx.project_file_vault";
        if (s.IsMultiSelect && !s.IsLocked) return "guide.spotlight.ctx.multiselect";
        if (s.SyncedFromSources.Count > 0) return "guide.spotlight.ctx.autosync";
        if (s.HasDropdown && !s.IsLocked) return "guide.spotlight.gen.dropdown";
        if (s.HasDefaultValue && !s.IsLocked && string.IsNullOrEmpty(s.CurrentValuePreview)) return "guide.spotlight.gen.auto_defaults";
        if (s.IsHistoryPreservingTable) return "guide.spotlight.ctx.history";
        if (s.FormatKind is ColumnFormatKind.Currency or ColumnFormatKind.CurrencyPerHour or ColumnFormatKind.WageDynamic)
            return "guide.spotlight.gen.total_row";
        return null;
    }

    private static string ResolveColumnKey(DictSet dicts, string normTable, string normCol, string kind)
    {
        if (normTable.Length > 0)
        {
            string scoped = $"col.{normTable}.{normCol}.{kind}";
            if (dicts.Contains(CollectiveDictionaryRepository.DictTypeTooltips, scoped)) return scoped;
        }
        return $"col.{normCol}.{kind}";
    }

    // =========================================================================
    // 4. FRIENDLY LOCATION & CATEGORY LABELS
    // =========================================================================
    public static string GetFriendlyLocation(string dictType, string entryKey)
    {
        string key = entryKey ?? string.Empty;
        bool isRibbonLike = key.StartsWith("ribbon.", StringComparison.Ordinal) || key.StartsWith("language.", StringComparison.Ordinal);

        if (isRibbonLike && (key.EndsWith(".screentip", StringComparison.Ordinal) || key.EndsWith(".supertip", StringComparison.Ordinal)))
            return Loc.T("dict.loc.hoverTip");
        if (isRibbonLike)
            return Loc.T("dict.loc.ribbon");
        if (key.StartsWith("portal.", StringComparison.Ordinal) || key.StartsWith("module.", StringComparison.Ordinal))
            return Loc.T("dict.loc.portal");
        if (key.StartsWith("schedule.workingDay.", StringComparison.Ordinal))
            return Loc.T("dict.loc.ribbon");
        if (key.StartsWith("note.", StringComparison.Ordinal))
            return Loc.T("dict.loc.columnTooltip");
        if (key.StartsWith("sheet.", StringComparison.Ordinal))
            return Loc.T("dict.loc.cellGuide");
        if (key.StartsWith("guide.spotlight.", StringComparison.Ordinal))
            return Loc.T("dict.loc.dailyTip");
        if (key.StartsWith("guide.", StringComparison.Ordinal))
            return Loc.T("dict.loc.cellGuide");
        if (key.StartsWith("col.", StringComparison.Ordinal) || key.StartsWith("table.", StringComparison.Ordinal))
            return Loc.T("dict.loc.columnTooltip");
        if (key.StartsWith("dict.", StringComparison.Ordinal))
            return Loc.T("dict.loc.dictionary");
        return Loc.T("dict.loc.popup");
    }

    /// <summary>Returns one of <c>"buttons"</c>, <c>"tips"</c>, <c>"popups"</c>.</summary>
    public static string GetFriendlyCategory(string dictType, string entryKey)
    {
        if (IsTooltip(dictType)) return "tips";
        string key = entryKey ?? string.Empty;
        if (key.StartsWith("ribbon.", StringComparison.Ordinal)
            || key.StartsWith("portal.", StringComparison.Ordinal)
            || key.StartsWith("module.", StringComparison.Ordinal)
            || key.StartsWith("language.", StringComparison.Ordinal))
        {
            return "buttons";
        }
        return "popups";
    }

    public static string GetFriendlyCategoryLabel(string category) => category switch
    {
        "buttons" => Loc.T("dict.cat.buttons"),
        "tips" => Loc.T("dict.cat.tips"),
        "popups" => Loc.T("dict.cat.popups"),
        _ => Loc.T("dict.cat.all")
    };

    // =========================================================================
    // 5. HELPERS
    // =========================================================================
    /// <summary>Trims and collapses all whitespace / newlines to single spaces.</summary>
    public static string Normalize(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return string.Empty;
        return WhitespaceRegex.Replace(text.Trim(), " ");
    }

    private static bool IsTooltip(string dictType)
        => string.Equals(dictType, CollectiveDictionaryRepository.DictTypeTooltips, StringComparison.OrdinalIgnoreCase);

    private static bool TryParseTag(string? tag, out string dictType, out string entryKey)
    {
        dictType = string.Empty;
        entryKey = string.Empty;
        if (string.IsNullOrWhiteSpace(tag)) return false;

        if (tag.StartsWith(UiTagPrefix, StringComparison.OrdinalIgnoreCase))
        {
            dictType = CollectiveDictionaryRepository.DictTypeUi;
            entryKey = tag.Substring(UiTagPrefix.Length).Trim();
        }
        else if (tag.StartsWith(TooltipTagPrefix, StringComparison.OrdinalIgnoreCase))
        {
            dictType = CollectiveDictionaryRepository.DictTypeTooltips;
            entryKey = tag.Substring(TooltipTagPrefix.Length).Trim();
        }
        return entryKey.Length > 0;
    }

    private static DictSet LoadDicts(string langCode)
    {
        string lang = string.IsNullOrWhiteSpace(langCode) ? "en" : langCode;
        string ui = CollectiveDictionaryRepository.DictTypeUi;
        string tip = CollectiveDictionaryRepository.DictTypeTooltips;

        var set = new DictSet
        {
            UiEnglish = Loc.GetEffectiveDictionary(ui, "en"),
            TipEnglish = Loc.GetEffectiveDictionary(tip, "en")
        };
        bool isEnglish = string.Equals(lang, "en", StringComparison.OrdinalIgnoreCase);
        set.UiActive = isEnglish ? set.UiEnglish : Loc.GetEffectiveDictionary(ui, lang);
        set.TipActive = isEnglish ? set.TipEnglish : Loc.GetEffectiveDictionary(tip, lang);
        return set;
    }

    private static DictionaryPickerMatch BuildMatch(DictSet dicts, string dictType, string key, int score, string reason, string? friendlyLocation = null)
    {
        dicts.English(dictType).TryGetValue(key, out string? en);
        if (string.IsNullOrEmpty(en))
        {
            string baseEn = Loc.GetBaseEntry(dictType, "en", key);
            if (!string.IsNullOrEmpty(baseEn)) en = baseEn;
        }
        dicts.Active(dictType).TryGetValue(key, out string? current);

        string location = friendlyLocation ?? GetFriendlyLocation(dictType, key);
        string? role = GetRibbonRoleLabel(dictType, key);
        if (friendlyLocation == null && role != null) location = $"{location} · {role}";

        return new DictionaryPickerMatch
        {
            DictType = dictType,
            EntryKey = key,
            EnglishText = en ?? string.Empty,
            CurrentText = current ?? en ?? string.Empty,
            FriendlyLocation = location,
            MatchReason = reason,
            Score = score
        };
    }

    private static string? GetRibbonRoleLabel(string dictType, string key)
    {
        if (IsTooltip(dictType) || TryGetRibbonBasePrefix(key) == null) return null;
        if (key.EndsWith(".screentip", StringComparison.Ordinal)) return Loc.T("dict.picker.role.screentip");
        if (key.EndsWith(".supertip", StringComparison.Ordinal)) return Loc.T("dict.picker.role.supertip");
        return Loc.T("dict.picker.role.label");
    }

    private static void AddOrUpgrade(Dictionary<(string, string), DictionaryPickerMatch> results, DictionaryPickerMatch match)
    {
        var id = (match.DictType.ToLowerInvariant(), match.EntryKey);
        if (!results.TryGetValue(id, out var existing) || existing.Score < match.Score)
            results[id] = match;
    }

    private static List<DictionaryPickerMatch> Rank(IEnumerable<DictionaryPickerMatch> matches)
        => matches
            .OrderByDescending(m => m.Score)
            .ThenBy(m => m.DictType, StringComparer.Ordinal)
            .ThenBy(m => m.EntryKey, StringComparer.Ordinal)
            .ToList();

    /// <summary>Mirror of <c>Loc.NormalizeKeyPart</c>: lower-case ASCII letters and digits only ("Staff ID" -> "staffid").</summary>
    private static string NormalizeKeyPart(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var sb = new StringBuilder(raw.Length);
        foreach (char ch in raw)
        {
            if ((ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9')) sb.Append(ch);
            else if (ch >= 'A' && ch <= 'Z') sb.Append(char.ToLowerInvariant(ch));
        }
        return sb.ToString();
    }
}
