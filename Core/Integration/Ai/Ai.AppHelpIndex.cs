namespace SKSB_App.Core.Integration.Ai;

using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Guide;

/// <summary>
/// Fast, Excel-free local help search over the live Workflow Guides and the live (localized + Collective Dictionary)
/// tooltip / UI dictionaries. Backs the AI <c>search_app_help</c> tool so answers always come from the current Help.
/// </summary>
public static class AiAppHelpIndex
{
    private const int MaxResultChars = 3500;
    private const int MaxSnippetChars = 400;

    private static readonly string[] _managers = { "project", "schedule", "staff", "vehicle", "claim", "inventory", "portal" };
    private static readonly string[] _managerWords = { "schedule", "project", "staff", "vehicle", "claim", "inventory" };

    private static readonly HashSet<string> _stopWords = new(StringComparer.Ordinal)
    {
        "a", "an", "the", "to", "of", "in", "on", "for", "and", "or", "is", "are", "do", "does", "how", "what", "where",
        "when", "can", "i", "my", "me", "we", "it", "this", "that", "with", "use", "using"
    };

    private static readonly JsonSerializerOptions _json = new()
    {
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.Never
    };

    private static readonly Regex _tokenRx = new(@"[\p{L}\p{N}]+", RegexOptions.Compiled);

    private static readonly string[] _tipSkipPrefixes =
    {
        "guide.banner.", "guide.badge.", "guide.label.", "guide.format.", "guide.example.", "guide.quicktips.",
        "guide.pane.title", "guide.spotlight.header", "guide.spotlight.next", "guide.spotlight.hide", "guide.spotlight.show"
    };

    private static readonly string[] _tipIncludePrefixes =
    {
        "col.", "guide.spotlight.mgr.", "guide.spotlight.gen.", "guide.spotlight.custom.", "guide.quick.", "guide.nature.",
        "guide.tip.", "guide.default.", "note.", "sheet.", "table."
    };

    private static readonly string[] _uiSkipPrefixes =
    {
        "common.", "loading.", "tableMapper.", "startup.", "save.overlay.", "saveNotify.", "auth.", "netDiag.", "update.",
        "exitConflict.", "validation.", "valPane.", "dict.", "bugReport.", "comments.", "notifications.", "sortDialog.",
        "import.", "staff.import.", "schedule.drafts.", "sheet.status."
    };

    private static readonly string[] _uiIncludePrefixes = { "module.", "ribbon.", "report.ribbon.", "portal.", "aiSearch." };

    private static readonly string[] _titleSuffixes = { "name", "title", "label" };
    private static readonly string[] _textSuffixes = { "desc", "defaultBody", "body", "screentip", "supertip", "source" };

    private sealed record Entry(string Kind, string Key, string Title, string Text, string? Manager, string Alt);

    private sealed class Group
    {
        public string? Title;
        public readonly SortedDictionary<int, string> Text = new();
        public readonly StringBuilder Alt = new();
        public string Kind = "help";
    }

    // =========================================================================
    // PUBLIC API
    // =========================================================================
    public static string Search(string query, string? manager = null, int maxResults = 10)
    {
        maxResults = Math.Clamp(maxResults, 1, 20);
        string? mgr = NormalizeManager(manager);
        string phrase = (query ?? string.Empty).Trim().ToLowerInvariant();
        var tokens = Tokenize(phrase);
        bool generic = tokens.Count == 0;

        var entries = new List<Entry>(2048);
        AddWorkflowEntries(entries);
        AddDictionaryEntries(entries, CollectiveDictionaryRepository.DictTypeTooltips, _tipIncludePrefixes, _tipSkipPrefixes);
        AddDictionaryEntries(entries, CollectiveDictionaryRepository.DictTypeUi, _uiIncludePrefixes, _uiSkipPrefixes);

        var scored = new List<(Entry E, int Score)>();
        foreach (var e in entries)
        {
            int s = generic ? GenericScore(e, mgr) : MatchScore(e, phrase, tokens, mgr);
            if (s > 0) scored.Add((e, s));
        }
        scored.Sort((a, b) =>
        {
            int c = b.Score.CompareTo(a.Score);
            return c != 0 ? c : string.CompareOrdinal(a.E.Key, b.E.Key);
        });

        return BuildJson(scored.Select(x => x.E).Take(maxResults), mgr);
    }

    // =========================================================================
    // INDEX BUILD
    // =========================================================================
    private static void AddWorkflowEntries(List<Entry> entries)
    {
        foreach (var (key, spec) in WorkflowGuideCatalog.All)
        {
            string mgr = key.ToLowerInvariant();
            entries.Add(new Entry("workflow_overview", $"workflow.{mgr}.overview", spec.WindowTitle, spec.Subtitle, mgr, string.Empty));
            for (int i = 0; i < spec.Steps.Count; i++)
                entries.Add(new Entry("workflow_step", $"workflow.{mgr}.step{i + 1}", spec.Steps[i].Title, spec.Steps[i].Body, mgr, string.Empty));
            if (spec.Rules == null) continue;
            for (int i = 0; i < spec.Rules.Count; i++)
                entries.Add(new Entry("workflow_rule", $"workflow.{mgr}.rule{i + 1}", spec.Rules[i].Title, spec.Rules[i].Body, mgr, string.Empty));
        }
    }

    private static void AddDictionaryEntries(List<Entry> entries, string dictType, string[] include, string[] skip)
    {
        var active = Loc.GetAllResolvedEntries(dictType);
        var english = Loc.GetEnglishFallbackEntries(dictType);
        bool isTip = dictType == CollectiveDictionaryRepository.DictTypeTooltips;
        var groups = new Dictionary<string, Group>(StringComparer.Ordinal);

        foreach (var (key, value) in active)
        {
            if (string.IsNullOrWhiteSpace(value) || !StartsWithAny(key, include) || StartsWithAny(key, skip)) continue;
            english.TryGetValue(key, out string? en);
            string? alt = string.Equals(en, value, StringComparison.Ordinal) ? null : en;

            bool grouped = key.StartsWith("col.", StringComparison.Ordinal) || key.StartsWith("note.", StringComparison.Ordinal)
                || key.StartsWith("sheet.", StringComparison.Ordinal) || key.StartsWith("table.", StringComparison.Ordinal)
                || key.StartsWith("module.", StringComparison.Ordinal) || key.StartsWith("ribbon.", StringComparison.Ordinal)
                || key.StartsWith("report.ribbon.", StringComparison.Ordinal);
            int dot = key.LastIndexOf('.');
            string last = dot >= 0 ? key[(dot + 1)..] : key;
            bool titleSfx = Array.Exists(_titleSuffixes, s => s == last);
            int textIdx = Array.IndexOf(_textSuffixes, last);

            if (grouped && dot > 0 && (titleSfx || textIdx >= 0))
            {
                string stem = key[..dot];
                if (!groups.TryGetValue(stem, out var g))
                    groups[stem] = g = new Group { Kind = KindFor(stem) };
                // "ribbon.x.label" is the display title; module/col/table "name" likewise. Prefer name over label.
                if (titleSfx && (g.Title == null || last == "name" || last == "title")) g.Title = value;
                else if (titleSfx) { }
                else g.Text[textIdx] = value;
                if (alt != null) g.Alt.Append(' ').Append(alt);
                continue;
            }

            if (grouped && (key.StartsWith("ribbon.", StringComparison.Ordinal) || key.StartsWith("module.", StringComparison.Ordinal)
                || key.StartsWith("report.ribbon.", StringComparison.Ordinal)))
            {
                // Only keep titled ribbon/module entries (label/screentip/supertip/name/desc); skip other chrome keys.
                if (!key.StartsWith("report.ribbon.", StringComparison.Ordinal)) continue;
            }

            if (!isTip && key.StartsWith("portal.", StringComparison.Ordinal) && !IsUsefulPortalKey(key, value)) continue;

            entries.Add(new Entry(KindFor(key), key, Humanize(last), value, InferManager(key), alt ?? string.Empty));
        }

        foreach (var (stem, g) in groups)
        {
            string text = string.Join(" ", g.Text.Values);
            string title = g.Title ?? Humanize(stem[(stem.LastIndexOf('.') + 1)..]);
            if (text.Length == 0) text = title;
            if (text.Length == 0) continue;
            entries.Add(new Entry(g.Kind, stem, title, text, InferManager(stem), g.Alt.ToString()));
        }
    }

    private static bool IsUsefulPortalKey(string key, string value)
    {
        if (value.Contains('{')) return false;
        string k = key.ToLowerInvariant();
        return !(k.Contains("tray") || k.EndsWith(".title", StringComparison.Ordinal) || k.Contains("windowtitle"));
    }

    private static string KindFor(string key)
    {
        if (key.StartsWith("col.", StringComparison.Ordinal)) return "column";
        if (key.StartsWith("guide.spotlight.", StringComparison.Ordinal)) return "tip";
        if (key.StartsWith("guide.", StringComparison.Ordinal)) return "guide";
        if (key.StartsWith("note.", StringComparison.Ordinal)) return "note";
        if (key.StartsWith("sheet.", StringComparison.Ordinal)) return "sheet";
        if (key.StartsWith("table.", StringComparison.Ordinal)) return "table";
        if (key.StartsWith("ribbon.", StringComparison.Ordinal) || key.StartsWith("report.ribbon.", StringComparison.Ordinal)) return "ribbon";
        if (key.StartsWith("module.", StringComparison.Ordinal)) return "module";
        return "feature";
    }

    private static string? InferManager(string key)
    {
        const string mgrPrefix = "guide.spotlight.mgr.";
        if (key.StartsWith(mgrPrefix, StringComparison.Ordinal))
        {
            string rest = key[mgrPrefix.Length..];
            int d = rest.IndexOf('.');
            return NormalizeManager(d > 0 ? rest[..d] : rest);
        }
        if (key.StartsWith("portal.", StringComparison.Ordinal) || key.StartsWith("aiSearch.", StringComparison.Ordinal)
            || key.StartsWith("guide.spotlight.gen.portal_", StringComparison.Ordinal)
            || key.StartsWith("guide.spotlight.gen.dictionary", StringComparison.Ordinal))
            return "portal";
        if (key.StartsWith("guide.", StringComparison.Ordinal)) return null;
        string lower = key.ToLowerInvariant();
        foreach (string w in _managerWords)
            if (lower.Contains(w, StringComparison.Ordinal)) return w;
        return null;
    }

    // =========================================================================
    // SCORING
    // =========================================================================
    private static int GenericScore(Entry e, string? mgr)
    {
        if (mgr != null)
        {
            if (e.Manager != mgr) return 0;
            int idx = 0;
            int.TryParse(new string(e.Key.Where(char.IsDigit).ToArray()), out idx);
            return e.Kind switch
            {
                "workflow_overview" => 1000,
                "workflow_step" => 900 - idx,
                "workflow_rule" => 500 - idx,
                "module" => 300,
                "tip" => 100,
                _ => 10
            };
        }
        return e.Kind == "workflow_overview" ? 100 : 0;
    }

    private static int MatchScore(Entry e, string phrase, List<string> tokens, string? mgr)
    {
        string title = e.Title.ToLowerInvariant();
        string text = e.Text.ToLowerInvariant();
        string key = e.Key.ToLowerInvariant();
        string alt = e.Alt.ToLowerInvariant();

        int score = 0;
        if (phrase.Length >= 3)
        {
            if (title.Contains(phrase, StringComparison.Ordinal)) score += 30;
            if (text.Contains(phrase, StringComparison.Ordinal)) score += 15;
            if (key.Contains(phrase, StringComparison.Ordinal)) score += 10;
            if (alt.Length > 0 && alt.Contains(phrase, StringComparison.Ordinal)) score += 8;
        }
        foreach (string t in tokens)
        {
            if (title.Contains(t, StringComparison.Ordinal)) score += 10;
            else if (key.Contains(t, StringComparison.Ordinal)) score += 6;
            else if (text.Contains(t, StringComparison.Ordinal)) score += 3;
            else if (alt.Length > 0 && alt.Contains(t, StringComparison.Ordinal)) score += 2;
        }
        if (score == 0) return 0;

        if (mgr != null)
        {
            if (e.Manager == mgr) score += 20;
            else if (e.Manager != null) score -= 5;
        }
        return Math.Max(score, 1);
    }

    private static List<string> Tokenize(string lower)
    {
        var list = new List<string>();
        foreach (Match m in _tokenRx.Matches(lower))
        {
            string t = m.Value;
            if (_stopWords.Contains(t) || (t.Length < 2 && !char.IsDigit(t[0]))) continue;
            if (!list.Contains(t)) list.Add(t);
        }
        return list;
    }

    // =========================================================================
    // JSON OUTPUT
    // =========================================================================
    private static string BuildJson(IEnumerable<Entry> top, string? mgr)
    {
        string header = "{\"language\":" + JsonSerializer.Serialize(Loc.CurrentCode, _json)
            + ",\"manager\":" + (mgr == null ? "null" : JsonSerializer.Serialize(mgr, _json)) + ",\"matches\":[";
        const string footer = "]}";

        var sb = new StringBuilder(header);
        int count = 0;
        foreach (var e in top)
        {
            string title = Trunc(e.Title, 120);
            string text = Trunc(e.Text, MaxSnippetChars);
            string item = SerializeItem(e, title, text);
            int sep = count == 0 ? 0 : 1;

            if (count == 0)
            {
                // The first item must always fit: shrink its snippet (then title) until it does.
                int budget = MaxResultChars - header.Length - footer.Length;
                while (item.Length > budget && (text.Length > 0 || title.Length > 8))
                {
                    if (text.Length > 0) text = text.Length <= 20 ? string.Empty : Trunc(text, text.Length / 2);
                    else title = Trunc(title, title.Length / 2);
                    item = SerializeItem(e, title, text);
                }
            }
            else if (sb.Length + sep + item.Length + footer.Length > MaxResultChars) break;

            if (sep == 1) sb.Append(',');
            sb.Append(item);
            count++;
        }
        sb.Append(footer);
        return sb.ToString();
    }

    private static string SerializeItem(Entry e, string title, string text)
        => JsonSerializer.Serialize(new { kind = e.Kind, key = e.Key, title, text }, _json);

    private static string Trunc(string s, int max)
    {
        if (s.Length <= max) return s;
        int cut = Math.Max(0, max - 1);
        if (cut > 0 && char.IsHighSurrogate(s[cut - 1])) cut--;
        return s[..cut].TrimEnd() + "…";
    }

    // =========================================================================
    // HELPERS
    // =========================================================================
    private static string? NormalizeManager(string? manager)
    {
        string m = (manager ?? string.Empty).Trim().ToLowerInvariant().Replace(" ", string.Empty);
        if (m.EndsWith("manager", StringComparison.Ordinal)) m = m[..^"manager".Length];
        return Array.IndexOf(_managers, m) >= 0 ? m : null;
    }

    private static bool StartsWithAny(string key, string[] prefixes)
    {
        foreach (string p in prefixes)
            if (key.StartsWith(p, StringComparison.Ordinal)) return true;
        return false;
    }

    private static string Humanize(string segment)
        => segment.Replace('_', ' ').Replace('-', ' ');
}
