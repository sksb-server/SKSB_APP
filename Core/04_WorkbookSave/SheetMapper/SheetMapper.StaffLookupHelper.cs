namespace SKSB_App.Core.WorkbookSave.SheetMapper;

using System.Text.RegularExpressions;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookSave.Storage;

/// <summary>
/// Cross-domain staff resolution: lets any Manager module turn a free-text name (driver on a fuel
/// statement, worker on a schedule) into a StaffID using the cached <see cref="StaffRecord"/> directory.
/// FullName (<c>StaffName</c>) is authoritative for matching; ShortName is display-only and used solely as a
/// non-overwriting exact-match fallback for legacy sheet/DB tokens.
/// </summary>
public static class StaffLookupHelper
{
    private static readonly Regex WhitespaceRegex = new(@"\s+", RegexOptions.Compiled);

    private static readonly char[] TokenSeparators = { ' ', '/', '-', '.', ',', '(', ')' };

    /// <summary>Common Malaysian honorific / connector words that never identify a person on their own.</summary>
    private static readonly HashSet<string> NameStopWords = new(StringComparer.OrdinalIgnoreCase)
    {
        "BIN", "BINTI", "BT", "B", "MOHD", "MUHAMMAD", "MOHAMAD", "MOHAMMAD", "MD", "ABD", "ABDUL",
        "NOR", "NUR", "SITI", "WAN", "NIK", "CHE", "SYED", "A/L", "A/P", "ANAK", "S/O", "D/O",
        "HJ", "HAJI", "HJH", "HAJAH"
    };

    /// <summary>Trims and collapses internal whitespace so names compare reliably.</summary>
    public static string NormalizeName(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return string.Empty;
        return WhitespaceRegex.Replace(name.Trim(), " ");
    }

    /// <summary>
    /// Loads the staff directory: from PostgreSQL in Online Mode (never mixed with the snapshot), from the local
    /// offline snapshot only in Offline Mode.
    /// </summary>
    public static List<StaffRecord> LoadCachedStaff() =>
        ServerSyncHelper.LookupFromServerOrSnapshot("StaffLookupHelper", "staff_master",
            db => db.Query<dynamic>("SELECT staff_id, staff_name, short_name, nickname FROM staff_master ORDER BY staff_id;")
                .Select(r => new StaffRecord
                {
                    StaffID = Convert.ToInt64(r.staff_id),
                    StaffDetails = new StaffDetails
                    {
                        StaffName = (string?)(r.staff_name ?? string.Empty) ?? string.Empty,
                        StaffShortName = (string?)(r.short_name ?? string.Empty) ?? string.Empty,
                        Nickname = (string?)(r.nickname ?? string.Empty) ?? string.Empty
                    }
                })
                .ToList(),
            () => OfflineSnapshot.Load<List<StaffRecord>>() ?? new List<StaffRecord>());

    /// <summary>
    /// Builds the exact-match index (normalised FullName / ShortName -> StaffID).
    /// FullName is authoritative and indexed first; ShortName is only added when the key is still free
    /// (legacy sheet compatibility) and never overwrites a FullName.
    /// </summary>
    public static Dictionary<string, long> BuildExactNameMap(IEnumerable<StaffRecord> staffList)
    {
        var map = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        var list = staffList.Where(s => s.StaffID > 0).ToList();

        foreach (var s in list)
        {
            string fn = NormalizeName(s.StaffDetails?.StaffName);
            if (!string.IsNullOrEmpty(fn)) map[fn] = s.StaffID;
        }

        foreach (var s in list)
        {
            string sn = NormalizeName(s.StaffDetails?.StaffShortName);
            if (!string.IsNullOrEmpty(sn)) map.TryAdd(sn, s.StaffID);
        }
        return map;
    }

    /// <summary>
    /// Resolves a name to a StaffID using FullName-first multi-tier matching:
    /// 1a. Exact match on FullName
    /// 1b. Exact match in <paramref name="staffExactMap"/> (unique ShortName fallback for legacy sheets)
    /// 2.  Whole-word token match against FullName only (ambiguous ties return 0)
    /// 3.  Single distinctive token (>= 4 chars, not a stop-word) owned by exactly one staff FullName
    /// Returns 0 when no unambiguous match is found.
    /// </summary>
    public static long ResolveStaffId(
        string? name,
        IReadOnlyDictionary<string, long> staffExactMap,
        IEnumerable<StaffRecord> staffList)
    {
        string clean = NormalizeName(name);
        if (string.IsNullOrWhiteSpace(clean)) return 0;

        var candidates = staffList
            .Where(s => s.StaffID > 0)
            .Select(s => (Id: s.StaffID, FullName: NormalizeName(s.StaffDetails?.StaffName)))
            .Where(c => c.FullName.Length > 0)
            .ToList();

        // Tier 1a: Exact FullName match (first wins if duplicates share the same FullName)
        foreach (var c in candidates)
            if (c.FullName.Equals(clean, StringComparison.OrdinalIgnoreCase))
                return c.Id;

        // Tier 1b: Exact map (FullName-authoritative, ShortName fallback)
        if (staffExactMap.TryGetValue(clean, out long exactId))
            return exactId;

        // Tier 2: Whole-word token match against FullName only
        var nameTokens = Tokenize(clean);
        if (nameTokens.Length == 0) return 0;
        var nameDistinct = DistinctiveOrAll(nameTokens);

        int bestOverlap = 0;
        var bestIds = new HashSet<long>();

        foreach (var c in candidates)
        {
            var candTokens = Tokenize(c.FullName);
            if (candTokens.Length == 0) continue;
            var candDistinct = DistinctiveOrAll(candTokens);

            bool nameInCandidate = nameDistinct.All(nt => candTokens.Contains(nt, StringComparer.OrdinalIgnoreCase));
            bool candidateInName = candDistinct.All(ct => nameTokens.Contains(ct, StringComparer.OrdinalIgnoreCase));
            if (!nameInCandidate && !candidateInName) continue;

            int overlap = nameTokens
                .Where(nt => !NameStopWords.Contains(nt))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Count(nt => candTokens.Contains(nt, StringComparer.OrdinalIgnoreCase));
            if (overlap <= 0) continue;

            if (overlap > bestOverlap)
            {
                bestOverlap = overlap;
                bestIds.Clear();
                bestIds.Add(c.Id);
            }
            else if (overlap == bestOverlap)
            {
                bestIds.Add(c.Id);
            }
        }

        if (bestIds.Count == 1) return bestIds.First();
        if (bestIds.Count > 1) return 0; // ambiguous tie

        // Tier 3: Single distinctive token owned by exactly one FullName
        if (nameTokens.Length == 1)
        {
            string token = nameTokens[0];
            if (token.Length >= 4 && !NameStopWords.Contains(token))
            {
                var owners = candidates
                    .Where(c => Tokenize(c.FullName).Contains(token, StringComparer.OrdinalIgnoreCase))
                    .Select(c => c.Id)
                    .Distinct()
                    .ToList();
                if (owners.Count == 1) return owners[0];
            }
        }

        return 0;
    }

    private static string[] Tokenize(string value) =>
        value.Split(TokenSeparators, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

    private static string[] DistinctiveOrAll(string[] tokens)
    {
        var distinct = tokens.Where(t => !NameStopWords.Contains(t)).ToArray();
        return distinct.Length > 0 ? distinct : tokens;
    }

    // ==========================================================================================
    // FREE-TEXT FULLNAME MATCHER (ERP descriptions)
    // ==========================================================================================

    /// <summary>
    /// Builds a matcher that finds a staff member inside free text (e.g. ERP line descriptions) strictly by
    /// FullName: first the whole normalised FullName, then any distinctive token owned by exactly one staff.
    /// </summary>
    public static FullNameTextMatcher BuildFullNameTextMatcher(IEnumerable<(long StaffId, string FullName)> staffList)
    {
        var entries = staffList
            .Where(s => s.StaffId > 0)
            .Select(s => (s.StaffId, FullName: NormalizeName(s.FullName)))
            .Where(s => s.FullName.Length > 0)
            .ToList();

        // Priority 1: whole FullName, unique across StaffIDs
        var fullNames = entries
            .Where(e => e.FullName.Length >= 3)
            .GroupBy(e => e.FullName, StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Select(e => e.StaffId).Distinct().Count() == 1)
            .Select(g => (Token: g.Key, StaffId: g.First().StaffId))
            .OrderByDescending(t => t.Token.Length)
            .ToList();

        // Priority 2: distinctive single tokens owned by exactly one StaffID
        var tokens = entries
            .SelectMany(e => Tokenize(e.FullName)
                .Where(t => t.Length >= 4 && !NameStopWords.Contains(t) && t.All(char.IsLetterOrDigit))
                .Select(t => (Token: t, e.StaffId)))
            .GroupBy(t => t.Token, StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Select(t => t.StaffId).Distinct().Count() == 1)
            .Select(g => (Token: g.Key, StaffId: g.First().StaffId))
            .OrderByDescending(t => t.Token.Length)
            .ToList();

        return new FullNameTextMatcher(fullNames, tokens);
    }

    /// <summary>Precomputed FullName / distinctive-token index for free-text staff matching.</summary>
    public sealed class FullNameTextMatcher
    {
        private readonly List<(string Token, long StaffId)> _fullNames;
        private readonly List<(string Token, long StaffId)> _tokens;

        internal FullNameTextMatcher(List<(string Token, long StaffId)> fullNames, List<(string Token, long StaffId)> tokens)
        {
            _fullNames = fullNames;
            _tokens = tokens;
        }

        /// <summary>Returns the matched StaffID, or 0 when no unambiguous FullName evidence is found.</summary>
        public long MatchInText(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return 0;
            string haystack = NormalizeName(text);

            foreach (var (token, id) in _fullNames)
                if (ContainsWholeToken(haystack, token)) return id;

            foreach (var (token, id) in _tokens)
                if (ContainsWholeToken(haystack, token)) return id;

            return 0;
        }
    }

    private static bool ContainsWholeToken(string haystack, string token)
    {
        if (token.Length == 0 || haystack.Length < token.Length) return false;
        int idx = 0;
        while ((idx = haystack.IndexOf(token, idx, StringComparison.OrdinalIgnoreCase)) >= 0)
        {
            int end = idx + token.Length;
            bool leftOk = idx == 0 || !char.IsLetterOrDigit(haystack[idx - 1]);
            bool rightOk = end >= haystack.Length || !char.IsLetterOrDigit(haystack[end]);
            if (leftOk && rightOk) return true;
            idx++;
        }
        return false;
    }
}
