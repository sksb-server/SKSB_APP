namespace SKSB_App.Core.Integration.Ai;

using System.Reflection;
using System.Text;
using System.Text.Json;
using Dapper;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;

public sealed class LearnedPattern
{
    public string Domain { get; init; } = string.Empty;          // "project" | "claim"
    public string PatternKind { get; init; } = string.Empty;     // "company_doc" | "company_ref" | "ref_prefix" | "company" | "vendor"
    public string PatternKey { get; init; } = string.Empty;      // strictly sanitized uppercase token key
    public string TargetValue { get; init; } = string.Empty;     // validated ProjectCategory or GL code
    public string SecondaryValue { get; init; } = string.Empty;  // validated ProjectTypes CSV or TaxCode
    public int HitCount { get; init; }
    public int CorrectionCount { get; init; }
}

/// <summary>
/// Structured self-learning store (<c>app.ai_import_patterns</c>) for PDF/receipt imports. Only sanitized tokens and
/// validated enum / GL / tax values are stored or emitted into prompts. Never throws to callers.
/// </summary>
public static class AiLearningRepository
{
    private const string DomainProject = "project";
    private const string DomainClaim = "claim";

    private static readonly object _schemaLock = new();
    private static readonly object _cacheFileLock = new();
    private static bool _schemaEnsured;

    private static readonly string CachePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "SKSB_App", "Data", "ai_import_patterns_cache.json");

    private static readonly string[] VendorSuffixes = { "SDN BHD", "SDN", "BHD", "BERHAD", "ENTERPRISE", "TRADING", "PLT", "M" };
    private static readonly string[] ProjectKindOrder = { "company_doc", "company_ref", "ref_prefix", "company" };

    // =========================================================================
    // 1. CONNECTION & SCHEMA
    // =========================================================================
    private static NpgsqlConnection OpenConnection()
    {
#if DEBUG
        if (ServerEnvironment.SimulateOffline)
            throw new TimeoutException("[Simulated Offline Mode Active] Connection to PostgreSQL server blocked by user switch.");
#endif
        var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.ReleaseConnectionString)
        {
            Timeout = 5,
            CommandTimeout = 30
        };
        var conn = new NpgsqlConnection(csb.ConnectionString);
        try { conn.Open(); }
        catch { conn.Dispose(); throw; }
        return conn;
    }

    /// <summary>Runs the embedded <c>ai_learning_schema.sql</c> once per process (idempotent DDL).</summary>
    public static void EnsureSchema()
    {
        if (_schemaEnsured) return;
        lock (_schemaLock)
        {
            if (_schemaEnsured) return;
            using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("ai_learning_schema.sql");
            if (stream == null)
                throw new InvalidOperationException("Embedded resource 'ai_learning_schema.sql' not found.");
            using var reader = new StreamReader(stream, Encoding.UTF8);
            string sql = reader.ReadToEnd();

            using var conn = OpenConnection();
            conn.Execute(sql);
            _schemaEnsured = true;
        }
    }

    // =========================================================================
    // 2. SANITIZATION
    // =========================================================================
    /// <summary>Uppercase ASCII letters, digits, space, '-' and '|' only; spaces collapsed; trimmed; truncated.</summary>
    public static string NormalizeKey(string? raw, int maxLen = 80)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var sb = new StringBuilder(Math.Min(raw.Length, maxLen + 8));
        bool lastSpace = false;
        foreach (char ch in raw)
        {
            char c = ch is >= 'a' and <= 'z' ? (char)(ch - 32) : ch;
            if (c is (>= 'A' and <= 'Z') or (>= '0' and <= '9') or '-' or '|')
            {
                sb.Append(c);
                lastSpace = false;
            }
            else if (c == ' ' && !lastSpace)
            {
                sb.Append(' ');
                lastSpace = true;
            }
        }
        string s = sb.ToString().Trim();
        return s.Length > maxLen ? s[..maxLen].TrimEnd() : s;
    }

    /// <summary>"MWO-2026-001" -> "MWO"; "PO 456" -> "PO"; "" unless 2..10 leading letters.</summary>
    public static string ExtractRefPrefix(string? referenceNo)
    {
        string s = (referenceNo ?? string.Empty).Trim();
        int i = 0;
        var sb = new StringBuilder();
        while (i < s.Length && s[i] is (>= 'A' and <= 'Z') or (>= 'a' and <= 'z'))
        {
            sb.Append(char.ToUpperInvariant(s[i]));
            i++;
        }
        if (sb.Length is < 2 or > 10) return string.Empty;
        if (i < s.Length && s[i] is not ('/' or '-' or ' ') && !char.IsDigit(s[i])) return string.Empty;
        return sb.ToString();
    }

    public static string NormalizeVendor(string? vendor)
    {
        if (string.IsNullOrWhiteSpace(vendor)) return string.Empty;
        var sb = new StringBuilder(vendor.Length);
        foreach (char ch in vendor.ToUpperInvariant())
            sb.Append(ch is (>= 'A' and <= 'Z') or (>= '0' and <= '9') ? ch : ' ');
        string s = " " + string.Join(' ', sb.ToString().Split(' ', StringSplitOptions.RemoveEmptyEntries)) + " ";
        foreach (string suffix in VendorSuffixes)
        {
            string token = " " + suffix + " ";
            while (s.Contains(token, StringComparison.Ordinal))
                s = s.Replace(token, " ", StringComparison.Ordinal);
        }
        s = string.Join(' ', s.Split(' ', StringSplitOptions.RemoveEmptyEntries));
        return s.Length > 60 ? s[..60].TrimEnd() : s;
    }

    private static string SanitizeGl(string? gl)
    {
        string s = (gl ?? string.Empty).Trim().ToUpperInvariant();
        if (s.Length is < 2 or > 32) return string.Empty;
        foreach (char c in s)
            if (!(c is (>= 'A' and <= 'Z') or (>= '0' and <= '9') or '-')) return string.Empty;
        return s;
    }

    private static string SanitizeTax(string? tax)
    {
        string s = (tax ?? string.Empty).Trim();
        foreach (string known in ClaimTaxCodes.All)
            if (known.Length > 0 && string.Equals(known, s, StringComparison.OrdinalIgnoreCase)) return known;
        return string.Empty;
    }

    private static IEnumerable<ProjectType> ParseTypes(string? raw)
    {
        foreach (string part in (raw ?? string.Empty).Split(new[] { ',', '{', '}', '"', ';' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            if (Enum.TryParse<ProjectType>(part.Replace(' ', '_'), true, out var pt) && Enum.IsDefined(pt) && pt != ProjectType.None)
                yield return pt;
        }
    }

    private static string TypesToCsv(IEnumerable<ProjectType>? types) =>
        string.Join(",", (types ?? Enumerable.Empty<ProjectType>()).Where(t => t != ProjectType.None).Distinct().Take(3).Select(t => t.ToString()));

    private static bool IsValidCategory(string value) =>
        Enum.TryParse<ProjectCategory>(value, false, out var c) && Enum.IsDefined(c) && c != ProjectCategory.None;

    // =========================================================================
    // 3. BOOTSTRAP FROM HISTORY (once per domain)
    // =========================================================================
    private const string UpsertSql =
        "INSERT INTO app.ai_import_patterns (domain, pattern_kind, pattern_key, target_value, secondary_value, hit_count, correction_count) " +
        "VALUES (@Domain, @Kind, @Key, @Target, @Secondary, @Hits, @Corrections) " +
        "ON CONFLICT (domain, pattern_kind, pattern_key, target_value) DO UPDATE SET " +
        "hit_count = app.ai_import_patterns.hit_count + 1, " +
        "correction_count = app.ai_import_patterns.correction_count + EXCLUDED.correction_count, " +
        "secondary_value = CASE WHEN EXCLUDED.secondary_value <> '' THEN EXCLUDED.secondary_value ELSE app.ai_import_patterns.secondary_value END, " +
        "updated_at = CURRENT_TIMESTAMP;";

    private const string BootstrapInsertSql =
        "INSERT INTO app.ai_import_patterns (domain, pattern_kind, pattern_key, target_value, secondary_value, hit_count, correction_count) " +
        "VALUES (@Domain, @Kind, @Key, @Target, @Secondary, @Hits, 0) ON CONFLICT DO NOTHING;";

    private static void EnsureBootstrapped(NpgsqlConnection conn, string domain)
    {
        bool exists = conn.ExecuteScalar<bool>(
            "SELECT EXISTS (SELECT 1 FROM app.ai_import_patterns WHERE domain = @Domain LIMIT 1);", new { Domain = domain });
        if (exists) return;

        var rows = new List<object>();
        if (domain == DomainProject)
        {
            var src = conn.Query<(long? company_id, string? category, string? reference_no, string? project_type)>(
                "SELECT company_id, category, reference_no, project_type::text AS project_type FROM project_master " +
                "WHERE category IS NOT NULL AND category <> '' AND category <> 'None';").ToList();

            // key -> (category -> (count, typeCounts))
            var groups = new Dictionary<(string Kind, string Key), Dictionary<string, (int Count, Dictionary<string, int> Types)>>();
            var prefixCounts = new Dictionary<string, int>();
            foreach (var r in src)
            {
                string cat = (r.category ?? string.Empty).Trim();
                if (!IsValidCategory(cat)) continue;
                string prefix = ExtractRefPrefix(r.reference_no);
                if (prefix.Length > 0) prefixCounts[prefix] = prefixCounts.GetValueOrDefault(prefix) + 1;
                string? firstType = ParseTypes(r.project_type).Select(t => t.ToString()).FirstOrDefault();
                long cid = r.company_id ?? 0;

                void Add(string kind, string key)
                {
                    if (!groups.TryGetValue((kind, key), out var byCat)) groups[(kind, key)] = byCat = new();
                    if (!byCat.TryGetValue(cat, out var e)) byCat[cat] = e = (0, new Dictionary<string, int>());
                    e.Types[firstType ?? string.Empty] = e.Types.GetValueOrDefault(firstType ?? string.Empty) + 1;
                    byCat[cat] = (e.Count + 1, e.Types);
                }

                if (cid > 0) Add("company", $"C{cid}");
                if (prefix.Length > 0) Add("ref_prefix", prefix);
                if (cid > 0 && prefix.Length > 0) Add("company_ref", $"C{cid}|{prefix}");
            }

            foreach (var ((kind, key), byCat) in groups)
            {
                if (kind == "ref_prefix" && prefixCounts.GetValueOrDefault(key) < 2) continue;
                foreach (var (cat, e) in byCat)
                {
                    string type = e.Types.Where(t => t.Key.Length > 0).OrderByDescending(t => t.Value).Select(t => t.Key).FirstOrDefault() ?? string.Empty;
                    rows.Add(new { Domain = domain, Kind = kind, Key = key, Target = cat, Secondary = type, Hits = e.Count });
                }
            }
        }
        else if (domain == DomainClaim)
        {
            var src = conn.Query<(string? vendor_name, string? claim_type_code, string? tax_code)>(
                "SELECT vendor_name, claim_type_code, tax_code FROM claims_master " +
                "WHERE COALESCE(status, '') <> 'Rejected' AND COALESCE(vendor_name, '') <> '' AND COALESCE(claim_type_code, '') <> '';").ToList();

            var groups = new Dictionary<(string Vendor, string Gl), (int Count, Dictionary<string, int> Tax)>();
            foreach (var r in src)
            {
                string vendor = NormalizeVendor(r.vendor_name);
                string gl = SanitizeGl(ClaimTypeRecord.ExtractGlCode(r.claim_type_code));
                if (vendor.Length < 3 || gl.Length == 0) continue;
                string tax = SanitizeTax(r.tax_code);
                if (!groups.TryGetValue((vendor, gl), out var e)) groups[(vendor, gl)] = e = (0, new Dictionary<string, int>());
                e.Tax[tax] = e.Tax.GetValueOrDefault(tax) + 1;
                groups[(vendor, gl)] = (e.Count + 1, e.Tax);
            }
            foreach (var ((vendor, gl), e) in groups)
            {
                string tax = e.Tax.Where(t => t.Key.Length > 0).OrderByDescending(t => t.Value).Select(t => t.Key).FirstOrDefault() ?? string.Empty;
                rows.Add(new { Domain = domain, Kind = "vendor", Key = vendor, Target = gl, Secondary = tax, Hits = e.Count });
            }
        }
        else return;

        if (rows.Count > 0)
        {
            using var tx = conn.BeginTransaction();
            conn.Execute(BootstrapInsertSql, rows, tx);
            tx.Commit();
        }
        AppLogger.Info($"[AiLearning] Bootstrapped {rows.Count} '{domain}' pattern(s) from history.");
    }

    // =========================================================================
    // 4. READ & CACHE
    // =========================================================================
    public static List<LearnedPattern> LoadPatterns(string domain)
    {
        try
        {
            EnsureSchema();
            using var conn = OpenConnection();
            EnsureBootstrapped(conn, domain);
            var list = conn.Query<(string domain, string pattern_kind, string pattern_key, string target_value, string secondary_value, int hit_count, int correction_count)>(
                "SELECT domain, pattern_kind, pattern_key, target_value, secondary_value, hit_count, correction_count " +
                "FROM app.ai_import_patterns WHERE domain = @Domain;", new { Domain = domain })
                .Select(r => new LearnedPattern
                {
                    Domain = r.domain,
                    PatternKind = r.pattern_kind,
                    PatternKey = r.pattern_key,
                    TargetValue = r.target_value,
                    SecondaryValue = r.secondary_value ?? string.Empty,
                    HitCount = r.hit_count,
                    CorrectionCount = r.correction_count
                }).ToList();
            WriteCache(domain, list);
            return list;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiLearning] Could not load '{domain}' patterns ({ex.GetType().Name}: {ex.Message}); using local cache.");
            return ReadCache(domain);
        }
    }

    private static List<LearnedPattern> ReadAllCache()
    {
        try
        {
            if (!File.Exists(CachePath)) return new();
            return JsonSerializer.Deserialize<List<LearnedPattern>>(File.ReadAllText(CachePath, Encoding.UTF8)) ?? new();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiLearning] Cache read failed: {ex.Message}");
            return new();
        }
    }

    private static List<LearnedPattern> ReadCache(string domain)
    {
        lock (_cacheFileLock)
            return ReadAllCache().Where(p => p.Domain == domain).ToList();
    }

    private static void WriteCache(string domain, List<LearnedPattern> list)
    {
        try
        {
            lock (_cacheFileLock)
            {
                var all = ReadAllCache().Where(p => p.Domain != domain).ToList();
                all.AddRange(list);
                Directory.CreateDirectory(Path.GetDirectoryName(CachePath)!);
                File.WriteAllText(CachePath, JsonSerializer.Serialize(all), Encoding.UTF8);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiLearning] Cache write failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 5. RECORD (best-effort)
    // =========================================================================
    private static void Upsert(IEnumerable<(string Domain, string Kind, string Key, string Target, string Secondary)> items, bool isCorrection)
    {
        var rows = items.Select(i => new
        {
            i.Domain, i.Kind, i.Key, i.Target, i.Secondary,
            Hits = 1, Corrections = isCorrection ? 1 : 0
        }).ToList();
        if (rows.Count == 0) return;
        try
        {
            EnsureSchema();
            using var conn = OpenConnection();
            using var tx = conn.BeginTransaction();
            conn.Execute(UpsertSql, rows, tx);
            tx.Commit();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiLearning] Could not record pattern ({ex.GetType().Name}: {ex.Message}).");
        }
    }

    public static void RecordProjectPattern(long companyId, string? docType, string? referenceNo,
        ProjectCategory category, IEnumerable<ProjectType>? projectTypes, bool isCorrection = false)
    {
        try
        {
            if (category == ProjectCategory.None) return;
            string cat = category.ToString();
            string types = TypesToCsv(projectTypes);
            string docNorm = NormalizeKey(docType, 40);
            string prefix = ExtractRefPrefix(referenceNo);

            var items = new List<(string, string, string, string, string)>();
            if (companyId > 0 && docNorm.Length >= 2) items.Add((DomainProject, "company_doc", $"C{companyId}|{docNorm}", cat, types));
            if (companyId > 0 && prefix.Length >= 2) items.Add((DomainProject, "company_ref", $"C{companyId}|{prefix}", cat, types));
            if (prefix.Length >= 2) items.Add((DomainProject, "ref_prefix", prefix, cat, types));
            if (companyId > 0) items.Add((DomainProject, "company", $"C{companyId}", cat, types));
            Upsert(items, isCorrection);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiLearning] RecordProjectPattern failed: {ex.Message}");
        }
    }

    public static void RecordClaimPattern(string? vendorName, string? claimTypeGlCode, string? taxCode, bool isCorrection = false)
    {
        try
        {
            string vendor = NormalizeVendor(vendorName);
            if (vendor.Length < 3) return;
            string gl = SanitizeGl(claimTypeGlCode);
            if (gl.Length == 0) return;
            Upsert(new[] { (DomainClaim, "vendor", vendor, gl, SanitizeTax(taxCode)) }, isCorrection);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiLearning] RecordClaimPattern failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 6. RESOLUTION & PROMPT HELPERS
    // =========================================================================
    private static int Score(LearnedPattern p) => p.HitCount + p.CorrectionCount * 3;

    private static LearnedPattern? TopOfGroup(IReadOnlyList<LearnedPattern> patterns, string kind, string key, out double dominance)
    {
        dominance = 0;
        if (key.Length == 0) return null;
        var group = patterns.Where(p => p.PatternKind == kind && string.Equals(p.PatternKey, key, StringComparison.Ordinal)).ToList();
        if (group.Count == 0) return null;
        var top = group.OrderByDescending(Score).First();
        int total = group.Sum(Score);
        dominance = total > 0 ? (double)Score(top) / total : 0;
        return top;
    }

    private static bool Qualifies(LearnedPattern p) => p.CorrectionCount >= 1 || p.HitCount >= 2;

    public static LearnedPattern? MatchBestProjectPattern(IReadOnlyList<LearnedPattern> patterns, long companyId,
        string? docType, string? referenceNo, out double dominance)
    {
        dominance = 0;
        string prefix = ExtractRefPrefix(referenceNo);
        string docNorm = NormalizeKey(docType, 40);
        var keys = new (string Kind, string Key)[]
        {
            ("company_doc", companyId > 0 && docNorm.Length >= 2 ? $"C{companyId}|{docNorm}" : string.Empty),
            ("company_ref", companyId > 0 && prefix.Length >= 2 ? $"C{companyId}|{prefix}" : string.Empty),
            ("ref_prefix", prefix.Length >= 2 ? prefix : string.Empty),
            ("company", companyId > 0 ? $"C{companyId}" : string.Empty)
        };
        foreach (var (kind, key) in keys)
        {
            var top = TopOfGroup(patterns, kind, key, out double dom);
            if (top != null && Qualifies(top) && dom >= 0.75)
            {
                dominance = dom;
                return top;
            }
        }
        return null;
    }

    public static string FormatCompactProjectHints(IReadOnlyList<LearnedPattern> patterns, int maxLines = 15)
    {
        var picked = new List<(int Order, int Score, string Line)>();
        foreach (var g in patterns.Where(p => p.Domain == DomainProject).GroupBy(p => (p.PatternKind, p.PatternKey)))
        {
            int order = Array.IndexOf(ProjectKindOrder, g.Key.PatternKind);
            if (order < 0) continue;
            string key = NormalizeKey(g.Key.PatternKey, 160);
            if (key.Length == 0 || key != g.Key.PatternKey) continue;
            var top = g.OrderByDescending(Score).First();
            int total = g.Sum(Score);
            if (!Qualifies(top) || total == 0 || (double)Score(top) / total < 0.80) continue;
            if (!IsValidCategory(top.TargetValue)) continue;
            string types = string.Join(",", ParseTypes(top.SecondaryValue).Take(3));
            string line = g.Key.PatternKind switch
            {
                "company_doc" => $"{key}->{top.TargetValue}{(types.Length > 0 ? $"[{types}]" : string.Empty)}",
                "ref_prefix" => $"REF:{key}->{top.TargetValue}",
                _ => $"{key}->{top.TargetValue}"
            };
            picked.Add((order, Score(top), line));
        }
        return string.Join("\n", picked.OrderBy(p => p.Order).ThenByDescending(p => p.Score).Take(Math.Max(0, maxLines)).Select(p => p.Line));
    }

    public static LearnedPattern? MatchBestClaimPattern(IReadOnlyList<LearnedPattern> patterns, string? vendorName, out double dominance)
    {
        dominance = 0;
        string vendor = NormalizeVendor(vendorName);
        if (vendor.Length < 3) return null;
        var top = TopOfGroup(patterns.Where(p => p.Domain == DomainClaim).ToList(), "vendor", vendor, out double dom);
        if (top == null || !Qualifies(top) || dom < 0.75) return null;
        dominance = dom;
        return top;
    }
}
