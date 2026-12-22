namespace SKSB_App.Core.Integration.Ai;

using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.WorkbookSave.Validation;

/// <summary>
/// Session-wide ring buffer of recent errors / popups / import problems / validation issues, attached to every
/// SKSB AI request as <c>recent_errors_context</c>. Persisted best-effort to <c>Data\ai_recent_errors.json</c> so
/// every Excel add-in (separate load contexts) and the Portal share one history. Never throws.
/// </summary>
public static class AiErrorContextBuffer
{
    // =========================================================================
    // 1. CONFIGURATION & STATE
    // =========================================================================
    private const int MaxEntries = 8;
    private const int MaxDetailsChars = 1200;
    private const int MaxTitleChars = 200;
    private static readonly TimeSpan Ttl = TimeSpan.FromMinutes(30);
    private static readonly TimeSpan DedupeWindow = TimeSpan.FromSeconds(10);
    private const string FileName = "ai_recent_errors.json";
    private const string MutexName = "Local\\SKSB_App_AiRecentErrors";

    private static readonly object _lock = new();
    private static List<ErrorEntry> _memory = new();

    private static readonly JsonSerializerOptions _json = new() { WriteIndented = false };

    private sealed class ErrorEntry
    {
        [JsonPropertyName("utc")] public DateTime Utc { get; set; }
        [JsonPropertyName("source")] public string Source { get; set; } = string.Empty;
        [JsonPropertyName("title")] public string Title { get; set; } = string.Empty;
        [JsonPropertyName("details")] public string Details { get; set; } = string.Empty;
        [JsonPropertyName("module")] public string? Module { get; set; }
    }

    // =========================================================================
    // 2. PUBLIC API
    // =========================================================================
    public static void Record(string source, string title, string details, string? moduleName = null)
    {
        try
        {
            string src = Sanitize(source, 60);
            string ttl = Sanitize(title, MaxTitleChars);
            string det = Sanitize(details, MaxDetailsChars);
            string? mod = string.IsNullOrWhiteSpace(moduleName) ? null : Sanitize(moduleName, 60);
            if (src.Length == 0) src = "App";
            if (ttl.Length == 0 && det.Length == 0) return;

            var entry = new ErrorEntry { Utc = DateTime.UtcNow, Source = src, Title = ttl, Details = det, Module = mod };

            lock (_lock)
            {
                WithFileLock(() =>
                {
                    var list = LoadUnsafe();
                    Prune(list, entry.Utc);
                    bool dup = list.Any(e =>
                        string.Equals(e.Source, entry.Source, StringComparison.Ordinal) &&
                        string.Equals(e.Title, entry.Title, StringComparison.Ordinal) &&
                        string.Equals(e.Details, entry.Details, StringComparison.Ordinal) &&
                        (entry.Utc - e.Utc).Duration() < DedupeWindow);
                    if (dup) { _memory = list; return; }

                    list.Add(entry);
                    list.Sort((a, b) => a.Utc.CompareTo(b.Utc));
                    if (list.Count > MaxEntries) list.RemoveRange(0, list.Count - MaxEntries);
                    _memory = list;
                    SaveUnsafe(list);
                });
            }
        }
        catch { }
    }

    public static void RecordImportReport(ImportSummaryReport report, string fileName)
    {
        try
        {
            if (report == null || report.SkippedErrors == null || report.SkippedErrors.Count == 0) return;

            var sb = new StringBuilder();
            sb.Append("Source: ").Append(report.SourceSystemName);
            if (!string.IsNullOrWhiteSpace(fileName)) sb.Append(" | File: ").Append(Path.GetFileName(fileName));
            sb.Append(" | Imported: ").Append(report.SuccessfullyImportedCount)
              .Append(" | Issues: ").Append(report.SkippedErrors.Count).Append('\n');
            if (!string.IsNullOrWhiteSpace(report.AdvisoryBanner))
                sb.Append("Advisory: ").Append(report.AdvisoryBanner!.Trim()).Append('\n');

            var groups = report.SkippedErrors
                .GroupBy(r => !string.IsNullOrWhiteSpace(r.GroupKey) ? r.GroupKey.Trim()
                    : !string.IsNullOrWhiteSpace(r.SummaryTitle) ? r.SummaryTitle.Trim()
                    : (r.Reason ?? string.Empty).Trim(), StringComparer.OrdinalIgnoreCase);

            foreach (var g in groups)
            {
                var first = g.First();
                string title = !string.IsNullOrWhiteSpace(first.SummaryTitle) ? first.SummaryTitle.Trim()
                    : !string.IsNullOrWhiteSpace(first.Reason) ? first.Reason.Trim()
                    : (g.Key.Length > 0 ? g.Key : "Issue");
                string cat = string.IsNullOrWhiteSpace(first.Category) ? string.Empty : $"[{first.Category.Trim()}] ";
                sb.Append("- ").Append(cat).Append(title).Append(" (").Append(g.Count()).Append(')');

                string fix = g.Select(r => r.FixGuidance).FirstOrDefault(f => !string.IsNullOrWhiteSpace(f))?.Trim() ?? string.Empty;
                if (fix.Length > 0) sb.Append(" Fix: ").Append(fix);

                var samples = g.Select(DescribeSample).Where(s => s.Length > 0).Distinct().Take(5).ToList();
                if (samples.Count > 0) sb.Append(" e.g. ").Append(string.Join("; ", samples));
                sb.Append('\n');
            }

            Record("Import", $"{report.SourceSystemName} import issues", sb.ToString());
        }
        catch { }
    }

    public static void RecordValidationIssues(string moduleName, IReadOnlyList<ValidationIssue> errors, IReadOnlyList<ValidationIssue> warnings)
    {
        try
        {
            int ec = errors?.Count ?? 0, wc = warnings?.Count ?? 0;
            if (ec == 0 && wc == 0) return;

            var sb = new StringBuilder();
            sb.Append(ec).Append(" error(s), ").Append(wc).Append(" warning(s)\n");

            var all = (errors ?? Array.Empty<ValidationIssue>()).Concat(warnings ?? Array.Empty<ValidationIssue>());
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (var i in all)
            {
                if (i == null) continue;
                string line = FormatIssue(i);
                if (!seen.Add(line)) continue;
                sb.Append(line).Append('\n');
                if (seen.Count >= 12) break;
            }

            Record("Validation", $"{(string.IsNullOrWhiteSpace(moduleName) ? "Workbook" : moduleName)} validation issues", sb.ToString(), moduleName);
        }
        catch { }
    }

    public static string? BuildPromptContext(int maxChars = 3000)
    {
        try
        {
            List<ErrorEntry> list;
            lock (_lock)
            {
                list = new List<ErrorEntry>();
                WithFileLock(() =>
                {
                    list = LoadUnsafe();
                    Prune(list, DateTime.UtcNow);
                    _memory = list;
                });
            }
            if (list.Count == 0) return null;

            var sb = new StringBuilder();
            foreach (var e in list.OrderByDescending(e => e.Utc))
            {
                string time = e.Utc.ToLocalTime().ToString("HH:mm:ss");
                string src = string.IsNullOrWhiteSpace(e.Module) ? e.Source : $"{e.Source}/{e.Module}";
                string line = $"[{time} | {src}] {e.Title}: {e.Details}".Trim();
                int remaining = maxChars - sb.Length;
                if (remaining <= 0) break;
                if (line.Length + 1 > remaining)
                {
                    if (remaining > 40) sb.Append(line[..(remaining - 1)]).Append('\n');
                    break;
                }
                sb.Append(line).Append('\n');
            }
            string result = sb.ToString().Trim();
            return result.Length == 0 ? null : result;
        }
        catch { return null; }
    }

    // =========================================================================
    // 2b. ACTIVITY RING BUFFER (START/END/WARN/ERROR trace, scrubbed)
    // =========================================================================
    private const int MaxActivityEntries = 20;
    private const int MaxActivityChars = 280;
    private static readonly TimeSpan ActivityDedupe = TimeSpan.FromSeconds(3);
    private const string ActivityFileName = "ai_recent_activity.json";
    private const string ActivityMutexName = "Local\\SKSB_App_AiRecentActivity";
    private static readonly object _actLock = new();
    private static List<ActivityEntry> _actMemory = new();

    private static readonly System.Text.RegularExpressions.Regex _secretRx = new(
        @"(?i)((?:password|passwd|pwd|token|api[_-]?key|x-api-key|secret|access[_-]?key|client[_-]?secret)\s*[=:]\s*)(""[^""]*""|'[^']*'|[^;\s,&""']+)|(bearer\s+)[A-Za-z0-9\-._~+/=]+",
        System.Text.RegularExpressions.RegexOptions.Compiled);

    private sealed class ActivityEntry
    {
        [JsonPropertyName("utc")] public DateTime Utc { get; set; }
        [JsonPropertyName("level")] public string Level { get; set; } = string.Empty;
        [JsonPropertyName("source")] public string Source { get; set; } = string.Empty;
        [JsonPropertyName("message")] public string Message { get; set; } = string.Empty;
        [JsonPropertyName("module")] public string? Module { get; set; }
    }

    private static string Scrub(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return string.Empty;
        string s = _secretRx.Replace(text, m => m.Groups[3].Success ? m.Groups[3].Value + "[redacted]" : m.Groups[1].Value + "[redacted]");
        return s;
    }

    public static void RecordActivity(string level, string source, string member, string message, string? moduleName = null)
    {
        try
        {
            string lvl = (level ?? string.Empty).Trim().ToUpperInvariant();
            if (lvl != "START" && lvl != "END" && lvl != "WARN" && lvl != "ERROR") return;
            string src = string.IsNullOrWhiteSpace(member) ? source : $"{source}:{member}";
            src = Sanitize(Scrub(src), 80);
            string msg = Sanitize(Scrub(message), MaxActivityChars).Replace('\n', ' ');
            string? mod = string.IsNullOrWhiteSpace(moduleName) ? null : Sanitize(moduleName, 60);
            var entry = new ActivityEntry { Utc = DateTime.UtcNow, Level = lvl, Source = src, Message = msg, Module = mod };

            lock (_actLock)
            {
                WithFileLock(ActivityMutexName, () =>
                {
                    var list = LoadActivityUnsafe();
                    PruneActivity(list, entry.Utc);
                    var last = list.Count > 0 ? list[^1] : null;
                    if (last != null && last.Level == entry.Level && last.Source == entry.Source && last.Message == entry.Message
                        && (entry.Utc - last.Utc).Duration() < ActivityDedupe)
                    { _actMemory = list; return; }
                    list.Add(entry);
                    list.Sort((a, b) => a.Utc.CompareTo(b.Utc));
                    if (list.Count > MaxActivityEntries) list.RemoveRange(0, list.Count - MaxActivityEntries);
                    _actMemory = list;
                    SaveActivityUnsafe(list);
                });
            }
        }
        catch { }
    }

    public static string? BuildActivityPromptContext(int maxChars = 2500)
    {
        try
        {
            List<ActivityEntry> list = new();
            lock (_actLock)
            {
                WithFileLock(ActivityMutexName, () =>
                {
                    list = LoadActivityUnsafe();
                    PruneActivity(list, DateTime.UtcNow);
                    _actMemory = list;
                });
            }
            if (list.Count == 0) return null;

            var lines = new List<string>();
            foreach (var e in list.OrderBy(e => e.Utc))
            {
                string status = e.Level switch { "END" => "[OK]", "WARN" => "[WARN]", "ERROR" => "[FAILED]", _ => "[STARTED]" };
                string mod = string.IsNullOrWhiteSpace(e.Module) ? string.Empty : $" [{e.Module}]";
                lines.Add($"[{e.Utc.ToLocalTime():HH:mm:ss}] {status}{mod} {e.Source}: {e.Message}".TrimEnd());
            }
            // Keep newest lines that fit, emit chronologically.
            var kept = new List<string>();
            int total = 0;
            for (int i = lines.Count - 1; i >= 0; i--)
            {
                string l = lines[i];
                if (total + l.Length + 1 > maxChars) break;
                kept.Add(l);
                total += l.Length + 1;
            }
            kept.Reverse();
            string result = string.Join("\n", kept).Trim();
            return result.Length == 0 ? null : result;
        }
        catch { return null; }
    }

    private static void PruneActivity(List<ActivityEntry> list, DateTime nowUtc)
    {
        list.RemoveAll(e => e == null || nowUtc - e.Utc > Ttl || e.Utc - nowUtc > TimeSpan.FromMinutes(5));
        if (list.Count > MaxActivityEntries)
        {
            list.Sort((a, b) => a.Utc.CompareTo(b.Utc));
            list.RemoveRange(0, list.Count - MaxActivityEntries);
        }
    }

    private static List<ActivityEntry> LoadActivityUnsafe()
    {
        try
        {
            string path = Path.Combine(FolderRegistry.Data.EnsureExists(), ActivityFileName);
            if (!File.Exists(path)) return new List<ActivityEntry>(_actMemory);
            string json = File.ReadAllText(path, Encoding.UTF8);
            if (string.IsNullOrWhiteSpace(json)) return new List<ActivityEntry>();
            return JsonSerializer.Deserialize<List<ActivityEntry>>(json, _json)?.Where(e => e != null).ToList() ?? new List<ActivityEntry>();
        }
        catch { return new List<ActivityEntry>(_actMemory); }
    }

    private static void SaveActivityUnsafe(List<ActivityEntry> list)
    {
        string? tmp = null;
        try
        {
            string path = Path.Combine(FolderRegistry.Data.EnsureExists(), ActivityFileName);
            tmp = path + "." + System.Environment.ProcessId + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllText(tmp, JsonSerializer.Serialize(list, _json), new UTF8Encoding(false));
            File.Move(tmp, path, overwrite: true);
            tmp = null;
        }
        catch { }
        finally { if (tmp != null) { try { File.Delete(tmp); } catch { } } }
    }

    // =========================================================================
    // 3. FORMATTING HELPERS
    // =========================================================================
    private static string DescribeSample(ImportSkippedRecord r)
    {
        var parts = new List<string>();
        if (r.ExcelRowNumber > 0) parts.Add($"Row {r.ExcelRowNumber}");
        if (!string.IsNullOrWhiteSpace(r.Identifier)) parts.Add(r.Identifier.Trim());
        if (!string.IsNullOrWhiteSpace(r.NameOrTitle)) parts.Add(r.NameOrTitle.Trim());
        string s = string.Join(" ", parts);
        return s.Length > 80 ? s[..80] : s;
    }

    private static string FormatIssue(ValidationIssue i)
    {
        string sev = i.Severity == ValidationSeverity.Error ? "Error" : "Warning";
        var loc = new List<string>();
        if (!string.IsNullOrWhiteSpace(i.SheetName)) loc.Add(i.SheetName.Trim());
        if (i.ExcelRow > 0) loc.Add($"Row {i.ExcelRow}");
        if (!string.IsNullOrWhiteSpace(i.ColumnHeader)) loc.Add(i.ColumnHeader.Trim());
        string where = loc.Count > 0 ? " " + string.Join(" ", loc) : string.Empty;
        string msg = (i.Message ?? string.Empty).Replace('\r', ' ').Replace('\n', ' ').Trim();
        if (msg.Length > 200) msg = msg[..200];
        return $"[{sev}]{where}: {msg}";
    }

    private static string Sanitize(string? value, int maxChars)
    {
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;
        var sb = new StringBuilder(Math.Min(value.Length, maxChars + 16));
        foreach (char c in value)
        {
            if (c == '\n') sb.Append('\n');
            else if (c == '\r' || c == '\t') sb.Append(' ');
            else if (!char.IsControl(c)) sb.Append(c);
        }
        string s = sb.ToString().Trim();
        while (s.Contains("\n\n\n", StringComparison.Ordinal)) s = s.Replace("\n\n\n", "\n\n", StringComparison.Ordinal);
        if (s.Length > maxChars) s = s[..maxChars].TrimEnd() + "…";
        return s;
    }

    // =========================================================================
    // 4. PERSISTENCE (best-effort; silent in-memory fallback)
    // =========================================================================
    private static void Prune(List<ErrorEntry> list, DateTime nowUtc)
    {
        list.RemoveAll(e => e == null || nowUtc - e.Utc > Ttl || e.Utc - nowUtc > TimeSpan.FromMinutes(5));
        if (list.Count > MaxEntries)
        {
            list.Sort((a, b) => a.Utc.CompareTo(b.Utc));
            list.RemoveRange(0, list.Count - MaxEntries);
        }
    }

    private static string? GetFilePath()
    {
        try { return Path.Combine(FolderRegistry.Data.EnsureExists(), FileName); }
        catch { return null; }
    }

    /// <summary>Runs <paramref name="action"/> under a short cross-process named mutex; runs it anyway if the mutex is unavailable.</summary>
    private static void WithFileLock(Action action) => WithFileLock(MutexName, action);

    private static void WithFileLock(string mutexName, Action action)
    {
        Mutex? mutex = null;
        bool owned = false;
        try
        {
            try
            {
                mutex = new Mutex(false, mutexName);
                try { owned = mutex.WaitOne(250); }
                catch (AbandonedMutexException) { owned = true; }
            }
            catch { owned = false; }
            action();
        }
        catch { }
        finally
        {
            if (owned) { try { mutex?.ReleaseMutex(); } catch { } }
            try { mutex?.Dispose(); } catch { }
        }
    }

    private static List<ErrorEntry> LoadUnsafe()
    {
        try
        {
            string? path = GetFilePath();
            if (path == null || !File.Exists(path)) return new List<ErrorEntry>(_memory);
            string json = File.ReadAllText(path, Encoding.UTF8);
            if (string.IsNullOrWhiteSpace(json)) return new List<ErrorEntry>();
            var list = JsonSerializer.Deserialize<List<ErrorEntry>>(json, _json);
            return list?.Where(e => e != null).ToList() ?? new List<ErrorEntry>();
        }
        catch { return new List<ErrorEntry>(_memory); }
    }

    private static void SaveUnsafe(List<ErrorEntry> list)
    {
        string? tmp = null;
        try
        {
            string? path = GetFilePath();
            if (path == null) return;
            tmp = path + "." + System.Environment.ProcessId + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllText(tmp, JsonSerializer.Serialize(list, _json), new UTF8Encoding(false));
            File.Move(tmp, path, overwrite: true);
            tmp = null;
        }
        catch { }
        finally
        {
            if (tmp != null) { try { File.Delete(tmp); } catch { } }
        }
    }
}
