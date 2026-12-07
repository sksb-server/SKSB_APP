namespace SKSB_App.ProjectManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// PROJECT FILE VAULT COORDINATOR (column <-> category map, count cache, pending PDF-import uploads)
// =========================================================================
internal static class ProjectFilesCoordinator
{
    internal const string ProjectCodeHeader = "Project Code";

    private static readonly (string Header, string Category)[] Map =
    {
        ("Project Letter", ProjectFileCategory.Letter),
        ("Project Report", ProjectFileCategory.Report),
        ("Other Files",    ProjectFileCategory.Other)
    };

    private static readonly object _sync = new();
    private static Dictionary<string, Dictionary<string, int>> _counts = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, List<PendingProjectFile>> _pendingPdfUploads = new(StringComparer.OrdinalIgnoreCase);

    // =========================================================================
    // 1. HEADER <-> CATEGORY
    // =========================================================================
    internal static bool TryGetCategory(string? header, out string category)
    {
        foreach (var (h, c) in Map)
        {
            if (string.Equals(h, header?.Trim(), StringComparison.OrdinalIgnoreCase)) { category = c; return true; }
        }
        category = string.Empty;
        return false;
    }

    internal static string GetHeader(string category)
    {
        foreach (var (h, c) in Map) if (c == category) return h;
        return "Other Files";
    }

    private static string Key(string? code) => (code ?? string.Empty).Trim();

    // =========================================================================
    // 2. COUNT CACHE
    // =========================================================================
    internal static void RefreshCountsFromServer()
    {
        // Offline: keep the last known counts instead of wiping them.
        if (ServerEnvironment.IsOffline) return;
        try
        {
            var fresh = Task.Run(() => ProjectFileClient.GetFileCountsAsync()).GetAwaiter().GetResult();
            lock (_sync) _counts = fresh;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Count refresh failed: {ex.Message}");
        }
    }

    internal static int GetCount(string projectCode, string category)
    {
        lock (_sync)
            return _counts.TryGetValue(Key(projectCode), out var cats) && cats.TryGetValue(category, out int n) ? n : 0;
    }

    public static int GetTotalCount(string projectCode)
    {
        lock (_sync)
            return _counts.TryGetValue(Key(projectCode), out var cats) ? cats.Values.Sum() : 0;
    }

    private static bool HasCachedCount(string projectCode, string category)
    {
        lock (_sync) return _counts.TryGetValue(Key(projectCode), out var cats) && cats.ContainsKey(category);
    }

    internal static void SetCount(string projectCode, string category, int count)
    {
        lock (_sync)
        {
            string key = Key(projectCode);
            if (!_counts.TryGetValue(key, out var cats))
                _counts[key] = cats = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            cats[category] = Math.Max(0, count);
        }
    }

    internal static void IncrementLocalCount(string projectCode, string category, int delta = 1)
        => SetCount(projectCode, category, GetCount(projectCode, category) + delta);

    // =========================================================================
    // 2b. DAILY COUNT CACHE (ProjectSummaryTable Claim Files / Daily Reports)
    // =========================================================================
    private static readonly Dictionary<string, Dictionary<DateOnly, int>> _dateCounts = new(StringComparer.OrdinalIgnoreCase);

    private static string NormalizeDateKey(string categoryKey)
        => categoryKey is ProjectFileCategory.Claim or ProjectFileCategory.ClaimReceipt ? ProjectFileCategory.CombinedClaimsQuery : categoryKey;

    private static string DateCacheKey(string projectCode, string categoryKey) => $"{Key(projectCode)}|{NormalizeDateKey(categoryKey)}";

    private static Dictionary<DateOnly, int> ParseDateCounts(Dictionary<string, int> raw)
    {
        var map = new Dictionary<DateOnly, int>();
        foreach (var (k, n) in raw)
        {
            string s = (k ?? string.Empty).Trim();
            if (s.Length > 10) s = s[..10];
            if (DateOnly.TryParse(s, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var d))
                map[d] = map.TryGetValue(d, out int e) ? e + n : n;
        }
        return map;
    }

    internal static void RefreshDateCountsForProject(string projectCode)
    {
        if (ServerEnvironment.IsOffline || string.IsNullOrWhiteSpace(projectCode)) return;
        try
        {
            var claims = Task.Run(() => ProjectFileClient.GetFileCountsByDateAsync(projectCode, ProjectFileCategory.CombinedClaimsQuery)).GetAwaiter().GetResult();
            var daily = Task.Run(() => ProjectFileClient.GetFileCountsByDateAsync(projectCode, ProjectFileCategory.DailyReport)).GetAwaiter().GetResult();
            lock (_sync)
            {
                _dateCounts[DateCacheKey(projectCode, ProjectFileCategory.CombinedClaimsQuery)] = ParseDateCounts(claims);
                _dateCounts[DateCacheKey(projectCode, ProjectFileCategory.DailyReport)] = ParseDateCounts(daily);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Daily count refresh failed for '{projectCode}': {ex.Message}");
        }
    }

    internal static int GetDateCount(string projectCode, string categoryKey, DateOnly date)
    {
        lock (_sync)
            return _dateCounts.TryGetValue(DateCacheKey(projectCode, categoryKey), out var m) && m.TryGetValue(date, out int n) ? n : 0;
    }

    internal static void SetDateCount(string projectCode, string categoryKey, DateOnly date, int count)
    {
        lock (_sync)
        {
            string key = DateCacheKey(projectCode, categoryKey);
            if (!_dateCounts.TryGetValue(key, out var m)) _dateCounts[key] = m = new Dictionary<DateOnly, int>();
            m[date] = Math.Max(0, count);
        }
    }

    internal static void IncrementLocalDateCount(string projectCode, string categoryKey, DateOnly date, int delta = 1)
        => SetDateCount(projectCode, categoryKey, date, GetDateCount(projectCode, categoryKey, date) + delta);

    private static bool HasDateCache(string projectCode, string categoryKey)
    {
        lock (_sync) return _dateCounts.ContainsKey(DateCacheKey(projectCode, categoryKey));
    }

    internal static string FormatDateCellLabel(string projectCode, string categoryKey, DateOnly date)
    {
        int count = GetDateCount(projectCode, categoryKey, date);
        if (ServerEnvironment.IsOffline && !HasDateCache(projectCode, categoryKey)) return "—";
        if (count <= 0) return "↑ Upload";
        return count == 1 ? "▸ Preview" : $"▸ Preview ({count})";
    }

    // =========================================================================
    // 3. PENDING UPLOADS (AI import / manual queue; uploaded on 'Save to System')
    // =========================================================================
    internal sealed record PendingProjectFile(string LocalPath, string Category, string Source);

    internal static void QueuePdfImportUpload(string projectCode, string pdfFilePath)
        => QueuePendingUpload(projectCode, pdfFilePath, ProjectFileCategory.Letter, "ProjectImport");

    internal static void QueuePendingUpload(string projectCode, string localPath, string category, string source = "ProjectImport")
    {
        string key = Key(projectCode);
        if (key.Length == 0 || string.IsNullOrWhiteSpace(localPath)) return;
        lock (_sync)
        {
            if (!_pendingPdfUploads.TryGetValue(key, out var list))
                _pendingPdfUploads[key] = list = new List<PendingProjectFile>();
            int idx = list.FindIndex(p => string.Equals(p.LocalPath, localPath, StringComparison.OrdinalIgnoreCase));
            var item = new PendingProjectFile(localPath, category, source);
            if (idx >= 0) list[idx] = item; else list.Add(item);
        }
    }

    internal static int GetPendingCount(string projectCode, string category, bool aggregateOther = false)
    {
        bool aggregate = aggregateOther && category == ProjectFileCategory.Other;
        lock (_sync)
        {
            if (!_pendingPdfUploads.TryGetValue(Key(projectCode), out var list)) return 0;
            return list.Count(p => aggregate
                ? p.Category is ProjectFileCategory.Other or ProjectFileCategory.TechnicalHse
                : string.Equals(p.Category, category, StringComparison.OrdinalIgnoreCase));
        }
    }

    internal static bool HasPendingUpload(string projectCode, string category)
        => GetPendingCount(projectCode, category) > 0;

    /// <summary>Uploads queued files for projects that were just committed. Never throws.</summary>
    internal static void FlushPendingUploads(IEnumerable<ProjectRecord> savedProjects)
    {
        List<(string Code, List<PendingProjectFile> Items)> work;
        lock (_sync)
        {
            if (_pendingPdfUploads.Count == 0) return;
            var saved = new HashSet<string>(
                (savedProjects ?? Enumerable.Empty<ProjectRecord>()).Select(p => Key(p.ProjectCode)),
                StringComparer.OrdinalIgnoreCase);
            work = _pendingPdfUploads
                .Where(kv => saved.Contains(kv.Key) || ServerSyncCommands.IsSavedProjectCode(kv.Key))
                .Select(kv => (kv.Key, new List<PendingProjectFile>(kv.Value)))
                .ToList();
        }
        if (work.Count == 0 || ServerEnvironment.IsOffline) return;

        var uploadedFiles = new List<(string Code, ProjectFileRecord Rec)>();
        var failures = new List<string>();

        foreach (var (code, items) in work)
        {
            foreach (var item in items)
            {
                string path = item.LocalPath;
                try
                {
                    if (!File.Exists(path))
                    {
                        RemovePending(code, path);
                        continue;
                    }
                    var rec = Task.Run(() => ProjectFileClient.UploadFileAsync(code, item.Category, path, source: item.Source))
                        .GetAwaiter().GetResult();
                    uploadedFiles.Add((code, rec));
                    RemovePending(code, path);
                    IncrementLocalCount(code, item.Category);
                }
                catch (Exception ex)
                {
                    var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                    AppLogger.Warn($"[ProjectFiles] Auto-upload of '{Path.GetFileName(path)}' for '{code}' failed: {root.Message}");
                    failures.Add($"{code} — {Path.GetFileName(path)}");
                }
            }
        }

        if (uploadedFiles.Count == 0) return;
        try
        {
            var sb = new System.Text.StringBuilder();
            sb.AppendLine($"Uploaded {uploadedFiles.Count} file(s) automatically to cloud storage:");
            foreach (var (code, rec) in uploadedFiles)
            {
                string name = string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.OriginalName : rec.DisplayName;
                sb.AppendLine();
                sb.AppendLine($"• {code} — {name}");
                sb.AppendLine($"  Location: {ProjectFileRecord.FormatCloudPath(rec.RelativePath)}");
            }
            if (failures.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine($"{failures.Count} file(s) failed and remain pending:");
                foreach (var f in failures) sb.AppendLine($"• {f}");
            }
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(sb.ToString().TrimEnd(), "Files Uploaded to Cloud", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Upload notification failed: {ex.Message}");
        }
    }

    private static void RemovePending(string code, string path)
    {
        lock (_sync)
        {
            if (!_pendingPdfUploads.TryGetValue(code, out var list)) return;
            list.RemoveAll(p => string.Equals(p.LocalPath, path, StringComparison.OrdinalIgnoreCase));
            if (list.Count == 0) _pendingPdfUploads.Remove(code);
        }
    }

    // =========================================================================
    // 4. CELL LABELS
    // =========================================================================
    internal static int GetOtherBucketTotalCount(string projectCode)
        => GetCount(projectCode, ProjectFileCategory.TechnicalHse) + GetCount(projectCode, ProjectFileCategory.Other);

    internal static string FormatCellLabel(string projectCode, string category, bool aggregateOther = false)
    {
        bool aggregate = aggregateOther && category == ProjectFileCategory.Other;
        int count = aggregate ? GetOtherBucketTotalCount(projectCode) : GetCount(projectCode, category);
        int pendingCount = GetPendingCount(projectCode, category, aggregateOther);
        bool pending = pendingCount > 0;
        bool cached = aggregate
            ? HasCachedCount(projectCode, ProjectFileCategory.Other) || HasCachedCount(projectCode, ProjectFileCategory.TechnicalHse)
            : HasCachedCount(projectCode, category);
        if (ServerEnvironment.IsOffline && !cached && !pending) return "—";
        if (count <= 0 && pending) return pendingCount > 1 ? $"◷ Pending ({pendingCount})" : "◷ Pending";
        if (count <= 0) return "↑ Upload";
        string preview = count == 1 ? "▸ Preview" : $"▸ Preview ({count})";
        return pending ? $"{preview} (+{pendingCount} pending)" : preview;
    }

    internal static void ApplyFileLabels(IEnumerable<ProjectRecord> records)
    {
        foreach (var r in records)
        {
            string code = r.ProjectCode;
            var d = r.ProjectDetails;
            if (d == null) continue;
            if (string.IsNullOrWhiteSpace(code))
            {
                d.ProjectLetterFile = d.ProjectReportFile = d.OtherFilesFile = string.Empty;
                continue;
            }
            d.ProjectLetterFile = FormatCellLabel(code, ProjectFileCategory.Letter);
            d.ProjectReportFile = FormatCellLabel(code, ProjectFileCategory.Report);
            d.OtherFilesFile = FormatCellLabel(code, ProjectFileCategory.Other, aggregateOther: true);
        }
    }

    /// <summary>Rewrites only one file cell (caller must be on the Excel macro thread).</summary>
    internal static void UpdateSingleRowCellLabel(dynamic ws, string tableName, string projectCode, string category)
    {
        try
        {
            dynamic table = ws.ListObjects[tableName];
            dynamic? body = table.DataBodyRange;
            if (body == null) return;

            object? headerRaw = table.HeaderRowRange.Value2;
            if (headerRaw is not object[,] headers) return;
            int lo = headers.GetLowerBound(1), hi = headers.GetUpperBound(1);
            int codeIdx = -1, fileIdx = -1;
            string fileHeader = category == ProjectFileCategory.TechnicalHse ? "Other Files" : GetHeader(category);
            for (int c = lo; c <= hi; c++)
            {
                string h = Convert.ToString(headers[headers.GetLowerBound(0), c])?.Trim() ?? string.Empty;
                if (codeIdx < 0 && h.Equals(ProjectCodeHeader, StringComparison.OrdinalIgnoreCase)) codeIdx = c - lo + 1;
                if (fileIdx < 0 && h.Equals(fileHeader, StringComparison.OrdinalIgnoreCase)) fileIdx = c - lo + 1;
            }
            if (codeIdx < 0 || fileIdx < 0) return;

            object? codesRaw = body.Columns[codeIdx].Value2;
            string target = Key(projectCode);
            int rowIdx = -1;
            if (codesRaw is object[,] codes)
            {
                int rl = codes.GetLowerBound(0), ru = codes.GetUpperBound(0), cl = codes.GetLowerBound(1);
                for (int r = rl; r <= ru; r++)
                {
                    if (string.Equals(Key(Convert.ToString(codes[r, cl])), target, StringComparison.OrdinalIgnoreCase))
                    { rowIdx = r - rl + 1; break; }
                }
            }
            else if (string.Equals(Key(Convert.ToString(codesRaw)), target, StringComparison.OrdinalIgnoreCase)) rowIdx = 1;
            if (rowIdx < 0) return;

            using var _ = SheetOperations.Freeze();
            dynamic cell = body.Cells[rowIdx, fileIdx];
            bool other = category is ProjectFileCategory.TechnicalHse or ProjectFileCategory.Other;
            string label = FormatCellLabel(projectCode, other ? ProjectFileCategory.Other : category, aggregateOther: other);
            cell.Value2 = label;
            FileButtonCellStyler.StyleSingleCell(cell, ClassifyCellLabel(label));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Cell label update failed for '{projectCode}': {ex.Message}");
        }
    }

    /// <summary>Refreshes one file cell on every project sheet plus Project Summary (Excel macro thread).</summary>
    internal static void UpdateFileCellLabelsAcrossWorkbook(object? wbObj, string projectCode, string category)
    {
        if (wbObj == null || string.IsNullOrWhiteSpace(projectCode)) return;
        foreach (var sheet in SheetMapper.ProjectSheets)
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
            if (ws != null) UpdateSingleRowCellLabel(ws, sheet.TableName, projectCode, category);
        }
        SheetMapper.RefreshSummaryFileCellIfShowing(wbObj, projectCode, category);
    }

    // =========================================================================
    // 6. BUTTON STYLING
    // =========================================================================
    internal static FileButtonState ClassifyCellLabel(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return FileButtonState.Empty;
        string t = text.Trim();
        if (t == "—") return FileButtonState.Offline;
        if (t.Contains("Pending", StringComparison.OrdinalIgnoreCase)) return FileButtonState.Pending;
        if (t.Contains("Preview", StringComparison.OrdinalIgnoreCase)) return FileButtonState.Preview;
        if (t.Contains("Upload", StringComparison.OrdinalIgnoreCase)) return FileButtonState.Upload;
        return FileButtonState.Empty;
    }

    /// <summary>Styles the one-time file columns of a project table as soft-tinted buttons (Excel macro thread).</summary>
    internal static void StyleProjectFileColumns(dynamic ws, string tableName)
    {
        using var _ = SheetOperations.Freeze();
        FileButtonCellStyler.StyleTableColumns(ws, tableName, new[] { "Project Letter", "Project Report", "Other Files" }, (Func<string, FileButtonState>)ClassifyCellLabel);
    }
}
