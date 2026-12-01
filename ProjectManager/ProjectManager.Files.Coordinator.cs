namespace SKSB_App.ProjectManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// PROJECT FILE VAULT COORDINATOR (column <-> category map, count cache, pending PDF-import uploads)
// =========================================================================
internal static class ProjectFilesCoordinator
{
    internal const string ProjectCodeHeader = "Project Code";

    private static readonly (string Header, string Category)[] Map =
    {
        ("Project Letter", ProjectFileCategory.Letter),
        ("Claim Receipts", ProjectFileCategory.ClaimReceipt),
        ("Project Report", ProjectFileCategory.Report),
        ("Other Files",    ProjectFileCategory.Other)
    };

    private static readonly object _sync = new();
    private static Dictionary<string, Dictionary<string, int>> _counts = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, List<string>> _pendingPdfUploads = new(StringComparer.OrdinalIgnoreCase);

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
    // 3. PENDING PDF-IMPORT UPLOADS
    // =========================================================================
    internal static void QueuePdfImportUpload(string projectCode, string pdfFilePath)
    {
        string key = Key(projectCode);
        if (key.Length == 0 || string.IsNullOrWhiteSpace(pdfFilePath)) return;
        lock (_sync)
        {
            if (!_pendingPdfUploads.TryGetValue(key, out var list))
                _pendingPdfUploads[key] = list = new List<string>();
            if (!list.Contains(pdfFilePath, StringComparer.OrdinalIgnoreCase)) list.Add(pdfFilePath);
        }
    }

    internal static bool HasPendingUpload(string projectCode, string category)
    {
        if (category != ProjectFileCategory.Letter) return false;
        lock (_sync) return _pendingPdfUploads.TryGetValue(Key(projectCode), out var list) && list.Count > 0;
    }

    /// <summary>Uploads queued PDFs for projects that were just committed. Never throws.</summary>
    internal static void FlushPendingUploads(IEnumerable<ProjectRecord> savedProjects)
    {
        List<(string Code, List<string> Paths)> work;
        lock (_sync)
        {
            if (_pendingPdfUploads.Count == 0) return;
            var saved = new HashSet<string>(
                (savedProjects ?? Enumerable.Empty<ProjectRecord>()).Select(p => Key(p.ProjectCode)),
                StringComparer.OrdinalIgnoreCase);
            work = _pendingPdfUploads
                .Where(kv => saved.Contains(kv.Key) || ServerSyncCommands.IsSavedProjectCode(kv.Key))
                .Select(kv => (kv.Key, new List<string>(kv.Value)))
                .ToList();
        }
        if (work.Count == 0 || ServerEnvironment.IsOffline) return;

        var uploadedFiles = new List<(string Code, ProjectFileRecord Rec)>();
        var failures = new List<string>();

        foreach (var (code, paths) in work)
        {
            foreach (string path in paths)
            {
                try
                {
                    if (!File.Exists(path))
                    {
                        RemovePending(code, path);
                        continue;
                    }
                    var rec = Task.Run(() => ProjectFileClient.UploadFileAsync(code, ProjectFileCategory.Letter, path, source: "PdfImport"))
                        .GetAwaiter().GetResult();
                    uploadedFiles.Add((code, rec));
                    RemovePending(code, path);
                    IncrementLocalCount(code, ProjectFileCategory.Letter);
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
            list.RemoveAll(p => string.Equals(p, path, StringComparison.OrdinalIgnoreCase));
            if (list.Count == 0) _pendingPdfUploads.Remove(code);
        }
    }

    // =========================================================================
    // 4. CELL LABELS
    // =========================================================================
    internal static string FormatCellLabel(string projectCode, string category)
    {
        int count = GetCount(projectCode, category);
        bool pending = HasPendingUpload(projectCode, category);
        if (ServerEnvironment.IsOffline && !HasCachedCount(projectCode, category) && !pending) return "—";
        if (pending && count == 0) return "Pending Upload";
        if (count <= 0) return "Upload";
        return count == 1 ? "Preview" : $"Preview ({count})";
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
            d.OtherFilesFile = FormatCellLabel(code, ProjectFileCategory.Other);
        }
    }

    // =========================================================================
    // 5. DATE-SCOPED COUNTS & LABELS (ProjectSummaryTable "Claim Receipts")
    // =========================================================================
    private static readonly Dictionary<string, Dictionary<string, int>> _dateCounts = new(StringComparer.OrdinalIgnoreCase);

    private static string DateCountKey(string projectCode, string category) => $"{Key(projectCode)}|{category}";
    private static string DateKey(DateOnly date) => date.ToString("yyyy-MM-dd");

    internal static void RefreshDateCountsFromServer(string projectCode, string category)
    {
        if (ServerEnvironment.IsOffline) return;
        try
        {
            var fresh = Task.Run(() => ProjectFileClient.GetFileCountsByDateAsync(projectCode, category)).GetAwaiter().GetResult();
            lock (_sync) _dateCounts[DateCountKey(projectCode, category)] = new Dictionary<string, int>(fresh, StringComparer.OrdinalIgnoreCase);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Date count refresh failed: {ex.Message}");
        }
    }

    internal static int GetDateCount(string projectCode, string category, DateOnly date)
    {
        lock (_sync)
            return _dateCounts.TryGetValue(DateCountKey(projectCode, category), out var map) && map.TryGetValue(DateKey(date), out int n) ? n : 0;
    }

    internal static void SetDateCount(string projectCode, string category, DateOnly date, int count)
    {
        lock (_sync)
        {
            string key = DateCountKey(projectCode, category);
            if (!_dateCounts.TryGetValue(key, out var map))
                _dateCounts[key] = map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            map[DateKey(date)] = Math.Max(0, count);
        }
    }

    internal static void IncrementDateCount(string projectCode, string category, DateOnly date, int delta = 1)
        => SetDateCount(projectCode, category, date, GetDateCount(projectCode, category, date) + delta);

    internal static string FormatDateCellLabel(string projectCode, string category, DateOnly date)
    {
        bool cached;
        lock (_sync) cached = _dateCounts.ContainsKey(DateCountKey(projectCode, category));
        if (ServerEnvironment.IsOffline && !cached) return "—";
        int count = GetDateCount(projectCode, category, date);
        if (count <= 0) return "Upload";
        return count == 1 ? "Preview" : $"Preview ({count})";
    }

    internal static void ApplySummaryFileLabels(string projectCode, IEnumerable<ProjectSummaryRow> rows)
    {
        foreach (var row in rows)
            row.ClaimReceiptsFile = FormatDateCellLabel(projectCode, ProjectFileCategory.ClaimReceipt, row.Date);
    }

    /// <summary>Rewrites one "Claim Receipts" cell of the summary row matching <paramref name="date"/> (Excel macro thread only).</summary>
    internal static void UpdateSummaryRowCellLabel(dynamic ws, string tableName, DateOnly date, string projectCode, string category)
    {
        try
        {
            dynamic table = ws.ListObjects[tableName];
            dynamic? body = table.DataBodyRange;
            if (body == null) return;

            object? headerRaw = table.HeaderRowRange.Value2;
            if (headerRaw is not object[,] headers) return;
            int lo = headers.GetLowerBound(1), hi = headers.GetUpperBound(1);
            int dateIdx = -1, fileIdx = -1;
            string fileHeader = GetHeader(category);
            for (int c = lo; c <= hi; c++)
            {
                string h = Convert.ToString(headers[headers.GetLowerBound(0), c])?.Trim() ?? string.Empty;
                if (dateIdx < 0 && h.Equals("Date", StringComparison.OrdinalIgnoreCase)) dateIdx = c - lo + 1;
                if (fileIdx < 0 && h.Equals(fileHeader, StringComparison.OrdinalIgnoreCase)) fileIdx = c - lo + 1;
            }
            if (dateIdx < 0 || fileIdx < 0) return;

            object? datesRaw = body.Columns[dateIdx].Value2;
            int rowIdx = -1;
            if (datesRaw is object[,] dates)
            {
                int rl = dates.GetLowerBound(0), ru = dates.GetUpperBound(0), cl = dates.GetLowerBound(1);
                for (int r = rl; r <= ru; r++)
                {
                    if (TryParseDate(dates[r, cl], out var d) && d == date) { rowIdx = r - rl + 1; break; }
                }
            }
            else if (TryParseDate(datesRaw, out var single) && single == date) rowIdx = 1;
            if (rowIdx < 0) return;

            using var _ = SheetOperations.Freeze();
            body.Cells[rowIdx, fileIdx].Value2 = FormatDateCellLabel(projectCode, category, date);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Summary cell label update failed for '{projectCode}' {date:yyyy-MM-dd}: {ex.Message}");
        }
    }

    internal static bool TryParseDate(object? raw, out DateOnly date)
    {
        date = default;
        switch (raw)
        {
            case double d: date = DateOnly.FromDateTime(DateTime.FromOADate(d)); return true;
            case DateTime dt: date = DateOnly.FromDateTime(dt); return true;
            case DateOnly dOnly: date = dOnly; return true;
            case string s: return DateOnly.TryParse(s, out date);
            default: return false;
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
            string fileHeader = GetHeader(category);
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
            body.Cells[rowIdx, fileIdx].Value2 = FormatCellLabel(projectCode, category);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Cell label update failed for '{projectCode}': {ex.Message}");
        }
    }
}
