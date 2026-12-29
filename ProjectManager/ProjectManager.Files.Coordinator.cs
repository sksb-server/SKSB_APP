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
    internal const string FilesHeader = "Source";

    private static readonly object _sync = new();
    private static Dictionary<string, Dictionary<string, int>> _counts = new(StringComparer.OrdinalIgnoreCase);
    // Pending uploads keyed by project code (saved-row queue; the new-row queue and server cache are unused).
    private static readonly PendingFileListMap<string, string, string, PendingProjectFile> _pendingPdfUploads
        = new(StringComparer.OrdinalIgnoreCase, StringComparer.OrdinalIgnoreCase);

    private static string Key(string? code) => (code ?? string.Empty).Trim();

    // =========================================================================
    // 1b. CELL GUIDE SOURCE TAB PROVIDER
    // =========================================================================
    internal static void RegisterSourceTabProvider()
    {
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterSourceTabProvider(SheetMapper.GeneralTableName, ProvideProjectSources);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterSourceTabProvider(SheetMapper.InternalTableName, ProvideProjectSources);
    }

    internal static void UnregisterSourceTabProvider()
    {
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterSourceTabProvider(SheetMapper.GeneralTableName);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterSourceTabProvider(SheetMapper.InternalTableName);
    }

    /// <summary>Names the owning manager for cross-manager / calculated metric columns and hides the file card there. Macro thread.</summary>
    private static void ProvideProjectSources(dynamic sheet, dynamic cell, dynamic table, SKSB_App.Core.RuntimeUI.Guide.CellGuideSnapshot snap)
    {
        static void Set(SKSB_App.Core.RuntimeUI.Guide.CellGuideSnapshot s, string origin, string note, string reason)
        {
            s.OriginDisplayName = origin;
            s.SourceSummaryNote = note;
            s.ShowSourceFilesCard = false;
            s.SourceFilesHiddenReason = reason;
        }

        string h = (snap.ColumnHeader ?? string.Empty).Trim();
        switch (h.ToLowerInvariant())
        {
            case "workers":
            case "vehicles":
                Set(snap, "Schedule Manager", "Read-only: derived from Schedule Manager (daily_project_schedules); edit in Schedule Manager.",
                    "Crew and vehicle assignments are edited in Schedule Manager, not uploaded project files.");
                break;
            case "days worked":
            case "total hours":
            case "total overtime hours":
                Set(snap, "Schedule Manager", "Rolled up from Schedule Manager attendance and daily schedules.",
                    "Calculated from Schedule Manager records — files are not attached to this metric.");
                break;
            case "labour cost":
                Set(snap, "Schedule Manager", "Calculated from Schedule Manager attendance × effective staff salary.",
                    "Calculated from attendance and salary records — files are not attached to this metric.");
                break;
            case "total odometer":
            case "fuel cost":
                Set(snap, "Vehicle Manager", "Rolled up from Vehicle Manager odometer / fuel logs.",
                    "Calculated from Vehicle Manager records — files are not attached to this metric.");
                break;
            case "claim cost":
            case "actual return":
                Set(snap, "Claim Manager", "Rolled up from linked claims in Claim Manager.",
                    "Calculated from Claim Manager records — files are not attached to this metric.");
                break;
            case "parts cost":
            case "materials cost":
            case "tool cost":
                Set(snap, "Inventory Manager", "Rolled up from Inventory Manager check-outs linked to this project.",
                    "Calculated from Inventory Manager records — files are not attached to this metric.");
                break;
            case "parts used":
                Set(snap, "Inventory Manager", "Read-only: rolled up from Inventory Manager parts check-outs linked to this project (Item Name × Qty [UOM]).",
                    "Calculated from Inventory Manager records — files are not attached to this metric.");
                break;
            case "materials used":
                Set(snap, "Inventory Manager", "Read-only: rolled up from Inventory Manager materials check-outs linked to this project (Item Name × Qty [UOM]).",
                    "Calculated from Inventory Manager records — files are not attached to this metric.");
                break;
            case "actual project cost":
            case "profit / margin":
                Set(snap, "Project Manager", "Calculated from other columns in this project row.",
                    "Calculated formula metric — files are not attached to this metric.");
                break;
            case "reference no":
            case "source":
                snap.ShowSourceFilesCard = true;
                break;
            default:
                if (snap.LinkedFile == null && snap.OriginalSourceFile == null
                    && string.IsNullOrWhiteSpace(snap.LiveOriginKind) && string.IsNullOrWhiteSpace(snap.OriginDisplayName))
                    snap.OriginDisplayName = "Project Manager";
                break;
        }
    }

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

    internal static bool HasAnyCachedCount(string projectCode)
    {
        lock (_sync) return _counts.TryGetValue(Key(projectCode), out var cats) && cats.Count > 0;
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
        if (count <= 0) return "↑ Add Files";
        return $"📁 Open ({count})";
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
        _pendingPdfUploads.QueueForSaved(key, new PendingProjectFile(localPath, category, source),
            p => string.Equals(p.LocalPath, localPath, StringComparison.OrdinalIgnoreCase), replaceInPlace: true);
    }

    internal static int GetPendingCount(string projectCode, string category, bool aggregateOther = false)
    {
        bool aggregate = aggregateOther && category == ProjectFileCategory.Other;
        return _pendingPdfUploads.CountForSaved(Key(projectCode), p => aggregate
            ? p.Category is ProjectFileCategory.Other or ProjectFileCategory.TechnicalHse
            : string.Equals(p.Category, category, StringComparison.OrdinalIgnoreCase));
    }

    internal static bool HasAnyPendingUpload(string projectCode) => _pendingPdfUploads.HasPendingForSaved(Key(projectCode));

    internal static bool HasPendingUpload(string projectCode, string category)
        => GetPendingCount(projectCode, category) > 0;

    internal static int GetTotalPendingCount(string projectCode) => _pendingPdfUploads.CountForSaved(Key(projectCode));

    /// <summary>Stamps row-level source and (for letters) Reference No file provenance after an import upload. Never throws.</summary>
    private static void RecordImportProvenance(string code, PendingProjectFile item, ProjectFileRecord rec)
    {
        try
        {
            if (item.Source is not ("ProjectImport" or "OneDriveImport" or "OraclePortal")) return;
            const string table = "AllProjectsTable";
            string user = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
            string displayName = string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.OriginalName : rec.DisplayName;
            string label = item.Source == "ProjectImport" ? "AI PDF Import" : item.Source;
            string? rowKey = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.NormalizeRowKey(code);
            if (rowKey == null) return;
            if (!SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.TryGetRow(table, rowKey, out var rr)
                || string.IsNullOrWhiteSpace(rr.RowSource))
                SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.MarkRowSource(table, rowKey, label, user);

            if (string.Equals(item.Category, ProjectFileCategory.Letter, StringComparison.OrdinalIgnoreCase)
                && !SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.TryGetField(table, rowKey, "Reference No", out _))
                SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.RecordFile(
                    table, rowKey, "Reference No", rec.FileId, displayName, user,
                    SKSB_App.Core.Types.Attributes.FileExtractors.LetterIJob);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Import provenance skipped for '{code}': {ex.Message}");
        }
    }

    /// <summary>Uploads queued files for projects that were just committed. Never throws.</summary>
    internal static void FlushPendingUploads(IEnumerable<ProjectRecord> savedProjects)
    {
        var queued = _pendingPdfUploads.SnapshotSaved();
        if (queued.Count == 0) return;
        var saved = new HashSet<string>(
            (savedProjects ?? Enumerable.Empty<ProjectRecord>()).Select(p => Key(p.ProjectCode)),
            StringComparer.OrdinalIgnoreCase);
        var work = queued
            .Where(kv => saved.Contains(kv.Key) || ServerSyncCommands.IsSavedProjectCode(kv.Key))
            .Select(kv => (Code: kv.Key, Items: kv.Value))
            .ToList();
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
                    RecordImportProvenance(code, item, rec);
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
        => _pendingPdfUploads.RemovePendingForSaved(code, p => string.Equals(p.LocalPath, path, StringComparison.OrdinalIgnoreCase));

    // =========================================================================
    // 4. CELL LABELS
    // =========================================================================
    internal static string FormatProjectFilesLabel(string projectCode)
    {
        int count = GetTotalCount(projectCode);
        int pending = GetTotalPendingCount(projectCode);
        if (ServerEnvironment.IsOffline && !HasAnyCachedCount(projectCode) && pending == 0) return "—";
        if (count <= 0 && pending > 0) return pending > 1 ? $"◷ Pending ({pending})" : "◷ Pending";
        if (count <= 0) return "↑ Add Files";
        string open = $"📁 Open ({count})";
        return pending > 0 ? $"{open} (+{pending})" : open;
    }

    internal static void ApplyFileLabels(IEnumerable<ProjectRecord> records)
    {
        foreach (var r in records)
        {
            string code = r.ProjectCode;
            var d = r.ProjectDetails;
            if (d == null) continue;
            d.Files = string.IsNullOrWhiteSpace(code) ? string.Empty : FormatProjectFilesLabel(code);
        }
    }

    /// <summary>Rewrites only the "Files" cell of one project row (caller must be on the Excel macro thread).</summary>
    internal static void UpdateSingleRowCellLabel(dynamic ws, string tableName, string projectCode)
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
            string fileHeader = FilesHeader;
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
            string label = FormatProjectFilesLabel(projectCode);
            cell.Value2 = label;
            FileButtonCellStyler.StyleSingleCell(cell, ClassifyCellLabel(label));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Cell label update failed for '{projectCode}': {ex.Message}");
        }
    }

    /// <summary>Refreshes one file cell on every project sheet plus Project Summary (Excel macro thread).</summary>
    internal static void UpdateFileCellLabelsAcrossWorkbook(object? wbObj, string projectCode)
    {
        if (wbObj == null || string.IsNullOrWhiteSpace(projectCode)) return;
        foreach (var sheet in SheetMapper.ProjectSheets)
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
            if (ws != null) UpdateSingleRowCellLabel(ws, sheet.TableName, projectCode);
        }
        SheetMapper.RefreshSummaryFileCellIfShowing(wbObj, projectCode);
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
        if (t.Contains("Open", StringComparison.OrdinalIgnoreCase) || t.Contains("Preview", StringComparison.OrdinalIgnoreCase)) return FileButtonState.Preview;
        if (t.Contains("Add Files", StringComparison.OrdinalIgnoreCase) || t.Contains("Upload", StringComparison.OrdinalIgnoreCase)) return FileButtonState.Upload;
        return FileButtonState.Empty;
    }

    /// <summary>Styles the one-time file columns of a project table as soft-tinted buttons (Excel macro thread).</summary>
    internal static void StyleProjectFileColumns(dynamic ws, string tableName)
    {
        using var _ = SheetOperations.Freeze();
        FileButtonCellStyler.StyleTableColumns(ws, tableName, new[] { FilesHeader }, (Func<string, FileButtonState>)ClassifyCellLabel);
    }
}
