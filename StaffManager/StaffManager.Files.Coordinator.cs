namespace SKSB_App.StaffManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>Static description of one staff child table that carries a 'Source File' column.</summary>
internal sealed record StaffFileTableInfo(string ExcelTable, string DbTable, string IdHeader, string Category, string DateHeader, string TypeHeader);

/// <summary>
/// Source files for the staff child tables (VehicleLicensesTable, SkillLicensesTable, WorkPermitsTable, StaffSalaryTable,
/// StaffLeavesTable): caches the server link per (db table, row id), queues local files for unsaved / offline rows and
/// flushes them after 'Save to System'. Mirrors VehicleManager's ComplianceFilesCoordinator; one local file shared by
/// several rows is uploaded once per category.
/// </summary>
internal static class StaffFilesCoordinator
{
    public const string SourceFileHeader = "Source";
    public const string PendingLabel = FileButtonCellStyler.PendingLabel;
    public const string AttachLabel = FileButtonCellStyler.AttachLabel;
    public const string SourceManual = "Manual";

    // =========================================================================
    // 1. TABLE CATALOG & STATE
    // =========================================================================
    internal static readonly StaffFileTableInfo[] Tables =
    {
        new("VehicleLicensesTable", "staff_vehicle_licenses", "Vehicle License ID", StaffFileCategory.VehicleLicense, "Renew Date", "Vehicle License Class"),
        new("SkillLicensesTable", "staff_skill_licenses", "Skill License ID", StaffFileCategory.SkillLicense, "Renew Date", "Skill License Type"),
        new("WorkPermitsTable", "staff_work_permits", "Permit ID", StaffFileCategory.WorkPermit, "Renew Date", "Permit Number"),
        new("StaffSalaryTable", "staff_salaries", "Salary ID", StaffFileCategory.SalaryIncrement, "Date", string.Empty),
        new("StaffLeavesTable", "staff_leaves", "Leave ID", StaffFileCategory.LeaveMc, "Date From", "Leave Type")
    };

    internal static StaffFileTableInfo? FindByExcelTable(string? name)
        => Tables.FirstOrDefault(t => string.Equals(t.ExcelTable, name, StringComparison.OrdinalIgnoreCase));

    private static StaffFileTableInfo? FindByDbTable(string? name)
        => Tables.FirstOrDefault(t => string.Equals(t.DbTable, name, StringComparison.Ordinal));

    private sealed record PendingSourceFile(string LocalPath, string Source, string DbTable, string Signature, long RowId);
    private sealed record ServerSourceFile(long? FileId, string FileName);
    private readonly record struct RowView(string Db, long Id, long StaffId, DateOnly Date, string TypeKey, IStaffSourceFileRow Row);

    // Saved rows keyed (db table, row id); unsaved rows keyed (db table, signature).
    private static readonly PendingFileMap<(string Db, long Id), ServerSourceFile, (string Db, string Signature), PendingSourceFile> _files = new();

    private static bool TryView(object? row, out RowView v)
    {
        switch (row)
        {
            case VehicleLicense l:
                v = new("staff_vehicle_licenses", l.VehicleLicenseID, l.StaffID, l.RenewDate, l.VehicleLicenseClass.ToString(), l); return true;
            case SkillLicense l:
                v = new("staff_skill_licenses", l.SkillLicenseID, l.StaffID, l.RenewDate, l.SkillLicenseType, l); return true;
            case WorkPermit p:
                v = new("staff_work_permits", p.PermitID, p.StaffID, p.RenewDate, p.PermitNumber, p); return true;
            case StaffSalary s:
                v = new("staff_salaries", s.SalaryID, s.StaffID, s.EffectiveDate, string.Empty, s); return true;
            case StaffLeave lv:
                v = new("staff_leaves", lv.LeaveID, lv.StaffID, lv.LeaveDate, lv.LeaveType, lv); return true;
            default:
                v = default; return false;
        }
    }

    internal static IEnumerable<IStaffSourceFileRow> AllRows(StaffRecord s)
    {
        foreach (var l in s.VehicleLicenses ?? new List<VehicleLicense>()) yield return l;
        foreach (var l in s.SkillLicenses ?? new List<SkillLicense>()) yield return l;
        foreach (var p in s.WorkPermits ?? new List<WorkPermit>()) yield return p;
        foreach (var w in s.Salaries ?? new List<StaffSalary>()) yield return w;
        foreach (var l in s.Leaves ?? new List<StaffLeave>()) yield return l;
    }

    /// <summary>Stable identity of a not-yet-saved row: table + staff + date + type/number.</summary>
    internal static string BuildSignature(string dbTable, long staffId, DateOnly date, string? typeKey)
        => $"{dbTable}|{staffId}|{date:yyyyMMdd}|{(typeKey ?? string.Empty).Trim().ToUpperInvariant()}";

    internal static string SignatureOf(object row)
        => TryView(row, out var v) ? BuildSignature(v.Db, v.StaffId, v.Date, v.TypeKey) : string.Empty;

    // =========================================================================
    // 2. SERVER CACHE
    // =========================================================================
    /// <summary>Replaces the cache with every server row id (even those without a file) so <see cref="IsSavedRow"/> works.</summary>
    internal static void RememberServerRows(IEnumerable<StaffRecord>? staff)
    {
        var rows = new List<KeyValuePair<(string Db, long Id), ServerSourceFile>>();
        foreach (var s in staff ?? Enumerable.Empty<StaffRecord>())
            foreach (var row in AllRows(s))
            {
                if (!TryView(row, out var v) || v.Id <= 0) continue;
                rows.Add(new((v.Db, v.Id), ToServerFile(row.SourceFileId, row.SourceFileName)));
            }
        _files.ReplaceServer(rows);
    }

    internal static void RememberSingleRow(string dbTable, long rowId, long? fileId, string fileName)
    {
        if (rowId <= 0) return;
        _files.RememberSavedRow((dbTable, rowId), ToServerFile(fileId, fileName));
    }

    private static ServerSourceFile ToServerFile(long? fileId, string? fileName)
        => fileId is > 0 ? new ServerSourceFile(fileId, fileName ?? string.Empty) : new ServerSourceFile(null, string.Empty);

    internal static bool IsSavedRow(string dbTable, long rowId)
        => rowId > 0 && _files.IsSavedRow((dbTable, rowId));

    internal static (long? FileId, string FileName) GetServerFile(string dbTable, long rowId)
        => rowId > 0 && _files.TryGetServer((dbTable, rowId), out var s) ? (s.FileId, s.FileName) : (null, string.Empty);

    /// <summary>Restores the [JsonIgnore] file link onto rows coming from the sheet / offline snapshot.</summary>
    internal static void RestoreServerFields(object row)
    {
        if (!TryView(row, out var v) || v.Id <= 0) return;
        _files.TryGetServer((v.Db, v.Id), out ServerSourceFile? s);
        if (s?.FileId is > 0 && v.Row.SourceFileId is not > 0)
        {
            v.Row.SourceFileId = s.FileId;
            v.Row.SourceFileName = s.FileName;
        }
    }

    /// <summary>Populate-time: restores server links and writes the 'Source File' label on every child row.</summary>
    internal static void PrepareForPopulate(IEnumerable<StaffRecord> staff)
    {
        lock (_staffFileCacheLock) _staffFileCache.Clear();
        foreach (var s in staff)
            foreach (var row in AllRows(s))
            {
                RestoreServerFields(row);
                row.SourceFileDisplay = DisplayFor(row);
            }
    }

    // =========================================================================
    // 3. CELL LABELS & STYLING
    // =========================================================================
    internal static string DisplayFor(object row)
    {
        if (!TryView(row, out var v)) return string.Empty;
        if (v.Row.SourceFileId is > 0)
            return "▸ " + (string.IsNullOrWhiteSpace(v.Row.SourceFileName) ? $"File #{v.Row.SourceFileId}" : v.Row.SourceFileName);
        if (HasPendingFor(v.Db, v.Id, BuildSignature(v.Db, v.StaffId, v.Date, v.TypeKey))) return PendingLabel;
        bool hasIdentity = v.Id > 0 || v.StaffId > 0;
        if (hasIdentity && !IsSavedRow(v.Db, v.Id) && !IsExemptRow(row)) return FileButtonCellStyler.DraftAttachLabel;
        return hasIdentity ? AttachLabel : string.Empty;
    }

    /// <summary>Rows that never require a Source File (Annual / Unpaid leaves).</summary>
    internal static bool IsExemptRow(object row)
        => row is StaffLeave lv && StaffLeave.IsFileExemptLeaveType(lv.LeaveType);

    /// <summary>True when the row has a server Source File, a server file-cache hit, or a queued pending upload.</summary>
    internal static bool HasProofFor(object row)
    {
        if (!TryView(row, out var v)) return false;
        return v.Row.SourceFileId is > 0
               || GetServerFile(v.Db, v.Id).FileId is > 0
               || HasPendingFor(v.Db, v.Id, BuildSignature(v.Db, v.StaffId, v.Date, v.TypeKey));
    }

    internal static FileButtonState ClassifyCellLabel(string? text) => FileButtonCellStyler.ClassifyDefault(text);

    internal static void StyleSourceFileColumn(dynamic ws, string tableName)
    {
        using var _ = SheetOperations.Freeze();
        FileButtonCellStyler.StyleTableColumns(ws, tableName, new[] { SourceFileHeader }, (Func<string, FileButtonState>)ClassifyCellLabel);
    }

    // =========================================================================
    // 4. QUEUE
    // =========================================================================
    internal static void QueueForNewRow(string dbTable, long staffId, DateOnly date, string? typeKey, string localPath, string source)
    {
        string sig = BuildSignature(dbTable, staffId, date, typeKey);
        _files.QueueForNew((dbTable, sig), new PendingSourceFile(localPath, source, dbTable, sig, 0));
        AppLogger.Info($"[StaffFiles] Queued '{Path.GetFileName(localPath)}' for new {dbTable} row ({sig}).");
    }

    internal static void QueueForSavedRow(string dbTable, long rowId, string localPath, string source)
    {
        _files.QueueForSaved((dbTable, rowId), new PendingSourceFile(localPath, source, dbTable, string.Empty, rowId));
        AppLogger.Info($"[StaffFiles] Queued '{Path.GetFileName(localPath)}' for {dbTable} {rowId} ({source}).");
    }

    internal static bool HasPendingFor(string dbTable, long rowId, string signature)
        => rowId > 0 && _files.IsSavedRow((dbTable, rowId))
            ? _files.HasPendingForSaved((dbTable, rowId))
            : _files.HasPendingForNew((dbTable, signature));

    internal static void RemovePending(string dbTable, long rowId, string signature)
    {
        if (rowId > 0) _files.RemovePendingForSaved((dbTable, rowId));
        else _files.RemovePendingForNew((dbTable, signature));
    }

    internal static bool HasPendingFor(object row)
        => TryView(row, out var v) && HasPendingFor(v.Db, v.Id, BuildSignature(v.Db, v.StaffId, v.Date, v.TypeKey));

    // =========================================================================
    // 5. FLUSH (after a successful save; one upload per unique local file + category)
    // =========================================================================
    /// <summary>Uploads queued files and links them to the saved rows. Returns the number of rows linked.</summary>
    internal static int FlushPendingUploads(IEnumerable<StaffRecord>? serverStaff)
    {
        if (ServerEnvironment.IsOffline) return 0;

        var snapshot = _files.SnapshotSaved().Select(kv => kv.Value)
            .Concat(_files.SnapshotNew().Select(kv => kv.Value)).ToList();
        if (snapshot.Count == 0) return 0;

        var rows = new List<RowView>();
        foreach (var s in serverStaff ?? Enumerable.Empty<StaffRecord>())
            foreach (var row in AllRows(s))
                if (TryView(row, out var v) && v.Id > 0) rows.Add(v);

        var byKey = rows.GroupBy(r => (r.Db, r.Id)).ToDictionary(g => g.Key, g => g.First());
        var used = new HashSet<(string, long)>();
        var matches = new List<(PendingSourceFile Item, RowView Row)>();
        var unmatched = new List<PendingSourceFile>();
        var failures = new List<string>();
        int linked = 0;

        foreach (var p in snapshot.Where(p => p.RowId > 0))
        {
            if (byKey.TryGetValue((p.DbTable, p.RowId), out var row) && used.Add((row.Db, row.Id))) matches.Add((p, row));
            else unmatched.Add(p);
        }

        var bySig = rows.Where(r => r.Row.SourceFileId is not > 0).ToList();
        foreach (var p in snapshot.Where(p => p.RowId <= 0))
        {
            var row = bySig.FirstOrDefault(r => r.Db == p.DbTable && !used.Contains((r.Db, r.Id))
                && BuildSignature(r.Db, r.StaffId, r.Date, r.TypeKey) == p.Signature);
            if (row.Id > 0) { used.Add((row.Db, row.Id)); matches.Add((p, row)); }
            else unmatched.Add(p);
        }

        foreach (var group in matches.GroupBy(m => (Path: m.Item.LocalPath.ToUpperInvariant(), Cat: FindByDbTable(m.Item.DbTable)?.Category ?? StaffFileCategory.PersonalFile)))
        {
            var items = group.ToList();
            string localPath = items[0].Item.LocalPath;
            string fileName = Path.GetFileName(localPath);
            try
            {
                if (!File.Exists(localPath))
                {
                    foreach (var m in items) Remove(m.Item);
                    failures.Add($"'{fileName}' no longer exists on this PC ({items.Count} row(s)).");
                    continue;
                }

                var staffIds = items.Select(m => m.Row.StaffId).Where(id => id > 0).Distinct().ToList();
                long? staffId = staffIds.Count == 1 ? staffIds[0] : null;
                DateOnly minDate = items.Min(m => m.Row.Date);

                var rec = Task.Run(() => StaffFileClient.UploadFileAsync(group.Key.Cat, localPath,
                    staffId: staffId, source: items[0].Item.Source, documentDate: minDate)).GetAwaiter().GetResult();

                foreach (var m in items)
                {
                    if (ServerSyncCommands.AttachSourceFileToSavedRow(m.Row.Db, m.Row.Id, rec.FileId, out _))
                    {
                        Remove(m.Item);
                        linked++;
                    }
                    else failures.Add($"{m.Row.Db} {m.Row.Id} no longer exists on the server.");
                }
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Warn($"[StaffFiles] Auto-upload of '{fileName}' failed: {root.Message}");
                failures.Add($"{fileName}: {root.Message}");
            }
        }

        AppLogger.Info($"[StaffFiles] Flush: {linked} row(s) linked, {failures.Count} failed, {unmatched.Count} unmatched.");
        if (failures.Count > 0 || unmatched.Count > 0) NotifyFlush(linked, failures, unmatched.Count);
        return linked;
    }

    private static void NotifyFlush(int linked, List<string> failures, int unmatchedCount)
    {
        string msg = (linked > 0 ? $"{linked} row(s) were linked to their source file.\n\n" : string.Empty)
            + (failures.Count > 0 ? $"{failures.Count} source file upload(s) failed:\n" + string.Join("\n", failures.Select(f => "• " + f)) + "\n\n" : string.Empty)
            + (unmatchedCount > 0 ? $"{unmatchedCount} queued file(s) could not be matched to a saved row and remain pending. " +
                                     "Use the 'Source File' cell to attach them manually." : string.Empty);
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(msg.TrimEnd(), "Staff Source Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        });
    }

    private static void Remove(PendingSourceFile item)
    {
        if (item.RowId > 0) _files.RemovePendingForSaved((item.DbTable, item.RowId), item);
        else _files.RemovePendingForNew((item.DbTable, item.Signature), item);
    }

    // =========================================================================
    // 6. UPLOAD + LINK (single saved row)
    // =========================================================================
    internal static bool TryUploadAndLinkSingle(string dbTable, long rowId, long staffId, DateOnly date, string localPath,
        string source, long? existingFileId, out string error)
    {
        error = string.Empty;
        var info = FindByDbTable(dbTable);
        if (info == null) { error = $"unsupported table '{dbTable}'."; return false; }

        StaffFileRecord rec;
        try
        {
            rec = existingFileId is > 0
                ? Task.Run(() => StaffFileClient.UpdateFileContentAsync(existingFileId.Value, localPath)).GetAwaiter().GetResult()
                : Task.Run(() => StaffFileClient.UploadFileAsync(info.Category, localPath,
                    staffId: staffId > 0 ? staffId : null, source: source, documentDate: date)).GetAwaiter().GetResult();
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException ae ? ae.GetBaseException() : ex;
            AppLogger.Warn($"[StaffFiles] Upload/link failed for {dbTable} row {rowId}: {root.Message}");
            error = root.Message;
            return false;
        }

        if (!ServerSyncCommands.AttachSourceFileToSavedRow(dbTable, rowId, rec.FileId, out _))
        {
            error = $"{dbTable} row {rowId} was not found on the server (file uploaded as #{rec.FileId}).";
            return false;
        }
        return true;
    }

    // =========================================================================
    // 7. CELL GUIDE SOURCE TAB PROVIDER
    // =========================================================================
    private sealed record StaffFileSummary(long FileId, string Category, string DisplayName, DateTime? DocumentDate);

    private static readonly Dictionary<long, (DateTime FetchedUtc, List<StaffFileSummary> Files)> _staffFileCache = new();
    private static readonly object _staffFileCacheLock = new();
    private static readonly TimeSpan StaffFileCacheTtl = TimeSpan.FromMinutes(2);

    private const string StaffFilesSql = @"
SELECT file_id AS FileId, category AS Category,
       COALESCE(NULLIF(TRIM(display_name), ''), NULLIF(TRIM(original_name), ''), 'File #' || file_id::text) AS DisplayName,
       document_date AS DocumentDate
FROM (
    SELECT file_id, category, display_name, original_name, document_date,
           ROW_NUMBER() OVER (PARTITION BY category ORDER BY document_date DESC NULLS LAST, file_id DESC) AS rn
    FROM public.staff_files
    WHERE staff_id = @StaffId AND is_deleted = FALSE
) ranked
WHERE rn <= 3
ORDER BY category, document_date DESC NULLS LAST, file_id DESC;";

    internal static void RegisterSourceTabProvider()
    {
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterSourceTabProvider(SheetMapper.MasterTableName, ProvideMasterStaffSources);
        foreach (var info in Tables)
            SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterSourceTabProvider(info.ExcelTable, ProvideChildTableSources);
    }

    internal static void UnregisterSourceTabProvider()
    {
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterSourceTabProvider(SheetMapper.MasterTableName);
        foreach (var info in Tables)
            SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterSourceTabProvider(info.ExcelTable);
    }

    private static List<StaffFileSummary> GetStaffFiles(long staffId)
    {
        if (staffId <= 0) return new List<StaffFileSummary>();
        lock (_staffFileCacheLock)
        {
            if (_staffFileCache.TryGetValue(staffId, out var hit) && DateTime.UtcNow - hit.FetchedUtc < StaffFileCacheTtl)
                return hit.Files;
        }

        var files = new List<StaffFileSummary>();
        try
        {
            if (ServerEnvironment.IsOnline)
                files = new PostgreSqlService().Query<StaffFileSummary>(StaffFilesSql, new { StaffId = staffId }).ToList();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffFiles] Source tab lookup failed for staff {staffId}: {ex.Message}");
            files = new List<StaffFileSummary>();
        }

        lock (_staffFileCacheLock) _staffFileCache[staffId] = (DateTime.UtcNow, files);
        return files;
    }

    private static bool TryReadRowText(dynamic table, dynamic cell, string headerName, out string value)
    {
        value = string.Empty;
        try
        {
            object? headers = table.HeaderRowRange.Value2;
            if (headers is not object[,] h) return false;
            string want = headerName.Trim().ToLowerInvariant();
            int col = -1;
            for (int c = h.GetLowerBound(1); c <= h.GetUpperBound(1); c++)
                if ((h[h.GetLowerBound(0), c]?.ToString() ?? string.Empty).Trim().ToLowerInvariant() == want) { col = c - h.GetLowerBound(1); break; }
            if (col < 0) return false;

            int firstCol = (int)table.Range.Column;
            int row = (int)cell.Row;
            object? v = table.Parent.Cells[row, firstCol + col].Value2;
            value = v?.ToString()?.Trim() ?? string.Empty;
            return true;
        }
        catch { return false; }
    }

    private static bool TryReadRowLong(dynamic table, dynamic cell, string headerName, out long value)
    {
        value = 0;
        if (!TryReadRowText(table, cell, headerName, out string text)) return false;
        if (long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out value)) return true;
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double d)) { value = (long)d; return true; }
        return false;
    }

    private static string FileCategoryLabel(string category) => StaffFileCategory.GetDisplayLabel(category);

    private static SKSB_App.Core.RuntimeUI.Guide.SourceJumpItem OpenFileJump(string label, string? preview, long fileId)
        => new(label, preview, null, null, null, null, () => StaffFileActionOverlay.OpenServerFile(fileId, label), "Open File");

    private static string PreviewFor(StaffFileSummary f)
        => FileCategoryLabel(f.Category) + (f.DocumentDate != null ? $" · {f.DocumentDate:yyyy-MM-dd}" : string.Empty);

    private static bool LooksLikeMc(string leaveType)
        => leaveType.Contains("MC", StringComparison.OrdinalIgnoreCase) || leaveType.Contains("Medical", StringComparison.OrdinalIgnoreCase);

    private static void ProvideChildTableSources(dynamic sheet, dynamic cell, dynamic table, SKSB_App.Core.RuntimeUI.Guide.CellGuideSnapshot snap)
    {
        try
        {
            var info = FindByExcelTable(snap.TableName);
            if (info == null) return;

            TryReadRowLong(table, cell, info.IdHeader, out long rowId);
            TryReadRowLong(table, cell, "Staff ID", out long staffId);
            string categoryLabel = FileCategoryLabel(info.Category);
            string leaveType = string.Empty;
            bool isLeaves = info.ExcelTable == "StaffLeavesTable";
            if (isLeaves) TryReadRowText(table, cell, info.TypeHeader, out leaveType);

            var (fileIdOpt, fileName) = GetServerFile(info.DbTable, rowId);
            if (fileIdOpt is > 0)
            {
                long fileId = fileIdOpt.Value;
                string label = string.IsNullOrWhiteSpace(fileName) ? $"File #{fileId}" : fileName;
                snap.LinkedFile = new SKSB_App.Core.RuntimeUI.Guide.SourceFileItem(label, fileId, null, false, null);
                snap.EntityIdForFileTree = fileId.ToString(CultureInfo.InvariantCulture);
                snap.ShowSourceFilesCard = true;
                snap.OriginDisplayName = $"Staff Files ({categoryLabel})";
                snap.SourceSummaryNote = $"Linked directly to this row via {info.DbTable}.source_file_id.";
                snap.SourceJumps.Add(OpenFileJump(label, categoryLabel, fileId));
                return;
            }

            if (isLeaves && rowId > 0 && rowId < StaffLeave.ManualLeaveIdFloor)
            {
                snap.OriginDisplayName = SKSB_App.Core.Types.Attributes.ExternalSystems.SqlPayroll;
                snap.SourceSummaryNote = "Imported from SQL Payroll (no uploaded file required for Annual/Unpaid leave).";
                if (staffId > 0 && LooksLikeMc(leaveType))
                {
                    foreach (var f in GetStaffFiles(staffId).Where(f => f.Category == StaffFileCategory.LeaveMc).Take(3))
                        snap.SourceJumps.Add(OpenFileJump(f.DisplayName, PreviewFor(f), f.FileId));
                }
                else
                {
                    snap.ShowSourceFilesCard = false;
                    snap.SourceFilesHiddenReason = "Imported from SQL Payroll — files are only attached for MC / medical leaves.";
                }
                return;
            }

            snap.OriginDisplayName = $"Staff Files ({categoryLabel})";
            var candidates = new List<StaffFileSummary>();
            if (staffId > 0 && (!isLeaves || LooksLikeMc(leaveType)))
                candidates = GetStaffFiles(staffId).Where(f => f.Category == info.Category).Take(3).ToList();

            if (candidates.Count > 0)
            {
                foreach (var f in candidates) snap.SourceJumps.Add(OpenFileJump(f.DisplayName, PreviewFor(f), f.FileId));
                snap.SourceSummaryNote = "Not linked to this row yet. Double-click the Source column to link one, or open a recent file below.";
            }
            else
            {
                snap.SourceSummaryNote = "No file linked yet. Double-click the Source column to attach one.";
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffFiles] ProvideChildTableSources failed: {ex.Message}");
        }
    }

    private static void ProvideMasterStaffSources(dynamic sheet, dynamic cell, dynamic table, SKSB_App.Core.RuntimeUI.Guide.CellGuideSnapshot snap)
    {
        try
        {
            string header = snap.ColumnHeader?.Trim().ToLowerInvariant() ?? string.Empty;
            string[] categories;
            string? note = null;
            bool hide = false;
            switch (header)
            {
                case "staff id":
                case "review status":
                    categories = new[] { StaffFileCategory.PersonalFile }; hide = true;
                    note = "System ID / approval workflow field — no source file.";
                    break;
                case "ic number": case "passport number": case "passport expiry date": case "nationality": case "staff name": case "short name":
                    categories = new[] { StaffFileCategory.IcPassport, StaffFileCategory.PersonalFile }; break;
                case "bank name": case "bank account": case "epf no": case "socso no": case "tax no":
                    categories = new[] { StaffFileCategory.Payslip, StaffFileCategory.PersonalFile, StaffFileCategory.HrLetter }; break;
                case "current salary":
                    categories = new[] { StaffFileCategory.SalaryIncrement, StaffFileCategory.Payslip, StaffFileCategory.HrLetter };
                    note = "Latest effective salary from StaffSalaryTable (backed by Salary Increment / Payslip files)."; break;
                case "join date": case "resign date": case "contract status": case "job title": case "department": case "company": case "al entitlement": case "mc entitlement":
                    categories = new[] { StaffFileCategory.HrLetter, StaffFileCategory.PersonalFile }; break;
                case "phone number": case "nickname": case "email": case "app username": case "fallback access":
                    categories = new[] { StaffFileCategory.PersonalFile }; break;
                default:
                    categories = new[] { StaffFileCategory.PersonalFile, StaffFileCategory.HrLetter, StaffFileCategory.IcPassport }; break;
            }

            if (hide)
            {
                snap.ShowSourceFilesCard = false;
                snap.SourceFilesHiddenReason = note;
                return;
            }

            TryReadRowLong(table, cell, "Staff ID", out long staffId);
            snap.OriginDisplayName = $"Staff Files — {FileCategoryLabel(categories[0])}";
            if (!string.IsNullOrWhiteSpace(note)) snap.SourceSummaryNote = note;
            if (staffId <= 0) return;

            var matches = GetStaffFiles(staffId)
                .Where(f => Array.IndexOf(categories, f.Category) >= 0)
                .OrderBy(f => Array.IndexOf(categories, f.Category))
                .ThenByDescending(f => f.DocumentDate ?? DateTime.MinValue)
                .ThenByDescending(f => f.FileId)
                .Take(3).ToList();

            if (matches.Count > 0)
            {
                var first = matches[0];
                snap.LinkedFile = new SKSB_App.Core.RuntimeUI.Guide.SourceFileItem(first.DisplayName, first.FileId, null, false, FileCategoryLabel(first.Category));
                snap.EntityIdForFileTree = first.FileId.ToString(CultureInfo.InvariantCulture);
                snap.ShowSourceFilesCard = true;
                foreach (var f in matches) snap.SourceJumps.Add(OpenFileJump(f.DisplayName, PreviewFor(f), f.FileId));
            }
            else
            {
                const string none = "No matching files found in Staff Files for this staff.";
                snap.SourceSummaryNote = string.IsNullOrWhiteSpace(snap.SourceSummaryNote) ? none : snap.SourceSummaryNote + " " + none;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffFiles] ProvideMasterStaffSources failed: {ex.Message}");
        }
    }
}
