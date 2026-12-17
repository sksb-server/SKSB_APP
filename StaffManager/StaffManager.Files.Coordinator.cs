namespace SKSB_App.StaffManager;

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
    public const string SourceFileHeader = "Source File";
    public const string PendingLabel = "◷ Pending Upload";
    public const string AttachLabel = "↑ Attach";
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
        new("StaffLeavesTable", "staff_leaves", "Leave ID", StaffFileCategory.LeaveMc, "Date", "Leave Type")
    };

    internal static StaffFileTableInfo? FindByExcelTable(string? name)
        => Tables.FirstOrDefault(t => string.Equals(t.ExcelTable, name, StringComparison.OrdinalIgnoreCase));

    private static StaffFileTableInfo? FindByDbTable(string? name)
        => Tables.FirstOrDefault(t => string.Equals(t.DbTable, name, StringComparison.Ordinal));

    private sealed record PendingSourceFile(string LocalPath, string Source, string DbTable, string Signature, long RowId);
    private sealed record ServerSourceFile(long? FileId, string FileName);
    private readonly record struct RowView(string Db, long Id, long StaffId, DateOnly Date, string TypeKey, IStaffSourceFileRow Row);

    private static readonly object _sync = new();
    private static readonly List<PendingSourceFile> _pending = new();
    private static readonly Dictionary<(string Db, long Id), ServerSourceFile> _server = new();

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
        lock (_sync)
        {
            _server.Clear();
            foreach (var s in staff ?? Enumerable.Empty<StaffRecord>())
                foreach (var row in AllRows(s))
                {
                    if (!TryView(row, out var v) || v.Id <= 0) continue;
                    _server[(v.Db, v.Id)] = ToServerFile(row.SourceFileId, row.SourceFileName);
                }
        }
    }

    internal static void RememberSingleRow(string dbTable, long rowId, long? fileId, string fileName)
    {
        if (rowId <= 0) return;
        lock (_sync) _server[(dbTable, rowId)] = ToServerFile(fileId, fileName);
    }

    private static ServerSourceFile ToServerFile(long? fileId, string? fileName)
        => fileId is > 0 ? new ServerSourceFile(fileId, fileName ?? string.Empty) : new ServerSourceFile(null, string.Empty);

    internal static bool IsSavedRow(string dbTable, long rowId)
    {
        lock (_sync) return rowId > 0 && _server.ContainsKey((dbTable, rowId));
    }

    internal static (long? FileId, string FileName) GetServerFile(string dbTable, long rowId)
    {
        lock (_sync)
            return rowId > 0 && _server.TryGetValue((dbTable, rowId), out var s) ? (s.FileId, s.FileName) : (null, string.Empty);
    }

    /// <summary>Restores the [JsonIgnore] file link onto rows coming from the sheet / offline snapshot.</summary>
    internal static void RestoreServerFields(object row)
    {
        if (!TryView(row, out var v) || v.Id <= 0) return;
        ServerSourceFile? s;
        lock (_sync) _server.TryGetValue((v.Db, v.Id), out s);
        if (s?.FileId is > 0 && v.Row.SourceFileId is not > 0)
        {
            v.Row.SourceFileId = s.FileId;
            v.Row.SourceFileName = s.FileName;
        }
    }

    /// <summary>Populate-time: restores server links and writes the 'Source File' label on every child row.</summary>
    internal static void PrepareForPopulate(IEnumerable<StaffRecord> staff)
    {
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
        return v.Id > 0 || v.StaffId > 0 ? AttachLabel : string.Empty;
    }

    public static bool IsPendingLabel(string? text)
    {
        string t = (text ?? string.Empty).Trim();
        return t.Equals(PendingLabel, StringComparison.OrdinalIgnoreCase) || t.Equals("Pending Upload", StringComparison.OrdinalIgnoreCase);
    }

    internal static FileButtonState ClassifyCellLabel(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return FileButtonState.Empty;
        if (IsPendingLabel(text)) return FileButtonState.Pending;
        return text.Trim().Contains("Attach", StringComparison.OrdinalIgnoreCase) ? FileButtonState.Upload : FileButtonState.Preview;
    }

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
        lock (_sync)
        {
            _pending.RemoveAll(p => p.RowId <= 0 && p.Signature == sig);
            _pending.Add(new PendingSourceFile(localPath, source, dbTable, sig, 0));
        }
        AppLogger.Info($"[StaffFiles] Queued '{Path.GetFileName(localPath)}' for new {dbTable} row ({sig}).");
    }

    internal static void QueueForSavedRow(string dbTable, long rowId, string localPath, string source)
    {
        lock (_sync)
        {
            _pending.RemoveAll(p => p.DbTable == dbTable && p.RowId == rowId);
            _pending.Add(new PendingSourceFile(localPath, source, dbTable, string.Empty, rowId));
        }
        AppLogger.Info($"[StaffFiles] Queued '{Path.GetFileName(localPath)}' for {dbTable} {rowId} ({source}).");
    }

    internal static bool HasPendingFor(string dbTable, long rowId, string signature)
    {
        lock (_sync)
            return IsSavedRow(dbTable, rowId)
                ? _pending.Any(p => p.DbTable == dbTable && p.RowId == rowId)
                : _pending.Any(p => p.DbTable == dbTable && p.RowId <= 0 && p.Signature == signature);
    }

    internal static void RemovePending(string dbTable, long rowId, string signature)
    {
        lock (_sync)
            _pending.RemoveAll(p => p.DbTable == dbTable && (rowId > 0 ? p.RowId == rowId : p.RowId <= 0 && p.Signature == signature));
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

        List<PendingSourceFile> snapshot;
        lock (_sync) snapshot = _pending.ToList();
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
        lock (_sync) _pending.Remove(item);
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
}
