namespace SKSB_App.VehicleManager;

using SKSB_App.Core.Localization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>
/// Source files for OdometersTable (File Vault category <see cref="VehicleFileCategory.FuelStatement"/>): caches the
/// server link per odometer id, queues local files for unsaved / offline rows and flushes them after 'Save to System'.
/// One local file shared by many rows is uploaded ONCE and linked to all of them in one batch.
/// </summary>
internal static class OdometerFilesCoordinator
{
    public const string SourceFileHeader = "Source";
    public const string PendingLabel = FileButtonCellStyler.PendingLabel;
    public const string AttachLabel = FileButtonCellStyler.AttachLabel;
    public const string SourceFuelImport = "FuelImport";
    public const string SourceManual = "Manual";

    internal static string SourceFileFilter =>
        Loc.T("vehicle.files.filter.source") + "|*.pdf;*.xlsx;*.xlsm;*.xls;*.csv;*.jpg;*.jpeg;*.png;*.webp|" + Loc.T("vehicle.files.filter.pdf") + "|*.pdf|" +
        Loc.T("vehicle.files.filter.excel") + "|*.xlsx;*.xlsm;*.xls;*.csv|" + Loc.T("vehicle.files.filter.image") + "|*.jpg;*.jpeg;*.png;*.webp|" + Loc.T("vehicle.files.filter.all") + "|*.*";

    // =========================================================================
    // 1. STATE
    // =========================================================================
    private sealed record PendingSourceFile(string LocalPath, string Source, string Signature, long OdometerId);
    private sealed record ServerSourceFile(long? FileId, string FileName);

    // Saved rows keyed by odometer id; unsaved rows keyed by fuel signature.
    private static readonly PendingFileMap<long, ServerSourceFile, string, PendingSourceFile> _files = new();

    /// <summary>Row identity for a not-yet-saved fuel row (matched against the saved rows after the server save).</summary>
    internal static string SignatureOf(OdometerLog o) => SheetMapper.BuildFuelSignature(o);

    // =========================================================================
    // 2. SERVER CACHE
    // =========================================================================
    /// <summary>Replaces the cache with every server odometer id (even those without a file) so <see cref="IsSavedOdometer"/> works.</summary>
    internal static void RememberServerRows(IEnumerable<VehicleRecord>? vehicles)
    {
        var rows = new List<KeyValuePair<long, ServerSourceFile>>();
        foreach (var v in vehicles ?? Enumerable.Empty<VehicleRecord>())
            foreach (var o in v.OdometerLogs ?? new List<OdometerLog>())
            {
                if (o.OdometerID <= 0) continue;
                rows.Add(new(o.OdometerID, o.SourceFileId is > 0
                    ? new ServerSourceFile(o.SourceFileId, o.SourceFileName ?? string.Empty)
                    : new ServerSourceFile(null, string.Empty)));
            }
        _files.ReplaceServer(rows);
    }

    internal static void RememberSingleRow(long odometerId, long? fileId, string fileName)
    {
        if (odometerId <= 0) return;
        _files.RememberSavedRow(odometerId, fileId is > 0 ? new ServerSourceFile(fileId, fileName ?? string.Empty) : new ServerSourceFile(null, string.Empty));
    }

    /// <summary>True when the id exists on the server (fuel imports assign provisional ids &gt; 0 to unsaved rows).</summary>
    internal static bool IsSavedOdometer(long odometerId) => odometerId > 0 && _files.IsSavedRow(odometerId);

    internal static (long? FileId, string FileName) GetServerFile(long odometerId)
        => odometerId > 0 && _files.TryGetServer(odometerId, out var s) ? (s.FileId, s.FileName) : (null, string.Empty);

    /// <summary>Restores the [JsonIgnore] file link onto rows coming from the sheet / offline snapshot.</summary>
    internal static void RestoreServerFields(OdometerLog o)
    {
        if (o.OdometerID <= 0) return;
        _files.TryGetServer(o.OdometerID, out ServerSourceFile? s);
        if (s?.FileId is > 0 && o.SourceFileId is not > 0)
        {
            o.SourceFileId = s.FileId;
            o.SourceFileName = s.FileName;
        }
    }

    // =========================================================================
    // 3. CELL LABELS
    // =========================================================================
    internal static string DisplayFor(OdometerLog o)
    {
        if (o.SourceFileId is > 0)
            return "▸ " + (string.IsNullOrWhiteSpace(o.SourceFileName) ? Loc.T("vehicle.files.fileNum", o.SourceFileId) : o.SourceFileName);

        if (HasPendingFor(o.OdometerID, SignatureOf(o))) return PendingLabel;

        bool hasData = o.OdometerID > 0 || !string.IsNullOrWhiteSpace(o.VehiclePlate) || o.CurrentOdometer > 0m || o.Amount != 0m;
        if (!hasData) return string.Empty;
        // Unsaved fuel transactions (Amount > 0) without a fuel statement are kept as personal local Drafts on save.
        if (!IsSavedOdometer(o.OdometerID) && !IsExemptRow(o)) return FileButtonCellStyler.DraftAttachLabel;
        return AttachLabel;
    }

    /// <summary>Manual odometer logs (Amount &lt;= 0) need no Source File; fuel-card transactions need the fuel statement.</summary>
    internal static bool IsExemptRow(OdometerLog o) => o.Amount <= 0m;

    /// <summary>True when the row has a linked Source File, a server file-cache hit, or a queued pending upload.</summary>
    internal static bool HasProofFor(OdometerLog o)
        => o.SourceFileId is > 0
            || GetServerFile(o.OdometerID).FileId is > 0
            || HasPendingFor(o.OdometerID, SignatureOf(o));

    internal static FileButtonState ClassifyCellLabel(string? text) => FileButtonCellStyler.ClassifyDefault(text);

    internal static void StyleSourceFileColumn(dynamic ws, string tableName)
    {
        using var _ = SheetOperations.Freeze();
        FileButtonCellStyler.StyleTableColumns(ws, tableName, new[] { SourceFileHeader }, (Func<string, FileButtonState>)ClassifyCellLabel);
    }

    // =========================================================================
    // 4. QUEUE
    // =========================================================================
    internal static void QueueForNewOdometer(OdometerLog log, string localPath, string source)
    {
        string sig = SignatureOf(log);
        _files.QueueForNew(sig, new PendingSourceFile(localPath, source, sig, 0));
    }

    internal static void QueueForSavedOdometer(long odometerId, string localPath, string source)
    {
        _files.QueueForSaved(odometerId, new PendingSourceFile(localPath, source, string.Empty, odometerId));
        AppLogger.Info($"[OdometerFiles] Queued '{Path.GetFileName(localPath)}' for odometer {odometerId} ({source}).");
    }

    internal static bool HasPendingFor(long odometerId, string signature)
        => IsSavedOdometer(odometerId) ? _files.HasPendingForSaved(odometerId) : _files.HasPendingForNew(signature);

    // =========================================================================
    // 5. FLUSH (after a successful save; one upload per unique local file)
    // =========================================================================
    internal static int FlushPendingUploads(IEnumerable<VehicleRecord>? serverVehicles)
    {
        if (!_files.HasAnyPending) return 0;
        var snapshot = _files.SnapshotSaved().Select(kv => kv.Value)
            .Concat(_files.SnapshotNew().Select(kv => kv.Value)).ToList();
        if (snapshot.Count == 0 || ServerEnvironment.IsOffline) return 0;

        var rows = (serverVehicles ?? Enumerable.Empty<VehicleRecord>())
            .SelectMany(v => v.OdometerLogs ?? new List<OdometerLog>())
            .Where(o => o.OdometerID > 0).ToList();
        var byId = rows.GroupBy(o => o.OdometerID).ToDictionary(g => g.Key, g => g.First());
        var used = new HashSet<long>();
        var matches = new List<(PendingSourceFile Item, OdometerLog Row)>();
        var unmatched = new List<PendingSourceFile>();

        foreach (var p in snapshot.Where(p => p.OdometerId > 0))
        {
            if (byId.TryGetValue(p.OdometerId, out var row) && used.Add(row.OdometerID)) matches.Add((p, row));
            else unmatched.Add(p);
        }

        // New rows: match by signature among server rows still without a file.
        var bySig = rows.Where(o => o.SourceFileId is not > 0).ToList();
        foreach (var p in snapshot.Where(p => p.OdometerId <= 0))
        {
            var row = bySig.FirstOrDefault(o => !used.Contains(o.OdometerID) && SignatureOf(o) == p.Signature);
            if (row != null) { used.Add(row.OdometerID); matches.Add((p, row)); }
            else unmatched.Add(p);
        }

        int linked = 0;
        var failures = new List<string>();
        foreach (var group in matches.GroupBy(m => m.Item.LocalPath, StringComparer.OrdinalIgnoreCase))
        {
            string localPath = group.Key;
            string fileName = Path.GetFileName(localPath);
            var items = group.ToList();
            try
            {
                if (!File.Exists(localPath))
                {
                    foreach (var m in items) Remove(m.Item);
                    failures.Add($"'{fileName}' no longer exists on this PC ({items.Count} row(s)).");
                    continue;
                }

                var plates = items.Select(m => VehiclePlateHelper.NormalizePlate(m.Row.VehiclePlate)).Where(s => s.Length > 0)
                    .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                string plate = plates.Count == 1 ? plates[0] : string.Empty;
                DateOnly minDate = items.Min(m => m.Row.Date);
                string source = items[0].Item.Source;

                var rec = Task.Run(() => VehicleFileClient.UploadFileAsync(VehicleFileCategory.FuelStatement, localPath,
                    vehiclePlate: plate, source: source, documentDate: minDate)).GetAwaiter().GetResult();
                string name = !string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.DisplayName
                    : !string.IsNullOrWhiteSpace(rec.OriginalName) ? rec.OriginalName : fileName;

                var ids = items.Select(m => m.Row.OdometerID).ToList();
                ServerDispatcher.UpdateOdometerSourceFiles(ids, rec.FileId, name);
                foreach (var m in items) Remove(m.Item);
                linked += items.Count;
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Warn($"[OdometerFiles] Auto-upload of '{fileName}' failed: {root.Message}");
                failures.Add($"{fileName}: {root.Message}");
            }
        }

        AppLogger.Info($"[OdometerFiles] Flush: {linked} row(s) linked, {failures.Count} failed, {unmatched.Count} unmatched.");

        if (failures.Count > 0 || unmatched.Count > 0)
        {
            string msg = (linked > 0 ? Loc.T("vehicle.files.fuelLinked", linked) + "\n\n" : string.Empty)
                + (failures.Count > 0 ? Loc.T("vehicle.files.uploadFailed", failures.Count) + "\n" + string.Join("\n", failures.Select(f => "• " + f)) + "\n\n" : string.Empty)
                + (unmatched.Count > 0 ? Loc.T("vehicle.files.fuelUnmatched", unmatched.Count) : string.Empty);
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(msg.TrimEnd(), Loc.T("vehicle.files.fuelTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            });
        }
        return linked;
    }

    private static void Remove(PendingSourceFile item)
    {
        if (item.OdometerId > 0) _files.RemovePendingForSaved(item.OdometerId, item);
        else _files.RemovePendingForNew(item.Signature, item);
    }

    // =========================================================================
    // 6. UPLOAD + LINK (single row, used by the cell overlay)
    // =========================================================================
    internal static bool TryUploadAndLinkSingle(long odometerId, string vehiclePlate, DateOnly date, string localPath,
        string source, long? existingFileId, out string error)
    {
        error = string.Empty;
        string plate = VehiclePlateHelper.NormalizePlate(vehiclePlate);

        VehicleFileRecord rec;
        try
        {
            rec = existingFileId is > 0
                ? Task.Run(() => VehicleFileClient.UpdateFileContentAsync(existingFileId.Value, localPath)).GetAwaiter().GetResult()
                : Task.Run(() => VehicleFileClient.UploadFileAsync(VehicleFileCategory.FuelStatement, localPath,
                    vehiclePlate: plate, source: source, documentDate: date)).GetAwaiter().GetResult();
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException ae ? ae.GetBaseException() : ex;
            AppLogger.Warn($"[OdometerFiles] Upload/link failed for fuel row {odometerId}: {root.Message}");
            error = root.Message;
            return false;
        }

        string name = !string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.DisplayName
            : !string.IsNullOrWhiteSpace(rec.OriginalName) ? rec.OriginalName : Path.GetFileName(localPath);

        if (!ServerSyncCommands.AttachSourceFileToSavedOdometer(odometerId, rec.FileId, name))
        {
            error = $"fuel row {odometerId} was not found on the server (file uploaded as #{rec.FileId}).";
            return false;
        }
        return true;
    }
}
