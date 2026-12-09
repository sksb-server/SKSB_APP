namespace SKSB_App.VehicleManager;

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
    public const string SourceFileHeader = "Source File";
    public const string PendingLabel = "◷ Pending Upload";
    public const string AttachLabel = "↑ Attach";
    public const string SourceFuelImport = "FuelImport";
    public const string SourceManual = "Manual";

    internal const string SourceFileFilter =
        "Source Files|*.pdf;*.xlsx;*.xlsm;*.xls;*.csv;*.jpg;*.jpeg;*.png;*.webp|PDF Files (*.pdf)|*.pdf|" +
        "Excel / CSV|*.xlsx;*.xlsm;*.xls;*.csv|Image Files|*.jpg;*.jpeg;*.png;*.webp|All Files (*.*)|*.*";

    // =========================================================================
    // 1. STATE
    // =========================================================================
    private sealed record PendingSourceFile(string LocalPath, string Source, string Signature, long OdometerId);
    private sealed record ServerSourceFile(long? FileId, string FileName);

    private static readonly object _sync = new();
    private static readonly List<PendingSourceFile> _pending = new();
    private static readonly Dictionary<long, ServerSourceFile> _server = new();

    /// <summary>Row identity for a not-yet-saved fuel row (matched against the saved rows after the server save).</summary>
    internal static string SignatureOf(OdometerLog o) => SheetMapper.BuildFuelSignature(o);

    // =========================================================================
    // 2. SERVER CACHE
    // =========================================================================
    /// <summary>Replaces the cache with every server odometer id (even those without a file) so <see cref="IsSavedOdometer"/> works.</summary>
    internal static void RememberServerRows(IEnumerable<VehicleRecord>? vehicles)
    {
        lock (_sync)
        {
            _server.Clear();
            foreach (var v in vehicles ?? Enumerable.Empty<VehicleRecord>())
                foreach (var o in v.OdometerLogs ?? new List<OdometerLog>())
                {
                    if (o.OdometerID <= 0) continue;
                    _server[o.OdometerID] = o.SourceFileId is > 0
                        ? new ServerSourceFile(o.SourceFileId, o.SourceFileName ?? string.Empty)
                        : new ServerSourceFile(null, string.Empty);
                }
        }
    }

    internal static void RememberSingleRow(long odometerId, long? fileId, string fileName)
    {
        if (odometerId <= 0) return;
        lock (_sync)
            _server[odometerId] = fileId is > 0 ? new ServerSourceFile(fileId, fileName ?? string.Empty) : new ServerSourceFile(null, string.Empty);
    }

    /// <summary>True when the id exists on the server (fuel imports assign provisional ids &gt; 0 to unsaved rows).</summary>
    internal static bool IsSavedOdometer(long odometerId)
    {
        lock (_sync) return odometerId > 0 && _server.ContainsKey(odometerId);
    }

    internal static (long? FileId, string FileName) GetServerFile(long odometerId)
    {
        lock (_sync)
            return odometerId > 0 && _server.TryGetValue(odometerId, out var s) ? (s.FileId, s.FileName) : (null, string.Empty);
    }

    /// <summary>Restores the [JsonIgnore] file link onto rows coming from the sheet / offline snapshot.</summary>
    internal static void RestoreServerFields(OdometerLog o)
    {
        if (o.OdometerID <= 0) return;
        ServerSourceFile? s;
        lock (_sync) _server.TryGetValue(o.OdometerID, out s);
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
            return "▸ " + (string.IsNullOrWhiteSpace(o.SourceFileName) ? $"File #{o.SourceFileId}" : o.SourceFileName);

        bool pending;
        lock (_sync)
        {
            pending = IsSavedOdometer(o.OdometerID)
                ? _pending.Any(p => p.OdometerId == o.OdometerID)
                : _pending.Any(p => p.OdometerId <= 0 && p.Signature == SignatureOf(o));
        }
        if (pending) return PendingLabel;

        bool hasData = o.OdometerID > 0 || !string.IsNullOrWhiteSpace(o.VehiclePlate) || o.CurrentOdometer > 0m || o.Amount != 0m;
        return hasData ? AttachLabel : string.Empty;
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
        string t = text.Trim();
        if (t.Contains("Attach", StringComparison.OrdinalIgnoreCase)) return FileButtonState.Upload;
        return FileButtonState.Preview;
    }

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
        lock (_sync)
        {
            _pending.RemoveAll(p => p.OdometerId <= 0 && p.Signature == sig);
            _pending.Add(new PendingSourceFile(localPath, source, sig, 0));
        }
    }

    internal static void QueueForSavedOdometer(long odometerId, string localPath, string source)
    {
        lock (_sync)
        {
            _pending.RemoveAll(p => p.OdometerId == odometerId);
            _pending.Add(new PendingSourceFile(localPath, source, string.Empty, odometerId));
        }
        AppLogger.Info($"[OdometerFiles] Queued '{Path.GetFileName(localPath)}' for odometer {odometerId} ({source}).");
    }

    internal static bool HasPendingFor(long odometerId, string signature)
    {
        lock (_sync)
            return IsSavedOdometer(odometerId)
                ? _pending.Any(p => p.OdometerId == odometerId)
                : _pending.Any(p => p.OdometerId <= 0 && p.Signature == signature);
    }

    // =========================================================================
    // 5. FLUSH (after a successful save; one upload per unique local file)
    // =========================================================================
    internal static int FlushPendingUploads(IEnumerable<VehicleRecord>? serverVehicles)
    {
        List<PendingSourceFile> snapshot;
        lock (_sync)
        {
            if (_pending.Count == 0) return 0;
            snapshot = _pending.ToList();
        }
        if (ServerEnvironment.IsOffline) return 0;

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
            string msg = (linked > 0 ? $"{linked} fuel row(s) were linked to their source file.\n\n" : string.Empty)
                + (failures.Count > 0 ? $"{failures.Count} source file upload(s) failed:\n" + string.Join("\n", failures.Select(f => "• " + f)) + "\n\n" : string.Empty)
                + (unmatched.Count > 0 ? $"{unmatched.Count} queued file(s) could not be matched to a saved fuel row and remain pending. " +
                                         "Use the 'Source File' cell button to attach them manually." : string.Empty);
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(msg.TrimEnd(), "Fuel Source Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            });
        }
        return linked;
    }

    private static void Remove(PendingSourceFile item)
    {
        lock (_sync) _pending.Remove(item);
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
