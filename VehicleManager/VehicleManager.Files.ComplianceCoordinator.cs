namespace SKSB_App.VehicleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>Static description of one compliance table that carries a 'Source File' column.</summary>
internal sealed record ComplianceTableInfo(string ExcelTable, string DbTable, string IdHeader, string Category, string DateHeader, string TypeHeader);

/// <summary>
/// Source files for the compliance tables (InsurancesTable, PermitsTable, RoadTaxesTable, InspectionsTable): caches the
/// server link per (db table, row id), queues local files for unsaved / offline rows and flushes them after 'Save to System'.
/// Mirrors <see cref="OdometerFilesCoordinator"/>; one local file shared by several rows is uploaded once per category.
/// </summary>
internal static class ComplianceFilesCoordinator
{
    // =========================================================================
    // 1. TABLE CATALOG & STATE
    // =========================================================================
    internal static readonly ComplianceTableInfo[] Tables =
    {
        new("InsurancesTable", "vehicle_insurances", "Insurance Renewal ID", VehicleFileCategory.Insurance, "Renewal Date", "Insurance Number"),
        new("PermitsTable", "vehicle_permits", "Permit ID", VehicleFileCategory.Permits, "Renewal Date", "Permit Type"),
        new("RoadTaxesTable", "vehicle_road_taxes", "Road Tax ID", VehicleFileCategory.RoadTax, "Renewal Date", string.Empty),
        new("InspectionsTable", "vehicle_inspections", "Inspection ID", VehicleFileCategory.Inspections, "Schedule Date In", string.Empty)
    };

    internal static ComplianceTableInfo? FindByExcelTable(string? name)
        => Tables.FirstOrDefault(t => string.Equals(t.ExcelTable, name, StringComparison.OrdinalIgnoreCase));

    private static ComplianceTableInfo? FindByDbTable(string? name)
        => Tables.FirstOrDefault(t => string.Equals(t.DbTable, name, StringComparison.Ordinal));

    private sealed record PendingSourceFile(string LocalPath, string Source, string DbTable, string Signature, long RowId);
    private sealed record ServerSourceFile(long? FileId, string FileName);
    private readonly record struct RowView(string Db, long Id, string Plate, DateOnly Date, string TypeKey, long? FileId, string FileName);

    // Saved rows keyed (db table, row id); unsaved rows keyed (db table, signature).
    private static readonly PendingFileMap<(string Db, long Id), ServerSourceFile, (string Db, string Signature), PendingSourceFile> _files = new();

    private static bool TryView(object? row, out RowView v)
    {
        switch (row)
        {
            case VehicleInsurance i:
                v = new("vehicle_insurances", i.InsuranceID, i.VehiclePlate, i.RenewDate, i.InsuranceNumber, i.SourceFileId, i.SourceFileName); return true;
            case VehiclePermit p:
                v = new("vehicle_permits", p.PermitID, p.VehiclePlate, p.RenewDate, p.PermitType.ToString(), p.SourceFileId, p.SourceFileName); return true;
            case RoadTax r:
                v = new("vehicle_road_taxes", r.RoadTaxID, r.VehiclePlate, r.RenewDate, string.Empty, r.SourceFileId, r.SourceFileName); return true;
            case Inspection n:
                v = new("vehicle_inspections", n.InspectionID, n.VehiclePlate, n.ScheduleDateIn, string.Empty, n.SourceFileId, n.SourceFileName); return true;
            default:
                v = default; return false;
        }
    }

    private static void Apply(object row, long? fileId, string fileName)
    {
        switch (row)
        {
            case VehicleInsurance i: i.SourceFileId = fileId; i.SourceFileName = fileName; break;
            case VehiclePermit p: p.SourceFileId = fileId; p.SourceFileName = fileName; break;
            case RoadTax r: r.SourceFileId = fileId; r.SourceFileName = fileName; break;
            case Inspection n: n.SourceFileId = fileId; n.SourceFileName = fileName; break;
        }
    }

    private static IEnumerable<object> AllRows(VehicleRecord v)
    {
        foreach (var i in v.Insurances ?? new List<VehicleInsurance>()) yield return i;
        foreach (var p in v.Permits ?? new List<VehiclePermit>()) yield return p;
        foreach (var r in v.RoadTaxes ?? new List<RoadTax>()) yield return r;
        foreach (var n in v.Inspections ?? new List<Inspection>()) yield return n;
    }

    /// <summary>Stable identity of a not-yet-saved row: table + plate + date + type/number.</summary>
    internal static string BuildSignature(string dbTable, string? plate, DateOnly date, string? typeKey)
        => $"{dbTable}|{VehiclePlateHelper.NormalizePlate(plate)}|{date:yyyyMMdd}|{(typeKey ?? string.Empty).Trim().ToUpperInvariant()}";

    internal static string SignatureOf(object row)
        => TryView(row, out var v) ? BuildSignature(v.Db, v.Plate, v.Date, v.TypeKey) : string.Empty;

    // =========================================================================
    // 2. SERVER CACHE
    // =========================================================================
    internal static void RememberServerRows(IEnumerable<VehicleRecord>? vehicles)
    {
        RememberMasterRows(vehicles);
        var rows = new List<KeyValuePair<(string Db, long Id), ServerSourceFile>>();
        foreach (var veh in vehicles ?? Enumerable.Empty<VehicleRecord>())
            foreach (var row in AllRows(veh))
            {
                if (!TryView(row, out var v) || v.Id <= 0) continue;
                rows.Add(new((v.Db, v.Id), v.FileId is > 0
                    ? new ServerSourceFile(v.FileId, v.FileName ?? string.Empty)
                    : new ServerSourceFile(null, string.Empty)));
            }
        _files.ReplaceServer(rows);
    }

    internal static void RememberSingleRow(string dbTable, long rowId, long? fileId, string fileName)
    {
        if (rowId <= 0) return;
        _files.RememberSavedRow((dbTable, rowId), fileId is > 0 ? new ServerSourceFile(fileId, fileName ?? string.Empty) : new ServerSourceFile(null, string.Empty));
    }

    internal static bool IsSavedRow(string dbTable, long rowId) => rowId > 0 && _files.IsSavedRow((dbTable, rowId));

    internal static (long? FileId, string FileName) GetServerFile(string dbTable, long rowId)
        => rowId > 0 && _files.TryGetServer((dbTable, rowId), out var s) ? (s.FileId, s.FileName) : (null, string.Empty);

    /// <summary>Restores the [JsonIgnore] file link onto rows coming from the sheet / offline snapshot.</summary>
    internal static void RestoreServerFields(object row)
    {
        if (!TryView(row, out var v) || v.Id <= 0) return;
        _files.TryGetServer((v.Db, v.Id), out ServerSourceFile? s);
        if (s?.FileId is > 0 && v.FileId is not > 0) Apply(row, s.FileId, s.FileName);
    }

    // =========================================================================
    // 2b. MASTER TABLE (AllVehiclesTable -> VOC / Geran)
    // =========================================================================
    internal const string MasterTable = "AllVehiclesTable";
    internal const string MasterDescription = "VOC / Geran";

    private sealed record PendingMaster(string LocalPath, string Source);
    // Master files keyed by normalized plate (saved-row queue only; the new-row queue is unused).
    private static readonly PendingFileMap<string, ServerSourceFile, string, PendingMaster> _masters
        = new(StringComparer.OrdinalIgnoreCase, StringComparer.OrdinalIgnoreCase);

    internal static void RememberMasterRows(IEnumerable<VehicleRecord>? vehicles)
    {
        var rows = new List<KeyValuePair<string, ServerSourceFile>>();
        foreach (var veh in vehicles ?? Enumerable.Empty<VehicleRecord>())
        {
            string plate = VehiclePlateHelper.NormalizePlate(veh.VehiclePlate);
            if (plate.Length == 0) continue;
            var d = veh.VehicleDetail;
            rows.Add(new(plate, d?.SourceFileId is > 0
                ? new ServerSourceFile(d.SourceFileId, d.SourceFileName ?? string.Empty)
                : new ServerSourceFile(null, string.Empty)));
        }
        _masters.ReplaceServer(rows);
    }

    internal static void RememberMasterRow(string? plate, long? fileId, string? fileName)
    {
        string key = VehiclePlateHelper.NormalizePlate(plate);
        if (key.Length == 0) return;
        _masters.RememberSavedRow(key, fileId is > 0 ? new ServerSourceFile(fileId, fileName ?? string.Empty) : new ServerSourceFile(null, string.Empty));
    }

    internal static bool IsSavedMaster(string? plate) => _masters.IsSavedRow(VehiclePlateHelper.NormalizePlate(plate));

    internal static (long? FileId, string FileName) GetMasterServerFile(string? plate)
        => _masters.TryGetServer(VehiclePlateHelper.NormalizePlate(plate), out var s) ? (s.FileId, s.FileName) : (null, string.Empty);

    internal static void RestoreMasterServerFields(VehicleRecord v)
    {
        var (id, name) = GetMasterServerFile(v.VehiclePlate);
        if (id is > 0 && v.VehicleDetail.SourceFileId is not > 0)
        {
            v.VehicleDetail.SourceFileId = id;
            v.VehicleDetail.SourceFileName = name;
        }
    }

    internal static bool HasPendingMaster(string? plate) => _masters.HasPendingForSaved(VehiclePlateHelper.NormalizePlate(plate));

    internal static string DisplayForMaster(VehicleRecord v)
    {
        var d = v.VehicleDetail;
        if (d?.SourceFileId is > 0)
            return "▸ " + (string.IsNullOrWhiteSpace(d.SourceFileName) ? $"File #{d.SourceFileId}" : d.SourceFileName);
        if (HasPendingMaster(v.VehiclePlate)) return OdometerFilesCoordinator.PendingLabel;
        return string.IsNullOrWhiteSpace(v.VehiclePlate) ? string.Empty : OdometerFilesCoordinator.AttachLabel;
    }

    internal static void QueueForMaster(string? plate, string localPath, string source)
    {
        string key = VehiclePlateHelper.NormalizePlate(plate);
        if (key.Length == 0) return;
        _masters.QueueForSaved(key, new PendingMaster(localPath, source));
        AppLogger.Info($"[ComplianceFiles] Queued '{Path.GetFileName(localPath)}' for vehicle master {key} ({source}).");
    }

    private static int FlushPendingMaster(IEnumerable<VehicleRecord>? serverVehicles, List<string> failures)
    {
        var snapshot = _masters.SnapshotSaved();
        if (snapshot.Count == 0) return 0;
        var saved = new HashSet<string>(
            (serverVehicles ?? Enumerable.Empty<VehicleRecord>()).Select(v => VehiclePlateHelper.NormalizePlate(v.VehiclePlate)),
            StringComparer.OrdinalIgnoreCase);

        int linked = 0;
        foreach (var kv in snapshot)
        {
            if (!saved.Contains(kv.Key)) continue; // not saved yet: stays pending
            string fileName = Path.GetFileName(kv.Value.LocalPath);
            try
            {
                if (!File.Exists(kv.Value.LocalPath))
                {
                    _masters.RemovePendingForSaved(kv.Key);
                    failures.Add($"'{fileName}' no longer exists on this PC (vehicle {kv.Key}).");
                    continue;
                }
                var rec = Task.Run(() => VehicleFileClient.UploadFileAsync(VehicleFileCategory.Other, kv.Value.LocalPath,
                    vehiclePlate: kv.Key, source: kv.Value.Source, description: MasterDescription)).GetAwaiter().GetResult();
                string name = !string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.DisplayName
                    : !string.IsNullOrWhiteSpace(rec.OriginalName) ? rec.OriginalName : fileName;
                if (ServerSyncCommands.AttachSourceFileToSavedVehicle(kv.Key, rec.FileId, name))
                {
                    _masters.RemovePendingForSaved(kv.Key);
                    linked++;
                }
                else failures.Add($"Vehicle {kv.Key} no longer exists on the server.");
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Warn($"[ComplianceFiles] Auto-upload of '{fileName}' for {kv.Key} failed: {root.Message}");
                failures.Add($"{fileName}: {root.Message}");
            }
        }
        return linked;
    }

    internal static bool TryUploadAndLinkMaster(string? vehiclePlate, string localPath, string source, long? existingFileId, out string error)
    {
        error = string.Empty;
        string plate = VehiclePlateHelper.NormalizePlate(vehiclePlate);
        if (plate.Length == 0) { error = "vehicle plate is empty."; return false; }

        VehicleFileRecord rec;
        try
        {
            rec = existingFileId is > 0
                ? Task.Run(() => VehicleFileClient.UpdateFileContentAsync(existingFileId.Value, localPath)).GetAwaiter().GetResult()
                : Task.Run(() => VehicleFileClient.UploadFileAsync(VehicleFileCategory.Other, localPath,
                    vehiclePlate: plate, source: source, description: MasterDescription)).GetAwaiter().GetResult();
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException ae ? ae.GetBaseException() : ex;
            AppLogger.Warn($"[ComplianceFiles] Master upload/link failed for '{plate}': {root.Message}");
            error = root.Message;
            return false;
        }

        string name = !string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.DisplayName
            : !string.IsNullOrWhiteSpace(rec.OriginalName) ? rec.OriginalName : Path.GetFileName(localPath);

        if (!ServerSyncCommands.AttachSourceFileToSavedVehicle(plate, rec.FileId, name))
        {
            error = $"vehicle '{plate}' was not found on the server (file uploaded as #{rec.FileId}).";
            return false;
        }
        _masters.RemovePendingForSaved(plate);
        return true;
    }

    // =========================================================================
    // 3. CELL LABELS
    // =========================================================================
    internal static string DisplayFor(object row)
    {
        if (!TryView(row, out var v)) return string.Empty;
        if (v.FileId is > 0)
            return "▸ " + (string.IsNullOrWhiteSpace(v.FileName) ? $"File #{v.FileId}" : v.FileName);
        if (HasPendingFor(row)) return OdometerFilesCoordinator.PendingLabel;
        bool hasData = v.Id > 0 || !string.IsNullOrWhiteSpace(v.Plate);
        if (!hasData) return string.Empty;
        // Unsaved, proof-requiring rows without a file are kept as personal local Drafts on save.
        if (!IsSavedRow(v.Db, v.Id) && !IsExemptRow(row)) return FileButtonCellStyler.DraftAttachLabel;
        return OdometerFilesCoordinator.AttachLabel;
    }

    /// <summary>
    /// True when a compliance row does not require a Source File (forecast / open states): insurance, permit and
    /// road tax require proof only when Active / Expired; inspections only when Completed / Expired.
    /// </summary>
    internal static bool IsExemptRow(object row) => row switch
    {
        VehicleInsurance i => i.Status is not (InsuranceStatus.Active or InsuranceStatus.Expired),
        VehiclePermit p => p.Status is not (VehiclePermitStatus.Active or VehiclePermitStatus.Expired),
        RoadTax r => r.Status is not (RoadTaxStatus.Active or RoadTaxStatus.Expired),
        Inspection i => i.Status is not (InspectionStatus.Completed or InspectionStatus.Expired),
        _ => true
    };

    /// <summary>True when the row has a linked Source File, a server file-cache hit, or a queued pending upload.</summary>
    internal static bool HasProofFor(object row)
    {
        if (!TryView(row, out var v)) return false;
        return v.FileId is > 0
            || GetServerFile(v.Db, v.Id).FileId is > 0
            || HasPendingFor(v.Db, v.Id, BuildSignature(v.Db, v.Plate, v.Date, v.TypeKey));
    }

    internal static void StyleSourceFileColumn(dynamic ws, string tableName)
        => OdometerFilesCoordinator.StyleSourceFileColumn(ws, tableName);

    // =========================================================================
    // 4. QUEUE
    // =========================================================================
    internal static void QueueForNewRow(string dbTable, string? plate, DateOnly date, string? typeKey, string localPath, string source)
    {
        string sig = BuildSignature(dbTable, plate, date, typeKey);
        _files.QueueForNew((dbTable, sig), new PendingSourceFile(localPath, source, dbTable, sig, 0));
    }

    internal static void QueueForSavedRow(string dbTable, long rowId, string localPath, string source)
    {
        _files.QueueForSaved((dbTable, rowId), new PendingSourceFile(localPath, source, dbTable, string.Empty, rowId));
        AppLogger.Info($"[ComplianceFiles] Queued '{Path.GetFileName(localPath)}' for {dbTable} {rowId} ({source}).");
    }

    internal static bool HasPendingFor(string dbTable, long rowId, string signature)
        => IsSavedRow(dbTable, rowId) ? _files.HasPendingForSaved((dbTable, rowId)) : _files.HasPendingForNew((dbTable, signature));

    /// <summary>Exposes a compliance row's db table and linked file id for proof validation.</summary>
    internal static bool TryDescribeForProof(object row, out long? fileId, out string dbTable)
    {
        bool ok = TryView(row, out var v);
        fileId = v.FileId; dbTable = v.Db ?? string.Empty;
        return ok;
    }

    internal static bool HasPendingFor(object row)
        => TryView(row, out var v) && HasPendingFor(v.Db, v.Id, BuildSignature(v.Db, v.Plate, v.Date, v.TypeKey));

    // =========================================================================
    // 5. FLUSH (after a successful save; one upload per unique local file + category)
    // =========================================================================
    internal static int FlushPendingUploads(IEnumerable<VehicleRecord>? serverVehicles)
    {
        if (ServerEnvironment.IsOffline) return 0;
        var failures = new List<string>();
        var serverList = serverVehicles?.ToList();
        int linked = FlushPendingMaster(serverList, failures);
        serverVehicles = serverList;

        var snapshot = _files.SnapshotSaved().Select(kv => kv.Value)
            .Concat(_files.SnapshotNew().Select(kv => kv.Value)).ToList();
        if (snapshot.Count == 0)
        {
            if (failures.Count > 0) NotifyFlush(linked, failures, 0);
            return linked;
        }

        var rows = new List<RowView>();
        foreach (var veh in serverVehicles ?? Enumerable.Empty<VehicleRecord>())
            foreach (var row in AllRows(veh))
                if (TryView(row, out var v) && v.Id > 0) rows.Add(v);

        var byKey = rows.GroupBy(r => (r.Db, r.Id)).ToDictionary(g => g.Key, g => g.First());
        var used = new HashSet<(string, long)>();
        var matches = new List<(PendingSourceFile Item, RowView Row)>();
        var unmatched = new List<PendingSourceFile>();

        foreach (var p in snapshot.Where(p => p.RowId > 0))
        {
            if (byKey.TryGetValue((p.DbTable, p.RowId), out var row) && used.Add((row.Db, row.Id))) matches.Add((p, row));
            else unmatched.Add(p);
        }

        var bySig = rows.Where(r => r.FileId is not > 0).ToList();
        foreach (var p in snapshot.Where(p => p.RowId <= 0))
        {
            var row = bySig.FirstOrDefault(r => r.Db == p.DbTable && !used.Contains((r.Db, r.Id))
                && BuildSignature(r.Db, r.Plate, r.Date, r.TypeKey) == p.Signature);
            if (row.Id > 0) { used.Add((row.Db, row.Id)); matches.Add((p, row)); }
            else unmatched.Add(p);
        }

        foreach (var group in matches.GroupBy(m => (Path: m.Item.LocalPath.ToUpperInvariant(), Cat: FindByDbTable(m.Item.DbTable)?.Category ?? VehicleFileCategory.Other)))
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

                var plates = items.Select(m => VehiclePlateHelper.NormalizePlate(m.Row.Plate)).Where(s => s.Length > 0)
                    .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                string plate = plates.Count == 1 ? plates[0] : string.Empty;
                DateOnly minDate = items.Min(m => m.Row.Date);

                var rec = Task.Run(() => VehicleFileClient.UploadFileAsync(group.Key.Cat, localPath,
                    vehiclePlate: plate, source: items[0].Item.Source, documentDate: minDate)).GetAwaiter().GetResult();
                string name = !string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.DisplayName
                    : !string.IsNullOrWhiteSpace(rec.OriginalName) ? rec.OriginalName : fileName;

                foreach (var m in items)
                {
                    if (ServerSyncCommands.AttachSourceFileToSavedCompliance(m.Row.Db, m.Row.Id, rec.FileId, name))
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
                AppLogger.Warn($"[ComplianceFiles] Auto-upload of '{fileName}' failed: {root.Message}");
                failures.Add($"{fileName}: {root.Message}");
            }
        }

        AppLogger.Info($"[ComplianceFiles] Flush: {linked} row(s) linked, {failures.Count} failed, {unmatched.Count} unmatched.");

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
            MessageBox.Show(msg.TrimEnd(), "Vehicle Source Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        });
    }

    private static void Remove(PendingSourceFile item)
    {
        if (item.RowId > 0) _files.RemovePendingForSaved((item.DbTable, item.RowId), item);
        else _files.RemovePendingForNew((item.DbTable, item.Signature), item);
    }

    // =========================================================================
    // 6. UPLOAD + LINK (single row, used by the cell overlay)
    // =========================================================================
    internal static bool TryUploadAndLinkSingle(string dbTable, long rowId, string vehiclePlate, DateOnly date, string localPath,
        string source, long? existingFileId, out string error)
    {
        error = string.Empty;
        var info = FindByDbTable(dbTable);
        if (info == null) { error = $"unsupported table '{dbTable}'."; return false; }
        string plate = VehiclePlateHelper.NormalizePlate(vehiclePlate);

        VehicleFileRecord rec;
        try
        {
            rec = existingFileId is > 0
                ? Task.Run(() => VehicleFileClient.UpdateFileContentAsync(existingFileId.Value, localPath)).GetAwaiter().GetResult()
                : Task.Run(() => VehicleFileClient.UploadFileAsync(info.Category, localPath,
                    vehiclePlate: plate, source: source, documentDate: date)).GetAwaiter().GetResult();
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException ae ? ae.GetBaseException() : ex;
            AppLogger.Warn($"[ComplianceFiles] Upload/link failed for {dbTable} row {rowId}: {root.Message}");
            error = root.Message;
            return false;
        }

        string name = !string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.DisplayName
            : !string.IsNullOrWhiteSpace(rec.OriginalName) ? rec.OriginalName : Path.GetFileName(localPath);

        if (!ServerSyncCommands.AttachSourceFileToSavedCompliance(dbTable, rowId, rec.FileId, name))
        {
            error = $"{dbTable} row {rowId} was not found on the server (file uploaded as #{rec.FileId}).";
            return false;
        }
        return true;
    }
}
