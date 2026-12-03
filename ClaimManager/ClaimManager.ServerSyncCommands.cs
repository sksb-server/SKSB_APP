namespace SKSB_App.ClaimManager;

using System.Globalization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;

internal static class ServerSyncCommands
{
    private const string Module = "ClaimManager";

    // =========================================================================
    // 1. DELTA BASELINE & IN-MEMORY LOOKUP CACHES
    // =========================================================================
    // Rows as last loaded from the server; diffing the sheet against them yields the delta to save.
    private static readonly TableBaseline<long> ClaimBaseline = new();

    private static readonly object _cacheSync = new();
    private static List<ClaimTypeRecord> _claimTypes = new();
    private static List<VehicleGlAccountRecord> _vehicleGlAccounts = new();
    private static Dictionary<string, string> _projectSqlMap = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<long, string> _staffNameMap = new();
    private static bool _cachesLoaded;

    /// <summary>Fresh server list returned by the last successful delta save (consumed by RefreshAfterSave).</summary>
    private static List<ClaimRecord>? _lastSavedServerList;

    internal static IReadOnlyList<ClaimTypeRecord> CurrentClaimTypes { get { lock (_cacheSync) return _claimTypes; } }
    internal static IReadOnlyList<VehicleGlAccountRecord> CurrentVehicleGlAccounts { get { lock (_cacheSync) return _vehicleGlAccounts; } }

    /// <summary>project_id (upper) -> sql_account_project_code.</summary>
    internal static IReadOnlyDictionary<string, string> ProjectSqlMap { get { lock (_cacheSync) return _projectSqlMap; } }

    /// <summary>staff_id -> short name (full name when no short name exists).</summary>
    internal static IReadOnlyDictionary<long, string> StaffNameMap { get { lock (_cacheSync) return _staffNameMap; } }

    internal static ClaimTypeRecord? FindClaimType(string? claimTypeOrCode)
    {
        string code = ClaimTypeRecord.ExtractGlCode(claimTypeOrCode);
        if (code.Length == 0) return null;
        return CurrentClaimTypes.FirstOrDefault(t => string.Equals(t.GlCode, code, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>True for 906-000 / 960-000 style parents (flagged in SQL Accounting, or the known vehicle parents).</summary>
    internal static bool RequiresVehiclePlate(string? claimTypeOrCode)
    {
        string code = ClaimTypeRecord.ExtractGlCode(claimTypeOrCode);
        if (code.Length == 0) return false;
        if (code is FirebirdAccountingService.VehicleRepairGlCode or FirebirdAccountingService.VehicleUpkeepGlCode) return true;
        return FindClaimType(code)?.RequiresVehiclePlate == true;
    }

    internal static string StaffNameOf(long staffId) =>
        staffId > 0 && StaffNameMap.TryGetValue(staffId, out string? name) ? name : string.Empty;

    internal static string SqlProjectOf(string? projectId) =>
        ProjectSqlMap.TryGetValue(RowDelta.NormUpperKey(projectId), out string? sql) ? sql : string.Empty;

    /// <summary>Loads the lookup caches once per session (no Excel COM access).</summary>
    internal static void EnsureLookupCaches()
    {
        if (_cachesLoaded) return;
        LoadLookupCaches(refreshFromSqlAccounting: false);
    }

    // =========================================================================
    // 2. SAVE
    // =========================================================================
    /// <summary>Offline save: snapshots the claims and queues the pending upload.</summary>
    internal static void SaveClaimsOffline(List<ClaimRecord> claims) => OfflineSnapshot.SaveOfflineSnapshot(claims);

    /// <summary>Non-interactive save (startup pending upload): upsert-only, overwriting the server on conflict.</summary>
    internal static bool SaveClaimsSilent(List<ClaimRecord> claims, out string errorMessage) =>
        SaveClaimsWithDelta(claims, forceOverwrite: true, out errorMessage, out _);

    /// <summary>
    /// Delta save: new rows take server ids, modified rows are checked against their server <c>updated_at</c>; on
    /// conflict nothing is saved and <paramref name="conflicts"/> lists the affected rows. Never deletes claims.
    /// </summary>
    internal static bool SaveClaimsWithDelta(List<ClaimRecord> claims, bool forceOverwrite, out string errorMessage,
        out IReadOnlyList<ConcurrencyConflict>? conflicts)
    {
        errorMessage = string.Empty;
        conflicts = null;
        try
        {
            claims ??= new List<ClaimRecord>();
            AppLogger.Info($"[{Module}.SaveClaimsWithDelta] force={forceOverwrite}, Claims={claims.Count}");

            // Only genuinely new / edited claims feed self-learning (captured before the baseline is refreshed).
            List<ClaimRecord> learnable = new();
            try
            {
                learnable.AddRange(claims.Where(c => c.ClaimId <= 0));
                var preDelta = ClaimBaseline.Diff(claims.Where(c => c.ClaimId > 0), c => c.ClaimId, ServerDispatcher.ClaimFingerprint);
                if (preDelta.HasBaseline) learnable.AddRange(preDelta.Modified.Select(m => m.Record));
            }
            catch (Exception ex) { AppLogger.Warn($"[{Module}] Learning delta capture failed: {ex.Message}"); }

            var fresh = ServerDispatcher.PersistClaimsDelta(claims, ClaimBaseline, forceOverwrite);

            try
            {
                foreach (var c in learnable)
                {
                    if (c.Status == ClaimStatus.Rejected || string.IsNullOrWhiteSpace(c.VendorName) || string.IsNullOrWhiteSpace(c.ClaimType)) continue;
                    AiLearningRepository.RecordClaimPattern(c.VendorName, ClaimTypeRecord.ExtractGlCode(c.ClaimType), c.TaxCode);
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[{Module}] Claim learning skipped: {ex.Message}"); }

            ClaimFilesCoordinator.RememberServerRows(fresh);
            EnsureLookupCaches();
            EnrichClaims(fresh);
            _lastSavedServerList = fresh;

            // Local snapshot only after the server commit succeeded (server ids included).
            OfflineSnapshot.Save(fresh, writeToDatabase: false);
            return true;
        }
        catch (ConcurrencyConflictException cex)
        {
            conflicts = cex.Conflicts;
            errorMessage = cex.Message;
            AppLogger.Warn($"[{Module}] Delta save rolled back: {cex.Conflicts.Count} concurrency conflict(s).");
            return false;
        }
        catch (Exception ex)
        {
            errorMessage = ex.Message;
            AppLogger.Error($"[{Module}] SaveClaimsWithDelta failed", ex);
            return false;
        }
    }

    /// <summary>Returns (and clears) the server list captured by the last successful delta save.</summary>
    internal static List<ClaimRecord>? TakeLastSavedServerList()
    {
        var list = _lastSavedServerList;
        _lastSavedServerList = null;
        return list;
    }

    /// <summary>True when the sheet rows differ from the last server load (new rows, edits, or no baseline).</summary>
    internal static bool HasUnsavedChanges(IEnumerable<ClaimRecord> sheetRows)
    {
        var rows = sheetRows.Where(c => c.StaffId > 0 && !string.IsNullOrWhiteSpace(c.ProjectId)).ToList();
        if (rows.Any(c => c.ClaimId <= 0)) return true;
        var delta = ClaimBaseline.Diff(rows, c => c.ClaimId, ServerDispatcher.ClaimFingerprint);
        return !delta.HasBaseline || delta.Added.Count > 0 || delta.Modified.Count > 0;
    }

    // =========================================================================
    // 2b. CONCURRENCY CONFLICT RESOLUTION ("Keep Server Values")
    // =========================================================================
    internal static void AcceptServerConflictBaselines(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        if (conflicts == null || conflicts.Count == 0) return;
        if (!ServerEnvironment.IsOnline)
        {
            AppLogger.Warn($"[{Module}] Keep Server Values: server offline, conflict baselines not refreshed.");
            return;
        }

        try
        {
            int refreshed = RowDelta.RefreshByIds(new PostgreSqlService(), conflicts, "claims_master", "claim_id", ClaimBaseline,
                r => MapClaimForFingerprint((object)r), c => c.ClaimId, ServerDispatcher.ClaimFingerprint, c => c.ServerUpdatedAt);
            AppLogger.Info($"[{Module}] Keep Server Values: refreshed {refreshed} claim baseline(s).");
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{Module}] AcceptServerConflictBaselines failed", ex);
        }
    }

    /// <summary>Raw claims_master row -> the fields covered by <see cref="ServerDispatcher.ClaimFingerprint"/>.</summary>
    private static ClaimRecord MapClaimForFingerprint(object row)
    {
        string statusText = ServerSyncHelper.ColumnText(row, "status");
        return new ClaimRecord
        {
            ClaimId = Convert.ToInt64(ServerSyncHelper.Col(row, "claim_id") ?? 0L, CultureInfo.InvariantCulture),
            ReceiptDate = ServerSyncHelper.DateOrDefault(ServerSyncHelper.Col(row, "receipt_date"), DateOnly.FromDateTime(DateTime.Today)),
            ProjectId = RowDelta.NormUpperKey(ServerSyncHelper.ColumnText(row, "project_id")),
            StaffId = Convert.ToInt64(ServerSyncHelper.Col(row, "staff_id") ?? 0L, CultureInfo.InvariantCulture),
            OtherStaffs = ServerSyncHelper.ColumnText(row, "other_staffs"),
            ClaimType = ServerSyncHelper.ColumnText(row, "claim_type_code").Trim(),
            VehiclePlate = ServerSyncHelper.ColumnText(row, "vehicle_plate"),
            Description = ServerSyncHelper.ColumnText(row, "description"),
            VendorName = ServerSyncHelper.ColumnText(row, "vendor_name"),
            ReceiptNo = ServerSyncHelper.ColumnText(row, "receipt_no"),
            Amount = ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "amount")),
            TaxCode = ServerSyncHelper.ColumnText(row, "tax_code"),
            TaxAmount = ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "tax_amount")),
            Status = Enum.TryParse<ClaimStatus>(statusText, ignoreCase: true, out var st) ? st : ClaimStatus.Draft,
            PvNo = ServerSyncHelper.ColumnText(row, "pv_no"),
            PayoutDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "payout_date")),
            Remarks = ServerSyncHelper.ColumnText(row, "remarks"),
            ApprovedBy = ServerSyncHelper.ColumnText(row, "approved_by"),
            ApprovedDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "approved_date")),
            SubmittedVia = ServerDispatcher.NormalizeClaimSource(ServerSyncHelper.ColumnText(row, "submitted_via")),
            ReceiptFileId = ReadFileId(ServerSyncHelper.Col(row, "receipt_file_id")),
            ReceiptFileName = ServerSyncHelper.ColumnText(row, "receipt_file_name"),
            ServerUpdatedAt = RowDelta.ReadUpdatedAt(row)
        };
    }

    private static long? ReadFileId(object? raw)
    {
        if (raw == null || raw is DBNull) return null;
        try { long id = Convert.ToInt64(raw, CultureInfo.InvariantCulture); return id > 0 ? id : null; }
        catch { return null; }
    }

    // =========================================================================
    // 2c. RECEIPT ATTACH ON A SAVED CLAIM (keeps the delta baseline in step)
    // =========================================================================
    /// <summary>
    /// Links an uploaded receipt to saved claim <paramref name="claimId"/> and re-baselines that row so the
    /// <c>updated_at</c> bump is not reported as a concurrency conflict on the next save.
    /// </summary>
    internal static ClaimRecord? AttachReceiptToSavedClaim(long claimId, long fileId, string fileName)
    {
        var fresh = ServerDispatcher.UpdateClaimReceiptFile(claimId, fileId, fileName);
        if (fresh == null) return null;
        ClaimFilesCoordinator.RememberServerRows(new[] { fresh });
        ClaimBaseline.UpsertEntry(fresh.ClaimId, ServerDispatcher.ClaimFingerprint(fresh), fresh.ServerUpdatedAt);
        return fresh;
    }

    // =========================================================================
    // 3. FETCH CLAIMS WITH OFFLINE FALLBACK
    // =========================================================================
    internal static List<ClaimRecord> FetchClaimRecords()
    {
        EnsureLookupCaches();
        var list = ServerSyncHelper.FetchAuthoritativeList(Module, "ClaimRecord (claims_master)", _ =>
        {
            var claims = ServerDispatcher.FetchClaims();
            AppLogger.Info($"[PostgreSQL Query] claims_master returned {claims.Count} record(s).");
            // Only reached when the server answered: an empty result is an authoritative (empty) baseline.
            ClaimBaseline.Capture(claims, c => c.ClaimId, ServerDispatcher.ClaimFingerprint, c => c.ServerUpdatedAt);
            ClaimFilesCoordinator.RememberServerRows(claims);
            return claims;
        });
        EnrichClaims(list);
        return list;
    }

    /// <summary>Fills the UI-only columns ([JsonIgnore]: lost in offline snapshots) from the lookup caches.</summary>
    internal static void EnrichClaims(List<ClaimRecord> claims)
    {
        var vehicleGl = CurrentVehicleGlAccounts;
        foreach (var c in claims)
        {
            c.ProjectId = RowDelta.NormUpperKey(c.ProjectId);
            if (string.IsNullOrWhiteSpace(c.SqlAccountProject)) c.SqlAccountProject = SqlProjectOf(c.ProjectId);
            if (string.IsNullOrWhiteSpace(c.StaffName)) c.StaffName = StaffNameOf(c.StaffId);

            // Offline snapshots store the bare GL code: restore the dropdown label.
            var type = FindClaimType(c.ClaimType);
            if (type != null && !c.ClaimType.Contains(" - ", StringComparison.Ordinal)) c.ClaimType = type.DisplayLabel;

            if (string.IsNullOrWhiteSpace(c.ResolvedGlCode))
                c.ResolvedGlCode = ServerDispatcher.ResolveVehicleGlCode(c.ClaimType, c.VehiclePlate, vehicleGl).ResolvedCode;
            c.TotalAmount = c.Amount + c.TaxAmount;

            // Receipt file / Source are [JsonIgnore] or creation-only: restore from the server cache, then label.
            ClaimFilesCoordinator.RestoreServerFields(c);
            c.ReceiptFileDisplay = ClaimFilesCoordinator.DisplayFor(c);
        }
    }

    // =========================================================================
    // 4. LOOKUP LISTS FOR THE 'Data' SHEET (server first, offline cache second)
    // =========================================================================
    /// <summary>
    /// Refreshes the in-memory caches (SQL Accounting claim accounts mirrored first when reachable) and writes
    /// ProjectIDList / StaffIDList / StaffShortNameList / VehiclePlateList / ClaimTypeList / TaxCodeList.
    /// Runs on the Excel macro thread (ManagerEventsBase.SyncLookups).
    /// </summary>
    internal static void SyncLookupLists()
    {
        LoadLookupCaches(refreshFromSqlAccounting: true);
        WriteLookupLists();
    }

    private static void WriteLookupLists()
    {
        try
        {
            var projects = ProjectSqlMap.Keys.OrderBy(k => k, StringComparer.OrdinalIgnoreCase).ToList();
            if (projects.Count > 0) DataList.SyncValues("ProjectIDList", projects);

            // StaffIDList and StaffShortNameList are index-aligned ([ColumnSync] Staff ID <-> Staff Name).
            var staff = StaffNameMap.Where(kv => kv.Key > 0 && kv.Value.Length > 0).OrderBy(kv => kv.Key).ToList();
            if (staff.Count > 0)
            {
                DataList.SyncAlignedLists(new Dictionary<string, IEnumerable<string>>
                {
                    ["StaffIDList"] = staff.Select(s => s.Key.ToString(CultureInfo.InvariantCulture)).ToList(),
                    ["StaffShortNameList"] = staff.Select(s => s.Value).ToList()
                });
            }

            DataList.SyncVehiclePlateLists(ServerSyncHelper.LoadVehiclePlateDirectory(Module));

            var claimTypes = CurrentClaimTypes.Select(t => t.DisplayLabel).Where(l => l.Length > 0).ToList();
            if (claimTypes.Count > 0) DataList.SyncValues("ClaimTypeList", claimTypes);

            DataList.SyncValues("TaxCodeList", ClaimTaxCodes.All.Where(c => c.Length > 0).ToList());
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Lookup list sync failed: {ex.Message}");
        }
    }

    private static void LoadLookupCaches(bool refreshFromSqlAccounting)
    {
        var staffMap = new Dictionary<long, string>();
        try
        {
            foreach (var s in StaffLookupHelper.LoadCachedStaff().Where(s => s.StaffID > 0))
            {
                string shortName = s.StaffDetails?.StaffShortName?.Trim() ?? string.Empty;
                string name = shortName.Length > 0 ? shortName : s.StaffDetails?.StaffName?.Trim() ?? string.Empty;
                if (name.Length > 0) staffMap[s.StaffID] = name;
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Staff lookup failed: {ex.Message}"); }

        var projectMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            var rows = ServerSyncHelper.LookupFromServerOrSnapshot(Module, "project_master",
                db => db.Query<dynamic>("SELECT project_id, COALESCE(sql_account_project_code, '') AS sql_code FROM project_master ORDER BY project_id;")
                    .Select(r => (Id: ((object?)r.project_id)?.ToString() ?? string.Empty, Sql: ((object?)r.sql_code)?.ToString() ?? string.Empty))
                    .ToList(),
                () => (OfflineSnapshot.Load<List<ProjectRecord>>() ?? new List<ProjectRecord>())
                    .Select(p => (Id: p.ProjectCode ?? string.Empty, Sql: p.ProjectDetails?.SqlAccountProjectCode ?? string.Empty))
                    .ToList());
            foreach (var (id, sql) in rows)
            {
                string key = RowDelta.NormUpperKey(id);
                if (key.Length > 0) projectMap[key] = sql.Trim();
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Project lookup failed: {ex.Message}"); }

        if (refreshFromSqlAccounting) TryMirrorSqlClaimAccounts(out _);
        var (types, vehicles) = LoadClaimAccountsFromServerOrSnapshot();

        lock (_cacheSync)
        {
            _staffNameMap = staffMap;
            _projectSqlMap = projectMap;
            _claimTypes = types;
            _vehicleGlAccounts = vehicles;
            _cachesLoaded = true;
        }
        AppLogger.Info($"[{Module}] Lookup caches: {staffMap.Count} staff, {projectMap.Count} project(s), " +
            $"{types.Count} claim type(s), {vehicles.Count} vehicle GL sub-account(s).");
    }

    /// <summary>
    /// SQL Accounting (Firebird) -> PostgreSQL mirror. Never throws: an unreachable Firebird host is logged and the
    /// cached PostgreSQL lookup is used instead. Returns false with <paramref name="error"/> on failure.
    /// </summary>
    private static bool TryMirrorSqlClaimAccounts(out string error)
    {
        error = string.Empty;
        if (!ServerEnvironment.IsOnline)
        {
            error = "The server is offline.";
            return false;
        }

        AccountingClaimAccountsResult result;
        try
        {
            result = new FirebirdAccountingService().FetchClaimAccounts();
        }
        catch (Exception ex)
        {
            error = $"SQL Accounting is unreachable: {ex.Message}";
            AppLogger.Warn($"[{Module}] Firebird SQL Accounting unreachable ({ex.Message}); using cached PostgreSQL claim accounts.");
            return false;
        }

        try
        {
            ServerDispatcher.SyncSqlClaimAccounts(result);
            return true;
        }
        catch (Exception ex)
        {
            error = $"Mirroring claim accounts to the server failed: {ex.Message}";
            AppLogger.Warn($"[{Module}] lookup_sql_claim_types sync failed: {ex.Message}");
            return false;
        }
    }

    private static (List<ClaimTypeRecord> Types, List<VehicleGlAccountRecord> Vehicles) LoadClaimAccountsFromServerOrSnapshot()
    {
        List<ClaimTypeRecord>? types = null;
        List<VehicleGlAccountRecord>? vehicles = null;

        if (ServerEnvironment.IsOnline)
        {
            types = ServerSyncHelper.FetchWithOfflineFallback<List<ClaimTypeRecord>>($"{Module}.ClaimTypes", _ => ServerDispatcher.FetchClaimTypes());
            vehicles = ServerSyncHelper.FetchWithOfflineFallback<List<VehicleGlAccountRecord>>($"{Module}.VehicleGlAccounts", _ => ServerDispatcher.FetchVehicleGlAccounts());

            // Cache for offline sessions only when the server actually answered.
            if (ServerEnvironment.IsOnline)
            {
                if (types is { Count: > 0 }) OfflineSnapshot.Save(types, writeToDatabase: false);
                if (vehicles is { Count: > 0 }) OfflineSnapshot.Save(vehicles, writeToDatabase: false);
            }
        }

        types ??= OfflineSnapshot.Load<List<ClaimTypeRecord>>() ?? new List<ClaimTypeRecord>();
        vehicles ??= OfflineSnapshot.Load<List<VehicleGlAccountRecord>>() ?? new List<VehicleGlAccountRecord>();

        // Snapshots drop [JsonIgnore] VehicleSubAccountCount: derive it again.
        foreach (var t in types.Where(t => t.VehicleSubAccountCount == 0))
            t.VehicleSubAccountCount = vehicles.Count(v => !v.IsDisposed &&
                string.Equals(v.ParentGlCode, t.GlCode, StringComparison.OrdinalIgnoreCase));

        return (types.OrderBy(t => t.GlCode, StringComparer.Ordinal).ToList(), vehicles);
    }

    // =========================================================================
    // 5. RIBBON: SYNC SQL CLAIM TYPES (runs on the Excel macro thread)
    // =========================================================================
    internal static void SyncSqlClaimTypesInteractive()
    {
        try
        {
            if (!ServerEnvironment.IsOnline)
            {
                MessageBox.Show("The server is offline. Ping the server first, then sync the SQL Accounting claim types again.",
                    "Sync SQL Claim Types", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            bool mirrored;
            string error;
            using (LoadingOverlay.BeginScope("Claim Manager — Sync SQL Claim Types", "Reading claim accounts from SQL Accounting…",
                       operationKey: "Claim Manager — Syncing SQL Claim Types"))
            {
                mirrored = TryMirrorSqlClaimAccounts(out error);
                LoadingOverlay.Report("Refreshing claim type lists…");
                LoadLookupCaches(refreshFromSqlAccounting: false);
                WriteLookupLists();
                SheetMapper.PopulateClaimTypesTable();
            }

            int types = CurrentClaimTypes.Count;
            int vehicles = CurrentVehicleGlAccounts.Count;
            if (mirrored)
            {
                SheetOperations.ShowStatusConfirmation($"Synced {types} claim type(s) and {vehicles} vehicle GL sub-account(s) from SQL Accounting.");
                MessageBox.Show($"Synced from SQL Accounting:\n\n  • {types} claim type(s)\n  • {vehicles} per-vehicle GL sub-account(s)",
                    "Sync SQL Claim Types", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show($"{error}\n\nThe last synced claim types were loaded instead ({types} claim type(s), {vehicles} vehicle GL sub-account(s)).",
                    "Sync SQL Claim Types", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{Module}] SyncSqlClaimTypesInteractive failed", ex);
            MessageBox.Show($"Claim types could not be synced.\n\n{ex.Message}", "Sync SQL Claim Types",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
