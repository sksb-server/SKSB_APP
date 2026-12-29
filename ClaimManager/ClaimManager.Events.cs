namespace SKSB_App.ClaimManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Localization;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Entry;
using SKSB_App.Core.WorkbookSave.Entry;

public class Events : ManagerEventsBase<List<ClaimRecord>>
{
    // =========================================================================
    // 1. MODULE SAVE CONTRACT
    // =========================================================================
    // Static so it is fully initialised before ManagerEventsBase's constructor reads Contract.
    public static readonly SaveContract<List<ClaimRecord>> ClaimSyncDescriptor = new()
    {
        ModuleName = "Claim Manager",
        ServerTableName = "claims_master",
        ProvenanceTableKeys = new[] { "ClaimsTable", "StaffClaimsTable", "ClaimTypesTable" },
        WindowCaption = "Claim_Manager",
        MasterSheetAliases = SheetMapper.MasterSheetAliases,
        MasterTableName = SheetMapper.MasterTableName,
        EnumsToSync = Array.Empty<Type>(),
        ExtractAndValidate = () => SheetMapper.ExtractClaimRecordsWithDiagnostics(),
        IsDatasetEmpty = list => list == null || list.Count == 0,
        // Claim types and the summary sheet must populate even before the first claim exists.
        PopulateStartupWhenEmpty = true,
        SaveToServer = list => (ServerSyncCommands.SaveClaimsSilent(list, out string err), err),
        SaveToServerWithConflictCheck = (list, force) =>
        {
            bool ok = ServerSyncCommands.SaveClaimsWithDelta(list, force, out string err, out var conflicts);
            return (ok, err, conflicts);
        },
        // "Keep Server Values" in the pane's Conflict Mode: re-baseline only the conflicting rows.
        OnAcceptServerValues = ServerSyncCommands.AcceptServerConflictBaselines,
        SaveToOffline = list => ServerSyncCommands.SaveClaimsOffline(list),
        PopulateWorksheet = list => SheetMapper.PopulateWorksheet(list),
        // The delta save already returned what changed: when nobody else touched the server only the saved rows are patched
        // in place; otherwise the authoritative full list repopulates the sheet (no second fetch).
        // Queued receipts upload once their claims have server ids; the fresh linked rows are merged in.
        RefreshAfterSave = savedList =>
        {
            var outcome = ServerSyncCommands.TakeLastSaveOutcome();
            var fileUpdated = ClaimFilesCoordinator.FlushPendingUploadsAndReturnUpdated(savedList);

            if (outcome.HasRemoteChanges || outcome.FullList != null)
            {
                var full = outcome.FullList;
                if (full != null && fileUpdated.Count > 0)
                {
                    var byId = fileUpdated.Where(c => c.ClaimId > 0).GroupBy(c => c.ClaimId).ToDictionary(g => g.Key, g => g.Last());
                    for (int i = 0; i < full.Count; i++)
                        if (byId.TryGetValue(full[i].ClaimId, out var f)) full[i] = f;
                }
                SheetMapper.PopulateWorksheet(full ?? ServerSyncCommands.FetchClaimRecords());
                SheetMapper.FinishPayrollSave();
                ServerSyncCommands.ShowPendingErpSyncWarningIfAny();
                PromptPvSyncAfterSave();
                SKSB_App.Core.RuntimeUI.FileTree.FileTreeTaskPaneManager.RefreshActiveIfVisible();
                return;
            }

            // Surgical fast path: touched rows + file-linked rows (latest wins by Claim ID).
            var merged = new Dictionary<long, ClaimRecord>();
            foreach (var c in outcome.TouchedRows) if (c.ClaimId > 0) merged[c.ClaimId] = c;
            foreach (var c in fileUpdated) if (c.ClaimId > 0) merged[c.ClaimId] = c;
            var mergedTouched = merged.Values.ToList();
            ServerSyncCommands.EnrichClaims(mergedTouched);
            if (!SheetMapper.PatchSavedClaimsInSheet(mergedTouched))
                SheetMapper.PopulateWorksheet(ServerSyncCommands.FetchClaimRecords());
            SheetMapper.FinishPayrollSave();
            ServerSyncCommands.ShowPendingErpSyncWarningIfAny();
            PromptPvSyncAfterSave();
            SKSB_App.Core.RuntimeUI.FileTree.FileTreeTaskPaneManager.RefreshActiveIfVisible();
        },
        FetchFromServer = () => ServerSyncCommands.FetchClaimRecords(),
        HydrateProvenance = list =>
        {
            foreach (var c in list)
            {
                if (c.ClaimId <= 0) continue;
                string? ext = string.Equals(c.SubmittedVia, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase) ? SKSB_App.Core.Types.Attributes.ExternalSystems.SqlAccounting
                    : string.Equals(c.SubmittedVia, ClaimSources.Telegram, StringComparison.OrdinalIgnoreCase) ? SKSB_App.Core.Types.Attributes.ExternalSystems.Telegram
                    : null;
                if (ext != null)
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.SeedRowSource("ClaimsTable",
                        c.ClaimId.ToString(System.Globalization.CultureInfo.InvariantCulture), ext);
            }
        },
        ValidateOfflinePayload = list => list.Count > 0 && list.TrueForAll(c => c.IsFromSqlAccounting || (c.IsStaffClaim ? c.StaffId > 0 && !string.IsNullOrWhiteSpace(c.ProjectId) : c.Amount != 0m)),
        FormatConflictSummary = (local, server) =>
            $"  Local Offline : {local.Count} claim(s)\n" +
            $"  Server Copy   : {server.Count} claim(s)"
    };

    protected override SaveContract<List<ClaimRecord>> Contract => ClaimSyncDescriptor;

    /// <summary>
    /// Post-save (Save only) confirmation: offers to sync Approved, unsynced Petty Cash PVs to SQL Accounting, then patches
    /// the synced rows (Status Paid / PV No / Payout Date) in place. Runs on the macro thread inside RefreshAfterSave. Never throws.
    /// </summary>
    private static void PromptPvSyncAfterSave()
    {
        if (!ServerEnvironment.IsOnline) return;
        try
        {
            var syncedPaid = ClaimExporter.PromptAndSyncApprovedPvs(out string? syncWarn);
            if (syncedPaid.Count > 0)
            {
                ServerSyncCommands.EnrichClaims(syncedPaid);
                if (!SheetMapper.PatchSavedClaimsInSheet(syncedPaid))
                    SheetMapper.PopulateWorksheet(ServerSyncCommands.FetchClaimRecords());
            }
            if (!string.IsNullOrWhiteSpace(syncWarn))
            {
                SheetOperations.UnfreezeForModal();
                var owner = ExcelOwnerWindow.TryCreate();
                if (owner != null) MessageBox.Show(owner, syncWarn, Loc.T("claim.sync.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else MessageBox.Show(syncWarn, Loc.T("claim.sync.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Post-save PV sync prompt failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 2. SHEET-CHANGE OBSERVER (SQL Account Project / Resolved GL Code / SST 8% / summary refresh)
    // =========================================================================
    // Pinned in a static field so the same delegate instance is registered and later unregistered.
    private static readonly Action<dynamic, dynamic> SheetObserver = SheetMapper.OnSheetChanged;

    public override void AutoOpen()
    {
        base.AutoOpen();
        ParameterCells.RegisterChangeObserver(SheetObserver);
        SheetMapper.RegisterSummaryHooks();
        SheetMapper.RegisterClaimDropdowns();
        ClaimFileActionOverlay.Register();
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterWorkflowGuideProvider(SheetMapper.OutTableName, SheetMapper.BuildRowWorkflowGuide);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterWorkflowGuideProvider(SheetMapper.InTableName, SheetMapper.BuildRowWorkflowGuide);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterWorkflowGuideProvider(SheetMapper.StaffClaimsTableName, SheetMapper.BuildRowWorkflowGuide);
    }

    public override void AutoClose()
    {
        ClaimFileActionOverlay.Unregister();
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterWorkflowGuideProvider(SheetMapper.OutTableName);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterWorkflowGuideProvider(SheetMapper.InTableName);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterWorkflowGuideProvider(SheetMapper.StaffClaimsTableName);
        SheetMapper.UnregisterSummaryHooks();
        SKSB_App.Core.RuntimeUI.DropDown.CustomDropdowns.Clear();
        ParameterCells.UnregisterChangeObserver(SheetObserver);
        base.AutoClose();
    }

    // =========================================================================
    // 3. LOOKUP SYNCHRONISATION (runs on the Excel macro thread via the base class)
    // =========================================================================
    protected override void SyncCustomLookups(bool isInteractive) => ServerSyncCommands.SyncLookupLists();

    // =========================================================================
    // 4. COMMAND ENTRY POINTS (Excel-DNA only registers commands on non-generic types)
    // =========================================================================
    public static void RunHotKeySave() => ExecuteHotKeySave();

    public static void RunDelayedAutoLoad() => ExecuteDelayedAutoLoad();
}
