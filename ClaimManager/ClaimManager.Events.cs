namespace SKSB_App.ClaimManager;

using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.Types;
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
                ServerSyncCommands.ShowPendingErpSyncWarningIfAny();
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
            ServerSyncCommands.ShowPendingErpSyncWarningIfAny();
            SKSB_App.Core.RuntimeUI.FileTree.FileTreeTaskPaneManager.RefreshActiveIfVisible();
        },
        FetchFromServer = () => ServerSyncCommands.FetchClaimRecords(),
        ValidateOfflinePayload = list => list.Count > 0 && list.TrueForAll(c => c.IsFromSqlAccounting || c.IsSupplierPayment || string.Equals(c.Direction, ClaimDirections.In, StringComparison.OrdinalIgnoreCase) || (c.StaffId > 0 && !string.IsNullOrWhiteSpace(c.ProjectId))),
        FormatConflictSummary = (local, server) =>
            $"  Local Offline : {local.Count} claim(s)\n" +
            $"  Server Copy   : {server.Count} claim(s)"
    };

    protected override SaveContract<List<ClaimRecord>> Contract => ClaimSyncDescriptor;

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
    }

    public override void AutoClose()
    {
        ClaimFileActionOverlay.Unregister();
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterWorkflowGuideProvider(SheetMapper.OutTableName);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterWorkflowGuideProvider(SheetMapper.InTableName);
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
