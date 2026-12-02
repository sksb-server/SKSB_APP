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
        EnumsToSync = new[] { typeof(ClaimStatus) },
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
        // The delta save already returned the authoritative list (server ids, other users' rows): no second fetch.
        // Queued receipts upload once their claims have server ids; linking bumps updated_at, so re-fetch then.
        RefreshAfterSave = savedList =>
        {
            var fresh = ServerSyncCommands.TakeLastSavedServerList();
            if (ClaimFilesCoordinator.FlushPendingUploads(savedList) > 0) fresh = ServerSyncCommands.FetchClaimRecords();
            SheetMapper.PopulateWorksheet(fresh ?? ServerSyncCommands.FetchClaimRecords());
        },
        FetchFromServer = () => ServerSyncCommands.FetchClaimRecords(),
        ValidateOfflinePayload = list => list.Count > 0 && list.TrueForAll(c => c.StaffId > 0 && !string.IsNullOrWhiteSpace(c.ProjectId)),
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
        ClaimFileActionOverlay.Register();
    }

    public override void AutoClose()
    {
        ClaimFileActionOverlay.Unregister();
        SheetMapper.UnregisterSummaryHooks();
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
