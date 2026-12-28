namespace SKSB_App.InventoryManager;

using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Entry;
using SKSB_App.Core.WorkbookSave.Entry;

public class Events : ManagerEventsBase<InventoryDataset>
{
    // =========================================================================
    // 1. MODULE SAVE CONTRACT
    // =========================================================================
    // Static so it is fully initialised before ManagerEventsBase's constructor reads Contract.
    public static readonly SaveContract<InventoryDataset> InventorySyncDescriptor = new()
    {
        ModuleName = "Inventory Manager",
        ServerTableName = "inventory_items",
        ProvenanceTableKeys = SheetMapper.TableNames,
        WindowCaption = "Inventory_Manager",
        MasterSheetAliases = SheetMapper.MasterSheetAliases,
        MasterTableName = SheetMapper.MasterTableName,
        EnumsToSync = Array.Empty<Type>(),
        ExtractAndValidate = () => SheetMapper.ExtractInventoryDatasetWithDiagnostics(),
        IsDatasetEmpty = d => d == null || (d.Items.Count == 0 && d.Locations.Count == 0 && d.Tools.Count == 0
            && d.CheckIns.Count == 0 && d.CheckOuts.Count == 0),
        PopulateStartupWhenEmpty = true,
        SaveToServer = d => (ServerSyncCommands.SaveInventory(d, out string err), err),
        SaveToServerWithConflictCheck = (d, force) =>
        {
            bool ok = ServerSyncCommands.SaveInventoryWithDelta(d, force, out string err, out var conflicts);
            return (ok, err, conflicts);
        },
        OnAcceptServerValues = ServerSyncCommands.AcceptServerConflictBaselines,
        SaveToOffline = d => ServerSyncCommands.SaveInventoryOffline(d),
        PopulateWorksheet = d => SheetMapper.PopulateWorksheet(d),
        FetchFromServer = () => ServerSyncCommands.FetchInventoryDataset(),
        FormatConflictSummary = (local, server) =>
            $"  Local Offline : {local.Items.Count} item(s), {local.CheckIns.Count} check-in(s), {local.CheckOuts.Count} check-out(s)\n" +
            $"  Server Copy   : {server.Items.Count} item(s), {server.CheckIns.Count} check-in(s), {server.CheckOuts.Count} check-out(s)"
    };

    protected override SaveContract<InventoryDataset> Contract => InventorySyncDescriptor;

    // =========================================================================
    // 2. COMMAND ENTRY POINTS (Excel-DNA only registers commands on non-generic types)
    // =========================================================================
    public override void AutoOpen()
    {
        base.AutoOpen();
        InventoryFileActionOverlay.Register();
    }

    public override void AutoClose()
    {
        InventoryFileActionOverlay.Unregister();
        base.AutoClose();
    }

    public static void RunHotKeySave() => ExecuteHotKeySave();

    public static void RunDelayedAutoLoad() => ExecuteDelayedAutoLoad();
}
