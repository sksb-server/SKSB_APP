namespace SKSB_App.VehicleManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookSave.Entry;

[ComVisible(true)]
public class RibbonController : ManagerRibbonBase
{
    // =========================================================================
    // 1. MODULE DESCRIPTOR
    // =========================================================================
    protected override ISaveContract Contract => Events.VehicleSyncDescriptor;
    protected override string TabId => "tabVehicleManager";
    protected override string TabLabel => "Vehicle Manager";

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpVehiclePersistence",
        groupLabel: "Fleet Database Sync",
        loadId: "btnLoadVehicles",
        loadScreentip: "Load Vehicle Records",
        loadSupertip: "Fetches all vehicle master records and logs from PostgreSQL or offline storage.",
        saveId: "btnSaveVehicles",
        saveScreentip: "Save Vehicle Records",
        saveSupertip: "Validates and commits fleet specifications, maintenance records and insurance claims.");

    // =========================================================================
    // 1a. WORKFLOW GUIDE
    // =========================================================================
    protected override WorkflowGuideSpec? WorkflowGuide => WorkflowGuideCatalog.Vehicle;

    protected override string GetCustomGroupsXml() => @"
                <group id='grpFuelImport' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree'
                                getLabel='GetCustomLabel'
                                size='large'
                                imageMso='Folder'
                                getScreentip='GetCustomScreentip'
                                getSupertip='GetCustomSupertip'
                                getPressed='GetFileTreePanelPressed'
                                onAction='OnToggleFileTreePanelClicked' />
                  <button id='btnSortAndHealOdometers'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetCustomLabel'
                          size='large'
                          imageMso='SortAscendingExcel'
                          getScreentip='GetCustomScreentip'
                          getSupertip='GetCustomSupertip'
                          onAction='OnSortAndHealOdometersClick' />
                  <button id='btnFuelPortalSync'
                          getLabel='GetFuelSyncLabel'
                          size='large'
                          imageMso='RefreshAll'
                          getScreentip='GetFuelSyncScreentip'
                          getSupertip='GetFuelSyncSupertip'
                          onAction='OnFuelPortalSyncClicked' />
                </group>";

    protected override string FileTreeManagerKey => "vehicle";

    protected override void OnFileTreeNavigateToEntity(string entityId) => SheetMapper.SelectRowBySourceFile(entityId);

    // Original behaviour: an empty fetch still populates (clears) the worksheet.
    protected override bool PopulateWhenEmpty => true;
    protected override bool ShowEmptyLoadDialog => false;

    // =========================================================================
    // 2. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();

    // =========================================================================
    // EXTERNAL PORTAL SYNC (cached; ribbon callbacks never block the UI thread)
    // =========================================================================
    private static PortalSyncStatusResponse? _lastSyncCache;
    private static DateTime _lastSyncFetchedUtc = DateTime.MinValue;
    private static int _refreshing;

    private static void KickRefreshIfStale()
    {
        if (_lastSyncCache != null && (DateTime.UtcNow - _lastSyncFetchedUtc).TotalSeconds < 45) return;
        if (Interlocked.CompareExchange(ref _refreshing, 1, 0) != 0) return;
        _ = Task.Run(async () =>
        {
            try
            {
                var status = await PortalSyncClient.GetStatusAsync("vehicle").ConfigureAwait(false);
                _lastSyncCache = status;
            }
            catch { /* offline / server unavailable: keep previous cache */ }
            finally
            {
                _lastSyncFetchedUtc = DateTime.UtcNow;
                Interlocked.Exchange(ref _refreshing, 0);
                InvalidateSyncButton();
            }
        });
    }

    private static void InvalidateSyncButton()
    {
        try
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { RibbonUi?.InvalidateControl("btnFuelPortalSync"); } catch { }
            });
        }
        catch { }
    }

    public string GetFuelSyncLabel(IRibbonControl c)
    {
        KickRefreshIfStale();
        return _lastSyncCache?.AnySyncing == true ? Loc.T("vehicle.sync.label.syncing") : Loc.T("vehicle.sync.label.idle");
    }

    public string GetFuelSyncScreentip(IRibbonControl c)
    {
        KickRefreshIfStale();
        var cache = _lastSyncCache;
        return cache != null && !string.IsNullOrWhiteSpace(cache.LatestSyncAtMyt)
            ? Loc.T("vehicle.sync.screentip.last", cache.LatestSyncAtMyt)
            : Loc.T("vehicle.sync.screentip.default");
    }

    public string GetFuelSyncSupertip(IRibbonControl c)
    {
        KickRefreshIfStale();
        var sb = new System.Text.StringBuilder();
        var portals = _lastSyncCache?.Portals;
        if (portals is { Count: > 0 })
        {
            foreach (var p in portals)
                sb.AppendLine($"{p.Name}: {(string.IsNullOrWhiteSpace(p.LastRunAtMyt) ? Loc.T("vehicle.sync.never") : p.LastRunAtMyt)} ({p.State})");
        }
        else
        {
            sb.AppendLine(Loc.T("vehicle.sync.loading"));
        }
        sb.AppendLine();
        sb.Append(Loc.T("vehicle.sync.supertip.hint"));
        return sb.ToString();
    }

    [ComVisible(true)]
    public void OnFuelPortalSyncClicked(IRibbonControl c)
    {
        try
        {
            SheetOperations.UnfreezeForModal();
            using var dlg = new PortalSyncDialog(
                Loc.T("vehicle.sync.dlg.title"),
                Loc.T("vehicle.sync.dlg.desc"),
                new[] { (Loc.T("vehicle.sync.btn.all"), "vehicle"), (Loc.T("vehicle.sync.btn.petronas"), "petronas"), (Loc.T("vehicle.sync.btn.gmail"), "gmail") },
                "vehicle", InvalidateSyncButton, s => { _lastSyncCache = s; _lastSyncFetchedUtc = DateTime.UtcNow; });
            dlg.ShowDialog();
        }
        catch (Exception ex)
        {
            MessageBox.Show(Loc.T("vehicle.sync.msg.openFailed", ex.Message), Loc.T("vehicle.sync.msg.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    // =========================================================================
    // 3. SORT & MATCH ODOMETERS CALLBACK
    // =========================================================================
    protected override void RegisterCustomAiCommands() => AiCommandRegistry.Register(
        AiCommand("vehicle.sort_heal_odometers", "Sort & Heal Odometers", "vehicle", AiCommandTier.Confirm, "Sort vehicle log rows and repair odometer readings.", ManagerAccessLevel.Edit,
            () => OnSortAndHealOdometersClick(null!)));
    public void OnSortAndHealOdometersClick(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        // COM work must run on Excel's main thread. The engine restores ScreenUpdating / EnableEvents
        // before returning, so the summary dialogs below are safe to show.
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                SheetMapper.OdometerReconcileResult result;
                using (LoadingOverlay.BeginScope(
                    Loc.T("vehicle.sortOdo.overlayTitle", ModuleDisplayName),
                    Loc.T("vehicle.sortOdo.overlayStep"),
                    operationKey: "Vehicle Manager — Sorting & Matching Odometers"))
                {
                    result = SheetMapper.SortAndHealOdometers();
                }

                if (result.RowsSorted == 0)
                {
                    MessageBox.Show(Loc.T("vehicle.sortOdo.emptyBody"), Loc.T("vehicle.sortOdo.emptyTitle"),
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                string summary = Loc.T(
                    "vehicle.sortOdo.completeBody",
                    result.RowsSorted,
                    result.VehiclesMatched,
                    result.FlaggedPlates,
                    result.HoursNormalized,
                    result.InvalidZeroed);

                if (result.FlaggedPlates > 0)
                    summary += "\n\n" + Loc.T("vehicle.sortOdo.flaggedNote");

                MessageBox.Show(summary, Loc.T("vehicle.sortOdo.completeTitle"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(Loc.T("vehicle.sortOdo.errorBody", ex.Message), Loc.T("vehicle.sortOdo.errorTitle"),
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        });
    }
}
