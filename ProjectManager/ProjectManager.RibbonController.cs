namespace SKSB_App.ProjectManager;

using SKSB_App.Core.Localization;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookSave.Entry;

[ComVisible(true)]
public class RibbonController : ManagerRibbonBase
{
    // =========================================================================
    // 1. MODULE DESCRIPTOR
    // =========================================================================
    protected override ISaveContract Contract => Events.ProjectSyncDescriptor;
    protected override string TabId => "tabProjectManager";
    protected override string TabLabel => Loc.T("module.project.name");

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpProjectPersistence",
        groupLabel: "Project Database Sync",
        loadId: "btnLoadProjects",
        loadScreentip: "Load Project Records",
        loadSupertip: "Fetches project masters, daily summaries and companies from PostgreSQL or offline storage.",
        saveId: "btnSaveProjects",
        saveScreentip: "Save Project Records",
        saveSupertip: "Validates and commits all project sheets, daily summaries and companies.");

    protected override WorkflowGuideSpec? WorkflowGuide => WorkflowGuideCatalog.Project;

    protected override string GetCustomGroupsXml() => @"
                <group id='grpProjectImport' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree'
                                getLabel='GetCustomLabel'
                                size='large'
                                imageMso='Folder'
                                getScreentip='GetCustomScreentip'
                                getSupertip='GetCustomSupertip'
                                getPressed='GetFileTreePanelPressed'
                                onAction='OnToggleFileTreePanelClicked' />
                  <button id='btnProjectPortalSync'
                          getLabel='GetProjectSyncLabel'
                          size='large'
                          imageMso='RefreshAll'
                          getScreentip='GetProjectSyncScreentip'
                          getSupertip='GetProjectSyncSupertip'
                          onAction='OnProjectPortalSyncClicked' />
                </group>";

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
                var status = await PortalSyncClient.GetStatusAsync().ConfigureAwait(false);
                _lastSyncCache = status;
            }
            catch { /* offline / server unavailable: keep previous cache */ }
            finally
            {
                _lastSyncFetchedUtc = DateTime.UtcNow; // also throttles retries on failure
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
                try { RibbonUi?.InvalidateControl("btnProjectPortalSync"); } catch { }
            });
        }
        catch { }
    }

    public string GetProjectSyncLabel(IRibbonControl c)
    {
        KickRefreshIfStale();
        return _lastSyncCache?.AnySyncing == true ? Loc.T("project.sync.label.syncing") : Loc.T("project.sync.label.idle");
    }

    public string GetProjectSyncScreentip(IRibbonControl c)
    {
        KickRefreshIfStale();
        var cache = _lastSyncCache;
        return cache != null && !string.IsNullOrWhiteSpace(cache.LatestSyncAtMyt)
            ? Loc.T("project.sync.screentip.last", cache.LatestSyncAtMyt)
            : Loc.T("project.sync.screentip.default");
    }

    public string GetProjectSyncSupertip(IRibbonControl c)
    {
        KickRefreshIfStale();
        var sb = new System.Text.StringBuilder();
        var portals = _lastSyncCache?.Portals;
        if (portals is { Count: > 0 })
        {
            foreach (var p in portals)
                sb.AppendLine($"{p.Name}: {(string.IsNullOrWhiteSpace(p.LastRunAtMyt) ? Loc.T("project.sync.never") : p.LastRunAtMyt)} ({p.State})");
        }
        else
        {
            sb.AppendLine(Loc.T("project.sync.loading"));
        }
        sb.AppendLine();
        sb.Append(Loc.T("project.sync.supertip.hint"));
        return sb.ToString();
    }

    [ComVisible(true)]
    public void OnProjectPortalSyncClicked(IRibbonControl c)
    {
        try
        {
            SheetOperations.UnfreezeForModal();
            using var dlg = new PortalSyncDialog(
                Loc.T("project.sync.dlg.title"),
                Loc.T("project.sync.dlg.desc"),
                new[] { (Loc.T("project.sync.btn.all"), "all"), (Loc.T("project.sync.btn.salesforce"), "salesforce"), (Loc.T("project.sync.btn.oracle"), "oracle"), (Loc.T("project.sync.btn.gmail"), "gmail") },
                null, InvalidateSyncButton, s => { _lastSyncCache = s; _lastSyncFetchedUtc = DateTime.UtcNow; });
            dlg.ShowDialog();
        }
        catch (Exception ex)
        {
            MessageBox.Show(Loc.T("project.sync.msg.openFailed", ex.Message), Loc.T("project.sync.msg.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    protected override void RegisterCustomAiCommands() => AiCommandRegistry.Register(
        AiCommand("project.portal_sync", "Project Portal Sync", "project", AiCommandTier.HighImpact, "Sync projects to the client portal.", ManagerAccessLevel.Edit,
            () => ExcelAsyncUtil.QueueAsMacro(() => OnProjectPortalSyncClicked(null!)), requireOnline: true));
    protected override string FileTreeManagerKey => "project";

    protected override void OnFileTreeNavigateToEntity(string entityId) => SheetMapper.SelectProjectRow(entityId);

    // An empty fetch still populates (clears) the worksheets and reloads the Companies table.
    protected override bool PopulateWhenEmpty => true;
    protected override bool ShowEmptyLoadDialog => false;

    // =========================================================================
    // 2. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();

}
