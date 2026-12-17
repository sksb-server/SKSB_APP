namespace SKSB_App.ProjectManager;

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
    protected override string TabLabel => "Project Manager";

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
        return _lastSyncCache?.AnySyncing == true ? "Portal\nSyncing…" : "Project\nSync";
    }

    public string GetProjectSyncScreentip(IRibbonControl c)
    {
        KickRefreshIfStale();
        var cache = _lastSyncCache;
        return cache != null && !string.IsNullOrWhiteSpace(cache.LatestSyncAtMyt)
            ? $"External Portal Sync — Last: {cache.LatestSyncAtMyt}"
            : "External Portal Sync (Salesforce / Oracle / Gmail)";
    }

    public string GetProjectSyncSupertip(IRibbonControl c)
    {
        KickRefreshIfStale();
        var sb = new System.Text.StringBuilder();
        var portals = _lastSyncCache?.Portals;
        if (portals is { Count: > 0 })
        {
            foreach (var p in portals)
                sb.AppendLine($"{p.Name}: {(string.IsNullOrWhiteSpace(p.LastRunAtMyt) ? "never" : p.LastRunAtMyt)} ({p.State})");
        }
        else
        {
            sb.AppendLine("Salesforce iJob, Oracle Fusion MWO/Invoices, Gmail IMAP: status loading…");
        }
        sb.AppendLine();
        sb.Append("Click to view live sync status or trigger a manual sync now. After sync completes, click Load from System to pull new/updated projects.");
        return sb.ToString();
    }

    [ComVisible(true)]
    public void OnProjectPortalSyncClicked(IRibbonControl c)
    {
        try
        {
            SheetOperations.UnfreezeForModal();
            using var dlg = new PortalSyncDialog(InvalidateSyncButton, s => { _lastSyncCache = s; _lastSyncFetchedUtc = DateTime.UtcNow; });
            dlg.ShowDialog();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Project Sync failed to open: " + ex.Message, "Project Sync", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private sealed class PortalSyncDialog : Form
    {
        private readonly Action _invalidate;
        private readonly Action<PortalSyncStatusResponse> _cacheUpdate;
        private readonly ListView _list = new() { View = View.Details, FullRowSelect = true, GridLines = true, Dock = DockStyle.Fill };
        private readonly Label _message = new() { Dock = DockStyle.Fill, AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        private readonly FlowLayoutPanel _buttons = new() { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = true };
        private bool _busy;

        public PortalSyncDialog(Action invalidate, Action<PortalSyncStatusResponse> cacheUpdate)
        {
            _invalidate = invalidate;
            _cacheUpdate = cacheUpdate;
            Text = "Project Sync — External Portals";
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(780, 520);
            MinimizeBox = false; MaximizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;

            _list.Columns.Add("Portal", 220);
            _list.Columns.Add("State", 90);
            _list.Columns.Add("Last Sync (MYT)", 200);
            _list.Columns.Add("Next Scheduled (MYT)", 200);

            var note = new Label
            {
                Dock = DockStyle.Fill,
                Text = "What syncs: Salesforce iJob (~30 min), Oracle MWO/Invoices (07:30 & 18:30 MYT), Gmail sksb.system@gmail.com (10 min), OneDrive folders (~12 min).\n" +
                       "NOT synced: Actual Return stays SQL Accounting only; pre-2026 closed POs; Oracle Work Confirmations; manually Cancelled projects.\n" +
                       "After a sync, click Load from System to pull new/updated projects.",
            };

            AddButton("Sync All Portals", "all");
            AddButton("Salesforce (iJob)", "salesforce");
            AddButton("Oracle (MWO/Inv)", "oracle");
            AddButton("Gmail", "gmail");
            var refresh = new Button { Text = "Refresh Status", AutoSize = true };
            refresh.Click += async (_, _) => await RefreshAsync();
            var close = new Button { Text = "Close", AutoSize = true, DialogResult = DialogResult.Cancel };
            _buttons.Controls.Add(refresh);
            _buttons.Controls.Add(close);
            CancelButton = close;

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(10) };
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 70));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 70));
            layout.Controls.Add(_list, 0, 0);
            layout.Controls.Add(_message, 0, 1);
            layout.Controls.Add(note, 0, 2);
            layout.Controls.Add(_buttons, 0, 3);
            Controls.Add(layout);

            Shown += async (_, _) => await RefreshAsync();
        }

        private void AddButton(string text, string target)
        {
            var b = new Button { Text = text, AutoSize = true };
            b.Click += async (_, _) => await TriggerAsync(target);
            _buttons.Controls.Add(b);
        }

        private async Task RefreshAsync()
        {
            if (_busy) return;
            _busy = true;
            try
            {
                _message.Text = "Loading status…";
                var s = await Task.Run(() => PortalSyncClient.GetStatusAsync());
                _cacheUpdate(s);
                _list.Items.Clear();
                foreach (var p in s.Portals)
                    _list.Items.Add(new ListViewItem(new[] { p.Name, p.State, p.LastRunAtMyt ?? "never", p.NextRunAtMyt ?? "-" }));
                _message.Text = s.AnySyncing ? "A sync is currently running." : "Status updated.";
                _invalidate();
            }
            catch (Exception ex) { _message.Text = "Status unavailable: " + ex.Message; }
            finally { _busy = false; }
        }

        private async Task TriggerAsync(string target)
        {
            if (_busy) return;
            try
            {
                _message.Text = "Requesting sync…";
                var r = await Task.Run(() => PortalSyncClient.TriggerAsync(target));
                var msg = !string.IsNullOrWhiteSpace(r.Message)
                    ? r.Message!
                    : $"Triggered: {string.Join(", ", r.Triggered)}"
                      + (r.AlreadyRunning.Count > 0 ? $" | Already running: {string.Join(", ", r.AlreadyRunning)}" : "")
                      + (r.Errors.Count > 0 ? $" | Errors: {string.Join("; ", r.Errors)}" : "");
                _message.Text = msg;
            }
            catch (Exception ex) { _message.Text = "Sync request failed: " + ex.Message; }
            await RefreshAsync();
            _invalidate();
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
