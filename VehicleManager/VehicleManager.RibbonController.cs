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
        return _lastSyncCache?.AnySyncing == true ? "Fuel\nSyncing…" : "Fuel\nSync";
    }

    public string GetFuelSyncScreentip(IRibbonControl c)
    {
        KickRefreshIfStale();
        var cache = _lastSyncCache;
        return cache != null && !string.IsNullOrWhiteSpace(cache.LatestSyncAtMyt)
            ? $"Fuel Portal Sync — Last: {cache.LatestSyncAtMyt}"
            : "Fuel Portal Sync (PETRONAS SmartPay)";
    }

    public string GetFuelSyncSupertip(IRibbonControl c)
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
            sb.AppendLine("PETRONAS SmartPay: status loading…");
        }
        sb.AppendLine();
        sb.Append("Click to view live sync status or trigger a manual sync now. After sync completes, click Load from System to pull new/updated odometer logs.");
        return sb.ToString();
    }

    [ComVisible(true)]
    public void OnFuelPortalSyncClicked(IRibbonControl c)
    {
        try
        {
            SheetOperations.UnfreezeForModal();
            using var dlg = new FuelSyncDialog(InvalidateSyncButton, s => { _lastSyncCache = s; _lastSyncFetchedUtc = DateTime.UtcNow; });
            dlg.ShowDialog();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Fuel Sync failed to open: " + ex.Message, "Fuel Sync", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private sealed class FuelSyncDialog : Form
    {
        private readonly Action _invalidate;
        private readonly Action<PortalSyncStatusResponse> _cacheUpdate;
        private readonly ListView _list = new() { View = View.Details, FullRowSelect = true, GridLines = true, Dock = DockStyle.Fill };
        private readonly Label _message = new() { Dock = DockStyle.Fill, AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        private readonly FlowLayoutPanel _buttons = new() { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = true };
        private bool _busy;

        public FuelSyncDialog(Action invalidate, Action<PortalSyncStatusResponse> cacheUpdate)
        {
            _invalidate = invalidate;
            _cacheUpdate = cacheUpdate;
            Text = "Fuel Sync — External Portals";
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
                Text = "What syncs: PETRONAS SmartPay (08:00, 13:00 & 19:00 MYT) and Gmail IMAP for Shell/fuel statement emails (every 10 min).\n" +
                       "Transactions are automatically deduplicated, matched to vehicles/cards, and reconciled into Odometers.\n" +
                       "After a sync completes, click Load from System to pull new/updated odometer logs.",
            };

            void AddButton(string text, string target)
            {
                var b = new Button { Text = text, AutoSize = true };
                b.Click += async (_, _) => await TriggerAsync(target);
                _buttons.Controls.Add(b);
            }

            AddButton("Sync All Fuel Now", "vehicle");
            AddButton("PETRONAS Only", "petronas");
            AddButton("Gmail (Shell) Only", "gmail");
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

        private async Task RefreshAsync()
        {
            if (_busy) return;
            _busy = true;
            try
            {
                _message.Text = "Loading status…";
                var s = await Task.Run(() => PortalSyncClient.GetStatusAsync("vehicle"));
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
