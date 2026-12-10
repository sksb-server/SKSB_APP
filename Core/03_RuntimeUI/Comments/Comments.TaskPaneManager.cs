namespace SKSB_App.Core.RuntimeUI.Comments;

using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Comments;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>
/// Owns the right-docked "Comments" Custom Task Pane (one per workbook window).
/// All public members must be called on Excel's macro thread unless suffixed <c>Async</c>.
/// </summary>
public static class CommentsTaskPaneManager
{
    // =========================================================================
    // 1. PANE REGISTRY
    // =========================================================================
    private const int DefaultPaneWidth = 380;

    /// <summary>Wired by <c>ManagerRibbonBase</c> (Phase 4) to invalidate the Comments ribbon button/badge.</summary>
    public static Action? RibbonInvalidator { get; set; }

    private sealed class PaneEntry
    {
        public CustomTaskPane Pane = null!;
        public CommentsTaskPaneControl Control = null!;
        public string ModuleName = string.Empty;
        public string ManagerKey = string.Empty;
        public Action<ManagerComment>? NavigateHandler;
        public Action? CountsHandler;
    }

    private static readonly Dictionary<string, PaneEntry> _panes = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>O(1) fast-exit flag for the selection hooks.</summary>
    private static bool _anyPaneVisible;

    private static CustomTaskPaneEvents_VisibleStateChangeEventHandler? _visibleStateChangedHandler; // pinned
    private static Action? _languageChangedHandler;                                                  // pinned
    private static Action? _statusChangedHandler;                                                    // pinned
    private static bool _languageHooked;
    private static bool _statusHooked;

    private delegate void CommentsSheetSelectionChangeDelegate(dynamic sh, dynamic target);
    private delegate void CommentsSheetActivateDelegate(dynamic sh);
    private static dynamic? _xlAppHooked;
    private static CommentsSheetSelectionChangeDelegate? _selectionHandler;                         // pinned
    private static CommentsSheetActivateDelegate? _activateHandler;                                 // pinned

    private static string BuildKey(dynamic xlApp, dynamic wb)
    {
        string fullName = string.Empty;
        try { fullName = Convert.ToString(wb.FullName) ?? string.Empty; } catch { }
        string hwnd = "0";
        try { hwnd = Convert.ToString(xlApp.ActiveWindow?.Hwnd) ?? "0"; } catch { }
        return $"{fullName}|{hwnd}";
    }

    private static bool IsAlive(PaneEntry entry)
    {
        try
        {
            if (entry.Control.IsDisposed) return false;
            _ = entry.Pane.Visible;
            _ = entry.Pane.Window; // throws once the hosting window has been closed
            return true;
        }
        catch { return false; }
    }

    private static void DisposeEntry(PaneEntry entry)
    {
        try { if (entry.NavigateHandler != null) entry.Control.NavigateRequested -= entry.NavigateHandler; } catch { }
        try { if (entry.CountsHandler != null) entry.Control.CountsChanged -= entry.CountsHandler; } catch { }
        try { if (_visibleStateChangedHandler != null) entry.Pane.VisibleStateChange -= _visibleStateChangedHandler; } catch { }
        try { entry.Pane.Visible = false; } catch { }
        try { entry.Pane.Delete(); } catch { }
    }

    private static void PruneDeadPanes()
    {
        foreach (var key in _panes.Where(kv => !IsAlive(kv.Value)).Select(kv => kv.Key).ToList())
        {
            DisposeEntry(_panes[key]);
            _panes.Remove(key);
        }
    }

    private static void RecomputeAnyVisible()
    {
        bool any = false;
        foreach (var entry in _panes.Values)
        {
            try { if (entry.Pane.Visible) { any = true; break; } } catch { }
        }
        _anyPaneVisible = any;
    }

    private static PaneEntry? FindForActiveWindow()
    {
        if (_panes.Count == 0) return null;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return null;
            return _panes.TryGetValue(BuildKey(xlApp, wb), out PaneEntry? entry) ? entry : null;
        }
        catch { return null; }
    }

    private static string ResolveManagerKey(string moduleName)
    {
        string active = AuthContext.ActiveModuleKey;
        if (!string.IsNullOrWhiteSpace(active)) return active.Trim().ToLowerInvariant();
        string compact = (moduleName ?? string.Empty).Replace(" ", string.Empty).Trim().ToLowerInvariant();
        return compact.EndsWith("manager", StringComparison.Ordinal) ? compact[..^"manager".Length] : compact;
    }

    // =========================================================================
    // 2. HOOKS
    // =========================================================================
    private static void EnsureSelectionEventsHooked(dynamic xlApp)
    {
        if (_xlAppHooked != null) return;
        try
        {
            _selectionHandler ??= OnSelectionChanged;
            _activateHandler ??= OnSheetActivated;
            xlApp.SheetSelectionChange += _selectionHandler;
            xlApp.SheetActivate += _activateHandler;
            _xlAppHooked = xlApp;
        }
        catch (Exception ex)
        {
            try { if (_selectionHandler != null) xlApp.SheetSelectionChange -= _selectionHandler; } catch { }
            try { if (_activateHandler != null) xlApp.SheetActivate -= _activateHandler; } catch { }
            AppLogger.Warn($"[CommentsTaskPane] Could not hook Excel selection events: {ex.Message}");
        }
    }

    private static void HookGlobalEvents()
    {
        if (!_languageHooked)
        {
            _languageHooked = true;
            _languageChangedHandler ??= () => { try { ExcelAsyncUtil.QueueAsMacro(RefreshAllLanguage); } catch { } };
            Loc.LanguageChanged += _languageChangedHandler;
        }
        if (!_statusHooked)
        {
            _statusHooked = true;
            _statusChangedHandler ??= () => { try { ExcelAsyncUtil.QueueAsMacro(OnServerStatusChanged); } catch { } };
            ServerEnvironment.StatusChanged += _statusChangedHandler;
        }
    }

    private static void RefreshAllLanguage()
    {
        PruneDeadPanes();
        foreach (var entry in _panes.Values)
        {
            try { entry.Control.RefreshLanguage(); } catch { }
        }
    }

    private static void OnServerStatusChanged()
    {
        try
        {
            PruneDeadPanes();
            foreach (var entry in _panes.Values)
            {
                bool visible = false;
                try { visible = entry.Pane.Visible; } catch { }
                if (visible && !entry.Control.IsDisposed) entry.Control.TriggerRefresh(markRead: true);
                if (!string.IsNullOrEmpty(entry.ManagerKey)) _ = RefreshBadgeCountsAsync(entry.ManagerKey);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CommentsTaskPane] Status refresh failed: {ex.Message}");
        }
    }

    private static void OnSelectionChanged(dynamic sh, dynamic target)
    {
        if (!_anyPaneVisible) return;
        try
        {
            var entry = FindForActiveWindow();
            if (entry == null || entry.Control.IsDisposed) return;
            bool visible;
            try { visible = entry.Pane.Visible; } catch { return; }
            if (!visible) return;
            entry.Control.UpdateSelectionAnchor(CommentAnchorResolver.Resolve(sh, target));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CommentsTaskPane] Selection update failed: {ex.Message}");
        }
    }

    private static void OnSheetActivated(dynamic sh)
    {
        if (!_anyPaneVisible) return;
        try
        {
            var entry = FindForActiveWindow();
            if (entry == null || entry.Control.IsDisposed) return;
            bool visible;
            try { visible = entry.Pane.Visible; } catch { return; }
            if (!visible) return;
            entry.Control.UpdateSelectionAnchor(CommentAnchorResolver.ResolveActiveSelection(ExcelDnaUtil.Application));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CommentsTaskPane] Sheet activation refresh failed: {ex.Message}");
        }
    }

    private static void OnPaneVisibleStateChanged(CustomTaskPane pane)
    {
        try
        {
            RecomputeAnyVisible();
            bool visible = false;
            try { visible = pane.Visible; } catch { }
            if (visible)
            {
                var entry = _panes.Values.FirstOrDefault(e => ReferenceEquals(e.Pane, pane));
                if (entry != null)
                {
                    try { entry.Control.UpdateSelectionAnchor(CommentAnchorResolver.ResolveActiveSelection(ExcelDnaUtil.Application)); } catch { }
                    entry.Control.TriggerRefresh(markRead: true);
                }
            }
        }
        catch { }
        finally { try { RibbonInvalidator?.Invoke(); } catch { } }
    }

    private static void OnNavigateRequested(ManagerComment comment)
    {
        // Raised on the WinForms UI thread: marshal to Excel's macro thread before touching COM.
        try
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    CommentAnchorResolver.TryNavigateToComment(ExcelDnaUtil.Application, comment, out string status);
                    if (!string.IsNullOrWhiteSpace(status)) SheetOperations.ShowStatusConfirmation(status);
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"[CommentsTaskPane] Navigation failed: {ex.Message}");
                }
            });
        }
        catch { }
    }

    // =========================================================================
    // 3. SHOW / HIDE / CLOSE
    // =========================================================================
    private static PaneEntry GetOrCreate(string key, dynamic xlApp, string moduleName)
    {
        PruneDeadPanes();
        if (_panes.TryGetValue(key, out var existing))
        {
            EnsureSelectionEventsHooked(xlApp);
            return existing;
        }

        HookGlobalEvents();
        EnsureSelectionEventsHooked(xlApp);
        _visibleStateChangedHandler ??= OnPaneVisibleStateChanged;

        CustomTaskPane pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(CommentsTaskPaneControl), "Comments");
        pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
        try { pane.Width = DefaultPaneWidth; } catch { }
        pane.VisibleStateChange += _visibleStateChangedHandler;

        var entry = new PaneEntry
        {
            Pane = pane,
            Control = (CommentsTaskPaneControl)pane.ContentControl,
            ModuleName = moduleName
        };
        entry.NavigateHandler = OnNavigateRequested;
        entry.CountsHandler = () => { try { RibbonInvalidator?.Invoke(); } catch { } };
        entry.Control.NavigateRequested += entry.NavigateHandler;
        entry.Control.CountsChanged += entry.CountsHandler;
        _panes[key] = entry;
        return entry;
    }

    public static void SetVisible(string moduleName, bool visible)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            string key = BuildKey(xlApp, wb);

            if (!visible)
            {
                PruneDeadPanes();
                if (_panes.TryGetValue(key, out PaneEntry? hide))
                    try { hide.Pane.Visible = false; } catch { }
                RecomputeAnyVisible();
                return;
            }

            Loc.ReloadFromPreferences();
            var entry = GetOrCreate(key, xlApp, moduleName);
            entry.ModuleName = moduleName ?? string.Empty;
            entry.ManagerKey = ResolveManagerKey(moduleName ?? string.Empty);
            entry.Control.Configure(entry.ManagerKey, entry.ModuleName);
            try { entry.Control.UpdateSelectionAnchor(CommentAnchorResolver.ResolveActiveSelection(xlApp)); } catch { }

            bool wasVisible = false;
            try { wasVisible = entry.Pane.Visible; } catch { }
            entry.Pane.Visible = true;
            _anyPaneVisible = true;
            if (wasVisible) entry.Control.TriggerRefresh(markRead: true); // otherwise VisibleStateChange refreshes
            AppLogger.Info($"[{moduleName}] Comments pane shown.");
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{moduleName}] Could not toggle the Comments pane", ex);
        }
        finally
        {
            try { RibbonInvalidator?.Invoke(); } catch { }
        }
    }

    public static void Toggle(string moduleName) => SetVisible(moduleName, !IsVisibleForActiveWorkbook());

    public static bool IsVisibleForActiveWorkbook()
    {
        var entry = FindForActiveWindow();
        if (entry == null) return false;
        try { return !entry.Control.IsDisposed && entry.Pane.Visible; } catch { return false; }
    }

    /// <summary>Fetches counts on a background thread, then invalidates the Ribbon (badge).</summary>
    public static Task RefreshBadgeCountsAsync(string managerKey)
    {
        if (string.IsNullOrWhiteSpace(managerKey)) return Task.CompletedTask;
        return Task.Run(() =>
        {
            try
            {
                CommentsRepository.FetchCounts(managerKey, AuthContext.CurrentSession?.UserId ?? 0);
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[CommentsTaskPane] Badge refresh failed: {ex.Message}");
            }
            if (SKSB_App.Core.RuntimeUI.BugReport.AutoBugReporter.IsShuttingDown || Environment.HasShutdownStarted) return;
            try { ExcelAsyncUtil.QueueAsMacro(() => { try { RibbonInvalidator?.Invoke(); } catch { } }); } catch { }
        });
    }

    /// <summary>Re-applies access-dependent UI on every live comments pane (e.g. after a simulated access change).</summary>
    public static void RefreshAccessForAllPanes()
    {
        PruneDeadPanes();
        foreach (var entry in _panes.Values)
        {
            try { entry.Control.RefreshAccessUi(); } catch { }
        }
    }

    public static void CloseAll()
    {
        foreach (var entry in _panes.Values.ToList())
            DisposeEntry(entry);
        _panes.Clear();
        _anyPaneVisible = false;

        if (_languageHooked && _languageChangedHandler != null)
        {
            try { Loc.LanguageChanged -= _languageChangedHandler; } catch { }
            _languageHooked = false;
        }
        if (_statusHooked && _statusChangedHandler != null)
        {
            try { ServerEnvironment.StatusChanged -= _statusChangedHandler; } catch { }
            _statusHooked = false;
        }
        if (_xlAppHooked != null)
        {
            try { if (_selectionHandler != null) _xlAppHooked.SheetSelectionChange -= _selectionHandler; } catch { }
            try { if (_activateHandler != null) _xlAppHooked.SheetActivate -= _activateHandler; } catch { }
            _xlAppHooked = null;
        }
    }
}
