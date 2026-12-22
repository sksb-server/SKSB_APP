namespace SKSB_App.Core.RuntimeUI.FileTree;

using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.Ribbon;

/// <summary>
/// Owns the left-docked "Server Files" Custom Task Pane (one per workbook window).
/// All public members must be called on Excel's macro thread.
/// </summary>
public static class FileTreeTaskPaneManager
{
    // =========================================================================
    // 1. PANE REGISTRY
    // =========================================================================
    private const int DefaultPaneWidth = 350;
    private const string PaneTitle = "Server Files";

    private sealed class PaneEntry
    {
        public CustomTaskPane Pane = null!;
        public FileTreeTaskPaneControl Control = null!;
        public string ManagerKey = string.Empty;
    }

    private static readonly Dictionary<string, PaneEntry> _panes = new(StringComparer.OrdinalIgnoreCase);

    private static CustomTaskPaneEvents_VisibleStateChangeEventHandler? _visibleStateChangedHandler; // pinned (CLAUDE.md Rule 4)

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
            _ = entry.Pane.Window;
            return true;
        }
        catch { return false; }
    }

    private static void DisposeEntry(PaneEntry entry)
    {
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

    // =========================================================================
    // 2. SHOW / HIDE / REFRESH / CLOSE
    // =========================================================================
    /// <summary>Shows (creating if needed) or hides the active workbook window's Server Files pane.</summary>
    public static void SetVisible(string managerKey, string moduleName, bool visible,
        Action<string>? onNavigateToEntity = null, Action? onReloadRequested = null)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            string key = BuildKey(xlApp, wb);
            PruneDeadPanes();

            if (!visible)
            {
                if (_panes.TryGetValue(key, out PaneEntry? hide))
                    try { hide.Pane.Visible = false; } catch { }
                return;
            }

            // Callbacks originate on the WinForms UI thread: re-queue onto Excel's macro thread before touching COM.
            Action<string>? navigate = onNavigateToEntity == null
                ? null
                : id => ExcelAsyncUtil.QueueAsMacro(() => onNavigateToEntity(id));
            Action? reload = onReloadRequested == null
                ? null
                : () => ExcelAsyncUtil.QueueAsMacro(() => onReloadRequested());

            if (!_panes.TryGetValue(key, out PaneEntry? entry))
            {
                _visibleStateChangedHandler ??= OnPaneVisibleStateChanged;
                CustomTaskPane pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(FileTreeTaskPaneControl), PaneTitle);
                pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionLeft;
                try { pane.Width = DefaultPaneWidth; } catch { }
                pane.VisibleStateChange += _visibleStateChangedHandler;
                entry = new PaneEntry { Pane = pane, Control = (FileTreeTaskPaneControl)pane.ContentControl };
                _panes[key] = entry;
            }

            entry.ManagerKey = managerKey;
            entry.Control.Configure(managerKey, navigate, reload);
            entry.Pane.Visible = true;
            _ = entry.Control.LoadTreeAsync(refresh: true);
            AppLogger.Info($"[{moduleName}] Server file tree pane shown.");
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{moduleName}] Could not toggle the Server file tree pane", ex);
        }
        finally
        {
            ManagerRibbonBase.InvalidateFileTreeToggleControl();
        }
    }

    /// <summary>Shows the pane if needed and focuses the folder for <paramref name="entityId"/>. Excel macro thread only.</summary>
    public static void FocusEntity(string managerKey, string moduleName, string entityId, string? subfolderHint = null,
        Action<string>? onNavigateToEntity = null, Action? onReloadRequested = null, bool focusTree = false, bool refreshIfVisible = false,
        string? fileNameHint = null)
    {
        try
        {
            bool wasVisible = IsVisibleForActiveWorkbook();
            if (!wasVisible)
                SetVisible(managerKey, moduleName, visible: true, onNavigateToEntity, onReloadRequested);

            var control = FindForActiveWindow()?.Control;
            if (control == null) return;
            if (wasVisible && refreshIfVisible)
                control.QueueFocusAndRefresh(entityId, subfolderHint, focusTree, fileNameHint); // already-open pane: reload, then focus
            else
                control.FocusEntity(entityId, subfolderHint, focusTree, fileNameHint); // newly opened panes queue focus until the tree loads
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{moduleName}] Could not focus '{entityId}' in the Server file tree pane", ex);
        }
    }

    /// <summary>True when the active workbook window's Server Files pane is visible (Ribbon toggle state).</summary>
    public static bool IsVisibleForActiveWorkbook()
    {
        var entry = FindForActiveWindow();
        if (entry == null) return false;
        try { return !entry.Control.IsDisposed && entry.Pane.Visible; } catch { return false; }
    }

    /// <summary>Reloads the tree when the pane is visible (e.g. after Save created Draft folders). Never throws.</summary>
    public static void RefreshActiveIfVisible()
    {
        try
        {
            var entry = FindForActiveWindow();
            if (entry == null || entry.Control.IsDisposed || !entry.Pane.Visible) return;
            _ = entry.Control.LoadTreeAsync(refresh: true);
        }
        catch { }
    }

    /// <summary>Hides and deletes every tracked pane. Called from <c>EventsAutoOpen.AutoClose</c>.</summary>
    public static void CloseAll()
    {
        foreach (var entry in _panes.Values.ToList())
            DisposeEntry(entry);
        _panes.Clear();
    }

    private static void OnPaneVisibleStateChanged(CustomTaskPane pane)
    {
        try { ManagerRibbonBase.InvalidateFileTreeToggleControl(); } catch { }
    }
}
