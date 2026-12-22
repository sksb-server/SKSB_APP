namespace SKSB_App.Core.RuntimeUI.History;

using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Ribbon;

/// <summary>
/// Owns the dockable read-only "History" Custom Task Pane (one per workbook window). All public members must be
/// called on Excel's macro thread.
/// </summary>
public static class HistoryTaskPaneManager
{
    private const int DefaultPaneWidth = 400;

    private sealed class PaneEntry
    {
        public CustomTaskPane Pane = null!;
        public HistoryTaskPaneControl Control = null!;
        public string ModuleName = string.Empty;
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
            _ = entry.Pane.Window; // throws once the hosting window has been closed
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

    private static void OnPaneVisibleStateChanged(CustomTaskPane pane)
    {
    }

    private static PaneEntry GetOrCreate(string key)
    {
        PruneDeadPanes();
        if (_panes.TryGetValue(key, out var existing)) return existing;

        _visibleStateChangedHandler ??= OnPaneVisibleStateChanged;
        CustomTaskPane pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(HistoryTaskPaneControl), Loc.T("ribbon.support.history.label"));
        pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
        try { pane.Width = DefaultPaneWidth; } catch { }
        pane.VisibleStateChange += _visibleStateChangedHandler;

        var entry = new PaneEntry { Pane = pane, Control = (HistoryTaskPaneControl)pane.ContentControl };
        try
        {
            float dpi = entry.Control.DeviceDpi > 0 ? entry.Control.DeviceDpi : 96f;
            pane.Width = (int)Math.Round(DefaultPaneWidth * dpi / 96f);
        }
        catch { }
        _panes[key] = entry;
        return entry;
    }

    /// <summary>Shows (creating if needed) or hides the active workbook window's History pane.</summary>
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
                {
                    try { hide.Pane.Visible = false; } catch { }
                }
                return;
            }

            var entry = GetOrCreate(key);
            entry.ModuleName = moduleName ?? string.Empty;
            entry.Pane.Visible = true;
            entry.Control.EnsureLoaded(entry.ModuleName);
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{moduleName}] Could not toggle the History pane", ex);
        }
    }

    /// <summary>Toggles the pane for the active workbook window.</summary>
    public static void Toggle(string moduleName) => SetVisible(moduleName, !IsVisibleForActiveWorkbook());

    /// <summary>True when the active workbook window's History pane is visible (Ribbon toggle state).</summary>
    public static bool IsVisibleForActiveWorkbook()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb is null) return false;
            string key = BuildKey(xlApp, wb);
            if (!_panes.TryGetValue(key, out PaneEntry? entry)) return false;
            return !entry.Control.IsDisposed && entry.Pane.Visible;
        }
        catch { return false; }
    }

    /// <summary>Hides and deletes every tracked pane.</summary>
    public static void DisposeAll()
    {
        foreach (var entry in _panes.Values.ToList()) DisposeEntry(entry);
        _panes.Clear();
    }
}
