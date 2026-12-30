namespace SKSB_App.ReportGenerator;

using System;
using System.Collections.Generic;
using System.Linq;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Localization;

/// <summary>Owns the right-docked photo staging Custom Task Pane (one per workbook window). Call on Excel's macro thread.</summary>
public static class DropZoneTaskPaneManager
{
    private const int DefaultPaneWidth = 340;

    private sealed class PaneEntry
    {
        public CustomTaskPane Pane = null!;
        public DropZoneTaskPaneControl Control = null!;
    }

    private static readonly Dictionary<string, PaneEntry> _panes = new(StringComparer.OrdinalIgnoreCase);

    private static CustomTaskPaneEvents_VisibleStateChangeEventHandler? _visibleStateChangedHandler;       // pinned (CLAUDE.md Rule 4)
    private static CustomTaskPaneEvents_DockPositionStateChangeEventHandler? _dockPositionChangedHandler;  // pinned (CLAUDE.md Rule 4)

    private static string BuildKey(dynamic xlApp, dynamic wb)
    {
        string name = string.Empty;
        try { name = Convert.ToString(wb.FullName) ?? string.Empty; } catch { }
        if (string.IsNullOrEmpty(name)) { try { name = Convert.ToString(wb.Name) ?? string.Empty; } catch { } }
        string hwnd = "0";
        try { hwnd = Convert.ToString(xlApp.ActiveWindow?.Hwnd) ?? "0"; } catch { }
        return $"{name}|{hwnd}";
    }

    private static bool IsAlive(PaneEntry e)
    {
        try
        {
            if (e.Control.IsDisposed) return false;
            _ = e.Pane.Visible;
            _ = e.Pane.Window;
            return true;
        }
        catch { return false; }
    }

    private static void DisposeEntry(PaneEntry e)
    {
        try { if (_visibleStateChangedHandler != null) e.Pane.VisibleStateChange -= _visibleStateChangedHandler; } catch { }
        try { if (_dockPositionChangedHandler != null) e.Pane.DockPositionStateChange -= _dockPositionChangedHandler; } catch { }
        try { e.Pane.Visible = false; } catch { }
        try { e.Pane.Delete(); } catch { }
    }

    private static void Prune()
    {
        foreach (var key in _panes.Where(kv => !IsAlive(kv.Value)).Select(kv => kv.Key).ToList())
        {
            DisposeEntry(_panes[key]);
            _panes.Remove(key);
        }
    }

    private static PaneEntry? FindActive()
    {
        if (_panes.Count == 0) return null;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return null;
            string key = BuildKey(xlApp, wb);
            return _panes.TryGetValue(key, out PaneEntry? e) ? e : null;
        }
        catch { return null; }
    }

    private static PaneEntry GetOrCreate(string key)
    {
        Prune();
        if (_panes.TryGetValue(key, out var existing)) return existing;

        _visibleStateChangedHandler ??= OnPaneVisibleStateChanged;
        _dockPositionChangedHandler ??= OnPaneDockPositionChanged;

        CustomTaskPane pane;
        try
        {
            pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(DropZoneTaskPaneControl), Loc.T("report.dropZone.title"));
        }
        catch (Exception ex)
        {
            Logger.LogException("DropZoneTaskPaneManager.CreateCustomTaskPane", ex);
            throw;
        }
        try { pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight; }
        catch (Exception ex) { Logger.LogException("DropZoneTaskPaneManager.DockPosition", ex); }
        pane.VisibleStateChange += _visibleStateChangedHandler;
        pane.DockPositionStateChange += _dockPositionChangedHandler;

        var entry = new PaneEntry { Pane = pane, Control = (DropZoneTaskPaneControl)pane.ContentControl };
        try
        {
            float dpi = entry.Control.DeviceDpi > 0 ? entry.Control.DeviceDpi : 96f;
            pane.Width = Math.Clamp((int)Math.Round(DefaultPaneWidth * dpi / 96f), 280, 520);
        }
        catch (Exception ex) { Logger.LogException("DropZoneTaskPaneManager.Width", ex); }
        _panes[key] = entry;
        return entry;
    }

    public static bool IsVisible
    {
        get
        {
            try
            {
                var e = FindActive();
                return e != null && !e.Control.IsDisposed && e.Pane.Visible;
            }
            catch { return false; }
        }
    }

    public static void SetVisible(bool visible)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            string key = BuildKey(xlApp, wb);

            if (!visible)
            {
                Prune();
                if (_panes.TryGetValue(key, out var hide)) { try { hide.Pane.Visible = false; } catch { } }
                return;
            }

            var entry = GetOrCreate(key);
            entry.Control.SyncCheckboxes();
            entry.Pane.Visible = true;
        }
        catch (Exception ex)
        {
            Logger.LogException("DropZoneTaskPaneManager.SetVisible", ex);
        }
    }

    public static void SyncCheckboxes()
    {
        try { FindActive()?.Control.SyncCheckboxes(); }
        catch (Exception ex) { Logger.LogException("DropZoneTaskPaneManager.SyncCheckboxes", ex); }
    }

    public static void UpdateTargetLabel(string text)
    {
        try
        {
            var e = FindActive();
            if (e != null && !e.Control.IsDisposed && e.Pane.Visible) e.Control.UpdateTargetLabel(text);
        }
        catch (Exception ex) { Logger.LogException("DropZoneTaskPaneManager.UpdateTargetLabel", ex); }
    }

    private static void OnPaneVisibleStateChanged(CustomTaskPane pane)
    {
        try { RibbonController.InvalidateDropPanel(); }
        catch (Exception ex) { Logger.LogException("DropZoneTaskPaneManager.OnPaneVisibleStateChanged", ex); }
    }

    private static void OnPaneDockPositionChanged(CustomTaskPane pane) { }
}
