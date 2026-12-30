namespace SKSB_App.Core.RuntimeUI.AiSearch;

using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.TableSort;

/// <summary>
/// Owns the dockable "AI Search" Custom Task Pane (one per workbook window). All public members must be
/// called on Excel's macro thread.
/// </summary>
public static class AiSearchTaskPaneManager
{
    private const int DefaultPaneWidth = 360;

    private sealed class PaneEntry
    {
        public CustomTaskPane Pane = null!;
        public AiSearchTaskPaneControl Control = null!;
        public string ModuleName = string.Empty;
    }

    private static readonly Dictionary<string, PaneEntry> _panes = new(StringComparer.OrdinalIgnoreCase);
    private static readonly List<DeterministicSearchHit> _registeredButtons = new();

    private static CustomTaskPaneEvents_VisibleStateChangeEventHandler? _visibleStateChangedHandler; // pinned (CLAUDE.md Rule 4)

    /// <summary>Registers a safe, read-only ribbon/UI action that the pane can surface as a [Button] hit.</summary>
    public static void RegisterButton(string id, string title, string subtitle, Action invoke)
    {
        lock (_registeredButtons)
        {
            _registeredButtons.RemoveAll(b => string.Equals(b.Id, id, StringComparison.OrdinalIgnoreCase));
            _registeredButtons.Add(new DeterministicSearchHit(SearchHitKind.Button, id, title, subtitle, Invoke: invoke));
        }
    }

    private static List<DeterministicSearchHit> SnapshotButtons()
    {
        List<DeterministicSearchHit> list;
        lock (_registeredButtons) list = new List<DeterministicSearchHit>(_registeredButtons);
        var seen = new HashSet<string>(list.Select(b => b.Id), StringComparer.OrdinalIgnoreCase);
        foreach (var btn in AiCommandRegistry.GetTier1Buttons(AuthContext.ActiveModuleKey))
        {
            if (seen.Add(btn.Id)) list.Add(btn);
        }
        return list;
    }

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
        try { ManagerRibbonBase.InvalidateAiSearchToggleControl(); } catch { }
    }

    private static PaneEntry GetOrCreate(string key)
    {
        PruneDeadPanes();
        if (_panes.TryGetValue(key, out var existing)) return existing;

        _visibleStateChangedHandler ??= OnPaneVisibleStateChanged;
        CustomTaskPane pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(AiSearchTaskPaneControl), Loc.T("aiSearch.paneTitle"));
        try { pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight; }
        catch (Exception ex) { AppLogger.Error("[AiSearchTaskPane] Setting DockPosition failed", ex); }
        try { pane.Width = DefaultPaneWidth; } catch { }
        pane.VisibleStateChange += _visibleStateChangedHandler;

        var entry = new PaneEntry { Pane = pane, Control = (AiSearchTaskPaneControl)pane.ContentControl };
        _panes[key] = entry;
        return entry;
    }

    /// <summary>Shows (creating if needed) or hides the active workbook window's AI Search pane.</summary>
    public static void SetVisible(string moduleName, bool visible)
    {
        try
        {
            Loc.ReloadFromPreferences();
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
            try { entry.Control.RefreshLanguage(); }
            catch (Exception ex) { AppLogger.Error($"[{moduleName}] AI Search RefreshLanguage failed", ex); }
            try { entry.Control.SetContext(SnapshotButtons(), DeterministicIndex.SnapshotActiveWorkbookHeaders()); }
            catch (Exception ex) { AppLogger.Error($"[{moduleName}] AI Search SetContext failed", ex); }
            try { entry.Control.SetWorkbookContext(TableSortEngine.BuildAiWorkbookContext(moduleName)); }
            catch (Exception ex) { AppLogger.Error($"[{moduleName}] AI Search SetWorkbookContext failed", ex); }

            try { entry.Pane.Visible = true; }
            catch
            {
                // Dead COM pane: drop it so the next click creates a fresh one.
                _panes.Remove(key);
                DisposeEntry(entry);
                throw;
            }

            try
            {
                AppLogger.Info($"[{moduleName}] AI Search pane shown (visible={entry.Pane.Visible}, dock={entry.Pane.DockPosition}, width={entry.Pane.Width}, handle={entry.Control.IsHandleCreated}, dpi={entry.Control.DeviceDpi}).");
            }
            catch { AppLogger.Info($"[{moduleName}] AI Search pane shown."); }
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{moduleName}] Could not toggle the AI Search pane", ex);
        }
        finally
        {
            ManagerRibbonBase.InvalidateAiSearchToggleControl();
        }
    }

    /// <summary>True when the active workbook window's AI Search pane is visible (Ribbon toggle state).</summary>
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

    /// <summary>Pushes the active sheet/table context into the active workbook's open, visible AI Search pane (no-op otherwise).</summary>
    public static void RefreshActiveWorkbookContext()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb is null) return;
            string key = BuildKey(xlApp, wb);
            if (!_panes.TryGetValue(key, out PaneEntry? entry)) return;
            if (entry.Control.IsDisposed || !entry.Pane.Visible) return;
            entry.Control.SetWorkbookContext(TableSortEngine.BuildAiWorkbookContext(entry.ModuleName));
        }
        catch { }
    }

    /// <summary>
    /// One-click "Ask SKSB AI": makes sure the active workbook's AI Search pane is visible, then submits
    /// <paramref name="question"/> as if the user typed it. Must be called on Excel's macro thread.
    /// </summary>
    public static void AskInActiveWorkbook(string? moduleName, string question)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(question)) return;
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb is null) return;
            string key = BuildKey(xlApp, wb);

            PruneDeadPanes();
            string module = _panes.TryGetValue(key, out PaneEntry? existing) && !string.IsNullOrEmpty(existing.ModuleName)
                ? existing.ModuleName
                : (moduleName ?? string.Empty);
            SetVisible(module, true);

            if (_panes.TryGetValue(key, out PaneEntry? entry) && !entry.Control.IsDisposed)
                entry.Control.SubmitQuestion(question);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSearch] Ask SKSB AI failed ({ex.GetType().Name}: {ex.Message})");
        }
    }

    /// <summary>Opens the active workbook's AI pane and loads a conversation handed off from the Portal. Macro thread only.</summary>
    public static void ImportChatInActiveWorkbook(string? moduleName, AiChatHandoff handoff)
    {
        try
        {
            if (handoff == null || handoff.Turns == null || handoff.Turns.Count == 0) return;
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb is null) return;
            string key = BuildKey(xlApp, wb);

            PruneDeadPanes();
            string module = _panes.TryGetValue(key, out PaneEntry? existing) && !string.IsNullOrEmpty(existing.ModuleName)
                ? existing.ModuleName
                : (moduleName ?? string.Empty);
            SetVisible(module, true);

            if (_panes.TryGetValue(key, out PaneEntry? entry) && !entry.Control.IsDisposed)
                entry.Control.ImportChatHandoff(handoff);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSearch] Import chat handoff failed ({ex.GetType().Name}: {ex.Message})");
        }
    }

    /// <summary>Hides and deletes every tracked pane.</summary>
    public static void DisposeAll()
    {
        foreach (var entry in _panes.Values.ToList()) DisposeEntry(entry);
        _panes.Clear();
    }
}
