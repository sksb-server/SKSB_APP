namespace SKSB_App.Core.RuntimeUI.DropDown;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Entry;

/// <summary>
/// Sheet-change observers for selector cells that live OUTSIDE any ListObject (e.g. Project Summary!A2 / B2).
/// The observer list lives in <see cref="AppDomain"/> data (BCL types only) so every .xll - each loaded in its own
/// AssemblyLoadContext with its own copy of Core.dll - shares one list.
/// </summary>
public static class ParameterCells
{
    private const string SharedKey = "SKSB_PARAMETER_CELL_OBSERVERS";

    /// <summary>Identifies this Core.dll copy (one per .xll ALC).</summary>
    private static readonly Guid ScopeId = Guid.NewGuid();

    private static List<(Guid ScopeId, Action<object, object> Observer)> Shared()
    {
        lock (AppDomain.CurrentDomain)
        {
            if (AppDomain.CurrentDomain.GetData(SharedKey) is List<(Guid, Action<object, object>)> existing) return existing;
            var created = new List<(Guid ScopeId, Action<object, object> Observer)>();
            AppDomain.CurrentDomain.SetData(SharedKey, created);
            return created;
        }
    }

    // =========================================================================
    // 1. OBSERVER REGISTRATION
    // =========================================================================

    /// <summary>Registers a callback invoked (on the Excel event thread) after any sheet change. Idempotent per (scope, delegate).</summary>
    public static void RegisterChangeObserver(Action<dynamic, dynamic> observer)
    {
        Action<object, object> o = observer;
        var list = Shared();
        lock (list)
        {
            if (!list.Any(e => e.ScopeId == ScopeId && e.Observer.Equals(o))) list.Add((ScopeId, o));
        }
    }

    public static void UnregisterChangeObserver(Action<dynamic, dynamic> observer)
    {
        Action<object, object> o = observer;
        var list = Shared();
        lock (list) { list.RemoveAll(e => e.ScopeId == ScopeId && e.Observer.Equals(o)); }
    }

    // =========================================================================
    // 2. CHANGE NOTIFICATION
    // =========================================================================

    /// <summary>Fans a SheetChange out to every observer from every .xll. Observers must queue their own COM mutations.</summary>
    public static void NotifyChanged(dynamic sheet, dynamic target)
    {
        var list = Shared();
        Action<object, object>[] snapshot;
        lock (list) { snapshot = list.Select(e => e.Observer).ToArray(); }

        foreach (var observer in snapshot)
        {
            try { observer((object)sheet, (object)target); }
            catch (Exception ex) { AppLogger.Error("[ParameterCells] Change observer failed", ex); }
        }
    }
}

// =========================================================================
// 3. SUMMARY-SHEET TOP-BAR SELECTOR OBSERVER
// =========================================================================

/// <summary>
/// Shared top-bar selector observer for Manager "Summary" sheets (e.g. Staff Summary A2/B2/C2, Vehicle Summary A2/B2).
/// Coalesces bursts of selector edits (earlier <c>priorityCells</c> win) and applies the selection once per macro
/// tick inside a frozen Excel state with a re-entrancy guard. The save contract is resolved lazily via
/// <c>contractProvider</c> to avoid static-initialisation cycles between a module's <c>Events</c> and <c>SheetMapper</c>.
/// </summary>
public sealed class SummarySheetObserver
{
    private readonly Func<ISaveContract> _contractProvider;
    private readonly string[] _sheetAliases;
    private readonly string[] _priorityCells;
    private readonly Action _ensureCache;
    private readonly Action<dynamic, string> _applySelection;
    private readonly string _logTag;

    /// <summary>Pinned delegate so Register/Unregister always see the same instance.</summary>
    private readonly Action<dynamic, dynamic> _observer;

    private bool _hooked;
    private bool _isRefreshing;
    private bool _changeQueued;
    private int _pendingPriorityIndex;

    public SummarySheetObserver(
        Func<ISaveContract> contractProvider,
        string[] sheetAliases,
        string[] priorityCells,
        Action ensureCache,
        Action<dynamic, string> applySelection,
        string logTag)
    {
        _contractProvider = contractProvider;
        _sheetAliases = sheetAliases;
        _priorityCells = priorityCells;
        _ensureCache = ensureCache;
        _applySelection = applySelection;
        _logTag = logTag;
        _pendingPriorityIndex = Math.Max(0, priorityCells.Length - 1);
        _observer = OnSheetChanged;
    }

    // -------------------------------------------------------------------------
    // Registration
    // -------------------------------------------------------------------------
    public bool Register()
    {
        if (_hooked) return false;
        _hooked = true;
        ParameterCells.RegisterChangeObserver(_observer);
        return true;
    }

    public void Unregister()
    {
        ParameterCells.UnregisterChangeObserver(_observer);
        _hooked = false;
    }

    // -------------------------------------------------------------------------
    // Context / cell helpers
    // -------------------------------------------------------------------------
    public bool IsContextValid() =>
        !SheetOperations.IsMasterTemplateFile() && !SheetOperations.IsTemplateEditMode
        && SheetOperations.IsModuleWorkbook(null, _contractProvider());

    private bool IsSummarySheetName(string? sheetName) =>
        _sheetAliases.Any(a => a.Equals(sheetName, StringComparison.OrdinalIgnoreCase));

    public bool IsCell(dynamic cell, string address)
    {
        try
        {
            if (!IsContextValid()) return false;
            string sheetName = (string)cell.Worksheet.Name;
            if (!IsSummarySheetName(sheetName)) return false;
            return string.Equals((string)cell.Address(false, false), address, StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }

    public dynamic? FindSheet(dynamic? wb)
    {
        if (wb == null) return null;
        foreach (var alias in _sheetAliases)
        {
            try { dynamic ws = wb.Sheets[alias]; if (ws != null) return ws; } catch { }
        }
        return null;
    }

    public string ReadActiveCellText(string address)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? ws = FindSheet(xlApp.ActiveWorkbook);
            if (ws != null)
            {
                object? raw = ws.Range[address].Value2;
                return raw?.ToString()?.Trim() ?? string.Empty;
            }
        }
        catch { }
        return string.Empty;
    }

    /// <summary>Applies the selection for <paramref name="sourceCell"/> inside a frozen Excel state with the re-entrancy guard set.</summary>
    public void ApplyFrozen(dynamic ws, string sourceCell)
    {
        SheetOperations.RunFrozen(() =>
        {
            bool prev = _isRefreshing;
            _isRefreshing = true;
            try { _applySelection(ws, sourceCell); }
            finally { _isRefreshing = prev; }
        });
    }

    // -------------------------------------------------------------------------
    // Change observer
    // -------------------------------------------------------------------------
    private void OnSheetChanged(dynamic sh, dynamic target)
    {
        try
        {
            if (_isRefreshing || !IsContextValid()) return;

            string sheetName = (string)sh.Name;
            if (!IsSummarySheetName(sheetName)) return;

            dynamic xlApp = ExcelDnaUtil.Application;
            int hitIndex = -1;
            for (int i = 0; i < _priorityCells.Length; i++)
            {
                if ((bool)SheetOperations.Hits(xlApp, target, sh.Range[_priorityCells[i]])) { hitIndex = i; break; }
            }
            if (hitIndex < 0) return;

            // Coalesce a burst of edits: earlier priority cells win.
            if (!_changeQueued || hitIndex < _pendingPriorityIndex) _pendingPriorityIndex = hitIndex;
            if (_changeQueued) return;
            _changeQueued = true;

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                string source = _priorityCells[_pendingPriorityIndex];
                _changeQueued = false;
                try
                {
                    dynamic app = ExcelDnaUtil.Application;
                    dynamic? ws = FindSheet(app.ActiveWorkbook);
                    if (ws == null) return;
                    _ensureCache();
                    ApplyFrozen(ws, source);
                }
                catch (Exception ex)
                {
                    AppLogger.Error($"[{_logTag}] Summary refresh failed", ex);
                }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{_logTag}] Summary observer warning: {ex.Message}");
        }
    }
}
