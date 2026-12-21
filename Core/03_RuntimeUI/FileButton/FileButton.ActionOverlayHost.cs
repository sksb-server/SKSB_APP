namespace SKSB_App.Core.RuntimeUI.FileButton;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;

// =========================================================================
// SHARED COM EVENT HOST FOR FILE-CELL DOUBLE-CLICK / SELECTION OVERLAYS
// =========================================================================
/// <summary>
/// Owns the pinned <c>SheetBeforeDoubleClick</c> / <c>SheetSelectionChange</c> delegates and hook lifecycle for a manager's
/// file-button overlay. Managers keep one <c>private static readonly</c> instance (CLAUDE.md Rule 4: delegates stay rooted).
/// </summary>
public sealed class FileActionOverlayHost
{
    private delegate void SheetBeforeDoubleClickDelegate(dynamic sh, dynamic target, ref bool cancel);
    private delegate void SheetSelectionChangeDelegate(dynamic sh, dynamic target);

    private readonly string _logTag;
    private readonly Func<dynamic, dynamic, Action?> _tryMatchDoubleClick;
    private readonly Action<dynamic, dynamic>? _selectionChangeHandler;

    private SheetBeforeDoubleClickDelegate? _doubleClickHandler;
    private SheetSelectionChangeDelegate? _selectionHandler;
    private bool _isHooked;

    /// <summary>Optional filter on the sheet raising the event (e.g. only the manager's own workbook).</summary>
    public Func<dynamic, bool>? WorkbookGuard { get; init; }

    /// <param name="logTag">Prefix for warnings, e.g. "StaffFiles".</param>
    /// <param name="tryMatchDoubleClick">Runs synchronously on the COM event thread; returns the action to run on the macro thread (cancelling the default double-click), or null when the cell is not handled.</param>
    /// <param name="selectionChangeHandler">Optional; invoked on the macro thread via <c>QueueAsMacro</c>.</param>
    public FileActionOverlayHost(string logTag, Func<dynamic, dynamic, Action?> tryMatchDoubleClick,
        Action<dynamic, dynamic>? selectionChangeHandler = null)
    {
        _logTag = logTag;
        _tryMatchDoubleClick = tryMatchDoubleClick;
        _selectionChangeHandler = selectionChangeHandler;
    }

    public void Register()
    {
        if (_isHooked) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            _doubleClickHandler = new SheetBeforeDoubleClickDelegate(OnBeforeDoubleClick);
            xlApp.SheetBeforeDoubleClick += _doubleClickHandler;
            if (_selectionChangeHandler != null)
            {
                _selectionHandler = new SheetSelectionChangeDelegate(OnSelectionChange);
                xlApp.SheetSelectionChange += _selectionHandler;
            }
            _isHooked = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{_logTag}] Overlay hook failed: {ex.Message}");
        }
    }

    public void Unregister()
    {
        try
        {
            if (_isHooked)
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                try { if (_selectionHandler != null) xlApp.SheetSelectionChange -= _selectionHandler; } catch { }
                try { xlApp.SheetBeforeDoubleClick -= _doubleClickHandler; } catch { }
            }
        }
        catch { }
        _isHooked = false;
        _selectionHandler = null;
        _doubleClickHandler = null;
    }

    private bool Allowed(dynamic sh)
    {
        if (WorkbookGuard == null) return true;
        try { return WorkbookGuard(sh); } catch { return false; }
    }

    private void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (!Allowed(sh)) return;
            Action? action = _tryMatchDoubleClick(sh, target);
            if (action == null) return;
            cancel = true;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { action(); }
                catch (Exception ex) { AppLogger.Warn($"[{_logTag}] Overlay action failed: {ex.Message}"); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{_logTag}] Overlay double-click failed: {ex.Message}");
        }
    }

    private void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (!Allowed(sh)) return;
            var handler = _selectionChangeHandler!;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { handler(sh, target); }
                catch (Exception ex) { AppLogger.Warn($"[{_logTag}] Overlay selection failed: {ex.Message}"); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{_logTag}] Overlay selection failed: {ex.Message}");
        }
    }
}
