namespace SKSB_App.ScheduleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// IN-COLUMN PROOF BUTTONS: AttendanceEntriesTable["Photo / Proof"] + DailyAttendanceTable["Proof"]
//   Selection     -> highlight the proof / worker folder in the Server Files pane (when it is open)
//   Double-click  -> open the proof dialog (+ focus the Server Files pane)
// =========================================================================
internal static class ScheduleFileActionOverlay
{
    // Pinned COM event delegates (registered and unregistered with the same instances).
    private delegate void SheetBeforeDoubleClickDelegate(dynamic sh, dynamic target, ref bool cancel);
    private delegate void SheetSelectionChangeDelegate(dynamic sh, dynamic target);
    private static SheetBeforeDoubleClickDelegate? _doubleClickHandler;
    private static SheetSelectionChangeDelegate? _selectionHandler;
    private static bool _isHooked;

    public static void Register()
    {
        if (_isHooked) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            _doubleClickHandler = new SheetBeforeDoubleClickDelegate(OnBeforeDoubleClick);
            _selectionHandler = new SheetSelectionChangeDelegate(OnSelectionChange);
            xlApp.SheetBeforeDoubleClick += _doubleClickHandler;
            xlApp.SheetSelectionChange += _selectionHandler;
            _isHooked = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Overlay hook failed: {ex.Message}");
        }
    }

    public static void Unregister()
    {
        try
        {
            if (_isHooked)
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                try { if (_doubleClickHandler != null) xlApp.SheetBeforeDoubleClick -= _doubleClickHandler; } catch { }
                try { if (_selectionHandler != null) xlApp.SheetSelectionChange -= _selectionHandler; } catch { }
            }
        }
        catch { }
        _isHooked = false;
        _doubleClickHandler = null;
        _selectionHandler = null;
    }

    private static bool IsScheduleWorkbook()
    {
        try { return SheetOperations.IsModuleWorkbook(null, Events.ScheduleSyncDescriptor); }
        catch { return false; }
    }

    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (!IsScheduleWorkbook()) return;
            if (Convert.ToInt64((object)target.CountLarge) != 1) return;

            if (ScheduleFilesCoordinator.TryResolveProofCell(target, out int row))
            {
                object ws = sh;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { ScheduleFilesCoordinator.FocusEntryInFileTree(ws, row, focusTree: false); }
                    catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Selection focus failed: {ex.Message}"); }
                });
                return;
            }

            if (ScheduleFilesCoordinator.TryResolveDailyProofCell(target, out int _, out long staffId, out DateOnly date))
            {
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { ScheduleFilesCoordinator.FocusWorkerInFileTree(date, staffId, focusTree: false); }
                    catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Selection focus failed: {ex.Message}"); }
                });
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Overlay selection failed: {ex.Message}");
        }
    }

    private static void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (!IsScheduleWorkbook()) return;
            if (Convert.ToInt64((object)target.CountLarge) != 1) return;

            if (ScheduleFilesCoordinator.TryResolveProofCell(target, out int row))
            {
                cancel = true;
                object ws = sh;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        ScheduleFilesCoordinator.FocusEntryInFileTree(ws, row, focusTree: true);
                        ScheduleFilesCoordinator.OpenProofDialogForRow(ws, row);
                    }
                    catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Overlay open failed: {ex.Message}"); }
                });
                return;
            }

            if (ScheduleFilesCoordinator.TryResolveDailyProofCell(target, out int _, out long staffId, out DateOnly date))
            {
                cancel = true;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        ScheduleFilesCoordinator.FocusWorkerInFileTree(date, staffId, focusTree: true);
                        ScheduleFilesCoordinator.OpenProofDialogForDailyWorker(staffId, date);
                    }
                    catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Daily proof open failed: {ex.Message}"); }
                });
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Overlay double-click failed: {ex.Message}");
        }
    }
}
