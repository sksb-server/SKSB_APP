namespace SKSB_App.ScheduleManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// IN-COLUMN PROOF BUTTONS: AttendanceEntriesTable["Photo / Proof"] + DailyAttendanceTable["Proof"]
//   Selection     -> highlight the proof / worker folder in the Server Files pane (when it is open)
//   Double-click  -> open the proof dialog (+ focus the Server Files pane)
// =========================================================================
internal static class ScheduleFileActionOverlay
{
    private static readonly FileActionOverlayHost OverlayHost = new("ScheduleFiles", TryMatchDoubleClick, OnSelectionChange)
    {
        WorkbookGuard = _ => IsScheduleWorkbook()
    };

    public static void Register() => OverlayHost.Register();

    public static void Unregister() => OverlayHost.Unregister();

    private static bool IsScheduleWorkbook()
    {
        try { return SheetOperations.IsModuleWorkbook(null, Events.ScheduleSyncDescriptor); }
        catch { return false; }
    }

    // Runs on the macro thread (queued by FileActionOverlayHost).
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        if (ScheduleFilesCoordinator.TryResolveProofCell(target, out int row))
        {
            object ws = sh;
            ScheduleFilesCoordinator.FocusEntryInFileTree(ws, row, focusTree: false);
            return;
        }

        if (ScheduleFilesCoordinator.TryResolveDailyProofCell(target, out int _, out long staffId, out DateOnly date))
            ScheduleFilesCoordinator.FocusWorkerInFileTree(date, staffId, focusTree: false);
    }

    private static Action? TryMatchDoubleClick(dynamic sh, dynamic target)
    {
        if (ScheduleFilesCoordinator.TryResolveProofCell(target, out int row))
        {
            object ws = sh;
            return () =>
            {
                ScheduleFilesCoordinator.FocusEntryInFileTree(ws, row, focusTree: true);
                ScheduleFilesCoordinator.OpenProofDialogForRow(ws, row);
            };
        }

        if (ScheduleFilesCoordinator.TryResolveDailyProofCell(target, out int _, out long staffId, out DateOnly date))
        {
            return () =>
            {
                ScheduleFilesCoordinator.FocusWorkerInFileTree(date, staffId, focusTree: true);
                ScheduleFilesCoordinator.OpenProofDialogForDailyWorker(staffId, date);
            };
        }
        return null;
    }
}
