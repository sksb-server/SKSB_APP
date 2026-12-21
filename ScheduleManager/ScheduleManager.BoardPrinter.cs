namespace SKSB_App.ScheduleManager;

using System.Diagnostics;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.FileTree;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

internal static class BoardPrinter
{
    // =========================================================================
    // 1. PDF EXPORT (interactive Ribbon)
    // =========================================================================
    internal static void ExportPrintableSchedulePdf()
    {
        string? pdfPath = null;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            object? wbObj = xlApp.ActiveWorkbook;
            // Print the Duty Schedule when it is the active sheet; otherwise the Daily Schedule.
            bool isDuty = false;
            object? wsObj = null;
            if (wbObj != null)
            {
                try
                {
                    object? active = ((dynamic)wbObj).ActiveSheet;
                    if (active != null && ScheduleBoardMapper.IsDutyBoardSheet(active)) { wsObj = active; isDuty = true; }
                }
                catch { }
                wsObj ??= (object?)SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
            }
            if (wbObj == null || wsObj == null)
            {
                MessageBox.Show("The 'Project Schedule' sheet was not found in the active workbook.", "Print Schedule", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            dynamic wb = wbObj;

            DateOnly date = ScheduleBoardMapper.ReadDate(wsObj) ?? DateOnly.FromDateTime(DateTime.Today);

            Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "SKSB_Print"));
            pdfPath = Path.Combine(Path.GetTempPath(), "SKSB_Print", $"{(isDuty ? "Duty" : "Project")}_Schedule_{date:yyyy-MM-dd}_{DateTime.Now:HHmmss}.pdf");

            Arrow.HideAll();

            using var state = new ExcelPrintState(xlApp, wb);
            try
            {
                state.Freeze();
                using var prep = new SheetPrintPrep(xlApp, wsObj, date);
                prep.Apply();
                ((dynamic)wsObj).ExportAsFixedFormat(0, pdfPath, 0, true, false, Type.Missing, Type.Missing, false);
            }
            finally
            {
                state.Restore();
            }

            Process.Start(new ProcessStartInfo(pdfPath) { UseShellExecute = true });
            try { ArchiveCurrentBoardsToServerFiles(date); }
            catch (Exception archiveEx) { AppLogger.Warn($"[BoardPrinter] Schedule PDF archive skipped: {archiveEx.Message}"); }
            AppLogger.Info($"[BoardPrinter] Exported schedule PDF: {pdfPath}");
            SheetOperations.ShowStatusConfirmation(isDuty
                ? $"Duty Schedule PDF opened ({date:dd MMM yyyy})."
                : $"Project Schedule PDF opened ({date:dd MMM yyyy}).");
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[BoardPrinter] Print Schedule failed: {ex}");
            MessageBox.Show($"Could not export the schedule PDF.\n\n{ex.Message}", "Print Schedule", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // =========================================================================
    // 2. COMBINED PDF EXPORT (Print / Telegram Push archive; silent, macro thread)
    // =========================================================================

    /// <summary>
    /// Exports the loaded Project + Duty boards as one combined PDF and uploads it (replacing any previous copy) to
    /// ScheduleSheets/yyyy/yyyy-MM/yyyy-MM-dd on the server Files vault. Macro thread; silent on failure.
    /// </summary>
    internal static void ArchiveCurrentBoardsToServerFiles(DateOnly? expectedDate = null)
    {
        if (!ServerEnvironment.IsOnline || AuthContext.IsCurrentWorkbookReadOnly) return;

        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;
        dynamic? projectBoard = SheetMapperHelper.ResolveSheetSafely((object)wb, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
        dynamic? dutyBoard = SheetMapperHelper.ResolveSheetSafely((object)wb, ScheduleBoardMapper.DutySheetAliases, ScheduleBoardMapper.DutyDefaultSheetName);
        if (projectBoard == null && dutyBoard == null) return;

        DateOnly date = (projectBoard != null ? ScheduleBoardMapper.ReadDate((object)projectBoard) : null)
            ?? (dutyBoard != null ? ScheduleBoardMapper.ReadDate((object)dutyBoard) : null)
            ?? DateOnly.FromDateTime(DateTime.Today);
        if (expectedDate.HasValue && date != expectedDate.Value) return;

        string tempDir = Path.Combine(Path.GetTempPath(), "SKSB_Print", "Archive_" + Guid.NewGuid().ToString("N"));
        string fileName = $"Schedule_{date:yyyy-MM-dd}.pdf";
        string localPdfPath = Path.Combine(tempDir, fileName);
        Directory.CreateDirectory(tempDir);

        if (!TryExportCombinedSchedulePdf((object)wb, (object?)projectBoard, (object?)dutyBoard, localPdfPath))
        {
            try { Directory.Delete(tempDir, true); } catch { }
            return;
        }

        _ = Task.Run(async () =>
        {
            try
            {
                string targetFolder = $"ScheduleSheets/{date:yyyy}/{date:yyyy-MM}/{date:yyyy-MM-dd}";
                await FileTreeClient.UploadFilesAsync("schedule", new[] { (localPdfPath, fileName) },
                    targetFolder: targetFolder, autoEvaluate: false, replaceExisting: true).ConfigureAwait(false);
                AppLogger.Info($"[BoardPrinter] Archived {fileName} to {targetFolder}.");
                ExcelAsyncUtil.QueueAsMacro(() => { try { FileTreeTaskPaneManager.RefreshActiveIfVisible(); } catch { } });
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[BoardPrinter] Server Files schedule archive skipped: {ex.Message}");
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        });
    }

    /// <summary>
    /// Exports the Project and/or Duty board into one multi-page PDF (one page per populated board). Silent: failures are
    /// logged, never shown. Returns false when neither board has printable content or the export fails.
    /// </summary>
    internal static bool TryExportCombinedSchedulePdf(object wbObj, object? projectBoardObj, object? dutyBoardObj, string outputPdfPath)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic wb = wbObj;
        object? originalActiveSheet = null;
        var preps = new List<SheetPrintPrep>();
        ExcelPrintState? state = null;
        try
        {
            var included = new List<(object Sheet, DateOnly Date)>();
            if (projectBoardObj != null)
            {
                DateOnly date = ScheduleBoardMapper.ReadDate(projectBoardObj) ?? DateOnly.FromDateTime(DateTime.Today);
                var slots = ScheduleBoardMapper.Read(projectBoardObj, date);
                if (slots.Any(HasPrintableProjectContent)) included.Add((projectBoardObj, date));
            }
            if (dutyBoardObj != null)
            {
                DateOnly date = ScheduleBoardMapper.ReadDate(dutyBoardObj) ?? DateOnly.FromDateTime(DateTime.Today);
                var slots = ScheduleBoardMapper.Read(dutyBoardObj, date);
                if (slots.Any(HasPrintableDutyContent)) included.Add((dutyBoardObj, date));
            }
            if (included.Count == 0) return false;

            string? dir = Path.GetDirectoryName(outputPdfPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            try { if (File.Exists(outputPdfPath)) File.Delete(outputPdfPath); } catch { }

            Arrow.HideAll();
            try { originalActiveSheet = wb.ActiveSheet; } catch { }
            state = new ExcelPrintState(xlApp, wb);
            state.Freeze();

            foreach (var (sheet, date) in included)
            {
                var prep = new SheetPrintPrep(xlApp, sheet, date);
                preps.Add(prep);
                prep.Apply();
            }

            if (included.Count == 1)
            {
                ((dynamic)included[0].Sheet).ExportAsFixedFormat(0, outputPdfPath, 0, true, false, Type.Missing, Type.Missing, false);
            }
            else
            {
                foreach (var (sheet, _) in included)
                    try { if (((dynamic)sheet).Visible != -1) ((dynamic)sheet).Visible = -1; } catch { }
                ((dynamic)included[0].Sheet).Select(true);
                ((dynamic)included[1].Sheet).Select(false);
                ((dynamic)included[0].Sheet).ExportAsFixedFormat(0, outputPdfPath, 0, true, false, Type.Missing, Type.Missing, false);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[BoardPrinter] Combined schedule PDF export failed: {ex.Message}");
        }
        finally
        {
            // Always ungroup first so restoring page setup / columns affects a single sheet at a time.
            if (originalActiveSheet != null) try { ((dynamic)originalActiveSheet).Select(true); } catch { }
            foreach (var prep in preps) prep.Dispose();
            state?.Restore();
            state?.Dispose();
        }
        return File.Exists(outputPdfPath);
    }

    private static bool HasPrintableProjectContent(DailyProjectSchedule s) =>
        !string.IsNullOrWhiteSpace(s.ProjectID) &&
        (!(DailyDispatchTokens.IsPlaceholder(s.ProjectID) && s.Workers.Count == 0 && s.Vehicles.Count == 0
            && !s.ActualStartTime.HasValue && !s.ActualEndTime.HasValue)
         || s.Workers.Count > 0 || s.Vehicles.Count > 0 || s.PremixHoles > 0);

    private static bool HasPrintableDutyContent(DailyProjectSchedule s) =>
        s.Workers.Count > 0 || s.Vehicles.Count > 0 || s.PremixHoles > 0
        || s.ActualStartTime.HasValue || s.ActualEndTime.HasValue || !string.IsNullOrWhiteSpace(s.Remarks);

    // =========================================================================
    // 3. EXCEL STATE & PER-SHEET PRINT SETUP
    // =========================================================================

    /// <summary>Captures and restores the Excel application flags touched while exporting.</summary>
    private sealed class ExcelPrintState : IDisposable
    {
        private readonly dynamic _xlApp;
        private readonly dynamic _wb;
        private readonly bool _enableEvents = true, _screenUpdating = true, _displayAlerts = true, _printComm = true, _wasSaved;
        private readonly int _calc = -4105;
        private bool _frozen, _restored;

        public ExcelPrintState(dynamic xlApp, dynamic wb)
        {
            _xlApp = xlApp;
            _wb = wb;
            try { _enableEvents = (bool)xlApp.EnableEvents; } catch { }
            try { _screenUpdating = (bool)xlApp.ScreenUpdating; } catch { }
            try { _calc = (int)xlApp.Calculation; } catch { }
            try { _displayAlerts = (bool)xlApp.DisplayAlerts; } catch { }
            try { _printComm = (bool)xlApp.PrintCommunication; } catch { }
            try { _wasSaved = (bool)wb.Saved; } catch { }
        }

        public void Freeze()
        {
            _frozen = true;
            try { _xlApp.EnableEvents = false; } catch { }
            try { _xlApp.ScreenUpdating = false; } catch { }
            try { _xlApp.Calculation = -4135; } catch { }
            try { _xlApp.DisplayAlerts = false; } catch { }
        }

        public void Restore()
        {
            if (_restored) return;
            _restored = true;
            try { _xlApp.PrintCommunication = _printComm; } catch { }
            if (_frozen)
            {
                try { _xlApp.Calculation = _calc; } catch { }
                try { _xlApp.DisplayAlerts = _displayAlerts; } catch { }
                try { _xlApp.EnableEvents = _enableEvents; } catch { }
                try { _xlApp.ScreenUpdating = _screenUpdating; } catch { }
            }
            if (_wasSaved) try { _wb.Saved = true; } catch { }
        }

        public void Dispose() => Restore();
    }

    /// <summary>
    /// Prepares one board sheet for an A4 landscape 1x1 print (hides each slot's Start/In + End/Out columns and the
    /// empty Day rows) and restores columns, rows and PageSetup on dispose.
    /// </summary>
    private sealed class SheetPrintPrep : IDisposable
    {
        private readonly dynamic _xlApp;
        private readonly dynamic _ws;
        private readonly int _activeSlotCount, _lastCol, _lastRow;
        private readonly bool _hideDayRows;
        private readonly List<(int Col, bool WasHidden)> _hiddenCols = new();
        private bool _rowsHidden, _rowsWereHidden, _psSet, _disposed;
        private dynamic _ps = null!;
        private object? _oPrintArea, _oOrientation, _oPaper, _oZoom, _oWide, _oTall, _oCenterH, _oCenterV, _oComments,
            _oL, _oR, _oT, _oB, _oHdr, _oFtr;

        public SheetPrintPrep(dynamic xlApp, object wsObj, DateOnly date)
        {
            _xlApp = xlApp;
            _ws = wsObj;
            var slots = ScheduleBoardMapper.Read(wsObj, date);
            bool dayHasData = slots.Any(s => s.Shift == Shifts.Morning);
            bool nightHasData = slots.Any(s => s.Shift == Shifts.Night);
            _activeSlotCount = slots.Count > 0 ? slots.Max(s => s.SlotIndex) + 1 : 1;
            _lastCol = ScheduleBoardMapper.SlotColumn(_activeSlotCount - 1) + 1;
            _lastRow = nightHasData ? 34 : 18;
            _hideDayRows = !dayHasData && nightHasData;
        }

        public void Apply()
        {
            // Hide each slot's Start / In (col 2) and End / Out (col 3); Code + Premix / Name + Skills stay printed.
            for (int slot = 0; slot < _activeSlotCount; slot++)
            {
                for (int offset = 2; offset <= 3; offset++)
                {
                    int col = ScheduleBoardMapper.SlotColumn(slot) + offset;
                    bool was = false;
                    try { was = (bool)_ws.Columns[col].Hidden; } catch { }
                    _hiddenCols.Add((col, was));
                    try { _ws.Columns[col].Hidden = true; } catch { }
                }
            }

            if (_hideDayRows)
            {
                try { _rowsWereHidden = (bool)_ws.Rows["4:19"].Hidden; } catch { }
                try { _ws.Rows["4:19"].Hidden = true; _rowsHidden = true; } catch { }
            }

            _ps = _ws.PageSetup;
            _psSet = true;
            try { _xlApp.PrintCommunication = false; } catch { }
            try { _oPrintArea = _ps.PrintArea; } catch { }
            try { _oOrientation = _ps.Orientation; } catch { }
            try { _oPaper = _ps.PaperSize; } catch { }
            try { _oZoom = _ps.Zoom; } catch { }
            try { _oWide = _ps.FitToPagesWide; } catch { }
            try { _oTall = _ps.FitToPagesTall; } catch { }
            try { _oCenterH = _ps.CenterHorizontally; } catch { }
            try { _oCenterV = _ps.CenterVertically; } catch { }
            try { _oComments = _ps.PrintComments; } catch { }
            try { _oL = _ps.LeftMargin; } catch { }
            try { _oR = _ps.RightMargin; } catch { }
            try { _oT = _ps.TopMargin; } catch { }
            try { _oB = _ps.BottomMargin; } catch { }
            try { _oHdr = _ps.HeaderMargin; } catch { }
            try { _oFtr = _ps.FooterMargin; } catch { }

            _ps.PrintArea = $"$A$1:${ScheduleBoardMapper.ColumnLetter(_lastCol)}${_lastRow}";
            _ps.Orientation = 2;
            _ps.PaperSize = 9;
            _ps.Zoom = false;
            _ps.FitToPagesWide = 1;
            _ps.FitToPagesTall = 1;
            _ps.CenterHorizontally = true;
            _ps.CenterVertically = false;
            _ps.PrintComments = -4142;
            _ps.LeftMargin = _xlApp.InchesToPoints(0.3);
            _ps.RightMargin = _xlApp.InchesToPoints(0.3);
            _ps.TopMargin = _xlApp.InchesToPoints(0.35);
            _ps.BottomMargin = _xlApp.InchesToPoints(0.35);
            _ps.HeaderMargin = _xlApp.InchesToPoints(0.2);
            _ps.FooterMargin = _xlApp.InchesToPoints(0.2);
            try { _xlApp.PrintCommunication = true; } catch { }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            foreach (var (col, was) in _hiddenCols)
                try { _ws.Columns[col].Hidden = was; } catch { }
            if (_rowsHidden)
                try { _ws.Rows["4:19"].Hidden = _rowsWereHidden; } catch { }

            if (!_psSet) return;
            try { _xlApp.PrintCommunication = false; } catch { }
            try { if (_oPrintArea is string pa) _ps.PrintArea = pa; else _ps.PrintArea = false; } catch { }
            try { if (_oOrientation != null) _ps.Orientation = _oOrientation; } catch { }
            try { if (_oPaper != null) _ps.PaperSize = _oPaper; } catch { }
            try
            {
                if (_oZoom is bool zb && !zb)
                {
                    _ps.Zoom = false;
                    if (_oWide != null) _ps.FitToPagesWide = _oWide;
                    if (_oTall != null) _ps.FitToPagesTall = _oTall;
                }
                else if (_oZoom != null) _ps.Zoom = _oZoom;
            }
            catch { }
            try { if (_oCenterH != null) _ps.CenterHorizontally = _oCenterH; } catch { }
            try { if (_oCenterV != null) _ps.CenterVertically = _oCenterV; } catch { }
            try { if (_oComments != null) _ps.PrintComments = _oComments; } catch { }
            try { if (_oL != null) _ps.LeftMargin = _oL; } catch { }
            try { if (_oR != null) _ps.RightMargin = _oR; } catch { }
            try { if (_oT != null) _ps.TopMargin = _oT; } catch { }
            try { if (_oB != null) _ps.BottomMargin = _oB; } catch { }
            try { if (_oHdr != null) _ps.HeaderMargin = _oHdr; } catch { }
            try { if (_oFtr != null) _ps.FooterMargin = _oFtr; } catch { }
            try { _xlApp.PrintCommunication = true; } catch { }
        }
    }
}
