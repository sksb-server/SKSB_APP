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

internal enum SchedulePrintMode { Planned, Record }

internal static class BoardPrinter
{
    // =========================================================================
    // 1. PDF EXPORT (interactive Ribbon)
    // =========================================================================
    internal static void ExportPrintableSchedulePdf(SchedulePrintMode mode = SchedulePrintMode.Planned)
    {
        string? pdfPath = null;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            object? wbObj = xlApp.ActiveWorkbook;
            object? projectBoard = null, dutyBoard = null;
            if (wbObj != null)
            {
                projectBoard = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
                dutyBoard = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.DutySheetAliases, ScheduleBoardMapper.DutyDefaultSheetName);
            }
            if (wbObj == null || (projectBoard == null && dutyBoard == null))
            {
                MessageBox.Show("The 'Project Schedule' sheet was not found in the active workbook.", "Print Schedule", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DateOnly date = (projectBoard != null ? ScheduleBoardMapper.ReadDate(projectBoard) : null)
                ?? (dutyBoard != null ? ScheduleBoardMapper.ReadDate(dutyBoard) : null)
                ?? DateOnly.FromDateTime(DateTime.Today);

            Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "SKSB_Print"));
            string prefix = mode == SchedulePrintMode.Record ? "Schedule_Record" : "Schedule_Planned";
            pdfPath = Path.Combine(Path.GetTempPath(), "SKSB_Print", $"{prefix}_{date:yyyy-MM-dd}_{DateTime.Now:HHmmss}.pdf");

            string? error;
            bool ok = mode == SchedulePrintMode.Record
                ? TryExportFullRecordSchedulePdf(wbObj, projectBoard, dutyBoard, pdfPath, true, out error)
                : TryExportCombinedSchedulePdf(wbObj, projectBoard, dutyBoard, pdfPath, true, out error);
            if (!ok)
                throw new InvalidOperationException(string.IsNullOrWhiteSpace(error)
                    ? "The schedule PDF could not be generated."
                    : $"The schedule PDF could not be generated.\n{error}");

            Process.Start(new ProcessStartInfo(pdfPath) { UseShellExecute = true });
            try { ArchiveCurrentBoardsToServerFiles(date); }
            catch (Exception archiveEx) { AppLogger.Warn($"[BoardPrinter] Schedule PDF archive skipped: {archiveEx.Message}"); }
            AppLogger.Info($"[BoardPrinter] Exported schedule PDF: {pdfPath}");
            SheetOperations.ShowStatusConfirmation(mode == SchedulePrintMode.Record
                ? $"Full record schedule PDF opened ({date:dd MMM yyyy})."
                : $"Planned schedule PDF opened ({date:dd MMM yyyy}).");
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
        Directory.CreateDirectory(tempDir);

        var filesToUpload = new List<(string Path, string FileName)>();
        string plannedName = $"Schedule_Planned_{date:yyyy-MM-dd}.pdf";
        string recordName = $"Schedule_Record_{date:yyyy-MM-dd}.pdf";
        string plannedPath = Path.Combine(tempDir, plannedName);
        string recordPath = Path.Combine(tempDir, recordName);
        if (TryExportCombinedSchedulePdf((object)wb, (object?)projectBoard, (object?)dutyBoard, plannedPath))
            filesToUpload.Add((plannedPath, plannedName));
        if (TryExportFullRecordSchedulePdf((object)wb, (object?)projectBoard, (object?)dutyBoard, recordPath))
            filesToUpload.Add((recordPath, recordName));
        if (filesToUpload.Count == 0)
        {
            try { Directory.Delete(tempDir, true); } catch { }
            return;
        }

        _ = Task.Run(async () =>
        {
            try
            {
                string targetFolder = $"ScheduleSheets/{date:yyyy}/{date:yyyy-MM}/{date:yyyy-MM-dd}";
                await FileTreeClient.UploadFilesAsync("schedule", filesToUpload,
                    targetFolder: targetFolder, autoEvaluate: false, replaceExisting: true).ConfigureAwait(false);
                AppLogger.Info($"[BoardPrinter] Archived {string.Join(", ", filesToUpload.Select(f => f.FileName))} to {targetFolder}.");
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
    /// Renders Project Schedule, Duty Schedule (when present) and a compact 3-row Staff Leaves table onto one temporary
    /// A4 landscape sheet and exports it as a single-page PDF. Silent: failures are logged, never shown. Returns false
    /// when nothing is printable (unless <paramref name="includeEmptyPrimary"/>) or the export fails.
    /// </summary>
    internal static bool TryExportCombinedSchedulePdf(object wbObj, object? projectBoardObj, object? dutyBoardObj, string outputPdfPath, bool includeEmptyPrimary = false)
        => TryExportCombinedSchedulePdf(wbObj, projectBoardObj, dutyBoardObj, outputPdfPath, includeEmptyPrimary, out _);

    internal static bool TryExportCombinedSchedulePdf(object wbObj, object? projectBoardObj, object? dutyBoardObj, string outputPdfPath, bool includeEmptyPrimary, out string? error)
    {
        error = null;
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic wb = wbObj;
        object? originalActiveSheet = null;
        dynamic? tempWs = null;
        ExcelPrintState? state = null;
        try
        {
            DateOnly? projDate = projectBoardObj != null ? ScheduleBoardMapper.ReadDate(projectBoardObj) : null;
            DateOnly? dutyDate = dutyBoardObj != null ? ScheduleBoardMapper.ReadDate(dutyBoardObj) : null;
            DateOnly date = projDate ?? dutyDate ?? DateOnly.FromDateTime(DateTime.Today);

            var projSlots = projectBoardObj != null
                ? ScheduleBoardMapper.Read(projectBoardObj, projDate ?? date) : new List<DailyProjectSchedule>();
            var dutySlots = dutyBoardObj != null
                ? ScheduleBoardMapper.Read(dutyBoardObj, dutyDate ?? date) : new List<DailyProjectSchedule>();

            var projStaffedSlots = StaffedSlots(projSlots, false);
            var dutyStaffedSlots = StaffedSlots(dutySlots, false);
            bool includeProject = projectBoardObj != null && projStaffedSlots.Count > 0;
            bool includeDuty = dutyBoardObj != null && dutyStaffedSlots.Count > 0;
            if (includeEmptyPrimary && !includeProject && !includeDuty)
            {
                if (projectBoardObj != null) { includeProject = true; projStaffedSlots = new List<int> { 0 }; }
                else if (dutyBoardObj != null) { includeDuty = true; dutyStaffedSlots = new List<int> { 0 }; }
            }
            if (!includeProject && !includeDuty) return false;

            string? dir = Path.GetDirectoryName(outputPdfPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            try { if (File.Exists(outputPdfPath)) File.Delete(outputPdfPath); } catch { }

            Arrow.HideAll();
            try { originalActiveSheet = wb.ActiveSheet; } catch { }
            state = new ExcelPrintState(xlApp, wb);
            state.Freeze();

            tempWs =wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
            try { tempWs.Name = "__SKSB_Print_" + Guid.NewGuid().ToString("N")[..8]; } catch { }

            int maxSlotCount = Math.Max(1, Math.Max(includeProject ? projStaffedSlots.Count : 0, includeDuty ? dutyStaffedSlots.Count : 0));
            int printLastCol = ScheduleBoardMapper.SlotColumn(maxSlotCount - 1) + 1;

            // Column widths: widest of the included boards (compacted slot mapping).
            if (includeProject) ApplyCompactWidths(projectBoardObj!, projStaffedSlots, tempWs);
            if (includeDuty) ApplyCompactWidths(dutyBoardObj!, dutyStaffedSlots, tempWs);

            int nextRow = 1;
            if (includeProject)
            {
                const int lastRow = 18;
                CopyCompacted(xlApp, projectBoardObj!, projStaffedSlots, 1, lastRow, tempWs, 1);
                nextRow = lastRow + 1;
            }

            if (includeDuty)
            {
                const int lastRow = 18;
                if (includeProject)
                {
                    try { tempWs.Rows[nextRow].RowHeight = 8; } catch { }
                    int bannerRow = nextRow + 1;
                    try
                    {
                        dynamic banner = tempWs.Range[tempWs.Cells[bannerRow, 1], tempWs.Cells[bannerRow, printLastCol]];
                        banner.Merge();
                        banner.Value2 = "  Duty Schedule";
                        banner.Interior.Color = 0xF0E8E2;
                        banner.Font.Bold = true;
                        banner.Font.Size = 10;
                        banner.HorizontalAlignment = -4131;
                        banner.VerticalAlignment = -4108;
                        banner.BorderAround(1, 2);
                        tempWs.Rows[bannerRow].RowHeight = 18;
                    }
                    catch (Exception ex) { AppLogger.Warn($"[BoardPrinter] Duty banner failed: {ex.Message}"); }
                    int dutyDestStart = bannerRow + 1;
                    CopyCompacted(xlApp, dutyBoardObj!, dutyStaffedSlots, 4, lastRow, tempWs, dutyDestStart);
                    nextRow = dutyDestStart + (lastRow - 4) + 1;
                }
                else
                {
                    CopyCompacted(xlApp, dutyBoardObj!, dutyStaffedSlots, 1, lastRow, tempWs, 1);
                    nextRow = lastRow + 1;
                }
            }

            // Staff Leaves: spacer + exactly 3 rows.
            try { tempWs.Rows[nextRow].RowHeight = 8; } catch { }
            int leaveStart = nextRow + 1;
            WriteLeavesTable(tempWs, leaveStart, maxSlotCount, date);
            nextRow = leaveStart + 3;

            for (int slot = 0; slot < maxSlotCount; slot++)
            {
                try { tempWs.Columns[ScheduleBoardMapper.SlotColumn(slot) + 2].Hidden = true; } catch { }
                try { tempWs.Columns[ScheduleBoardMapper.SlotColumn(slot) + 3].Hidden = true; } catch { }
            }

            try { xlApp.PrintCommunication = false; } catch { }
            try
            {
                dynamic ps = tempWs.PageSetup;
                ps.PrintArea = $"$A$1:${ScheduleBoardMapper.ColumnLetter(printLastCol)}{nextRow - 1}";
                ps.Orientation = 2;
                ps.PaperSize = 9;
                ps.Zoom = false;
                ps.FitToPagesWide = 1;
                ps.FitToPagesTall = 1;
                ps.CenterHorizontally = true;
                ps.CenterVertically = false;
                ps.PrintComments = -4142;
                ps.LeftMargin = xlApp.InchesToPoints(0.3);
                ps.RightMargin = xlApp.InchesToPoints(0.3);
                ps.TopMargin = xlApp.InchesToPoints(0.35);
                ps.BottomMargin = xlApp.InchesToPoints(0.35);
                ps.HeaderMargin = xlApp.InchesToPoints(0.2);
                ps.FooterMargin = xlApp.InchesToPoints(0.2);
            }
            finally
            {
                try { xlApp.PrintCommunication = true; } catch { }
            }

            tempWs.ExportAsFixedFormat(0, outputPdfPath, 0, true, false, Type.Missing, Type.Missing, false);
        }
        catch (Exception ex)
        {
            error = ex.Message;
            AppLogger.Warn($"[BoardPrinter] Combined schedule PDF export failed: {ex}");
        }
        finally
        {
            if (originalActiveSheet != null) try { ((dynamic)originalActiveSheet).Activate(); } catch { }
            if (tempWs != null) try { tempWs.Delete(); } catch { }
            state?.Restore();
            state?.Dispose();
        }
        return File.Exists(outputPdfPath);
    }

    /// <summary>
    /// Full Record: one temp sheet per printable board (Project, then Duty), each with Day + Night Work rows 1..34 and no
    /// Staff Leaves table, exported together as one multi-page A4 landscape PDF. Silent; failures are logged.
    /// </summary>
    internal static bool TryExportFullRecordSchedulePdf(object wbObj, object? projectBoardObj, object? dutyBoardObj, string outputPdfPath, bool includeEmptyPrimary = false)
        => TryExportFullRecordSchedulePdf(wbObj, projectBoardObj, dutyBoardObj, outputPdfPath, includeEmptyPrimary, out _);

    internal static bool TryExportFullRecordSchedulePdf(object wbObj, object? projectBoardObj, object? dutyBoardObj, string outputPdfPath, bool includeEmptyPrimary, out string? error)
    {
        error = null;
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic wb = wbObj;
        object? originalActiveSheet = null;
        var tempSheets = new List<dynamic>();
        ExcelPrintState? state = null;
        try
        {
            DateOnly? projDate = projectBoardObj != null ? ScheduleBoardMapper.ReadDate(projectBoardObj) : null;
            DateOnly? dutyDate = dutyBoardObj != null ? ScheduleBoardMapper.ReadDate(dutyBoardObj) : null;
            DateOnly date = projDate ?? dutyDate ?? DateOnly.FromDateTime(DateTime.Today);

            var projSlots = projectBoardObj != null
                ? ScheduleBoardMapper.Read(projectBoardObj, projDate ?? date) : new List<DailyProjectSchedule>();
            var dutySlots = dutyBoardObj != null
                ? ScheduleBoardMapper.Read(dutyBoardObj, dutyDate ?? date) : new List<DailyProjectSchedule>();

            var projStaffedSlots = StaffedSlots(projSlots, true);
            var dutyStaffedSlots = StaffedSlots(dutySlots, true);
            bool includeProject = projectBoardObj != null && projStaffedSlots.Count > 0;
            bool includeDuty = dutyBoardObj != null && dutyStaffedSlots.Count > 0;
            if (includeEmptyPrimary && !includeProject && !includeDuty)
            {
                if (projectBoardObj != null) { includeProject = true; projStaffedSlots = new List<int> { 0 }; }
                else if (dutyBoardObj != null) { includeDuty = true; dutyStaffedSlots = new List<int> { 0 }; }
            }
            if (!includeProject && !includeDuty) return false;

            string? dir = Path.GetDirectoryName(outputPdfPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            try { if (File.Exists(outputPdfPath)) File.Delete(outputPdfPath); } catch { }

            Arrow.HideAll();
            try { originalActiveSheet = wb.ActiveSheet; } catch { }
            state = new ExcelPrintState(xlApp, wb);
            state.Freeze();

            var boards = new List<(object Board, List<int> Slots)>();
            if (includeProject) boards.Add((projectBoardObj!, projStaffedSlots));
            if (includeDuty) boards.Add((dutyBoardObj!, dutyStaffedSlots));

            foreach (var (board, slots) in boards)
            {
                int slotCount = Math.Max(1, slots.Count);
                int printLastCol = ScheduleBoardMapper.SlotColumn(slotCount - 1) + 1;

                dynamic ws = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
                tempSheets.Add(ws);
                try { ws.Name = "__SKSB_Print_" + Guid.NewGuid().ToString("N")[..8]; } catch { }

                ApplyCompactWidths(board, slots, ws);
                CopyCompacted(xlApp, board, slots, 1, 34, ws, 1);

                for (int slot = 0; slot < slotCount; slot++)
                {
                    try { ws.Columns[ScheduleBoardMapper.SlotColumn(slot) + 2].Hidden = true; } catch { }
                    try { ws.Columns[ScheduleBoardMapper.SlotColumn(slot) + 3].Hidden = true; } catch { }
                }

                try { xlApp.PrintCommunication = false; } catch { }
                try
                {
                    dynamic ps = ws.PageSetup;
                    ps.PrintArea = $"$A$1:${ScheduleBoardMapper.ColumnLetter(printLastCol)}34";
                    ps.Orientation = 2;
                    ps.PaperSize = 9;
                    ps.Zoom = false;
                    ps.FitToPagesWide = 1;
                    ps.FitToPagesTall = 1;
                    ps.CenterHorizontally = true;
                    ps.CenterVertically = false;
                    ps.PrintComments = -4142;
                    ps.LeftMargin = xlApp.InchesToPoints(0.3);
                    ps.RightMargin = xlApp.InchesToPoints(0.3);
                    ps.TopMargin = xlApp.InchesToPoints(0.35);
                    ps.BottomMargin = xlApp.InchesToPoints(0.35);
                    ps.HeaderMargin = xlApp.InchesToPoints(0.2);
                    ps.FooterMargin = xlApp.InchesToPoints(0.2);
                }
                finally
                {
                    try { xlApp.PrintCommunication = true; } catch { }
                }
            }

            // Group-select the temp sheets so one export yields a multi-page PDF.
            tempSheets[0].Select(true);
            for (int i = 1; i < tempSheets.Count; i++)
                try { tempSheets[i].Select(false); } catch { }

            dynamic active = xlApp.ActiveSheet;
            active.ExportAsFixedFormat(0, outputPdfPath, 0, true, false, Type.Missing, Type.Missing, false);
        }
        catch (Exception ex)
        {
            error = ex.Message;
            AppLogger.Warn($"[BoardPrinter] Full record schedule PDF export failed: {ex}");
        }
        finally
        {
            // Ungroup/restore the original sheet before deleting temp sheets.
            if (originalActiveSheet != null) try { ((dynamic)originalActiveSheet).Select(true); } catch { }
            foreach (var ws in tempSheets)
                try { ws.Delete(); } catch { }
            if (originalActiveSheet != null) try { ((dynamic)originalActiveSheet).Activate(); } catch { }
            state?.Restore();
            state?.Dispose();
        }
        return File.Exists(outputPdfPath);
    }

    /// <summary>Copies rows (formats, borders, merges, then plain values) from a board sheet to the temp sheet.</summary>
    private static void CopyRangeValuesAndFormats(dynamic xlApp, dynamic srcWs, int srcTopRow, int srcBottomRow, int copyLastCol, dynamic destWs, int destTopRow)
    {
        dynamic src = srcWs.Range[srcWs.Cells[srcTopRow, 1], srcWs.Cells[srcBottomRow, copyLastCol]];
        dynamic dest = destWs.Cells[destTopRow, 1];
        try
        {
            src.Copy(dest);
            // Flatten formulas in the copied range without touching non-formula or merged cells.
            try
            {
                dynamic formulaCells = src.SpecialCells(-4123); // xlCellTypeFormulas
                foreach (dynamic cell in formulaCells)
                {
                    try
                    {
                        int r = (int)cell.Row - srcTopRow + destTopRow;
                        int c = (int)cell.Column;
                        destWs.Cells[r, c].Value2 = cell.Value2;
                    }
                    catch { }
                }
            }
            catch { /* SpecialCells throws when there are no formula cells */ }
        }
        finally
        {
            try { xlApp.CutCopyMode = false; } catch { }
        }
        for (int r = srcTopRow; r <= srcBottomRow; r++)
        {
            try
            {
                double h = (double)srcWs.Rows[r].RowHeight;
                if (h > 0) destWs.Rows[destTopRow + (r - srcTopRow)].RowHeight = h;
            }
            catch { }
        }
    }

    private static void WriteLeavesTable(dynamic ws, int leaveStart, int maxSlotCount, DateOnly date)
    {
        const int grey = 0xD1D5DB;
        var items = (SheetMapper.LeavesFor(date)?.Values ?? Enumerable.Empty<StaffLeaveEntry>())
            .Select(l => (Name: Roster.NameOf(l.StaffID, $"#{l.StaffID}"), Leave: l))
            .OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase)
            .Select(x => $"{x.Name} ({FormatLeaveCode(x.Leave)})")
            .ToList();
        int cells = 3 * maxSlotCount;

        for (int r = 0; r < 3; r++)
            try { ws.Rows[leaveStart + r].RowHeight = 16; } catch { }

        try
        {
            dynamic label = ws.Range[ws.Cells[leaveStart, 1], ws.Cells[leaveStart + 2, 1]];
            label.Merge();
            label.Value2 = "Staff\nLeaves";
            label.Font.Bold = true;
            label.Font.Size = 9;
            label.HorizontalAlignment = -4108;
            label.VerticalAlignment = -4108;
            label.WrapText = true;
            label.Interior.Color = 0xF0E8E2;
            label.Borders.LineStyle = 1;
            label.Borders.Color = grey;
        }
        catch (Exception ex) { AppLogger.Warn($"[BoardPrinter] Leaves label failed: {ex.Message}"); }

        for (int slot = 0; slot < maxSlotCount; slot++)
        {
            int col = ScheduleBoardMapper.SlotColumn(slot);
            for (int r = 0; r < 3; r++)
            {
                try
                {
                    dynamic cell = ws.Range[ws.Cells[leaveStart + r, col], ws.Cells[leaveStart + r, col + 1]];
                    cell.Merge();
                    int idx = r * maxSlotCount + slot;
                    string? text = null;
                    if (items.Count == 0) { if (idx == 0) text = "No staff on leave"; }
                    else if (idx < items.Count)
                        text = (idx == cells - 1 && items.Count > cells) ? string.Join(", ", items.Skip(idx)) : items[idx];
                    cell.Font.Size = 8.5;
                    cell.HorizontalAlignment = -4131;
                    cell.VerticalAlignment = -4108;
                    cell.WrapText = false;
                    cell.ShrinkToFit = true;
                    if (text != null)
                    {
                        cell.Value2 = text;
                        if (items.Count == 0) { cell.Font.Italic = true; cell.Font.Color = 0x78716C; }
                    }
                    cell.Borders.LineStyle = 1;
                    cell.Borders.Color = grey;
                }
                catch (Exception ex) { AppLogger.Warn($"[BoardPrinter] Leaves cell failed: {ex.Message}"); }
            }
        }
    }

    private static string FormatLeaveCode(StaffLeaveEntry l)
    {
        string raw = (l.LeaveType ?? string.Empty).Trim();
        string u = raw.ToUpperInvariant();
        string code = u switch
        {
            "AL" or "ANNUAL" or "ANNUAL LEAVE" => "AL",
            "MC" or "SICK" or "MEDICAL" or "SICK LEAVE" => "MC",
            "UL" or "UNPAID" or "UNPAID LEAVE" => "UL",
            "HL" or "HOSPITALISATION" or "HOSPITALIZATION" => "HL",
            "ML" or "MATERNITY" or "MATERNITY LEAVE" => "ML",
            "T/O" or "TO" or "TIME OFF" => "T/O",
            _ => raw
        };
        if (l.LeaveDay > 0 && l.LeaveDay != 1m) code += $" {l.LeaveDay:0.##}";
        return code;
    }

    private static bool HasStaff(DailyProjectSchedule s) => s.Workers.Any(w => !string.IsNullOrWhiteSpace(w));

    /// <summary>Sorted distinct slot indices with staff (Day only, or Day + Night when requested).</summary>
    private static List<int> StaffedSlots(IEnumerable<DailyProjectSchedule> slots, bool includeNight) =>
        slots.Where(s => (s.Shift == Shifts.Morning || (includeNight && s.Shift == Shifts.Night)) && HasStaff(s))
             .Select(s => s.SlotIndex).Distinct().OrderBy(i => i).ToList();

    /// <summary>Sets temp-sheet widths for col A and each compacted slot (widest across boards).</summary>
    private static void ApplyCompactWidths(dynamic board, List<int> slots, dynamic destWs)
    {
        void Set(int srcCol, int dstCol)
        {
            try
            {
                double w = (double)board.Columns[srcCol].ColumnWidth;
                double cur = 0;
                try { cur = (double)destWs.Columns[dstCol].ColumnWidth; } catch { }
                if (w > 0 && (w > cur || dstCol == 1)) destWs.Columns[dstCol].ColumnWidth = w;
            }
            catch { }
        }
        Set(1, 1);
        for (int k = 0; k < slots.Count; k++)
            for (int o = 0; o < ScheduleBoardMapper.SlotWidth; o++)
                Set(ScheduleBoardMapper.SlotColumn(slots[k]) + o, ScheduleBoardMapper.SlotColumn(k) + o);
    }

    /// <summary>Copies rows srcTop..srcBottom with staffed slots compacted left; title rows 1..3 copied over the compacted width.</summary>
    private static void CopyCompacted(dynamic xlApp, dynamic srcWs, List<int> slots, int srcTop, int srcBottom, dynamic destWs, int destTop)
    {
        int k = Math.Max(1, slots.Count);
        int bodyTop = srcTop;
        if (srcTop <= 3)
        {
            int headLastCol = ScheduleBoardMapper.SlotColumn(k - 1) + ScheduleBoardMapper.SlotWidth - 1;
            CopyBlock(xlApp, srcWs, srcTop, Math.Min(3, srcBottom), 1, headLastCol, destWs, destTop, 1);
            bodyTop = 4;
        }
        if (bodyTop <= srcBottom)
        {
            int dTop = destTop + (bodyTop - srcTop);
            CopyBlock(xlApp, srcWs, bodyTop, srcBottom, 1, 1, destWs, dTop, 1);
            for (int i = 0; i < slots.Count; i++)
            {
                int sc = ScheduleBoardMapper.SlotColumn(slots[i]);
                CopyBlock(xlApp, srcWs, bodyTop, srcBottom, sc, sc + ScheduleBoardMapper.SlotWidth - 1,
                    destWs, dTop, ScheduleBoardMapper.SlotColumn(i));
            }
        }
        for (int r = srcTop; r <= srcBottom; r++)
        {
            try
            {
                double h = (double)srcWs.Rows[r].RowHeight;
                if (h > 0) destWs.Rows[destTop + (r - srcTop)].RowHeight = h;
            }
            catch { }
        }
    }

    private static void CopyBlock(dynamic xlApp, dynamic srcWs, int r1, int r2, int c1, int c2, dynamic destWs, int destRow, int destCol)
    {
        dynamic src = srcWs.Range[srcWs.Cells[r1, c1], srcWs.Cells[r2, c2]];
        try
        {
            src.Copy(destWs.Cells[destRow, destCol]);
            try
            {
                dynamic formulaCells = src.SpecialCells(-4123);
                foreach (dynamic cell in formulaCells)
                {
                    try { destWs.Cells[(int)cell.Row - r1 + destRow, (int)cell.Column - c1 + destCol].Value2 = cell.Value2; }
                    catch { }
                }
            }
            catch { /* no formula cells */ }
        }
        catch (Exception ex) { AppLogger.Warn($"[BoardPrinter] CopyBlock failed: {ex.Message}"); }
        finally
        {
            try { xlApp.CutCopyMode = false; } catch { }
        }
    }

    // =========================================================================
    // 3. EXCEL STATE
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
}
