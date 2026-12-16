namespace SKSB_App.Core.WorkbookOpen.Sheet;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.Entry;

/// <summary>
/// Captures Excel <c>ScreenUpdating</c> / <c>EnableEvents</c> / <c>Calculation</c>, freezes them, and restores
/// the originals on <see cref="Dispose"/>. Every COM get/set is individually guarded.
/// </summary>
public sealed class ExcelStateScope : IDisposable
{
    private readonly dynamic? _xlApp;
    private readonly bool _freezeCalculation;
    private readonly bool _freezeScreenUpdating;
    private readonly bool _freezeEvents;
    private readonly bool _origUpdating = true;
    private readonly bool _origEvents = true;
    private readonly int _origCalc = -4105;
    private bool _disposed;

    public ExcelStateScope(object? xlApp, bool freezeCalculation, bool freezeScreenUpdating, bool freezeEvents)
    {
        _freezeCalculation = freezeCalculation;
        _freezeScreenUpdating = freezeScreenUpdating;
        _freezeEvents = freezeEvents;

        dynamic? app = null;
        try { app = xlApp ?? ExcelDnaUtil.Application; } catch { }
        _xlApp = app;
        if (app == null) return;

        if (freezeScreenUpdating)
        {
            try { _origUpdating = (bool)app.ScreenUpdating; } catch { }
            try { app.ScreenUpdating = false; } catch { }
        }
        if (freezeEvents)
        {
            try { _origEvents = (bool)app.EnableEvents; } catch { }
            try { app.EnableEvents = false; } catch { }
        }
        if (freezeCalculation)
        {
            try { _origCalc = (int)app.Calculation; } catch { }
            try { app.Calculation = -4135; } catch { }
        }
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;

        dynamic? app = _xlApp;
        if (app == null) return;

        if (_freezeCalculation)
        {
            try { app.Calculation = _origCalc; } catch { }
        }
        if (_freezeEvents)
        {
            try { app.EnableEvents = _origEvents; } catch { }
        }
        if (_freezeScreenUpdating)
        {
            try { app.ScreenUpdating = _origUpdating; } catch { }
        }
    }
}

/// <summary>Wraps a raw HWND (e.g. <c>ExcelDnaUtil.WindowHandle</c>) so it can parent a WinForms dialog.</summary>
public sealed class ExcelOwnerWindow : IWin32Window
{
    public ExcelOwnerWindow(IntPtr handle) => Handle = handle;
    public IntPtr Handle { get; }

    public static IWin32Window? TryCreate(object? xlApp = null)
    {
        IntPtr hwnd = IntPtr.Zero;
        try { hwnd = Arrow.GetExcelHwnd(xlApp ?? ExcelDnaUtil.Application); } catch { }
        if (hwnd == IntPtr.Zero)
        {
            try { hwnd = ExcelDnaUtil.WindowHandle; } catch { }
        }
        return hwnd != IntPtr.Zero ? new ExcelOwnerWindow(hwnd) : null;
    }
}

public static class SheetOperations
{
    public static bool IsTemplateEditMode { get; set; } = false;
    public const string LookupsSheetName = "Lookups";
    public const string DataSheetName = "Data";

    // =========================================================================
    // SHARED EXCEL STATE FREEZE / RANGE-HIT / MODAL HELPERS
    // =========================================================================

    public static ExcelStateScope Freeze() => Freeze(null, true, true, true);

    public static ExcelStateScope Freeze(bool freezeCalculation, bool freezeScreenUpdating = true, bool freezeEvents = true) =>
        Freeze(null, freezeCalculation, freezeScreenUpdating, freezeEvents);

    public static ExcelStateScope Freeze(object? xlApp) => Freeze(xlApp, true, true, true);

    public static ExcelStateScope Freeze(object? xlApp, bool freezeCalculation, bool freezeScreenUpdating = true, bool freezeEvents = true) =>
        new ExcelStateScope(xlApp, freezeCalculation, freezeScreenUpdating, freezeEvents);

    public static ExcelStateScope FreezeEventsOnly(object? xlApp = null) => Freeze(xlApp, false, false, true);

    public static void RunFrozen(Action body)
    {
        using (Freeze()) body();
    }

    public static void RunFrozen(Action body, bool freezeCalculation)
    {
        using (Freeze(freezeCalculation)) body();
    }

    public static void RunFrozen(object? xlApp, Action body, bool freezeCalculation = true)
    {
        using (Freeze(xlApp, freezeCalculation)) body();
    }

    /// <summary>True when <paramref name="target"/> intersects <paramref name="range"/>; false on null/COM failure.</summary>
    public static bool Hits(dynamic? xlApp, dynamic? target, dynamic? range)
    {
        if (target == null || range == null) return false;
        try
        {
            dynamic app = xlApp ?? ExcelDnaUtil.Application;
            return app.Intersect(target, range) != null;
        }
        catch { return false; }
    }

    public static bool RangesIntersect(dynamic? xlApp, dynamic? a, dynamic? b) => Hits(xlApp, a, b);

    /// <summary>Hides drop-down arrows and re-enables events/screen updating so a modal dialog can render.</summary>
    public static void UnfreezeForModal(object? xlApp = null)
    {
        try { Arrow.HideAll(); } catch { }
        dynamic? app = null;
        try { app = xlApp ?? ExcelDnaUtil.Application; } catch { }
        if (app == null) return;
        try { app.EnableEvents = true; } catch { }
        try { app.ScreenUpdating = true; } catch { }
    }

    /// <summary>
    /// Temporarily unfreezes Excel and hides the loading overlay for a modal dialog. Dispose restores the previous
    /// EnableEvents/ScreenUpdating state first, then lets the overlay reappear over the re-frozen window.
    /// </summary>
    public static IDisposable SuspendFreezeForModal(object? xlApp = null)
    {
        dynamic? app = null;
        try { app = xlApp ?? ExcelDnaUtil.Application; } catch { }

        bool origUpdating = true;
        bool origEvents = true;
        if (app != null)
        {
            try { origUpdating = (bool)app.ScreenUpdating; } catch { }
            try { origEvents = (bool)app.EnableEvents; } catch { }
        }

        UnfreezeForModal((object?)app);
        IDisposable overlay = LoadingOverlay.Suspend();
        return new ModalFreezeToken((object?)app, origUpdating, origEvents, overlay);
    }

    private sealed class ModalFreezeToken : IDisposable
    {
        private readonly dynamic? _app;
        private readonly bool _origUpdating;
        private readonly bool _origEvents;
        private readonly IDisposable _overlay;
        private bool _disposed;

        public ModalFreezeToken(object? app, bool origUpdating, bool origEvents, IDisposable overlay)
        {
            _app = app;
            _origUpdating = origUpdating;
            _origEvents = origEvents;
            _overlay = overlay;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            if (_app != null)
            {
                try { _app.EnableEvents = _origEvents; } catch { }
                try { _app.ScreenUpdating = _origUpdating; } catch { }
            }
            try { _overlay.Dispose(); } catch { }
        }
    }

    /// <summary>Shows an Excel-owned Yes/No warning prompt, restoring the frozen Excel state afterwards.</summary>
    public static bool ConfirmWarningYesNo(string message, string caption, MessageBoxDefaultButton defaultButton = MessageBoxDefaultButton.Button2)
    {
        dynamic? xlApp = null;
        try { xlApp = ExcelDnaUtil.Application; } catch { }

        bool origUpdating = true;
        bool origEvents = true;
        if (xlApp != null)
        {
            try { origUpdating = (bool)xlApp.ScreenUpdating; } catch { }
            try { origEvents = (bool)xlApp.EnableEvents; } catch { }
        }

        try
        {
            UnfreezeForModal((object?)xlApp);
            using var _ = LoadingOverlay.Suspend();
            IWin32Window? owner = ExcelOwnerWindow.TryCreate((object?)xlApp);
            DialogResult result = owner != null
                ? MessageBox.Show(owner, message, caption, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, defaultButton)
                : MessageBox.Show(message, caption, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, defaultButton);
            return result == DialogResult.Yes;
        }
        finally
        {
            if (xlApp != null)
            {
                try { xlApp.EnableEvents = origEvents; } catch { }
                try { xlApp.ScreenUpdating = origUpdating; } catch { }
            }
        }
    }

    public static string ResolveSheetName(string[] candidates, string defaultFallback)
    {
        if (candidates == null || candidates.Length == 0)
            return defaultFallback;

        try
        {
            object sheetsObj = XlCall.Excel(XlCall.xlfGetWorkbook, 1);
            if (sheetsObj is object[,] sheetArray)
            {
                foreach (object item in sheetArray)
                {
                    string rawName = item?.ToString() ?? string.Empty;
                    int bracketIdx = rawName.LastIndexOf(']');
                    string cleanName = bracketIdx >= 0 ? rawName.Substring(bracketIdx + 1) : rawName;
                    foreach (var candidate in candidates)
                    {
                        if (string.Equals(cleanName, candidate, StringComparison.OrdinalIgnoreCase))
                        {
                            return cleanName;
                        }
                    }
                }
            }
        }
        catch { }

        return defaultFallback;
    }

    public static bool IsMasterTemplateFile() => IsMasterTemplateFile(null);

    public static bool IsMasterTemplateFile(dynamic? wb)
    {
        try
        {
            if (wb == null)
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                wb = xlApp.ActiveWorkbook;
            }
            if (wb == null) return false;

            string fileName = wb.Name?.ToString() ?? string.Empty;
            return fileName.EndsWith(".xltx", StringComparison.OrdinalIgnoreCase) ||
                   fileName.EndsWith(".xltm", StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Universal workbook guard: true when <paramref name="wb"/> (or the active workbook) contains one of
    /// the alias sheets carrying the module's signature ListObject table.
    /// </summary>
    public static bool IsModuleWorkbook(dynamic? wb, string[] sheetAliases, string signatureTableName)
    {
        if (sheetAliases == null || sheetAliases.Length == 0 || string.IsNullOrWhiteSpace(signatureTableName))
            return false;

        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? targetWb = wb ?? xlApp.ActiveWorkbook;
            if (targetWb == null) return false;

            foreach (string alias in sheetAliases)
            {
                dynamic? ws = null;
                try { ws = targetWb.Sheets[alias]; } catch { }
                if (ws == null) continue;

                dynamic? table = null;
                try { table = ws.ListObjects[signatureTableName]; } catch { }
                if (table != null) return true;
            }
        }
        catch { }

        return false;
    }

    public static bool IsModuleWorkbook(dynamic? wb, ISaveContract contract) =>
        contract != null && IsModuleWorkbook(wb, contract.MasterSheetAliases, contract.MasterTableName);

    public static void ShowStatusConfirmation(string message)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            if (xlApp != null)
            {
                bool offlineTag = SKSB_App.Core.Integration.Database.ServerEnvironment.IsOffline
                    && !message.Contains("[OFFLINE MODE]", StringComparison.Ordinal);
                xlApp.StatusBar = $"[SKSB System] {(offlineTag ? "[OFFLINE MODE] " : string.Empty)}{message}";
            }
        }
        catch { }
    }

    public static void SetAuxiliarySheetsVisibility(bool visible, bool synchronous = false)
    {
        void Execute()
        {
            using var _ = AppLogger.Scope($"SetAuxiliarySheetsVisibility(visible={visible})");
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;

            using (Freeze((object)xlApp, freezeCalculation: false))
            {
                string activeSheetBefore = xlApp.ActiveSheet?.Name?.ToString() ?? string.Empty;

                SetSingleSheetVisibility(LookupsSheetName, visible);
                SetSingleSheetVisibility(DataSheetName, visible);
                MoveAuxiliarySheetsToEnd();

                // Restore original active sheet if Excel shifted focus
                if (!string.IsNullOrEmpty(activeSheetBefore))
                {
                    try { wb.Sheets[activeSheetBefore].Activate(); } catch { }
                }
            }
        }

        if (synchronous || SyncHelper.IsSynchronousScope) Execute();
        else ExcelAsyncUtil.QueueAsMacro(Execute);
    }

    private static void SetSingleSheetVisibility(string sheetName, bool visible)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic wb = xlApp.ActiveWorkbook;
            if (wb == null) return;

            dynamic? ws = null;
            try { ws = wb.Sheets[sheetName]; } catch { }
            if (ws == null) return;

            int targetVis = visible ? -1 /* xlSheetVisible */ : 0 /* xlSheetHidden */;
            if ((int)ws.Visible == targetVis)
            {
                return; // Already in desired state, do not trigger UI repaint
            }

            string currentActive = wb.ActiveSheet?.Name?.ToString() ?? string.Empty;

            if (!visible && string.Equals(currentActive, sheetName, StringComparison.OrdinalIgnoreCase))
            {
                foreach (dynamic candidate in wb.Sheets)
                {
                    string cName = candidate.Name?.ToString() ?? string.Empty;
                    if (!cName.Equals(LookupsSheetName, StringComparison.OrdinalIgnoreCase) &&
                        !cName.Equals(DataSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        candidate.Activate();
                        break;
                    }
                }
            }

            ws.Visible = targetVis;
        }
        catch (Exception ex)
        {
            AppLogger.Error($"SetSingleSheetVisibility('{sheetName}', visible={visible}) failed", ex);
        }
    }

    public static void MoveAuxiliarySheetsToEnd()
    {
        MoveSingleSheetToEnd(LookupsSheetName);
        MoveSingleSheetToEnd(DataSheetName);
    }

    private static void MoveSingleSheetToEnd(string targetSheetName)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic wb = xlApp.ActiveWorkbook;
            if (wb == null) return;

            dynamic sheets = wb.Sheets;
            dynamic? targetSheet = null;
            try { targetSheet = sheets[targetSheetName]; } catch { }
            if (targetSheet == null) return;

            int totalSheets = (int)sheets.Count;
            int currentIdx = (int)targetSheet.Index;

            // Lookups and Data together occupy the final two slots (totalSheets - 1 and totalSheets).
            // If the sheet is already in the final 2 positions, do NOT move it!
            if (currentIdx >= totalSheets - 1)
            {
                return;
            }

            dynamic? activeSheetBeforeMove = wb.ActiveSheet;

            targetSheet.Move(After: sheets[totalSheets]);
            AppLogger.Info($"[MoveSingleSheetToEnd] Moved '{targetSheetName}' from {currentIdx} to end ({totalSheets}).");

            if (activeSheetBeforeMove != null)
            {
                try { activeSheetBeforeMove.Activate(); } catch { }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error($"MoveSingleSheetToEnd('{targetSheetName}') failed", ex);
        }
    }

    /// <summary>
    /// Safely purges all operational data rows across all sheets, preserving:
    /// 1. Headers on any row (Row 1, Row 2, Row 3, etc.)
    /// 2. Exactly 1 clean archetype row per table (keeping calculated formulas and styles intact)
    /// 3. Non-table sheet parameter anchor cells (e.g., Dates, Range Filters in rows 1-2)
    /// 4. System sheets ('Lookups' and 'Data')
    /// </summary>
    public static void PurgeAllSheetsData()
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;

        using var freeze = Freeze((object)xlApp, freezeCalculation: false);

        try
        {
            foreach (dynamic ws in wb.Sheets)
            {
                string sheetName = ws.Name?.ToString() ?? string.Empty;

                // Never purge Lookups or Data sheets
                if (sheetName.Equals("Lookups", StringComparison.OrdinalIgnoreCase) ||
                    sheetName.Equals("Data", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                bool isBoard = sheetName.Equals("Project Schedule", StringComparison.OrdinalIgnoreCase) ||
                               sheetName.Equals("Project_Schedule", StringComparison.OrdinalIgnoreCase) ||
                               sheetName.Equals("Duty Schedule", StringComparison.OrdinalIgnoreCase) ||
                               sheetName.Equals("Duty_Schedule", StringComparison.OrdinalIgnoreCase) ||
                               sheetName.Equals("Daily Schedule", StringComparison.OrdinalIgnoreCase) ||
                               sheetName.Equals("Daily_Schedule", StringComparison.OrdinalIgnoreCase) ||
                               sheetName.Equals("Schedule", StringComparison.OrdinalIgnoreCase);
                if (isBoard)
                {
                    try { PurgeScheduleBoard(ws); }
                    catch (Exception ex) { AppLogger.Error($"PurgeScheduleBoard failed for '{sheetName}'", ex); }
                }

                int tableCount = 0;
                try { tableCount = (int)ws.ListObjects.Count; } catch { }

                if (!isBoard && tableCount > 0)
                {
                    int minHeaderRow = int.MaxValue;
                    for (int t = 1; t <= tableCount; t++)
                    {
                        try { minHeaderRow = Math.Min(minHeaderRow, (int)ws.ListObjects[t].HeaderRowRange.Row); } catch { }
                    }
                    if (minHeaderRow != int.MaxValue && minHeaderRow >= 3)
                    {
                        try { PurgeTopBarRow(ws, minHeaderRow - 1); }
                        catch (Exception ex) { AppLogger.Error($"PurgeTopBarRow failed for '{sheetName}'", ex); }
                    }
                }

                for (int t = 1; t <= tableCount; t++)
                {
                    dynamic table = ws.ListObjects[t];
                    PurgeSingleTable(ws, table);
                }            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("PurgeAllSheetsData failed", ex);
        }
    }

    private static bool IsFormulaCell(dynamic cell)
    {
        string formula = string.Empty;
        try { formula = cell.Formula2?.ToString() ?? string.Empty; } catch { }
        if (string.IsNullOrWhiteSpace(formula))
        {
            try { formula = cell.Formula?.ToString() ?? string.Empty; } catch { }
        }
        return formula.StartsWith("=");
    }

    private static int GetLastUsedColumn(dynamic ws)
    {
        try
        {
            dynamic used = ws.UsedRange;
            return (int)used.Column + (int)used.Columns.Count - 1;
        }
        catch { return 1; }
    }

    private static void PurgeTopBarRow(dynamic ws, int topBarMaxRow)
    {
        int lastCol = Math.Min(GetLastUsedColumn(ws), 50);
        for (int r = 2; r <= topBarMaxRow; r++)
        {
            for (int c = 1; c <= lastCol; c++)
            {
                try
                {
                    dynamic cell = ws.Cells[r, c];
                    object? v = cell.Value2;
                    if (v == null || string.IsNullOrWhiteSpace(v.ToString())) continue;
                    if (IsFormulaCell(cell)) continue;

                    bool hasLabel = false;
                    try
                    {
                        object? label = ws.Cells[1, c].Value2;
                        hasLabel = label != null && !string.IsNullOrWhiteSpace(label.ToString());
                    }
                    catch { }

                    bool hasValidation = false;
                    try { var vt = cell.Validation.Type; hasValidation = true; } catch { }

                    bool isDropDown = false;
                    try { isDropDown = string.Equals(cell.Style.Name?.ToString(), "DropDown", StringComparison.OrdinalIgnoreCase); } catch { }

                    if (hasLabel || hasValidation || isDropDown)
                        cell.Value2 = null;
                }
                catch { }
            }
        }
    }

    private static void PurgeScheduleBoard(dynamic ws)
    {
        PurgeTopBarRow(ws, 2);

        // Slot 0 (B:D) for Day Work (4..18) and Night Work (20..34): keep formatting, clear values/comments
        int[][] blocks = { new[] { 4, 18 }, new[] { 20, 34 } };
        foreach (var blk in blocks)
        {
            dynamic slotRange = ws.Range[ws.Cells[blk[0], 2], ws.Cells[blk[1], 4]];
            try { slotRange.ClearComments(); } catch { }
            for (int r = blk[0]; r <= blk[1]; r++)
            {
                for (int c = 2; c <= 4; c++)
                {
                    try
                    {
                        dynamic cell = ws.Cells[r, c];
                        if (!IsFormulaCell(cell)) cell.Value2 = null;
                    }
                    catch { }
                }
            }
        }

        // Extra dynamic slots (Column E onwards)
        int lastCol = GetLastUsedColumn(ws);
        if (lastCol >= 5)
        {
            dynamic extra = ws.Range[ws.Cells[4, 5], ws.Cells[34, lastCol]];
            try { extra.ClearComments(); } catch { }
            try { extra.Clear(); } catch { }
        }
    }
    private static void PurgeSingleTable(dynamic ws, dynamic table)
    {
        if (table == null) return;

        bool hadTotals = false;
        try { hadTotals = (bool)table.ShowTotals; } catch { }

        try { if (table.AutoFilter != null && (bool)table.AutoFilter.FilterMode) table.AutoFilter.ShowAllData(); } catch { }

        try
        {
            // 1. Dynamically read the table's actual coordinates from Excel COM
            dynamic headerRange = table.HeaderRowRange;
            int headerRow = (int)headerRange.Row;       // e.g. Row 1, 2, or 3!
            int startCol = (int)headerRange.Column;
            int colCount = (int)table.ListColumns.Count;
            int archetypeRow = headerRow + 1;           // First data row directly beneath header
            int endCol = startCol + colCount - 1;

            // 2. Temporarily disable total row (restored in finally)
            if (hadTotals) { try { table.ShowTotals = false; } catch { } }

            // 3. Clear data from all rows BELOW the archetype row (if any exist)
            dynamic? body = table.DataBodyRange;
            int currentBodyRows = body != null ? (int)body.Rows.Count : 0;

            if (currentBodyRows > 1)
            {
                int clearStartRow = archetypeRow + 1;
                int clearEndRow = headerRow + currentBodyRows;

                // Resize table back down to 1 row first
                dynamic singleRowRange = ws.Range[ws.Cells[headerRow, startCol], ws.Cells[archetypeRow, endCol]];
                table.Resize(singleRowRange);

                // Clear any lingering cells outside the table
                dynamic staleRange = ws.Range[ws.Cells[clearStartRow, startCol], ws.Cells[clearEndRow, endCol]];
                try { staleRange.Clear(); } catch { }
            }
            else if (currentBodyRows == 0)
            {
                // If the table was shrunk to 0 body rows, re-expand to exactly 1 archetype row
                dynamic singleRowRange = ws.Range[ws.Cells[headerRow, startCol], ws.Cells[archetypeRow, endCol]];
                table.Resize(singleRowRange);
            }

            // 4. Clean the remaining single archetype row (archetypeRow)
            // CRITICAL: Preserve cell formulas, clear only user data values
            for (int c = 1; c <= colCount; c++)
            {
                int absCol = startCol + c - 1;
                dynamic cell = ws.Cells[archetypeRow, absCol];

                string formula = cell.Formula2?.ToString() ?? string.Empty;
                if (string.IsNullOrWhiteSpace(formula))
                    formula = cell.Formula?.ToString() ?? string.Empty;

                // If the cell contains a formula (e.g. =XLOOKUP, =IF, =AND), DO NOT clear it!
                if (!formula.StartsWith("="))
                {
                    cell.Value2 = null;
                }
            }
        }
        catch (Exception ex)
        {
            string tName = table?.Name?.ToString() ?? "Table";
            AppLogger.Error($"PurgeSingleTable failed for '{tName}'", ex);
        }
        finally
        {
            if (hadTotals) { try { table.ShowTotals = true; } catch { } }
        }
    }
}