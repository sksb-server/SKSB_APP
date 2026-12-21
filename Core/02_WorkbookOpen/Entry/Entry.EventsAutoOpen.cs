namespace SKSB_App.Core.WorkbookOpen.Entry;

using System.Diagnostics;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Auth;
using SKSB_App.Core.RuntimeUI.BugReport;
using SKSB_App.Core.RuntimeUI.Comments;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.FileTree;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.RuntimeUI.SheetTooltip;
using SKSB_App.Core.RuntimeUI.TableRowManager;
using SKSB_App.Core.RuntimeUI.Undo;
#if DEBUG
using SKSB_App.Core.RuntimeUI.TemplateEditor.RulesAudit;
#endif
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.Provenance;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Validation;
using DropDownCommands = SKSB_App.Core.RuntimeUI.DropDown.Commands;

public class EventsAutoOpen : IExcelAddIn
{
    private static dynamic? _xlAppRoot;
    private delegate void SheetDoubleClickDelegate(dynamic sh, dynamic target, ref bool cancel);
    private delegate void SheetSelectionChangeDelegate(dynamic sh, dynamic target);
    private delegate void SheetChangeDelegate(dynamic sh, dynamic target);
    private delegate void SheetActivateDelegate(dynamic sh);

    private delegate void WindowActivateDelegate(dynamic wb, dynamic wn);
    private static WindowActivateDelegate? _windowActivateHandler;

    private delegate void WorkbookAfterSaveDelegate(dynamic wb, bool success);
    private static WorkbookAfterSaveDelegate? _afterSaveHandler;

    private static SheetDoubleClickDelegate? _doubleClickHandler;
    private static SheetSelectionChangeDelegate? _selectionHandler;
    private static SheetChangeDelegate? _changeHandler;
    private static SheetActivateDelegate? _activateHandler;
    private static string? _lastSelectedTableName;
    private static bool? _origListDataValidation;

    private static string HookedPidKey => $"SKSB_EVENTS_HOOKED_{Environment.ProcessId}";
    private static string LastCheckedWorkbookKey => $"SKSB_LAST_CHECKED_WB_{Environment.ProcessId}";
    private static string LastTemplateModeKey => $"SKSB_TEMPLATE_MODE_{Environment.ProcessId}";

    public void AutoOpen()
    {
        Dapper.DefaultTypeMap.MatchNamesWithUnderscores = true;

        RuleRegistry.EnsureInitialized();
        LoadingTimeEstimator.WarmUp();

        if (Environment.GetEnvironmentVariable(HookedPidKey) == "1")
        {
            AppLogger.Info($"[Coexistence] Core COM events already active in PID {Environment.ProcessId} (XLL: {ExcelDnaUtil.XllPath}).");
            return;
        }

        Environment.SetEnvironmentVariable(HookedPidKey, "1");
        AppLogger.ResetSessionLog("Workbook Startup");
        AppLogger.Info($"EventsAutoOpen.AutoOpen primary hook in PID {Environment.ProcessId} (XLL: {ExcelDnaUtil.XllPath}).");
        AutoBugReporter.InstallForExcelAddIn("Core");
        try { SKSB_App.Core.Integration.Ai.AiPopupErrorObserver.Start(); } catch { }

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            using var _ = AppLogger.Scope("AutoOpen Queued Macro");
            EventHooks();
            Arrow.EnsureExcelEventsHooked();
            SheetTooltipWatcher.Start();

            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                _windowActivateHandler = new WindowActivateDelegate((wb, wn) => OnWindowActivatedMacro());
                xlApp.WindowActivate += _windowActivateHandler;
            }
            catch (Exception ex)
            {
                AppLogger.Error("Failed hooking WindowActivate", ex);
            }

            try
            {
                double nowSerial = Convert.ToDouble(XlCall.Excel(XlCall.xlfNow));
                XlCall.Excel(XlCall.xlcOnTime, nowSerial + (3.0 / 86400.0), "DelayedTemplateCheckMacro");
            }
            catch (Exception ex)
            {
                AppLogger.Error("Failed scheduling DelayedTemplateCheckMacro", ex);
            }
        });
    }

    public void AutoClose()
    {
        AppLogger.Info("EventsAutoOpen.AutoClose triggered.");
        Environment.SetEnvironmentVariable(HookedPidKey, null);
        Environment.SetEnvironmentVariable(LastCheckedWorkbookKey, null);
        Arrow.Teardown();
        SheetTooltipWatcher.Teardown();
        StackedEntryGuard.ClearAll();
        UndoManager.ClearAll();
        ValidationTaskPaneManager.CloseAll();
        GuideTaskPaneManager.CloseAll();
        try { CommentsTaskPaneManager.CloseAll(); } catch { }
        try { FileTreeTaskPaneManager.CloseAll(); } catch { }
        try { ReadOnlyBannerManager.CloseAll(); } catch { }
        _lastSelectedTableName = null;
        AutoBugReporter.UninstallForExcelAddIn();
        try { SKSB_App.Core.Integration.Ai.AiPopupErrorObserver.Stop(); } catch { }
        UnEventHooks();
    }

    [ExcelCommand(Name = "DelayedTemplateCheckMacro")]
    public static void DelayedTemplateCheckMacro()
    {
        try
        {
            RuleRegistry.EnsureInitialized();
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = null;
            try { wb = xlApp.ActiveWorkbook; } catch { }
            if (wb == null) return;

            string wbName = wb.Name?.ToString() ?? "Workbook";
            string? alreadyCheckedWb = Environment.GetEnvironmentVariable(LastCheckedWorkbookKey);
            if (string.Equals(alreadyCheckedWb, wbName, StringComparison.OrdinalIgnoreCase))
            {
                AppLogger.Info($"[Coexistence] DelayedTemplateCheckMacro already completed for '{wbName}', skipping duplicate run.");
                return;
            }
            Environment.SetEnvironmentVariable(LastCheckedWorkbookKey, wbName);

            using var _ = AppLogger.Scope($"DelayedTemplateCheckMacro({wbName})");

            dynamic? activeSheetBefore = xlApp.ActiveSheet;
            string activeSheetName = activeSheetBefore?.Name?.ToString() ?? string.Empty;

            bool isTemplate = SheetOperations.IsMasterTemplateFile();
            SheetOperations.IsTemplateEditMode = isTemplate;
            Environment.SetEnvironmentVariable(LastTemplateModeKey, isTemplate ? "1" : "0");
            AppLogger.Info($"Workbook='{wbName}', IsMasterTemplateFile={isTemplate}");

            using var progress = LoadingOverlay.BeginScope(
                isTemplate ? Loc.T("startup.overlay.templateInitTitle") : Loc.T("startup.overlay.workbookInitTitle"),
                Loc.T("startup.overlay.applyingRules"),
                operationKey: isTemplate ? "Template Mode — Initializing" : "Initializing Workbook");
            using var syncScope = SyncHelper.BeginSynchronousScope();

            using var freeze = SheetOperations.Freeze((object)xlApp);
            try
            {
                SheetMapperHelper.ClampAllTablesToActualData(wb);
                RuleRegistry.ApplyDropdownStylesToWorkbook(wb);

                if (isTemplate)
                {
                    SheetOperations.SetAuxiliarySheetsVisibility(visible: true);
                    EnumList.SyncAllCoreEnums();
                    DataList.SyncAllTemplateData();
                }
                else
                {
                    SheetOperations.SetAuxiliarySheetsVisibility(visible: false);
                }
            }
            finally
            {
                if (activeSheetBefore != null && !string.IsNullOrEmpty(activeSheetName))
                {
                    if (!activeSheetName.Equals(SheetOperations.LookupsSheetName, StringComparison.OrdinalIgnoreCase) &&
                        !activeSheetName.Equals(SheetOperations.DataSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        try { activeSheetBefore!.Activate(); } catch { }
                    }
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("DelayedTemplateCheckMacro failed", ex);
        }
    }

    [ExcelCommand(Name = "OnWindowActivatedMacro")]
    public static void OnWindowActivatedMacro()
    {
        try
        {
            if (string.IsNullOrEmpty(Environment.GetEnvironmentVariable(LastCheckedWorkbookKey)))
                return;

            bool isTemplate = SheetOperations.IsMasterTemplateFile();
            bool prevMode = Environment.GetEnvironmentVariable(LastTemplateModeKey) == "1";
            SheetOperations.IsTemplateEditMode = isTemplate;

            if (prevMode != isTemplate)
            {
                Environment.SetEnvironmentVariable(LastTemplateModeKey, isTemplate ? "1" : "0");
                AppLogger.Info($"WindowActivate mode switch: IsTemplateEditMode -> {isTemplate}");
                SheetOperations.SetAuxiliarySheetsVisibility(visible: isTemplate);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("OnWindowActivatedMacro error", ex);
        }
    }

    private static void EventHooks()
    {
        try
        {
            if (_xlAppRoot != null) return;
            dynamic xlApp = ExcelDnaUtil.Application;
            _xlAppRoot = xlApp;

            // Suppress green "invalid data" triangles caused by =FALSE validation locks on tables.
            try
            {
                _origListDataValidation = (bool)xlApp.ErrorCheckingOptions.ListDataValidation;
                if (_origListDataValidation == true)
                {
                    xlApp.ErrorCheckingOptions.ListDataValidation = false;
                    AppLogger.Info("ErrorCheckingOptions.ListDataValidation disabled for SKSB session.");
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"Could not adjust ErrorCheckingOptions.ListDataValidation: {ex.Message}");
            }

            // Sheet activation: refresh per-table Ribbon toggles (DEBUG also logs a stack trace).
            _activateHandler = new SheetActivateDelegate(sh =>
            {
#if DEBUG
                string sName = "Unknown";
                try { sName = sh?.Name?.ToString() ?? "Unknown"; } catch { }
                AppLogger.Warn($"[SHEET ACTIVATION DETECTED] Switched active tab to: '{sName}'\nStack:\n{new StackTrace(1, true)}");
#endif
                _lastSelectedTableName = null;
                ManagerRibbonBase.InvalidateTableToggleControls();
            });
            _xlAppRoot.SheetActivate += _activateHandler;

            // DIAGNOSTIC 2: Intercept all selection changes to pinpoint horizontal viewport scrolling
            _selectionHandler = new SheetSelectionChangeDelegate(OnSheetSelectionChange);
            _xlAppRoot.SheetSelectionChange += _selectionHandler;

            _doubleClickHandler = new SheetDoubleClickDelegate(OnSheetBeforeDoubleClick);
            _xlAppRoot.SheetBeforeDoubleClick += _doubleClickHandler;

            _changeHandler = new SheetChangeDelegate(OnSheetChange);
            _xlAppRoot.SheetChange += _changeHandler;

            _afterSaveHandler = new WorkbookAfterSaveDelegate(OnWorkbookAfterSave);
            _xlAppRoot.WorkbookAfterSave += _afterSaveHandler;

            try
            {
                XlCall.Excel(XlCall.xlcOnKey, "^z", "SKSB_UndoMacro");
                XlCall.Excel(XlCall.xlcOnKey, "^y", "SKSB_RedoMacro");
            }
            catch { }

            AppLogger.Info("Application Sheet Events hooked successfully with full navigation diagnostics.");
        }
        catch (Exception ex)
        {
            AppLogger.Error("EventHooks failed", ex);
        }
    }

    private static void UnEventHooks()
    {
        try
        {
            try
            {
                XlCall.Excel(XlCall.xlcOnKey, "^z");
                XlCall.Excel(XlCall.xlcOnKey, "^y");
            }
            catch { }

            if (_xlAppRoot != null)
            {
                if (_windowActivateHandler != null) { _xlAppRoot.WindowActivate -= _windowActivateHandler; _windowActivateHandler = null; }
                if (_activateHandler != null) { _xlAppRoot.SheetActivate -= _activateHandler; _activateHandler = null; }
                if (_doubleClickHandler != null) { _xlAppRoot.SheetBeforeDoubleClick -= _doubleClickHandler; _doubleClickHandler = null; }
                if (_selectionHandler != null) { _xlAppRoot.SheetSelectionChange -= _selectionHandler; _selectionHandler = null; }
                if (_changeHandler != null) { _xlAppRoot.SheetChange -= _changeHandler; _changeHandler = null; }
                if (_afterSaveHandler != null) { _xlAppRoot.WorkbookAfterSave -= _afterSaveHandler; _afterSaveHandler = null; }
                if (_origListDataValidation.HasValue)
                {
                    try { _xlAppRoot.ErrorCheckingOptions.ListDataValidation = _origListDataValidation.Value; }
                    catch { }
                    _origListDataValidation = null;
                }
                _xlAppRoot = null;
            }
        }
        catch { }
    }

    private static void OnWorkbookAfterSave(dynamic wb, bool success)
    {
        try
        {
            if (!success || wb == null) return;

            bool isTemplate = SheetOperations.IsTemplateEditMode || SheetOperations.IsMasterTemplateFile(wb);
            if (!isTemplate) return;

#if DEBUG
            ExcelAsyncUtil.QueueAsMacro(() => RulesAuditExporter.ExportAuditReport(targetWorkbook: wb, silent: true));
#endif

            // Roaming custom template: upload personal templates saved inside the user's template folder.
            string? fullName = null;
            try { fullName = wb.FullName?.ToString(); } catch { }
            if (AuthContext.CurrentSession is { UserId: > 0 } session &&
                !ServerEnvironment.IsOffline &&
                !string.IsNullOrWhiteSpace(fullName))
            {
                string userDir = Path.GetFullPath(TemplateSyncService.GetUserTemplatesDirectory(session.Username))
                    .TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                string path = fullName;
                if (Path.GetFullPath(path).StartsWith(userDir, StringComparison.OrdinalIgnoreCase))
                {
                    int userId = session.UserId;
                    _ = Task.Run(() =>
                    {
                        try { TemplateSyncService.UploadTemplate(userId, path); }
                        catch (Exception ex) { AppLogger.Warn($"Roaming template upload failed: {ex.Message}"); }
                    });
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("OnWorkbookAfterSave error", ex);
        }
    }

    private static bool IsReadOnlyEnforced =>
        AuthContext.IsCurrentWorkbookReadOnly && !SheetOperations.IsTemplateEditMode;

    private static bool HitAnyListObject(dynamic xlApp, dynamic sh, dynamic target)
    {
        try
        {
            foreach (dynamic tbl in sh.ListObjects)
            {
                dynamic? range = null;
                try { range = tbl.Range; } catch { }
                if (range != null && SheetOperations.Hits((object)xlApp, target, range)) return true;
            }
        }
        catch { }
        return false;
    }

    private static void OnSheetSelectionChange(dynamic sh, dynamic target)
    {
        if (target == null)
        {
            Arrow.HideAll();
            return;
        }

        string sheetName = sh?.Name?.ToString() ?? "Sheet";
        string addr = target.Address?.ToString() ?? "Unknown";
        int col = (int)target.Column;
        int row = (int)target.Row;

#if DEBUG
        // Log selection changes to capture horizontal panning
        AppLogger.Info($"[SELECTION CHANGE] Sheet='{sheetName}', Range={addr}, Col={col}, Row={row}");
#endif

        StackedEntryGuard.OnSelectionChanged(sh, target);
        UndoManager.CaptureSelectionSnapshot(sh, target);

        dynamic singleCell = target.Cells[1, 1];

        string? tblName = null;
        try { tblName = singleCell.ListObject?.Name?.ToString(); } catch { }
        if (!string.Equals(tblName, _lastSelectedTableName, StringComparison.OrdinalIgnoreCase))
        {
            _lastSelectedTableName = tblName;
            ManagerRibbonBase.InvalidateTableToggleControls();
        }

        if (DropDownCommands.IsDropdownCell(singleCell))
        {
            // Read-Only: arrows on top-bar parameter cells and view-only custom dropdowns only.
            if (!IsReadOnlyEnforced || tblName == null
                || (CustomDropdowns.TryMatch(singleCell, out bool allowOnLocked) && allowOnLocked))
            {
                Arrow.ShowArrowForCell(singleCell);
                return;
            }
        }

        Arrow.HideAll();
    }

    /// <summary>
    /// Returns the first locked (strictly-calculated or read-only) column rule whose data cells intersect <paramref name="target"/>.
    /// Only the columns actually covered by the target are inspected (no per-column Intersect calls).
    /// </summary>
    private static PropertyRuleDescriptor? FindLockedRule(dynamic xlApp, dynamic sh, dynamic target)
    {
        try
        {
            foreach (dynamic tbl in sh.ListObjects)
            {
                dynamic? body = tbl.DataBodyRange;
                if (body == null) continue;

                dynamic? hit = xlApp.Intersect(target, body);
                if (hit == null) continue;

                string tableName = tbl.Name?.ToString() ?? string.Empty;
                int headerRow = (int)tbl.HeaderRowRange.Row;

                foreach (dynamic area in hit.Areas)
                {
                    int firstCol = (int)area.Column;
                    int colCount = (int)area.Columns.Count;
                    for (int col = firstCol; col < firstCol + colCount; col++)
                    {
                        string header = sh.Cells[headerRow, col].Value2?.ToString()?.Trim() ?? string.Empty;
                        var rule = RuleRegistry.GetRule(tableName, header);
                        if (rule != null && rule.IsLocked) return rule;
                    }
                }
            }
        }
        catch { }
        return null;
    }

    private readonly record struct DuplicateIdHit(string HeaderName, string DisplayValue, int ExistingRow, string? ExistingSheetName);

    /// <summary>Normalizes a unique-key cell value; null for blank / dash placeholders / non-positive numeric IDs.</summary>
    private static string? NormalizeUniqueKey(object? rawVal, PropertyRuleDescriptor rule, out string displayVal)
    {
        displayVal = string.Empty;
        string clean = SheetMapperHelper.CleanCellText(rawVal);
        if (string.IsNullOrWhiteSpace(clean)) return null;
        clean = clean.Trim();
        if (clean == "—" || clean == "-") return null;
        displayVal = clean;

        if (rule.IsNumericColumn)
        {
            if (!decimal.TryParse(clean, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out decimal dec) || dec <= 0)
                return null;
            return dec == decimal.Truncate(dec)
                ? ((long)dec).ToString(System.Globalization.CultureInfo.InvariantCulture)
                : dec.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        return clean.ToUpperInvariant();
    }

    /// <summary>
    /// Detects an edit that makes a unique-key column (RuleDescriptor.IsUnique) duplicate another row of the same table
    /// (or a sibling table listed in UniqueAcrossTables). Uses bulk 2D reads only.
    /// </summary>
    private static DuplicateIdHit? FindDuplicateUniqueEdit(dynamic xlApp, dynamic sh, dynamic target)
    {
        try
        {
            dynamic? wb = null;
            try { wb = sh.Parent; } catch { }

            foreach (dynamic tbl in sh.ListObjects)
            {
                dynamic? body = tbl.DataBodyRange;
                if (body == null) continue;

                dynamic? hit = xlApp.Intersect(target, body);
                if (hit == null) continue;

                string tableName = tbl.Name?.ToString() ?? string.Empty;
                int bodyFirstRow = (int)body.Row;
                int bodyFirstCol = (int)body.Column;
                int bodyRowCount = (int)body.Rows.Count;
                int bodyColCount = (int)body.Columns.Count;

                // Touched columns (relative, 1-based) -> edited Excel rows
                var touched = new Dictionary<int, HashSet<int>>();
                foreach (dynamic area in hit.Areas)
                {
                    int aRow = (int)area.Row, aRows = (int)area.Rows.Count;
                    int aCol = (int)area.Column, aCols = (int)area.Columns.Count;
                    for (int c = aCol; c < aCol + aCols; c++)
                    {
                        int rel = c - bodyFirstCol + 1;
                        if (rel < 1 || rel > bodyColCount) continue;
                        if (!touched.TryGetValue(rel, out var rows)) touched[rel] = rows = new HashSet<int>();
                        for (int r = aRow; r < aRow + aRows; r++) rows.Add(r);
                    }
                }

                foreach (var (relCol, editedRows) in touched)
                {
                    string header = string.Empty;
                    try { header = tbl.ListColumns[relCol].Name?.ToString()?.Trim() ?? string.Empty; } catch { }
                    var rule = RuleRegistry.GetRule(tableName, header);
                    if (rule == null || !rule.IsUnique || rule.IsLocked) continue;

                    object[,] vals = TableMapper.GetRange2DValues(tbl.ListColumns[relCol].DataBodyRange, bodyRowCount, 1);

                    // key -> first two Excel rows holding it
                    var map = new Dictionary<string, (int First, int Second)>();
                    int rowsRead = Math.Min(bodyRowCount, vals.GetLength(0));
                    int lo = vals.GetLowerBound(0);
                    int loC = vals.GetLowerBound(1);
                    for (int i = 0; i < rowsRead; i++)
                    {
                        string? key = NormalizeUniqueKey(vals[lo + i, loC], rule, out _);
                        if (key == null) continue;
                        int excelRow = bodyFirstRow + i;
                        map[key] = map.TryGetValue(key, out var ex) ? (ex.First, ex.Second == 0 ? excelRow : ex.Second) : (excelRow, 0);
                    }

                    foreach (int editedRow in editedRows.OrderBy(r => r))
                    {
                        int idx = editedRow - bodyFirstRow;
                        if (idx < 0 || idx >= rowsRead) continue;

                        string? key = NormalizeUniqueKey(vals[lo + idx, loC], rule, out string display);
                        if (key == null) continue;

                        if (map.TryGetValue(key, out var found))
                        {
                            int other = found.First != editedRow ? found.First : found.Second;
                            if (other != 0) return new DuplicateIdHit(rule.HeaderName, display, other, null);
                        }

                        if (rule.UniqueAcrossTables.Length == 0 || wb == null) continue;

                        foreach (dynamic ws in wb.Sheets)
                        {
                            int lcCount = 0;
                            try { lcCount = (int)ws.ListObjects.Count; } catch { continue; }
                            for (int t = 1; t <= lcCount; t++)
                            {
                                dynamic otherTbl = ws.ListObjects[t];
                                string otherName = otherTbl.Name?.ToString() ?? string.Empty;
                                if (otherName.Equals(tableName, StringComparison.OrdinalIgnoreCase)) continue;
                                if (!rule.UniqueAcrossTables.Any(n => n.Equals(otherName, StringComparison.OrdinalIgnoreCase))) continue;

                                dynamic? otherBody = otherTbl.DataBodyRange;
                                if (otherBody == null) continue;

                                int otherCol = 0;
                                int otherColCount = (int)otherTbl.ListColumns.Count;
                                for (int c = 1; c <= otherColCount; c++)
                                {
                                    string h = otherTbl.ListColumns[c].Name?.ToString()?.Trim() ?? string.Empty;
                                    if (RuleRegistry.NormalizeIdentifier(h) == rule.NormalizedHeader) { otherCol = c; break; }
                                }
                                if (otherCol == 0) continue;

                                int otherRows = (int)otherBody.Rows.Count;
                                int otherFirstRow = (int)otherBody.Row;
                                object[,] otherVals = TableMapper.GetRange2DValues(otherTbl.ListColumns[otherCol].DataBodyRange, otherRows, 1);
                                int oLo = otherVals.GetLowerBound(0), oLoC = otherVals.GetLowerBound(1);
                                int oRead = Math.Min(otherRows, otherVals.GetLength(0));
                                for (int i = 0; i < oRead; i++)
                                {
                                    if (NormalizeUniqueKey(otherVals[oLo + i, oLoC], rule, out _) == key)
                                        return new DuplicateIdHit(rule.HeaderName, display, otherFirstRow + i, ws.Name?.ToString() ?? otherName);
                                }
                            }
                        }
                    }
                }
            }
        }
        catch { }
        return null;
    }

    private static void OnSheetChange(dynamic sh, dynamic target)
    {
        try
        {
            if (target == null || UndoManager.IsApplyingUndoRedo) return;

            if (SheetOperations.IsTemplateEditMode)
            {
                return;
            }

            dynamic xlApp = ExcelDnaUtil.Application;

            // 0. Read-Only: block every edit except top-bar parameter cells (outside tables, row <= 4)
            if (IsReadOnlyEnforced)
            {
                bool inTable = HitAnyListObject(xlApp, sh, target);
                int firstRow = 0;
                try { firstRow = (int)target.Row; } catch { }
                int lastRow = firstRow;
                try { lastRow = firstRow + (int)target.Rows.Count - 1; } catch { }

                if (inTable || lastRow > 4)
                {
                    using (SheetOperations.FreezeEventsOnly((object)xlApp))
                    {
                        try { xlApp.Undo(); } catch { }
                    }
                    SheetOperations.ShowStatusConfirmation("Read-Only mode: editing is disabled.");
                    return;
                }

                ParameterCells.NotifyChanged(sh, target);
                return;
            }

            // 1. Guard Table Headers from modification
            bool hitProtectedStructure = false;
            try
            {
                foreach (dynamic tbl in sh.ListObjects)
                {
                    if (SheetOperations.Hits((object)xlApp, target, tbl.HeaderRowRange))
                    {
                        hitProtectedStructure = true;
                        break;
                    }
                }
            }
            catch { }

            if (hitProtectedStructure)
            {
                using (SheetOperations.FreezeEventsOnly((object)xlApp))
                {
                    try { xlApp.Undo(); } catch { }
                }
                SheetOperations.ShowStatusConfirmation(Loc.T("sheet.status.headersProtected"));
                return;
            }

            // 1a. Guard C#-calculated columns from paste / Delete / multi-cell clears
            //     (typing is already blocked by the '=FALSE' validation from ApplyCalculatedColumnLock).
            PropertyRuleDescriptor? lockedRule = FindLockedRule(xlApp, sh, target);
            if (lockedRule != null)
            {
                using (SheetOperations.FreezeEventsOnly((object)xlApp))
                {
                    try { xlApp.Undo(); } catch { }
                }
                SheetOperations.ShowStatusConfirmation(lockedRule.IsStrictlyCalculated
                    ? Loc.T("sheet.status.colLockedFormula", lockedRule.HeaderName, lockedRule.DisplayFormula ?? string.Empty)
                    : Loc.T("sheet.status.colReadOnly", lockedRule.HeaderName));
                return;
            }

            // 1a-2. Guard unique ID / key columns against duplicates (undo before observers or healing run)
            DuplicateIdHit? dup = FindDuplicateUniqueEdit(xlApp, sh, target);
            if (dup != null)
            {
                using (SheetOperations.FreezeEventsOnly((object)xlApp))
                {
                    try { xlApp.Undo(); } catch { }
                }
                string dupMsg = dup.Value.ExistingSheetName != null
                    ? Loc.T("sheet.status.duplicateIdOtherSheet", dup.Value.HeaderName, dup.Value.DisplayValue, dup.Value.ExistingRow, dup.Value.ExistingSheetName)
                    : Loc.T("sheet.status.duplicateId", dup.Value.HeaderName, dup.Value.DisplayValue, dup.Value.ExistingRow);
                SheetOperations.ShowStatusConfirmation(dupMsg);
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    var owner = ExcelOwnerWindow.TryCreate();
                    string title = Loc.T("sheet.status.duplicateIdTitle");
                    using (AutoBugReporter.SuppressPopupWatcher())
                    {
                        if (owner != null) MessageBox.Show(owner, dupMsg, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        else MessageBox.Show(dupMsg, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                });
                return;
            }

            // 1b. Let module observers react (e.g. Project Summary project switching / rollup refresh)
            ParameterCells.NotifyChanged(sh, target);

            // 2. Handle Multi-Cell Deletes (e.g., selecting an entire row and hitting Delete)
            if (Convert.ToInt64((object)target.CountLarge) > 1)
            {
                try
                {
                    if (Convert.ToInt64((object)target.CountLarge) <= 500)
                    {
                        dynamic? multiTable = null;
                        try { multiTable = target.ListObject; } catch { }
                        if (multiTable != null)
                        {
                            using (SheetOperations.FreezeEventsOnly())
                            {
                                foreach (dynamic c in target.Cells)
                                    RuleEvaluator.ClearAutoDefaultStyle(c);
                            }
                        }
                    }
                }
                catch { }

                try
                {
                    dynamic? provTable = null;
                    try { provTable = target.ListObject; } catch { }
                    if (provTable != null) ProvenanceHooks.OnUserEditRange(sh, provTable, target);
                }
                catch { }

                UndoManager.CommitEdit(sh, target);
                TableRowManager.HandleSheetChange(target);
                StackedEntryGuard.OnSheetChanged(sh, target);
                return;
            }

            dynamic singleCell = target.Cells[1, 1];
            string sheetName = sh?.Name?.ToString() ?? "Sheet";
            string addr = singleCell.Address?.ToString() ?? "";
            AppLogger.Info($"OnSheetChange: {sheetName}!{addr}");

            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }

            RuleEvaluator.ClearAutoDefaultStyle(singleCell);

            if (table != null)
            {
                try { ProvenanceHooks.OnUserEdit(sh, table, singleCell); } catch { }

                // Programmatic sync/calc writes must never stamp as "typed by user"; defaults still record.
                using (ProvenanceTracker.SuppressScope())
                {
                    RuleEvaluator.EvaluateAndHealRow(
                        worksheet: sh,
                        table: table,
                        excelRow: (int)singleCell.Row,
                        editedAbsoluteCol: (int)singleCell.Column
                    );
                }

                try { ProvenanceHooks.AfterRowEvaluated(sh, table, (int)singleCell.Row, (int)singleCell.Column); } catch { }
            }
            else
            {
                ExecuteLegacyCellSyncOnType(singleCell);
            }

            UndoManager.CommitEdit(sh, singleCell);

            if (DropDownCommands.IsDropdownCell(singleCell))
            {
                Arrow.ShowArrowForCell(singleCell);
            }

            TableRowManager.HandleSheetChange(singleCell);
            StackedEntryGuard.OnSheetChanged(sh, singleCell);
        }
        catch (Exception ex)
        {
            AppLogger.Error("OnSheetChange error", ex);
        }
    }

    private static void ExecuteLegacyCellSyncOnType(dynamic singleCell)
    {
        var config = Metadata.ReadConfig(singleCell);
        if (string.IsNullOrWhiteSpace(config.SyncLeft)) return;

        string cellVal = singleCell.Value2?.ToString()?.Trim() ?? string.Empty;
        if (string.IsNullOrEmpty(cellVal)) return;

        SyncEngine.ExecuteSync(singleCell, config.SyncLeft, cellVal, cellVal);
    }

    private static void OnSheetBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (IsReadOnlyEnforced)
            {
                bool inTable = false;
                try { inTable = target.ListObject != null; } catch { }
                if (inTable)
                {
                    cancel = true;
                    return;
                }
            }

            try
            {
                if (!SheetOperations.IsTemplateEditMode && ProvenanceApprovalStyler.TryToggleOnDoubleClick(sh, target))
                {
                    cancel = true;
                    Arrow.HideAll();
                    return;
                }
            }
            catch { }

            if (!DropDownCommands.IsDropdownCell(target))
                return;

            bool isTemplate = SheetOperations.IsTemplateEditMode ||
                              Environment.GetEnvironmentVariable(LastTemplateModeKey) == "1";

            if (isTemplate)
            {
                cancel = true;
                Arrow.HideAll();
                DropDownCommands.InspectAndConfigure(target);
            }
            else
            {
                Arrow.HideAll();
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("OnSheetBeforeDoubleClick error", ex);
        }
    }
}