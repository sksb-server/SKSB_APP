namespace SKSB_App.ReportGenerator;

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading;
using ExcelDna.Integration;
using SKSB_App.Core.RuntimeUI.BugReport;
// Add-in entry

public class AddIn : IExcelAddIn
{
    private static IConnectionPoint? _connectionPoint;
    private static int _cookie;
    private static ExcelAppEventsSink? _sink;

    private static System.Windows.Forms.Timer? _dropSweeperTimer;
    private static int _lastShapeCount = -1;
    private static string _lastSheetName = string.Empty;
    private static bool _sweeping;
    private static string _lastSweepError = string.Empty;

    private static readonly object _instanceLock = new object();
    private static Mutex? _instanceMutex;
    private static bool? _isPrimaryInstance;

    internal static bool IsPrimaryInstance()
    {
        lock (_instanceLock)
        {
            if (_isPrimaryInstance.HasValue) return _isPrimaryInstance.Value;
            try
            {
                var mutex = new Mutex(true, $"Local\\PhotoReportAddIn_{Process.GetCurrentProcess().Id}", out bool createdNew);
                if (createdNew)
                {
                    _instanceMutex = mutex;
                    _isPrimaryInstance = true;
                }
                else
                {
                    mutex.Dispose();
                    _isPrimaryInstance = false;
                }
            }
            catch (Exception ex)
            {
                _isPrimaryInstance = true;
                Logger.LogException("AddIn.IsPrimaryInstance Exception", ex);
            }
            return _isPrimaryInstance.Value;
        }
    }

    internal static bool IsSuppressedByManagerSession()
        => string.Equals(Environment.GetEnvironmentVariable("SKSB_MANAGER_SESSION"), "1", StringComparison.Ordinal);

    public void AutoOpen()
    {
        if (IsSuppressedByManagerSession()) return;

        if (!IsPrimaryInstance())
        {
            Logger.Log($"[AddIn] Duplicate instance detected in Excel PID {Process.GetCurrentProcess().Id} ({ExcelDnaUtil.XllPath}); skipping initialization.");
            return;
        }

        AutoBugReporter.InstallForExcelAddIn("ReportGenerator");
        Logger.Log($"=== AddIn AutoOpen Triggered ({ExcelDnaUtil.XllPath}) ===");
        ReportSessionContext.Load();

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                if (app == null) return;

                if (app is IConnectionPointContainer cpc)
                {
                    Guid appEventsGuid = new Guid("00024413-0000-0000-C000-000000000046");
                    cpc.FindConnectionPoint(ref appEventsGuid, out _connectionPoint);

                    if (_connectionPoint != null)
                    {
                        _sink = new ExcelAppEventsSink
                        {
                            SelectionChanged = OnSheetSelectionChange,
                            WorkbookOpenedOrActivated = OnWorkbookOpenedOrActivated,
                            SheetActivated = OnSheetActivated,
                            WorkbookBeforeSaveAction = OnWorkbookBeforeSave
                        };

                        _connectionPoint.Advise(_sink, out _cookie);
                        Logger.Log($"[AddIn] Advise successful. Cookie: {_cookie}");
                    }
                }

                if (app.ActiveWorkbook != null)
                {
                    StyleManager.EnsurePhotoStyle(app.ActiveWorkbook);
                    if (app.ActiveSheet != null)
                    {
                        PhotoManager.SyncPlusButtons(app.ActiveSheet, fullSheetScan: true);
                        SyncSweeperCount(app.ActiveSheet);
                    }
                }

                _dropSweeperTimer = new System.Windows.Forms.Timer { Interval = 1000 };
                _dropSweeperTimer.Tick += OnDropSweeperTick;
                _dropSweeperTimer.Start();
                WorksheetDropTracker.Start();
            }
            catch (Exception ex)
            {
                Logger.LogException("AddIn.AutoOpen Exception", ex);
            }
        });
    }

    public void AutoClose()
    {
        if (IsSuppressedByManagerSession()) return;

        if (_isPrimaryInstance == false)
        {
            _isPrimaryInstance = null;
            return;
        }

        lock (_instanceLock)
        {
            if (_instanceMutex != null)
            {
                try { _instanceMutex.ReleaseMutex(); } catch { }
                _instanceMutex.Dispose();
                _instanceMutex = null;
            }
            _isPrimaryInstance = null;
        }

        AutoBugReporter.UninstallForExcelAddIn();
        WorksheetDropTracker.Stop();
        if (_dropSweeperTimer != null)
        {
            _dropSweeperTimer.Stop();
            _dropSweeperTimer.Dispose();
            _dropSweeperTimer = null;
        }
        UndoManager.Cleanup();

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                if (_connectionPoint != null && _cookie != 0)
                {
                    _connectionPoint.Unadvise(_cookie);
                    Marshal.ReleaseComObject(_connectionPoint);
                    _connectionPoint = null;
                    _cookie = 0;
                }
                _sink = null;

                dynamic app = ExcelDnaUtil.Application;
                if (app?.ActiveSheet != null)
                {
                    AnnotationManager.ClearAnnotationOverlays(app.ActiveSheet);
                }
            }
            catch { }
        });
    }

    public static void SyncSweeperCount(dynamic sheet)
    {
        try
        {
            _lastSheetName = (string)sheet.Name;
            _lastShapeCount = (int)sheet.Shapes.Count;
        }
        catch { }
    }

    private static void OnWorkbookOpenedOrActivated(object wb)
    {
        StyleManager.EnsurePhotoStyle(wb);
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            if (app?.ActiveSheet != null)
            {
                PhotoManager.SyncPlusButtons(app.ActiveSheet, fullSheetScan: true);
                SyncSweeperCount(app.ActiveSheet);
            }
        }
        catch { }
            try { if (RibbonController.IsDropPanelVisible) RibbonController.NotifySelectionChanged(PhotoManager.DescribeCurrentSelection()); } catch { }

    }

    /// <summary>
    /// Strips transient UI shapes ("+" buttons, legacy placeholders, annotation overlays) so they are never
    /// persisted, then rebuilds them once the save has completed without re-dirtying the workbook.
    /// </summary>
    private static void OnWorkbookBeforeSave(object wbObj, bool saveAsUI)
    {
        try { PhotoManager.StripTransientShapes(wbObj); }
        catch (Exception ex) { Logger.LogException("OnWorkbookBeforeSave strip", ex); }

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                bool wasSaved = false;
                try { wasSaved = (bool)((dynamic)wbObj).Saved; } catch { }

                dynamic app = ExcelDnaUtil.Application;
                dynamic? sheet = app?.ActiveSheet;
                if (sheet != null)
                {
                    PhotoManager.SyncPlusButtons(sheet, fullSheetScan: true);
                    if (RibbonController.IsAnnotationMode) AnnotationManager.EnableAnnotationOverlays(sheet);
                    SyncSweeperCount(sheet);
                }

                if (wasSaved)
                {
                    try { ((dynamic)wbObj).Saved = true; } catch { }
                }
            }
            catch (Exception ex) { Logger.LogException("OnWorkbookBeforeSave restore", ex); }
        });
    }

    private static void OnSheetActivated(object sh)
    {
        try
        {
            dynamic sheet = sh;
            StyleManager.EnsurePhotoStyle(sheet.Parent);
            PhotoManager.SyncPlusButtons(sheet, fullSheetScan: true);
            SyncSweeperCount(sheet);
        }
        catch { }
            try { if (RibbonController.IsDropPanelVisible) RibbonController.NotifySelectionChanged(PhotoManager.DescribeCurrentSelection()); } catch { }
    }

    private static bool _sweepQueued;
    private static long _lastAutoFitTick;
    private const long IdleAutoFitIntervalMs = 3000;

    /// <summary>Coalesces sweep requests and runs them as a macro (never inside the event/timer callback itself).</summary>
    private static void QueueSweep()
    {
        if (_sweepQueued) return;
        _sweepQueued = true;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            _sweepQueued = false;
            SweepSheetState();
        });
    }

    private static void OnDropSweeperTick(object? sender, EventArgs e) => QueueSweep();

    private static void OnSheetSelectionChange(object sh, object target)
    {
        QueueSweep();
            try { if (RibbonController.IsDropPanelVisible) RibbonController.NotifySelectionChanged(PhotoManager.DescribeCurrentSelection()); } catch { }
    }

    private static void SweepSheetState()
    {
        if (_sweeping || UndoManager.IsApplying) return; // re-entrancy protection (COM calls can pump messages)
        _sweeping = true;
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            if (app == null) return;

            // Excel busy / in cell- or formula-edit mode: touching the object model would throw.
            try { if (!(bool)app.Ready) return; } catch { return; }

            dynamic sheet = app.ActiveSheet;
            if (sheet == null) return;

            string currentSheetName = (string)sheet.Name;
            if (currentSheetName != _lastSheetName)
            {
                PhotoManager.SyncPlusButtons(sheet, fullSheetScan: true);
                SyncSweeperCount(sheet);
                return;
            }

            int currentShapeCount = (int)sheet.Shapes.Count;
            UndoEntry? dropEntry = null;

            if (currentShapeCount > _lastShapeCount && _lastShapeCount >= 0 && SettingsManager.AutoFitDroppedImages)
            {
                // Snapshot first: intercepting adds/deletes shapes.
                var newShapes = new List<dynamic>();
                for (int i = _lastShapeCount + 1; i <= currentShapeCount; i++)
                {
                    try
                    {
                        dynamic s = sheet.Shapes.Item(i);
                        string name = (string)s.Name;
                        if (PhotoManager.IsManagedPhotoName(name) ||
                            PhotoManager.IsTransientPlaceholderName(name) ||
                            name.StartsWith(PhotoManager.AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase) ||
                            name.StartsWith(PhotoManager.MetaPrefix, StringComparison.OrdinalIgnoreCase) ||
                            AnnotationManager.IsOverlayName(name) ||
                            name.StartsWith(AnnotationManager.ArrowPrefix, StringComparison.OrdinalIgnoreCase) ||
                            name.StartsWith(AnnotationManager.TextPrefix, StringComparison.OrdinalIgnoreCase))
                            continue;
                        if ((int)s.Type == 13) newShapes.Add(s); // msoPicture
                    }
                    catch { }
                }

                if (newShapes.Count > 0)
                {
                    dropEntry = UndoManager.CreateEntry(sheet, newShapes.Count == 1 ? "Drop Photo" : "Drop Photos");
                }

                var usedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // Shapes from this drop must survive each other's "replace existing photo" step.
                var protectedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var shape in newShapes)
                {
                    try { protectedNames.Add((string)shape.Name); } catch { }
                }

                // A multi-file drop lands every picture on one cell: place them one after another downward.
                dynamic? nextArea = null;
                foreach (var shape in newShapes)
                {
                    try
                    {
                        dynamic area = nextArea ?? shape.TopLeftCell.MergeArea;
                        InterceptDroppedImage(sheet, shape, area, usedPaths, protectedNames, dropEntry);

                        int nextRow = (int)area.Row + (int)area.Rows.Count;
                        nextArea = nextRow <= (int)sheet.Rows.Count
                            ? sheet.Cells.Item(nextRow, (int)area.Column).MergeArea
                            : null;
                    }
                    catch (Exception ex) { Logger.LogException("Drop placement", ex); }
                }

                if (newShapes.Count > 0 && RibbonController.IsAnnotationMode)
                    AnnotationManager.EnableAnnotationOverlays(sheet);
            }

            // If shapes were deleted (e.g. a photo), rescan the sheet so its "+" button returns;
            // otherwise only check the current selection (cheap) for newly styled cells.
            bool shapeDeleted = _lastShapeCount >= 0 && currentShapeCount < _lastShapeCount;
            PhotoManager.SyncPlusButtons(sheet, fullSheetScan: shapeDeleted);

            // Keep add-in photos fitted/centered after rows or columns are resized. Skipped while the mouse
            // button is held so we never fight the user mid-drag (resizing a row, moving a photo).
            // When nothing changed (same shape count) the full shape sweep is throttled to avoid a per-second COM walk.
            bool shapesChanged = currentShapeCount != _lastShapeCount || dropEntry != null;
            long nowTick = Environment.TickCount64;
            bool runAutoFit = shapesChanged || nowTick - _lastAutoFitTick >= IdleAutoFitIntervalMs;
            if (runAutoFit) _lastAutoFitTick = nowTick;
            if (runAutoFit && (GetAsyncKeyState(0x01) & 0x8000) == 0 && PhotoManager.AutoFitPhotosOnSheet(sheet) > 0
                && RibbonController.IsAnnotationMode)
            {
                AnnotationManager.EnableAnnotationOverlays(sheet);
            }

            SyncSweeperCount(sheet);

            if (dropEntry != null && dropEntry.HasChanges)
                UndoManager.Record(app, dropEntry);
        }
        catch (Exception ex)
        {
            // COM errors during edit mode etc. are expected; log only distinct non-COM failures.
            if (ex is not COMException && ex.Message != _lastSweepError)
            {
                _lastSweepError = ex.Message;
                Logger.LogException("SweepSheetState", ex);
            }
        }
        finally
        {
            _sweeping = false;
        }
    }

    /// <summary>Finds the original file of a just-dropped picture from an open Explorer window's selection.</summary>
    private static string? ResolveExplorerFile(dynamic droppedShape, HashSet<string> used)
    {
        object? shell = null;
        try
        {
            double sw = (double)droppedShape.Width, sh = (double)droppedShape.Height;
            if (sw <= 0 || sh <= 0) return null;
            double ratio = sw / sh;

            var type = Type.GetTypeFromProgID("Shell.Application");
            if (type == null) return null;
            shell = Activator.CreateInstance(type);
            dynamic windows = ((dynamic)shell!).Windows();

            var candidates = new List<string>();
            int wc = (int)windows.Count;
            for (int i = 0; i < wc; i++)
            {
                try
                {
                    dynamic win = windows.Item(i);
                    dynamic selected = win.Document.SelectedItems(); // throws for non-Explorer windows
                    int n = (int)selected.Count;
                    for (int j = 0; j < n; j++)
                    {
                        dynamic item = selected.Item(j);
                        if ((bool)item.IsFolder) continue;
                        string path = (string)item.Path;
                        if (ImageProcessor.IsSupportedImage(path) && File.Exists(path) && !candidates.Contains(path))
                            candidates.Add(path);
                    }
                }
                catch { }
            }

            // Match by aspect ratio (raw or EXIF-rotated) so a stale Explorer selection is not misapplied.
            foreach (var path in candidates)
            {
                if (used.Contains(path)) continue;
                foreach (bool orient in new[] { true, false })
                {
                    var (w, h) = ImageProcessor.GetImageSize(path, orient);
                    if (w > 0 && h > 0 && Math.Abs((w / h) / ratio - 1.0) < 0.02)
                        return path;
                }
            }
        }
        catch { }
        finally
        {
            try { if (shell != null) Marshal.FinalReleaseComObject(shell); } catch { }
        }
        return null;
    }

    [DllImport("user32.dll")]
    private static extern short GetAsyncKeyState(int vKey);

    private static void InterceptDroppedImage(dynamic ws, dynamic droppedShape, dynamic targetArea,
        HashSet<string> usedPaths, ISet<string> protectedNames, UndoEntry? undoEntry = null)
    {
        string tempPath = Path.Combine(Path.GetTempPath(), $"DroppedImg_{DateTime.Now.Ticks}.jpg");
        try
        {
            // 1. Preferred: insert from the original file so EXIF timestamp + GPS are preserved.
            string? original = ResolveExplorerFile(droppedShape, usedPaths);
            if (original != null && PhotoManager.InsertPhotoIntoArea(targetArea, original, protectedNames, undoEntry))
            {
                usedPaths.Add(original!);
                droppedShape.Delete();
                return;
            }

            // 2. Fallback (e.g. dragged from a browser): round-trip through the clipboard.
            droppedShape.Copy();
            bool copySuccess = false;
            for (int i = 0; i < 5; i++)
            {
                if (System.Windows.Forms.Clipboard.ContainsImage())
                {
                    using (System.Drawing.Image? img = System.Windows.Forms.Clipboard.GetImage())
                    {
                        if (img != null)
                        {
                            img.Save(tempPath, System.Drawing.Imaging.ImageFormat.Jpeg);
                            copySuccess = true;
                        }
                    }
                    break;
                }
                Thread.Sleep(50);
            }

            if (copySuccess && PhotoManager.InsertPhotoIntoArea(targetArea, tempPath, protectedNames, undoEntry))
            {
                droppedShape.Delete();
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("InterceptDroppedImage Exception", ex);
        }
        finally
        {
            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
        }
    }
}
