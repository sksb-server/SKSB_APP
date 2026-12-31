namespace SKSB_App.ReportGenerator;

using SKSB_App.Core.Localization;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using ExcelDna.Integration;
using SKSB_App.Core.Bootstrap.Storage;

// Photo manager

public static class PhotoManager
{
    public const string MetaPrefix = "PHOTO_META_";
    public const string ButtonPrefix = "PHOTO_BTN_";
    /// <summary>Marks pictures/groups inserted by this add-in; only these are auto-fitted to their cell.</summary>
    public const string PhotoImgPrefix = "PHOTO_IMG_";
    /// <summary>
    /// Prefix for newly inserted photos: PI_&lt;7hex&gt; = 10 chars, so the legacy iJob overlay name
    /// ANNOTATION_OVERLAY_ (19) + 10 = 29 chars stays within Application.Caller's 30-char limit.
    /// </summary>
    public const string ShortPhotoImgPrefix = "PI_";
    /// <summary>Empty-slot placeholder shapes created by the legacy iJob_Report_Generator add-in.</summary>
    public const string LegacyPlaceholderPrefix = "PH_EMPTY_SLOT_";
    /// <summary>"+ Click to upload another" button docked under Photo 1 in a DetailPhoto slot.</summary>
    public const string AddAnotherButtonPrefix = "BTN_ADD_ANOTHER_";
    private const int MaxSelectionCells = 500;

    private static string ImageFilter => Loc.T("report.photo.imageFilter") + " (*.jpg;*.jpeg;*.png;*.bmp;*.webp)|*.jpg;*.jpeg;*.png;*.bmp;*.webp";
    private const string TemplateResourceName = "SKSB_App.ReportGenerator.Templates.iJob_Report_Template.xltx";

    public static bool IsManagedPhotoName(string name) =>
        name.StartsWith(ShortPhotoImgPrefix, StringComparison.OrdinalIgnoreCase) ||
        name.StartsWith(PhotoImgPrefix, StringComparison.OrdinalIgnoreCase);

    public static bool IsTransientPlaceholderName(string name) =>
        name.StartsWith(ButtonPrefix, StringComparison.OrdinalIgnoreCase) ||
        name.StartsWith(LegacyPlaceholderPrefix, StringComparison.OrdinalIgnoreCase);

    /// <summary>Macro bound to every "+" button: inserts a photo into the button's cell / merge area.</summary>
    [ExcelCommand(Name = "OnPhotoButtonClicked")]
    public static void OnPhotoButtonClicked()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            string callerName = app.Caller as string ?? string.Empty;
            Logger.Log($"[PhotoManager] OnPhotoButtonClicked caller='{callerName}'");
            dynamic ws = app.ActiveSheet;
            if (ws == null || string.IsNullOrEmpty(callerName)) return;

            // Find the clicked button. Direct Item(name) lookup has been seen to fail here, so scan by name,
            // on the active sheet first and then the rest of the workbook.
            dynamic? btnShape = FindShapeByName(ws, callerName);
            if (btnShape == null)
            {
                try
                {
                    dynamic? parentWb = ws!.Parent;
                    dynamic sheets = parentWb!.Worksheets;
                    int n = (int)sheets.Count;
                    for (int i = 1; i <= n && btnShape == null; i++)
                    {
                        dynamic other = sheets.Item(i);
                        btnShape = FindShapeByName(other, callerName);
                        if (btnShape != null) ws = other;
                    }
                }
                catch { }
            }

            dynamic? targetArea = null;
            if (btnShape != null)
            {
                try { targetArea = btnShape.TopLeftCell.MergeArea; } catch (Exception ex) { Logger.LogException("OnPhotoButtonClicked: TopLeftCell", ex); }
            }
            else
            {
                Logger.Log($"[PhotoManager] Button '{callerName}' not found by name; falling back to selection.");
            }

            if (targetArea == null)
            {
                // Fallback: the clicked button is selected, else use the active cell.
                try { targetArea = app.Selection.ShapeRange.Item(1).TopLeftCell.MergeArea; } catch { }
                if (targetArea == null)
                {
                    try { targetArea = app.ActiveCell.MergeArea; } catch { }
                }
                if (targetArea == null) return;
            }

            using var fd = new OpenFileDialog
            {
                Title = Loc.T("report.photo.selectOne"),
                Filter = ImageFilter,
                Multiselect = false
            };
            if (fd.ShowDialog() != DialogResult.OK || !SafeExists(fd.FileName)) return;

            UndoEntry entry = UndoManager.CreateEntry(ws, Loc.T("report.photo.undo.insert"));
            if (InsertPhotoIntoArea(targetArea, fd.FileName, undoEntry: entry))
            {
                try { if (btnShape != null) btnShape.Delete(); } catch { } // normally already removed by InsertPhotoIntoArea
                RefreshOverlaysIfNeeded(ws);
                AddIn.SyncSweeperCount(ws);
                UndoManager.Record(app, entry);
            }
            else
            {
                MessageBox.Show(Loc.T("report.photo.insertFailed"), Loc.T("report.photo.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("OnPhotoButtonClicked Error", ex);
        }
    }

    /// <summary>
    /// Macro bound to every "+ Click to upload another" button in a DetailPhoto slot: moves Photo 1 into the
    /// top half and inserts Photo 2 into the bottom half.
    /// </summary>
    [ExcelCommand(Name = "OnUploadAnotherClicked")]
    public static void OnUploadAnotherClicked()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            string callerName = app.Caller as string ?? string.Empty;
            Logger.Log($"[PhotoManager] OnUploadAnotherClicked caller='{callerName}'");
            dynamic ws = app.ActiveSheet;
            if (ws == null || string.IsNullOrEmpty(callerName)) return;

            dynamic? btnShape = FindShapeByName(ws, callerName);
            if (btnShape == null)
            {
                try
                {
                    dynamic? parentWb = ws!.Parent;
                    dynamic sheets = parentWb!.Worksheets;
                    int n = (int)sheets.Count;
                    for (int i = 1; i <= n && btnShape == null; i++)
                    {
                        dynamic other = sheets.Item(i);
                        btnShape = FindShapeByName(other, callerName);
                        if (btnShape != null) ws = other;
                    }
                }
                catch { }
            }

            dynamic? targetArea = null;
            if (btnShape != null)
            {
                try { targetArea = btnShape.TopLeftCell.MergeArea; } catch (Exception ex) { Logger.LogException("OnUploadAnotherClicked: TopLeftCell", ex); }
            }
            else
            {
                Logger.Log($"[PhotoManager] Button '{callerName}' not found by name; falling back to selection.");
            }

            if (targetArea == null)
            {
                try { targetArea = app.Selection.ShapeRange.Item(1).TopLeftCell.MergeArea; } catch { }
                if (targetArea == null)
                {
                    try { targetArea = app.ActiveCell.MergeArea; } catch { }
                }
                if (targetArea == null) return;
            }

            using var fd = new OpenFileDialog
            {
                Title = Loc.T("report.photo.selectDetail"),
                Filter = ImageFilter,
                Multiselect = false
            };
            // Cancelled: keep the button so the user can try again later.
            if (fd.ShowDialog() != DialogResult.OK || !SafeExists(fd.FileName)) return;

            try { if (btnShape != null) btnShape.Delete(); } catch { }

            dynamic sheet = targetArea.Parent;
            ws = sheet;
            double aL = (double)targetArea.Left, aT = (double)targetArea.Top;
            double aW = (double)targetArea.Width, aH = (double)targetArea.Height;
            double padX = 8.0;
            double slotW = Math.Max(1.0, aW - padX * 2.0);
            double slotH = Math.Max(1.0, (aH / 2.0) - 8.0);
            var rects = new List<(double L, double T, double R, double B)> { (aL, aT, aL + aW, aT + aH) };

            // Remove any stray add-another buttons / overlays in this slot; overlays are rebuilt below.
            for (int i = (int)ws.Shapes.Count; i >= 1; i--)
            {
                try
                {
                    dynamic s = ws.Shapes.Item(i);
                    string name = (string)s.Name;
                    if ((AnnotationManager.IsOverlayName(name) ||
                         name.StartsWith(AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase)) &&
                        CenterInRects(s, rects))
                        s.Delete();
                }
                catch { }
            }

            UndoEntry entry = UndoManager.CreateEntry(ws, Loc.T("report.photo.undo.insertDetail"));

            // Photo 1 -> top half.
            dynamic? photo1 = null;
            for (int i = (int)ws.Shapes.Count; i >= 1 && photo1 == null; i--)
            {
                try
                {
                    dynamic s = ws.Shapes.Item(i);
                    if (IsPhotoShape(s) && CenterInRects(s, rects)) photo1 = s;
                }
                catch { }
            }
            if (photo1 != null)
            {
                string p1Name = string.Empty;
                try { p1Name = (string)photo1.Name; } catch { }
                (double L, double T, double W, double H)? oldBounds = TryGetPictureBounds(photo1);
                try
                {
                    if (FitShapeToSlot(photo1, aL + padX, aT + 4.0, slotW, slotH) && !string.IsNullOrEmpty(p1Name) && oldBounds.HasValue)
                    {
                        dynamic? refitted = FindShapeByName(ws, p1Name);
                        (double L, double T, double W, double H)? newBounds = (object?)refitted != null ? TryGetPictureBounds(refitted!) : null;
                        if (newBounds.HasValue)
                        {
                            entry.MovedPhotos.Add(new PhotoMove
                            {
                                ShapeName = p1Name,
                                OldL = oldBounds.Value.L,
                                OldT = oldBounds.Value.T,
                                OldW = oldBounds.Value.W,
                                OldH = oldBounds.Value.H,
                                NewL = newBounds.Value.L,
                                NewT = newBounds.Value.T,
                                NewW = newBounds.Value.W,
                                NewH = newBounds.Value.H
                            });
                        }
                    }
                }
                catch (Exception ex) { Logger.LogException("OnUploadAnotherClicked: refit Photo 1", ex); }
            }

            // Photo 2 -> bottom half.
            InsertFittedPhotoWithBadge(ws, fd.FileName, aL + padX, aT + (aH / 2.0) + 4.0, slotW, slotH, out PhotoSnapshot? addedPhoto2);
            if (addedPhoto2 != null) entry.AddedPhotos.Add(addedPhoto2);

            RefreshOverlaysIfNeeded(ws);
            AddIn.SyncSweeperCount(ws);
            UndoManager.Record(app, entry);
        }
        catch (Exception ex)
        {
            Logger.LogException("OnUploadAnotherClicked Error", ex);
            MessageBox.Show(Loc.T("report.photo.detailFailed"), Loc.T("report.photo.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    /// <summary>Exact name match preferred; falls back to prefix match because Application.Caller truncates to 30 chars.</summary>
    private static dynamic? FindShapeByName(dynamic ws, string name)
    {
        try
        {
            dynamic? prefixMatch = null;
            int count = (int)ws.Shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic s = ws.Shapes.Item(i);
                string sName = (string)s.Name;
                if (sName.Equals(name, StringComparison.OrdinalIgnoreCase)) return s;
                if (prefixMatch == null && sName.StartsWith(name, StringComparison.OrdinalIgnoreCase)) prefixMatch = s;
            }
            return prefixMatch;
        }
        catch (Exception ex) { Logger.LogException("FindShapeByName", ex); }
        return null;
    }

    // ------------------------------------------------------------ Insert entry points

    /// <summary>Ribbon "Insert Photo": file dialog, then insert into the current selection.</summary>
    public static void PromptAndInsertPhotos()
    {
        try
        {
            using var fd = new OpenFileDialog
            {
                Title = Loc.T("report.photo.selectMany"),
                Filter = ImageFilter,
                Multiselect = true
            };
            if (fd.ShowDialog() != DialogResult.OK || fd.FileNames.Length == 0) return;
            InsertPhotosIntoSelection(fd.FileNames);
        }
        catch (Exception ex)
        {
            Logger.LogException("PromptAndInsertPhotos Error", ex);
        }
    }

    /// <summary>
    /// Multiple selected areas: one photo per area. A single area: first photo there, the rest step down
    /// row-by-row (by the area's height).
    /// </summary>
    public static void InsertPhotosIntoSelection(IEnumerable<string> files) => InsertPhotos(files, null);

    /// <summary>Same as <see cref="InsertPhotosIntoSelection"/> but returns the file paths that were inserted successfully.</summary>
    public static List<string> InsertPhotosIntoSelectionWithResult(IEnumerable<string> files) => InsertPhotos(files, null);

    /// <summary>Inserts starting at an explicit target area (e.g. a drop location), stepping down for extra photos.</summary>
    public static void InsertPhotosAtArea(dynamic targetArea, IEnumerable<string> files) => InsertPhotos(files, targetArea);

    private static List<string> InsertPhotos(IEnumerable<string> files, dynamic? explicitArea)
    {
        var valid = files.Where(f => ImageProcessor.IsSupportedImage(f) && SafeExists(f)).ToList();
        var succeeded = new List<string>();
        if (valid.Count == 0) return succeeded;

        var failures = new List<string>();
        dynamic? app = null;
        dynamic? ws = null;
        UndoEntry? entry = null;
        try
        {
            app = ExcelDnaUtil.Application;
            var areas = explicitArea != null ? new List<dynamic> { explicitArea } : GetSelectedMergeAreas(app);
            if (areas.Count == 0) return succeeded;
            ws = areas[0].Parent;
            entry = UndoManager.CreateEntry(ws, valid.Count == 1 ? Loc.T("report.photo.undo.insert") : Loc.T("report.photo.undo.insertMany"));

            if (areas.Count > 1)
            {
                for (int i = 0; i < valid.Count && i < areas.Count; i++)
                    if (InsertPhotoIntoArea(areas[i], valid[i], undoEntry: entry)) succeeded.Add(valid[i]); else failures.Add(Path.GetFileName(valid[i]));
            }
            else
            {
                dynamic area = areas[0];
                int maxRow = (int)ws.Rows.Count;
                for (int i = 0; i < valid.Count; i++)
                {
                    if (InsertPhotoIntoArea(area, valid[i], undoEntry: entry)) succeeded.Add(valid[i]); else failures.Add(Path.GetFileName(valid[i]));

                    int nextRow = (int)area.Row + (int)area.Rows.Count;
                    if (i + 1 < valid.Count)
                    {
                        if (nextRow > maxRow)
                        {
                            failures.AddRange(valid.Skip(i + 1).Select(Path.GetFileName)!);
                            break;
                        }
                        area = ws.Cells.Item(nextRow, (int)area.Column).MergeArea;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("InsertPhotosIntoSelection Error", ex);
            failures.Add(ex.Message);
        }
        finally
        {
            if (ws != null)
            {
                RefreshOverlaysIfNeeded(ws);
                AddIn.SyncSweeperCount(ws);
                if (entry != null && entry.HasChanges && (object?)app != null)
                    UndoManager.Record(app, entry);
            }
        }

        if (failures.Count > 0)
            MessageBox.Show(Loc.T("report.photo.someFailed", string.Join("\n", failures.Take(10))),
                Loc.T("report.photo.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        return succeeded;
    }

    /// <summary>Bulk fill: inserts files in order into empty "Photo"-styled cells of the active sheet (top-to-bottom, left-to-right).</summary>
    public static List<string> InsertPhotosIntoEmptyPhotoCells(IEnumerable<string> files)
    {
        var succeeded = new List<string>();
        var valid = files.Where(f => ImageProcessor.IsSupportedImage(f) && SafeExists(f)).ToList();
        if (valid.Count == 0) return succeeded;

        var failures = new List<string>();
        dynamic? app = null;
        dynamic? ws = null;
        UndoEntry? entry = null;
        try
        {
            app = ExcelDnaUtil.Application;
            ws = app.ActiveSheet;
            if (ws == null) return succeeded;
            entry = UndoManager.CreateEntry(ws, valid.Count == 1 ? Loc.T("report.photo.undo.insert") : Loc.T("report.photo.undo.bulkInsert"));

            var photos = new List<(double Cx, double Cy)>();
            int shapeCount = (int)ws.Shapes.Count;
            for (int i = 1; i <= shapeCount; i++)
            {
                dynamic s = ws.Shapes.Item(i);
                string name = (string)s.Name;
                if (AnnotationManager.IsOverlayName(name) ||
                    IsTransientPlaceholderName(name) ||
                    name.StartsWith(AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!IsPhotoShape(s)) continue;
                photos.Add(((double)s.Left + (double)s.Width / 2.0, (double)s.Top + (double)s.Height / 2.0));
            }

            var emptyAreas = new List<dynamic>();
            dynamic? used = ws.UsedRange;
            long cellCount = 0;
            try { if (used != null) cellCount = (long)used!.CountLarge; } catch { }
            if (used != null && cellCount > 0 && cellCount <= 5000)
            {
                var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (dynamic cell in used!)
                {
                    dynamic area = cell.MergeArea;
                    string addr = (string)area.Address;
                    if (!visited.Add(addr)) continue;
                    dynamic firstCell = area.Cells.Item(1, 1);
                    if (!IsPhotoStyledCell(firstCell)) continue;
                    if (SnapshotPhotoCount(photos, area) == 0) emptyAreas.Add(area);
                }
            }

            emptyAreas = emptyAreas.OrderBy(a => (int)a.Row).ThenBy(a => (int)a.Column).ToList();

            if (emptyAreas.Count == 0)
            {
                MessageBox.Show(Loc.T("report.photo.noEmptyCells"), Loc.T("report.photo.bulkTitle"),
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return succeeded;
            }

            int n = Math.Min(valid.Count, emptyAreas.Count);
            for (int i = 0; i < n; i++)
            {
                if (InsertPhotoIntoArea(emptyAreas[i], valid[i], undoEntry: entry)) succeeded.Add(valid[i]);
                else failures.Add(Path.GetFileName(valid[i]));
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("InsertPhotosIntoEmptyPhotoCells Error", ex);
            failures.Add(ex.Message);
        }
        finally
        {
            if (ws != null)
            {
                RefreshOverlaysIfNeeded(ws);
                AddIn.SyncSweeperCount(ws);
                if (entry != null && entry.HasChanges && (object?)app != null)
                    UndoManager.Record(app, entry);
            }
        }

        if (failures.Count > 0)
            MessageBox.Show(Loc.T("report.photo.someFailed", string.Join("\n", failures.Take(10))),
                Loc.T("report.photo.msgTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        return succeeded;
    }

    /// <summary>Short description of where an insert would land, for the staging tray's target label.</summary>
    public static string DescribeCurrentSelection()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!(bool)app.Ready) return Loc.T("report.photo.target.busy");
            var areas = GetSelectedMergeAreas(app);
            if (areas.Count == 0) return Loc.T("report.photo.target.none");
            string sheetName = (string)areas[0].Parent.Name;
            if (areas.Count == 1)
            {
                string addr = ((string)areas[0].Address).Replace("$", string.Empty);
                return Loc.T("report.photo.target.cell", sheetName, addr);
            }
            return Loc.T("report.photo.target.cells", areas.Count, sheetName);
        }
        catch { return Loc.T("report.photo.target.busy"); }
    }
    /// <summary>Fits and centers one photo into a cell / merge area. Never throws.</summary>
    public static bool InsertPhotoIntoArea(dynamic targetArea, string filePath, ISet<string>? protectedNames = null, UndoEntry? undoEntry = null)
    {
        try
        {
            if (!SafeExists(filePath)) return false;
            try { if (Convert.ToInt64((object)targetArea.CountLarge) == 1) targetArea = targetArea.MergeArea; } catch { }
            dynamic ws = targetArea.Parent;

            double aL = (double)targetArea.Left, aT = (double)targetArea.Top;
            double aW = (double)targetArea.Width, aH = (double)targetArea.Height;

            bool isDetail = false;
            try { isDetail = IsDetailPhotoStyledCell(targetArea.Cells.Item(1, 1)); } catch { }

            ClearPlaceholderInCell(ws, targetArea);

            // Replace, never stack: remove any photo (plus decor, overlays, add-another buttons) already in this
            // cell (protectedNames = freshly dropped shapes).
            try
            {
                DeletePhotosInRects(ws, new List<(double L, double T, double R, double B)> { (aL, aT, aL + aW, aT + aH) }, protectedNames, undoEntry?.RemovedPhotos);
            }
            catch (Exception ex) { Logger.LogException("Replace existing photo", ex); }

            if (!isDetail)
            {
                var slot = ComputeSlot(aL, aT, aW, aH);
                InsertFittedPhotoWithBadge(ws, filePath, slot.L, slot.T, slot.W, slot.H, out PhotoSnapshot? addedSnap);
                if (addedSnap != null && undoEntry != null) undoEntry.AddedPhotos.Add(addedSnap);
                return true;
            }

            // DetailPhoto (legacy iJob layout): Photo 1 + "upload another" button, centred as one block.
            double padX = 8.0;
            double availableW = Math.Max(1.0, aW - padX * 2.0);
            double btnH = 24.0;
            double spacing = 8.0;
            double maxPhotoH = Math.Max(16.0, (aH * 0.65) - 10.0);

            var (imgW, imgH) = ImageProcessor.GetImageSize(filePath, applyOrientation: true);
            double ar = imgW > 0 && imgH > 0 ? imgW / imgH : 4.0 / 3.0;

            double renderedW = availableW;
            double renderedH = renderedW / ar;
            if (renderedH > maxPhotoH)
            {
                renderedH = maxPhotoH;
                renderedW = renderedH * ar;
            }
            renderedW = Math.Max(1.0, Math.Min(availableW, renderedW));
            renderedH = Math.Max(1.0, Math.Min(maxPhotoH, renderedH));

            double totalCompositeH = renderedH + spacing + btnH;
            double startY = aT + Math.Max(6.0, (aH - totalCompositeH) / 2.0);

            (double L, double T, double W, double H) placed = InsertFittedPhotoWithBadge(ws, filePath, aL + padX, startY, availableW, renderedH, out PhotoSnapshot? addedDetailSnap);
            if (addedDetailSnap != null && undoEntry != null) undoEntry.AddedPhotos.Add(addedDetailSnap);
            SpawnAddAnotherButton(ws, targetArea, placed.T + placed.H);
            return true;
        }
        catch (Exception ex)
        {
            Logger.LogException("InsertPhotoIntoArea Error", ex);
            return false;
        }
    }

    private static bool SafeExists(string path)
    {
        try { return File.Exists(path); } catch { return false; }
    }

    private static void RefreshOverlaysIfNeeded(dynamic ws)
    {
        try { if (RibbonController.IsAnnotationMode) AnnotationManager.EnableAnnotationOverlays(ws); } catch { }
    }

    // ------------------------------------------------------------ Selection helpers

    /// <summary>Distinct merge areas covered by the current selection (falls back to the active cell).</summary>
    public static List<dynamic> GetSelectedMergeAreas(dynamic app)
    {
        var result = new List<dynamic>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            dynamic? rng = null;
            try
            {
                dynamic? sel = app.Selection;
                if (sel != null && (int)sel!.Areas.Count >= 1) rng = sel;
            }
            catch { }
            rng ??= app.ActiveCell;
            if (rng == null) return result;

            int budget = MaxSelectionCells;
            int areaCount = (int)rng.Areas.Count;
            for (int a = 1; a <= areaCount && budget > 0; a++)
            {
                dynamic area = rng.Areas.Item(a);
                long n = Convert.ToInt64((object)area.CountLarge);
                for (long c = 1; c <= n && budget > 0; c++, budget--)
                {
                    dynamic merge = area.Cells.Item((int)c).MergeArea;
                    if (seen.Add((string)merge.Address)) result.Add(merge);
                }
            }
        }
        catch (Exception ex) { Logger.LogException("GetSelectedMergeAreas", ex); }
        return result;
    }

    /// <summary>Bounding rectangles (points) of each selected area, used to decide which shapes sit in the selection.</summary>
    public static List<(double L, double T, double R, double B)> GetSelectedRects(dynamic app)
    {
        var rects = new List<(double, double, double, double)>();
        try
        {
            dynamic? rng = null;
            try
            {
                dynamic? sel = app.Selection;
                if (sel != null && (int)sel!.Areas.Count >= 1) rng = sel;
            }
            catch { }
            if (rng == null)
            {
                try { rng = app.ActiveCell.MergeArea; } catch { rng = app.ActiveCell; }
            }
            if (rng == null) return rects;

            int areaCount = (int)rng.Areas.Count;
            for (int a = 1; a <= areaCount; a++)
            {
                dynamic area = rng.Areas.Item(a);
                try { if (Convert.ToInt64((object)area.CountLarge) == 1) area = area.MergeArea; } catch { }
                double l = (double)area.Left, t = (double)area.Top;
                rects.Add((l, t, l + (double)area.Width, t + (double)area.Height));
            }
        }
        catch (Exception ex) { Logger.LogException("GetSelectedRects", ex); }
        return rects;
    }

    public static bool CenterInRects(dynamic shape, List<(double L, double T, double R, double B)> rects)
    {
        try
        {
            double cx = (double)shape.Left + (double)shape.Width / 2.0;
            double cy = (double)shape.Top + (double)shape.Height / 2.0;
            foreach (var r in rects)
                if (cx >= r.L && cx <= r.R && cy >= r.T && cy <= r.B) return true;
        }
        catch { }
        return false;
    }

    /// <summary>True for a picture, or a group that contains a picture.</summary>
    public static bool IsPhotoShape(dynamic s)
    {
        try
        {
            int type = (int)s.Type;
            if (type == 13 || type == 11) return true;
            if (type == 6)
            {
                dynamic items = s.GroupItems;
                int n = (int)items.Count;
                for (int i = 1; i <= n; i++)
                {
                    try
                    {
                        int ct = (int)items.Item(i).Type;
                        if (ct == 13 || ct == 11) return true;
                    }
                    catch { }
                }
            }
        }
        catch { }
        return false;
    }

    // ------------------------------------------------------------ Auto-fit

    private const double FitTolerance = 1.5;
    private const double FitMargin = 4.0;

    /// <summary>
    /// Re-fits/re-centers every add-in-inserted photo (name prefix PHOTO_IMG_) to its TopLeftCell.MergeArea when
    /// it has drifted more than 2pt, e.g. after rows/columns were resized. Returns the number of photos adjusted.
    /// Pictures not inserted by this add-in are never touched.
    /// </summary>
    public static int AutoFitPhotosOnSheet(dynamic ws)
    {
        int adjusted = 0;
        dynamic? app = null;
        bool prevScreen = true, prevEvents = true, frozen = false;
        try
        {
            int count = (int)ws.Shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                try
                {
                    dynamic s = ws.Shapes.Item(i);
                    if (!IsManagedPhotoName((string)s.Name)) continue;
                    dynamic area = ResolveOwnerArea(ws, s);
                    // DetailPhoto slots (1 photo + button, or 2 stacked photos) have their own layout: never re-fit.
                    if (IsDetailPhotoStyledCell(area.Cells.Item(1, 1))) continue;
                    if (!frozen)
                    {
                        // Freeze lazily: idle sweeps that fit nothing never touch app state.
                        try
                        {
                            app = ws.Application;
                            prevScreen = (bool)app.ScreenUpdating; prevEvents = (bool)app.EnableEvents;
                            app.ScreenUpdating = false; app.EnableEvents = false;
                            frozen = true;
                        }
                        catch { }
                    }
                    if (FitShapeToArea(s, area)) adjusted++;
                }
                catch (System.Runtime.InteropServices.COMException) { }
            }
        }
        catch (System.Runtime.InteropServices.COMException) { }
        catch (Exception ex) { Logger.LogException("AutoFitPhotosOnSheet", ex); }
        finally
        {
            if (frozen && app != null)
            {
                try { app.EnableEvents = prevEvents; } catch { }
                try { app.ScreenUpdating = prevScreen; } catch { }
            }
        }
        return adjusted;
    }

    private static double StoredAspect(dynamic pic, double fallbackW, double fallbackH)
    {
        try
        {
            string alt = (string)pic.AlternativeText ?? string.Empty;
            var m = System.Text.RegularExpressions.Regex.Match(alt, @"aspect=([0-9]+(?:\.[0-9]+)?)");
            if (m.Success && double.TryParse(m.Groups[1].Value, System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out double ar) && ar > 0.01)
                return ar;
        }
        catch { }
        return fallbackH > 0 ? fallbackW / fallbackH : 1.0;
    }

    private static (double L, double T, double W, double H) ComputeFit(double ar, double slotL, double slotT, double slotW, double slotH)
    {
        double w = Math.Min(slotW, slotH * ar);
        double h = w / ar;
        w = Math.Max(1.0, Math.Min(slotW, w));
        h = Math.Max(1.0, Math.Min(slotH, h));
        return (slotL + (slotW - w) / 2.0, slotT + (slotH - h) / 2.0, w, h);
    }

    private static (double L, double T, double W, double H) ComputeSlot(double aL, double aT, double aW, double aH)
    {
        double margin = Math.Max(0.0, Math.Min(FitMargin, (Math.Min(aW, aH) - 4.0) / 2.0));
        return (aL + margin, aT + margin, Math.Max(1.0, aW - 2.0 * margin), Math.Max(1.0, aH - 2.0 * margin));
    }

    private static dynamic ResolveOwnerArea(dynamic ws, dynamic s)
    {
        dynamic tlCell = s.TopLeftCell;
        dynamic tlArea = tlCell.MergeArea;
        double cx, cy;
        double picL = 0, picT = 0, picW = 0, picH = 0;
        int type = 0;
        try { type = (int)s.Type; } catch { }
        bool found = false;
        cx = 0; cy = 0;
        if (type == 6)
        {
            try
            {
                dynamic items = s.GroupItems;
                int n = (int)items.Count;
                for (int i = 1; i <= n; i++)
                {
                    dynamic gi = items.Item(i);
                    int t = (int)gi.Type;
                    if (t == 13 || t == 11)
                    {
                        picL = (double)gi.Left; picT = (double)gi.Top;
                        picW = (double)gi.Width; picH = (double)gi.Height;
                        cx = picL + picW / 2.0;
                        cy = picT + picH / 2.0;
                        found = true;
                        break;
                    }
                }
            }
            catch { }
        }
        if (!found)
        {
            picL = (double)s.Left; picT = (double)s.Top;
            picW = (double)s.Width; picH = (double)s.Height;
            cx = picL + picW / 2.0;
            cy = picT + picH / 2.0;
        }
        try
        {
            double l = (double)tlArea.Left, t = (double)tlArea.Top;
            double tlW = (double)tlArea.Width, tlH = (double)tlArea.Height;
            bool xIn = cx >= l && cx <= l + tlW;
            bool yIn = cy >= t && cy <= t + tlH;
            bool xShrunk = picL >= l - 1.0 && picL <= l + FitMargin + 2.0 && picW > tlW;
            bool yShrunk = picT >= t - 1.0 && picT <= t + FitMargin + 2.0 && picH > tlH;
            if ((xIn || xShrunk) && (yIn || yShrunk))
                return tlArea;

            int r = (int)tlCell.Row, c = (int)tlCell.Column;
            dynamic br = s.BottomRightCell;
            int rMax = Math.Max(r, (int)br.Row), cMax = Math.Max(c, (int)br.Column);
            while (r < rMax && (double)ws.Rows.Item(r).Top + (double)ws.Rows.Item(r).Height < cy) r++;
            while (c < cMax && (double)ws.Columns.Item(c).Left + (double)ws.Columns.Item(c).Width < cx) c++;
            return ws.Cells.Item(r, c).MergeArea;
        }
        catch { return tlArea; }
    }

    private static bool Within(double a, double b) => Math.Abs(a - b) <= FitTolerance;

    private static void SetPictureBounds(dynamic pic, (double L, double T, double W, double H) f)
    {
        pic.LockAspectRatio = 0;
        pic.Width = (float)f.W;
        pic.Height = (float)f.H;
        pic.LockAspectRatio = -1;
        pic.Left = (float)f.L;
        pic.Top = (float)f.T;
        pic.Placement = 2;
    }

    /// <summary>
    /// Lays the photo (and badge/annotations when grouped) out exactly as a fresh insert at the area's current size.
    /// Returns false when nothing needed changing.
    /// </summary>
    private static bool FitShapeToArea(dynamic s, dynamic area)
    {
        double aL = (double)area.Left, aT = (double)area.Top, aW = (double)area.Width, aH = (double)area.Height;
        if (aW < 4.0 || aH < 4.0) return false; // hidden / collapsed row or column
        var (slotL, slotT, slotW, slotH) = ComputeSlot(aL, aT, aW, aH);
        return FitShapeToSlot(s, slotL, slotT, slotW, slotH);
    }

    /// <summary>
    /// Fits a standalone picture, or a group (photo + badge + annotations), into an explicit slot keeping the
    /// stored aspect ratio. Returns false when nothing needed changing.
    /// </summary>
    private static bool FitShapeToSlot(dynamic s, double slotL, double slotT, double slotW, double slotH)
    {
        int type = 0;
        try { type = (int)s.Type; } catch { }

        // ---- Case A: standalone picture
        if (type != 6)
        {
            double curW = Math.Max(1.0, (double)s.Width), curH = Math.Max(1.0, (double)s.Height);
            double storedAr = StoredAspect(s, curW, curH);
            var fit = ComputeFit(storedAr,slotL, slotT, slotW, slotH);
            if (Within(fit.W, curW) && Within(fit.H, curH) && Within(fit.L, (double)s.Left) && Within(fit.T, (double)s.Top))
                return false;
            SetPictureBounds(s, fit);
            return true;
        }

        // ---- Case B: group (photo + badge + optional annotations)
        dynamic items = s.GroupItems;
        int n = (int)items.Count;
        var childNames = new List<string>();
        string? metaName = null;
        var annotationNames = new List<string>();
        int picIndex = 0;
        for (int i = 1; i <= n; i++)
        {
            dynamic c = items.Item(i);
            string cName = (string)c.Name;
            childNames.Add(cName);
            if (cName.StartsWith(MetaPrefix, StringComparison.OrdinalIgnoreCase)) metaName = cName;
            else if (cName.StartsWith(AnnotationManager.ArrowPrefix, StringComparison.OrdinalIgnoreCase) ||
                     cName.StartsWith(AnnotationManager.TextPrefix, StringComparison.OrdinalIgnoreCase)) annotationNames.Add(cName);
            else if (picIndex == 0)
            {
                int ct = 0;
                try { ct = (int)c.Type; } catch { }
                if (ct == 13 || ct == 11) picIndex = i;
            }
        }
        if (picIndex == 0) return false;

        // Decide from the PICTURE's bounds: a group's own bounds also include annotation tails, which would
        // otherwise never match and trigger a re-layout on every tick.
        dynamic picChild = items.Item(picIndex);
        double oldPicL = (double)picChild.Left, oldPicT = (double)picChild.Top;
        double oldPicW = Math.Max(1.0, (double)picChild.Width), oldPicH = Math.Max(1.0, (double)picChild.Height);
        double ar = StoredAspect(picChild, oldPicW, oldPicH);
        var target = ComputeFit(ar, slotL, slotT, slotW, slotH);

        if (Within(target.W, oldPicW) && Within(target.H, oldPicH) && Within(target.L, oldPicL) && Within(target.T, oldPicT))
            return false;

        dynamic ws = s.Parent;
        string groupName = (string)s.Name;
        string picName = childNames[picIndex - 1];

        s.Ungroup();
        try
        {
            dynamic pic = ws.Shapes.Item(picName);
            SetPictureBounds(pic, target);

            if (metaName != null)
            {
                dynamic meta = ws.Shapes.Item(metaName);
                ApplyBadgeLayout(meta, ReadBadgeLines(meta), target.L, target.T, target.W, target.H);
            }

            double sx = target.W / oldPicW, sy = target.H / oldPicH;
            foreach (string aName in annotationNames)
            {
                try
                {
                    dynamic a = ws.Shapes.Item(aName);
                    double l = (double)a.Left, t = (double)a.Top, w = (double)a.Width, h = (double)a.Height;
                    if (aName.StartsWith(AnnotationManager.ArrowPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        a.LockAspectRatio = 0;
                        a.Width = (float)(w * sx);
                        a.Height = (float)(h * sy);
                        a.Left = (float)(target.L + (l - oldPicL) * sx);
                        a.Top = (float)(target.T + (t - oldPicT) * sy);
                    }
                    else
                    {
                        // Note boxes keep their size; only their centre follows the photo.
                        double cx = target.L + (l + w / 2.0 - oldPicL) * sx;
                        double cy = target.T + (t + h / 2.0 - oldPicT) * sy;
                        a.Left = (float)Math.Max(target.L + 2.0, Math.Min(cx - w / 2.0, target.L + target.W - w - 2.0));
                        a.Top = (float)Math.Max(target.T + 2.0, Math.Min(cy - h / 2.0, target.T + target.H - h - 2.0));
                    }
                    a.Placement = 2;
                }
                catch (Exception ex) { Logger.LogException("Re-layout annotation", ex); }
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("FitShapeToArea group re-layout", ex);
        }
        finally
        {
            // Always put the group back together, even if a step above failed.
            try
            {
                var existing = new List<string>();
                foreach (string name in childNames)
                {
                    try { var probe = ws.Shapes.Item(name); existing.Add(name); } catch { }
                }
                if (existing.Count > 1)
                {
                    dynamic newGroup = ws.Shapes.Range(existing.ToArray()).Group();
                    try { newGroup.Name = groupName; } catch { }
                    newGroup.Placement = 2;
                }
            }
            catch (Exception ex) { Logger.LogException("FitShapeToArea regroup", ex); }
        }
        return true;
    }

    // ------------------------------------------------------------ Clear

    /// <summary>Deletes the photo (plus grouped badge/annotations and overlays) inside the selected cell(s) only.</summary>
    public static void ClearSelectedCellPhoto()
    {
        dynamic? app = null;
        dynamic? ws = null;
        UndoEntry? entry = null;
        try
        {
            app = ExcelDnaUtil.Application;
            ws = app.ActiveSheet;
            if (ws == null) return;
            var rects = GetSelectedRects(app);
            if (rects.Count == 0) return;
            entry = UndoManager.CreateEntry(ws, Loc.T("report.photo.undo.clear"));
            DeletePhotosInRects(ws, rects, null, entry.RemovedPhotos);
        }
        catch (Exception ex)
        {
            Logger.LogException("ClearSelectedCellPhoto Error", ex);
        }
        finally
        {
            if (ws != null)
            {
                // Photo-styled cells that are now empty get their "+" button back.
                SyncPlusButtons(ws, fullSheetScan: false);
                RefreshOverlaysIfNeeded(ws);
                AddIn.SyncSweeperCount(ws);
                if (entry != null && entry.HasChanges && (object?)app != null)
                    UndoManager.Record(app, entry);
            }
        }
    }

    /// <summary>Deletes photos (plus their badge/annotation/overlay leftovers) centred inside the rectangles.</summary>
    private static void DeletePhotosInRects(dynamic ws, List<(double L, double T, double R, double B)> rects, ISet<string>? protectedNames, List<PhotoSnapshot>? capturedRemoved = null)
    {
        for (int i = (int)ws.Shapes.Count; i >= 1; i--)
        {
            try
            {
                dynamic s = ws.Shapes.Item(i);
                string name = (string)s.Name;
                if (protectedNames != null && protectedNames.Contains(name)) continue;

                bool isOverlay = AnnotationManager.IsOverlayName(name);
                bool isOrphanDecor = name.StartsWith(MetaPrefix, StringComparison.OrdinalIgnoreCase) ||
                                     name.StartsWith(AnnotationManager.ArrowPrefix, StringComparison.OrdinalIgnoreCase) ||
                                     name.StartsWith(AnnotationManager.TextPrefix, StringComparison.OrdinalIgnoreCase);
                bool isSlotUi = name.StartsWith(AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase) ||
                                name.StartsWith(LegacyPlaceholderPrefix, StringComparison.OrdinalIgnoreCase);
                bool isPhoto = !(isOverlay || isOrphanDecor || isSlotUi) && IsPhotoShape(s);

                if (!(isOverlay || isOrphanDecor || isSlotUi || isPhoto)) continue;
                if (!CenterInRects(s, rects)) continue;

                if (isPhoto && capturedRemoved != null)
                {
                    PhotoSnapshot? snap = CapturePhotoSnapshot(ws, s, destructiveExtract: true);
                    if (snap != null) capturedRemoved.Add(snap);
                }

                s.Delete();
            }
            catch (Exception ex) { Logger.LogException("DeletePhotosInRects item", ex); }
        }
    }

    // ------------------------------------------------------------ "Photo" style + "+" buttons

    private static string CellStyleName(dynamic cell)
    {
        try
        {
            dynamic st = cell.Style;
            if (st != null) return (string)st.Name ?? string.Empty;
        }
        catch { }
        return string.Empty;
    }

    /// <summary>True for "Photo" and "DetailPhoto" cells (both hold photos and get a "+" button when empty).</summary>
    public static bool IsPhotoStyledCell(dynamic cell)
    {
        string name = CellStyleName(cell);
        return string.Equals(name, StyleManager.StylePhoto, StringComparison.OrdinalIgnoreCase) ||
               string.Equals(name, StyleManager.StyleDetailPhoto, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>True for "DetailPhoto" cells (legacy iJob 2-photo stacked slot).</summary>
    public static bool IsDetailPhotoStyledCell(dynamic cell) =>
        string.Equals(CellStyleName(cell), StyleManager.StyleDetailPhoto, StringComparison.OrdinalIgnoreCase);

    /// <summary>Ribbon: apply the non-destructive "Photo" style to the selection and spawn "+" buttons.</summary>
    public static void MakeSelectionPhotoCells() => ApplyPhotoStyleToSelection(detail: false);

    /// <summary>Ribbon: apply the "DetailPhoto" style (up to 2 stacked photos) to the selection and spawn "+" buttons.</summary>
    public static void MakeSelectionDetailPhotoCells() => ApplyPhotoStyleToSelection(detail: true);

    private static void ApplyPhotoStyleToSelection(bool detail)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic ws = app.ActiveSheet;
            if (ws == null) return;

            if (detail) StyleManager.EnsureDetailPhotoStyle(ws.Parent);
            else StyleManager.EnsurePhotoStyle(ws.Parent);

            dynamic? rng = null;
            try { dynamic? sel = app.Selection; if (sel != null && (int)sel!.Areas.Count >= 1) rng = sel; } catch { }
            if (rng == null)
            {
                try { rng = app.ActiveCell.MergeArea; } catch { rng = app.ActiveCell; }
            }
            if (rng == null) return;

            string newStyleName = detail ? StyleManager.StyleDetailPhoto : StyleManager.StylePhoto;
            UndoEntry entry = UndoManager.CreateEntry(ws, detail ? Loc.T("report.photo.undo.makeDetailCell") : Loc.T("report.photo.undo.makeCell"));

            long cellCount = 0;
            try { cellCount = (long)rng.CountLarge; } catch { }
            if (cellCount > 0 && cellCount <= 5000)
            {
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (dynamic cell in rng)
                {
                    try
                    {
                        dynamic area = cell.MergeArea;
                        string addr = (string)area.Address;
                        if (!seen.Add(addr)) continue;
                        string oldStyle = CellStyleName(area.Cells.Item(1, 1));
                        if (!string.Equals(oldStyle, newStyleName, StringComparison.OrdinalIgnoreCase))
                        {
                            entry.StyleChanges.Add(new CellStyleChange
                            {
                                Address = addr,
                                OldStyleName = string.IsNullOrEmpty(oldStyle) ? "Normal" : oldStyle,
                                NewStyleName = newStyleName
                            });
                        }
                    }
                    catch { }
                }
            }

            rng.Style = newStyleName;
            SyncPlusButtons(ws, fullSheetScan: false);
            AddIn.SyncSweeperCount(ws);
            UndoManager.Record(app, entry);
        }
        catch (Exception ex)
        {
            Logger.LogException(detail ? "MakeSelectionDetailPhotoCells" : "MakeSelectionPhotoCells", ex);
        }
    }

    /// <summary>
    /// Ribbon: reset selected "Photo" cells to "Normal" and drop their "+" buttons. Note that applying
    /// "Normal" resets the cell's other formatting (Excel applies the whole Normal style).
    /// </summary>
    public static void RemovePhotoCellStyleFromSelection()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic ws = app.ActiveSheet;
            if (ws == null) return;

            var rects = GetSelectedRects(app);
            UndoEntry entry = UndoManager.CreateEntry(ws, Loc.T("report.photo.undo.removeStyle"));

            dynamic? rng = null;
            try { dynamic? sel = app.Selection; if (sel != null && (int)sel!.Areas.Count >= 1) rng = sel; } catch { }
            rng ??= app.ActiveCell;
            if (rng != null)
            {
                long count = 0;
                try { count = (long)rng.CountLarge; } catch { }
                if (count > 0 && count <= 5000)
                {
                    var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (dynamic cell in rng)
                    {
                        try
                        {
                            if (IsPhotoStyledCell(cell))
                            {
                                dynamic area = cell.MergeArea;
                                string addr = (string)area.Address;
                                if (seen.Add(addr))
                                {
                                    string oldStyle = CellStyleName(area.Cells.Item(1, 1));
                                    entry.StyleChanges.Add(new CellStyleChange
                                    {
                                        Address = addr,
                                        OldStyleName = string.IsNullOrEmpty(oldStyle) ? StyleManager.StylePhoto : oldStyle,
                                        NewStyleName = "Normal"
                                    });
                                }
                                cell.Style = "Normal";
                            }
                        }
                        catch { }
                    }
                }
            }

            for (int i = (int)ws.Shapes.Count; i >= 1; i--)
            {
                try
                {
                    dynamic s = ws.Shapes.Item(i);
                    string name = (string)s.Name;
                    bool isSlotButton = IsTransientPlaceholderName(name) ||
                                        name.StartsWith(AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase);
                    if (isSlotButton && CenterInRects(s, rects))
                        s.Delete();
                }
                catch { }
            }
            AddIn.SyncSweeperCount(ws);
            UndoManager.Record(app, entry);
        }
        catch (Exception ex)
        {
            Logger.LogException("RemovePhotoCellStyleFromSelection", ex);
        }
    }

    /// <summary>
    /// Keeps "+" buttons in sync with "Photo"-styled cells: validates existing buttons, then scans either the
    /// whole used range (fullSheetScan) or just the selection for styled cells lacking a photo.
    /// </summary>
    public static void SyncPlusButtons(dynamic ws, bool fullSheetScan)
    {
        if (ws == null) return;

        try
        {
            // Snapshot photo positions ONCE per scan instead of walking ws.Shapes for every cell.
            var photos = new List<(double Cx, double Cy)>();
            int shapeCount = (int)ws.Shapes.Count;
            for (int i = 1; i <= shapeCount; i++)
            {
                dynamic s = ws.Shapes.Item(i);
                string name = (string)s.Name;
                if (AnnotationManager.IsOverlayName(name) ||
                    IsTransientPlaceholderName(name) ||
                    name.StartsWith(AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!IsPhotoShape(s)) continue;
                photos.Add(((double)s.Left + (double)s.Width / 2.0, (double)s.Top + (double)s.Height / 2.0));
            }

            var coveredCells = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var coveredAddAnotherCells = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 1. Validate existing "+" / "upload another" buttons; drop legacy iJob placeholders.
            for (int i = shapeCount; i >= 1; i--)
            {
                dynamic s = ws.Shapes.Item(i);
                string name = (string)s.Name;

                if (name.StartsWith(LegacyPlaceholderPrefix, StringComparison.OrdinalIgnoreCase))
                {
                    // Replaced by our own "+" button in pass 2 so it never overlaps buttons or photos.
                    try { s.Delete(); } catch { }
                    continue;
                }

                bool isPlus = name.StartsWith(ButtonPrefix, StringComparison.OrdinalIgnoreCase);
                bool isAddAnother = !isPlus && name.StartsWith(AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase);
                if (!isPlus && !isAddAnother) continue;

                // Only re-bind when needed: writing OnAction unconditionally every 1s wipes Excel's Undo / OnUndo stack.
                string expectedAction = isPlus ? "OnPhotoButtonClicked" : "OnUploadAnotherClicked";
                try
                {
                    string curAction = (string)s.OnAction ?? string.Empty;
                    if (!curAction.EndsWith(expectedAction, StringComparison.OrdinalIgnoreCase))
                        s.OnAction = expectedAction;
                }
                catch { }

                dynamic area = s.TopLeftCell.MergeArea;
                string addr = (string)area.Address;
                dynamic firstCell = area.Cells.Item(1, 1);
                int photoCount = SnapshotPhotoCount(photos, area);

                if (isPlus)
                {
                    if (!IsPhotoStyledCell(firstCell) || photoCount > 0 || !coveredCells.Add(addr))
                    {
                        s.Delete();
                        continue;
                    }
                    CenterButtonInCell(s, area);
                }
                else if (!IsDetailPhotoStyledCell(firstCell) || photoCount != 1 || !coveredAddAnotherCells.Add(addr))
                {
                    s.Delete();
                }
            }

            // 2. Find styled cells without a photo or button
            dynamic app = ExcelDnaUtil.Application;
            dynamic? rangeToScan = fullSheetScan ? ws.UsedRange : app?.Selection;
            if (rangeToScan == null) return;

            long cellCount = 0;
            try { cellCount = (long)rangeToScan.CountLarge; } catch { }
            if (cellCount <= 0 || cellCount > 5000) return;

            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (dynamic cell in rangeToScan)
            {
                dynamic area = cell.MergeArea;
                string addr = (string)area.Address;
                if (!visited.Add(addr)) continue;

                dynamic firstCell = area.Cells.Item(1, 1);
                if (!IsPhotoStyledCell(firstCell)) continue;

                int photoCount = SnapshotPhotoCount(photos, area);
                if (photoCount == 0 && !coveredCells.Contains(addr))
                {
                    try
                    {
                        string val = Convert.ToString(firstCell.Value2 ?? string.Empty);
                        if (val == "+") firstCell.Value2 = string.Empty;
                    }
                    catch { }

                    CreatePlusButton(ws, area);
                    coveredCells.Add(addr);
                }
                else if (photoCount == 1 && IsDetailPhotoStyledCell(firstCell) && !coveredAddAnotherCells.Contains(addr))
                {
                    SpawnAddAnotherButton(ws, area);
                    coveredAddAnotherCells.Add(addr);
                }
            }
        }
        catch (System.Runtime.InteropServices.COMException) { } // busy / edit mode: retry next tick
        catch (Exception ex) { Logger.LogException("SyncPlusButtons", ex); }
    }

    /// <summary>Number of snapshotted photo centres inside the area.</summary>
    private static int SnapshotPhotoCount(List<(double Cx, double Cy)> photos, dynamic area)
    {
        int count = 0;
        try
        {
            double l = (double)area.Left, t = (double)area.Top;
            double r = l + (double)area.Width, b = t + (double)area.Height;
            foreach (var p in photos)
                if (p.Cx >= l && p.Cx <= r && p.Cy >= t && p.Cy <= b) count++;
        }
        catch { }
        return count;
    }

    /// <summary>
    /// Creates the "+ Click to upload another" button for a DetailPhoto slot holding one photo, docked just below
    /// the photo when its bottom is known, else at three quarters of the slot height.
    /// </summary>
    private static void SpawnAddAnotherButton(dynamic ws, dynamic targetArea, double? photoBottomCoordinate = null)
    {
        try
        {
            double aL = (double)targetArea.Left, aT = (double)targetArea.Top;
            double aW = (double)targetArea.Width, aH = (double)targetArea.Height;
            var rects = new List<(double L, double T, double R, double B)> { (aL, aT, aL + aW, aT + aH) };

            for (int i = (int)ws.Shapes.Count; i >= 1; i--)
            {
                try
                {
                    dynamic s = ws.Shapes.Item(i);
                    if (((string)s.Name).StartsWith(AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase) && CenterInRects(s, rects))
                        s.Delete();
                }
                catch { }
            }

            double btnH = 24.0;
            double btnW = Math.Min(150.0, aW - 16.0);
            if (btnW < 40.0 || aH < btnH + 4.0) return;

            double btnT = photoBottomCoordinate.HasValue
                ? photoBottomCoordinate.Value + 8.0
                : aT + aH * 0.75 - btnH / 2.0;
            btnT = Math.Max(aT + 2.0, Math.Min(btnT, aT + aH - btnH - 2.0));
            double btnL = aL + (aW - btnW) / 2.0;

            // 5 = msoShapeRoundedRectangle
            dynamic btn = ws.Shapes.AddShape(5, (float)btnL, (float)btnT, (float)btnW, (float)btnH);
            try { btn.Name = $"{AddAnotherButtonPrefix}{(int)targetArea.Row}_{(int)targetArea.Column}"; }
            catch (Exception ex) { Logger.LogException("SpawnAddAnotherButton: name", ex); }
            btn.OnAction = "OnUploadAnotherClicked";
            btn.Placement = 2; // xlMove

            btn.Fill.Visible = -1;
            btn.Fill.Solid();
            btn.Fill.ForeColor.RGB = 16777215;

            btn.Line.Visible = -1;
            btn.Line.ForeColor.RGB = 0;
            btn.Line.Weight = 1.0f;

            btn.DrawingObject.Text = Loc.T("report.photo.uploadAnother");
            btn.DrawingObject.Font.Name = "Segoe UI";
            btn.DrawingObject.Font.Size = 8.5;
            btn.DrawingObject.Font.Bold = true;
            btn.DrawingObject.Font.Color = 0;
            btn.DrawingObject.HorizontalAlignment = -4108;
            btn.DrawingObject.VerticalAlignment = -4108;

            try { btn.DrawingObject.PrintObject = false; } catch { }
        }
        catch (Exception ex) { Logger.LogException("SpawnAddAnotherButton", ex); }
    }

    private static void CreatePlusButton(dynamic ws, dynamic targetArea)
    {
        try
        {
            double cW = (double)targetArea.Width;
            double cH = (double)targetArea.Height;
            double btnSize = Math.Min(28.0, Math.Min(cW - 4.0, cH - 4.0));
            if (btnSize < 14.0) return;

            double btnL = (double)targetArea.Left + ((cW - btnSize) / 2.0);
            double btnT = (double)targetArea.Top + ((cH - btnSize) / 2.0);

            // 5 = msoShapeRoundedRectangle
            dynamic btn = ws.Shapes.AddShape(5, (float)btnL, (float)btnT, (float)btnSize, (float)btnSize);
            // 22 chars: Application.Caller truncates shape names to 30 characters.
            btn.Name = $"{ButtonPrefix}{Guid.NewGuid().ToString("N").Substring(0, 12)}";
            btn.OnAction = "OnPhotoButtonClicked";
            btn.Placement = 2; // xlMove

            btn.Fill.Visible = -1;
            btn.Fill.Solid();
            btn.Fill.ForeColor.RGB = 241 | (245 << 8) | (249 << 16);

            btn.Line.Visible = -1;
            btn.Line.ForeColor.RGB = 148 | (163 << 8) | (184 << 16);
            btn.Line.Weight = 1.25f;

            try
            {
                btn.ThreeD.BevelTopType = 3;
                btn.ThreeD.BevelTopInset = 2.0f;
                btn.ThreeD.BevelTopDepth = 1.5f;
            }
            catch { }

            btn.DrawingObject.Text = "+";
            btn.DrawingObject.Font.Name = "Segoe UI";
            btn.DrawingObject.Font.Size = 13;
            btn.DrawingObject.Font.Bold = true;
            btn.DrawingObject.Font.Color = 51 | (65 << 8) | (85 << 16);
            btn.DrawingObject.HorizontalAlignment = -4108;
            btn.DrawingObject.VerticalAlignment = -4108;

            try { btn.DrawingObject.PrintObject = false; } catch { }
        }
        catch (Exception ex) { Logger.LogException("CreatePlusButton", ex); }
    }

    private static void CenterButtonInCell(dynamic btn, dynamic targetArea)
    {
        try
        {
            double cW = (double)targetArea.Width;
            double cH = (double)targetArea.Height;
            double btnSize = Math.Min(28.0, Math.Min(cW - 4.0, cH - 4.0));
            if (btnSize < 14.0) return;

            double expectedL = (double)targetArea.Left + ((cW - btnSize) / 2.0);
            double expectedT = (double)targetArea.Top + ((cH - btnSize) / 2.0);

            if (Math.Abs((double)btn.Left - expectedL) > 1.0 || Math.Abs((double)btn.Top - expectedT) > 1.0)
            {
                btn.Left = (float)expectedL;
                btn.Top = (float)expectedT;
                btn.Width = (float)btnSize;
                btn.Height = (float)btnSize;
            }
        }
        catch { }
    }

    /// <summary>Removes a leftover "+" text and any PHOTO_BTN_ / PH_EMPTY_SLOT_ shape inside the target area.</summary>
    private static void ClearPlaceholderInCell(dynamic ws, dynamic targetArea)
    {
        try
        {
            string val = Convert.ToString(targetArea.Cells.Item(1, 1).Value2 ?? string.Empty);
            if (val == "+") targetArea.Cells.Item(1, 1).Value2 = string.Empty;
        }
        catch { }

        try
        {
            double l = (double)targetArea.Left, t = (double)targetArea.Top;
            var rects = new List<(double L, double T, double R, double B)>
            {
                (l, t, l + (double)targetArea.Width, t + (double)targetArea.Height)
            };

            for (int i = (int)ws.Shapes.Count; i >= 1; i--)
            {
                dynamic s = ws.Shapes.Item(i);
                if (IsTransientPlaceholderName((string)s.Name) && CenterInRects(s, rects))
                    s.Delete();
            }
        }
        catch { }
    }

    // ------------------------------------------------------------ Save hygiene + legacy template

    /// <summary>
    /// Deletes transient UI shapes ("+" buttons, legacy PH_EMPTY_SLOT_ placeholders, annotation overlays) on
    /// every worksheet so they are never persisted. "Upload another" buttons are kept (non-printing).
    /// </summary>
    public static void StripTransientShapes(dynamic wb)
    {
        if (wb == null) return;
        dynamic sheets;
        int sheetCount;
        try
        {
            sheets = wb.Worksheets;
            sheetCount = (int)sheets.Count;
        }
        catch (Exception ex) { Logger.LogException("StripTransientShapes: worksheets", ex); return; }

        for (int si = 1; si <= sheetCount; si++)
        {
            try
            {
                dynamic ws = sheets.Item(si);
                for (int i = (int)ws.Shapes.Count; i >= 1; i--)
                {
                    try
                    {
                        dynamic s = ws.Shapes.Item(i);
                        string name = (string)s.Name;
                        if (IsTransientPlaceholderName(name) || AnnotationManager.IsOverlayName(name))
                            s.Delete();
                    }
                    catch { }
                }
            }
            catch (Exception ex) { Logger.LogException("StripTransientShapes: sheet", ex); }
        }
    }

    /// <summary>Custom override (Release) → Templates folder → null (caller falls back to the embedded resource).</summary>
    private static string? ResolveExternalTemplate()
    {
        const string fileName = "iJob_Report_Template.xltx";
        try
        {
#if !DEBUG
            string custom = Path.Combine(FolderRegistry.Templates.GetPath(), "Custom", fileName);
            if (File.Exists(custom)) return custom;
#endif
            string shared = FolderRegistry.Templates.GetFilePath(fileName);
            if (File.Exists(shared)) return shared;
        }
        catch (Exception ex) { Logger.LogException("ResolveExternalTemplate", ex); }
        return null;
    }

    /// <summary>Ribbon: creates a new, unsaved workbook from the iJob report template (external first, embedded fallback).</summary>
    public static void OpenLegacyIJobTemplate()
    {
        try
        {
            string dir = Path.Combine(Path.GetTempPath(), "SKSB_ReportGenerator");
            string templatePath = Path.Combine(dir, "iJob_Report_Template.xltx");

            string? external = ResolveExternalTemplate();
            if (external != null)
            {
                templatePath = external;
            }
            else using (Stream? rs = typeof(PhotoManager).Assembly.GetManifestResourceStream(TemplateResourceName))
            {
                if (rs == null)
                {
                    Logger.Log($"[PhotoManager] Embedded resource '{TemplateResourceName}' not found.");
                    MessageBox.Show(Loc.T("report.photo.ijobMissing"), Loc.T("report.photo.ijobTitle"),
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                Directory.CreateDirectory(dir);
                bool upToDate = false;
                try { upToDate = File.Exists(templatePath) && new FileInfo(templatePath).Length == rs.Length; } catch { }
                if (!upToDate)
                {
                    try
                    {
                        using var fs = new FileStream(templatePath, FileMode.Create, FileAccess.Write, FileShare.Read);
                        rs.CopyTo(fs);
                    }
                    catch (Exception ex)
                    {
                        Logger.LogException("OpenLegacyIJobTemplate: write template", ex);
                        if (!File.Exists(templatePath)) throw;
                    }
                }
            }

            dynamic app = ExcelDnaUtil.Application;
            app.Workbooks.Add(templatePath);

            dynamic? ws = app.ActiveSheet;
            if (ws != null)
            {
                SyncPlusButtons(ws, fullSheetScan: true);
                AddIn.SyncSweeperCount(ws);
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("OpenLegacyIJobTemplate", ex);
            MessageBox.Show(Loc.T("report.photo.ijobFailed", ex.Message), Loc.T("report.photo.ijobTitle"),
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    // ------------------------------------------------------------ Picture + badge

    private static dynamic AddEmbeddedPicture(dynamic ws, string filePath, double l, double t, double w, double h)
    {
        // LinkToFile = msoFalse (0), SaveWithDocument = msoTrue (-1): fully embedded in the workbook.
        // AddPicture2 with Compress = msoPictureCompressFalse (0) stops Excel from downsampling the image
        // (ImageProcessor.CreateDownscaledCopy already caps dimensions at MaxEmbeddedDimension).
        try
        {
            return ws.Shapes.AddPicture2(filePath, 0, -1, (float)l, (float)t, (float)w, (float)h, 0);
        }
        catch
        {
            // Older Excel hosts may not expose AddPicture2.
            return ws.Shapes.AddPicture(filePath, 0, -1, (float)l, (float)t, (float)w, (float)h);
        }
    }

    /// <summary>Inserts the photo fitted into the slot (plus metadata badge) and returns the photo's final bounds.</summary>
    public static (double L, double T, double W, double H) InsertFittedPhotoWithBadge(dynamic ws, string filePath,
        double slotL, double slotT, double slotW, double slotH) =>
        InsertFittedPhotoWithBadge(ws, filePath, slotL, slotT, slotW, slotH, out PhotoSnapshot? _);

    internal static (double L, double T, double W, double H) InsertFittedPhotoWithBadge(dynamic ws, string filePath,
        double slotL, double slotT, double slotW, double slotH, out PhotoSnapshot? snapshot)
    {
        snapshot = null;
        // 1. Metadata comes from the ORIGINAL file, before any downscaling.
        var lines = new List<string>();
        try
        {
            if (SettingsManager.IncludeTimestamp)
                lines.Add(ImageProcessor.GetPhotoTimestamp(filePath));
            if (SettingsManager.IncludeLocation)
            {
                string? loc = ImageProcessor.GetPhotoLocation(filePath);
                if (!string.IsNullOrWhiteSpace(loc)) lines.Add(loc!);
            }
        }
        catch (Exception ex) { Logger.LogException("Badge metadata", ex); }

        var (origW, origH) = ImageProcessor.GetImageSize(filePath, applyOrientation: true);

        // 2. Large photos are embedded as a downscaled, orientation-corrected temp copy to keep the workbook small.
        string? tempCopy = null;
        try
        {
            tempCopy = ImageProcessor.CreateDownscaledCopy(filePath);
            string source = tempCopy ?? filePath;

            // Always insert at native size (-1, -1) so Excel embeds the full-resolution image;
            // passing a tiny slot size would make Excel treat it as the original size, and
            // enlarging the cell later would look blurry. Resize after insertion instead.
            dynamic shpPic = AddEmbeddedPicture(ws, source, slotL, slotT, -1, -1);
            double refW = origW > 0 && origH > 0 ? origW : Math.Max(1.0, (double)shpPic.Width);
            double refH = origW > 0 && origH > 0 ? origH : Math.Max(1.0, (double)shpPic.Height);

            double scale = Math.Min(slotW / refW, slotH / refH);
            double finalW = Math.Max(1.0, Math.Min(slotW, refW * scale));
            double finalH = Math.Max(1.0, Math.Min(slotH, refH * scale));
            double finalLeft = slotL + ((slotW - finalW) / 2.0);
            double finalTop = slotT + ((slotH - finalH) / 2.0);

            shpPic.LockAspectRatio = 0;
            shpPic.Width = (float)finalW;
            shpPic.Height = (float)finalH;
            shpPic.Left = (float)finalLeft;
            shpPic.Top = (float)finalTop;
            shpPic.LockAspectRatio = -1;
            shpPic.Placement = 2; // xlMove: Excel must never stretch the photo when rows/columns are resized
            // Remember the true aspect ratio so later layouts can undo any distortion.
            string altText = FormattableString.Invariant($"aspect={finalW / finalH:0.0000}");
            try { shpPic.AlternativeText = altText; } catch { }

            // Tag as ours: PI_<7hex> (10 chars) keeps both ANN_OVL_ + name and the legacy
            // ANNOTATION_OVERLAY_ + name within Application.Caller's 30 chars.
            string picName = $"{ShortPhotoImgPrefix}{Guid.NewGuid().ToString("N").Substring(0, 7)}";
            try { shpPic.Name = picName; } catch { picName = (string)shpPic.Name; }

            // Cache image before tempCopy is deleted in finally so Undo/Redo can restore it cleanly.
            string? cachedPath = UndoManager.CacheImageFile(picName, source);
            snapshot = new PhotoSnapshot
            {
                ShapeName = picName,
                ImagePath = cachedPath ?? string.Empty,
                PicL = finalLeft,
                PicT = finalTop,
                PicW = finalW,
                PicH = finalH,
                PicAltText = altText,
                BadgeLines = lines.ToArray()
            };

            var placed = (finalLeft, finalTop, finalW, finalH);
            if (lines.Count == 0) return placed; // nothing to show: picture only, no empty textbox/group

            dynamic shpTxt = ws.Shapes.AddTextbox(1, (float)finalLeft, (float)finalTop, 20f, 15f);
            shpTxt.Name = $"{MetaPrefix}{Guid.NewGuid():N}";
            shpTxt.Fill.Visible = -1;
            shpTxt.Fill.Solid();
            shpTxt.Fill.ForeColor.RGB = 20 | (20 << 8) | (20 << 16);
            shpTxt.Fill.Transparency = 0.35f;
            shpTxt.Line.Visible = 0;
            // Full, un-truncated text: the visible text is re-truncated whenever the cell size changes.
            try { shpTxt.AlternativeText = string.Join("\n", lines); } catch { }

            ApplyBadgeLayout(shpTxt, lines.ToArray(), finalLeft, finalTop, finalW, finalH);

            try
            {
                string tName = (string)shpTxt.Name;
                dynamic grouped = ws.Shapes.Range(new string[] { picName, tName }).Group();
                grouped.Placement = 2;
                try { grouped.Name = picName; } catch { } // keeps the group recognisable for auto-fit + overlays
            }
            catch (Exception ex) { Logger.LogException("Group photo+badge", ex); }
            return placed;
        }
        finally
        {
            try { if (tempCopy != null && File.Exists(tempCopy)) File.Delete(tempCopy); } catch { }
        }
    }

    // ------------------------------------------------------------ Undo / Redo snapshot & restore helpers

    private static (double L, double T, double W, double H)? TryGetPictureBounds(dynamic shape)
    {
        try
        {
            int type = 0;
            try { type = (int)shape.Type; } catch { }
            if (type == 6)
            {
                dynamic items = shape.GroupItems;
                int n = (int)items.Count;
                for (int i = 1; i <= n; i++)
                {
                    dynamic gi = items.Item(i);
                    int ct = 0;
                    try { ct = (int)gi.Type; } catch { }
                    if (ct == 13 || ct == 11)
                        return ((double)gi.Left, (double)gi.Top, (double)gi.Width, (double)gi.Height);
                }
            }
            return ((double)shape.Left, (double)shape.Top, (double)shape.Width, (double)shape.Height);
        }
        catch { return null; }
    }

    internal static PhotoSnapshot? CapturePhotoSnapshot(dynamic ws, dynamic shape, bool destructiveExtract)
    {
        try
        {
            string shapeName = (string)shape.Name;
            string? imagePath = UndoManager.ExtractAndCacheShapeImage(ws, shape, shapeName, destructiveExtract);
            if (string.IsNullOrEmpty(imagePath)) return null;

            int type = 0;
            try { type = (int)shape.Type; } catch { }

            if (type != 6)
            {
                string altText = string.Empty;
                try { altText = (string)shape.AlternativeText ?? string.Empty; } catch { }
                return new PhotoSnapshot
                {
                    ShapeName = shapeName,
                    ImagePath = imagePath!,
                    PicL = (double)shape.Left,
                    PicT = (double)shape.Top,
                    PicW = (double)shape.Width,
                    PicH = (double)shape.Height,
                    PicAltText = altText
                };
            }

            double picL = (double)shape.Left, picT = (double)shape.Top;
            double picW = (double)shape.Width, picH = (double)shape.Height;
            string picAlt = string.Empty;
            string[] badgeLines = Array.Empty<string>();
            var annotations = new List<AnnotationSnapshot>();

            dynamic items = shape.GroupItems;
            int n = (int)items.Count;
            for (int i = 1; i <= n; i++)
            {
                try
                {
                    dynamic c = items.Item(i);
                    string cName = (string)c.Name;
                    if (cName.StartsWith(MetaPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        badgeLines = ReadBadgeLines(c);
                    }
                    else if (AnnotationManager.IsAnnotationName(cName))
                    {
                        AnnotationSnapshot? aSnap = AnnotationManager.CaptureAnnotationSnapshot(c);
                        if (aSnap != null) annotations.Add(aSnap);
                    }
                    else
                    {
                        int ct = 0;
                        try { ct = (int)c.Type; } catch { }
                        if (ct == 13 || ct == 11)
                        {
                            picL = (double)c.Left;
                            picT = (double)c.Top;
                            picW = (double)c.Width;
                            picH = (double)c.Height;
                            try { picAlt = (string)c.AlternativeText ?? string.Empty; } catch { }
                        }
                    }
                }
                catch { }
            }

            return new PhotoSnapshot
            {
                ShapeName = shapeName,
                ImagePath = imagePath!,
                PicL = picL,
                PicT = picT,
                PicW = picW,
                PicH = picH,
                PicAltText = picAlt,
                BadgeLines = badgeLines,
                Annotations = annotations
            };
        }
        catch (Exception ex)
        {
            Logger.LogException("CapturePhotoSnapshot", ex);
            return null;
        }
    }

    internal static void RestorePhotoSnapshot(dynamic ws, PhotoSnapshot snap)
    {
        if (snap == null || string.IsNullOrEmpty(snap.ImagePath) || !SafeExists(snap.ImagePath)) return;

        try
        {
            DeleteShapeByName(ws, snap.ShapeName);

            dynamic shpPic = AddEmbeddedPicture(ws, snap.ImagePath, snap.PicL, snap.PicT, -1, -1);
            SetPictureBounds(shpPic, (snap.PicL, snap.PicT, Math.Max(1.0, snap.PicW), Math.Max(1.0, snap.PicH)));

            string alt = !string.IsNullOrEmpty(snap.PicAltText)
                ? snap.PicAltText
                : FormattableString.Invariant($"aspect={Math.Max(1.0, snap.PicW) / Math.Max(1.0, snap.PicH):0.0000}");
            try { shpPic.AlternativeText = alt; } catch { }
            try { shpPic.Name = snap.ShapeName; } catch { }

            string picName = snap.ShapeName;
            try { picName = (string)shpPic.Name; } catch { }

            var groupNames = new List<string> { picName };

            if (snap.BadgeLines != null && snap.BadgeLines.Length > 0)
            {
                dynamic shpTxt = ws.Shapes.AddTextbox(1, (float)snap.PicL, (float)snap.PicT, 20f, 15f);
                shpTxt.Name = $"{MetaPrefix}{Guid.NewGuid():N}";
                shpTxt.Fill.Visible = -1;
                shpTxt.Fill.Solid();
                shpTxt.Fill.ForeColor.RGB = 20 | (20 << 8) | (20 << 16);
                shpTxt.Fill.Transparency = 0.35f;
                shpTxt.Line.Visible = 0;
                try { shpTxt.AlternativeText = string.Join("\n", snap.BadgeLines); } catch { }
                ApplyBadgeLayout(shpTxt, snap.BadgeLines, snap.PicL, snap.PicT, snap.PicW, snap.PicH);
                groupNames.Add((string)shpTxt.Name);
            }

            if (snap.Annotations != null)
            {
                foreach (AnnotationSnapshot ann in snap.Annotations)
                {
                    dynamic? aShape = AnnotationManager.CreateAnnotationShape(ws, ann);
                    if ((object?)aShape != null)
                    {
                        try
                        {
                            string aName = (string)aShape!.Name;
                            if (!string.IsNullOrEmpty(aName)) groupNames.Add(aName);
                        }
                        catch { }
                    }
                }
            }

            if (groupNames.Count > 1)
            {
                try
                {
                    dynamic grouped = ws.Shapes.Range(groupNames.ToArray()).Group();
                    grouped.Placement = 2;
                    try { grouped.Name = snap.ShapeName; } catch { }
                }
                catch (Exception ex) { Logger.LogException("RestorePhotoSnapshot group", ex); }
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("RestorePhotoSnapshot", ex);
        }
    }

    internal static void DeleteShapeByName(dynamic ws, string shapeName)
    {
        if (string.IsNullOrEmpty(shapeName)) return;
        try
        {
            for (int i = (int)ws.Shapes.Count; i >= 1; i--)
            {
                try
                {
                    dynamic s = ws.Shapes.Item(i);
                    if (string.Equals((string)s.Name, shapeName, StringComparison.OrdinalIgnoreCase))
                        s.Delete();
                }
                catch { }
            }
        }
        catch (Exception ex) { Logger.LogException("DeleteShapeByName", ex); }
    }

    internal static void RepositionPhotoByName(dynamic ws, string shapeName, double picL, double picT, double picW, double picH)
    {
        if (string.IsNullOrEmpty(shapeName)) return;
        try
        {
            dynamic? s = FindShapeByName(ws, shapeName);
            if (s == null) return;

            var target = (L: picL, T: picT, W: Math.Max(1.0, picW), H: Math.Max(1.0, picH));
            int type = 0;
            try { type = (int)s.Type; } catch { }

            if (type != 6)
            {
                SetPictureBounds(s, target);
                return;
            }

            dynamic items = s.GroupItems;
            int n = (int)items.Count;
            var childNames = new List<string>();
            string? metaName = null;
            var annotationNames = new List<string>();
            int picIndex = 0;
            for (int i = 1; i <= n; i++)
            {
                dynamic c = items.Item(i);
                string cName = (string)c.Name;
                childNames.Add(cName);
                if (cName.StartsWith(MetaPrefix, StringComparison.OrdinalIgnoreCase)) metaName = cName;
                else if (AnnotationManager.IsAnnotationName(cName)) annotationNames.Add(cName);
                else if (picIndex == 0)
                {
                    int ct = 0;
                    try { ct = (int)c.Type; } catch { }
                    if (ct == 13 || ct == 11) picIndex = i;
                }
            }
            if (picIndex == 0) return;

            dynamic picChild = items.Item(picIndex);
            double oldPicL = (double)picChild.Left, oldPicT = (double)picChild.Top;
            double oldPicW = Math.Max(1.0, (double)picChild.Width), oldPicH = Math.Max(1.0, (double)picChild.Height);
            string groupName = (string)s.Name;
            string picName = childNames[picIndex - 1];

            s.Ungroup();
            try
            {
                dynamic pic = ws.Shapes.Item(picName);
                SetPictureBounds(pic, target);

                if (metaName != null)
                {
                    dynamic meta = ws.Shapes.Item(metaName);
                    ApplyBadgeLayout(meta, ReadBadgeLines(meta), target.L, target.T, target.W, target.H);
                }

                double sx = target.W / oldPicW, sy = target.H / oldPicH;
                foreach (string aName in annotationNames)
                {
                    try
                    {
                        dynamic a = ws.Shapes.Item(aName);
                        double l = (double)a.Left, t = (double)a.Top, w = (double)a.Width, h = (double)a.Height;
                        if (aName.StartsWith(AnnotationManager.ArrowPrefix, StringComparison.OrdinalIgnoreCase))
                        {
                            a.LockAspectRatio = 0;
                            a.Width = (float)(w * sx);
                            a.Height = (float)(h * sy);
                            a.Left = (float)(target.L + (l - oldPicL) * sx);
                            a.Top = (float)(target.T + (t - oldPicT) * sy);
                        }
                        else
                        {
                            double cx = target.L + (l + w / 2.0 - oldPicL) * sx;
                            double cy = target.T + (t + h / 2.0 - oldPicT) * sy;
                            a.Left = (float)Math.Max(target.L + 2.0, Math.Min(cx - w / 2.0, target.L + target.W - w - 2.0));
                            a.Top = (float)Math.Max(target.T + 2.0, Math.Min(cy - h / 2.0, target.T + target.H - h - 2.0));
                        }
                        a.Placement = 2;
                    }
                    catch (Exception ex) { Logger.LogException("RepositionPhotoByName annotation", ex); }
                }
            }
            catch (Exception ex)
            {
                Logger.LogException("RepositionPhotoByName group", ex);
            }
            finally
            {
                try
                {
                    var existing = new List<string>();
                    foreach (string name in childNames)
                    {
                        try { var probe = ws.Shapes.Item(name); existing.Add(name); } catch { }
                    }
                    if (existing.Count > 1)
                    {
                        dynamic newGroup = ws.Shapes.Range(existing.ToArray()).Group();
                        try { newGroup.Name = groupName; } catch { }
                        newGroup.Placement = 2;
                    }
                }
                catch (Exception ex) { Logger.LogException("RepositionPhotoByName regroup", ex); }
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("RepositionPhotoByName", ex);
        }
    }

    /// <summary>
    /// Sizes, truncates and positions the metadata badge at the bottom-right of the fitted photo.
    /// Used for both fresh inserts and re-layout after a cell resize, so they look identical.
    /// </summary>
    private static void ApplyBadgeLayout(dynamic shpTxt, string[] fullLines, double finalLeft, double finalTop, double finalW, double finalH)
    {
        if (fullLines.Length == 0) return;

        float margin = 3f;
        float badgeH = fullLines.Length == 1 ? 15f : 26f;
        bool fits = finalW >= 20.0 + 2.0 * margin && finalH >= badgeH + 2.0 * margin;
        if (!fits)
        {
            // Hide visually without deleting/hiding so grouping succeeds and AlternativeText survives.
            try { shpTxt.DrawingObject.Text = string.Empty; } catch { }
            try { shpTxt.Fill.Visible = 0; } catch { }
            try { shpTxt.Line.Visible = 0; } catch { }
            shpTxt.Width = (float)Math.Max(1.0, Math.Min(4.0, finalW));
            shpTxt.Height = (float)Math.Max(1.0, Math.Min(4.0, finalH));
            shpTxt.Left = (float)finalLeft;
            shpTxt.Top = (float)finalTop;
            TryStyleBadge("Placement", () => shpTxt.Placement = 2);
            return;
        }
        try
        {
            shpTxt.Fill.Visible = -1;
            shpTxt.Fill.Solid();
            shpTxt.Fill.ForeColor.RGB = 20 | (20 << 8) | (20 << 16);
            shpTxt.Fill.Transparency = 0.35f;
            shpTxt.Line.Visible = 0;
        }
        catch { }
        float badgeW = (float)Math.Max(20.0, Math.Min(finalW - 6.0, 8 + 4.8 * fullLines.Max(x => x.Length)));
        int maxChars = Math.Max(4, (int)((badgeW - 8f) / 4.8f));
        var shown = fullLines.Select(x => x.Length > maxChars ? x.Substring(0, maxChars - 1) + "\u2026" : x);

        shpTxt.DrawingObject.Text = string.Join("\n", shown);
        // Cosmetic only: Excel can reject these (0x800A03EC), which must not abort sizing or the caller's re-layout.
        TryStyleBadge("Font.Name", () => shpTxt.DrawingObject.Font.Name = "Consolas");
        TryStyleBadge("Font.Size", () => shpTxt.DrawingObject.Font.Size = 8);
        TryStyleBadge("Font.Bold", () => shpTxt.DrawingObject.Font.Bold = true);
        TryStyleBadge("Font.Color", () => shpTxt.DrawingObject.Font.Color = 255 | (170 << 8) | (0 << 16));
        TryStyleBadge("HorizontalAlignment", () => shpTxt.DrawingObject.HorizontalAlignment = -4108);
        try
        {
            // Pin the badge size; autosize/margins could otherwise grow it past the photo.
            shpTxt.TextFrame2.AutoSize = 0;
            shpTxt.TextFrame2.WordWrap = 0;
            shpTxt.TextFrame2.MarginTop = 1f;
            shpTxt.TextFrame2.MarginBottom = 1f;
        }
        catch { }
        shpTxt.Width = badgeW;
        shpTxt.Height = badgeH;
        shpTxt.Left = (float)(finalLeft + finalW - badgeW - margin);
        shpTxt.Top = (float)(finalTop + finalH - badgeH - margin);
        TryStyleBadge("Placement", () => shpTxt.Placement = 2);
    }

    private static void TryStyleBadge(string property, Action apply)
    {
        try { apply(); }
        catch (Exception ex) { Logger.Log($"Badge {property} not applied: {ex.Message}"); }
    }

    private static string[] ReadBadgeLines(dynamic shpTxt)
    {
        string raw = string.Empty;
        try { raw = (string)shpTxt.AlternativeText ?? string.Empty; } catch { }
        if (string.IsNullOrWhiteSpace(raw))
        {
            try { raw = (string)shpTxt.DrawingObject.Text ?? string.Empty; } catch { }
        }
        return raw.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries);
    }
}
