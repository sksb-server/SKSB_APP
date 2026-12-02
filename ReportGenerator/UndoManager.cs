namespace SKSB_App.ReportGenerator;

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using ExcelDna.Integration;

// Undo manager

public sealed class AnnotationSnapshot
{
    public bool IsArrow { get; set; }
    public string Name { get; set; } = string.Empty;
    public double Left { get; set; }
    public double Top { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    public bool FlipHorizontal { get; set; }
    public bool FlipVertical { get; set; }
    public string Text { get; set; } = string.Empty;
}

public sealed class AnnotationDelta
{
    public string? OwnerPhotoName { get; set; }
    public List<AnnotationSnapshot> Annotations { get; set; } = new();
}

public sealed class PhotoSnapshot
{
    public string ShapeName { get; set; } = string.Empty;
    public string ImagePath { get; set; } = string.Empty;
    public double PicL { get; set; }
    public double PicT { get; set; }
    public double PicW { get; set; }
    public double PicH { get; set; }
    public string PicAltText { get; set; } = string.Empty;
    public string[] BadgeLines { get; set; } = Array.Empty<string>();
    public List<AnnotationSnapshot> Annotations { get; set; } = new();
}

public sealed class PhotoMove
{
    public string ShapeName { get; set; } = string.Empty;
    public double OldL { get; set; }
    public double OldT { get; set; }
    public double OldW { get; set; }
    public double OldH { get; set; }
    public double NewL { get; set; }
    public double NewT { get; set; }
    public double NewW { get; set; }
    public double NewH { get; set; }
}

public sealed class CellStyleChange
{
    public string Address { get; set; } = string.Empty;
    public string OldStyleName { get; set; } = string.Empty;
    public string NewStyleName { get; set; } = string.Empty;
}

public sealed class UndoEntry
{
    public string Description { get; set; } = string.Empty;
    public string WorkbookName { get; set; } = string.Empty;
    public string SheetName { get; set; } = string.Empty;
    public List<PhotoSnapshot> AddedPhotos { get; set; } = new();
    public List<PhotoSnapshot> RemovedPhotos { get; set; } = new();
    public List<PhotoMove> MovedPhotos { get; set; } = new();
    public List<AnnotationDelta> AddedAnnotations { get; set; } = new();
    public List<AnnotationDelta> RemovedAnnotations { get; set; } = new();
    public List<CellStyleChange> StyleChanges { get; set; } = new();

    public bool HasChanges =>
        AddedPhotos.Count > 0 ||
        RemovedPhotos.Count > 0 ||
        MovedPhotos.Count > 0 ||
        AddedAnnotations.Count > 0 ||
        RemovedAnnotations.Count > 0 ||
        StyleChanges.Count > 0;
}

public static class UndoManager
{
    private const int MaxHistory = 20;
    private static readonly LinkedList<UndoEntry> _undoStack = new();
    private static readonly Stack<UndoEntry> _redoStack = new();
    private static readonly Dictionary<string, string> _shapeImageCache = new(StringComparer.OrdinalIgnoreCase);

    private static readonly string CacheDir = Path.Combine(
        Path.GetTempPath(),
        "PhotoReportAddIn",
        "UndoCache",
        Process.GetCurrentProcess().Id.ToString());

    public static bool IsApplying { get; private set; }
    public static bool CanUndo => _undoStack.Count > 0;
    public static bool CanRedo => _redoStack.Count > 0;
    public static string? NextUndoDescription => _undoStack.Count > 0 ? _undoStack.Last!.Value.Description : null;
    public static string? NextRedoDescription => _redoStack.Count > 0 ? _redoStack.Peek().Description : null;

    public static UndoEntry CreateEntry(dynamic ws, string description)
    {
        string wbName = string.Empty;
        string sheetName = string.Empty;
        try { sheetName = (string)ws.Name ?? string.Empty; } catch { }
        try { wbName = (string)ws.Parent.Name ?? string.Empty; } catch { }
        return new UndoEntry
        {
            Description = description,
            WorkbookName = wbName,
            SheetName = sheetName
        };
    }

    // ------------------------------------------------------------ Image cache

    public static string? CacheImageFile(string shapeName, string sourceFilePath)
    {
        if (string.IsNullOrEmpty(shapeName) || string.IsNullOrEmpty(sourceFilePath)) return null;
        try
        {
            if (!File.Exists(sourceFilePath)) return null;
            Directory.CreateDirectory(CacheDir);
            string ext = Path.GetExtension(sourceFilePath);
            if (string.IsNullOrEmpty(ext)) ext = ".png";
            string dest = Path.Combine(CacheDir, $"{Guid.NewGuid():N}{ext}");
            File.Copy(sourceFilePath, dest, overwrite: true);
            _shapeImageCache[shapeName] = dest;
            return dest;
        }
        catch (Exception ex)
        {
            Logger.LogException("UndoManager.CacheImageFile", ex);
            return null;
        }
    }

    public static string? GetCachedImagePath(string shapeName)
    {
        if (string.IsNullOrEmpty(shapeName)) return null;
        if (_shapeImageCache.TryGetValue(shapeName, out string? path))
        {
            try { if (File.Exists(path)) return path; } catch { }
        }
        return null;
    }

    public static string? ExtractAndCacheShapeImage(dynamic ws, dynamic shape, string shapeName, bool destructiveExtract)
    {
        string? cached = GetCachedImagePath(shapeName);
        if (cached != null) return cached;

        try
        {
            int type = 0;
            try { type = (int)shape.Type; } catch { }

            if (type != 6)
            {
                string? saved = TryCopyShapeToCache(shape, shapeName);
                if (saved != null) return saved;
                return TryCopyPictureToCache(shape, shapeName);
            }

            // Grouped shape: try copying the picture child directly first.
            try
            {
                dynamic items = shape.GroupItems;
                int n = (int)items.Count;
                for (int i = 1; i <= n; i++)
                {
                    dynamic gi = items.Item(i);
                    int ct = 0;
                    try { ct = (int)gi.Type; } catch { }
                    if (ct == 13 || ct == 11)
                    {
                        string? saved = TryCopyShapeToCache(gi, shapeName);
                        if (saved != null) return saved;
                        break;
                    }
                }
            }
            catch { }

            // Duplicate + ungroup to extract the clean bitmap without disturbing the original shape reference.
            if (destructiveExtract)
            {
                string? saved = TryExtractViaDuplicateUngroup(ws, shape, shapeName);
                if (saved != null) return saved;
            }

            return TryCopyPictureToCache(shape, shapeName);
        }
        catch (Exception ex)
        {
            Logger.LogException("UndoManager.ExtractAndCacheShapeImage", ex);
            return null;
        }
    }

    private static string? TryExtractViaDuplicateUngroup(dynamic ws, dynamic shape, string shapeName)
    {
        var dupChildNames = new List<string>();
        dynamic? dup = null;
        try
        {
            dup = shape.Duplicate();
            dynamic items = dup.GroupItems;
            int n = (int)items.Count;
            string? picChildName = null;
            for (int i = 1; i <= n; i++)
            {
                try
                {
                    dynamic gi = items.Item(i);
                    string gName = (string)gi.Name;
                    dupChildNames.Add(gName);
                    if (picChildName == null)
                    {
                        int ct = 0;
                        try { ct = (int)gi.Type; } catch { }
                        if (ct == 13 || ct == 11) picChildName = gName;
                    }
                }
                catch { }
            }

            dynamic ungroupedRange = dup.Ungroup();
            dup = null;

            // Collect actual ungrouped shape names in case Excel renamed duplicates on Ungroup().
            dupChildNames.Clear();
            picChildName = null;
            try
            {
                int uc = (int)ungroupedRange.Count;
                for (int i = 1; i <= uc; i++)
                {
                    dynamic u = ungroupedRange.Item(i);
                    string uName = (string)u.Name;
                    dupChildNames.Add(uName);
                    if (picChildName == null)
                    {
                        int ct = 0;
                        try { ct = (int)u.Type; } catch { }
                        if (ct == 13 || ct == 11) picChildName = uName;
                    }
                }
            }
            catch { }

            if (picChildName != null)
            {
                dynamic pic = ws.Shapes.Item(picChildName);
                return TryCopyShapeToCache(pic, shapeName);
            }
        }
        catch { }
        finally
        {
            if (dup != null)
            {
                try { dup.Delete(); } catch { }
            }
            for (int i = dupChildNames.Count - 1; i >= 0; i--)
            {
                try { ws.Shapes.Item(dupChildNames[i]).Delete(); } catch { }
            }
        }
        return null;
    }

    private static string? TryCopyShapeToCache(dynamic shape, string shapeName)
    {
        try
        {
            try { Clipboard.Clear(); } catch { }
            shape.Copy();
            return ReadClipboardImageToCache(shapeName);
        }
        catch
        {
            return null;
        }
    }

    private static string? TryCopyPictureToCache(dynamic shape, string shapeName)
    {
        try
        {
            try { Clipboard.Clear(); } catch { }
            // xlScreen = 1, xlBitmap = 2
            shape.CopyPicture(1, 2);
            return ReadClipboardImageToCache(shapeName);
        }
        catch
        {
            return null;
        }
    }

    private static string? ReadClipboardImageToCache(string shapeName)
    {
        for (int i = 0; i < 5; i++)
        {
            try
            {
                if (Clipboard.ContainsImage())
                {
                    using System.Drawing.Image? img = Clipboard.GetImage();
                    if (img != null)
                    {
                        Directory.CreateDirectory(CacheDir);
                        string dest = Path.Combine(CacheDir, $"{Guid.NewGuid():N}.png");
                        img.Save(dest, ImageFormat.Png);
                        _shapeImageCache[shapeName] = dest;
                        return dest;
                    }
                    break;
                }
            }
            catch { }
            Thread.Sleep(50);
        }
        return null;
    }

    public static void Cleanup()
    {
        _undoStack.Clear();
        _redoStack.Clear();
        _shapeImageCache.Clear();
        try
        {
            if (Directory.Exists(CacheDir))
                Directory.Delete(CacheDir, recursive: true);
        }
        catch { }
    }

    // ------------------------------------------------------------ Recording & Excel hooks

    public static void Record(dynamic app, UndoEntry entry)
    {
        if (IsApplying || entry == null || !entry.HasChanges) return;

        _undoStack.AddLast(entry);
        while (_undoStack.Count > MaxHistory)
            _undoStack.RemoveFirst();
        _redoStack.Clear();

        RegisterExcelUndoRedo(app);
        RibbonController.RefreshUndoRedo();
    }

    public static void RegisterExcelUndoRedo(dynamic app)
    {
        if (app == null) return;

        if (CanUndo)
        {
            try { app.OnUndo($"Undo {NextUndoDescription}", "PhotoReport_Undo"); } catch { }
        }
        else
        {
            try { app.OnUndo("", ""); } catch { }
        }

        if (CanRedo)
        {
            try { app.OnRepeat($"Redo {NextRedoDescription}", "PhotoReport_Redo"); } catch { }
        }
        else
        {
            try { app.OnRepeat("", ""); } catch { }
        }
    }

    // ------------------------------------------------------------ Undo / Redo commands

    [ExcelCommand(Name = "PhotoReport_Undo")]
    public static void Undo()
    {
        if (IsApplying || _undoStack.Count == 0) return;

        dynamic? app = null;
        try
        {
            app = ExcelDnaUtil.Application;
            if (app == null) return;

            UndoEntry entry = _undoStack.Last!.Value;
            _undoStack.RemoveLast();

            dynamic? ws = ResolveSheet(app, entry.WorkbookName, entry.SheetName);
            if (ws == null)
            {
                RegisterExcelUndoRedo(app);
                RibbonController.RefreshUndoRedo();
                return;
            }

            _redoStack.Push(entry);
            IsApplying = true;
            try
            {
                ApplyStyleChanges(ws, entry.StyleChanges, undo: true);

                foreach (PhotoSnapshot p in entry.AddedPhotos)
                    PhotoManager.DeleteShapeByName(ws, p.ShapeName);

                foreach (AnnotationDelta ad in entry.AddedAnnotations)
                    AnnotationManager.RemoveAnnotationsFromPhoto(ws, ad.OwnerPhotoName, ad.Annotations);

                foreach (PhotoMove m in entry.MovedPhotos)
                    PhotoManager.RepositionPhotoByName(ws, m.ShapeName, m.OldL, m.OldT, m.OldW, m.OldH);

                foreach (PhotoSnapshot p in entry.RemovedPhotos)
                    PhotoManager.RestorePhotoSnapshot(ws, p);

                foreach (AnnotationDelta ad in entry.RemovedAnnotations)
                    AnnotationManager.AddAnnotationsToPhoto(ws, ad.OwnerPhotoName, ad.Annotations);

                PhotoManager.SyncPlusButtons(ws, fullSheetScan: true);
                try { if (RibbonController.IsAnnotationMode) AnnotationManager.EnableAnnotationOverlays(ws); } catch { }
                AddIn.SyncSweeperCount(ws);
            }
            catch (Exception ex)
            {
                Logger.LogException("UndoManager.Undo", ex);
            }
            finally
            {
                IsApplying = false;
                RegisterExcelUndoRedo(app);
                RibbonController.RefreshUndoRedo();
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("UndoManager.Undo Outer", ex);
            IsApplying = false;
            if (app != null) RegisterExcelUndoRedo(app);
            RibbonController.RefreshUndoRedo();
        }
    }

    [ExcelCommand(Name = "PhotoReport_Redo")]
    public static void Redo()
    {
        if (IsApplying || _redoStack.Count == 0) return;

        dynamic? app = null;
        try
        {
            app = ExcelDnaUtil.Application;
            if (app == null) return;

            UndoEntry entry = _redoStack.Pop();

            dynamic? ws = ResolveSheet(app, entry.WorkbookName, entry.SheetName);
            if (ws == null)
            {
                RegisterExcelUndoRedo(app);
                RibbonController.RefreshUndoRedo();
                return;
            }

            _undoStack.AddLast(entry);
            while (_undoStack.Count > MaxHistory)
                _undoStack.RemoveFirst();

            IsApplying = true;
            try
            {
                ApplyStyleChanges(ws, entry.StyleChanges, undo: false);

                foreach (PhotoSnapshot p in entry.RemovedPhotos)
                    PhotoManager.DeleteShapeByName(ws, p.ShapeName);

                foreach (AnnotationDelta ad in entry.RemovedAnnotations)
                    AnnotationManager.RemoveAnnotationsFromPhoto(ws, ad.OwnerPhotoName, ad.Annotations);

                foreach (PhotoMove m in entry.MovedPhotos)
                    PhotoManager.RepositionPhotoByName(ws, m.ShapeName, m.NewL, m.NewT, m.NewW, m.NewH);

                foreach (PhotoSnapshot p in entry.AddedPhotos)
                    PhotoManager.RestorePhotoSnapshot(ws, p);

                foreach (AnnotationDelta ad in entry.AddedAnnotations)
                    AnnotationManager.AddAnnotationsToPhoto(ws, ad.OwnerPhotoName, ad.Annotations);

                PhotoManager.SyncPlusButtons(ws, fullSheetScan: true);
                try { if (RibbonController.IsAnnotationMode) AnnotationManager.EnableAnnotationOverlays(ws); } catch { }
                AddIn.SyncSweeperCount(ws);
            }
            catch (Exception ex)
            {
                Logger.LogException("UndoManager.Redo", ex);
            }
            finally
            {
                IsApplying = false;
                RegisterExcelUndoRedo(app);
                RibbonController.RefreshUndoRedo();
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("UndoManager.Redo Outer", ex);
            IsApplying = false;
            if (app != null) RegisterExcelUndoRedo(app);
            RibbonController.RefreshUndoRedo();
        }
    }

    private static dynamic? ResolveSheet(dynamic app, string workbookName, string sheetName)
    {
        if (string.IsNullOrEmpty(sheetName)) return null;

        if (!string.IsNullOrEmpty(workbookName))
        {
            try
            {
                return app.Workbooks.Item(workbookName).Worksheets.Item(sheetName);
            }
            catch { }
        }

        try
        {
            dynamic workbooks = app.Workbooks;
            int wbCount = (int)workbooks.Count;
            for (int w = 1; w <= wbCount; w++)
            {
                dynamic wb = workbooks.Item(w);
                string curWbName = string.Empty;
                try { curWbName = (string)wb.Name ?? string.Empty; } catch { }
                if (!string.IsNullOrEmpty(workbookName) &&
                    !string.Equals(curWbName, workbookName, StringComparison.OrdinalIgnoreCase))
                    continue;

                try
                {
                    dynamic sheets = wb.Worksheets;
                    int sCount = (int)sheets.Count;
                    for (int s = 1; s <= sCount; s++)
                    {
                        dynamic ws = sheets.Item(s);
                        if (string.Equals((string)ws.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                            return ws;
                    }
                }
                catch { }
            }
        }
        catch { }

        return null;
    }

    private static void ApplyStyleChanges(dynamic ws, List<CellStyleChange> changes, bool undo)
    {
        if (changes.Count == 0) return;

        foreach (CellStyleChange sc in changes)
        {
            try
            {
                string styleName = undo ? sc.OldStyleName : sc.NewStyleName;
                if (string.IsNullOrEmpty(styleName)) styleName = "Normal";

                if (string.Equals(styleName, StyleManager.StylePhoto, StringComparison.OrdinalIgnoreCase))
                    StyleManager.EnsurePhotoStyle(ws.Parent);
                else if (string.Equals(styleName, StyleManager.StyleDetailPhoto, StringComparison.OrdinalIgnoreCase))
                    StyleManager.EnsureDetailPhotoStyle(ws.Parent);

                ws.Range(sc.Address).Style = styleName;
            }
            catch (Exception ex)
            {
                Logger.LogException($"UndoManager.ApplyStyleChanges ({sc.Address})", ex);
            }
        }
    }
}
