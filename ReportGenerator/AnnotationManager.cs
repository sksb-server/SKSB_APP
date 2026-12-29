namespace SKSB_App.ReportGenerator;

using SKSB_App.Core.Localization;
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using ExcelDna.Integration;

// Photo & Markup annotations

public static class AnnotationManager
{
    public const string OverlayPrefix = "ANN_OVL_";
    /// <summary>Overlay prefix used by the legacy iJob_Report_Generator add-in.</summary>
    public const string LegacyOverlayPrefix = "ANNOTATION_OVERLAY_";
    public const string ArrowPrefix = "ANNOTATION_ARROW_";
    public const string TextPrefix = "ANNOTATION_TXT_";
    private const int RedRgb = 255 | (0 << 8) | (0 << 16);

    [StructLayout(LayoutKind.Sequential)]
    private struct POINT
    {
        public int X;
        public int Y;
    }

    [DllImport("user32.dll")]
    private static extern bool GetCursorPos(out POINT lpPoint);

    public static bool IsOverlayName(string name) =>
        name.StartsWith(OverlayPrefix, StringComparison.OrdinalIgnoreCase) ||
        name.StartsWith(LegacyOverlayPrefix, StringComparison.OrdinalIgnoreCase);

    public static void EnableAnnotationOverlays(dynamic ws)
    {
        ClearAnnotationOverlays(ws);
        try
        {
            int count = ws.Shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic s = ws.Shapes.Item(i);
                string name = (string)s.Name;

                if (IsOverlayName(name) ||
                    name.StartsWith(ArrowPrefix, StringComparison.OrdinalIgnoreCase) ||
                    name.StartsWith(TextPrefix, StringComparison.OrdinalIgnoreCase) ||
                    PhotoManager.IsTransientPlaceholderName(name) ||
                    name.StartsWith(PhotoManager.AddAnotherButtonPrefix, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                int shapeType = 0;
                try { shapeType = (int)s.Type; } catch { }

                // 6 = msoGroup, 11 = msoLinkedPicture, 13 = msoPicture
                if (shapeType == 6 || shapeType == 11 || shapeType == 13)
                {
                    double left = (double)s.Left;
                    double top = (double)s.Top;
                    double width = (double)s.Width;
                    double height = (double)s.Height;

                    dynamic overlay = ws.Shapes.AddShape(1, (float)left, (float)top, (float)width, (float)height);
                    overlay.Name = $"{OverlayPrefix}{name}";
                    overlay.OnAction = "OnPhotoAnnotationClicked";
                    overlay.Fill.Visible = -1;
                    overlay.Fill.Solid();
                    overlay.Fill.Transparency = 1.0f;
                    overlay.Line.Visible = 0;
                    overlay.Placement = 1;

                    try { overlay.DrawingObject.PrintObject = false; } catch { }
                }
            }
        }
        catch { }
    }

    public static void ClearAnnotationOverlays(dynamic ws)
    {
        try
        {
            for (int i = ws.Shapes.Count; i >= 1; i--)
            {
                dynamic s = ws.Shapes.Item(i);
                string name = (string)s.Name;
                if (IsOverlayName(name))
                {
                    s.Delete();
                }
            }
        }
        catch { }
    }

    [ExcelCommand(Name = "OnPhotoAnnotationClicked")]
    public static void OnPhotoAnnotationClicked()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            string callerOverlayName = app.Caller as string ?? string.Empty;
            dynamic ws = app.ActiveSheet;
            if (string.IsNullOrEmpty(callerOverlayName)) return;

            string targetShapeName;
            if (callerOverlayName.StartsWith(LegacyOverlayPrefix, StringComparison.OrdinalIgnoreCase))
                targetShapeName = callerOverlayName.Substring(LegacyOverlayPrefix.Length);
            else if (callerOverlayName.StartsWith(OverlayPrefix, StringComparison.OrdinalIgnoreCase))
                targetShapeName = callerOverlayName.Substring(OverlayPrefix.Length);
            else
                return;
            if (string.IsNullOrEmpty(targetShapeName)) return;
            dynamic? underlyingShape = null;
            try { underlyingShape = ws.Shapes.Item(targetShapeName); } catch { }

            if (underlyingShape == null)
            {
                // Application.Caller truncates names to 30 chars, so the suffix may be cut: match by prefix.
                try
                {
                    int n = (int)ws.Shapes.Count;
                    for (int i = 1; i <= n && underlyingShape == null; i++)
                    {
                        dynamic cand = ws.Shapes.Item(i);
                        string sName = (string)cand.Name;
                        if (IsOverlayName(sName)) continue;
                        if (sName.StartsWith(targetShapeName, StringComparison.OrdinalIgnoreCase)) underlyingShape = cand;
                    }
                }
                catch { }
                if (underlyingShape == null) return;
                targetShapeName = (string)underlyingShape.Name; // full name, needed for regrouping
            }

            double imgL = (double)underlyingShape.Left;
            double imgT = (double)underlyingShape.Top;
            double imgW = (double)underlyingShape.Width;
            double imgH = (double)underlyingShape.Height;

            float clickX = (float)(imgL + (imgW * 0.5));
            float clickY = (float)(imgT + (imgH * 0.5));

            if (GetCursorPos(out POINT cursorPt))
            {
                try
                {
                    dynamic win = app.ActiveWindow;
                    dynamic pane = win.ActivePane;
                    int imgScreenLeft = pane.PointsToScreenPixelsX((int)imgL);
                    int imgScreenTop = pane.PointsToScreenPixelsY((int)imgT);
                    int imgScreenRight = pane.PointsToScreenPixelsX((int)(imgL + imgW));
                    int imgScreenBottom = pane.PointsToScreenPixelsY((int)(imgT + imgH));

                    double screenW = imgScreenRight - imgScreenLeft;
                    double screenH = imgScreenBottom - imgScreenTop;

                    if (screenW > 0 && screenH > 0)
                    {
                        double ratioX = (cursorPt.X - imgScreenLeft) / screenW;
                        double ratioY = (cursorPt.Y - imgScreenTop) / screenH;
                        ratioX = Math.Max(0.04, Math.Min(ratioX, 0.96));
                        ratioY = Math.Max(0.04, Math.Min(ratioY, 0.96));

                        clickX = (float)(imgL + (ratioX * imgW));
                        clickY = (float)(imgT + (ratioY * imgH));
                    }
                }
                catch { }
            }

            float arrowLen = 28f;
            float tailX = clickX + arrowLen;
            float tailY = clickY - arrowLen;

            if (tailX > (float)(imgL + imgW - 60.0)) tailX = clickX - arrowLen;
            if (tailY < (float)(imgT + 25.0)) tailY = clickY + arrowLen;

            dynamic arrow = ws.Shapes.AddLine(tailX, tailY, clickX, clickY);
            string arrowName = $"{ArrowPrefix}{DateTime.Now.Ticks}";
            arrow.Name = arrowName;
            arrow.Placement = 2;

            dynamic arrowLine = arrow.Line;
            arrowLine.Visible = -1;
            arrowLine.ForeColor.RGB = RedRgb;
            arrowLine.Weight = 2.0f;
            arrowLine.EndArrowheadStyle = 3;
            arrowLine.EndArrowheadLength = 2;
            arrowLine.EndArrowheadWidth = 2;

            float boxW = 75f;
            float boxH = 20f;
            float boxL = (tailX >= clickX) ? tailX + 2f : tailX - boxW - 2f;
            float boxT = tailY - (boxH / 2f);

            boxL = (float)Math.Max(imgL + 4.0, Math.Min(boxL, imgL + imgW - boxW - 4.0));
            boxT = (float)Math.Max(imgT + 4.0, Math.Min(boxT, imgT + imgH - boxH - 4.0));

            dynamic box = ws.Shapes.AddShape(1, boxL, boxT, boxW, boxH);
            string boxName = $"{TextPrefix}{DateTime.Now.Ticks}";
            box.Name = boxName;
            box.Placement = 2;
            box.Fill.Visible = -1;
            box.Fill.Solid();
            box.Fill.ForeColor.RGB = 16777215;
            box.Line.Visible = -1;
            box.Line.ForeColor.RGB = RedRgb;
            box.Line.Weight = 1.0f;

            box.DrawingObject.Text = Loc.T("report.annot.placeholder");
            box.DrawingObject.Font.Name = "Segoe UI";
            box.DrawingObject.Font.Size = 8.5;
            box.DrawingObject.Font.Bold = true;
            box.DrawingObject.Font.Color = RedRgb;
            box.DrawingObject.HorizontalAlignment = -4108;
            box.DrawingObject.VerticalAlignment = -4108;

            AnnotationSnapshot? arrowSnap = CaptureAnnotationSnapshot(arrow);
            AnnotationSnapshot? boxSnap = CaptureAnnotationSnapshot(box);

            RegroupAnnotationWithPhoto(ws, targetShapeName, arrowName, boxName);
            EnableAnnotationOverlays(ws);
            AddIn.SyncSweeperCount(ws);

            var addedList = new List<AnnotationSnapshot>();
            if (arrowSnap != null) addedList.Add(arrowSnap);
            if (boxSnap != null) addedList.Add(boxSnap);
            if (addedList.Count > 0)
            {
                UndoEntry entry = UndoManager.CreateEntry(ws, Loc.T("report.annot.undo.add"));
                entry.AddedAnnotations.Add(new AnnotationDelta
                {
                    OwnerPhotoName = targetShapeName,
                    Annotations = addedList
                });
                UndoManager.Record(app, entry);
            }
        }
        catch { }
    }

    private static void RegroupAnnotationWithPhoto(dynamic ws, string photoShapeName, string arrowName, string boxName)
    {
        try
        {
            dynamic target = ws.Shapes.Item(photoShapeName);
            var shapeNamesToGroup = new List<string> { arrowName, boxName };

            int type = 0;
            try { type = (int)target.Type; } catch { }

            if (type == 6)
            {
                dynamic groupItems = target.GroupItems;
                int childCount = groupItems.Count;
                for (int c = 1; c <= childCount; c++)
                {
                    shapeNamesToGroup.Add((string)groupItems.Item(c).Name);
                }
                target.Ungroup();
            }
            else
            {
                shapeNamesToGroup.Add(photoShapeName);
            }

            dynamic range = ws.Shapes.Range(shapeNamesToGroup.ToArray());
            dynamic newGroup = range.Group();
            newGroup.Placement = 2;
            newGroup.Name = photoShapeName;
        }
        catch { }
    }

    internal static bool IsAnnotationName(string name) =>
        name.StartsWith(ArrowPrefix, StringComparison.OrdinalIgnoreCase) ||
        name.StartsWith(TextPrefix, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Removes annotation arrows/notes only from photos inside the currently selected cell(s).
    /// Photos and PHOTO_META_ badges are preserved; groups are ungrouped, cleaned, and re-grouped.
    /// </summary>
    public static void ClearSelectedCellAnnotations()
    {
        dynamic? app = null;
        dynamic? ws = null;
        UndoEntry? entry = null;
        var removedOrphans = new List<AnnotationSnapshot>();
        try
        {
            app = ExcelDnaUtil.Application;
            ws = app.ActiveSheet;
            if (ws == null) return;
            var rects = PhotoManager.GetSelectedRects(app);
            if (rects.Count == 0) return;

            entry = UndoManager.CreateEntry(ws, Loc.T("report.annot.undo.clear"));

            // Reverse pass: ungrouping/regrouping only shifts indexes above the current one.
            for (int i = (int)ws.Shapes.Count; i >= 1; i--)
            {
                try
                {
                    dynamic s = ws.Shapes.Item(i);
                    string name = (string)s.Name;
                    if (IsOverlayName(name)) continue;
                    if (!PhotoManager.CenterInRects(s, rects)) continue;

                    int type = 0;
                    try { type = (int)s.Type; } catch { }

                    if (type == 6)
                    {
                        if (PhotoManager.IsPhotoShape(s)) ClearAnnotationsInGroup(ws, s, name, entry);
                    }
                    else if (IsAnnotationName(name))
                    {
                        // Orphaned (ungrouped) annotation sitting in the selected cell.
                        AnnotationSnapshot? snap = CaptureAnnotationSnapshot(s);
                        if (snap != null) removedOrphans.Add(snap);
                        try { s.Delete(); } catch { }
                    }
                }
                catch (Exception ex) { Logger.LogException("ClearSelectedCellAnnotations item", ex); }
            }

            if (removedOrphans.Count > 0)
            {
                entry.RemovedAnnotations.Add(new AnnotationDelta
                {
                    OwnerPhotoName = null,
                    Annotations = removedOrphans
                });
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("ClearSelectedCellAnnotations Error", ex);
        }
        finally
        {
            if (ws != null)
            {
                try
                {
                    // Overlays are keyed to photo names; rebuild them if the pointer mode is on.
                    ClearAnnotationOverlays(ws);
                    if (RibbonController.IsAnnotationMode) EnableAnnotationOverlays(ws);
                }
                catch { }
                AddIn.SyncSweeperCount(ws);
            }
            if (entry != null && entry.HasChanges && (object?)app != null)
                UndoManager.Record(app, entry);
        }
    }

    private static void ClearAnnotationsInGroup(dynamic ws, dynamic group, string groupName, UndoEntry? entry = null)
    {
        var keep = new List<string>();
        var remove = new List<string>();
        var captured = new List<AnnotationSnapshot>();
        try
        {
            dynamic items = group.GroupItems;
            int n = (int)items.Count;
            for (int c = 1; c <= n; c++)
            {
                try
                {
                    dynamic gi = items.Item(c);
                    string cName = (string)gi.Name;
                    if (IsAnnotationName(cName))
                    {
                        remove.Add(cName);
                        if (entry != null)
                        {
                            AnnotationSnapshot? snap = CaptureAnnotationSnapshot(gi);
                            if (snap != null) captured.Add(snap);
                        }
                    }
                    else
                    {
                        keep.Add(cName);
                    }
                }
                catch { }
            }
        }
        catch { return; }

        if (remove.Count == 0) return;

        try { group.Ungroup(); }
        catch (Exception ex) { Logger.LogException("Ungroup annotation group", ex); return; }

        foreach (var name in remove)
        {
            try { ws.Shapes.Item(name).Delete(); } catch { }
        }

        if (keep.Count > 1)
        {
            try
            {
                dynamic newGroup = ws.Shapes.Range(keep.ToArray()).Group();
                try { newGroup.Name = groupName; } catch { }
                try { newGroup.Placement = 2; } catch { }
            }
            catch (Exception ex) { Logger.LogException("Regroup after annotation clear", ex); }
        }

        if (entry != null && captured.Count > 0)
        {
            entry.RemovedAnnotations.Add(new AnnotationDelta
            {
                OwnerPhotoName = groupName,
                Annotations = captured
            });
        }
    }

    // ------------------------------------------------------------ Undo / Redo helpers

    internal static AnnotationSnapshot? CaptureAnnotationSnapshot(dynamic shape)
    {
        try
        {
            string name = (string)shape.Name;
            if (!IsAnnotationName(name)) return null;

            bool isArrow = name.StartsWith(ArrowPrefix, StringComparison.OrdinalIgnoreCase);
            var snap = new AnnotationSnapshot
            {
                IsArrow = isArrow,
                Name = name,
                Left = (double)shape.Left,
                Top = (double)shape.Top,
                Width = (double)shape.Width,
                Height = (double)shape.Height
            };

            if (isArrow)
            {
                try { snap.FlipHorizontal = (int)shape.HorizontalFlip == -1; } catch { }
                try { snap.FlipVertical = (int)shape.VerticalFlip == -1; } catch { }
            }
            else
            {
                try { snap.Text = (string)shape.DrawingObject.Text ?? string.Empty; } catch { }
            }
            return snap;
        }
        catch (Exception ex)
        {
            Logger.LogException("AnnotationManager.CaptureAnnotationSnapshot", ex);
            return null;
        }
    }

    internal static dynamic? CreateAnnotationShape(dynamic ws, AnnotationSnapshot snap)
    {
        try
        {
            if (snap.IsArrow)
            {
                float beginX = (float)(snap.FlipHorizontal ? snap.Left + snap.Width : snap.Left);
                float endX = (float)(snap.FlipHorizontal ? snap.Left : snap.Left + snap.Width);
                float beginY = (float)(snap.FlipVertical ? snap.Top + snap.Height : snap.Top);
                float endY = (float)(snap.FlipVertical ? snap.Top : snap.Top + snap.Height);

                dynamic arrow = ws.Shapes.AddLine(beginX, beginY, endX, endY);
                if (!string.IsNullOrEmpty(snap.Name))
                {
                    try { arrow.Name = snap.Name; } catch { }
                }
                arrow.Placement = 2;

                dynamic arrowLine = arrow.Line;
                arrowLine.Visible = -1;
                arrowLine.ForeColor.RGB = RedRgb;
                arrowLine.Weight = 2.0f;
                arrowLine.EndArrowheadStyle = 3;
                arrowLine.EndArrowheadLength = 2;
                arrowLine.EndArrowheadWidth = 2;
                return arrow;
            }
            else
            {
                float w = (float)Math.Max(1.0, snap.Width);
                float h = (float)Math.Max(1.0, snap.Height);
                dynamic box = ws.Shapes.AddShape(1, (float)snap.Left, (float)snap.Top, w, h);
                if (!string.IsNullOrEmpty(snap.Name))
                {
                    try { box.Name = snap.Name; } catch { }
                }
                box.Placement = 2;
                box.Fill.Visible = -1;
                box.Fill.Solid();
                box.Fill.ForeColor.RGB = 16777215;
                box.Line.Visible = -1;
                box.Line.ForeColor.RGB = RedRgb;
                box.Line.Weight = 1.0f;

                box.DrawingObject.Text = string.IsNullOrEmpty(snap.Text) ? Loc.T("report.annot.placeholder") : snap.Text;
                box.DrawingObject.Font.Name = "Segoe UI";
                box.DrawingObject.Font.Size = 8.5;
                box.DrawingObject.Font.Bold = true;
                box.DrawingObject.Font.Color = RedRgb;
                box.DrawingObject.HorizontalAlignment = -4108;
                box.DrawingObject.VerticalAlignment = -4108;
                return box;
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("AnnotationManager.CreateAnnotationShape", ex);
            return null;
        }
    }

    internal static void AddAnnotationsToPhoto(dynamic ws, string? ownerPhotoName, List<AnnotationSnapshot> annotations)
    {
        if (annotations == null || annotations.Count == 0) return;

        var createdNames = new List<string>();
        foreach (AnnotationSnapshot snap in annotations)
        {
            dynamic? created = CreateAnnotationShape(ws, snap);
            if (created != null)
            {
                try { createdNames.Add((string)created.Name); } catch { }
            }
        }

        if (createdNames.Count == 0 || string.IsNullOrEmpty(ownerPhotoName)) return;

        dynamic? target = null;
        try { target = ws.Shapes.Item(ownerPhotoName); } catch { }
        if (target == null) return;

        var shapeNamesToGroup = new List<string>(createdNames);
        int type = 0;
        try { type = (int)target.Type; } catch { }

        bool ungrouped = false;
        try
        {
            if (type == 6)
            {
                dynamic groupItems = target.GroupItems;
                int childCount = (int)groupItems.Count;
                for (int c = 1; c <= childCount; c++)
                {
                    try { shapeNamesToGroup.Add((string)groupItems.Item(c).Name); } catch { }
                }
                target.Ungroup();
                ungrouped = true;
            }
            else
            {
                shapeNamesToGroup.Add(ownerPhotoName!);
            }
        }
        catch (Exception ex)
        {
            Logger.LogException("AddAnnotationsToPhoto prepare", ex);
            if (!ungrouped) return;
        }
        finally
        {
            try
            {
                var existing = new List<string>();
                foreach (string name in shapeNamesToGroup)
                {
                    try { var probe = ws.Shapes.Item(name); existing.Add(name); } catch { }
                }
                if (existing.Count > 1)
                {
                    dynamic newGroup = ws.Shapes.Range(existing.ToArray()).Group();
                    try { newGroup.Placement = 2; } catch { }
                    try { newGroup.Name = ownerPhotoName; } catch { }
                }
            }
            catch (Exception ex) { Logger.LogException("AddAnnotationsToPhoto regroup", ex); }
        }
    }

    internal static void RemoveAnnotationsFromPhoto(dynamic ws, string? ownerPhotoName, List<AnnotationSnapshot> annotations)
    {
        if (annotations == null || annotations.Count == 0) return;

        var targetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (AnnotationSnapshot snap in annotations)
        {
            if (!string.IsNullOrEmpty(snap.Name)) targetNames.Add(snap.Name);
        }
        if (targetNames.Count == 0) return;

        if (!string.IsNullOrEmpty(ownerPhotoName))
        {
            dynamic? owner = null;
            try { owner = ws.Shapes.Item(ownerPhotoName); } catch { }
            if (owner != null)
            {
                int type = 0;
                try { type = (int)owner.Type; } catch { }
                if (type == 6)
                {
                    var keep = new List<string>();
                    var remove = new List<string>();
                    try
                    {
                        dynamic items = owner.GroupItems;
                        int n = (int)items.Count;
                        for (int c = 1; c <= n; c++)
                        {
                            try
                            {
                                string cName = (string)items.Item(c).Name;
                                (targetNames.Contains(cName) ? remove : keep).Add(cName);
                            }
                            catch { }
                        }
                    }
                    catch { }

                    if (remove.Count > 0)
                    {
                        bool ungrouped = false;
                        try
                        {
                            owner.Ungroup();
                            ungrouped = true;
                            foreach (string rName in remove)
                            {
                                try { ws.Shapes.Item(rName).Delete(); } catch { }
                            }
                        }
                        catch (Exception ex) { Logger.LogException("RemoveAnnotationsFromPhoto ungroup", ex); }
                        finally
                        {
                            if (ungrouped)
                            {
                                try
                                {
                                    var existing = new List<string>();
                                    foreach (string kName in keep)
                                    {
                                        try { var probe = ws.Shapes.Item(kName); existing.Add(kName); } catch { }
                                    }
                                    if (existing.Count > 1)
                                    {
                                        dynamic newGroup = ws.Shapes.Range(existing.ToArray()).Group();
                                        try { newGroup.Name = ownerPhotoName; } catch { }
                                        try { newGroup.Placement = 2; } catch { }
                                    }
                                    else if (existing.Count == 1)
                                    {
                                        try { ws.Shapes.Item(existing[0]).Placement = 2; } catch { }
                                    }
                                }
                                catch (Exception ex) { Logger.LogException("RemoveAnnotationsFromPhoto regroup", ex); }
                            }
                        }
                    }
                }
            }
        }

        // Also delete any matching ungrouped/orphaned shapes.
        try
        {
            for (int i = (int)ws.Shapes.Count; i >= 1; i--)
            {
                try
                {
                    dynamic s = ws.Shapes.Item(i);
                    string sName = (string)s.Name;
                    if (targetNames.Contains(sName))
                        s.Delete();
                }
                catch { }
            }
        }
        catch { }
    }
}
