namespace SKSB_App.ScheduleManager;

using System.Globalization;
using ExcelDna.Integration;
using PdfSharp.Drawing;
using PdfSharp.Fonts;
using PdfSharp.Pdf;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileTree;
using SKSB_App.Core.ThumbprintSync;
using SKSB_App.Core.Types;

/// <summary>Builds a compact daily PDF of Thumbprint terminal punches, uploads it, and links it on the punch rows.</summary>
internal static class ThumbprintProofExporter
{
    private static readonly object FontLock = new();

    internal static async Task<int> ExportAndAttachAsync(
        IReadOnlyCollection<AttendanceEntry> allThumbprintEntries,
        IReadOnlyCollection<DateOnly> affectedWorkingDates,
        Func<DateOnly, TimeOnly> dayStartFor,
        CancellationToken ct = default)
    {
        int uploaded = 0;
        EnsureFontResolver();

        foreach (var workDate in affectedWorkingDates.Distinct().OrderBy(d => d))
        {
            string? tempDir = null;
            try
            {
                ct.ThrowIfCancellationRequested();
                var dayEntries = allThumbprintEntries
                    .Where(e => e.Source == AttendanceSource.Thumbprint && DeviceSyncManager.WorkingDate(e.Date, e.Time, dayStartFor) == workDate)
                    .GroupBy(e => (e.Date, e.Time, e.StaffID, e.EntryType))
                    .Select(g => g.First())
                    .OrderBy(e => e.Date).ThenBy(e => e.Time).ThenBy(e => e.StaffID).ThenBy(e => e.EntryType)
                    .ToList();
                if (dayEntries.Count == 0) continue;

                string fileName = $"Thumbprint_{workDate:yyyy-MM-dd}.pdf";
                string targetFolder = $"AttendanceProofs/{workDate:yyyy}/{workDate:yyyy-MM}/{workDate:yyyy-MM-dd}";
                string relativeProofPath = $"{workDate:yyyy}/{workDate:yyyy-MM}/{workDate:yyyy-MM-dd}/{fileName}";

                tempDir = Path.Combine(Path.GetTempPath(), "SKSB_Print", "ThumbprintProof_" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tempDir);
                string localPdfPath = Path.Combine(tempDir, fileName);
                RenderPdf(localPdfPath, workDate, dayEntries);

                await FileTreeClient.UploadFilesAsync("schedule", new[] { (localPdfPath, fileName) },
                    targetFolder: targetFolder, autoEvaluate: false, replaceExisting: true, ct: ct).ConfigureAwait(false);
                ServerDispatcher.AttachThumbprintProofLinks(dayEntries, relativeProofPath);
                uploaded++;
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ThumbprintProof] {workDate:yyyy-MM-dd} skipped: {ex.Message}");
            }
            finally
            {
                if (tempDir != null) { try { Directory.Delete(tempDir, true); } catch { } }
            }
        }

        if (uploaded > 0)
            ExcelAsyncUtil.QueueAsMacro(() => { try { FileTreeTaskPaneManager.RefreshActiveIfVisible(); } catch { } });
        return uploaded;
    }

    // =========================================================================
    // PDF rendering
    // =========================================================================
    private static void RenderPdf(string path, DateOnly workDate, List<AttendanceEntry> entries)
    {
        const double margin = 36, rowH = 16, headH = 20;
        string[] headers = { "#", "Staff ID", "Staff Name", "Punch Date", "Punch Time", "Entry Type", "Working Date" };
        double[] widths = { 28, 52, 140, 74, 70, 70, 76 };

        using var doc = new PdfDocument();
        doc.Info.Title = $"Thumbprint Terminal Log {workDate:yyyy-MM-dd}";
        var fTitle = new XFont("Arial", 14, XFontStyleEx.Bold);
        var fSub = new XFont("Arial", 8, XFontStyleEx.Regular);
        var fHead = new XFont("Arial", 8.5, XFontStyleEx.Bold);
        var fBody = new XFont("Arial", 8, XFontStyleEx.Regular);

        var pageSize = PdfSharp.PageSize.A4;
        var probe = doc.AddPage(); probe.Size = pageSize; probe.Orientation = PdfSharp.PageOrientation.Portrait;
        double pageW = probe.Width.Point, pageH = probe.Height.Point;
        doc.Pages.Remove(probe);

        double firstTop = margin + 44, otherTop = margin;
        double bottom = pageH - margin - 18;
        int idx = 0, pageCount = 0;
        var pages = new List<XGraphics>();

        while (idx < entries.Count || pageCount == 0)
        {
            var page = doc.AddPage(); page.Size = pageSize; page.Orientation = PdfSharp.PageOrientation.Portrait;
            var gfx = XGraphics.FromPdfPage(page);
            pages.Add(gfx);
            pageCount++;
            double y = otherTop;
            if (pageCount == 1)
            {
                gfx.DrawString($"Thumbprint Terminal Log — {workDate:yyyy-MM-dd}", fTitle, XBrushes.Black, new XRect(margin, margin, pageW - 2 * margin, 20), XStringFormats.CenterLeft);
                gfx.DrawString($"Terminal: {DeviceSyncManager.DefaultIp}:{DeviceSyncManager.DefaultPort}  |  Exported: {DateTime.Now:yyyy-MM-dd HH:mm:ss}  |  Punches: {entries.Count}",
                    fSub, XBrushes.DimGray, new XRect(margin, margin + 22, pageW - 2 * margin, 14), XStringFormats.CenterLeft);
                y = firstTop;
            }

            // column header
            gfx.DrawRectangle(new XSolidBrush(XColor.FromArgb(226, 232, 240)), margin, y, widths.Sum(), headH);
            double x = margin;
            for (int c = 0; c < headers.Length; c++)
            {
                gfx.DrawString(headers[c], fHead, XBrushes.Black, new XRect(x + 3, y, widths[c] - 6, headH), XStringFormats.CenterLeft);
                x += widths[c];
            }
            y += headH;

            int row = 0;
            while (idx < entries.Count && y + rowH <= bottom)
            {
                var e = entries[idx];
                if (row % 2 == 1) gfx.DrawRectangle(new XSolidBrush(XColor.FromArgb(246, 248, 251)), margin, y, widths.Sum(), rowH);
                var staff = Roster.FindAttendanceStaff(e.StaffID);
                string name = staff?.ShortName is { Length: > 0 } sn ? sn : (staff?.FullName ?? string.Empty);
                string[] cells =
                {
                    (idx + 1).ToString(CultureInfo.InvariantCulture), e.StaffID.ToString(CultureInfo.InvariantCulture), name,
                    e.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), e.Time.ToString("HH:mm:ss", CultureInfo.InvariantCulture),
                    e.EntryType.ToString(), workDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                };
                x = margin;
                for (int c = 0; c < cells.Length; c++)
                {
                    gfx.DrawString(cells[c], fBody, XBrushes.Black, new XRect(x + 3, y, widths[c] - 6, rowH), XStringFormats.CenterLeft);
                    x += widths[c];
                }
                y += rowH;
                gfx.DrawLine(new XPen(XColor.FromArgb(210, 214, 220), 0.4), margin, y, margin + widths.Sum(), y);
                idx++; row++;
            }
            if (entries.Count == 0) break;
        }

        for (int i = 0; i < pages.Count; i++)
        {
            pages[i].DrawString($"Page {i + 1} of {pages.Count}", fSub, XBrushes.DimGray,
                new XRect(margin, pageH - margin - 12, pageW - 2 * margin, 12), XStringFormats.CenterRight);
            pages[i].Dispose();
        }
        doc.Save(path);
    }

    // =========================================================================
    // Font resolver (PDFsharp Core build has no GDI font lookup)
    // =========================================================================
    private static void EnsureFontResolver()
    {
        lock (FontLock)
        {
            if (GlobalFontSettings.FontResolver == null)
                GlobalFontSettings.FontResolver = new WindowsFontResolver();
        }
    }

    private sealed class WindowsFontResolver : IFontResolver
    {
        private static readonly string FontsDir = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);

        public FontResolverInfo? ResolveTypeface(string familyName, bool isBold, bool isItalic) =>
            new FontResolverInfo(isBold ? "bold" : "regular");

        public byte[]? GetFont(string faceName)
        {
            bool bold = faceName == "bold";
            string[] candidates = bold ? new[] { "arialbd.ttf", "segoeuib.ttf" } : new[] { "arial.ttf", "segoeui.ttf" };
            foreach (var f in candidates)
            {
                var p = Path.Combine(FontsDir, f);
                if (File.Exists(p)) return File.ReadAllBytes(p);
            }
            var any = Directory.Exists(FontsDir) ? Directory.EnumerateFiles(FontsDir, "*.ttf").FirstOrDefault() : null;
            return any != null ? File.ReadAllBytes(any) : null;
        }
    }
}
