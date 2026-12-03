namespace SKSB_App.Core.Integration.Ai;

using System.Drawing;
using System.Drawing.Imaging;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using SKSB_App.Core.Diagnostics;

/// <summary>
/// Splits multi-document imports: PDF page subsets (PDFsharp) and multi-receipt photo crops (GDI+).
/// Output goes to a per-batch folder under %LOCALAPPDATA%\SKSB_App\Temp\SplitImports.
/// </summary>
public static class DocumentSplitter
{
    private static readonly string TempRoot = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App", "Temp", "SplitImports");

    /// <summary>Creates a unique batch folder and best-effort prunes batch folders older than 7 days.</summary>
    public static string CreateBatchFolder()
    {
        Directory.CreateDirectory(TempRoot);
        try
        {
            var cutoff = DateTime.UtcNow.AddDays(-7);
            foreach (string dir in Directory.GetDirectories(TempRoot))
            {
                try { if (Directory.GetCreationTimeUtc(dir) < cutoff) Directory.Delete(dir, true); }
                catch { /* best effort */ }
            }
        }
        catch { /* best effort */ }

        string path = Path.Combine(TempRoot, $"{DateTime.Now:yyyyMMdd_HHmmss}_{Guid.NewGuid().ToString("N")[..8]}");
        Directory.CreateDirectory(path);
        return path;
    }

    /// <summary>"p1", "p2-4" (contiguous) or "p1_3" (non-contiguous).</summary>
    public static string FormatPageSuffix(IReadOnlyList<int> pages)
    {
        var p = pages.Distinct().OrderBy(x => x).ToList();
        if (p.Count == 0) return "p0";
        if (p.Count == 1) return $"p{p[0]}";
        bool contiguous = p[^1] - p[0] == p.Count - 1;
        return contiguous ? $"p{p[0]}-{p[^1]}" : "p" + string.Join("_", p);
    }

    /// <summary>Copies the given 1-based pages into a new PDF; null when nothing valid or on any failure.</summary>
    public static string? TrySplitPdfPages(string sourcePdfPath, IReadOnlyList<int> oneBasedPages, string outputDir, string fileSuffix)
    {
        try
        {
            using var input = PdfReader.Open(sourcePdfPath, PdfDocumentOpenMode.Import);
            var valid = oneBasedPages.Where(p => p >= 1 && p <= input.PageCount).Distinct().OrderBy(p => p).ToList();
            if (valid.Count == 0) return null;

            using var output = new PdfDocument();
            foreach (int p in valid) output.AddPage(input.Pages[p - 1]);

            string outPath = UniquePath(outputDir, $"{SafeStem(sourcePdfPath)}_{fileSuffix}", ".pdf");
            output.Save(outPath);
            return outPath;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[DocumentSplitter] PDF split of '{Path.GetFileName(sourcePdfPath)}' failed: {ex.Message}");
            return null;
        }
    }

    /// <summary>Crops a normalized [ymin, xmin, ymax, xmax] (0..1000) box from an image; null on any failure.</summary>
    public static string? TryCropImageBox(string sourceImagePath, int[] box2d, string outputDir, string fileSuffix)
    {
        try
        {
            if (box2d == null || box2d.Length != 4) return null;
            int ymin = box2d[0], xmin = box2d[1], ymax = box2d[2], xmax = box2d[3];
            if (ymin < 0 || xmin < 0 || ymax > 1000 || xmax > 1000 || ymin >= ymax || xmin >= xmax
                || ymax - ymin < 20 || xmax - xmin < 20)
                return null;

            using var src = Image.FromFile(sourceImagePath);
            int w = src.Width, h = src.Height;
            double padX = (xmax - xmin) / 1000.0 * w * 0.015;
            double padY = (ymax - ymin) / 1000.0 * h * 0.015;
            int x0 = (int)Math.Max(0, Math.Floor(xmin / 1000.0 * w - padX));
            int y0 = (int)Math.Max(0, Math.Floor(ymin / 1000.0 * h - padY));
            int x1 = (int)Math.Min(w, Math.Ceiling(xmax / 1000.0 * w + padX));
            int y1 = (int)Math.Min(h, Math.Ceiling(ymax / 1000.0 * h + padY));
            if (x1 - x0 < 2 || y1 - y0 < 2) return null;

            var rect = new Rectangle(x0, y0, x1 - x0, y1 - y0);
            using var bmp = new Bitmap(rect.Width, rect.Height);
            bmp.SetResolution(src.HorizontalResolution, src.VerticalResolution);
            using (var g = Graphics.FromImage(bmp))
            {
                g.DrawImage(src, new Rectangle(0, 0, rect.Width, rect.Height), rect, GraphicsUnit.Pixel);
            }

            bool png = string.Equals(Path.GetExtension(sourceImagePath), ".png", StringComparison.OrdinalIgnoreCase);
            string outPath = UniquePath(outputDir, $"{SafeStem(sourceImagePath)}_{fileSuffix}", png ? ".png" : ".jpg");
            if (png)
            {
                bmp.Save(outPath, ImageFormat.Png);
            }
            else
            {
                var codec = ImageCodecInfo.GetImageEncoders().First(c => c.FormatID == ImageFormat.Jpeg.Guid);
                using var ps = new EncoderParameters(1);
                ps.Param[0] = new EncoderParameter(Encoder.Quality, 90L);
                bmp.Save(outPath, codec, ps);
            }
            return outPath;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[DocumentSplitter] Image crop of '{Path.GetFileName(sourceImagePath)}' failed: {ex.Message}");
            return null;
        }
    }

    private static string SafeStem(string path)
    {
        string stem = Path.GetFileNameWithoutExtension(path);
        foreach (char c in Path.GetInvalidFileNameChars()) stem = stem.Replace(c, '_');
        stem = stem.Trim();
        return stem.Length == 0 ? "document" : stem.Length > 80 ? stem[..80] : stem;
    }

    private static string UniquePath(string dir, string stem, string ext)
    {
        Directory.CreateDirectory(dir);
        string path = Path.Combine(dir, stem + ext);
        for (int n = 2; File.Exists(path); n++) path = Path.Combine(dir, $"{stem}_{n}{ext}");
        return path;
    }
}
