namespace SKSB_App.ReportGenerator;

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

// Image processing

public static class ImageProcessor
{
    private const int ExifOrientationId = 0x0112;
    private const int ExifDateOriginalId = 0x9003;
    private const int ExifDateDigitizedId = 0x9004;
    private const int GpsLatRefId = 0x0001, GpsLatId = 0x0002, GpsLonRefId = 0x0003, GpsLonId = 0x0004;

    public static readonly string[] SupportedExtensions = { ".jpg", ".jpeg", ".png", ".bmp", ".webp" };

    public static bool IsSupportedImage(string? path) =>
        !string.IsNullOrEmpty(path) &&
        SupportedExtensions.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase);

    /// <summary>Opens the image through a non-locking stream, runs <paramref name="func"/>, and disposes everything.</summary>
    private static T? WithImage<T>(string filePath, Func<Image, T> func)
    {
        try
        {
            if (!File.Exists(filePath)) return default;
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var img = Image.FromStream(fs, false, false);
            return func(img);
        }
        catch { return default; }
    }

    /// <summary>Returns pixel size; with <paramref name="applyOrientation"/>, width/height are swapped for EXIF orientation 5-8. (0,0) if unreadable.</summary>
    public static (double W, double H) GetImageSize(string filePath, bool applyOrientation = true)
    {
        return WithImage(filePath, img =>
        {
            double w = img.Width, h = img.Height;
            if (applyOrientation)
            {
                int o = ReadOrientation(img);
                if (o >= 5 && o <= 8) (w, h) = (h, w);
            }
            return (w, h);
        });
    }

    private static int ReadOrientation(Image img)
    {
        try
        {
            if (img.PropertyIdList.Contains(ExifOrientationId))
            {
                var p = img.GetPropertyItem(ExifOrientationId);
                if (p?.Value != null && p.Value.Length >= 2) return BitConverter.ToUInt16(p.Value, 0);
            }
        }
        catch { }
        return 1;
    }

    public const int MaxEmbeddedDimension = 1600;

    /// <summary>
    /// If either side exceeds 1600px, writes a downscaled, EXIF-orientation-corrected copy (JPEG q85, or PNG when the
    /// image has transparency) to %TEMP% and returns its path; the caller must delete it. Returns null when no
    /// downscale is needed or the image can't be decoded (caller then uses the original file).
    /// </summary>
    public static string? CreateDownscaledCopy(string filePath)
    {
        string? outPath = null;
        try
        {
            if (!File.Exists(filePath)) return null;
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var img = Image.FromStream(fs, false, false);

            int w = img.Width, h = img.Height;
            if (w <= 0 || h <= 0 || Math.Max(w, h) <= MaxEmbeddedDimension) return null;

            double scale = (double)MaxEmbeddedDimension / Math.Max(w, h);
            int nw = Math.Max(1, (int)Math.Round(w * scale));
            int nh = Math.Max(1, (int)Math.Round(h * scale));
            bool alpha = Image.IsAlphaPixelFormat(img.PixelFormat);

            using var bmp = new Bitmap(nw, nh, alpha
                ? System.Drawing.Imaging.PixelFormat.Format32bppArgb
                : System.Drawing.Imaging.PixelFormat.Format24bppRgb);
            bmp.SetResolution(96f, 96f);
            using (var g = Graphics.FromImage(bmp))
            using (var attrs = new System.Drawing.Imaging.ImageAttributes())
            {
                attrs.SetWrapMode(System.Drawing.Drawing2D.WrapMode.TileFlipXY);
                g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                g.CompositingQuality = System.Drawing.Drawing2D.CompositingQuality.HighQuality;
                if (!alpha) g.Clear(Color.White);
                g.DrawImage(img, new Rectangle(0, 0, nw, nh), 0, 0, w, h, GraphicsUnit.Pixel, attrs);
            }

            // Bake the EXIF orientation into the pixels (the new file carries no orientation tag).
            ApplyExifOrientation(bmp, ReadOrientation(img));

            outPath = Path.Combine(Path.GetTempPath(), $"PhotoReport_{Guid.NewGuid():N}{(alpha ? ".png" : ".jpg")}");
            if (alpha)
            {
                bmp.Save(outPath, System.Drawing.Imaging.ImageFormat.Png);
            }
            else
            {
                var codec = System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders().First(c => c.MimeType == "image/jpeg");
                using var ps = new System.Drawing.Imaging.EncoderParameters(1);
                ps.Param[0] = new System.Drawing.Imaging.EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 85L);
                bmp.Save(outPath, codec, ps);
            }
            return outPath;
        }
        catch (Exception ex)
        {
            Logger.LogException("CreateDownscaledCopy", ex);
            try { if (outPath != null && File.Exists(outPath)) File.Delete(outPath); } catch { }
            return null;
        }
    }

    private static void ApplyExifOrientation(Bitmap bmp, int orientation)
    {
        switch (orientation)
        {
            case 2: bmp.RotateFlip(RotateFlipType.RotateNoneFlipX); break;
            case 3: bmp.RotateFlip(RotateFlipType.Rotate180FlipNone); break;
            case 4: bmp.RotateFlip(RotateFlipType.RotateNoneFlipY); break;
            case 5: bmp.RotateFlip(RotateFlipType.Rotate90FlipX); break;
            case 6: bmp.RotateFlip(RotateFlipType.Rotate90FlipNone); break;
            case 7: bmp.RotateFlip(RotateFlipType.Rotate270FlipX); break;
            case 8: bmp.RotateFlip(RotateFlipType.Rotate270FlipNone); break;
        }
    }

    /// <summary>Aspect-preserving, EXIF-corrected thumbnail (never upscaled). Caller owns the returned bitmap; null on failure.</summary>
    public static Bitmap? CreateThumbnail(string filePath, int maxSize)
    {
        try
        {
            if (!File.Exists(filePath) || maxSize <= 0) return null;
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var img = Image.FromStream(fs, false, false);
            int w = img.Width, h = img.Height;
            if (w <= 0 || h <= 0) return null;
            double scale = Math.Min(1.0, (double)maxSize / Math.Max(w, h));
            int nw = Math.Max(1, (int)Math.Round(w * scale));
            int nh = Math.Max(1, (int)Math.Round(h * scale));
            var bmp = new Bitmap(nw, nh, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            try
            {
                using (var g = Graphics.FromImage(bmp))
                using (var attrs = new System.Drawing.Imaging.ImageAttributes())
                {
                    attrs.SetWrapMode(System.Drawing.Drawing2D.WrapMode.TileFlipXY);
                    g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                    g.CompositingQuality = System.Drawing.Drawing2D.CompositingQuality.HighQuality;
                    g.Clear(Color.White);
                    g.DrawImage(img, new Rectangle(0, 0, nw, nh), 0, 0, w, h, GraphicsUnit.Pixel, attrs);
                }
                ApplyExifOrientation(bmp, ReadOrientation(img));
                return bmp;
            }
            catch { bmp.Dispose(); throw; }
        }
        catch { return null; }
    }
    public static string GetPhotoTimestamp(string filePath)
    {
        string fileName = Path.GetFileNameWithoutExtension(filePath);

        // 1. WhatsApp Desktop / iOS: "WhatsApp Image 2026-10-06 at 14.30.22"
        var matchDetailed = Regex.Match(fileName, @"(\d{4})-(\d{2})-(\d{2})\s+at\s+(\d{2})\.(\d{2})\.(\d{2})", RegexOptions.IgnoreCase);
        if (matchDetailed.Success)
        {
            return $"{matchDetailed.Groups[3].Value}-{matchDetailed.Groups[2].Value}-{matchDetailed.Groups[1].Value} {matchDetailed.Groups[4].Value}:{matchDetailed.Groups[5].Value}";
        }

        // 2. WhatsApp Android: "IMG-20261006-WA0012"
        var matchWa = Regex.Match(fileName, @"IMG-(\d{4})(\d{2})(\d{2})-WA", RegexOptions.IgnoreCase);
        if (matchWa.Success)
        {
            try
            {
                var fi = new FileInfo(filePath);
                return $"{matchWa.Groups[3].Value}-{matchWa.Groups[2].Value}-{matchWa.Groups[1].Value} {fi.LastWriteTime:HH:mm}";
            }
            catch { }
        }

        // 3. Camera EXIF Metadata
        string? exif = WithImage<string?>(filePath, img =>
        {
            foreach (int tag in new[] { ExifDateOriginalId, ExifDateDigitizedId })
            {
                if (!img.PropertyIdList.Contains(tag)) continue;
                var prop = img.GetPropertyItem(tag);
                if (prop?.Value == null) continue;
                string raw = Encoding.ASCII.GetString(prop.Value).Trim('\0', ' ', '\r', '\n');
                if (DateTime.TryParseExact(raw, "yyyy:MM:dd HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime dt))
                    return dt.ToString("dd-MM-yyyy HH:mm");
            }
            return null;
        });
        if (exif != null) return exif;

        // 4. File fallback
        try
        {
            var info = new FileInfo(filePath);
            DateTime timestamp = info.LastWriteTime;
            if (info.CreationTime < timestamp && info.CreationTime.Year > 1980) timestamp = info.CreationTime;
            return timestamp.ToString("dd-MM-yyyy HH:mm");
        }
        catch { return DateTime.Now.ToString("dd-MM-yyyy HH:mm"); }
    }

    // ---------------------------------------------------------------- GPS

    /// <summary>Returns a short place name (online) or formatted coordinates (offline); null when the photo has no GPS tags.</summary>
    public static string? GetPhotoLocation(string filePath)
    {
        var coords = WithImage<(double Lat, double Lon)?>(filePath, ReadGps);
        if (coords == null) return null;

        double lat = coords.Value.Lat, lon = coords.Value.Lon;
        string formatted = FormattableString.Invariant(
            $"{Math.Abs(lat):0.0000}° {(lat >= 0 ? "N" : "S")}, {Math.Abs(lon):0.0000}° {(lon >= 0 ? "E" : "W")}");

        return ReverseGeocode(lat, lon) ?? formatted;
    }

    private static (double Lat, double Lon)? ReadGps(Image img)
    {
        var ids = img.PropertyIdList;
        if (!ids.Contains(GpsLatId) || !ids.Contains(GpsLonId)) return null;

        double? lat = ReadCoordinate(img, GpsLatId, GpsLatRefId, "S");
        double? lon = ReadCoordinate(img, GpsLonId, GpsLonRefId, "W");
        if (lat == null || lon == null) return null;
        if (lat == 0 && lon == 0) return null; // many phones write 0,0 when there was no fix
        return (lat.Value, lon.Value);
    }

    private static double? ReadCoordinate(Image img, int valueId, int refId, string negativeRef)
    {
        var v = img.GetPropertyItem(valueId)?.Value;
        if (v == null || v.Length < 24) return null;

        double deg = Rational(v, 0), min = Rational(v, 8), sec = Rational(v, 16);
        double result = deg + min / 60.0 + sec / 3600.0;

        if (img.PropertyIdList.Contains(refId))
        {
            var r = img.GetPropertyItem(refId)?.Value;
            if (r != null && r.Length > 0 &&
                Encoding.ASCII.GetString(r).TrimEnd('\0').StartsWith(negativeRef, StringComparison.OrdinalIgnoreCase))
                result = -result;
        }
        return result;
    }

    private static double Rational(byte[] data, int offset)
    {
        uint num = BitConverter.ToUInt32(data, offset);
        uint den = BitConverter.ToUInt32(data, offset + 4);
        return den == 0 ? 0 : (double)num / den;
    }

    private static readonly HttpClient Http = CreateClient();
    private static readonly Dictionary<string, string?> GeoCache = new();
    private static readonly object GeoLock = new();
    private static DateTime _geoOfflineUntil = DateTime.MinValue;

    private static HttpClient CreateClient()
    {
        try { System.Net.ServicePointManager.SecurityProtocol |= System.Net.SecurityProtocolType.Tls12; } catch { }
        var c = new HttpClient { Timeout = TimeSpan.FromSeconds(1.5) };
        c.DefaultRequestHeaders.UserAgent.ParseAdd("PhotoReportAddIn/1.0");
        return c;
    }

    private static string? ReverseGeocode(double lat, double lon)
    {
        string key = FormattableString.Invariant($"{lat:0.0000},{lon:0.0000}");
        lock (GeoLock)
        {
            if (GeoCache.TryGetValue(key, out var cached)) return cached;
            if (DateTime.UtcNow < _geoOfflineUntil) return null; // recently failed: stay fast while offline
        }

        string? result = null;
        bool failed = false;
        try
        {
            string url = FormattableString.Invariant(
                $"https://nominatim.openstreetmap.org/reverse?format=jsonv2&zoom=17&lat={lat:0.000000}&lon={lon:0.000000}");

            // Task.Run avoids any captured SynchronizationContext deadlock on Excel's main thread.
            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(1.5));
            var task = Task.Run(() =>
            {
                using var resp = Http.GetAsync(url, cts.Token).GetAwaiter().GetResult();
                resp.EnsureSuccessStatusCode();
                return resp.Content.ReadAsStringAsync().GetAwaiter().GetResult();
            });
            if (task.Wait(1700))
                result = ParsePlace(task.Result);
            else
                failed = true;
        }
        catch { failed = true; }

        lock (GeoLock)
        {
            if (failed) _geoOfflineUntil = DateTime.UtcNow.AddSeconds(60);
            else GeoCache[key] = result;
        }
        return result;
    }

    private static string? ParsePlace(string json)
    {
        try
        {
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return null;
            if (root.TryGetProperty("address", out var addr) && addr.ValueKind == JsonValueKind.Object)
            {
                string? Get(params string[] names)
                {
                    foreach (var n in names)
                        if (addr.TryGetProperty(n, out var e) && e.ValueKind == JsonValueKind.String
                            && e.GetString() is { } s && !string.IsNullOrWhiteSpace(s))
                            return s;
                    return null;
                }
                var street = Get("road", "pedestrian", "footway", "amenity", "building");
                var area = Get("suburb", "neighbourhood", "city_district", "city", "town", "village", "county");
                var parts = new[] { street, area }.Where(s => !string.IsNullOrEmpty(s)).ToArray();
                if (parts.Length > 0) return string.Join(", ", parts);
            }
            if (root.TryGetProperty("display_name", out var dn) && dn.ValueKind == JsonValueKind.String
                && dn.GetString() is { } dns)
                return string.Join(",", dns.Split(',').Take(2)).Trim();
        }
        catch { }
        return null;
    }
}
