namespace SKSB_App.Core.Integration.Auth;

using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Security.Principal;
using Microsoft.Win32;
using SKSB_App.Core.Integration.Files;

/// <summary>Profile-picture helpers: Windows account picture import, normalization, local cache and circular rendering.</summary>
public static class AvatarHelper
{
    private const int AvatarSize = 128;

    // =========================================================================
    // 1. CAPTURE & NORMALIZE
    // =========================================================================
    public static byte[]? TryCaptureWindowsAccountPicturePng()
    {
        try
        {
            string? sid = WindowsIdentity.GetCurrent().User?.Value;
            if (!string.IsNullOrEmpty(sid))
            {
                using var hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64);
                using var key = hklm.OpenSubKey($@"SOFTWARE\Microsoft\Windows\CurrentVersion\AccountPicture\Users\{sid}");
                if (key != null)
                {
                    foreach (string name in new[] { "Image192", "Image240", "Image448", "Image96" })
                    {
                        string? path = key.GetValue(name) as string;
                        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) continue;
                        try { return NormalizeImageFileToAvatarPng(path); } catch { }
                    }
                }
            }

            // Fallback: user-specific pictures only (the generic ProgramData silhouette is intentionally skipped).
            string accountPictures = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "Windows", "AccountPictures");
            if (Directory.Exists(accountPictures))
            {
                var file = new DirectoryInfo(accountPictures).EnumerateFiles()
                    .Where(f => f.Extension.Equals(".png", StringComparison.OrdinalIgnoreCase)
                             || f.Extension.Equals(".jpg", StringComparison.OrdinalIgnoreCase)
                             || f.Extension.Equals(".jpeg", StringComparison.OrdinalIgnoreCase)
                             || f.Extension.Equals(".bmp", StringComparison.OrdinalIgnoreCase))
                    .OrderByDescending(f => f.LastWriteTimeUtc)
                    .FirstOrDefault();
                if (file != null) return NormalizeImageFileToAvatarPng(file.FullName);
            }
        }
        catch { }
        return null;
    }

    /// <summary>Loads PNG/JPG/BMP, center-crops to a square and resizes to 128x128 PNG bytes.</summary>
    public static byte[] NormalizeImageFileToAvatarPng(string imagePath)
        => NormalizeImageBytesToAvatarPng(File.ReadAllBytes(imagePath));

    /// <summary>Applies JPEG EXIF orientation (0x0112) to the image in place; never throws.</summary>
    public static void ApplyExifOrientation(Image img)
    {
        const int ExifOrientationId = 0x0112;
        try
        {
            if (Array.IndexOf(img.PropertyIdList, ExifOrientationId) < 0) return;
            var val = img.GetPropertyItem(ExifOrientationId)?.Value;
            if (val == null || val.Length < 2) return;
            ushort orient = BitConverter.ToUInt16(val, 0);
            var rf = orient switch
            {
                2 => RotateFlipType.RotateNoneFlipX,
                3 => RotateFlipType.Rotate180FlipNone,
                4 => RotateFlipType.Rotate180FlipX,
                5 => RotateFlipType.Rotate90FlipX,
                6 => RotateFlipType.Rotate90FlipNone,
                7 => RotateFlipType.Rotate270FlipX,
                8 => RotateFlipType.Rotate270FlipNone,
                _ => RotateFlipType.RotateNoneFlipNone
            };
            if (rf != RotateFlipType.RotateNoneFlipNone) img.RotateFlip(rf);
            try { img.RemovePropertyItem(ExifOrientationId); } catch { }
        }
        catch { }
    }

    /// <summary>Decodes PNG/JPG/BMP bytes, center-crops to a square and resizes to 128x128 PNG bytes.</summary>
    public static byte[] NormalizeImageBytesToAvatarPng(byte[] rawBytes)
    {
        ArgumentNullException.ThrowIfNull(rawBytes);
        using var ms = new MemoryStream(rawBytes);
        using var src = new Bitmap(ms);
        ApplyExifOrientation(src);
        int side = Math.Min(src.Width, src.Height);
        var crop = new Rectangle((src.Width - side) / 2, (src.Height - side) / 2, side, side);
        using var dst = new Bitmap(AvatarSize, AvatarSize, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(dst))
        {
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.CompositingQuality = CompositingQuality.HighQuality;
            g.DrawImage(src, new Rectangle(0, 0, AvatarSize, AvatarSize), crop, GraphicsUnit.Pixel);
        }
        using var outMs = new MemoryStream();
        dst.Save(outMs, ImageFormat.Png);
        return outMs.ToArray();
    }

    // =========================================================================
    // 2. LOCAL CACHE
    // =========================================================================
    public static string GetLocalAvatarPath(string username)
    {
        string safe = new string((username ?? string.Empty).Trim().ToLowerInvariant()
            .Select(c => char.IsLetterOrDigit(c) || c is '-' or '_' or '.' ? c : '_').ToArray());
        if (safe.Length == 0) safe = "user";
        string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App", "Data");
        return Path.Combine(dir, $"avatar_{safe}.png");
    }

    /// <summary>File Vault path of a Telegram reference selfie (<c>staff_telegram_links.reference_photo_key</c>); empty when unset.</summary>
    public static string NormalizeProfileVaultPath(string? referencePhotoKey)
    {
        string key = (referencePhotoKey ?? string.Empty).Trim().Replace('\\', '/').TrimStart('/');
        if (key.Length == 0) return string.Empty;
        return key.StartsWith("StaffProfiles/", StringComparison.OrdinalIgnoreCase) ? key : "StaffProfiles/" + key;
    }

    private static string GetLocalAvatarStampPath(string username) => Path.ChangeExtension(GetLocalAvatarPath(username), ".stamp");

    /// <summary>Saves the cached avatar; <paramref name="photoKeyStamp"/> records which reference photo it came from (null = no stamp).</summary>
    public static void SaveLocalAvatar(string username, byte[] pngBytes, string? photoKeyStamp = null)
    {
        try
        {
            string path = GetLocalAvatarPath(username);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllBytes(path, pngBytes);
            string stampPath = GetLocalAvatarStampPath(username);
            if (string.IsNullOrWhiteSpace(photoKeyStamp)) { if (File.Exists(stampPath)) File.Delete(stampPath); }
            else File.WriteAllText(stampPath, photoKeyStamp.Trim());
        }
        catch { }
    }

    /// <summary>Reference photo key the cached avatar was built from, or null when missing/unstamped.</summary>
    public static string? LoadLocalAvatarStamp(string username)
    {
        try
        {
            string stampPath = GetLocalAvatarStampPath(username);
            if (!File.Exists(stampPath) || !File.Exists(GetLocalAvatarPath(username))) return null;
            string s = File.ReadAllText(stampPath).Trim();
            return s.Length == 0 ? null : s;
        }
        catch { return null; }
    }

    /// <summary>
    /// Makes the local avatar cache match the Telegram reference selfie. Empty key clears the cache (initials fallback).
    /// Downloads only when the stamp differs or the file is missing (or <paramref name="force"/>). Returns true when a cached avatar exists.
    /// </summary>
    public static async Task<bool> SyncReferenceSelfieAsync(string username, string? referencePhotoKey, bool force = false, CancellationToken ct = default)
    {
        string key = (referencePhotoKey ?? string.Empty).Trim();
        if (key.Length == 0) { ClearLocalAvatar(username); return false; }
        if (!force && HasLocalAvatar(username) && string.Equals(LoadLocalAvatarStamp(username), key, StringComparison.Ordinal)) return true;
        byte[] raw = await FileTreeClient.DownloadBytesAsync(NormalizeProfileVaultPath(key), ct).ConfigureAwait(false);
        SaveLocalAvatar(username, NormalizeImageBytesToAvatarPng(raw), key);
        return true;
    }

    public static bool HasLocalAvatar(string username)
    {
        try { return File.Exists(GetLocalAvatarPath(username)); } catch { return false; }
    }

    public static void ClearLocalAvatar(string username)
    {
        try { File.Delete(GetLocalAvatarPath(username)); } catch { }
        try { File.Delete(GetLocalAvatarStampPath(username)); } catch { }
    }

    /// <summary>Returns a detached Image (no file lock), or null when no cached avatar exists.</summary>
    public static Image? LoadLocalAvatar(string username)
    {
        try
        {
            string path = GetLocalAvatarPath(username);
            if (!File.Exists(path)) return null;
            using var ms = new MemoryStream(File.ReadAllBytes(path));
            using var tmp = new Bitmap(ms);
            return new Bitmap(tmp);
        }
        catch { return null; }
    }

    // =========================================================================
    // 3. RENDERING
    // =========================================================================
    public static void RenderCircularAvatar(Graphics g, Rectangle bounds, Image? photo, string displayName, Color ringColor, bool hovered)
    {
        float scale = g.DpiX / 96f;
        float ringW = (hovered ? 3f : 2f) * Math.Max(1f, scale);
        var state = g.Save();
        try
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;

            var rf = new RectangleF(bounds.X + ringW / 2f, bounds.Y + ringW / 2f, bounds.Width - ringW, bounds.Height - ringW);
            var inner = RectangleF.Inflate(rf, -ringW / 2f, -ringW / 2f);
            using (var clip = new GraphicsPath())
            {
                clip.AddEllipse(inner);
                g.SetClip(clip, CombineMode.Replace);
                if (photo != null)
                {
                    g.DrawImage(photo, inner);
                }
                else
                {
                    using var br = new LinearGradientBrush(inner, Color.FromArgb(79, 70, 229), Color.FromArgb(51, 65, 85), 45f);
                    g.FillRectangle(br, inner);
                    string initials = GetInitials(displayName);
                    using var font = new Font("Segoe UI", Math.Max(7f, inner.Height * 0.36f * 72f / g.DpiY), FontStyle.Bold, GraphicsUnit.Point);
                    using var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                    g.DrawString(initials, font, Brushes.White, inner, sf);
                }
            }
            g.ResetClip();
            using var pen = new Pen(hovered ? ControlPaint.Light(ringColor, 0.15f) : ringColor, ringW);
            g.DrawEllipse(pen, rf);
        }
        finally { g.Restore(state); }
    }

    public static string GetInitials(string? displayName)
    {
        var parts = (displayName ?? string.Empty).Split([' ', '.', '_', '-'], StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length == 0) return "?";
        if (parts.Length == 1) return parts[0][..Math.Min(2, parts[0].Length)].ToUpperInvariant();
        return (parts[0][..1] + parts[^1][..1]).ToUpperInvariant();
    }
}
