namespace SKSB_App.Core.RuntimeUI.Auth;

using System.Diagnostics;
using QRCoder;

/// <summary>Builds Telegram deep links, multilingual WhatsApp invites and QR bitmaps for staff enrollment.</summary>
public static class TelegramInviteHelper
{
    public const string BotUsername = "sksb_app_bot";

    public static string BuildDeepLink(string linkCode) =>
        $"https://t.me/{BotUsername}?start={Uri.EscapeDataString(linkCode.Trim())}";

    public static string BuildSelfieDeepLink() => $"https://t.me/{BotUsername}?start=selfie";

    public static string BuildProfileDeepLink() => $"https://t.me/{BotUsername}?start=profile";

    public static string BuildWhatsAppInviteMessage(string displayName, string linkCode)
    {
        string name = string.IsNullOrWhiteSpace(displayName) ? "there" : displayName.Trim();
        string link = BuildDeepLink(linkCode);
        return $"Hi {name}, this is an official invite from Seleksi Kekal Sdn. Bhd. (SKSB).\n"
             + $"Our attendance & schedule bot is on Telegram. Tap the link below and press START (valid 24h):\n"
             + $"{link}\n\n"
             + $"(BM) Hai {name}, ini jemputan rasmi daripada Seleksi Kekal Sdn. Bhd. (SKSB). Tekan pautan di atas & tekan START untuk daftar (sah 24 jam).\n"
             + $"(中文) 你好 {name}，这是 Seleksi Kekal Sdn. Bhd. (SKSB) 的官方邀请。请点击上方链接并按 START 绑定账号（24小时有效）。\n"
             + $"(ID) Halo {name}, ini undangan resmi dari Seleksi Kekal Sdn. Bhd. (SKSB). Ketuk tautan di atas & tekan START untuk mendaftar (berlaku 24 jam).";
    }

    public static string BuildGroupWhatsAppInviteMessage(IEnumerable<(string DisplayName, string LinkCode)> entries)
    {
        var sb = new System.Text.StringBuilder();
        sb.AppendLine("Tap your own link below and press START in Telegram (valid 24h):");
        sb.AppendLine("(BM) Tekan pautan anda di bawah & tekan START dalam Telegram (sah 24 jam).");
        sb.AppendLine("(中文) 请点击下方您自己的链接，并在 Telegram 按 START（24小时有效）。");
        sb.AppendLine("(ID) Ketuk tautan Anda di bawah & tekan START di Telegram (berlaku 24 jam).");
        sb.AppendLine();
        int i = 1;
        foreach (var (name, code) in entries)
            sb.AppendLine($"{i++}. {(string.IsNullOrWhiteSpace(name) ? "-" : name.Trim())} — {BuildDeepLink(code)}");
        return sb.ToString().TrimEnd();
    }

    public static string? NormalizeWhatsAppPhone(string? rawPhone)
    {
        string digits = new((rawPhone ?? string.Empty).Where(char.IsDigit).ToArray());
        if (digits.Length < 9) return null;
        if (digits[0] == '0') digits = "60" + digits[1..];
        return digits;
    }

    public static string BuildWhatsAppUrl(string? rawPhone, string message)
    {
        string? digits = NormalizeWhatsAppPhone(rawPhone);
        return digits != null
            ? $"https://wa.me/{digits}?text={Uri.EscapeDataString(message)}"
            : $"https://wa.me/?text={Uri.EscapeDataString(message)}";
    }

    public static void OpenWhatsAppInvite(string? rawPhone, string displayName, string linkCode)
    {
        string url = BuildWhatsAppUrl(rawPhone, BuildWhatsAppInviteMessage(displayName, linkCode));
        Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
    }

    public static Bitmap RenderQrBitmap(string payload, int pixelsPerModule = 6)
    {
        using var gen = new QRCodeGenerator();
        using var data = gen.CreateQrCode(payload, QRCodeGenerator.ECCLevel.M);
        using var png = new PngByteQRCode(data);
        byte[] bytes = png.GetGraphic(pixelsPerModule);
        using var ms = new MemoryStream(bytes);
        using var src = Image.FromStream(ms);
        return new Bitmap(src);
    }
}
