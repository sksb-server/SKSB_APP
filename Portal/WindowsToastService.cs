namespace SKSB_App.Portal;

using System.Reflection;
using Microsoft.Toolkit.Uwp.Notifications;
using Microsoft.Win32;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;

internal readonly record struct ToastActivationInfo(string Action, long NotificationId);

internal static class WindowsToastService
{
    private const string ToastGroup = "sksb_notifications";

    private static Action<ToastActivationInfo>? _onActivated;
    private static bool _subscribed;

    public static void Initialize(Action<ToastActivationInfo> onActivated)
    {
        try
        {
            if (_subscribed) ToastNotificationManagerCompat.OnActivated -= OnToastActivated;
            _onActivated = onActivated;
            ToastNotificationManagerCompat.OnActivated += OnToastActivated;
            _subscribed = true;
        }
        catch { }
    }

    public static void Shutdown()
    {
        try
        {
            if (_subscribed) ToastNotificationManagerCompat.OnActivated -= OnToastActivated;
        }
        catch { }
        _subscribed = false;
        _onActivated = null;
    }

    private static void OnToastActivated(ToastNotificationActivatedEventArgsCompat e)
    {
        try
        {
            var args = ToastArguments.Parse(e.Argument);
            string action = args.TryGetValue("action", out var a) && !string.IsNullOrEmpty(a) ? a : "open";
            long id = 0;
            if (args.TryGetValue("id", out var idText)) long.TryParse(idText, out id);
            _onActivated?.Invoke(new ToastActivationInfo(action, id));
        }
        catch { }
    }

    private static Uri? GetLogoUri()
    {
        try
        {
            bool dark = false;
            using (var key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
            {
                if (key?.GetValue("AppsUseLightTheme") is int v && v == 0) dark = true;
            }
            string resourceName = dark ? "SKSB_Icon_DarkMode.png" : "SKSB_Icon_LightMode.png";
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App");
            string path = Path.Combine(dir, resourceName);
            var info = new FileInfo(path);
            if (!info.Exists || info.Length == 0)
            {
                Directory.CreateDirectory(dir);
                using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName);
                if (stream == null) return null;
                using var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read);
                stream.CopyTo(fs);
            }
            return new Uri(path);
        }
        catch { return null; }
    }

    private static string MakeTag(long notificationId)
    {
        string t = $"n_{notificationId}";
        return t.Length <= 16 ? t : t[..16];
    }

    public static void ShowNotification(UserNotification item, int extraCount, NotifyIcon? fallbackTray)
    {
        string title = string.IsNullOrWhiteSpace(item.Title) ? "SKSB App" : item.Title.Trim();
        string body = (item.Body ?? "").Trim();
        try
        {
            var b = new ToastContentBuilder()
                .AddArgument("action", "open")
                .AddArgument("id", item.NotificationId)
                .AddText(title);
            if (!string.IsNullOrEmpty(body)) b.AddText(body);

            var parts = new List<string>();
            if (item.IsUrgent) parts.Add(Loc.T("notifications.badge.urgent"));
            if (extraCount > 0) parts.Add($"+{extraCount} more");
            if (parts.Count > 0) b.AddAttributionText(string.Join(" · ", parts));

            if (GetLogoUri() is Uri logoUri) b.AddAppLogoOverride(logoUri, ToastGenericAppLogoCrop.Default);

            b.AddAudio(new Uri("ms-winsoundevent:Notification.Default"), silent: true);
            b.SetToastDuration(item.IsUrgent ? ToastDuration.Long : ToastDuration.Short);

            if (item.ActionType != NotificationActions.None)
            {
                string btnLabel = item.ActionType switch
                {
                    NotificationActions.OpenManager => Loc.T("notifications.action.openManager").TrimEnd('→', ' '),
                    NotificationActions.OpenUpdater => Loc.T("notifications.action.updateApp").TrimEnd('→', ' '),
                    _ => Loc.T("portal.tray.open")
                };
                b.AddButton(new ToastButton().SetContent(btnLabel)
                    .AddArgument("action", "activate").AddArgument("id", item.NotificationId));
            }
            if (item.NotificationId > 0 && !item.IsUrgent && !item.IsSticky)
            {
                b.AddButton(new ToastButton().SetContent(Loc.T("notifications.dismiss"))
                    .AddArgument("action", "dismiss").AddArgument("id", item.NotificationId));
            }

            b.Show(toast =>
            {
                toast.Group = ToastGroup;
                toast.Tag = MakeTag(item.NotificationId);
            });
        }
        catch
        {
            ShowBalloonFallback(fallbackTray, title, body, item.IsUrgent);
        }
    }

    public static void ShowSimple(string title, string body, bool isUrgent, bool silentAudio, string? tag, NotifyIcon? fallbackTray)
    {
        try
        {
            var b = new ToastContentBuilder()
                .AddArgument("action", tag == "tray_running" ? "open_portal" : "open_flyout")
                .AddText(title);
            if (!string.IsNullOrWhiteSpace(body)) b.AddText(body);
            if (GetLogoUri() is Uri logoUri) b.AddAppLogoOverride(logoUri, ToastGenericAppLogoCrop.Default);
            b.AddAudio(new Uri("ms-winsoundevent:Notification.Default"), silent: silentAudio);
            b.SetToastDuration(isUrgent ? ToastDuration.Long : ToastDuration.Short);
            b.Show(toast =>
            {
                toast.Group = ToastGroup;
                if (!string.IsNullOrWhiteSpace(tag)) toast.Tag = tag.Length <= 16 ? tag : tag[..16];
            });
        }
        catch
        {
            ShowBalloonFallback(fallbackTray, title, body, isUrgent);
        }
    }

    private static void ShowBalloonFallback(NotifyIcon? tray, string title, string body, bool isUrgent)
    {
        if (tray == null) return;
        try
        {
            tray.ShowBalloonTip(5000, title, string.IsNullOrWhiteSpace(body) ? title : body,
                isUrgent ? ToolTipIcon.Warning : ToolTipIcon.Info);
        }
        catch { }
    }

    public static void RemoveNotification(long notificationId)
    {
        try { ToastNotificationManagerCompat.History.Remove(MakeTag(notificationId), ToastGroup); } catch { }
    }

    public static void ClearAll()
    {
        try { ToastNotificationManagerCompat.History.RemoveGroup(ToastGroup); } catch { }
    }
}
