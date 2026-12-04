namespace SKSB_App.Core.Integration.Notifications;

using SKSB_App.Core.Localization;

/// <summary>Notification sound helper with a local mute preference and burst cooldown.</summary>
public static class NotificationAudio
{
    private static readonly object _gate = new();
    private static DateTime _lastPlayUtc = DateTime.MinValue;

    public static bool IsMuted => UserPreferences.Load().NotificationsMuted;

    public static void SetMuted(bool muted)
    {
        var prefs = UserPreferences.Load();
        prefs.NotificationsMuted = muted;
        UserPreferences.Save(prefs);
    }

    public static void Play(bool isUrgent)
    {
        try
        {
            if (IsMuted) return;
            lock (_gate)
            {
                var now = DateTime.UtcNow;
                if ((now - _lastPlayUtc).TotalSeconds < 2) return;
                _lastPlayUtc = now;
            }
            if (isUrgent) System.Media.SystemSounds.Exclamation.Play();
            else System.Media.SystemSounds.Asterisk.Play();
        }
        catch
        {
        }
    }
}
