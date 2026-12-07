namespace SKSB_App.Core.Integration.Notifications;

using SKSB_App.Core.Integration.Auth;

/// <summary>Grouped per-manager expiry summary notifications (Staff, Vehicle, Project), evaluated server-side by <c>evaluate_notifications</c>.</summary>
public static partial class NotificationsRepository
{
    // =========================================================================
    // 1. CONSTANTS
    // =========================================================================
    public const int ExpiryWarningDays = 30;
    public const int ExpiryUrgentDays = 7;
    public const string ExpirySourceType = "expiry_summary";

    // =========================================================================
    // 2. PUBLIC ENTRY POINTS (delegate to the PL/pgSQL engine)
    // =========================================================================
    /// <summary>Throttled (server-wide, 15 min) evaluation of all manager expiry summaries.</summary>
    public static void SyncAllExpiryNotifications()
        => EvaluateServerNotifications(scope: "all");

    /// <summary>Forced evaluation for one manager so saved edits reflect immediately.</summary>
    public static void SyncManagerExpiryNotifications(string managerKey)
    {
        string mk = (managerKey ?? string.Empty).Trim().ToLowerInvariant();
        if (mk != ManagerKeys.Staff && mk != ManagerKeys.Vehicle && mk != ManagerKeys.Project) return;
        EvaluateServerNotifications(scope: $"expiry:{mk}", force: true);
    }
}
