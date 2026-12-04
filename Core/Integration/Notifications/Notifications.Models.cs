namespace SKSB_App.Core.Integration.Notifications;

public static class NotificationPriority
{
    public const string Normal = "normal";
    public const string Urgent = "urgent";
}

public static class NotificationCategories
{
    public const string CommentNew = "comment_new";
    public const string CommentReply = "comment_reply";
    public const string CommentResolved = "comment_resolved";
    public const string ManagerEdited = "manager_edited";
    public const string AppUpdate = "app_update";
    public const string General = "general";
    public const string ExpirySummary = "expiry_summary";
    public const string DebugBugInbox = "debug_bug_inbox";
    public const string DebugOfficeManager = "debug_office_manager";
    public const string DebugDictionary = "debug_dictionary";
}

public static class NotificationActions
{
    public const string None = "none";
    public const string OpenManager = "open_manager";
    public const string OpenUpdater = "open_updater";
    public const string OpenBugInbox = "open_bug_inbox";
    public const string OpenOfficeManager = "open_office_manager";
    public const string OpenDictionary = "open_dictionary";
}

public sealed class UserNotification
{
    public long NotificationId { get; set; }
    public int UserId { get; set; }
    public string Category { get; set; } = NotificationCategories.General;
    public string Priority { get; set; } = NotificationPriority.Normal;
    public string Title { get; set; } = "";
    public string Body { get; set; } = "";
    public string? ManagerKey { get; set; }
    public string? SourceType { get; set; }
    public string? SourceId { get; set; }
    public int? ActorUserId { get; set; }
    public string ActorDisplayName { get; set; } = "";
    public string ActionType { get; set; } = NotificationActions.None;
    public string ActionPayload { get; set; } = "";
    public bool IsRead { get; set; }
    public DateTime? ReadAt { get; set; }
    public bool IsResolved { get; set; }
    public DateTime? ResolvedAt { get; set; }
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }

    public bool IsUrgent => string.Equals(Priority, NotificationPriority.Urgent, StringComparison.OrdinalIgnoreCase);

    public bool IsExpiry => string.Equals(Category, NotificationCategories.ExpirySummary, StringComparison.OrdinalIgnoreCase);

    /// <summary>True for local-only entries (e.g. app update) that are not stored in the database.</summary>
    public bool IsLocalVirtual { get; set; }
}

public sealed class NotificationSnapshot
{
    public List<UserNotification> Items { get; set; } = new();
    public int UnresolvedCount { get; set; }
    public int UrgentCount { get; set; }
    public bool IsOffline { get; set; }
    public string? ErrorMessage { get; set; }
}
