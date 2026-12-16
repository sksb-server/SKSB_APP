namespace SKSB_App.Core.Integration.Comments;

public static class CommentScopes
{
    public const string Record = "record";
    public const string Sheet = "sheet";
    public const string Manager = "manager";
}

public static class CommentStatuses
{
    public const string Open = "open";
    public const string Resolved = "resolved";
    public const string Archived = "archived";
}

public sealed class CommentAnchor
{
    public string ScopeType { get; set; } = CommentScopes.Manager;
    public string SheetName { get; set; } = "";
    public string TableName { get; set; } = "";
    public string RecordKey { get; set; } = "";
    public string RecordLabel { get; set; } = "";
    public string ColumnHeader { get; set; } = "";
    public string CellAddress { get; set; } = "";

    public string DisplaySummary
    {
        get
        {
            switch (ScopeType)
            {
                case CommentScopes.Record:
                    string label = !string.IsNullOrWhiteSpace(RecordLabel) ? RecordLabel : RecordKey;
                    return string.IsNullOrWhiteSpace(ColumnHeader) ? label : $"{label} · {ColumnHeader}";
                case CommentScopes.Sheet:
                    return SheetName;
                default:
                    return "General";
            }
        }
    }
}

public sealed class ManagerComment
{
    public long CommentId { get; set; }
    public string ManagerKey { get; set; } = "";
    public string ScopeType { get; set; } = CommentScopes.Manager;
    public string SheetName { get; set; } = "";
    public string TableName { get; set; } = "";
    public string RecordKey { get; set; } = "";
    public string RecordLabel { get; set; } = "";
    public string ColumnHeader { get; set; } = "";
    public string CellAddress { get; set; } = "";
    public long? ParentCommentId { get; set; }
    public int AuthorUserId { get; set; }
    public string Body { get; set; } = "";
    public int[] MentionedUserIds { get; set; } = Array.Empty<int>();
    public DateTime? EditedAt { get; set; }
    public string Status { get; set; } = CommentStatuses.Open;
    public int? ResolvedByUserId { get; set; }
    public DateTime? ResolvedAt { get; set; }
    public int? ArchivedByUserId { get; set; }
    public DateTime? ArchivedAt { get; set; }
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }

    public string? AuthorUsername { get; set; }
    public string? AuthorDisplayName { get; set; }
    public string? ResolvedByUsername { get; set; }
    public string? ResolvedByDisplayName { get; set; }
    public string? ArchivedByUsername { get; set; }
    public string? ArchivedByDisplayName { get; set; }

    public bool IsReply => ParentCommentId.HasValue;
    public bool IsEdited => EditedAt.HasValue;
}

public sealed class CommentCounts
{
    public int OpenCount { get; set; }
    public int UnreadCount { get; set; }
    public bool FromCache { get; set; }
    public DateTime? CachedAtUtc { get; set; }
}

public sealed class CommentFeedResult
{
    public List<ManagerComment> Comments { get; set; } = new();
    public int OpenCount { get; set; }
    public int UnreadCount { get; set; }
    public bool IsOffline { get; set; }
    public DateTime? CachedAtUtc { get; set; }
    public string? ErrorMessage { get; set; }
}

public sealed class CachedCommentsEnvelope
{
    public string ManagerKey { get; set; } = string.Empty;
    public DateTime CachedAtUtc { get; set; } = DateTime.UtcNow;
    public List<ManagerComment> Comments { get; set; } = new();
}
