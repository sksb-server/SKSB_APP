namespace SKSB_App.Core.RuntimeUI.BugReport;

/// <summary>Canonical status values stored in <c>public.bug_reports.status</c>.</summary>
public static class BugReportStatus
{
    public const string Open = "Open";
    public const string InProgress = "In Progress";
    public const string Resolved = "Resolved";
    public const string Closed = "Closed";

    public static readonly string[] AllStatuses = { Open, InProgress, Resolved, Closed };
}

/// <summary>Triage categories stored in <c>public.bug_reports.category</c> (empty = unsorted).</summary>
public static class BugReportCategory
{
    public const string Unsorted = "";
    public const string CodeBug = "Code Bug";
    public const string ExcelCom = "Excel / COM";
    public const string DbNetwork = "DB / Network";
    public const string UiPopup = "UI / Popup";
    public const string Duplicate = "Duplicate";
    public const string TestJunk = "Test / Junk";

    public static readonly string[] AllCategories = { Unsorted, CodeBug, ExcelCom, DbNetwork, UiPopup, Duplicate, TestJunk };
}

/// <summary>Triage priorities stored in <c>public.bug_reports.priority</c>.</summary>
public static class BugReportPriority
{
    public const string Critical = "Critical";
    public const string High = "High";
    public const string Normal = "Normal";
    public const string Low = "Low";

    public static readonly string[] AllPriorities = { Critical, High, Normal, Low };

    /// <summary>Sort rank: 0 Critical, 1 High, 2 Normal, 3 Low, 4 other.</summary>
    public static int Rank(string? priority) => priority switch
    {
        Critical => 0,
        High => 1,
        Normal => 2,
        Low => 3,
        _ => 4
    };
}

/// <summary>Server auto-debugger states stored in <c>public.bug_reports.auto_fix_status</c> (empty = none).</summary>
public static class BugReportAutoFixStatus
{
    public const string None = "";
    public const string Drafted = "Drafted";
    public const string Skipped = "Skipped";
    public const string Merged = "Merged";
    public const string Rejected = "Rejected";

    public static readonly string[] AllStatuses = { None, Drafted, Skipped, Merged, Rejected };
}

/// <summary>Environment captured at the moment the user opened the Report Bug dialog.</summary>
public sealed class BugReportContext
{
    public string SourceModule { get; set; } = string.Empty;
    public string ActiveSheet { get; set; } = string.Empty;
    public string AppVersion { get; set; } = string.Empty;
#if DEBUG
    public string BuildMode { get; set; } = "Debug";
#else
    public string BuildMode { get; set; } = "Release";
#endif
    public bool IsOffline { get; set; }
    public string ReportedBy { get; set; } = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
    public string MachineName { get; set; } = Environment.MachineName;

    /// <summary>Screenshot captured before the dialog was shown (pre-attached, removable by the user).</summary>
    public byte[]? InitialScreenshotPng { get; set; }

    /// <summary>Runtime trace log tail; filled by the submit dialog when the user opts in.</summary>
    public string RuntimeLogTail { get; set; } = string.Empty;
}

/// <summary>A file the user attached in the submit dialog (held in memory until submit).</summary>
public sealed class BugReportAttachmentInput
{
    public string FileName { get; set; } = string.Empty;
    public string ContentType { get; set; } = "application/octet-stream";
    public byte[] Data { get; set; } = Array.Empty<byte>();

    public long FileSize => Data.LongLength;
    public bool IsImage => ContentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase);
}

/// <summary>Row projection of <c>public.bug_reports</c> used by the Inbox grid.</summary>
public sealed class BugReportSummary
{
    public long BugId { get; set; }
    public string Title { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public string SourceModule { get; set; } = string.Empty;
    public string ActiveSheet { get; set; } = string.Empty;
    public string AppVersion { get; set; } = string.Empty;
    public string BuildMode { get; set; } = string.Empty;
    public bool IsOffline { get; set; }
    public string ReportedBy { get; set; } = string.Empty;
    public string MachineName { get; set; } = string.Empty;
    public string Status { get; set; } = BugReportStatus.Open;
    public string DevNotes { get; set; } = string.Empty;
    public string RuntimeLogTail { get; set; } = string.Empty;
    public string Category { get; set; } = string.Empty;
    public string Priority { get; set; } = BugReportPriority.Normal;
    public long? DuplicateOf { get; set; }
    public DateTime? TriagedAt { get; set; }
    public string FixBranch { get; set; } = string.Empty;
    public string AutoFixStatus { get; set; } = string.Empty;
    public string AutoFixNote { get; set; } = string.Empty;
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
    public int AttachmentCount { get; set; }
}

/// <summary>Attachment metadata without the BYTEA payload.</summary>
public sealed class BugReportAttachmentMeta
{
    public long AttachmentId { get; set; }
    public long BugId { get; set; }
    public string FileName { get; set; } = string.Empty;
    public string ContentType { get; set; } = "application/octet-stream";
    public long FileSize { get; set; }
    public DateTime CreatedAt { get; set; }

    public bool IsImage => ContentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase);

    public override string ToString() => $"{FileName}  ({BugReportFormat.FormatSize(FileSize)})";
}

/// <summary>Small shared formatting helpers for the bug report UI.</summary>
public static class BugReportFormat
{
    public static string FormatSize(long bytes)
    {
        if (bytes < 1024) return $"{bytes} B";
        if (bytes < 1024 * 1024) return $"{bytes / 1024.0:0.#} KB";
        return $"{bytes / (1024.0 * 1024.0):0.##} MB";
    }
}
