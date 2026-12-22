namespace SKSB_App.Core.Integration.Files;

public sealed class FileTreeNodeDto
{
    public string RelativePath { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public bool IsFolder { get; set; }
    public long? FileId { get; set; }
    public long FileSize { get; set; }
    public DateTime? ModifiedAt { get; set; }
    /// <summary>"New" | "Evaluating" | "Linked" | "PreExisting" | "Failed" | "DraftFolder" | "Folder".</summary>
    public string TrackingState { get; set; } = "Folder";
    public string? FileOrigin { get; set; }
    public string? LinkedEntityType { get; set; }
    public string? LinkedEntityId { get; set; }
    public string? EvalError { get; set; }
    public string? EvalNote { get; set; }
    public DateTime? EvaluatedAt { get; set; }
    public List<FileTreeNodeDto> Children { get; set; } = new();
}

public sealed class FileTreeResponse
{
    public string Manager { get; set; } = string.Empty;
    public string RootLabel { get; set; } = string.Empty;
    public DateTime ScannedAtUtc { get; set; }
    public int NewCount { get; set; }
    public int EvaluatingCount { get; set; }
    public int DraftFoldersCount { get; set; }
    public int FailedCount { get; set; }
    public List<FileTreeNodeDto> Nodes { get; set; } = new();
}

public sealed class FileTreeUploadedItem
{
    public long FileId { get; set; }
    public string RelativePath { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public string TrackingState { get; set; } = string.Empty;
    public string? LinkedEntityType { get; set; }
    public string? LinkedEntityId { get; set; }
    public string? EvalNote { get; set; }
}

public sealed class RestoreDuplicateResponse
{
    public bool Ok { get; set; }
    public long FileId { get; set; }
    public string RelativePath { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
}

public sealed class FileTreeUploadResponse
{
    public int UploadedCount { get; set; }
    public int QueuedForEvalCount { get; set; }
    public List<FileTreeUploadedItem> Items { get; set; } = new();
    public int SkippedCount { get; set; }
    public List<FileTreeUploadFailureDto> Failures { get; set; } = new();
}

public sealed class FileTreeUploadFailureDto
{
    public string FileName { get; set; } = string.Empty;
    public string Reason { get; set; } = string.Empty;
}

public sealed class FileTreeEnsureFolderRequest
{
    public string Manager { get; set; } = string.Empty;
    public string? EntityId { get; set; }
    public string? ProjectCode { get; set; }
    public string? Category { get; set; }
    public string? StartDate { get; set; }
    public string? ProjectName { get; set; }
}

public sealed class FileTreeEnsureFolderResponse
{
    public string RelativeFolder { get; set; } = string.Empty;
    public bool Created { get; set; }
}

public sealed class FileTreeEvaluateRequest
{
    public string Manager { get; set; } = string.Empty;
    public List<long>? FileIds { get; set; }
    public List<string>? RelativePaths { get; set; }
    public string? RequestedBy { get; set; }
    public bool Force { get; set; } = true;
}

public sealed class FileTreeEvaluateResponse
{
    public int QueuedCount { get; set; }
    public List<long> QueuedFileIds { get; set; } = new();
}

public sealed class FileTreeOneDriveLinkResponse
{
    public string RelativePath { get; set; } = string.Empty;
    public string? CloudPath { get; set; }
    public string? OneDriveUrl { get; set; }
}

public sealed class FileTreeStatusResponse
{
    public int PendingCount { get; set; }
    public int ProcessingCount { get; set; }
    public int FailedCount { get; set; }
    public DateTime? LastEvaluatedAtUtc { get; set; }
}

public sealed class FileTreeAssignTargetDto
{
    public string Id { get; set; } = string.Empty;
    public string Label { get; set; } = string.Empty;
    public string Sublabel { get; set; } = string.Empty;
}

public sealed class FileTreeAssignRequest
{
    public string Manager { get; set; } = string.Empty;
    public long? FileId { get; set; }
    public string RelativePath { get; set; } = string.Empty;
    public string TargetId { get; set; } = string.Empty;
    public string? AssignedBy { get; set; }
}

public sealed class FileTreeAssignResponse
{
    public bool Assigned { get; set; }
    public string TargetId { get; set; } = string.Empty;
    public string NewRelativePath { get; set; } = string.Empty;
    public long? FileId { get; set; }
}
