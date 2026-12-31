namespace SKSB_App.Core.WorkbookSave.Provenance;

using System.Text.Json.Serialization;

// =========================================================================
// PROVENANCE DTOs (compact JSON; BCL-only so they survive cross-XLL hand-off as strings)
// =========================================================================

/// <summary>Layer-2 origin of one cell value: who/what produced it and when.</summary>
public sealed class FieldProvenanceEntry
{
    public const string Manual = "manual";
    public const string File = "file";
    public const string Default = "default";
    public const string External = "external";

    /// <summary>"manual" | "file" | "default" | "external".</summary>
    [JsonPropertyName("o")] public string Origin { get; set; } = Manual;
    [JsonPropertyName("by")] public string? By { get; set; }
    /// <summary>ISO-8601 UTC.</summary>
    [JsonPropertyName("at")] public string? At { get; set; }
    /// <summary>Edit signature (delegation / auto-fallback / switched-user); null for plain direct edits.</summary>
    [JsonPropertyName("via")] public string? Via { get; set; }
    [JsonPropertyName("fileId")] public long? FileId { get; set; }
    [JsonPropertyName("file")] public string? FileName { get; set; }
    [JsonPropertyName("ext")] public string? ExternalSystem { get; set; }
    /// <summary>Human-readable default rule summary (e.g. "Renew Date + 365d (01/01/2026)").</summary>
    [JsonPropertyName("def")] public string? DefaultText { get; set; }
    /// <summary>Origin/summary this entry replaced, e.g. "default:Renew Date + 365d" or "file:inv.pdf".</summary>
    [JsonPropertyName("prev")] public string? Previous { get; set; }
    /// <summary>User who approved this value against its source file (null = unapproved).</summary>
    [JsonPropertyName("apprBy")] public string? ApprovedBy { get; set; }
    [JsonPropertyName("apprAt")] public string? ApprovedAt { get; set; }
    /// <summary>Access signature (delegation / switched-user) of the approver; null for plain direct approvals.</summary>
    [JsonPropertyName("apprVia")] public string? ApprovedVia { get; set; }
    /// <summary>FileId of the original file this manual edit replaced (when known).</summary>
    [JsonPropertyName("prevFileId")] public long? PreviousFileId { get; set; }
}

/// <summary>One append-only cell/field change (old value → new value) from <c>row_provenance_history</c>.</summary>
public sealed class ProvenanceHistoryEntry
{
    public string FieldKey { get; set; } = string.Empty;
    public string? OldValue { get; set; }
    public string? NewValue { get; set; }
    public string ChangedBy { get; set; } = string.Empty;
    /// <summary>ISO-8601 UTC.</summary>
    public string? ChangedAt { get; set; }
    public string? Via { get; set; }
}

/// <summary>Per-row provenance bundle (Layer 2).</summary>
public sealed class RowProvenanceRecord
{
    public string TableKey { get; set; } = string.Empty;
    public string RowKey { get; set; } = string.Empty;
    public string? RowSource { get; set; }
    public string? CreatedBy { get; set; }
    public string? CreatedAt { get; set; }
    public string? UpdatedBy { get; set; }
    public string? UpdatedAt { get; set; }
    public string? ApprovedBy { get; set; }
    public string? ApprovedAt { get; set; }
    public Dictionary<string, FieldProvenanceEntry> Fields { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    // Transient save-pipeline state (Phase 3: SQL JSONB `(fields - @removed) || @patch`).
    public bool IsDirty { get; set; }
    public bool IsNewClientKey { get; set; }
    public HashSet<string> RemovedFields { get; set; } = new(StringComparer.OrdinalIgnoreCase);
}
