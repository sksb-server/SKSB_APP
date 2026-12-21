namespace SKSB_App.Core.Types.Attributes;

// =========================================================================
// COLUMN / TABLE DATA PROVENANCE (Layer 1 - declarative schema lineage)
// =========================================================================

/// <summary>Where the value of a column ultimately comes from.</summary>
public enum DataOriginKind
{
    /// <summary>Audit failure value: must never survive origin resolution.</summary>
    Unspecified = 0,
    /// <summary>The user types it.</summary>
    Manual,
    /// <summary>Deterministic from the live row / rollup / C# mapper (never stored in the DB).</summary>
    Derived,
    /// <summary>Seeded by a default rule; the user may override it.</summary>
    Default,
    /// <summary>Extracted from an uploaded file / statement / letter.</summary>
    FromFile,
    /// <summary>The column itself is a file button (Source File / Files / Claim Files / Proof).</summary>
    FileSlot,
    /// <summary>Written by an external system (SQL Payroll, SQL Accounting, ZKTeco, Telegram...).</summary>
    ExternalSystem,
    /// <summary>Auto-assigned key (AutoIncrement or DB sequence).</summary>
    SystemId
}

/// <summary>Allow-list of external system names accepted by <see cref="ColumnExternalSourceAttribute"/>.</summary>
public static class ExternalSystems
{
    public const string SqlPayroll = "SQL Payroll";
    public const string SqlAccounting = "SQL Accounting";
    public const string ZkTeco = "ZKTeco";
    public const string Telegram = "Telegram";
    public const string SksbAuth = "SKSB Auth";

    public static readonly IReadOnlyList<string> All = new[] { SqlPayroll, SqlAccounting, ZkTeco, Telegram, SksbAuth };
}

/// <summary>Known file extractor names accepted by <see cref="ColumnFromFileAttribute"/>.</summary>
public static class FileExtractors
{
    public const string FuelStatementImport = "FuelStatementImport";
    public const string OdometerReconcile = "OdometerReconcile";
    public const string LetterIJob = "LetterIJob";
    public const string ClaimImport = "ClaimImport";
}

/// <summary>
/// Explicit origin for a column, or (on a class) the default origin for every column in that class that has no more specific origin
/// (e.g. summary/rollup row DTOs).
/// </summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Class, AllowMultiple = false, Inherited = true)]
public sealed class ColumnOriginAttribute : Attribute
{
    public DataOriginKind Kind { get; }
    public string Detail { get; set; } = "";
    public bool AllowManualOverride { get; set; } = true;

    public ColumnOriginAttribute(DataOriginKind kind)
    {
        Kind = kind;
    }
}

/// <summary>Column value is extracted from an uploaded file held in <see cref="SourceFileHeader"/>.</summary>
[AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
public sealed class ColumnFromFileAttribute : Attribute
{
    public string SourceFileHeader { get; }
    public string Extractor { get; }
    public bool AllowManualOverride { get; }

    public ColumnFromFileAttribute(string sourceFileHeader, string extractor, bool allowManualOverride = true)
    {
        SourceFileHeader = sourceFileHeader;
        Extractor = extractor;
        AllowManualOverride = allowManualOverride;
    }
}

/// <summary>Column value is owned by an external system (see <see cref="ExternalSystems"/>).</summary>
[AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
public sealed class ColumnExternalSourceAttribute : Attribute
{
    public string System { get; }
    public string Detail { get; }
    public bool AllowManualOverride { get; }

    public ColumnExternalSourceAttribute(string system, string detail = "", bool allowManualOverride = false)
    {
        System = system;
        Detail = detail;
        AllowManualOverride = allowManualOverride;
    }
}

/// <summary>
/// Declarative table policy. Mirrors (and is audited against) <c>TableRowManager.GetTableNatureByName</c> and
/// <c>StackedEntryGuard.IsStackedTable</c>. When a class binds several <c>[ExcelTable]</c>s, use <see cref="TableName"/> to scope a policy
/// to one table; a policy without <see cref="TableName"/> applies to every table of the class.
/// </summary>
[AttributeUsage(AttributeTargets.Class, AllowMultiple = true, Inherited = true)]
public sealed class TablePolicyAttribute : Attribute
{
    /// <summary>True = append-only (TableNature.Additive); false = TableNature.Absolute.</summary>
    public bool IsAdditive { get; set; }
    public bool HistoryGuard { get; set; }

    /// <summary>Row key column header; null/empty for non-persisted summary tables.</summary>
    public string? PrimaryKeyHeader { get; set; }
    public string? RequiredFileHeader { get; set; }

    /// <summary>Shared persistence key across sibling tables (e.g. "ClaimsTable" for ClaimsOutTable/ClaimsInTable).</summary>
    public string? CanonicalTableKey { get; set; }

    /// <summary>Optional per-table scope when the class has multiple [ExcelTable]s.</summary>
    public string? TableName { get; set; }

    /// <summary>False for read-only summary/rollup tables.</summary>
    public bool IsPersisted { get; set; } = true;

    /// <summary>Role of attached files for this table (data source vs. proof only).</summary>
    public FileAttachmentRole FileRole { get; set; } = FileAttachmentRole.None;

    /// <summary>Review workflow applied to rows of this table.</summary>
    public ReviewMode ReviewMode { get; set; } = ReviewMode.None;
}

/// <summary>How an attached file relates to its row.</summary>
public enum FileAttachmentRole
{
    None = 0,
    /// <summary>The file is the source of the row's data.</summary>
    DataSource,
    /// <summary>The file only proves the row; it is not a data source.</summary>
    ProofOnly
}

/// <summary>Review workflow for a table.</summary>
public enum ReviewMode
{
    None = 0,
    ApprovableRejectable,
    VerifyOnly,
    WorkflowStatus
}
