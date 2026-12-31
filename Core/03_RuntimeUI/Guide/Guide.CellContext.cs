namespace SKSB_App.Core.RuntimeUI.Guide;

using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.TableRowManager;
using SKSB_App.Core.Types.Attributes;
using SKSB_App.Core.WorkbookSave.Provenance;

/// <summary>Where the active cell sits relative to an Excel table (ListObject).</summary>
public enum CellZone
{
    /// <summary>No workbook / sheet / selection is available.</summary>
    None,

    /// <summary>The cell is not inside any ListObject.</summary>
    OutsideTable,

    /// <summary>The cell is a table header cell.</summary>
    Header,

    /// <summary>The cell is a table data body cell.</summary>
    Data,

    /// <summary>The cell is in the table Total row.</summary>
    Total
}

/// <summary>
/// Pure managed snapshot of everything the Cell Guide panel shows about one cell.
/// Built on Excel's macro thread by <see cref="CellContextInspector"/>; holds NO COM references, so it is
/// safe to keep inside WinForms controls and to re-render later (e.g. after a language switch).
/// </summary>
public enum ProvenanceTagTone
{
    Neutral,
    Manual,
    Auto,
    File,
    External,
    Derived,
    Approved,
    Pending,
    Draft,
    Default,
    Locked,
    Overridable
}

public sealed record ProvenanceTag(string Text, ProvenanceTagTone Tone = ProvenanceTagTone.Neutral, string? TooltipText = null);

public sealed record SourceJumpItem(string Label, string? ValuePreview, string? TargetSheet, string? TargetTable, string? TargetColumnHeader, int? TargetSheetRow = null, Action? CustomAction = null, string? ActionLabel = null);

public sealed record SourceFileItem(string DisplayName, long? FileId, string? RelativePath, bool IsOriginalSupposedFile, string? Note);

public sealed class CellGuideSnapshot
{
    // ---- Location -------------------------------------------------------------------------
    public string SheetName { get; set; } = string.Empty;
    public string CellAddress { get; set; } = string.Empty;
    public long SelectedCellCount { get; set; } = 1;
    public CellZone Zone { get; set; } = CellZone.None;

    // ---- Table ----------------------------------------------------------------------------
    public string? TableName { get; set; }
    public TableNature? TableNature { get; set; }
    public bool IsHistoryPreservingTable { get; set; }
    public string? ColumnHeader { get; set; }

    // ---- Module-provided row workflow guidance (Data zone only) ----
    public string? WorkflowGuidanceTitle { get; set; }
    public string? WorkflowGuidanceBody { get; set; }

    // ---- Cell content ---------------------------------------------------------------------
    public string? CurrentValuePreview { get; set; }
    public bool HasExcelFormula { get; set; }
    public string? FormulaHint { get; set; }

    // ---- Rule metadata (RuleRegistry) -----------------------------------------------------
    public bool HasRule { get; set; }
    public bool IsRequired { get; set; }
    public bool IsWarningOnly { get; set; }
    public bool IsStrictlyCalculated { get; set; }
    public bool IsReadOnly { get; set; }
    public bool HasDropdown { get; set; }
    public bool IsMultiSelect { get; set; }

    public bool HasDefaultValue { get; set; }
    public DefaultKind DefaultKind { get; set; } = DefaultKind.None;
    public string? DefaultLiteral { get; set; }

    public List<string> SyncTargets { get; set; } = new();
    public List<string> SyncedFromSources { get; set; } = new();

    /// <summary>Sibling columns referenced by this column's C# calculation expression.</summary>
    public List<string> CalculatedFromSources { get; set; } = new();

    /// <summary>Sibling columns that react (sync, count, dropdown, guard, date rule, calculation) when this column changes.</summary>
    public List<string> AffectedColumns { get; set; } = new();

    /// <summary>"Table (Col1, Col2)" descriptions of the child collections this column rolls up from.</summary>
    public List<string> RollupDescriptions { get; set; } = new();

    public string? DateMustBeGreaterThanHeader { get; set; }
    public bool DateMustBeGreaterThanAllowEqual { get; set; }

    public ColumnFormatKind FormatKind { get; set; } = ColumnFormatKind.None;
    public string? ExcelNumberFormat { get; set; }
    public bool IsDateColumn { get; set; }
    public bool IsNumericColumn { get; set; }

    // ---- Native Excel Data Validation input message ---------------------------------------
    public string? ExcelValidationTitle { get; set; }
    public string? ExcelValidationMessage { get; set; }

    // ---- Data provenance (plain BCL strings, already localized on the macro thread) --------
    /// <summary>Static column origin (<c>DataOriginKind</c> name, e.g. "Manual", "Derived", "FromFile").</summary>
    public string StaticOriginKind { get; set; } = string.Empty;
    /// <summary>Live per-cell origin line, e.g. "Typed by Ali at 01 Jan 2026 09:30, replacing the default (Today)".</summary>
    public string? ProvenanceHeadline { get; set; }
    /// <summary>Extra detail (live upstream inputs, formula) for derived cells.</summary>
    public string? ProvenanceDetail { get; set; }
    /// <summary>Static rule explanation for the column ("You type this value", "Looked up from ...").</summary>
    public string? ProvenanceRuleLine { get; set; }
    /// <summary>Live per-cell origin kind (FieldProvenanceEntry.Origin) when a tracked entry exists.</summary>
    public string? LiveOriginKind { get; set; }
    /// <summary>Row-level source (tracked RowSource, legacy Source column, or salary Remarks).</summary>
    public string? LiveRowSource { get; set; }
    /// <summary>Row-level creation / update / source line.</summary>
    public string? RowProvenanceLine { get; set; }
    /// <summary>Append-only change history (newest first) of this cell/field; empty when untracked.</summary>
    public List<ProvenanceHistoryEntry> HistoryEntries { get; set; } = new();
    /// <summary>Compact tag/badge form of the cell's provenance (tooltips carry the full sentences).</summary>
    public List<ProvenanceTag> ProvenanceTags { get; set; } = new();
    /// <summary>Compact tag/badge form of the row-level provenance.</summary>
    public List<ProvenanceTag> RowProvenanceTags { get; set; } = new();
    /// <summary>Header of the file-slot column this column's value is read from (FromFile columns).</summary>
    public string? RequiredFileHeader { get; set; }
    public bool AllowManualOverride { get; set; } = true;
    /// <summary>True when the value may come from AI / file extraction (FromFile column, or table-level DataSource file).</summary>
    public bool SupportsAiOrFileInput { get; set; }
    /// <summary>Extractor name for FromFile columns.</summary>
    public string? FileExtractorName { get; set; }

    // ---- Source tab (pure BCL; no COM refs) -----------------------------------------------
    public List<SourceJumpItem> SourceJumps { get; set; } = new();
    public SourceFileItem? LinkedFile { get; set; }
    public SourceFileItem? OriginalSourceFile { get; set; }
    public string? RowFileSlotHeader { get; set; }
    public string? RowFileSlotText { get; set; }
    public string? EditedFromSummary { get; set; }
    public string? OriginDisplayName { get; set; }
    public string? SourceSummaryNote { get; set; }
    public bool ShowSourceFilesCard { get; set; } = true;
    public string? SourceFilesHiddenReason { get; set; }
    public string? EntityIdForFileTree { get; set; }
    public bool SupportsRowApproval { get; set; }
    public bool IsRowApproved { get; set; }
    /// <summary>"Black", "Amber", "Purple", "Blue", "Grey" or null (no explanation).</summary>
    public string? CellTextColorState { get; set; }
    /// <summary>Localized plain-language reason for <see cref="CellTextColorState"/>.</summary>
    public string? CellTextColorReason { get; set; }
    public string? RowApprovedBy { get; set; }
    public string? RowApprovedAt { get; set; }
    public bool CanApproveRow { get; set; }
    public bool RowHasRequiredFile { get; set; }
    public string? RowKeyForApproval { get; set; }
    public string? TableNameForApproval { get; set; }
    public string? SheetNameForApproval { get; set; }
    /// <summary>1-based data body row index of the selected cell.</summary>
    public int RowIndexInTable { get; set; }

    /// <summary>Plain-language description of the default rule in the ACTIVE language (computed on demand).</summary>
    public string? DefaultKindDescription => !HasDefaultValue ? null : DefaultKind switch
    {
        DefaultKind.Literal => Loc.Tip("guide.default.literal", DefaultLiteral ?? string.Empty),
        DefaultKind.Today => Loc.Tip("guide.default.today"),
        DefaultKind.DateOffsetDays or DefaultKind.DateOffsetMonths => Loc.Tip("guide.default.dateOffset"),
        DefaultKind.AutoIncrement => Loc.Tip("guide.default.autoIncrement"),
        _ => Loc.Tip("guide.default.generic")
    };

    public bool IsLocked => IsStrictlyCalculated || IsReadOnly;

    public static CellGuideSnapshot Empty() => new() { Zone = CellZone.None };
}
