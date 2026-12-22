namespace SKSB_App.Core.WorkbookSave.Entry;

using ExcelDna.Integration;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.WorkbookSave.Provenance;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;

/// <summary>
/// Result of a draft-aware "Load from System" (<see cref="ISaveContract.FetchForReconciledLoad"/>).
/// <paramref name="Cancelled"/> aborts the load with the workbook left intact; otherwise <paramref name="Populate"/>
/// writes the (merged) dataset and <paramref name="PostLoadStatusMessage"/> replaces the standard status-bar confirmation.
/// </summary>
public sealed record ReconciledLoadResult(bool Cancelled, bool IsEmpty, Action? Populate, string? PostLoadStatusMessage = null);

/// <summary>
/// Non-generic view of a <see cref="SaveContract{T}"/>. Lets COM-facing classes (Ribbon controllers)
/// drive a module without carrying a generic type argument: the CLR does not expose a COM class
/// interface for any type with a generic class in its inheritance chain, which would make every
/// Ribbon callback unreachable from Excel.
/// </summary>
public interface ISaveContract
{
    string ModuleName { get; }
    string[] MasterSheetAliases { get; }
    string MasterTableName { get; }
    Action<bool>? SyncLookups { get; }

    /// <summary>Runs the full validate + persist pipeline (<see cref="SaveEntry.Save{T}"/>).</summary>
    void Save();

    /// <summary>Runs extraction + validation only and shows the results in the Validation Task Pane (<see cref="SaveEntry.Validate{T}"/>).</summary>
    void Validate();

    /// <summary>
    /// Fetches the dataset and returns whether it is empty, plus an action that populates the worksheet
    /// with it (null when nothing was fetched or the module has no populate routine).
    /// </summary>
    (bool IsEmpty, Action? Populate) FetchForPopulate();

    /// <summary>True while an offline save is queued for upload (<c>*_PendingUpload.json</c> exists).</summary>
    bool HasPendingUpload { get; }

    /// <summary>Deletes the queued offline upload.</summary>
    void ClearPendingUpload();

    /// <summary>True while a "Save Draft &amp; Close" draft (<c>*_Draft.json</c>) with unfixed errors exists.</summary>
    bool HasLocalDraft { get; }

    /// <summary>Deletes the local draft (never uploaded to the server).</summary>
    void ClearLocalDraft();

    /// <summary>Number of unsaved draft entries (0 when the module does not count drafts). Must never throw.</summary>
    int UnsavedDraftCount { get; }

    /// <summary>True when "Load from System" reconciles drafts against the server instead of discarding the local draft.</summary>
    bool HasDraftReconciliation { get; }

    /// <summary>Draft-aware fetch (macro thread): compares drafts to the server copy and returns a merged populate action.</summary>
    ReconciledLoadResult FetchForReconciledLoad();

    /// <summary>Applies the module window caption, with an <c>[OFFLINE MODE]</c> / <c>[LOCAL DRAFT]</c> suffix when applicable.</summary>
    void UpdateWindowCaption();

    /// <summary>
    /// Runs the module's post-load hook (e.g. an advisory dialog) on the macro thread after the worksheets were
    /// populated and Excel's ScreenUpdating / EnableEvents / Calculation state was restored.
    /// </summary>
    void NotifyAfterLoad();
}

public class SaveContract<T> : ISaveContract
{
    public string ModuleName { get; set; } = "Manager";
    public string ServerTableName { get; set; } = string.Empty;

    // =========================================================================
    // 1. WORKBOOK IDENTIFICATION & STARTUP CONFIGURATION
    // =========================================================================
    public string WindowCaption { get; set; } = string.Empty;
    public string[] MasterSheetAliases { get; set; } = Array.Empty<string>();
    public string MasterTableName { get; set; } = string.Empty;
    public Type[] EnumsToSync { get; set; } = Array.Empty<Type>();

    // =========================================================================
    // 2. SAVE / LOAD PIPELINE DELEGATES
    // =========================================================================
    public Func<(T? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings)> ExtractAndValidate { get; set; } = null!;
    public Predicate<T?> IsDatasetEmpty { get; set; } = data => data == null;

    /// <summary>
    /// When true, an empty (but non-null) server dataset still runs <see cref="PopulateWorksheet"/> on startup,
    /// so auxiliary/reference tables (e.g. fuel companies, workshops) load even before any master record exists.
    /// </summary>
    public bool PopulateStartupWhenEmpty { get; set; }
    public Func<T, (bool Success, string ErrorMessage)> SaveToServer { get; set; } = null!;

    /// <summary>
    /// Optional delta save with optimistic concurrency. Arg 2 is <c>forceOverwrite</c>. When the save is rolled back
    /// because other users changed the same rows, return <c>Success = false</c> with a non-empty <c>Conflicts</c>
    /// list; <see cref="SaveEntry"/> then lists the field-level diffs in the Validation Task Pane (Conflict Mode) with
    /// "Keep Server Values" / "Overwrite Server &amp; Save". Takes precedence over <see cref="SaveToServer"/> for
    /// interactive saves.
    /// </summary>
    public Func<T, bool, (bool Success, string ErrorMessage, IReadOnlyList<ConcurrencyConflict>? Conflicts)>? SaveToServerWithConflictCheck { get; set; }

    /// <summary>
    /// Runs after "Keep Server Values" wrote the server's values into the conflicting cells: the module refreshes the
    /// delta baselines of ONLY those rows to the server's latest fingerprint / <c>updated_at</c>, so the next save
    /// treats them as unchanged while every other edited row keeps its local edits and original baseline.
    /// </summary>
    public Action<IReadOnlyList<ConcurrencyConflict>>? OnAcceptServerValues { get; set; }

    /// <summary>
    /// Offline-save hook: modules with auxiliary tables override it to snapshot those tables too. It must also
    /// persist the master payload (default: <see cref="OfflineSnapshot.SaveOfflineSnapshot{T}"/>).
    /// </summary>
    public Action<T>? SaveToOffline { get; set; }

    /// <summary>Offline save: module hook (or default) writes <c>*_data.json</c> + <c>*_PendingUpload.json</c>.</summary>
    public void SaveOffline(T data)
    {
        if (SaveToOffline != null) SaveToOffline(data);
        else OfflineSnapshot.SaveOfflineSnapshot(data);
        if (ProvenanceTableKeys is { Count: > 0 }) ProvenanceStore.SaveDirtyTableSidecars();
    }

    public Action<T>? PopulateWorksheet { get; set; }

    /// <summary>
    /// Optional lightweight post-save refresh. When set, <see cref="SaveEntry"/> runs it after a successful save
    /// instead of the full <see cref="PopulateWorksheet"/> (e.g. to avoid rewriting large append-only tables).
    /// </summary>
    public Action<T>? RefreshAfterSave { get; set; }
    private Func<T?>? _fetchFromServer;

    /// <summary>
    /// Provenance tables (canonical table keys) owned by this module. When set, loads overlay
    /// <see cref="ProvenanceRepository.LoadIntoTracker"/> and successful saves flush dirty rows.
    /// </summary>
    public IReadOnlyList<string>? ProvenanceTableKeys { get; init; }

    /// <summary>Runs after a server fetch to hydrate known external row sources (non-dirty) from domain columns.</summary>
    public Action<T>? HydrateProvenance { get; set; }

    public Func<T?>? FetchFromServer
    {
        get
        {
            var inner = _fetchFromServer;
            if (inner == null || ProvenanceTableKeys is not { Count: > 0 } keys) return inner;
            return () =>
            {
                var data = inner();
                ProvenanceRepository.LoadIntoTracker(keys.ToArray());
                try { if (data != null) HydrateProvenance?.Invoke(data); } catch { }
                return data;
            };
        }
        set => _fetchFromServer = value;
    }

    /// <summary>Flushes dirty provenance after a successful server save (sidecar only while offline).</summary>
    public void FlushProvenance()
    {
        if (ProvenanceTableKeys is { Count: > 0 } keys) ProvenanceRepository.FlushDirty(keys.ToArray());
    }
    public Action<bool>? SyncLookups { get; set; }
    public Predicate<T>? ValidateOfflinePayload { get; set; }
    public Func<T, T, string>? FormatConflictSummary { get; set; }

    /// <summary>
    /// Last chance to stop a commit: runs after validation (and the empty-dataset check) and before anything is
    /// written. Return false to cancel the save / keep the workbook open on close. Typically wired to
    /// <c>PastRecordGuard</c>. Not used for the silent offline-upload on startup.
    /// </summary>
    public Func<T, bool>? ConfirmBeforeSave { get; set; }

    /// <summary>Optional pre-commit hook that runs only when the user chose "Proceed with Save" after reviewing warnings.</summary>
    public Action<T>? OnProceedWithWarnings { get; set; }

    /// <summary>
    /// Optional post-commit close check (runs only after validation passed and data committed to the server).
    /// Return <c>true</c> to proceed with closing, or <c>false</c> to cancel close and keep the workbook open.
    /// </summary>
    public Func<bool>? ConfirmCloseAfterSave { get; set; }

    /// <summary>
    /// Optional hook that runs after a startup load or a Ribbon "Load from System" finished populating the
    /// workbook (Excel state already restored). Typically shows an advisory / warnings dialog.
    /// </summary>
    public Action? OnAfterLoad { get; set; }

    public void NotifyAfterLoad() => OnAfterLoad?.Invoke();

    /// <summary>Optional unsaved-draft counter shown on the Ribbon status label. Must be cheap and never throw.</summary>
    public Func<int>? CountUnsavedDrafts { get; set; }

    /// <summary>
    /// Optional draft-aware "Load from System": when set, the Ribbon never prompts to discard the local draft upfront;
    /// the module compares drafts with the server copy and decides (keep / discard conflicting / cancel).
    /// </summary>
    public Func<ReconciledLoadResult>? FetchWithDraftReconciliation { get; set; }

    public int UnsavedDraftCount
    {
        get
        {
            try { return CountUnsavedDrafts?.Invoke() ?? 0; }
            catch { return 0; }
        }
    }

    public bool HasDraftReconciliation => FetchWithDraftReconciliation != null;

    public ReconciledLoadResult FetchForReconciledLoad()
    {
        if (FetchWithDraftReconciliation != null) return FetchWithDraftReconciliation();
        var (isEmpty, populate) = ((ISaveContract)this).FetchForPopulate();
        return new ReconciledLoadResult(false, isEmpty, populate);
    }

    // =========================================================================
    // 3. NON-GENERIC COMMAND SURFACE (ISaveContract)
    // =========================================================================
    void ISaveContract.Save() => SaveEntry.Save(this);

    void ISaveContract.Validate() => SaveEntry.Validate(this);

    public bool HasPendingUpload => OfflineSnapshot.HasPendingSnapshot<T>();

    public void ClearPendingUpload() => OfflineSnapshot.ClearPendingSnapshot<T>();

    public bool HasLocalDraft => WorkbookDraft.HasDraft<T>();

    public void ClearLocalDraft() => WorkbookDraft.Clear<T>();

    public void UpdateWindowCaption()
    {
        if (string.IsNullOrWhiteSpace(WindowCaption)) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            if (xlApp?.ActiveWindow == null) return;
            string caption;
            if (HasLocalDraft)
            {
#if DEBUG
                caption = ServerEnvironment.IsOffline ? $"{WindowCaption} [DEBUG - OFFLINE / LOCAL DRAFT]" : $"{WindowCaption} [DEBUG - LOCAL DRAFT]";
#else
                caption = ServerEnvironment.IsOffline ? $"{WindowCaption} [OFFLINE - LOCAL DRAFT]" : $"{WindowCaption} [LOCAL DRAFT - FIX ERRORS]";
#endif
            }
            else
            {
#if DEBUG
                caption = ServerEnvironment.IsOffline ? $"{WindowCaption} [DEBUG - OFFLINE MODE]" : $"{WindowCaption} [DEBUG SERVER]";
#else
                caption = ServerEnvironment.IsOffline ? $"{WindowCaption} [OFFLINE MODE]" : WindowCaption;
#endif
            }
            if (AuthContext.IsCurrentWorkbookApproveOnly) caption += " — [APPROVE-ONLY]";
            else if (AuthContext.CanEdit(AuthContext.ActiveModuleKey) && !AuthContext.CanApprove(AuthContext.ActiveModuleKey)) caption += " — [EDIT — NO APPROVE]";
            else if (AuthContext.IsCurrentWorkbookReadOnly) caption += " — [READ-ONLY]";
            xlApp.ActiveWindow.Caption = caption;
        }
        catch { }
    }

    (bool IsEmpty, Action? Populate) ISaveContract.FetchForPopulate()
    {
        if (FetchFromServer == null) return (true, null);

        T? data = FetchFromServer();
        bool isEmpty = IsDatasetEmpty(data);
        var populate = PopulateWorksheet;

        return data != null && populate != null
            ? (isEmpty, () => populate(data))
            : (isEmpty, null);
    }
}
