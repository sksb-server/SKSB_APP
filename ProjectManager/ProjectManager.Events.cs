namespace SKSB_App.ProjectManager;

using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Entry;
using SKSB_App.Core.WorkbookSave.Entry;

public class Events : ManagerEventsBase<List<ProjectRecord>>
{
    // =========================================================================
    // 1. MODULE SAVE CONTRACT
    // =========================================================================
    // Static so it is fully initialised before ManagerEventsBase's constructor reads Contract.
    public static readonly SaveContract<List<ProjectRecord>> ProjectSyncDescriptor = new()
    {
        ModuleName = "Project Manager",
        ServerTableName = "project_master",
        ProvenanceTableKeys = new[] { "AllProjectsTable" },
        WindowCaption = "Project_Manager",
        MasterSheetAliases = SheetMapper.MasterSheetAliases,
        MasterTableName = SheetMapper.MasterTableName,
        EnumsToSync = new[]
        {
            typeof(ProjectType),
            typeof(GeneralProjectType),
            typeof(InternalProjectType),
            typeof(ProjectDistrict),
            typeof(ProjectPriority),
            typeof(ProjectStatus),
            typeof(ProjectCategory),
            typeof(GeneralProjectCategory),
            typeof(Shifts)
        },
        ExtractAndValidate = () => SheetMapper.ExtractProjectRecordsWithDiagnostics(),
        IsDatasetEmpty = list => (list == null || list.Count == 0),
        // Companies and the summary selector must populate even before the first project exists.
        PopulateStartupWhenEmpty = true,
        SaveToServer = list => (ServerSyncCommands.SaveProjectsSilent(list, out string err), err),
        SaveToServerWithConflictCheck = (list, force) =>
        {
            bool ok = ServerSyncCommands.SaveProjectsWithDelta(list, force, out string err, out var conflicts);
            return (ok, err, conflicts);
        },
        // "Keep Server Values" in the pane's Conflict Mode: re-baseline only the conflicting rows.
        OnAcceptServerValues = ServerSyncCommands.AcceptServerConflictBaselines,
        SaveToOffline = list => ServerSyncCommands.SaveProjectsOffline(list),
        PopulateWorksheet = list => SheetMapper.PopulateWorksheet(list),
        // Authoritative re-fetch after a delta save: refreshes the project / company delta baselines (companies are
        // re-fetched by PopulateWorksheet) and brings in rows added by other users.
        RefreshAfterSave = savedList =>
        {
            // Upload queued PDF-import letters now that project_master is committed.
            ProjectFilesCoordinator.FlushPendingUploads(savedList);
            var fresh = ServerSyncCommands.FetchProjectRecords();
            SheetMapper.PopulateWorksheet(fresh ?? savedList);
            SKSB_App.Core.RuntimeUI.FileTree.FileTreeTaskPaneManager.RefreshActiveIfVisible();
        },
        FetchFromServer = () => ServerSyncCommands.FetchProjectRecords(),
        HydrateProvenance = list =>
        {
            foreach (var p in list)
            {
                string? key = SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.NormalizeRowKey(p.ProjectCode);
                if (key != null && !string.IsNullOrWhiteSpace(p.ProjectDetails.CreatedBy))
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.SeedRowSource("AllProjectsTable", key, null, p.ProjectDetails.CreatedBy);
                if (key != null && (!string.IsNullOrWhiteSpace(p.ProjectDetails.ApprovedBy) || p.ProjectDetails.ApprovedAt.HasValue))
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.SeedRowApproval("AllProjectsTable", key, p.ProjectDetails.ApprovedBy, p.ProjectDetails.ApprovedAt);
            }
        },
        ValidateOfflinePayload = list => list.Count > 0 && list.TrueForAll(p => !string.IsNullOrWhiteSpace(p.ProjectCode)),
        FormatConflictSummary = (local, server) =>
            $"  Local Offline : {local.Count} project(s)\n" +
            $"  Server Copy   : {server.Count} project(s)"
    };

    protected override SaveContract<List<ProjectRecord>> Contract => ProjectSyncDescriptor;

    // =========================================================================
    // 2. SHEET-CHANGE OBSERVER (auto Project Code / SQL Account Project on General & Internal Projects)
    // =========================================================================
    // Pinned in a static field so the same delegate instance is registered and later unregistered.
    private static readonly Action<dynamic, dynamic> SheetObserver = SheetMapper.OnSheetChanged;

    public override void AutoOpen()
    {
        base.AutoOpen();
        ParameterCells.RegisterChangeObserver(SheetObserver);
        SheetMapper.RegisterSummaryHooks();
        SheetMapper.RegisterFocusFilterHooks();
        DynamicCostToggle.Register();
        SheetMapper.RegisterStatusDropdown();
        ProjectFileActionOverlay.Register();
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterWorkflowGuideProvider(SheetMapper.GeneralTableName, SheetMapper.BuildRowWorkflowGuide);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.RegisterWorkflowGuideProvider(SheetMapper.InternalTableName, SheetMapper.BuildRowWorkflowGuide);
        ProjectFilesCoordinator.RegisterSourceTabProvider();
    }

    public override void AutoClose()
    {
        ProjectFileActionOverlay.Unregister();
        ProjectFilesCoordinator.UnregisterSourceTabProvider();
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterWorkflowGuideProvider(SheetMapper.GeneralTableName);
        SKSB_App.Core.RuntimeUI.Guide.CellContextInspector.UnregisterWorkflowGuideProvider(SheetMapper.InternalTableName);
        SheetMapper.UnregisterSummaryHooks();
        SheetMapper.UnregisterFocusFilterHooks();
        DynamicCostToggle.Unregister();
        ParameterCells.UnregisterChangeObserver(SheetObserver);
        CustomDropdowns.Clear();
        base.AutoClose();
    }

    // =========================================================================
    // 3. LOOKUP SYNCHRONISATION (runs on the Excel macro thread via the base class)
    // =========================================================================
    protected override void SyncCustomLookups(bool isInteractive)
    {
        // Staff / vehicle / company / project lists come straight from PostgreSQL (offline snapshot as fallback),
        // so the Data sheet never shows placeholders just because other managers were not opened on this machine.
        ServerSyncCommands.SyncLookupLists();
    }

    // =========================================================================
    // 4. COMMAND ENTRY POINTS (Excel-DNA only registers commands on non-generic types)
    // =========================================================================
    public static void RunHotKeySave() => ExecuteHotKeySave();

    public static void RunDelayedAutoLoad() => ExecuteDelayedAutoLoad();
}
