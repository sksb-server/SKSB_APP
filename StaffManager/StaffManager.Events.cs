namespace SKSB_App.StaffManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.RuntimeUI.DateFilter;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Entry;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.Entry;

public class Events : ManagerEventsBase<List<StaffRecord>>
{
    // =========================================================================
    // 1. MODULE SAVE CONTRACT
    // =========================================================================
    // Static so it is fully initialised before ManagerEventsBase's constructor reads Contract.
    public static readonly SaveContract<List<StaffRecord>> StaffSyncDescriptor = new()
    {
        ModuleName = "Staff Manager",
        ServerTableName = "staff_master",
        ProvenanceTableKeys = new[] { "AllStaffsTable", "StaffSalaryTable", "StaffLeavesTable", "VehicleLicensesTable", "SkillLicensesTable", "WorkPermitsTable", "SkillLicenseTypesTable" },
        WindowCaption = "Staff_Manager",
        MasterSheetAliases = SheetMapper.MasterSheetAliases,
        MasterTableName = SheetMapper.MasterTableName,
        EnumsToSync = new[]
        {
            typeof(Department),
            typeof(ContractStatus),
            typeof(VehicleLicenseClass),
            typeof(VehicleLicenseStatus),
            typeof(SkillLicenseStatus),
            typeof(WorkPermitStatus),
            typeof(SalaryBasis),
            typeof(StaffLeaveStatus),
            typeof(DateFilterScope)
        },
        ExtractAndValidate = () => SheetMapper.ExtractStaffRecordsWithDiagnostics(),
        IsDatasetEmpty = list => list == null || list.Count == 0,
        SaveToServer = list => (ServerSyncCommands.SaveStaffSilent(list, out string err), err),
        SaveToServerWithConflictCheck = (list, force) =>
        {
            bool ok = ServerSyncCommands.SaveStaffWithDelta(list, force, out string err, out var conflicts);
            return (ok, err, conflicts);
        },
        // "Keep Server Values" in the pane's Conflict Mode: re-baseline only the conflicting rows.
        OnAcceptServerValues = ServerSyncCommands.AcceptServerConflictBaselines,
        SaveToOffline = list => ServerSyncCommands.SaveStaffOffline(list),
        PopulateWorksheet = list => SheetMapper.PopulateWorksheet(list),
        // Authoritative re-fetch after a delta save: brings back server-assigned license IDs and rows added by
        // other users, and refreshes the delta baselines. Queued source files are then uploaded and linked to the
        // now-saved rows (re-fetched so the 'Source File' labels show the linked names).
        RefreshAfterSave = savedList =>
        {
            var fresh = ServerSyncCommands.FetchStaffRecords();
            if (fresh != null && StaffFilesCoordinator.FlushPendingUploads(fresh) > 0)
                fresh = ServerSyncCommands.FetchStaffRecords();
            SheetMapper.PopulateWorksheet(fresh ?? savedList);
            SKSB_App.Core.RuntimeUI.FileTree.FileTreeTaskPaneManager.RefreshActiveIfVisible();
        },
        // Startup + "Load from System": PostgreSQL (+ Staff Files) is the source of truth; no SQL Payroll dependency.
        FetchFromServer = () => ServerSyncCommands.FetchStaffRecords(),
        // Leaves imported from SQL Payroll (id below the manual floor) get a non-dirty external row source.
        HydrateProvenance = list =>
        {
            foreach (var l in list.SelectMany(s => s.Leaves ?? new()))
                if (l.LeaveID > 0 && l.LeaveID < StaffLeave.ManualLeaveIdFloor)
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.SeedRowSource("StaffLeavesTable",
                        l.LeaveID.ToString(System.Globalization.CultureInfo.InvariantCulture), SKSB_App.Core.Types.Attributes.ExternalSystems.SqlPayroll);
        },
        ValidateOfflinePayload = list => list != null && list.Count > 0 && list.TrueForAll(s => s.StaffID > 0),
        FormatConflictSummary = (local, server) =>
        {
            int localVLic = local.Sum(s => s.VehicleLicenses?.Count ?? 0);
            int localSLic = local.Sum(s => s.SkillLicenses?.Count ?? 0);
            int serverVLic = server.Sum(s => s.VehicleLicenses?.Count ?? 0);
            int serverSLic = server.Sum(s => s.SkillLicenses?.Count ?? 0);
            int localPermits = local.Sum(s => s.WorkPermits?.Count ?? 0);
            int serverPermits = server.Sum(s => s.WorkPermits?.Count ?? 0);
            int localSalaries = local.Sum(s => s.Salaries?.Count ?? 0);
            int serverSalaries = server.Sum(s => s.Salaries?.Count ?? 0);
            int localLeaves = local.Sum(s => s.Leaves?.Count ?? 0);
            int serverLeaves = server.Sum(s => s.Leaves?.Count ?? 0);

            return $"  Local Offline : {local.Count} staff(s), {localVLic} vehicle license(s), {localSLic} skill license(s), {localPermits} work permit(s), {localSalaries} salary row(s), {localLeaves} leave(s)\n" +
                   $"  Server Copy   : {server.Count} staff(s), {serverVLic} vehicle license(s), {serverSLic} skill license(s), {serverPermits} work permit(s), {serverSalaries} salary row(s), {serverLeaves} leave(s)";
        }
    };

    protected override SaveContract<List<StaffRecord>> Contract => StaffSyncDescriptor;

    public override void AutoOpen()
    {
        base.AutoOpen();
        SheetMapper.RegisterSummaryHooks();
        SheetMapper.RegisterSkillTypeCascadeHooks();
        StaffFileActionOverlay.Register();
        StaffFilesCoordinator.RegisterSourceTabProvider();
    }

    public override void AutoClose()
    {
        SheetMapper.UnregisterSummaryHooks();
        SheetMapper.UnregisterSkillTypeCascadeHooks();
        StaffFileActionOverlay.Unregister();
        StaffFilesCoordinator.UnregisterSourceTabProvider();
        CustomDropdowns.Clear();
        base.AutoClose();
    }

    // =========================================================================
    // 2. LOOKUP SYNCHRONISATION (runs on the Excel macro thread via the base class)
    // =========================================================================
    protected override void SyncCustomLookups(bool isInteractive)
    {
        // External Vehicle Plates -> 'Data' sheet. Online Mode: PostgreSQL only; Offline Mode: local snapshot only.
        // VehiclePlateList and VehiclePlateTypeList stay index-aligned ("PLATE — Type" dropdown labels).
        DataList.SyncVehiclePlateLists(ServerSyncHelper.LoadVehiclePlateDirectory("StaffManager"));

        // Emoji palette behind SkillLicenseTypesTable[Display Icon]
        DataList.SyncValues("DisplayIconList", SkillCatalog.DisplayIcons);

        // Internal companies owned by CompanyManager (company_master.is_internal). Offline/empty -> keep existing list.
        try
        {
            var companies = ServerSyncHelper.FetchAuthoritativeList<string>("StaffManager", "InternalCompanyList", db =>
                    db.Query<string>("SELECT legal_company_name FROM company_master WHERE is_internal = TRUE AND is_active = TRUE ORDER BY company_id;").ToList())
                .Where(n => !string.IsNullOrWhiteSpace(n))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (companies.Count > 0) DataList.SyncValues("InternalCompanyList", companies);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] InternalCompanyList sync skipped: {ex.Message}");
        }

        // SkillLicenseTypesTable & SkillLicenseTypeList
        SheetMapper.PopulateSkillLicenseTypesTable(showDialogIfFailed: isInteractive);
        SheetMapper.PopulateAllowanceTypesTable(); // no-op when the template has no AllowanceTypesTable
    }

    // =========================================================================
    // 3. COMMAND ENTRY POINTS (Excel-DNA only registers commands on non-generic types)
    // =========================================================================
    public static void RunHotKeySave() => ExecuteHotKeySave();

    public static void RunDelayedAutoLoad() => ExecuteDelayedAutoLoad();
}
