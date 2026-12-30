namespace SKSB_App.CompanyManager;

using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Entry;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.Entry;

public class Events : ManagerEventsBase<CompanyDataset>
{
    // =========================================================================
    // 1. MODULE SAVE CONTRACT
    // =========================================================================
    // Static so it is fully initialised before ManagerEventsBase's constructor reads Contract.
    public static readonly SaveContract<CompanyDataset> CompanySyncDescriptor = new()
    {
        ModuleName = "Company Manager",
        ServerTableName = "company_master",
        ProvenanceTableKeys = new[] { "AllCompaniesTable", "InternalCompaniesTable", "ClientsTable", "VendorsTable" },
        WindowCaption = "Company_Manager",
        MasterSheetAliases = SheetMapper.AllCompaniesAliases,
        MasterTableName = SheetMapper.AllCompaniesTableName,
        ExtractAndValidate = () => SheetMapper.ExtractCompanyDatasetWithDiagnostics(),
        IsDatasetEmpty = d => d == null || d.Companies.Count == 0,
        SaveToServer = d => (ServerSyncCommands.SaveCompaniesSilent(d, out string err), err),
        SaveToServerWithConflictCheck = (d, force) =>
        {
            bool ok = ServerSyncCommands.SaveCompaniesWithDelta(d, force, out string err, out var conflicts);
            return (ok, err, conflicts);
        },
        // "Keep Server Values" in the pane's Conflict Mode: re-baseline only the conflicting rows.
        OnAcceptServerValues = ServerSyncCommands.AcceptServerConflictBaselines,
        SaveToOffline = d => ServerSyncCommands.SaveCompaniesOffline(d),
        PopulateWorksheet = d => SheetMapper.PopulateWorksheet(d),
        // Authoritative re-fetch after a delta save: refreshes updated_at tokens and the delta baseline.
        RefreshAfterSave = saved => SheetMapper.PopulateWorksheet(ServerSyncCommands.FetchCompanyDataset() is { Companies.Count: > 0 } fresh ? fresh : saved),
        FetchFromServer = () => ServerSyncCommands.FetchCompanyDataset(),
        ValidateOfflinePayload = d => d != null && d.Companies.Count > 0 && d.Companies.TrueForAll(c => c.CompanyID > 0),
        FormatConflictSummary = (local, server) =>
            $"  Local Offline : {local.Companies.Count} company(ies), {local.BankAccounts.Count} bank account(s)\n" +
            $"  Server Copy   : {server.Companies.Count} company(ies), {server.BankAccounts.Count} bank account(s)"
    };

    protected override SaveContract<CompanyDataset> Contract => CompanySyncDescriptor;

    // =========================================================================
    // 2. LOOKUP SYNCHRONISATION (Data sheet; runs on the Excel macro thread via the base class)
    // =========================================================================
    protected override void SyncCustomLookups(bool isInteractive)
    {
        try
        {
            DataList.SyncValues("VendorCategoryList", SheetMapper.VendorCategories);
            DataList.SyncValues("ReviewStatusList", new[] { "Pending_Review", "Approved", "Rejected" });
        }
        catch (Exception ex)
        {
            SKSB_App.Core.Diagnostics.AppLogger.Warn($"[Company Manager] Category/Review list sync failed: {ex.Message}");
        }

        try
        {
            // Online: PostgreSQL cache of SQL Accounting projects; Offline: local snapshot written by Project Manager.
            var codes = ServerEnvironment.IsOnline
                ? ServerDispatcher.FetchActiveSqlAccountProjectCodes()
                : (OfflineSnapshot.Load<List<SqlAccountProjectCache>>() ?? new()).Select(c => c.Code).ToList();
            var clean = codes.Where(c => !string.IsNullOrWhiteSpace(c)).Select(c => c.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (clean.Count > 0) DataList.SyncValues("SqlAccountProjectList", clean);
        }
        catch (Exception ex)
        {
            SKSB_App.Core.Diagnostics.AppLogger.Warn($"[Company Manager] SqlAccountProjectList sync failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 3. COMMAND ENTRY POINTS (Excel-DNA only registers commands on non-generic types)
    // =========================================================================
    public override void AutoOpen()
    {
        base.AutoOpen();
        CompanyFileActionOverlay.Register();
    }

    public override void AutoClose()
    {
        CompanyFileActionOverlay.Unregister();
        base.AutoClose();
    }

    public static void RunHotKeySave() => ExecuteHotKeySave();

    public static void RunDelayedAutoLoad() => ExecuteDelayedAutoLoad();
}
