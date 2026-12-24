namespace SKSB_App.CompanyManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Validation;

public static partial class SheetMapper
{
    // =========================================================================
    // 1. SHEETS & TABLES
    // =========================================================================
    public const string SummarySheetName = "Summary";
    public const string SummaryTableName = "CompanySummaryTable";
    public const string AllCompaniesSheetName = "All Companies";
    public const string AllCompaniesTableName = "AllCompaniesTable";
    public const string InternalCompaniesSheetName = "Internal Companies";
    public const string InternalCompaniesTableName = "InternalCompaniesTable";
    public const string WorkshopsSheetName = "Workshops";
    public const string WorkshopsTableName = "WorkshopsTable";
    public const string BankAccountsSheetName = "Bank Accounts";
    public const string BankAccountsTableName = "CompanyBankAccountsTable";
    public const string DataSheetName = "Data";

    internal static readonly string[] SummaryAliases = { "Summary", "Company Summary" };
    internal static readonly string[] AllCompaniesAliases = { "All Companies", "Companies" };
    internal static readonly string[] InternalCompaniesAliases = { "Internal Companies" };
    internal static readonly string[] WorkshopsAliases = { "Workshops" };
    internal static readonly string[] BankAccountsAliases = { "Bank Accounts" };
    internal static readonly string[] DataAliases = { "Data" };

    // =========================================================================
    // 2. EXTRACT + VALIDATE
    // =========================================================================
    /// <summary>
    /// AllCompaniesTable is authoritative. Edits made on the filtered Internal Companies / Workshops views are merged
    /// into it (never duplicating a Company ID); rows only present on a view are added. Missing sheets are skipped.
    /// </summary>
    public static (CompanyDataset? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings) ExtractCompanyDatasetWithDiagnostics()
    {
        var errors = new List<ValidationIssue>();
        var warnings = new List<ValidationIssue>();

        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return (null, errors, warnings);

        dynamic? allWs = SheetMapperHelper.ResolveSheetSafely((object)wb, AllCompaniesAliases, AllCompaniesSheetName);
        if (allWs == null)
        {
            errors.Add(new ValidationIssue(ValidationSeverity.Error, AllCompaniesSheetName, AllCompaniesTableName, 0, 0, "Company ID",
                $"Sheet '{AllCompaniesSheetName}' was not found in this workbook."));
            return (null, errors, warnings);
        }

        var all = TableMapper.ExtractFromTable<CompanyRecord>((object)allWs, AllCompaniesTableName)
            .Where(c => !IsBlankRow(c)).ToList();

        // Sensitive columns are zeroed/hidden for non-privileged users: restore the server values so they never read as edits.
        if (!CanViewSensitive)
            for (int i = 0; i < all.Count; i++) all[i] = ServerSyncCommands.PreserveSensitive(all[i]);

        // ---- Merge filtered-view edits ----
        MergeView(wb, all, InternalCompaniesAliases, InternalCompaniesSheetName, InternalCompaniesTableName, forceInternal: true, forceWorkshop: false);
        MergeView(wb, all, WorkshopsAliases, WorkshopsSheetName, WorkshopsTableName, forceInternal: false, forceWorkshop: true);

        // ---- Assign IDs to brand-new rows (blank Company ID) ----
        long nextId = Math.Max(all.Select(c => c.CompanyID).DefaultIfEmpty(0).Max(), 100) + 1;
        foreach (var c in all.Where(c => c.CompanyID <= 0)) c.CompanyID = nextId++;

        // ---- Normalize ----
        foreach (var c in all)
        {
            c.LegalCompanyName = (c.LegalCompanyName ?? string.Empty).Trim();
            c.ShortCompanyName = (c.ShortCompanyName ?? string.Empty).Trim();
            c.ArCode = (c.ArCode ?? string.Empty).Trim().ToUpperInvariant();
            c.ApCode = (c.ApCode ?? string.Empty).Trim().ToUpperInvariant();
            if (c.ShortCompanyName.Length == 0) c.ShortCompanyName = c.LegalCompanyName; // derive instead of failing the save
        }

        var locator = ProofLocator.CreateForActiveWorkbook();
        (string Sheet, int Row, int Col) Where(CompanyRecord c, string header) =>
            locator.Locate(AllCompaniesTableName, AllCompaniesAliases, "Company ID", c.CompanyID, header);

        // ---- Validate ----
        foreach (var g in all.GroupBy(c => c.CompanyID).Where(g => g.Count() > 1))
            foreach (var c in g)
            {
                var (sheet, row, col) = Where(c, "Company ID");
                errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, AllCompaniesTableName, row, col, "Company ID",
                    $"Duplicate Company ID {g.Key} ('{c.LegalCompanyName}')."));
            }

        AddDuplicateCodeIssues(all, c => c.ArCode, "AR Code", errors, Where);
        AddDuplicateCodeIssues(all, c => c.ApCode, "AP Code", errors, Where);

        if (!AuthContext.IsAdmin && !AuthContext.CanApprove(ManagerKeys.Company))
        {
            foreach (var c in all)
            {
                if (!ServerSyncCommands.TryGetBaselineCompany(c.CompanyID, out var b) || b is not { IsInternal: true }) continue;
                if (!c.IsInternal)
                {
                    var (sheet, row, col) = Where(c, "Is Internal");
                    errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, AllCompaniesTableName, row, col, "Is Internal",
                        $"Company #{c.CompanyID} '{c.LegalCompanyName}' is internal; only an approver can change 'Is Internal'."));
                }
                if (!c.IsActive)
                {
                    var (sheet, row, col) = Where(c, "Is Active");
                    errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, AllCompaniesTableName, row, col, "Is Active",
                        $"Company #{c.CompanyID} '{c.LegalCompanyName}' is internal; only an approver can deactivate it."));
                }
            }
        }

        foreach (var c in all)
        {
            if (c.LegalCompanyName.Length == 0)
            {
                var (sheet, row, col) = Where(c, "Legal Company Name");
                errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, AllCompaniesTableName, row, col, "Legal Company Name",
                    $"Company #{c.CompanyID} requires a Legal Company Name."));
            }
        }

        // Without sensitive access the Bank Accounts sheet is hidden/empty; the save path also skips bank writes.
        var banks = CanViewSensitive ? ExtractBankAccounts(wb) : new List<CompanyBankAccountRecord>();
        return (new CompanyDataset { Companies = all.OrderBy(c => c.CompanyID).ToList(), BankAccounts = banks }, errors, warnings);
    }

    private static bool IsBlankRow(CompanyRecord c) =>
        c.CompanyID <= 0 && string.IsNullOrWhiteSpace(c.LegalCompanyName) && string.IsNullOrWhiteSpace(c.ShortCompanyName)
        && string.IsNullOrWhiteSpace(c.ArCode) && string.IsNullOrWhiteSpace(c.ApCode);

    private static void AddDuplicateCodeIssues(List<CompanyRecord> all, Func<CompanyRecord, string> code, string header,
        List<ValidationIssue> errors, Func<CompanyRecord, string, (string Sheet, int Row, int Col)> where)
    {
        foreach (var g in all.Where(c => code(c).Length > 0).GroupBy(code, StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1))
            foreach (var c in g)
            {
                var (sheet, row, col) = where(c, header);
                errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, AllCompaniesTableName, row, col, header,
                    $"{header} '{g.Key}' is used by more than one company (Company #{c.CompanyID} '{c.LegalCompanyName}')."));
            }
    }

    /// <summary>
    /// Overlays a filtered view onto <paramref name="all"/>: a view row replaces its All-row only when the All-row is
    /// untouched (still equals the loaded server baseline) and the view row changed. Unknown IDs are appended.
    /// </summary>
    private static void MergeView(dynamic wb, List<CompanyRecord> all, string[] aliases, string sheetName, string tableName,
        bool forceInternal, bool forceWorkshop)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, aliases, sheetName);
            if (ws == null) return;

            var view = TableMapper.ExtractFromTable<CompanyRecord>((object)ws, tableName).Where(c => !IsBlankRow(c)).ToList();
            if (!CanViewSensitive) view = view.Select(ServerSyncCommands.PreserveSensitive).ToList();
            var byId = all.Where(c => c.CompanyID > 0).GroupBy(c => c.CompanyID).ToDictionary(g => g.Key, g => g.First());

            foreach (var v in view)
            {
                if (v.CompanyID > 0 && byId.TryGetValue(v.CompanyID, out var existing))
                {
                    bool hasBaseline = ServerSyncCommands.TryGetBaselineFingerprint(v.CompanyID, out string baseFp);
                    bool allUntouched = hasBaseline && ServerSyncCommands.CompanyFingerprint(existing) == baseFp;
                    bool viewChanged = hasBaseline && ServerSyncCommands.CompanyFingerprint(v) != baseFp;
                    if (allUntouched && viewChanged)
                    {
                        // ERP-owned read-only values always come from the All sheet row.
                        v.ArOutstanding = existing.ArOutstanding;
                        v.ApOutstanding = existing.ApOutstanding;
                        v.LastTxnDate = existing.LastTxnDate;
                        v.ErpSyncedAt = existing.ErpSyncedAt;
                        v.ServerUpdatedAt = existing.ServerUpdatedAt;
                        int idx = all.IndexOf(existing);
                        all[idx] = v;
                        byId[v.CompanyID] = v;
                    }
                }
                else
                {
                    if (forceInternal) v.IsInternal = true;
                    if (forceWorkshop) v.IsWorkshop = true;
                    all.Add(v);
                    if (v.CompanyID > 0) byId[v.CompanyID] = v;
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyManager] Could not merge '{tableName}': {ex.Message}");
        }
    }

    private static List<CompanyBankAccountRecord> ExtractBankAccounts(dynamic wb)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, BankAccountsAliases, BankAccountsSheetName);
            if (ws == null) return new List<CompanyBankAccountRecord>();
            return TableMapper.ExtractFromTable<CompanyBankAccountRecord>((object)ws, BankAccountsTableName)
                .Where(b => b.CompanyID > 0 && !string.IsNullOrWhiteSpace(b.AccountNo)).ToList();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyManager] Could not read '{BankAccountsTableName}': {ex.Message}");
            return new List<CompanyBankAccountRecord>();
        }
    }

    // =========================================================================
    // 3. POPULATE
    // =========================================================================
    public static void PopulateWorksheet(CompanyDataset data)
    {
        data ??= new CompanyDataset();
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;

        var companies = data.Companies ?? new List<CompanyRecord>();
        var banks = data.BankAccounts ?? new List<CompanyBankAccountRecord>();

        // Display copies only: the caller's data (and the sync baseline) keep the real values.
        bool canView = CanViewSensitive;
        if (!canView)
        {
            companies = companies.Select(c => c with { CreditLimit = 0, ArOutstanding = 0, ApOutstanding = 0 }).ToList();
            banks = new List<CompanyBankAccountRecord>();
        }

        using (SheetOperations.Freeze((object?)xlApp))
        {
            ApplySensitiveVisibility(wb, canView);
            PopulateOne((object)wb, AllCompaniesAliases, AllCompaniesSheetName, AllCompaniesTableName, companies.OrderBy(c => c.CompanyID).ToList());
            PopulateOne((object)wb, InternalCompaniesAliases, InternalCompaniesSheetName, InternalCompaniesTableName,
                companies.Where(c => c.IsInternal).OrderBy(c => c.CompanyID).ToList());
            PopulateOne((object)wb, WorkshopsAliases, WorkshopsSheetName, WorkshopsTableName,
                companies.Where(c => c.IsWorkshop).OrderBy(c => c.LegalCompanyName, StringComparer.OrdinalIgnoreCase).ToList());
            PopulateOne((object)wb, BankAccountsAliases, BankAccountsSheetName, BankAccountsTableName,
                banks.OrderBy(b => b.CompanyID).ThenBy(b => b.SourceRole).ThenBy(b => b.AccountNo, StringComparer.OrdinalIgnoreCase).ToList());
            PopulateOne((object)wb, SummaryAliases, SummarySheetName, SummaryTableName, BuildSummaryRows(companies, banks));
        }

        SyncCompanyLists(companies);
        AppLogger.Info("[CompanyManager] Summary: " + string.Join("; ", ComputeMetrics(companies).Select(m => $"{m.Label}={m.Value}")));
    }

    private static bool CanViewSensitive => AuthContext.CanViewSensitive(ManagerKeys.Company);

    private static readonly string[] SensitiveHeaders = { "Credit Limit", "AR Outstanding", "AP Outstanding" };

    private static void ApplySensitiveVisibility(dynamic wb, bool canView)
    {
        try
        {
            dynamic? bankWs = SheetMapperHelper.ResolveSheetSafely((object)wb, BankAccountsAliases, BankAccountsSheetName);
            if (bankWs != null) bankWs.Visible = canView ? -1 : 2; // xlSheetVisible : xlSheetVeryHidden
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyManager] Could not set '{BankAccountsSheetName}' visibility: {ex.Message}");
        }

        var targets = new (string[] Aliases, string Sheet, string Table)[]
        {
            (AllCompaniesAliases, AllCompaniesSheetName, AllCompaniesTableName),
            (InternalCompaniesAliases, InternalCompaniesSheetName, InternalCompaniesTableName),
            (SummaryAliases, SummarySheetName, SummaryTableName)
        };
        foreach (var (aliases, sheet, table) in targets)
        {
            try
            {
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, aliases, sheet);
                if (ws == null) continue;
                dynamic lo = ws.ListObjects[table];
                foreach (dynamic col in lo.ListColumns)
                {
                    string name = ((string?)col.Name ?? string.Empty).Trim();
                    if (SensitiveHeaders.Any(h => string.Equals(h, name, StringComparison.OrdinalIgnoreCase)))
                        col.Range.EntireColumn.Hidden = !canView;
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[CompanyManager] Could not apply sensitive column visibility on '{table}': {ex.Message}");
            }
        }
    }

    private static void PopulateOne<T>(object wb, string[] aliases, string defaultName, string tableName, List<T> rows)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wb, aliases, defaultName);
            if (ws == null) return; // sheet absent in this template: skip gracefully
            TableMapper.PopulateTableSafe<T>((object)ws, tableName, rows);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyManager] Populate '{tableName}' failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 4. DATA SHEET LISTS
    // =========================================================================
    private static void SyncCompanyLists(List<CompanyRecord> companies)
    {
        try
        {
            DataList.SyncValues("CompanyIDList", companies.Select(c => c.CompanyID.ToString(CultureInfo.InvariantCulture)));
            DataList.SyncValues("LegalCompanyNameList", companies.Select(c => c.LegalCompanyName).Where(n => n.Length > 0));
            DataList.SyncValues("CompanyNameList", companies.Select(c => c.ShortCompanyName).Where(n => n.Length > 0));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyManager] Company list sync failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 5. SUMMARY
    // =========================================================================
    internal sealed record SummaryMetric(string Label, string Value);

    /// <summary>Headline numbers for the Summary sheet (logged and shown after an ERP sync).</summary>
    internal static List<SummaryMetric> ComputeMetrics(List<CompanyRecord> companies)
    {
        string N(decimal d) => d.ToString("N2", CultureInfo.InvariantCulture);
        var lastSync = companies.Where(c => c.ErpSyncedAt.HasValue).Select(c => c.ErpSyncedAt!.Value).DefaultIfEmpty().Max();
        return new List<SummaryMetric>
        {
            new("Total Companies", companies.Count.ToString(CultureInfo.InvariantCulture)),
            new("Active", companies.Count(c => c.IsActive).ToString(CultureInfo.InvariantCulture)),
            new("Inactive", companies.Count(c => !c.IsActive).ToString(CultureInfo.InvariantCulture)),
            new("Internal", companies.Count(c => c.IsInternal).ToString(CultureInfo.InvariantCulture)),
            new("Customers", companies.Count(c => c.IsCustomer).ToString(CultureInfo.InvariantCulture)),
            new("Suppliers", companies.Count(c => c.IsSupplier).ToString(CultureInfo.InvariantCulture)),
            new("Both AR & AP", companies.Count(c => c.IsCustomer && c.IsSupplier).ToString(CultureInfo.InvariantCulture)),
            new("Workshops", companies.Count(c => c.IsWorkshop).ToString(CultureInfo.InvariantCulture)),
            new("Missing BRN", companies.Count(c => (c.IsCustomer || c.IsSupplier) && string.IsNullOrWhiteSpace(c.Brn)).ToString(CultureInfo.InvariantCulture)),
            new("Missing TIN", companies.Count(c => (c.IsCustomer || c.IsSupplier) && string.IsNullOrWhiteSpace(c.Tin)).ToString(CultureInfo.InvariantCulture)),
            new("Total AR Outstanding", N(companies.Sum(c => c.ArOutstanding))),
            new("Total AP Outstanding", N(companies.Sum(c => c.ApOutstanding))),
            new("Last ERP Sync (UTC)", lastSync == default ? "never" : lastSync.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)),
        };
    }

    private static List<CompanySummaryRow> BuildSummaryRows(List<CompanyRecord> companies, List<CompanyBankAccountRecord> banks)
    {
        var bankCount = banks.GroupBy(b => b.CompanyID).ToDictionary(g => g.Key, g => g.Count());
        return companies.OrderBy(c => c.CompanyID).Select(c => new CompanySummaryRow
        {
            CompanyID = c.CompanyID,
            CompanyName = c.ShortCompanyName.Length > 0 ? c.ShortCompanyName : c.LegalCompanyName,
            Roles = string.Join(", ", new[]
            {
                c.IsInternal ? "Internal" : null, c.IsCustomer ? "Customer" : null,
                c.IsSupplier ? "Supplier" : null, c.IsWorkshop ? "Workshop" : null
            }.Where(r => r != null)),
            ArOutstanding = c.ArOutstanding,
            ApOutstanding = c.ApOutstanding,
            BankAccountCount = bankCount.TryGetValue(c.CompanyID, out int n) ? n : 0,
            LastTxnDate = c.LastTxnDate
        }).ToList();
    }
}
