namespace SKSB_App.CompanyManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.FileButton;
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
    public const string ClientsSheetName = "Clients";
    public const string ClientsTableName = "ClientsTable";
    public const string VendorsSheetName = "Vendors";
    public const string VendorsTableName = "VendorsTable";
    public const string CapabilitiesSheetName = "Capabilities";
    public const string CapabilitiesTableName = "CompanyCapabilityTable";
    public const string RegistrationsSheetName = "Registrations";
    public const string RegistrationsTableName = "CompanyRegistrationsTable";
    public const string DataSheetName = "Data";

    internal static readonly string[] VendorCategories =
        { "Supplier", "Contractor", "Sub-Contractor", "Workshop", "Utility", "Professional Services", "Government", "Other" };

    internal static readonly string[] SummaryAliases = { "Summary", "Company Summary" };
    internal static readonly string[] AllCompaniesAliases = { "All Companies", "Companies" };
    internal static readonly string[] InternalCompaniesAliases = { "Internal Companies" };
    internal static readonly string[] ClientsAliases = { "Clients" };
    internal static readonly string[] VendorsAliases = { "Vendors" };
    internal static readonly string[] CapabilitiesAliases = { "Capabilities", "Capability Matrix", "Tender Readiness" };
    internal static readonly string[] RegistrationsAliases = { "Registrations", "Company Registrations", "Certificates" };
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
            .Where(c => !IsBlankRow(c)).Select(StripAttachLabel).ToList();

        // Sensitive columns are zeroed/hidden for non-privileged users: restore the server values so they never read as edits.
        if (!CanViewSensitive)
            for (int i = 0; i < all.Count; i++) all[i] = ServerSyncCommands.PreserveSensitive(all[i]);

        // ---- Merge filtered-view edits ----
        var baseInline = BuildBaselineInline();
        Action<CompanyRecord> asInternal = c => c.IsInternal = true;
        Action<CompanyRecord> asClient = c => c.IsCustomer = true;
        Action<CompanyRecord> asVendor = c => { if (!c.IsWorkshop) c.IsSupplier = true; };
        MergeView(wb, all, InternalCompaniesAliases, InternalCompaniesSheetName, InternalCompaniesTableName, baseInline, asInternal);
        MergeView(wb, all, ClientsAliases, ClientsSheetName, ClientsTableName, baseInline, asClient);
        MergeView(wb, all, VendorsAliases, VendorsSheetName, VendorsTableName, baseInline, asVendor);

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
            c.Category = (c.Category ?? string.Empty).Trim();
            if (string.Equals(c.Category, "Workshop", StringComparison.OrdinalIgnoreCase)) c.IsWorkshop = true;
        }

        EnforceReviewRules(all);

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

        // Banks = loaded accounts + inline primary-bank edits. Without sensitive access nothing bank-related is read or written.
        var banks = new List<CompanyBankAccountRecord>();
        if (CanViewSensitive)
        {
            banks = ServerSyncCommands.GetBaselineBanks();
            ServerSyncCommands.MergeInlineBankEdits(all, banks);
        }
        var registrations = ExtractRegistrations(wb, errors);
        return (new CompanyDataset { Companies = all.OrderBy(c => c.CompanyID).ToList(), BankAccounts = banks, Registrations = registrations }, errors, warnings);
    }

    private static readonly string[] RegistrationSchemes = { "CIDB", "SPKK", "STB", "SCORE", "SPAN", "MOF", "TCC_LHDN", "UPEN", "OTHER" };
    private static readonly string[] RegistrationStatuses = { "Active", "Expired", "Pending", "Suspended" };

    /// <summary>Reads CompanyRegistrationsTable; a missing sheet/table yields an empty list (older templates).</summary>
    private static List<CompanyRegistrationRecord> ExtractRegistrations(dynamic wb, List<ValidationIssue> errors)
    {
        var result = new List<CompanyRegistrationRecord>();
        dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, RegistrationsAliases, RegistrationsSheetName);
        if (ws == null) return result;

        List<CompanyRegistrationRecord> rows;
        try { rows = TableMapper.ExtractFromTable<CompanyRegistrationRecord>((object)ws, RegistrationsTableName); }
        catch (Exception ex)
        {
            AppLogger.Warn($"[CompanyManager] Registrations table not readable: {ex.Message}");
            return result;
        }

        int n = 0;
        foreach (var r in rows)
        {
            n++;
            if (r.RegistrationID <= 0 && r.CompanyID <= 0 && string.IsNullOrWhiteSpace(r.Scheme) && string.IsNullOrWhiteSpace(r.CertificateNo)) continue;

            string who = $"Registrations row {n}";
            if (r.CompanyID <= 0)
                errors.Add(new ValidationIssue(ValidationSeverity.Error, RegistrationsSheetName, RegistrationsTableName, 0, 0, "Company ID", $"{who}: Company ID is required."));

            string scheme = (r.Scheme ?? string.Empty).Trim().ToUpperInvariant();
            if (!RegistrationSchemes.Contains(scheme, StringComparer.OrdinalIgnoreCase))
                errors.Add(new ValidationIssue(ValidationSeverity.Error, RegistrationsSheetName, RegistrationsTableName, 0, 0, "Scheme",
                    $"{who}: Scheme '{r.Scheme}' is invalid. Use one of: {string.Join(", ", RegistrationSchemes)}."));

            string status = string.IsNullOrWhiteSpace(r.Status) ? "Active"
                : RegistrationStatuses.FirstOrDefault(s => string.Equals(s, r.Status.Trim(), StringComparison.OrdinalIgnoreCase)) ?? string.Empty;
            if (status.Length == 0)
                errors.Add(new ValidationIssue(ValidationSeverity.Error, RegistrationsSheetName, RegistrationsTableName, 0, 0, "Status",
                    $"{who}: Status '{r.Status}' is invalid. Use one of: {string.Join(", ", RegistrationStatuses)}."));

            result.Add(r with { Scheme = scheme, Status = status.Length == 0 ? (r.Status ?? string.Empty) : status });
        }
        return result;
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
        Dictionary<long, (string Bank, string No, string Name)> baseInline, Action<CompanyRecord> forceNew)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, aliases, sheetName);
            if (ws == null) return;

            var view = TableMapper.ExtractFromTable<CompanyRecord>((object)ws, tableName).Where(c => !IsBlankRow(c)).Select(StripAttachLabel).ToList();
            if (!CanViewSensitive) view = view.Select(ServerSyncCommands.PreserveSensitive).ToList();
            var byId = all.Where(c => c.CompanyID > 0).GroupBy(c => c.CompanyID).ToDictionary(g => g.Key, g => g.First());

            foreach (var v in view)
            {
                if (v.CompanyID > 0 && byId.TryGetValue(v.CompanyID, out var existing))
                {
                    // Inline primary-bank edits typed on a view (e.g. Vendors) flow into the All row when that row's bank cells are untouched.
                    if (CanViewSensitive)
                    {
                        baseInline.TryGetValue(v.CompanyID, out var bi);
                        var vi = (Clean(v.PrimaryBank), Clean(v.PrimaryAccountNo), Clean(v.PrimaryAccountName));
                        var ei = (Clean(existing.PrimaryBank), Clean(existing.PrimaryAccountNo), Clean(existing.PrimaryAccountName));
                        var bl = (Clean(bi.Bank), Clean(bi.No), Clean(bi.Name));
                        if (vi != bl && ei == bl && (vi.Item1.Length + vi.Item2.Length + vi.Item3.Length) > 0)
                        {
                            existing.PrimaryBank = v.PrimaryBank; existing.PrimaryAccountNo = v.PrimaryAccountNo; existing.PrimaryAccountName = v.PrimaryAccountName;
                        }
                    }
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
                        v.PrimaryBank = existing.PrimaryBank; v.PrimaryAccountNo = existing.PrimaryAccountNo;
                        v.PrimaryAccountName = existing.PrimaryAccountName; v.ExtraBanks = existing.ExtraBanks;
                        int idx = all.IndexOf(existing);
                        all[idx] = v;
                        byId[v.CompanyID] = v;
                    }
                }
                else
                {
                    if (string.Equals((v.Category ?? "").Trim(), "Workshop", StringComparison.OrdinalIgnoreCase)) v.IsWorkshop = true;
                    forceNew(v);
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

    private static string Clean(string? s) => (s ?? string.Empty).Trim();

    /// <summary>Inline Bank / Account No / Account Name that the loaded baseline accounts would display, per company.</summary>
    private static Dictionary<long, (string Bank, string No, string Name)> BuildBaselineInline()
    {
        var banks = ServerSyncCommands.GetBaselineBanks();
        var dict = new Dictionary<long, (string, string, string)>();
        foreach (var g in banks.GroupBy(b => b.CompanyID))
        {
            var p = ServerSyncCommands.EffectivePrimary(g);
            if (p != null) dict[g.Key] = (Clean(p.BankName), Clean(p.AccountNo), Clean(p.AccountName));
        }
        return dict;
    }

    /// <summary>
    /// Review workflow: non-approvers can never self-approve (new/edited rows reset to Pending_Review; untouched rows keep the
    /// server review state). Approvers may set Approved/Rejected; the reviewer and time are stamped on every transition.
    /// </summary>
    private static void EnforceReviewRules(List<CompanyRecord> all)
    {
        bool approver = AuthContext.IsAdmin || AuthContext.CanApprove(ManagerKeys.Company);
        string user = AuthContext.CurrentSession?.Username ?? string.Empty;
        foreach (var c in all)
        {
            bool hasBase = ServerSyncCommands.TryGetBaselineCompany(c.CompanyID, out var b) && b != null;
            string status = Clean(c.ReviewStatus);
            status = new[] { "Approved", "Rejected" }.FirstOrDefault(s => string.Equals(s, status, StringComparison.OrdinalIgnoreCase)) ?? "Pending_Review";

            if (!approver)
            {
                if (!hasBase || ServerSyncCommands.HasNonReviewChanges(c))
                {
                    c.ReviewStatus = "Pending_Review"; c.ReviewedBy = string.Empty; c.ReviewedAt = null;
                }
                else
                {
                    c.ReviewStatus = b!.ReviewStatus; c.ReviewedBy = b.ReviewedBy; c.ReviewedAt = b.ReviewedAt;
                }
                continue;
            }

            if (status == "Pending_Review")
            {
                c.ReviewStatus = status; c.ReviewedBy = string.Empty; c.ReviewedAt = null;
            }
            else if (!hasBase || !string.Equals(b!.ReviewStatus, status, StringComparison.OrdinalIgnoreCase) || string.IsNullOrWhiteSpace(b.ReviewedBy))
            {
                c.ReviewStatus = status; c.ReviewedBy = user; c.ReviewedAt = DateTime.UtcNow;
            }
            else
            {
                c.ReviewStatus = status; c.ReviewedBy = b!.ReviewedBy; c.ReviewedAt = b.ReviewedAt ?? DateTime.UtcNow;
            }
        }
    }

    /// <summary>Rewrites the inline Bank / Account No / Account Name / Extra Banks cells of one company after the Bank Accounts dialog saved.</summary>
    internal static void RefreshInlineBankCells(long companyId)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return;

        var tmp = new CompanyRecord { CompanyID = companyId };
        ServerSyncCommands.ApplyInlineBanks(new[] { tmp }, ServerSyncCommands.GetBaselineBanks());
        var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["Bank"] = tmp.PrimaryBank, ["Account No"] = tmp.PrimaryAccountNo,
            ["Account Name"] = tmp.PrimaryAccountName, ["Extra Banks"] = tmp.ExtraBanks
        };

        var targets = new (string[] Aliases, string Sheet, string Table)[]
        {
            (AllCompaniesAliases, AllCompaniesSheetName, AllCompaniesTableName),
            (VendorsAliases, VendorsSheetName, VendorsTableName)
        };
        using (SheetOperations.Freeze((object?)xlApp))
        {
            foreach (var (aliases, sheet, table) in targets)
            {
                try
                {
                    dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, aliases, sheet);
                    if (ws == null) continue;
                    dynamic lo = ws.ListObjects[table];
                    dynamic? body = lo.DataBodyRange;
                    if (body == null) continue;

                    int idCol = 0;
                    var colIdx = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                    int i = 0;
                    foreach (dynamic col in lo.ListColumns)
                    {
                        i++;
                        string name = ((string?)col.Name ?? string.Empty).Trim();
                        if (name.Equals("Company ID", StringComparison.OrdinalIgnoreCase)) idCol = i;
                        else if (values.ContainsKey(name)) colIdx[name] = i;
                    }
                    if (idCol == 0) continue;

                    int rows = body.Rows.Count;
                    // Bulk-read the Company ID column once (scalar when the table has a single row).
                    object? idRaw = body.Columns[idCol].Value2;
                    object?[,]? idVals = idRaw as object?[,];
                    for (int r = 1; r <= rows; r++)
                    {
                        object? idCell = idVals != null ? idVals[r, 1] : (r == 1 ? idRaw : null);
                        string idText = Convert.ToString(idCell, CultureInfo.InvariantCulture) ?? string.Empty;
                        if (!long.TryParse(idText.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) || id != companyId) continue;
                        foreach (var (name, ci) in colIdx) body.Cells[r, ci].Value2 = values[name];
                    }
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"[CompanyManager] Could not refresh inline bank cells on '{table}': {ex.Message}");
                }
            }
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
            companies = companies.Select(c => c with
            {
                CreditLimit = 0, ArOutstanding = 0, ApOutstanding = 0,
                PrimaryBank = string.Empty, PrimaryAccountNo = string.Empty, PrimaryAccountName = string.Empty, ExtraBanks = string.Empty
            }).ToList();
            banks = new List<CompanyBankAccountRecord>();
        }
        else
        {
            companies = companies.Select(c => c with { }).ToList();
            ServerSyncCommands.ApplyInlineBanks(companies, banks);
        }

        using (SheetOperations.Freeze((object?)xlApp))
        {
            ApplySensitiveVisibility(wb, canView);
            PopulateOne((object)wb, AllCompaniesAliases, AllCompaniesSheetName, AllCompaniesTableName,
                companies.OrderBy(c => c.CompanyID).Select(WithAttachLabel).ToList());
            PopulateOne((object)wb, InternalCompaniesAliases, InternalCompaniesSheetName, InternalCompaniesTableName,
                companies.Where(c => c.IsInternal).OrderBy(c => c.CompanyID).Select(WithAttachLabel).ToList());
            PopulateOne((object)wb, ClientsAliases, ClientsSheetName, ClientsTableName,
                companies.Where(c => c.IsCustomer).OrderBy(c => c.LegalCompanyName, StringComparer.OrdinalIgnoreCase).Select(WithAttachLabel).ToList());
            PopulateOne((object)wb, VendorsAliases, VendorsSheetName, VendorsTableName,
                companies.Where(c => c.IsSupplier || c.IsWorkshop).OrderBy(c => c.LegalCompanyName, StringComparer.OrdinalIgnoreCase).Select(WithAttachLabel).ToList());
            PopulateOne((object)wb, SummaryAliases, SummarySheetName, SummaryTableName, BuildSummaryRows(companies, banks));
            PopulateOne((object)wb, CapabilitiesAliases, CapabilitiesSheetName, CapabilitiesTableName, data.Capabilities ?? new List<CompanyCapabilityRow>());
            PopulateOne((object)wb, RegistrationsAliases, RegistrationsSheetName, RegistrationsTableName, data.Registrations ?? new List<CompanyRegistrationRecord>());

            StyleSourceColumns(wb);
        }

        SyncCompanyLists(companies);
        AppLogger.Info("[CompanyManager] Summary: " + string.Join("; ", ComputeMetrics(companies).Select(m => $"{m.Label}={m.Value}")));
    }

    private static CompanyRecord WithAttachLabel(CompanyRecord c) =>
        string.IsNullOrWhiteSpace(c.DocumentPath) ? c with { DocumentPath = FileButtonCellStyler.AttachLabel } : c;

    private static CompanyRecord StripAttachLabel(CompanyRecord c) =>
        string.Equals(c.DocumentPath?.Trim(), FileButtonCellStyler.AttachLabel, StringComparison.Ordinal) ? c with { DocumentPath = string.Empty } : c;

    private static void StyleSourceColumns(dynamic wb)
    {
        var targets = new (string[] Aliases, string Sheet, string Table)[]
        {
            (AllCompaniesAliases, AllCompaniesSheetName, AllCompaniesTableName),
            (InternalCompaniesAliases, InternalCompaniesSheetName, InternalCompaniesTableName),
            (ClientsAliases, ClientsSheetName, ClientsTableName),
            (VendorsAliases, VendorsSheetName, VendorsTableName)
        };
        foreach (var (aliases, sheet, table) in targets)
        {
            try
            {
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, aliases, sheet);
                if (ws == null) continue;
                Func<string, FileButtonState> classify = s =>
                    string.IsNullOrWhiteSpace(s) ? FileButtonState.Upload : FileButtonCellStyler.ClassifyDefault(s);
                FileButtonCellStyler.StyleTableColumns(ws, table, new[] { "Source" }, classify);
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[CompanyManager] Source column styling failed on '{table}': {ex.Message}");
            }
        }
    }

    private static bool CanViewSensitive => AuthContext.CanViewSensitive(ManagerKeys.Company);

    private static readonly string[] SensitiveHeaders =
        { "Bank", "Account No", "Account Name", "Extra Banks", "Credit Limit", "AR Outstanding", "AP Outstanding" };

    private static void ApplySensitiveVisibility(dynamic wb, bool canView)
    {
        var targets = new (string[] Aliases, string Sheet, string Table)[]
        {
            (AllCompaniesAliases, AllCompaniesSheetName, AllCompaniesTableName),
            (InternalCompaniesAliases, InternalCompaniesSheetName, InternalCompaniesTableName),
            (ClientsAliases, ClientsSheetName, ClientsTableName),
            (VendorsAliases, VendorsSheetName, VendorsTableName),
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
            var ordered = companies.Where(c => c.CompanyID > 0).OrderBy(c => c.CompanyID).ToList();
            if (ordered.Count == 0) return;
            DataList.SyncAlignedLists(new Dictionary<string, IEnumerable<string>>
            {
                ["CompanyIDList"] = ordered.Select(c => c.CompanyID.ToString(CultureInfo.InvariantCulture)).ToList(),
                ["LegalCompanyNameList"] = ordered.Select(c =>
                    !string.IsNullOrWhiteSpace(c.LegalCompanyName) ? c.LegalCompanyName : c.ShortCompanyName).ToList(),
                ["CompanyNameList"] = ordered.Select(c =>
                    !string.IsNullOrWhiteSpace(c.ShortCompanyName) ? c.ShortCompanyName : c.LegalCompanyName).ToList(),
            });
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
            LastTxnDate = c.LastTxnDate,
            ReviewStatus = c.ReviewStatus
        }).ToList();
    }
}
