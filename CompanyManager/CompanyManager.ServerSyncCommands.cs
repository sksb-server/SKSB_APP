namespace SKSB_App.CompanyManager;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookSave.Storage;

/// <summary>Everything Company Manager loads / saves as one unit: the company master plus ERP-owned bank accounts.</summary>
public record CompanyDataset
{
    public List<CompanyRecord> Companies { get; set; } = new();
    public List<CompanyBankAccountRecord> BankAccounts { get; set; } = new();
}

internal static class ServerSyncCommands
{
    private const string Module = "CompanyManager";

    // =========================================================================
    // 1. DELTA BASELINE & FINGERPRINT (all editable + ERP columns)
    // =========================================================================
    private static readonly TableBaseline<long> CompanyBaseline = new();

    internal static string CompanyFingerprint(CompanyRecord c) => RowDelta.JoinFields(
        RowDelta.Norm(c.CompanyID),
        RowDelta.Norm(c.LegalCompanyName), RowDelta.Norm(c.ShortCompanyName), RowDelta.Norm(c.DefaultSqlAccountProject),
        RowDelta.Norm(c.ArCode), RowDelta.Norm(c.ApCode),
        RowDelta.Norm(c.IsInternal), RowDelta.Norm(c.IsCustomer), RowDelta.Norm(c.IsSupplier), RowDelta.Norm(c.IsWorkshop), RowDelta.Norm(c.IsActive),
        RowDelta.Norm(c.Category), RowDelta.Norm(c.Brn), RowDelta.Norm(c.Tin),
        RowDelta.Norm(c.ContactPerson), RowDelta.Norm(c.PhonePrimary), RowDelta.Norm(c.PhoneSecondary), RowDelta.Norm(c.Email),
        RowDelta.Norm(c.Address), RowDelta.Norm(c.Postcode), RowDelta.Norm(c.City), RowDelta.Norm(c.State),
        RowDelta.Norm(c.CreditTerm), RowDelta.Norm(c.CreditLimit), RowDelta.Norm(c.ArOutstanding), RowDelta.Norm(c.ApOutstanding),
        RowDelta.Norm(c.LastTxnDate), RowDelta.Norm(c.Notes));

    /// <summary>Fingerprint of a loaded server row, or empty when the company is not in the baseline.</summary>
    internal static bool TryGetBaselineFingerprint(long companyId, out string fingerprint) =>
        CompanyBaseline.TryGetFingerprint(companyId, out fingerprint);

    private static Dictionary<long, CompanyRecord> _baselineCompanies = new();

    /// <summary>Loaded server copy of a company (null when it is not in the baseline).</summary>
    internal static bool TryGetBaselineCompany(long companyId, out CompanyRecord? baseline)
    {
        bool found = _baselineCompanies.TryGetValue(companyId, out var rec);
        baseline = rec;
        return found;
    }

    /// <summary>Copies the ERP/financial columns from the baseline so users without sensitive access never overwrite them.</summary>
    internal static CompanyRecord PreserveSensitive(CompanyRecord c) =>
        TryGetBaselineCompany(c.CompanyID, out var b) && b != null
            ? c with { CreditLimit = b.CreditLimit, ArOutstanding = b.ArOutstanding, ApOutstanding = b.ApOutstanding }
            : c;

    // =========================================================================
    // 2. LOAD
    // =========================================================================
    /// <summary>PostgreSQL (or the offline snapshot) is the source of truth; the delta baseline is captured only from server rows.</summary>
    internal static CompanyDataset FetchCompanyDataset()
    {
        var companies = ServerSyncHelper.FetchAuthoritativeList(Module, "CompanyRecord (company_master)", _ =>
        {
            var list = ServerDispatcher.LoadAllCompanies();
            CompanyBaseline.Capture(list, c => c.CompanyID, CompanyFingerprint, c => c.ServerUpdatedAt);
            _baselineCompanies = list.Where(c => c.CompanyID > 0).GroupBy(c => c.CompanyID).ToDictionary(g => g.Key, g => g.First() with { });
            return list;
        });
        var banks = ServerSyncHelper.FetchAuthoritativeList(Module, "CompanyBankAccountRecord (company_bank_accounts)",
            _ => ServerDispatcher.LoadCompanyBankAccounts());
        return new CompanyDataset { Companies = companies, BankAccounts = banks };
    }

    // =========================================================================
    // 3. SAVE
    // =========================================================================
    /// <summary>Non-interactive save (startup pending upload): upsert-only, overwrites the server for changed rows.</summary>
    internal static bool SaveCompaniesSilent(CompanyDataset data, out string errorMessage) =>
        SaveCompaniesWithDelta(data, force: true, out errorMessage, out _);

    /// <summary>
    /// Delta save: only companies that differ from the last server load are written (no hard deletes). Modified rows
    /// are checked against their server <c>updated_at</c>; on conflict nothing is saved and <paramref name="conflicts"/>
    /// lists the affected rows. ERP-owned bank accounts are upserted in a separate (idempotent) transaction.
    /// </summary>
    internal static bool SaveCompaniesWithDelta(CompanyDataset data, bool force, out string errorMessage, out IReadOnlyList<ConcurrencyConflict>? conflicts)
    {
        return ServerSyncHelper.ExecuteDeltaSave(Module, "SaveCompaniesWithDelta", out errorMessage, out conflicts, setError =>
        {
            var companies = (data?.Companies ?? new List<CompanyRecord>()).Where(c => c.CompanyID > 0).ToList();
            var banks = data?.BankAccounts ?? new List<CompanyBankAccountRecord>();

            bool canViewSensitive = AuthContext.CanViewSensitive(ManagerKeys.Company);
            if (!canViewSensitive)
            {
                companies = companies.Select(PreserveSensitive).ToList(); // never zero out financial fields
                banks = new List<CompanyBankAccountRecord>();              // never touch company_bank_accounts
            }

            var delta = CompanyBaseline.Diff(companies, c => c.CompanyID, CompanyFingerprint);
            AppLogger.Info($"[{Module}.SaveCompaniesWithDelta] force={force}, Companies={companies.Count}, " +
                $"Added={delta.Added.Count}, Modified={delta.Modified.Count}, Fallback={delta.FallbackUpsert.Count}, BankAccounts={banks.Count}");

            ServerDispatcher.SaveCompaniesDelta(delta, force);
            if (canViewSensitive) ServerDispatcher.UpsertCompanyBankAccounts(banks);

            // Committed. RefreshAfterSave re-fetches and re-captures the baseline (fresh updated_at tokens) right after;
            // the local snapshot is only refreshed once the server commit succeeded.
            OfflineSnapshot.Save(companies, writeToDatabase: false);
            if (canViewSensitive) OfflineSnapshot.Save(banks, writeToDatabase: false);
            return true;
        });
    }

    /// <summary>"Keep Server Values": re-baselines ONLY the conflicting rows to the server's latest copy.</summary>
    internal static void AcceptServerConflictBaselines(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        ServerSyncHelper.RefreshConflictBaselines(Module, conflicts, db =>
        {
            int n = RowDelta.RefreshByIds(db, conflicts, "company_master", "company_id", CompanyBaseline,
                r => MapRow((object)r), c => c.CompanyID, CompanyFingerprint, c => c.ServerUpdatedAt);
            AppLogger.Info($"[{Module}] Keep Server Values: refreshed {n} company baseline(s).");
        });
    }

    private static CompanyRecord MapRow(object row)
    {
        object? id = ServerSyncHelper.Col(row, "company_id");
        string S(string col) => ServerSyncHelper.ColumnText(row, col).Trim();
        bool B(string col, bool dflt) => ServerSyncHelper.Col(row, col) is bool b ? b : dflt;
        return new CompanyRecord
        {
            CompanyID = id != null ? Convert.ToInt64(id, System.Globalization.CultureInfo.InvariantCulture) : 0,
            LegalCompanyName = S("legal_company_name"),
            ShortCompanyName = S("short_company_name"),
            DefaultSqlAccountProject = S("default_sql_account_project"),
            ArCode = S("ar_code"),
            ApCode = S("ap_code"),
            IsInternal = B("is_internal", false),
            IsCustomer = B("is_customer", false),
            IsSupplier = B("is_supplier", false),
            IsWorkshop = B("is_workshop", false),
            IsActive = B("is_active", true),
            Category = S("category"),
            Brn = S("brn"),
            Tin = S("tin"),
            ContactPerson = S("contact_person"),
            PhonePrimary = S("phone_primary"),
            PhoneSecondary = S("phone_secondary"),
            Email = S("email"),
            Address = S("address"),
            Postcode = S("postcode"),
            City = S("city"),
            State = S("state"),
            CreditTerm = S("credit_term"),
            CreditLimit = ServerSyncHelper.Dec(row, "credit_limit"),
            ArOutstanding = ServerSyncHelper.Dec(row, "ar_outstanding"),
            ApOutstanding = ServerSyncHelper.Dec(row, "ap_outstanding"),
            LastTxnDate = ServerSyncHelper.DateN(row, "last_txn_date"),
            ErpSyncedAt = ServerSyncHelper.Col(row, "erp_synced_at") is DateTime ts ? ts : null,
            Notes = S("notes"),
            ServerUpdatedAt = RowDelta.ReadUpdatedAt(row)
        };
    }

    // =========================================================================
    // 4. OFFLINE SAVE
    // =========================================================================
    /// <summary>Offline save: snapshots companies + bank accounts and queues the whole dataset as a pending upload.</summary>
    internal static void SaveCompaniesOffline(CompanyDataset data)
    {
        data ??= new CompanyDataset();
        if (!AuthContext.CanViewSensitive(ManagerKeys.Company))
            data = new CompanyDataset { Companies = data.Companies.Select(PreserveSensitive).ToList(), BankAccounts = new() };
        OfflineSnapshot.Save(data.Companies, writeToDatabase: false);
        OfflineSnapshot.Save(data.BankAccounts, writeToDatabase: false);
        OfflineSnapshot.SaveOfflineSnapshot(data);
    }
}
