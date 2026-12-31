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
    /// <summary>Read-only, non-persisted tender-readiness rows from v_company_capability_matrix.</summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public List<CompanyCapabilityRow> Capabilities { get; set; } = new();
    /// <summary>Editable registrations (company_registrations); persisted by its own upsert, not the offline JSON snapshot.</summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public List<CompanyRegistrationRecord> Registrations { get; set; } = new();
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
        RowDelta.Norm(c.LastTxnDate), RowDelta.Norm(c.Notes),
        RowDelta.Norm(c.DocumentPath), RowDelta.Norm(c.ReviewStatus), RowDelta.Norm(c.ReviewedBy),
        c.ReviewedAt?.ToUniversalTime().ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty);

    /// <summary>True when <paramref name="c"/> differs from its loaded server copy in any field other than the review columns.</summary>
    internal static bool HasNonReviewChanges(CompanyRecord c) =>
        !TryGetBaselineCompany(c.CompanyID, out var b) || b == null
        || CompanyFingerprint(c with { ReviewStatus = b.ReviewStatus, ReviewedBy = b.ReviewedBy, ReviewedAt = b.ReviewedAt }) != CompanyFingerprint(b);

    // ---- Bank account baseline (for inline primary-bank edit detection and changed-row-only upserts) ----
    private static List<CompanyBankAccountRecord> _baselineBanks = new();

    internal static List<CompanyBankAccountRecord> GetBaselineBanks() => _baselineBanks.Select(b => b with { }).ToList();

    private static string BankKey(CompanyBankAccountRecord b) => $"{b.CompanyID}|{(b.SourceRole ?? "").Trim().ToUpperInvariant()}|{(b.AccountNo ?? "").Trim()}";

    private static string BankFingerprint(CompanyBankAccountRecord b) => RowDelta.JoinFields(
        RowDelta.Norm(b.ErpCode), RowDelta.Norm(b.BankName), RowDelta.Norm(b.AccountName), RowDelta.Norm(b.IsActive), RowDelta.Norm(b.IsPrimary),
        RowDelta.Norm(b.ProofFilePath), RowDelta.Norm(b.ReviewStatus), RowDelta.Norm(b.ReviewedBy),
        b.ReviewedAt?.ToUniversalTime().ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty);

    // ---- Registration baseline (changed-row-only upserts) ----
    private static List<CompanyRegistrationRecord> _baselineRegistrations = new();

    internal static List<CompanyRegistrationRecord> GetBaselineRegistrations() => _baselineRegistrations.Select(r => r with { }).ToList();

    private static string RegistrationFingerprint(CompanyRegistrationRecord r) => RowDelta.JoinFields(
        RowDelta.Norm(r.CompanyID), RowDelta.Norm(r.Scheme), RowDelta.Norm(r.GradeOrClass), RowDelta.Norm(r.SubCodes),
        RowDelta.Norm(r.StateScope), RowDelta.Norm(r.CertificateNo), RowDelta.Norm(r.IssueDate), RowDelta.Norm(r.ExpiryDate),
        RowDelta.Norm(r.Status), RowDelta.Norm(r.SourceFileID), RowDelta.Norm(r.Notes));

    /// <summary>The account shown inline: the active primary, else the first active account (AP before AR, then account no).</summary>
    internal static CompanyBankAccountRecord? EffectivePrimary(IEnumerable<CompanyBankAccountRecord> companyBanks)
    {
        var active = companyBanks.Where(b => b.IsActive).ToList();
        return active.FirstOrDefault(b => b.IsPrimary)
            ?? active.OrderByDescending(b => string.Equals(b.SourceRole, "AP", StringComparison.OrdinalIgnoreCase))
                     .ThenBy(b => b.AccountNo, StringComparer.OrdinalIgnoreCase).FirstOrDefault();
    }

    /// <summary>Fills the non-persisted inline Bank / Account No / Account Name / Extra Banks columns from <paramref name="banks"/>.</summary>
    internal static void ApplyInlineBanks(IEnumerable<CompanyRecord> companies, IEnumerable<CompanyBankAccountRecord> banks)
    {
        var byCompany = banks.GroupBy(b => b.CompanyID).ToDictionary(g => g.Key, g => g.ToList());
        foreach (var c in companies)
        {
            byCompany.TryGetValue(c.CompanyID, out var list);
            list ??= new List<CompanyBankAccountRecord>();
            var p = EffectivePrimary(list);
            c.PrimaryBank = p?.BankName ?? string.Empty;
            c.PrimaryAccountNo = p?.AccountNo ?? string.Empty;
            c.PrimaryAccountName = p?.AccountName ?? string.Empty;
            int extra = Math.Max(0, list.Count(b => b.IsActive) - (p != null ? 1 : 0));
            c.ExtraBanks = extra > 0 ? "+" + extra.ToString(System.Globalization.CultureInfo.InvariantCulture) : string.Empty;
        }
    }

    /// <summary>
    /// Applies inline primary-bank edits (sheet vs. loaded baseline) onto <paramref name="banks"/>. Existing primary rows are updated in place;
    /// a changed Account No or a company with no bank yet creates a new primary row (SourceRole AP) and demotes the previous primary.
    /// </summary>
    internal static void MergeInlineBankEdits(IEnumerable<CompanyRecord> sheetCompanies, List<CompanyBankAccountRecord> banks)
    {
        foreach (var c in sheetCompanies.Where(c => c.CompanyID > 0))
        {
            var cb = banks.Where(b => b.CompanyID == c.CompanyID).ToList();
            var cur = EffectivePrimary(cb);
            string bank = (c.PrimaryBank ?? "").Trim(), no = (c.PrimaryAccountNo ?? "").Trim(), name = (c.PrimaryAccountName ?? "").Trim();
            if (bank.Length == 0 && no.Length == 0 && name.Length == 0) continue; // clearing inline cells never deletes accounts
            if (cur != null && string.Equals(cur.BankName, bank, StringComparison.Ordinal) && string.Equals(cur.AccountNo, no, StringComparison.Ordinal)
                && string.Equals(cur.AccountName, name, StringComparison.Ordinal)) continue;
            if (no.Length == 0) continue; // account number is the key; need it to persist

            var existing = cb.FirstOrDefault(b => string.Equals(b.AccountNo, no, StringComparison.OrdinalIgnoreCase) && b.IsActive);
            foreach (var other in cb.Where(b => b.IsPrimary && !ReferenceEquals(b, existing)).ToList())
                banks[banks.IndexOf(other)] = other with { IsPrimary = false };
            if (existing != null)
            {
                banks[banks.IndexOf(existing)] = existing with
                {
                    BankName = bank, AccountName = name, IsPrimary = true,
                    ReviewStatus = NeedsReset() ? "Pending_Review" : existing.ReviewStatus,
                    ReviewedBy = NeedsReset() ? "" : existing.ReviewedBy, ReviewedAt = NeedsReset() ? null : existing.ReviewedAt
                };
            }
            else
            {
                banks.Add(new CompanyBankAccountRecord
                {
                    CompanyID = c.CompanyID, SourceRole = "AP", ErpCode = c.ApCode ?? string.Empty,
                    BankName = bank, AccountNo = no, AccountName = name, IsActive = true, IsPrimary = true, ReviewStatus = "Pending_Review"
                });
            }
        }

        static bool NeedsReset() => !AuthContext.IsAdmin && !AuthContext.CanApprove(ManagerKeys.Company);
    }

    /// <summary>
    /// Persists one company's bank accounts (from the Bank Accounts dialog): upserts changed rows (server, or offline snapshot when offline)
    /// and re-baselines them. Returns false (with <paramref name="error"/>) on failure.
    /// </summary>
    internal static bool SaveBankAccounts(long companyId, List<CompanyBankAccountRecord> list, out string error)
    {
        error = string.Empty;
        try
        {
            var fixedList = list.Select(b => b with { CompanyID = companyId }).ToList();
            if (!ServerEnvironment.IsOnline)
            {
                var all = _baselineBanks.Where(b => b.CompanyID != companyId).Concat(fixedList).ToList();
                OfflineSnapshot.Save(all, writeToDatabase: false);
            }
            else
            {
                using (PostgreSqlService.UseAuditSource("Company Manager"))
                {
                    ServerDispatcher.UpsertCompanyBankAccounts(fixedList);
                }
            }
            _baselineBanks = _baselineBanks.Where(b => b.CompanyID != companyId).Concat(fixedList).ToList();
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{Module}] SaveBankAccounts({companyId}) failed", ex);
            error = ex.Message;
            return false;
        }
    }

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
    internal static CompanyRecord PreserveSensitive(CompanyRecord c)
    {
        if (!TryGetBaselineCompany(c.CompanyID, out var b) || b == null)
            return c with { PrimaryBank = string.Empty, PrimaryAccountNo = string.Empty, PrimaryAccountName = string.Empty, ExtraBanks = string.Empty };
        var banks = _baselineBanks.Where(x => x.CompanyID == c.CompanyID).ToList();
        var r = c with { CreditLimit = b.CreditLimit, ArOutstanding = b.ArOutstanding, ApOutstanding = b.ApOutstanding };
        ApplyInlineBanks(new[] { r }, banks);
        return r;
    }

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
        _baselineBanks = banks.Select(b => b with { }).ToList();
        ApplyInlineBanks(companies, banks);
        List<CompanyCapabilityRow> capabilities;
        try { capabilities = ServerDispatcher.LoadCompanyCapabilities(); }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Failed to load v_company_capability_matrix: {ex.Message}");
            capabilities = new List<CompanyCapabilityRow>();
        }
        List<CompanyRegistrationRecord> registrations;
        try { registrations = ServerDispatcher.LoadCompanyRegistrations(); }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Failed to load company_registrations: {ex.Message}");
            registrations = new List<CompanyRegistrationRecord>();
        }
        _baselineRegistrations = registrations.Select(r => r with { }).ToList();
        return new CompanyDataset { Companies = companies, BankAccounts = banks, Capabilities = capabilities, Registrations = registrations };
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

            using (PostgreSqlService.UseAuditSource("Company Manager"))
            {
                ServerDispatcher.SaveCompaniesDelta(delta, force);
                if (canViewSensitive)
                {
                    // Only new/changed accounts are written, so stale baseline rows never overwrite another user's dialog edits.
                    var baseFp = _baselineBanks.GroupBy(BankKey).ToDictionary(g => g.Key, g => BankFingerprint(g.First()));
                    var changedBanks = banks.Where(b => !baseFp.TryGetValue(BankKey(b), out var fp) || fp != BankFingerprint(b)).ToList();
                    // A changed primary flag must also reach the demoted siblings so the one-primary index stays consistent.
                    if (changedBanks.Count > 0) ServerDispatcher.UpsertCompanyBankAccounts(changedBanks);
                    _baselineBanks = banks.Select(b => b with { }).ToList();
                }

                var regs = data?.Registrations;
                if (regs != null && regs.Count > 0)
                {
                    var baseRegs = _baselineRegistrations.Where(b => b.RegistrationID > 0)
                        .GroupBy(b => b.RegistrationID).ToDictionary(g => g.Key, g => RegistrationFingerprint(g.First()));
                    var changedRegs = regs.Where(r => r.RegistrationID <= 0
                        || !baseRegs.TryGetValue(r.RegistrationID, out var fp) || fp != RegistrationFingerprint(r)).ToList();
                    if (changedRegs.Count > 0)
                    {
                        var baseTokens = _baselineRegistrations.Where(b => b.RegistrationID > 0 && b.ServerUpdatedAt.HasValue)
                            .GroupBy(b => b.RegistrationID).ToDictionary(g => g.Key, g => g.First().ServerUpdatedAt);
                        foreach (var r in changedRegs.Where(r => r.RegistrationID > 0 && !r.ServerUpdatedAt.HasValue))
                            if (baseTokens.TryGetValue(r.RegistrationID, out var ts)) r.ServerUpdatedAt = ts;
                        ServerDispatcher.UpsertCompanyRegistrations(changedRegs, forceOverwrite: force);
                        // Committed. New rows have no ID yet; RefreshAfterSave re-fetches and re-baselines with real IDs.
                        _baselineRegistrations = _baselineRegistrations.Where(b => !changedRegs.Any(c => c.RegistrationID == b.RegistrationID))
                            .Concat(changedRegs.Where(c => c.RegistrationID > 0).Select(c => c with { })).ToList();
                    }
                }
            }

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
            DocumentPath = S("document_path"),
            ReviewStatus = S("review_status") is { Length: > 0 } rs ? rs : "Pending_Review",
            ReviewedBy = S("reviewed_by"),
            ReviewedAt = ServerSyncHelper.Col(row, "reviewed_at") is DateTime rat ? rat : null,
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
