namespace SKSB_App.CompanyManager;

using System.Globalization;
using System.Text.RegularExpressions;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Types;

public record CompanyErpSyncResult
{
    public CompanyDataset Merged { get; init; } = new();
    public int Added { get; init; }
    public int Updated { get; init; }
    public int OverlapMerged { get; init; }
    public int BankAccountsSynced { get; init; }
    public List<string> Advisories { get; init; } = new();
}

/// <summary>
/// Read-only SQL Accounting (AR_CUSTOMER / AP_SUPPLIER) -> CompanyRecord merge. Nothing is written to the ERP or to
/// PostgreSQL here: the merged dataset is populated into the workbook so the user can review and Save.
/// </summary>
internal static class ErpImporter
{
    private const long MinNewCompanyId = 100;

    private static readonly Regex BankTokens = new(@"\b(MBB|PBB|CIMB|HLB|RHB|MAYBANK)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    internal static CompanyErpSyncResult Run(CompanyDataset existing)
    {
        var snapshot = new FirebirdAccountingService().FetchCompanySyncSnapshot();
        return Merge(existing, snapshot);
    }

    internal static CompanyErpSyncResult Merge(CompanyDataset existing, AccountingCompanySyncSnapshot snapshot)
    {
        var advisories = new List<string>();
        var companies = (existing?.Companies ?? new List<CompanyRecord>()).ToList();
        var banks = (existing?.BankAccounts ?? new List<CompanyBankAccountRecord>()).ToList();

        // ---- 1. Unify exact-name overlaps (AR + AP) ----
        var entities = new Dictionary<string, Entity>(StringComparer.Ordinal);
        void Add(AccountingCompanyRow row, bool isAr)
        {
            string key = NormName(row.CompanyName);
            if (key.Length == 0) { advisories.Add($"{(isAr ? "AR" : "AP")} {row.Code}: blank company name - skipped."); return; }
            if (!entities.TryGetValue(key, out var e)) entities[key] = e = new Entity(key);
            if (isAr)
            {
                if (e.Ar == null) e.Ar = row;
                else advisories.Add($"AR {row.Code} '{row.CompanyName}': same name as AR {e.Ar.Code} - only {e.Ar.Code} is synced.");
            }
            else
            {
                if (e.Ap == null) e.Ap = row;
                else advisories.Add($"AP {row.Code} '{row.CompanyName}': same name as AP {e.Ap.Code} - only {e.Ap.Code} is synced.");
            }
        }
        foreach (var r in snapshot.Customers) Add(r, true);
        foreach (var r in snapshot.Suppliers) Add(r, false);

        // ---- 2. Match to existing rows (ArCode / ApCode first, then normalized legal name) ----
        var byAr = Index(companies, c => c.ArCode);
        var byAp = Index(companies, c => c.ApCode);
        var byName = Index(companies, c => NormName(c.LegalCompanyName));
        var claimed = new HashSet<long>();
        long nextId = Math.Max(companies.Select(c => c.CompanyID).DefaultIfEmpty(0).Max(), MinNewCompanyId) + 1;
        int added = 0, updated = 0, overlap = 0;
        var idByRoleCode = new Dictionary<(string Role, string Code), long>();

        foreach (var e in entities.Values.OrderBy(e => e.Key, StringComparer.Ordinal))
        {
            CompanyRecord? match = null;
            if (e.Ar != null && byAr.TryGetValue(e.Ar.Code.Trim().ToUpperInvariant(), out var m1) && !claimed.Contains(m1.CompanyID)) match = m1;
            if (match == null && e.Ap != null && byAp.TryGetValue(e.Ap.Code.Trim().ToUpperInvariant(), out var m2) && !claimed.Contains(m2.CompanyID)) match = m2;
            if (match == null && byName.TryGetValue(e.Key, out var m3) && !claimed.Contains(m3.CompanyID)) match = m3;

            bool isNew = match == null;
            var target = match ?? new CompanyRecord { CompanyID = nextId++ };
            string before = isNew ? string.Empty : ServerSyncCommands.CompanyFingerprint(target);

            Apply(target, e, snapshot.FetchedAtUtc, isNew, advisories);

            if (isNew) { companies.Add(target); added++; }
            else if (ServerSyncCommands.CompanyFingerprint(target) != before) updated++;
            if (e.Ar != null && e.Ap != null) overlap++;

            claimed.Add(target.CompanyID);
            if (e.Ar != null) idByRoleCode[("AR", e.Ar.Code.Trim().ToUpperInvariant())] = target.CompanyID;
            if (e.Ap != null) idByRoleCode[("AP", e.Ap.Code.Trim().ToUpperInvariant())] = target.CompanyID;
        }

        // ---- 3. Bank accounts (ERP-owned; upsert by company + role + account no) ----
        var bankByKey = banks.ToDictionary(b => (b.CompanyID, b.SourceRole.ToUpperInvariant(), b.AccountNo.Trim()), b => b);
        int bankSynced = 0;
        foreach (var b in snapshot.BankAccounts)
        {
            string role = (b.Role ?? string.Empty).Trim().ToUpperInvariant();
            if (!idByRoleCode.TryGetValue((role, (b.Code ?? string.Empty).Trim().ToUpperInvariant()), out long id)) continue;
            string accNo = (b.AccNo ?? string.Empty).Trim();
            if (accNo.Length == 0) continue;
            bankByKey.TryGetValue((id, role, accNo), out var prev);
            // ERP owns code/bank/name/active; primary flag, proof file and review state are user-managed and survive a sync.
            bankByKey[(id, role, accNo)] = new CompanyBankAccountRecord
            {
                CompanyID = id, SourceRole = role, ErpCode = (b.Code ?? string.Empty).Trim(),
                BankName = (b.Bank ?? string.Empty).Trim(), AccountNo = accNo,
                AccountName = (b.AccName ?? string.Empty).Trim(), IsActive = b.IsActive,
                IsPrimary = (prev?.IsPrimary ?? false) && b.IsActive,
                ProofFilePath = prev?.ProofFilePath ?? string.Empty,
                ReviewStatus = prev?.ReviewStatus ?? "Pending_Review",
                ReviewedBy = prev?.ReviewedBy ?? string.Empty,
                ReviewedAt = prev?.ReviewedAt
            };
            bankSynced++;
        }

        return new CompanyErpSyncResult
        {
            Merged = new CompanyDataset
            {
                Companies = companies.OrderBy(c => c.CompanyID).ToList(),
                BankAccounts = bankByKey.Values.OrderBy(b => b.CompanyID).ThenBy(b => b.SourceRole).ThenBy(b => b.AccountNo, StringComparer.OrdinalIgnoreCase).ToList(),
                Capabilities = existing?.Capabilities ?? new List<CompanyCapabilityRow>(),
                Registrations = existing?.Registrations ?? new List<CompanyRegistrationRecord>()
            },
            Added = added, Updated = updated, OverlapMerged = overlap, BankAccountsSynced = bankSynced, Advisories = advisories
        };
    }

    // =========================================================================
    // FIELD MERGE
    // =========================================================================
    private sealed class Entity
    {
        public Entity(string key) { Key = key; }
        public string Key { get; }
        public AccountingCompanyRow? Ar { get; set; }
        public AccountingCompanyRow? Ap { get; set; }
    }

    private static void Apply(CompanyRecord t, Entity e, DateTime fetchedUtc, bool isNew, List<string> advisories)
    {
        var ar = e.Ar; var ap = e.Ap;
        string label = $"{(ar != null ? "AR " + ar.Code : "")}{(ar != null && ap != null ? " / " : "")}{(ap != null ? "AP " + ap.Code : "")} '{(ar ?? ap)!.CompanyName.Trim()}'";

        string Pick(Func<AccountingCompanyRow, string> f) => Clean(ar != null ? f(ar) : null) is { Length: > 0 } a ? a : Clean(ap != null ? f(ap) : null);

        if (isNew)
        {
            t.LegalCompanyName = Clean((ar ?? ap)!.CompanyName);
            t.ShortCompanyName = DeriveShortName(t.LegalCompanyName);
            bool inactive = IsInactive(ar) && (ap == null || IsInactive(ap)) || ar == null && IsInactive(ap);
            t.IsActive = !inactive;
        }

        if (ar != null) { t.ArCode = Clean(ar.Code); t.IsCustomer = true; t.ArOutstanding = ar.Outstanding; }
        if (ap != null) { t.ApCode = Clean(ap.Code); t.IsSupplier = true; t.ApOutstanding = ap.Outstanding; }

        t.Brn = Keep(Pick(r => r.Brn), t.Brn);
        t.Tin = Keep(Pick(r => r.Tin), t.Tin);
        t.CreditTerm = Keep(ar != null && Clean(ar.CreditTerm).Length > 0 ? Clean(ar.CreditTerm) : Clean(ap?.CreditTerm), t.CreditTerm);
        decimal limit = ar != null && ar.CreditLimit > 0 ? ar.CreditLimit : ap?.CreditLimit ?? 0m;
        if (limit > 0) t.CreditLimit = limit;
        var lastTxn = new[] { ar?.LastTxnDate, ap?.LastTxnDate }.Where(d => d.HasValue).Select(d => d!.Value).DefaultIfEmpty().Max();
        if (lastTxn != default) t.LastTxnDate = lastTxn;
        t.ErpSyncedAt = fetchedUtc;

        // Contact + address: ERP value wins when present, manual value survives an empty ERP field.
        string primaryPhone = Pick(r => Clean(r.Phone1).Length > 0 ? r.Phone1 : r.Mobile);
        t.PhonePrimary = Keep(primaryPhone, t.PhonePrimary);
        string secondary = Pick(r => r.Phone2);
        if (secondary.Length == 0) { string mob = Pick(r => r.Mobile); if (!string.Equals(mob, primaryPhone, StringComparison.Ordinal)) secondary = mob; }
        t.PhoneSecondary = Keep(secondary, t.PhoneSecondary);
        t.Address = Keep(Pick(r => r.Address), t.Address);
        t.Postcode = Keep(Pick(r => r.Postcode), t.Postcode);
        t.City = Keep(Pick(r => r.City), t.City);
        t.State = Keep(Pick(r => r.State), t.State);

        // Dirty-data advisories: ATTENTION holding a bank account, malformed EMAIL. Dirty values are NOT imported.
        string attention = Pick(r => r.Attention);
        if (LooksLikeBankAccount(attention))
            advisories.Add($"{label}: ATTENTION looks like a bank account ('{attention}') - not imported as Contact Person; fix in SQL Accounting.");
        else
            t.ContactPerson = Keep(attention, t.ContactPerson);

        string email = Pick(r => r.Email);
        if (email.Length > 0 && !IsCleanEmail(email))
            advisories.Add($"{label}: EMAIL is malformed ('{email}') - not imported; fix in SQL Accounting.");
        else
            t.Email = Keep(email, t.Email);

        // Non-blocking completeness advisory (one line per company).
        bool noBrn = string.IsNullOrWhiteSpace(t.Brn), noTin = string.IsNullOrWhiteSpace(t.Tin);
        if (noBrn || noTin)
            advisories.Add($"{label}: Missing {(noBrn && noTin ? "BRN/TIN" : noBrn ? "BRN" : "TIN")}.");
    }

    // =========================================================================
    // HELPERS
    // =========================================================================
    internal static bool LooksLikeBankAccount(string s) =>
        !string.IsNullOrWhiteSpace(s) && (s.Count(char.IsDigit) >= 8 || BankTokens.IsMatch(s));

    internal static bool IsCleanEmail(string s) => s.Contains('@') && !s.Contains(' ') && !s.Contains(':');

    private static bool IsInactive(AccountingCompanyRow? r) =>
        r != null && (r.Status ?? string.Empty).Trim().ToUpperInvariant() is "I" or "INACTIVE";

    private static string Clean(string? s) => (s ?? string.Empty).Trim();
    private static string Keep(string erp, string existing) => erp.Length > 0 ? erp : existing ?? string.Empty;

    /// <summary>UPPER(TRIM(name)) with inner whitespace collapsed.</summary>
    internal static string NormName(string? s) => Regex.Replace((s ?? string.Empty).Trim(), @"\s+", " ").ToUpperInvariant();

    private static string DeriveShortName(string legal)
    {
        string s = Regex.Replace(legal, @"[\s,]+(SDN\.?\s*BHD\.?|BHD\.?|BERHAD)\s*$", string.Empty, RegexOptions.IgnoreCase).Trim();
        return s.Length > 0 ? s : legal;
    }

    private static Dictionary<string, CompanyRecord> Index(List<CompanyRecord> rows, Func<CompanyRecord, string> key)
    {
        var d = new Dictionary<string, CompanyRecord>(StringComparer.Ordinal);
        foreach (var c in rows)
        {
            string k = (key(c) ?? string.Empty).Trim().ToUpperInvariant();
            if (k.Length > 0) d.TryAdd(k, c);
        }
        return d;
    }
}
