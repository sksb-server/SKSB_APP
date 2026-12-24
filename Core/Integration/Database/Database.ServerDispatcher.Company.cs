namespace SKSB_App.Core.Integration.Database;

using System.Globalization;
using Dapper;
using SKSB_App.Core.Types;

// =========================================================================
// COMPANY MANAGER: company_master / company_bank_accounts read + delta-save helpers
// =========================================================================
public static partial class ServerDispatcher
{
    private const string SqlCompanySelect = "SELECT " + CompanyColumns + " FROM company_master";

    public static List<CompanyRecord> LoadAllCompanies() => LoadCompanies(string.Empty, "company_id");

    /// <summary>Active group companies (is_internal), ordered by ID.</summary>
    public static List<CompanyRecord> LoadInternalCompanies() => LoadCompanies("WHERE is_internal = TRUE AND is_active = TRUE", "company_id");

    /// <summary>Active workshops, ordered by legal name.</summary>
    public static List<CompanyRecord> LoadWorkshops() => LoadCompanies("WHERE is_workshop = TRUE AND is_active = TRUE", "legal_company_name");

    private static List<CompanyRecord> LoadCompanies(string where, string orderBy)
    {
        EnsureCompanySchema();
        var rows = Db.Query<dynamic>($"{SqlCompanySelect} {where} ORDER BY {orderBy};");
        return rows.Select(r => ToCompanyRecord((IDictionary<string, object>)r)).ToList();
    }

    private static CompanyRecord ToCompanyRecord(IDictionary<string, object> r)
    {
        static object? Raw(IDictionary<string, object> row, string col) => row.TryGetValue(col, out var v) && v is not DBNull ? v : null;
        static string S(IDictionary<string, object> row, string col) => (Convert.ToString(Raw(row, col), CultureInfo.InvariantCulture) ?? string.Empty).Trim();
        static bool B(IDictionary<string, object> row, string col, bool dflt) => Raw(row, col) is bool b ? b : dflt;
        static decimal D(IDictionary<string, object> row, string col) => Raw(row, col) is { } v ? Convert.ToDecimal(v, CultureInfo.InvariantCulture) : 0m;
        static DateTime? Dt(IDictionary<string, object> row, string col) => Raw(row, col) is DateTime d ? d : null;

        return new CompanyRecord
        {
            CompanyID = Convert.ToInt64(Raw(r, "company_id") ?? 0L, CultureInfo.InvariantCulture),
            LegalCompanyName = S(r, "legal_company_name"),
            ShortCompanyName = S(r, "short_company_name"),
            DefaultSqlAccountProject = S(r, "default_sql_account_project"),
            ArCode = S(r, "ar_code"),
            ApCode = S(r, "ap_code"),
            IsInternal = B(r, "is_internal", false),
            IsCustomer = B(r, "is_customer", false),
            IsSupplier = B(r, "is_supplier", false),
            IsWorkshop = B(r, "is_workshop", false),
            IsActive = B(r, "is_active", true),
            Category = S(r, "category"),
            Brn = S(r, "brn"),
            Tin = S(r, "tin"),
            ContactPerson = S(r, "contact_person"),
            PhonePrimary = S(r, "phone_primary"),
            PhoneSecondary = S(r, "phone_secondary"),
            Email = S(r, "email"),
            Address = S(r, "address"),
            Postcode = S(r, "postcode"),
            City = S(r, "city"),
            State = S(r, "state"),
            CreditTerm = S(r, "credit_term"),
            CreditLimit = D(r, "credit_limit"),
            ArOutstanding = D(r, "ar_outstanding"),
            ApOutstanding = D(r, "ap_outstanding"),
            LastTxnDate = Dt(r, "last_txn_date") is { } ltd ? DateOnly.FromDateTime(ltd) : null,
            ErpSyncedAt = Dt(r, "erp_synced_at"),
            Notes = S(r, "notes"),
            ServerUpdatedAt = Dt(r, "updated_at")
        };
    }

    public static List<CompanyBankAccountRecord> LoadCompanyBankAccounts()
    {
        EnsureCompanySchema();
        var rows = Db.Query<dynamic>(
            "SELECT company_id, source_role, erp_code, bank_name, account_no, account_name, is_active FROM company_bank_accounts ORDER BY company_id, source_role, account_no;");
        return rows.Select(o =>
        {
            var r = (IDictionary<string, object>)o;
            string S(string c) => (r.TryGetValue(c, out var v) && v is not DBNull ? Convert.ToString(v, CultureInfo.InvariantCulture) : null)?.Trim() ?? string.Empty;
            return new CompanyBankAccountRecord
            {
                CompanyID = long.TryParse(S("company_id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) ? id : 0,
                SourceRole = S("source_role"),
                ErpCode = S("erp_code"),
                BankName = S("bank_name"),
                AccountNo = S("account_no"),
                AccountName = S("account_name"),
                IsActive = r.TryGetValue("is_active", out var a) && a is bool b ? b : true
            };
        }).ToList();
    }

    /// <summary>Upserts ERP-owned bank accounts keyed by (company_id, source_role, account_no); never deletes.</summary>
    public static void UpsertCompanyBankAccounts(IEnumerable<CompanyBankAccountRecord> accounts)
    {
        var list = accounts
            .Where(a => a.CompanyID > 0 && !string.IsNullOrWhiteSpace(a.AccountNo) && !string.IsNullOrWhiteSpace(a.SourceRole))
            .Select(a => new
            {
                a.CompanyID,
                SourceRole = a.SourceRole.Trim().ToUpperInvariant(),
                ErpCode = (a.ErpCode ?? string.Empty).Trim(),
                BankName = (a.BankName ?? string.Empty).Trim(),
                AccountNo = a.AccountNo.Trim(),
                AccountName = (a.AccountName ?? string.Empty).Trim(),
                a.IsActive
            }).ToList();
        if (list.Count == 0) return;

        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureCompanySchema(conn, trans);
            conn.Execute(@"
                INSERT INTO company_bank_accounts (company_id, source_role, erp_code, bank_name, account_no, account_name, is_active, updated_at)
                VALUES (@CompanyID, @SourceRole, @ErpCode, @BankName, @AccountNo, @AccountName, @IsActive, CURRENT_TIMESTAMP)
                ON CONFLICT (company_id, source_role, account_no) DO UPDATE SET
                    erp_code = EXCLUDED.erp_code, bank_name = EXCLUDED.bank_name, account_name = EXCLUDED.account_name,
                    is_active = EXCLUDED.is_active, updated_at = CURRENT_TIMESTAMP;", list, trans);
        });
    }

    /// <summary>
    /// Company Manager delta save (all columns). Same optimistic-concurrency contract as the Project path:
    /// Modified rows must still match their loaded <c>updated_at</c>; conflicts roll back the batch and raise
    /// <see cref="ConcurrencyConflictException"/>. Upsert-only (never deletes).
    /// </summary>
    public static void SaveCompaniesDelta(TableDelta<CompanyRecord> delta, bool forceOverwrite = false)
    {
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureCompanySchema(conn, trans);
            var conflicts = new List<ConcurrencyConflict>();

            void AddConflict(CompanyRecord c, string what, DateTime? expected)
            {
                var serverTs = conn.ExecuteScalar<DateTime?>("SELECT updated_at FROM company_master WHERE company_id = @CompanyId;", new { CompanyId = c.CompanyID }, trans);
                conflicts.Add(new ConcurrencyConflict("company_master", $"Company #{c.CompanyID}",
                    $"Company #{c.CompanyID} ({c.ShortCompanyName}) {what}",
                    expected, serverTs,
                    ExcelTableName: "AllCompaniesTable",
                    KeyColumnHeader: "Company ID",
                    RawKeyValue: c.CompanyID.ToString(CultureInfo.InvariantCulture),
                    FieldDiffs: ConflictDiff.ForCompany(conn, trans, c)));
            }

            var fallback = delta.FallbackUpsert.Where(IsValidCompany).Select(c => ToCompanyRow(c)).ToList();
            if (fallback.Count > 0) conn.Execute(SqlCompanyFullUpsert, fallback, trans);

            foreach (var c in delta.Added.Where(IsValidCompany))
            {
                if (forceOverwrite) { conn.Execute(SqlCompanyFullUpsert, ToCompanyRow(c), trans); continue; }
                if (conn.Execute(SqlCompanyInsert + " ON CONFLICT (company_id) DO NOTHING;", ToCompanyRow(c), trans) == 0)
                    AddConflict(c, "already exists on the server (added by another user).", null);
            }

            foreach (var item in delta.Modified.Where(m => IsValidCompany(m.Record)))
            {
                var c = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    if (conn.Execute(SqlCompanyFullConditionalUpdate, ToCompanyRow(c, item.ExpectedUpdatedAt), trans) == 0)
                        AddConflict(c, "was modified on the server.", item.ExpectedUpdatedAt);
                }
                else
                {
                    conn.Execute(SqlCompanyFullUpsert, ToCompanyRow(c), trans);
                }
            }

            if (conflicts.Count > 0) throw new ConcurrencyConflictException(conflicts);
        });
    }
}
