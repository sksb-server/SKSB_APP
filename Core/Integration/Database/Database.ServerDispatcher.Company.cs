namespace SKSB_App.Core.Integration.Database;

using System.Globalization;
using Dapper;
using SKSB_App.Core.Diagnostics;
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
        SqlIdentifier.Require(orderBy, nameof(orderBy));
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
            DocumentPath = S(r, "document_path"),
            ReviewStatus = S(r, "review_status") is { Length: > 0 } rs ? rs : "Pending_Review",
            ReviewedBy = S(r, "reviewed_by"),
            ReviewedAt = Dt(r, "reviewed_at"),
            ServerUpdatedAt = Dt(r, "updated_at")
        };
    }

    public static List<CompanyFileRecord> LoadCompanyFiles()
    {
        EnsureCompanySchema();
        var rows = Db.Query<dynamic>(@"
            SELECT cf.file_id, cf.company_id, COALESCE(cm.legal_company_name, '') AS company_name,
                   cf.category, cf.display_name, cf.source, cf.document_date, cf.expiry_date,
                   cf.review_status, cf.file_size, cf.relative_path, cf.uploaded_by, cf.uploaded_at, cf.updated_at
            FROM company_files cf
            LEFT JOIN company_master cm ON cm.company_id = cf.company_id
            WHERE NOT cf.is_deleted
            ORDER BY cf.company_id NULLS LAST, cf.category, cf.display_name;");
        return rows.Select(o =>
        {
            var r = (IDictionary<string, object>)o;
            static object? Raw(IDictionary<string, object> row, string col) => row.TryGetValue(col, out var v) && v is not DBNull ? v : null;
            static string S(IDictionary<string, object> row, string col) => (Convert.ToString(Raw(row, col), CultureInfo.InvariantCulture) ?? string.Empty).Trim();
            static DateTime? Dt(IDictionary<string, object> row, string col) => Raw(row, col) is DateTime d ? d : null;
            decimal sizeBytes = Raw(r, "file_size") is { } fs ? Convert.ToDecimal(fs, CultureInfo.InvariantCulture) : 0m;
            return new CompanyFileRecord
            {
                FileID = Convert.ToInt64(Raw(r, "file_id") ?? 0L, CultureInfo.InvariantCulture),
                CompanyID = Raw(r, "company_id") is { } cid ? Convert.ToInt64(cid, CultureInfo.InvariantCulture) : null,
                CompanyName = S(r, "company_name"),
                Category = S(r, "category"),
                DisplayName = S(r, "display_name"),
                Source = S(r, "source"),
                DocumentDate = Dt(r, "document_date") is { } dd ? DateOnly.FromDateTime(dd) : null,
                ExpiryDate = Dt(r, "expiry_date") is { } ed ? DateOnly.FromDateTime(ed) : null,
                ReviewStatus = S(r, "review_status"),
                FileSizeKB = Math.Round(sizeBytes / 1024m, 1),
                RelativePath = S(r, "relative_path"),
                UploadedBy = S(r, "uploaded_by"),
                UploadedAt = Dt(r, "uploaded_at"),
                ServerUpdatedAt = Dt(r, "updated_at")
            };
        }).ToList();
    }

    public static List<CompanyBankAccountRecord> LoadCompanyBankAccounts()
    {
        EnsureCompanySchema();
        var rows = Db.Query<dynamic>(
            "SELECT company_id, source_role, erp_code, bank_name, account_no, account_name, is_active, is_primary, proof_file_path, review_status, reviewed_by, reviewed_at FROM company_bank_accounts ORDER BY company_id, source_role, account_no;");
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
                IsActive = r.TryGetValue("is_active", out var a) && a is bool b ? b : true,
                IsPrimary = r.TryGetValue("is_primary", out var p) && p is bool pb && pb,
                ProofFilePath = S("proof_file_path"),
                ReviewStatus = S("review_status") is { Length: > 0 } rs ? rs : "Pending_Review",
                ReviewedBy = S("reviewed_by"),
                ReviewedAt = r.TryGetValue("reviewed_at", out var ra) && ra is DateTime rdt ? rdt : null
            };
        }).ToList();
    }

    /// <summary>Loads the read-only tender-readiness view <c>public.v_company_capability_matrix</c>.</summary>
    public static List<CompanyCapabilityRow> LoadCompanyCapabilities()
    {
        var rows = Db.Query<dynamic>(
            "SELECT company_id, short_company_name, legal_company_name, brn, is_active, cidb_grade, cidb_sub_codes, cidb_expiry_date, spkk_status, score_rating, mof_status, mof_code_count, span_active_summary, span_active_count, tcc_lhdn_status, upen_status, active_reg_count, expired_reg_count, next_reg_expiry_date, owned_active_vehicles, available_active_vehicles, owned_available_tools, available_tools, owned_active_staff, available_active_staff, owned_skills_summary, available_skills_summary, project_count, completed_project_count, project_types_summary FROM public.v_company_capability_matrix ORDER BY company_id;");
        return rows.Select(o =>
        {
            var r = (IDictionary<string, object>)o;
            object? Raw(string c) => r.TryGetValue(c, out var v) && v is not DBNull ? v : null;
            string S(string c) => (Convert.ToString(Raw(c), CultureInfo.InvariantCulture) ?? string.Empty).Trim();
            bool B(string c) => Raw(c) is bool b && b;
            long L(string c) => Raw(c) is { } v ? Convert.ToInt64(v, CultureInfo.InvariantCulture) : 0L;
            int I(string c) => (int)Math.Clamp(L(c), int.MinValue, int.MaxValue);
            DateOnly? Dt(string c) => Raw(c) switch { DateOnly d => d, DateTime dt => DateOnly.FromDateTime(dt), _ => null };
            return new CompanyCapabilityRow
            {
                CompanyID = L("company_id"),
                ShortCompanyName = S("short_company_name"),
                LegalCompanyName = S("legal_company_name"),
                Brn = S("brn"),
                IsActive = B("is_active"),
                CidbGrade = S("cidb_grade"),
                CidbSubCodes = S("cidb_sub_codes"),
                CidbExpiryDate = Dt("cidb_expiry_date"),
                SpkkStatus = S("spkk_status"),
                ScoreRating = S("score_rating"),
                MofStatus = S("mof_status"),
                MofCodeCount = I("mof_code_count"),
                SpanActiveSummary = S("span_active_summary"),
                SpanActiveCount = I("span_active_count"),
                TccLhdnStatus = S("tcc_lhdn_status"),
                UpenStatus = S("upen_status"),
                ActiveRegCount = I("active_reg_count"),
                ExpiredRegCount = I("expired_reg_count"),
                NextRegExpiryDate = Dt("next_reg_expiry_date"),
                OwnedActiveVehicles = I("owned_active_vehicles"),
                AvailableActiveVehicles = I("available_active_vehicles"),
                OwnedAvailableTools = I("owned_available_tools"),
                AvailableTools = I("available_tools"),
                OwnedActiveStaff = I("owned_active_staff"),
                AvailableActiveStaff = I("available_active_staff"),
                OwnedSkillsSummary = S("owned_skills_summary"),
                AvailableSkillsSummary = S("available_skills_summary"),
                ProjectCount = I("project_count"),
                CompletedProjectCount = I("completed_project_count"),
                ProjectTypesSummary = S("project_types_summary")
            };
        }).ToList();
    }

    /// <summary>Loads <c>public.company_registrations</c> joined to company_master for the short name.</summary>
    public static List<CompanyRegistrationRecord> LoadCompanyRegistrations()
    {
        var rows = Db.Query<dynamic>(
            "SELECT r.registration_id, r.company_id, COALESCE(c.short_company_name, '') AS short_company_name, r.scheme, r.grade_or_class, r.sub_codes, r.state_scope, r.certificate_no, r.issue_date, r.expiry_date, r.status, r.source_file_id, r.notes, r.updated_at FROM public.company_registrations r LEFT JOIN public.company_master c ON c.company_id = r.company_id ORDER BY r.company_id, r.scheme, r.expiry_date NULLS LAST, r.registration_id;");
        return rows.Select(o =>
        {
            var r = (IDictionary<string, object>)o;
            object? Raw(string c) => r.TryGetValue(c, out var v) && v is not DBNull ? v : null;
            string S(string c) => (Convert.ToString(Raw(c), CultureInfo.InvariantCulture) ?? string.Empty).Trim();
            long L(string c) => Raw(c) is { } v ? Convert.ToInt64(v, CultureInfo.InvariantCulture) : 0L;
            DateOnly? Dt(string c) => Raw(c) switch { DateOnly d => d, DateTime dt => DateOnly.FromDateTime(dt), _ => null };
            string codes = Raw("sub_codes") switch
            {
                string[] arr => string.Join(", ", arr.Select(x => (x ?? string.Empty).Trim()).Where(x => x.Length > 0)),
                null => string.Empty,
                var other => Convert.ToString(other, CultureInfo.InvariantCulture)?.Trim() ?? string.Empty
            };
            return new CompanyRegistrationRecord
            {
                RegistrationID = L("registration_id"),
                CompanyID = L("company_id"),
                ShortCompanyName = S("short_company_name"),
                Scheme = S("scheme"),
                GradeOrClass = S("grade_or_class"),
                SubCodes = codes,
                StateScope = S("state_scope"),
                CertificateNo = S("certificate_no"),
                IssueDate = Dt("issue_date"),
                ExpiryDate = Dt("expiry_date"),
                Status = S("status") is { Length: > 0 } st ? st : "Active",
                SourceFileID = Raw("source_file_id") is { } sf ? Convert.ToInt64(sf, CultureInfo.InvariantCulture) : null,
                Notes = S("notes"),
                ServerUpdatedAt = Raw("updated_at") is DateTime u ? u : null
            };
        }).ToList();
    }

    private static readonly string[] RegistrationStatuses = { "Active", "Expired", "Pending", "Suspended" };

    /// <summary>Updates rows with RegistrationID &gt; 0, inserts the rest; never deletes.</summary>
    public static void UpsertCompanyRegistrations(IEnumerable<CompanyRegistrationRecord> registrations, bool forceOverwrite = false)
    {
        string? N(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();
        var input = registrations.ToList();
        var valid = input.Where(r => r.CompanyID > 0 && !string.IsNullOrWhiteSpace(r.Scheme)).ToList();
        int skipped = input.Count - valid.Count;
        if (skipped > 0) AppLogger.Warn($"[ServerDispatcher] UpsertCompanyRegistrations skipped {skipped} invalid row(s).");
        var list = valid.Select(r => new
        {
            Rec = r,
            r.RegistrationID,
            r.CompanyID,
            Scheme = r.Scheme.Trim().ToUpperInvariant(),
            GradeOrClass = N(r.GradeOrClass),
            SubCodesDelim = string.Join("\x1f", (r.SubCodes ?? string.Empty).Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
                .Distinct(StringComparer.OrdinalIgnoreCase)),
            r.ServerUpdatedAt,
            StateScope = N(r.StateScope),
            CertificateNo = N(r.CertificateNo),
            IssueDate = r.IssueDate?.ToDateTime(TimeOnly.MinValue),
            ExpiryDate = r.ExpiryDate?.ToDateTime(TimeOnly.MinValue),
            Status = RegistrationStatuses.FirstOrDefault(s => string.Equals(s, r.Status?.Trim(), StringComparison.OrdinalIgnoreCase)) ?? "Active",
            r.SourceFileID,
            Notes = N(r.Notes)
        }).ToList();
        if (list.Count == 0) return;

        Db.ExecuteInTransaction((conn, trans) =>
        {
            const string subCodesSql = @"COALESCE(string_to_array(NULLIF(@SubCodesDelim, ''), E'\x1f'), '{}'::text[])";
            foreach (var x in list)
            {
                var p = new
                {
                    x.RegistrationID, x.CompanyID, x.Scheme, x.GradeOrClass, x.SubCodesDelim, x.StateScope, x.CertificateNo,
                    x.IssueDate, x.ExpiryDate, x.Status, x.SourceFileID, x.Notes, x.ServerUpdatedAt
                };
                if (x.RegistrationID > 0)
                {
                    bool guard = !forceOverwrite && x.ServerUpdatedAt.HasValue;
                    var row = conn.QuerySingleOrDefault<dynamic>($@"
                        UPDATE public.company_registrations SET company_id = @CompanyID, scheme = @Scheme, grade_or_class = @GradeOrClass,
                            sub_codes = {subCodesSql}, state_scope = @StateScope, certificate_no = @CertificateNo, issue_date = @IssueDate,
                            expiry_date = @ExpiryDate, status = @Status, source_file_id = @SourceFileID, notes = @Notes, updated_at = CURRENT_TIMESTAMP
                        WHERE registration_id = @RegistrationID{(guard ? " AND updated_at = @ServerUpdatedAt" : "")}
                        RETURNING updated_at;", p, trans);
                    if (row == null)
                    {
                        if (guard)
                            throw new InvalidOperationException($"Registration #{x.RegistrationID} was modified or deleted on the server by another user. Reload Company Manager and try again.");
                        continue;
                    }
                    x.Rec.ServerUpdatedAt = (DateTime)row.updated_at;
                }
                else
                {
                    var row = conn.QuerySingle<dynamic>($@"
                        INSERT INTO public.company_registrations (company_id, scheme, grade_or_class, sub_codes, state_scope, certificate_no,
                                                                  issue_date, expiry_date, status, source_file_id, notes)
                        VALUES (@CompanyID, @Scheme, @GradeOrClass, {subCodesSql}, @StateScope, @CertificateNo, @IssueDate, @ExpiryDate, @Status, @SourceFileID, @Notes)
                        RETURNING registration_id, updated_at;", p, trans);
                    x.Rec.RegistrationID = Convert.ToInt64(row.registration_id, CultureInfo.InvariantCulture);
                    x.Rec.ServerUpdatedAt = (DateTime)row.updated_at;
                }
            }
        });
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
                a.IsActive,
                IsPrimary = a.IsPrimary && a.IsActive,
                ProofFilePath = (a.ProofFilePath ?? string.Empty).Trim(),
                ReviewStatus = string.IsNullOrWhiteSpace(a.ReviewStatus) ? "Pending_Review" : a.ReviewStatus.Trim(),
                ReviewedBy = (a.ReviewedBy ?? string.Empty).Trim(),
                a.ReviewedAt
            }).ToList();
        if (list.Count == 0) return;

        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureCompanySchema(conn, trans);

            // At most one primary per company (partial unique index): demote existing primaries first, keep one new primary per company.
            var primaries = list.Where(a => a.IsPrimary).GroupBy(a => a.CompanyID).Select(g => g.Last()).ToList();
            foreach (var cid in primaries.Select(p => p.CompanyID))
                conn.Execute("UPDATE company_bank_accounts SET is_primary = FALSE, updated_at = CURRENT_TIMESTAMP WHERE company_id = @CompanyID AND is_primary = TRUE;",
                    new { CompanyID = cid }, trans);

            var winners = new HashSet<(long, string, string)>(primaries.Select(p => (p.CompanyID, p.SourceRole, p.AccountNo)));
            var ordered = list.Select(a => winners.Contains((a.CompanyID, a.SourceRole, a.AccountNo)) || !a.IsPrimary ? a : a with { IsPrimary = false })
                .OrderBy(a => a.IsPrimary ? 1 : 0).ToList();
            conn.Execute(@"
                INSERT INTO company_bank_accounts (company_id, source_role, erp_code, bank_name, account_no, account_name, is_active,
                                                   is_primary, proof_file_path, review_status, reviewed_by, reviewed_at, updated_at)
                VALUES (@CompanyID, @SourceRole, @ErpCode, @BankName, @AccountNo, @AccountName, @IsActive,
                        @IsPrimary, @ProofFilePath, @ReviewStatus, @ReviewedBy, @ReviewedAt, CURRENT_TIMESTAMP)
                ON CONFLICT (company_id, source_role, account_no) DO UPDATE SET
                    erp_code = EXCLUDED.erp_code, bank_name = EXCLUDED.bank_name, account_name = EXCLUDED.account_name,
                    is_active = EXCLUDED.is_active, is_primary = EXCLUDED.is_primary, proof_file_path = EXCLUDED.proof_file_path,
                    review_status = EXCLUDED.review_status, reviewed_by = EXCLUDED.reviewed_by, reviewed_at = EXCLUDED.reviewed_at,
                    updated_at = CURRENT_TIMESTAMP;", ordered, trans);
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
