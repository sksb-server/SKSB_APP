namespace SKSB_App.Core.Integration.Accounting;

using Dapper;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;

// ============================================================================
// Backend mode flag (app.settings.accounting_backend)
// ============================================================================
public static class AccountingBackendSettings
{
    public const string SettingKey = "accounting_backend";
    public const string SqlAcc = "sqlacc";
    public const string Shadow = "shadow";
    public const string Native = "native";

    public static readonly string[] ValidModes = { SqlAcc, Shadow, Native };

    public static bool IsValid(string? mode) =>
        !string.IsNullOrWhiteSpace(mode) &&
        ValidModes.Contains(mode.Trim(), StringComparer.OrdinalIgnoreCase);

    public static string GetBackendMode(PostgreSqlService db)
    {
        var exists = db.Query<bool>("SELECT to_regclass('app.settings') IS NOT NULL").FirstOrDefault();
        if (!exists) return SqlAcc;
        var value = db.Query<string>(
            "SELECT setting_value FROM app.settings WHERE setting_key = @Key",
            new { Key = SettingKey }).FirstOrDefault();
        return IsValid(value) ? value!.Trim().ToLowerInvariant() : SqlAcc;
    }

    public static void SetBackendMode(PostgreSqlService db, string mode)
    {
        if (!IsValid(mode))
            throw new ArgumentException($"Invalid accounting backend mode '{mode}'.", nameof(mode));
        var normalized = mode.Trim().ToLowerInvariant();
        db.ExecuteInTransaction((conn, trx) =>
            conn.Execute(@"INSERT INTO app.settings (setting_key, setting_value) VALUES (@Key, @Value)
                           ON CONFLICT (setting_key) DO UPDATE SET setting_value = EXCLUDED.setting_value;",
                new { Key = SettingKey, Value = normalized }, trx));
    }
}

// ============================================================================
// Parity records
// ============================================================================
public sealed record AccountingParityTotals(decimal TrialBalanceDebit, decimal TrialBalanceCredit, decimal BankCashBalance,
    decimal ArOpenTotal, decimal ApOpenTotal, decimal PnlNet, decimal BalanceSheetNet, int PvCount);

public sealed record AccountingParityMetric(string Metric, decimal ErpValue, decimal ShadowValue, decimal Variance)
{
    public bool IsMatched => Math.Abs(Variance) == 0m;
}

public sealed record AccountingParityScoreboard(long CompanyId, int PeriodYear, int PeriodMonth, decimal TotalVariance,
    bool IsPerfectParity, int ErpPvCount, int ShadowPvCount, string ErpNextPvNo, string ShadowNextPvNo,
    IReadOnlyList<AccountingParityMetric> Metrics, IReadOnlyList<string> Notes);

public sealed record AccountingShadowSyncResult(long CompanyId, int CashBookDocsSynced, int CashBookDocsSkipped,
    int OpenInvoicesSeen, int ApKnockoffsSeen, IReadOnlyList<string> Warnings);

// ============================================================================
// Pure parity calculator (no DB)
// ============================================================================
public static class AccountingParityCalculator
{
    private static decimal R(decimal x) => Math.Round(x, 2, MidpointRounding.AwayFromZero);

    public static AccountingParityScoreboard CompareMonthlySnapshot(long companyId, int year, int month,
        AccountingParityTotals erp, AccountingParityTotals shadow, string erpNextPvNo = "", string shadowNextPvNo = "",
        IReadOnlyList<string>? notes = null)
    {
        ArgumentNullException.ThrowIfNull(erp);
        ArgumentNullException.ThrowIfNull(shadow);

        static AccountingParityMetric M(string name, decimal e, decimal s)
        {
            var er = R(e); var sh = R(s);
            return new AccountingParityMetric(name, er, sh, R(sh - er));
        }

        var metrics = new List<AccountingParityMetric>
        {
            M("Trial Balance (DR)", erp.TrialBalanceDebit, shadow.TrialBalanceDebit),
            M("Trial Balance (CR)", erp.TrialBalanceCredit, shadow.TrialBalanceCredit),
            M("Bank & Cash Balance", erp.BankCashBalance, shadow.BankCashBalance),
            M("AR Open Total", erp.ArOpenTotal, shadow.ArOpenTotal),
            M("AP Open Total", erp.ApOpenTotal, shadow.ApOpenTotal),
            M("P&L Net", erp.PnlNet, shadow.PnlNet),
            M("Balance Sheet Net", erp.BalanceSheetNet, shadow.BalanceSheetNet),
        };

        var total = metrics.Sum(m => Math.Abs(m.Variance));
        var pvSequenceMatched = string.IsNullOrWhiteSpace(erpNextPvNo) || string.IsNullOrWhiteSpace(shadowNextPvNo)
            || string.Equals(erpNextPvNo.Trim(), shadowNextPvNo.Trim(), StringComparison.OrdinalIgnoreCase);

        var allNotes = new List<string>(notes ?? Array.Empty<string>());
        if (erp.PvCount != shadow.PvCount)
            allNotes.Add($"PV count differs: ERP={erp.PvCount}, Shadow={shadow.PvCount}.");
        if (!pvSequenceMatched)
            allNotes.Add($"Next PV No differs: ERP='{erpNextPvNo.Trim()}', Shadow='{shadowNextPvNo.Trim()}'.");

        var perfect = total == 0m && erp.PvCount == shadow.PvCount && pvSequenceMatched;
        return new AccountingParityScoreboard(companyId, year, month, total, perfect, erp.PvCount, shadow.PvCount,
            erpNextPvNo ?? "", shadowNextPvNo ?? "", metrics, allNotes);
    }

    public static bool IsParityGateMet(IReadOnlyList<AccountingParityScoreboard> scoreboards, int requiredConsecutiveMonths = 3)
    {
        if (requiredConsecutiveMonths < 1)
            throw new ArgumentOutOfRangeException(nameof(requiredConsecutiveMonths), "Must be >= 1.");
        if (scoreboards == null || scoreboards.Count == 0) return false;

        var months = scoreboards
            .GroupBy(s => s.PeriodYear * 12 + s.PeriodMonth)
            .Where(g => g.All(s => s.IsPerfectParity))
            .Select(g => g.Key)
            .OrderBy(k => k)
            .ToList();

        int run = 0, prev = int.MinValue;
        foreach (var k in months)
        {
            run = k == prev + 1 ? run + 1 : 1;
            prev = k;
            if (run >= requiredConsecutiveMonths) return true;
        }
        return false;
    }
}

// ============================================================================
// Shadow sync service
// ============================================================================
public sealed class AccountingShadowSyncService(PostgreSqlService db)
{
    private static decimal R(decimal x) => Math.Round(x, 2, MidpointRounding.AwayFromZero);

    public AccountingShadowSyncResult SyncCashBookSnapshot(long companyId, AccountingMoneyFlowSyncSnapshot snapshot,
        IReadOnlyDictionary<string, string>? paymentMethodToBankGlMap = null, string actor = "shadow-sync")
    {
        if (companyId <= 0) throw new ArgumentOutOfRangeException(nameof(companyId));
        ArgumentNullException.ThrowIfNull(snapshot);

        var warnings = new List<string>();
        int synced = 0, skipped = 0;

        var groups = snapshot.CashBookLines
            .GroupBy(l => (l.DocKey, l.DocType, l.DocNo, l.DocDate))
            .ToList();

        db.ExecuteInTransaction((conn, trx) =>
        {
            var existing = conn.Query<long>(
                @"SELECT erp_dockey FROM public.journal_entries
                  WHERE company_id = @CompanyId AND erp_source_table = 'GL_CB' AND status = 'Shadow' AND erp_dockey IS NOT NULL",
                new { CompanyId = companyId }, trx).ToHashSet();

            foreach (var g in groups)
            {
                var (docKey, rawType, docNo, docDate) = g.Key;
                if (existing.Contains(docKey)) { skipped++; continue; }

                var docType = (rawType ?? "").Trim().ToUpperInvariant();
                if (docType is not ("PV" or "OR" or "CF"))
                {
                    warnings.Add($"GL_CB {docNo} (key {docKey}): unsupported DocType '{rawType}'.");
                    continue;
                }

                var lines = g.OrderBy(l => l.Seq).ThenBy(l => l.DtlKey).ToList();
                var method = (lines[0].PaymentMethod ?? "").Trim();
                var bankGl = method;
                if (paymentMethodToBankGlMap != null && method.Length > 0 &&
                    paymentMethodToBankGlMap.TryGetValue(method, out var mapped) && !string.IsNullOrWhiteSpace(mapped))
                    bankGl = mapped.Trim();
                if (string.IsNullOrWhiteSpace(bankGl))
                {
                    warnings.Add($"GL_CB {docNo} (key {docKey}): blank payment method / bank GL.");
                    continue;
                }

                if (lines.Any(l => string.IsNullOrWhiteSpace(l.GlCode) || R(l.Amount) <= 0m))
                {
                    warnings.Add($"GL_CB {docNo} (key {docKey}): line with blank GL code or non-positive amount.");
                    continue;
                }
                var total = lines.Sum(l => R(l.Amount));
                if (total <= 0m)
                {
                    warnings.Add($"GL_CB {docNo} (key {docKey}): non-positive total.");
                    continue;
                }

                var inputs = new List<JournalLineInput>();
                int seq = 1;
                if (docType == "OR")
                {
                    inputs.Add(new JournalLineInput(seq++, bankGl, total, 0m, Description: lines[0].HeaderDescription ?? ""));
                    foreach (var l in lines)
                        inputs.Add(new JournalLineInput(seq++, l.GlCode.Trim(), 0m, R(l.Amount), l.ProjectCode ?? "",
                            Description: l.Description ?? "", ErpDtlKey: l.DtlKey));
                }
                else
                {
                    foreach (var l in lines)
                        inputs.Add(new JournalLineInput(seq++, l.GlCode.Trim(), R(l.Amount), 0m, l.ProjectCode ?? "",
                            Description: l.Description ?? "", ErpDtlKey: l.DtlKey));
                    inputs.Add(new JournalLineInput(seq++, bankGl, 0m, total, Description: lines[0].HeaderDescription ?? ""));
                }

                var draft = new JournalDraft(companyId, docType, docDate.ToDateTime(TimeOnly.MinValue),
                    lines[0].HeaderDescription ?? "", "ShadowSync", $"erp:GL_CB:{docKey}", inputs, docNo,
                    AccountingStatuses.Shadow, null, "GL_CB", docKey, actor);

                var v = AccountingPostingEngine.ValidateJournal(draft);
                if (!v.IsValid)
                {
                    warnings.Add($"GL_CB {docNo} (key {docKey}): invalid journal - {string.Join("; ", v.Errors)}");
                    continue;
                }

                try
                {
                    conn.Execute("SAVEPOINT shadow_doc;", transaction: trx);
                    var id = conn.ExecuteScalar<long>(@"INSERT INTO public.journal_entries
                        (company_id, doc_type, doc_no, doc_date, description, status, source_module, source_ref_id,
                         erp_source_table, erp_dockey, created_by)
                        VALUES (@CompanyId, @DocType, @DocNo, @DocDate, @Description, 'Shadow', 'ShadowSync', @SourceRefId,
                         'GL_CB', @ErpDocKey, @CreatedBy) RETURNING journal_id;",
                        new
                        {
                            CompanyId = companyId, DocType = docType, DocNo = docNo, DocDate = draft.DocDate.Date,
                            Description = draft.Description, SourceRefId = draft.SourceRefId, ErpDocKey = docKey, CreatedBy = actor
                        }, trx);
                    foreach (var l in inputs)
                    {
                        conn.Execute(@"INSERT INTO public.journal_lines
                            (journal_id, line_seq, company_id, gl_code, project_code, description, debit, credit, erp_dtlkey)
                            VALUES (@JournalId, @LineSeq, @CompanyId, @GlCode, @ProjectCode, @Description, @Debit, @Credit, @ErpDtlKey);",
                            new
                            {
                                JournalId = id, l.LineSeq, CompanyId = companyId, l.GlCode, l.ProjectCode, l.Description,
                                l.Debit, l.Credit, l.ErpDtlKey
                            }, trx);
                    }
                    conn.Execute("RELEASE SAVEPOINT shadow_doc;", transaction: trx);
                    existing.Add(docKey);
                    synced++;
                }
                catch (Exception ex)
                {
                    conn.Execute("ROLLBACK TO SAVEPOINT shadow_doc;", transaction: trx);
                    warnings.Add($"GL_CB {docNo} (key {docKey}): insert failed - {ex.Message}");
                }
            }
        });

        return new AccountingShadowSyncResult(companyId, synced, skipped,
            snapshot.OpenSupplierInvoices.Count + snapshot.OpenCustomerInvoices.Count,
            snapshot.ApKnockoffs.Count, warnings);
    }

    private sealed class MonthRow
    {
        public decimal Dr { get; set; }
        public decimal Cr { get; set; }
        public decimal Pnl { get; set; }
        public int PvCount { get; set; }
    }

    private sealed class CumRow
    {
        public decimal Bank { get; set; }
        public decimal Bs { get; set; }
    }

    private sealed class OpenRow
    {
        public decimal Ar { get; set; }
        public decimal Ap { get; set; }
    }

    public AccountingParityScoreboard ComputeMonthlyParityFromLedger(long companyId, int year, int month,
        AccountingParityTotals erpTotals, string erpNextPvNo = "")
    {
        if (companyId <= 0) throw new ArgumentOutOfRangeException(nameof(companyId));
        if (month < 1 || month > 12) throw new ArgumentOutOfRangeException(nameof(month));
        ArgumentNullException.ThrowIfNull(erpTotals);

        var start = new DateTime(year, month, 1);
        var end = start.AddMonths(1);
        var p = new { CompanyId = companyId, Start = start, End = end };

        const string joins = @"FROM public.journal_entries e
            JOIN public.journal_lines l ON l.journal_id = e.journal_id
            LEFT JOIN public.accounting_accounts a ON a.company_id = l.company_id AND a.gl_code = l.gl_code
            WHERE e.company_id = @CompanyId AND e.status = 'Shadow'";

        var m = db.Query<MonthRow>($@"SELECT COALESCE(SUM(l.debit),0) AS Dr, COALESCE(SUM(l.credit),0) AS Cr,
            COALESCE(SUM(CASE WHEN a.account_category = 'REVENUE' THEN l.credit - l.debit
                              WHEN a.account_category IN ('COGS','EXPENSE') THEN l.debit - l.credit ELSE 0 END),0) AS Pnl,
            COUNT(DISTINCT CASE WHEN e.doc_type = 'PV' THEN e.journal_id END)::int AS PvCount
            {joins} AND e.doc_date >= @Start AND e.doc_date < @End", p).FirstOrDefault() ?? new MonthRow();

        var c = db.Query<CumRow>($@"SELECT
            COALESCE(SUM(CASE WHEN a.special_acc_type IN ('BA','CH') THEN l.debit - l.credit ELSE 0 END),0) AS Bank,
            COALESCE(SUM(CASE WHEN a.account_category = 'ASSET' THEN l.debit - l.credit
                              WHEN a.account_category IN ('LIABILITY','EQUITY') THEN l.debit - l.credit ELSE 0 END),0) AS Bs
            {joins} AND e.doc_date < @End", p).FirstOrDefault() ?? new CumRow();

        var o = db.Query<OpenRow>(@"SELECT
            COALESCE(SUM(CASE WHEN d.doc_type = 'IV' THEN d.grand_total - COALESCE(al.amt,0) ELSE 0 END),0) AS Ar,
            COALESCE(SUM(CASE WHEN d.doc_type = 'PI' THEN d.grand_total - COALESCE(al.amt,0) ELSE 0 END),0) AS Ap
            FROM public.accounting_documents d
            LEFT JOIN (SELECT target_doc_id, SUM(allocated_amount) AS amt
                       FROM public.accounting_allocations GROUP BY target_doc_id) al ON al.target_doc_id = d.doc_id
            WHERE d.company_id = @CompanyId AND d.status = 'Shadow' AND d.doc_date < @End", p).FirstOrDefault() ?? new OpenRow();

        var shadowNext = db.ExecuteScalar<string>(@"SELECT prefix || CASE WHEN padding > 0
                THEN lpad(next_number::text, padding, '0') ELSE next_number::text END
            FROM public.accounting_doc_sequences WHERE company_id = @CompanyId AND doc_type = 'PV'",
            new { CompanyId = companyId }) ?? "";

        // Balance sheet net = cumulative (debit - credit) over ASSET/LIABILITY/EQUITY accounts, i.e. assets - (liabilities + equity).
        var shadow = new AccountingParityTotals(m.Dr, m.Cr, c.Bank, o.Ar, o.Ap, m.Pnl, c.Bs, m.PvCount);
        return AccountingParityCalculator.CompareMonthlySnapshot(companyId, year, month, erpTotals, shadow,
            erpNextPvNo, shadowNext);
    }
}
