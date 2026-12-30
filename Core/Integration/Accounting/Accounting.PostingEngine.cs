namespace SKSB_App.Core.Integration.Accounting;

using Dapper;
using SKSB_App.Core.Integration.Database;
using System.Data;

// ============================================================================
// Pure posting engine (no DB access)
// ============================================================================
public static class AccountingPostingEngine
{
    private static decimal R(decimal x) => Math.Round(x, 2, MidpointRounding.AwayFromZero);
    private static bool IsTwoDp(decimal x) => x == R(x);

    public static JournalValidationResult ValidateJournal(JournalDraft draft)
    {
        var errors = new List<string>();
        decimal totalDr = 0m, totalCr = 0m;

        if (draft == null) return new JournalValidationResult(false, 0m, 0m, new[] { "Journal draft is null." });

        if (draft.CompanyId <= 0) errors.Add("CompanyId must be greater than zero.");
        if (string.IsNullOrWhiteSpace(draft.DocType) || !AccountingDocTypes.IsValid(draft.DocType))
            errors.Add($"Invalid DocType '{draft.DocType}'.");
        if (draft.DocDate == default) errors.Add("DocDate is required.");

        if (draft.Lines == null || draft.Lines.Count < 2)
        {
            errors.Add("A journal requires at least 2 lines.");
        }
        else
        {
            foreach (var l in draft.Lines)
            {
                var tag = $"Line {l.LineSeq}";
                if (string.IsNullOrWhiteSpace(l.GlCode)) errors.Add($"{tag}: GlCode is required.");
                if (l.Debit < 0) errors.Add($"{tag}: Debit cannot be negative.");
                if (l.Credit < 0) errors.Add($"{tag}: Credit cannot be negative.");
                if (!IsTwoDp(l.Debit) || !IsTwoDp(l.Credit)) errors.Add($"{tag}: amounts cannot exceed 2 decimal places.");
                if (l.Debit > 0 && l.Credit > 0) errors.Add($"{tag}: cannot have both Debit and Credit.");
                if (l.Debit == 0 && l.Credit == 0) errors.Add($"{tag}: Debit or Credit must be non-zero.");
                totalDr += l.Debit;
                totalCr += l.Credit;
            }
            if (totalDr <= 0) errors.Add("Total debit must be greater than zero.");
            if (totalDr != totalCr) errors.Add($"Journal is not balanced (Debit {totalDr:N2} vs Credit {totalCr:N2}).");
        }

        return new JournalValidationResult(errors.Count == 0, totalDr, totalCr, errors);
    }

    // ---------------------------------------------------------------- helpers
    private sealed class LineBuilder
    {
        private readonly List<JournalLineInput> _lines = new();
        public IReadOnlyList<JournalLineInput> Lines => _lines;

        public void Add(string gl, decimal debit, decimal credit, string desc = "", string project = "", string plate = "",
            long? party = null, string? taxCode = null, decimal taxAmount = 0m)
        {
            debit = R(debit); credit = R(credit);
            if (debit == 0m && credit == 0m) return;
            _lines.Add(new JournalLineInput(_lines.Count + 1, gl.Trim(), debit, credit, project ?? "", party,
                plate ?? "", desc ?? "", taxCode, R(taxAmount)));
        }
    }

    private static void Require(bool cond, string message)
    {
        if (!cond) throw new ArgumentException(message);
    }

    private static void RequireCommon(long companyId, DateTime docDate, string sourceRefId)
    {
        Require(companyId > 0, "CompanyId must be greater than zero.");
        Require(docDate != default, "DocDate is required.");
        Require(!string.IsNullOrWhiteSpace(sourceRefId), "SourceRefId is required.");
    }

    private static decimal ValidateExpenseLines(IReadOnlyList<ExpenseLineInput>? lines)
    {
        Require(lines != null && lines.Count > 0, "At least one line is required.");
        decimal total = 0m;
        foreach (var l in lines!)
        {
            Require(!string.IsNullOrWhiteSpace(l.GlCode), "Line GlCode is required.");
            Require(l.Amount > 0m, $"Line amount for '{l.GlCode}' must be positive.");
            Require(IsTwoDp(l.Amount), $"Line amount for '{l.GlCode}' cannot exceed 2 decimal places.");
            total += l.Amount;
        }
        return R(total);
    }

    private static void AddExpense(LineBuilder b, ExpenseLineInput l, bool debit, string fallbackDesc)
    {
        var desc = string.IsNullOrWhiteSpace(l.Description) ? fallbackDesc : l.Description;
        b.Add(l.GlCode, debit ? l.Amount : 0m, debit ? 0m : l.Amount, desc, l.ProjectCode, l.VehiclePlate,
            l.PartyCompanyId, l.TaxCode, l.TaxAmount);
    }

    // ---------------------------------------------------------------- builders
    public static JournalDraft BuildClaimPv(ClaimPvPostingInput input)
    {
        Require(input != null, "Input is required.");
        RequireCommon(input!.CompanyId, input.DocDate, input.SourceRefId);
        Require(!string.IsNullOrWhiteSpace(input.BankGlCode), "BankGlCode is required.");
        var total = ValidateExpenseLines(input.Lines);

        var b = new LineBuilder();
        foreach (var l in input.Lines) AddExpense(b, l, true, input.PayeeDescription);
        b.Add(input.BankGlCode, 0m, total, input.PayeeDescription);

        return new JournalDraft(input.CompanyId, AccountingDocTypes.PV, input.DocDate.Date, input.PayeeDescription ?? "",
            "Claim", input.SourceRefId, b.Lines, CreatedBy: input.CreatedBy);
    }

    public static JournalDraft BuildCashBookEntry(CashBookPostingInput input)
    {
        Require(input != null, "Input is required.");
        RequireCommon(input!.CompanyId, input.DocDate, input.SourceRefId);
        Require(input.DocType is AccountingDocTypes.OR or AccountingDocTypes.CF, "Cash book DocType must be 'OR' or 'CF'.");
        Require(!string.IsNullOrWhiteSpace(input.BankGlCode), "BankGlCode is required.");
        var total = ValidateExpenseLines(input.Lines);

        var isReceipt = input.DocType == AccountingDocTypes.OR;
        var b = new LineBuilder();
        if (isReceipt) b.Add(input.BankGlCode, total, 0m, input.Description);
        foreach (var l in input.Lines) AddExpense(b, l, !isReceipt, input.Description);
        if (!isReceipt) b.Add(input.BankGlCode, 0m, total, input.Description);

        return new JournalDraft(input.CompanyId, input.DocType, input.DocDate.Date, input.Description ?? "",
            "CashBook", input.SourceRefId, b.Lines, CreatedBy: input.CreatedBy);
    }

    private static decimal ValidateSubLedger(SubLedgerDocPostingInput input, string docType, out decimal linesTotal)
    {
        Require(input != null, "Input is required.");
        RequireCommon(input!.CompanyId, input.DocDate, input.SourceRefId);
        Require(input.DocType == docType, $"DocType must be '{docType}'.");
        Require(input.PartyCompanyId > 0, "PartyCompanyId is required.");
        Require(!string.IsNullOrWhiteSpace(input.ControlGlCode), "ControlGlCode is required.");
        Require(input.TaxTotal >= 0m && IsTwoDp(input.TaxTotal), "TaxTotal must be non-negative with at most 2 decimal places.");
        if (input.TaxTotal > 0m) Require(!string.IsNullOrWhiteSpace(input.TaxGlCode), "TaxGlCode is required when TaxTotal > 0.");
        linesTotal = ValidateExpenseLines(input.Lines);
        return R(linesTotal + input.TaxTotal);
    }

    public static JournalDraft BuildArInvoice(SubLedgerDocPostingInput input)
    {
        var grand = ValidateSubLedger(input, AccountingDocTypes.IV, out _);
        var b = new LineBuilder();
        b.Add(input.ControlGlCode, grand, 0m, input.Description, party: input.PartyCompanyId);
        foreach (var l in input.Lines)
            b.Add(l.GlCode, 0m, l.Amount, string.IsNullOrWhiteSpace(l.Description) ? input.Description : l.Description,
                l.ProjectCode, l.VehiclePlate, input.PartyCompanyId, l.TaxCode, l.TaxAmount);
        if (input.TaxTotal > 0m) b.Add(input.TaxGlCode!, 0m, input.TaxTotal, input.Description, party: input.PartyCompanyId);

        return new JournalDraft(input.CompanyId, AccountingDocTypes.IV, input.DocDate.Date, input.Description ?? "",
            "AR", input.SourceRefId, b.Lines, CreatedBy: input.CreatedBy);
    }

    public static JournalDraft BuildApBill(SubLedgerDocPostingInput input)
    {
        var grand = ValidateSubLedger(input, AccountingDocTypes.PI, out _);
        var b = new LineBuilder();
        foreach (var l in input.Lines)
            b.Add(l.GlCode, l.Amount, 0m, string.IsNullOrWhiteSpace(l.Description) ? input.Description : l.Description,
                l.ProjectCode, l.VehiclePlate, input.PartyCompanyId, l.TaxCode, l.TaxAmount);
        if (input.TaxTotal > 0m) b.Add(input.TaxGlCode!, input.TaxTotal, 0m, input.Description, party: input.PartyCompanyId);
        b.Add(input.ControlGlCode, 0m, grand, input.Description, party: input.PartyCompanyId);

        return new JournalDraft(input.CompanyId, AccountingDocTypes.PI, input.DocDate.Date, input.Description ?? "",
            "AP", input.SourceRefId, b.Lines, CreatedBy: input.CreatedBy);
    }

    public static JournalDraft BuildPayrollRunJournal(PayrollRunPostingInput input)
    {
        Require(input != null, "Input is required.");
        RequireCommon(input!.CompanyId, input.DocDate, input.SourceRefId);
        Require(input.GlMap != null, "GlMap is required.");

        var amounts = new[] { input.GrossSalary, input.EpfEmployee, input.EpfEmployer, input.SocsoEmployee, input.SocsoEmployer,
            input.EisEmployee, input.EisEmployer, input.HrdfEmployer, input.Pcb, input.NetPay, input.OtherDeductions };
        Require(amounts.All(a => a >= 0m), "Payroll amounts cannot be negative.");

        var b = new LineBuilder();
        void Line(string key, decimal amount, bool debit)
        {
            amount = R(amount);
            if (amount == 0m) return;
            if (!input.GlMap!.TryGetValue(key, out var gl) || string.IsNullOrWhiteSpace(gl))
                throw new ArgumentException($"GL mapping '{key}' is missing for company {input.CompanyId}.");
            b.Add(gl, debit ? amount : 0m, debit ? 0m : amount, input.Description, input.ProjectCode);
        }

        Line(AccountingGlMappingKeys.PayrollSalaryExp, input.GrossSalary, true);
        Line(AccountingGlMappingKeys.PayrollEpfErExp, input.EpfEmployer, true);
        Line(AccountingGlMappingKeys.PayrollSocsoErExp, input.SocsoEmployer, true);
        Line(AccountingGlMappingKeys.PayrollEisErExp, input.EisEmployer, true);
        Line(AccountingGlMappingKeys.PayrollHrdfErExp, input.HrdfEmployer, true);

        Line(AccountingGlMappingKeys.PayrollNetPayable, input.NetPay, false);
        Line(AccountingGlMappingKeys.PayrollEpfPayable, input.EpfEmployee + input.EpfEmployer, false);
        Line(AccountingGlMappingKeys.PayrollSocsoPayable, input.SocsoEmployee + input.SocsoEmployer, false);
        Line(AccountingGlMappingKeys.PayrollEisPayable, input.EisEmployee + input.EisEmployer, false);
        Line(AccountingGlMappingKeys.PayrollHrdfPayable, input.HrdfEmployer, false);
        Line(AccountingGlMappingKeys.PayrollPcbPayable, input.Pcb, false);

        if (R(input.OtherDeductions) > 0m)
        {
            if (string.IsNullOrWhiteSpace(input.OtherDeductionsGlCode))
                throw new ArgumentException("OtherDeductionsGlCode is required when OtherDeductions > 0.");
            b.Add(input.OtherDeductionsGlCode, 0m, input.OtherDeductions, input.Description, input.ProjectCode);
        }

        var draft = new JournalDraft(input.CompanyId, AccountingDocTypes.JV, input.DocDate.Date, input.Description ?? "",
            "Payroll", input.SourceRefId, b.Lines, CreatedBy: input.CreatedBy);
        var v = ValidateJournal(draft);
        if (!v.IsValid)
            throw new InvalidOperationException("Payroll journal is invalid: " + string.Join("; ", v.Errors));
        return draft;
    }

    public static JournalDraft BuildReversalDraft(JournalEntryRecord original, IReadOnlyList<JournalLineRecord> lines,
        DateTime reversalDate, string reason, string? createdBy = null)
    {
        Require(original != null, "Original journal is required.");
        Require(lines != null && lines.Count > 0, "Original journal has no lines.");
        Require(reversalDate != default, "Reversal date is required.");

        var rev = lines!.OrderBy(l => l.LineSeq).Select((l, i) => new JournalLineInput(i + 1, l.GlCode, l.Credit, l.Debit,
            l.ProjectCode, l.PartyCompanyId, l.VehiclePlate, l.Description, l.TaxCode, l.TaxAmount)).ToList();

        return new JournalDraft(original!.CompanyId, original.DocType, reversalDate.Date,
            $"Reversal of {original.DocNo}: {reason}", "Reversal", $"rev:{original.JournalId}", rev,
            ReversalOfId: original.JournalId, CreatedBy: createdBy);
    }
}

// ============================================================================
// Persistence service
// ============================================================================
public sealed class AccountingPostingService(PostgreSqlService db)
{
    public static string GetNextDocNo(IDbConnection conn, IDbTransaction trx, long companyId, string docType) =>
        conn.ExecuteScalar<string>("SELECT public.next_accounting_doc_no(@CompanyId, @DocType);",
            new { CompanyId = companyId, DocType = docType }, trx) ?? throw new InvalidOperationException("Doc number allocation failed.");

    private static void ThrowIfInvalid(JournalValidationResult v)
    {
        if (!v.IsValid) throw new InvalidOperationException("Journal validation failed: " + string.Join("; ", v.Errors));
    }

    public PostJournalResult SaveDraft(JournalDraft draft, bool asShadow = false)
    {
        var v = AccountingPostingEngine.ValidateJournal(draft);
        ThrowIfInvalid(v);
        PostJournalResult? result = null;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var docNo = string.IsNullOrWhiteSpace(draft.DocNo) ? GetNextDocNo(conn, trx, draft.CompanyId, draft.DocType) : draft.DocNo!;
            var status = asShadow ? AccountingStatuses.Shadow : AccountingStatuses.Draft;
            var id = InsertEntry(conn, trx, draft, docNo, status);
            InsertLines(conn, trx, id, draft);
            result = new PostJournalResult(id, draft.CompanyId, draft.DocType, docNo, status, v.TotalDebit, v.TotalCredit);
        });
        return result!;
    }

    public PostJournalResult PostJournal(JournalDraft draft, string postedBy)
    {
        var v = AccountingPostingEngine.ValidateJournal(draft);
        ThrowIfInvalid(v);
        PostJournalResult? result = null;
        db.ExecuteInTransaction((conn, trx) =>
        {
            AccountingPeriodService.EnsureNotLocked(conn, trx, draft.CompanyId, draft.DocDate);
            var docNo = string.IsNullOrWhiteSpace(draft.DocNo) ? GetNextDocNo(conn, trx, draft.CompanyId, draft.DocType) : draft.DocNo!;
            var id = InsertEntry(conn, trx, draft, docNo, AccountingStatuses.Draft);
            InsertLines(conn, trx, id, draft);
            MarkPosted(conn, trx, id, postedBy);
            result = new PostJournalResult(id, draft.CompanyId, draft.DocType, docNo, AccountingStatuses.Posted, v.TotalDebit, v.TotalCredit);
        });
        return result!;
    }

    public PostJournalResult PromoteDraftToPosted(long journalId, string postedBy)
    {
        PostJournalResult? result = null;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var (header, lines) = Load(conn, trx, journalId);
            if (header.Status is not (AccountingStatuses.Draft or AccountingStatuses.Reviewed))
                throw new InvalidOperationException($"Journal {header.DocNo} is '{header.Status}'; only Draft or Reviewed can be posted.");

            var draft = ToDraft(header, lines);
            var v = AccountingPostingEngine.ValidateJournal(draft);
            ThrowIfInvalid(v);
            AccountingPeriodService.EnsureNotLocked(conn, trx, header.CompanyId, header.DocDate);
            MarkPosted(conn, trx, journalId, postedBy);
            result = new PostJournalResult(journalId, header.CompanyId, header.DocType, header.DocNo, AccountingStatuses.Posted, v.TotalDebit, v.TotalCredit);
        });
        return result!;
    }

    public PostJournalResult ReversePostedJournal(long journalId, DateTime reversalDate, string reason, string actor)
    {
        PostJournalResult? result = null;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var (header, lines) = Load(conn, trx, journalId);
            if (header.Status != AccountingStatuses.Posted)
                throw new InvalidOperationException($"Journal {header.DocNo} is '{header.Status}'; only Posted journals can be reversed.");
            AccountingPeriodService.EnsureNotLocked(conn, trx, header.CompanyId, reversalDate);

            var draft = AccountingPostingEngine.BuildReversalDraft(header, lines, reversalDate, reason, actor);
            var v = AccountingPostingEngine.ValidateJournal(draft);
            ThrowIfInvalid(v);

            var docNo = GetNextDocNo(conn, trx, draft.CompanyId, draft.DocType);
            var revId = InsertEntry(conn, trx, draft, docNo, AccountingStatuses.Draft);
            InsertLines(conn, trx, revId, draft);
            MarkPosted(conn, trx, revId, actor);
            conn.Execute("UPDATE public.journal_entries SET status = 'Reversed' WHERE journal_id = @Id", new { Id = journalId }, trx);
            result = new PostJournalResult(revId, draft.CompanyId, draft.DocType, docNo, AccountingStatuses.Posted, v.TotalDebit, v.TotalCredit);
        });
        return result!;
    }

    // ---------------------------------------------------------------- SQL helpers
    private static long InsertEntry(IDbConnection conn, IDbTransaction trx, JournalDraft d, string docNo, string status) =>
        conn.ExecuteScalar<long>(@"INSERT INTO public.journal_entries
            (company_id, doc_type, doc_no, doc_date, description, status, reversal_of_id, source_module, source_ref_id,
             erp_source_table, erp_dockey, created_by)
            VALUES (@CompanyId, @DocType, @DocNo, @DocDate, @Description, @Status, @ReversalOfId, @SourceModule, @SourceRefId,
             @ErpSourceTable, @ErpDocKey, @CreatedBy)
            RETURNING journal_id;",
            new
            {
                d.CompanyId, d.DocType, DocNo = docNo, DocDate = d.DocDate.Date, Description = d.Description ?? "", Status = status,
                d.ReversalOfId, d.SourceModule, SourceRefId = d.SourceRefId ?? "", d.ErpSourceTable, ErpDocKey = d.ErpDocKey, d.CreatedBy
            }, trx);

    private static void InsertLines(IDbConnection conn, IDbTransaction trx, long journalId, JournalDraft d)
    {
        foreach (var l in d.Lines)
        {
            conn.Execute(@"INSERT INTO public.journal_lines
                (journal_id, line_seq, company_id, gl_code, project_code, party_company_id, vehicle_plate, description,
                 debit, credit, tax_code, tax_amount, erp_dtlkey)
                VALUES (@JournalId, @LineSeq, @CompanyId, @GlCode, @ProjectCode, @PartyCompanyId, @VehiclePlate, @Description,
                 @Debit, @Credit, @TaxCode, @TaxAmount, @ErpDtlKey);",
                new
                {
                    JournalId = journalId, l.LineSeq, d.CompanyId, l.GlCode, ProjectCode = l.ProjectCode ?? "", l.PartyCompanyId,
                    VehiclePlate = l.VehiclePlate ?? "", Description = l.Description ?? "", l.Debit, l.Credit, l.TaxCode, l.TaxAmount, l.ErpDtlKey
                }, trx);
        }
    }

    private static void MarkPosted(IDbConnection conn, IDbTransaction trx, long journalId, string postedBy) =>
        conn.Execute(@"UPDATE public.journal_entries SET status = 'Posted', posted_by = @PostedBy, posted_at = CURRENT_TIMESTAMP
            WHERE journal_id = @Id", new { Id = journalId, PostedBy = postedBy }, trx);

    private static (JournalEntryRecord Header, IReadOnlyList<JournalLineRecord> Lines) Load(IDbConnection conn, IDbTransaction trx, long journalId)
    {
        var header = conn.QueryFirstOrDefault<JournalEntryRecord>(@"SELECT journal_id AS JournalId, company_id AS CompanyId,
            doc_type AS DocType, doc_no AS DocNo, doc_date AS DocDate, description AS Description, status AS Status,
            reversal_of_id AS ReversalOfId, source_module AS SourceModule, source_ref_id AS SourceRefId,
            erp_source_table AS ErpSourceTable, erp_dockey AS ErpDocKey, created_by AS CreatedBy, posted_by AS PostedBy,
            posted_at AS PostedAt, created_at AS CreatedAt
            FROM public.journal_entries WHERE journal_id = @Id FOR UPDATE", new { Id = journalId }, trx)
            ?? throw new InvalidOperationException($"Journal {journalId} not found.");

        var lines = conn.Query<JournalLineRecord>(@"SELECT line_id AS LineId, journal_id AS JournalId, line_seq AS LineSeq,
            company_id AS CompanyId, gl_code AS GlCode, project_code AS ProjectCode, party_company_id AS PartyCompanyId,
            vehicle_plate AS VehiclePlate, description AS Description, debit AS Debit, credit AS Credit, tax_code AS TaxCode,
            tax_amount AS TaxAmount, is_reconciled AS IsReconciled, reconciled_date AS ReconciledDate, erp_dtlkey AS ErpDtlKey
            FROM public.journal_lines WHERE journal_id = @Id ORDER BY line_seq", new { Id = journalId }, trx).ToList();
        return (header, lines);
    }

    private static JournalDraft ToDraft(JournalEntryRecord h, IReadOnlyList<JournalLineRecord> lines) =>
        new(h.CompanyId, h.DocType, h.DocDate, h.Description, h.SourceModule, h.SourceRefId,
            lines.Select(l => new JournalLineInput(l.LineSeq, l.GlCode, l.Debit, l.Credit, l.ProjectCode, l.PartyCompanyId,
                l.VehiclePlate, l.Description, l.TaxCode, l.TaxAmount, l.ErpDtlKey)).ToList(),
            h.DocNo, h.Status, h.ReversalOfId, h.ErpSourceTable, h.ErpDocKey, h.CreatedBy);
}
