namespace SKSB_App.Core.Integration.Payroll;

using Dapper;
using SKSB_App.Core.Integration.Database;
using System.Data;
using System.Text.Json;

public static class PayrollRunStatuses
{
    public const string PendingReview = "Pending Review";
    /// <summary>Legacy; read-compatible alias of <see cref="PendingReview"/>.</summary>
    public const string Shadow = "Shadow";
    /// <summary>Legacy; read-compatible alias of <see cref="PendingReview"/>.</summary>
    public const string Draft = "Draft";
    public const string Approved = "Approved";
    public const string Finalized = "Finalized";
    public const string Voided = "Voided";

    public static bool IsPendingReview(string? status) =>
        (status ?? "").Trim().ToLowerInvariant() is "pending review" or "shadow" or "draft";
}

public sealed record PayrollRunRecord(long RunId, string Company, int PayYear, int PayMonth, string RunType, DateTime PeriodStart, DateTime PeriodEnd,
    string RunStatus, bool IsShadowRun, bool IsLocked, bool StatutoryExportLocked, int Headcount,
    decimal TotalGross, decimal TotalDeductions, decimal TotalNet, decimal TotalEpfEmp, decimal TotalEpfEmpr,
    decimal TotalSocsoEmp, decimal TotalSocsoEmpr, decimal TotalEisEmp, decimal TotalEisEmpr, decimal TotalHrdf, decimal TotalPcb,
    string Remarks, string CreatedBy, DateTime? CreatedAt, string? FinalizedBy, DateTime? FinalizedAt,
    string? VoidedBy, DateTime? VoidedAt, string? VoidReason, long? ReplacesRunId);

public sealed record PayrollRunBlockingIssue(long? StaffId, string StaffName, string Issue);

public sealed record PayrollLifecycleResult(long RunId, string PreviousStatus, string NewStatus, bool IsLocked, string Actor, DateTime TimestampUtc);

/// <summary>Payroll run lifecycle: Pending Review -> Approved -> Finalized -> Voided, with append-only audit trail.</summary>
public sealed class PayrollRunLifecycleService(PostgreSqlService db)
{
    private sealed class RunRow
    {
        public long RunId { get; set; }
        public string Company { get; set; } = "";
        public int PayYear { get; set; }
        public int PayMonth { get; set; }
        public string RunType { get; set; } = "";
        public DateTime PeriodStart { get; set; }
        public DateTime PeriodEnd { get; set; }
        public string RunStatus { get; set; } = "";
        public bool IsShadowRun { get; set; }
        public bool IsLocked { get; set; }
        public bool StatutoryExportLocked { get; set; }
        public int Headcount { get; set; }
        public decimal TotalGross { get; set; }
        public decimal TotalDeductions { get; set; }
        public decimal TotalNet { get; set; }
        public decimal TotalEpfEmp { get; set; }
        public decimal TotalEpfEmpr { get; set; }
        public decimal TotalSocsoEmp { get; set; }
        public decimal TotalSocsoEmpr { get; set; }
        public decimal TotalEisEmp { get; set; }
        public decimal TotalEisEmpr { get; set; }
        public decimal TotalHrdf { get; set; }
        public decimal TotalPcb { get; set; }
        public string Remarks { get; set; } = "";
        public string CreatedBy { get; set; } = "";
        public DateTime? CreatedAt { get; set; }
        public string? FinalizedBy { get; set; }
        public DateTime? FinalizedAt { get; set; }
        public string? VoidedBy { get; set; }
        public DateTime? VoidedAt { get; set; }
        public string? VoidReason { get; set; }
        public long? ReplacesRunId { get; set; }

        public PayrollRunRecord ToRecord() => new(RunId, Company, PayYear, PayMonth, RunType, PeriodStart, PeriodEnd, RunStatus, IsShadowRun, IsLocked,
            StatutoryExportLocked, Headcount, TotalGross, TotalDeductions, TotalNet, TotalEpfEmp, TotalEpfEmpr, TotalSocsoEmp, TotalSocsoEmpr,
            TotalEisEmp, TotalEisEmpr, TotalHrdf, TotalPcb, Remarks, CreatedBy, CreatedAt, FinalizedBy, FinalizedAt, VoidedBy, VoidedAt, VoidReason, ReplacesRunId);
    }

    private sealed class ItemRow
    {
        public long StaffId { get; set; }
        public string? StaffName { get; set; }
        public decimal NetPay { get; set; }
        public string ReviewStatus { get; set; } = "";
        public string? CalcNotes { get; set; }
    }

    // =========================================================================
    // Feature detection
    // =========================================================================
    private bool HasColumn(string table, string column) =>
        db.Query<int>(@"SELECT COUNT(*)::int FROM information_schema.columns WHERE table_schema = current_schema() AND table_name = @Table AND column_name = @Col",
            new { Table = table, Col = column }).FirstOrDefault() > 0;

    private bool HasTable(string table) =>
        db.Query<int>(@"SELECT COUNT(*)::int FROM information_schema.tables WHERE table_schema = current_schema() AND table_name = @Table",
            new { Table = table }).FirstOrDefault() > 0;

    private static bool HasColumn(IDbConnection conn, IDbTransaction trx, string table, string column) =>
        conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM information_schema.columns WHERE table_schema = current_schema() AND table_name = @Table AND column_name = @Col",
            new { Table = table, Col = column }, trx) > 0;

    private static bool HasTable(IDbConnection conn, IDbTransaction trx, string table) =>
        conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM information_schema.tables WHERE table_schema = current_schema() AND table_name = @Table",
            new { Table = table }, trx) > 0;

    public void EnsureLifecycleSchema()
    {
        bool gated = false;
        db.ExecuteInTransaction((conn, trx) =>
        {
            gated = ServerDispatcher.IsSchemaAtVersion(conn, trx, ServerDispatcher.PayrollLifecycleSchemaKey, ServerDispatcher.PayrollLifecycleSchemaVersion);
        });
        if (gated) return;

        bool allOk = true;
        bool ok = HasTable("payroll_run_audit_log");
        foreach (var col in new[] { "run_status", "is_locked", "voided_by", "voided_at", "void_reason", "replaces_run_id" })
            ok = ok && HasColumn("payroll_runs", col);
        if (!ok)
        {
            // Idempotent upgrade on the active schema (current_schema()); non-owner roles fall through to the error below.
            try
            {
                db.ExecuteInTransaction((conn, trx) =>
                {
                    conn.Execute(@"ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS run_status VARCHAR(20) NOT NULL DEFAULT 'Pending Review';
                        ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS is_locked BOOLEAN NOT NULL DEFAULT FALSE;
                        ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS finalized_by VARCHAR(120) NULL;
                        ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS finalized_at TIMESTAMP NULL;
                        ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS voided_by VARCHAR(120) NULL;
                        ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS voided_at TIMESTAMP NULL;
                        ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS void_reason TEXT NULL;
                        ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS replaces_run_id BIGINT NULL;
                        ALTER TABLE payroll_runs ADD COLUMN IF NOT EXISTS statutory_export_locked BOOLEAN NOT NULL DEFAULT FALSE;
                        DROP INDEX IF EXISTS uq_payroll_runs_period;
                        CREATE UNIQUE INDEX IF NOT EXISTS uq_payroll_runs_one_finalized_per_period
                            ON payroll_runs (company, pay_year, pay_month) WHERE run_status = 'Finalized';
                        CREATE TABLE IF NOT EXISTS payroll_run_audit_log (
                            audit_id BIGSERIAL PRIMARY KEY,
                            run_id BIGINT NOT NULL,
                            action VARCHAR(30) NOT NULL,
                            actor VARCHAR(120) NOT NULL DEFAULT '',
                            reason TEXT NOT NULL DEFAULT '',
                            snapshot_totals JSONB NULL,
                            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                        );", transaction: trx);
                });
            }
            catch { allOk = false; /* non-owner role or missing base table; re-check below */ }

            ok = HasTable("payroll_run_audit_log");
            foreach (var col in new[] { "run_status", "is_locked", "voided_by", "voided_at", "void_reason", "replaces_run_id" })
                ok = ok && HasColumn("payroll_runs", col);
        }
        if (!ok)
            throw new InvalidOperationException("Payroll lifecycle schema migration has not been applied yet. Please run Core/Integration/Database/Schema/payroll_schema.sql.");
        try { db.ExecuteInTransaction((conn, trx) => { if (!EnsurePendingReviewConstraint(conn, trx)) allOk = false; }); }
        catch { allOk = false; /* best-effort upgrade */ }
        try { db.ExecuteInTransaction((conn, trx) => EnsureSettledPayrollColumn(conn, trx)); }
        catch { allOk = false; /* best-effort upgrade */ }
        // Record the version only when every DDL step succeeded; otherwise the next call retries.
        if (allOk)
        {
            try
            {
                db.ExecuteInTransaction((conn, trx) =>
                    ServerDispatcher.RecordSchemaVersion(conn, trx, ServerDispatcher.PayrollLifecycleSchemaKey, ServerDispatcher.PayrollLifecycleSchemaVersion));
            }
            catch { /* non-owner role cannot create schema_versions; retry next call */ }
        }
    }

    /// <summary>Idempotently upgrades the run_status CHECK constraint/default to include 'Pending Review' and backfills legacy rows.</summary>
    /// <returns>true when the constraint is current or was upgraded; false when the DDL failed (caller must not record the schema version).</returns>
    internal static bool EnsurePendingReviewConstraint(IDbConnection conn, IDbTransaction? trx = null)
    {
        try
        {
            bool needs = conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM pg_constraint
                WHERE conrelid = to_regclass('payroll_runs') AND conname = 'ck_payroll_runs_run_status'
                  AND pg_get_constraintdef(oid) NOT LIKE '%Pending Review%'", transaction: trx) > 0;
            if (!needs) return true;
            conn.Execute("ALTER TABLE payroll_runs DROP CONSTRAINT ck_payroll_runs_run_status", transaction: trx);
            conn.Execute(@"ALTER TABLE payroll_runs ADD CONSTRAINT ck_payroll_runs_run_status
                CHECK (run_status IN ('Pending Review', 'Shadow', 'Draft', 'Approved', 'Finalized', 'Voided'))", transaction: trx);
            conn.Execute("ALTER TABLE payroll_runs ALTER COLUMN run_status SET DEFAULT 'Pending Review'", transaction: trx);
            conn.Execute("UPDATE payroll_runs SET run_status = 'Pending Review' WHERE run_status IN ('Shadow', 'Draft')", transaction: trx);
            return true;
        }
        catch { /* read-only or non-owner role; skip */ return false; }
    }

    // =========================================================================
    // Queries
    // =========================================================================
    private static string BuildRunSelect(Func<string, bool> hasCol)
    {
        string runStatus = hasCol("run_status")
            ? "CASE WHEN run_status IN ('Shadow', 'Draft') OR run_status IS NULL THEN 'Pending Review' ELSE run_status END"
            : "CASE WHEN status = 'Finalized' THEN 'Finalized' WHEN status = 'Void' THEN 'Voided' WHEN status = 'Verified' THEN 'Approved' ELSE 'Pending Review' END";
        string isLocked = hasCol("is_locked") ? "COALESCE(is_locked, FALSE)" : "(status IN ('Finalized', 'Void'))";
        string exportLocked = hasCol("statutory_export_locked") ? "COALESCE(statutory_export_locked, FALSE)" : "FALSE";
        string hrdf = hasCol("total_hrdf") ? "COALESCE(total_hrdf, 0)" : "0::numeric";
        string voidedBy = hasCol("voided_by") ? "voided_by" : "NULL::text";
        string voidedAt = hasCol("voided_at") ? "voided_at" : "NULL::timestamptz";
        string voidReason = hasCol("void_reason") ? "void_reason" : "NULL::text";
        string replaces = hasCol("replaces_run_id") ? "replaces_run_id" : "NULL::bigint";
        string finBy = hasCol("finalized_by") ? "finalized_by" : "NULL::text";
        string finAt = hasCol("finalized_at") ? "finalized_at" : "NULL::timestamptz";

        return $@"SELECT run_id, COALESCE(company, '') AS company, pay_year::int AS pay_year, pay_month::int AS pay_month, COALESCE(run_type, '') AS run_type,
                period_start::timestamp AS period_start, period_end::timestamp AS period_end,
                {runStatus} AS run_status, COALESCE(is_shadow_run, FALSE) AS is_shadow_run, {isLocked} AS is_locked, {exportLocked} AS statutory_export_locked,
                COALESCE(headcount, 0)::int AS headcount, COALESCE(total_gross, 0) AS total_gross, COALESCE(total_deductions, 0) AS total_deductions, COALESCE(total_net, 0) AS total_net,
                COALESCE(total_epf_emp, 0) AS total_epf_emp, COALESCE(total_epf_empr, 0) AS total_epf_empr,
                COALESCE(total_socso_emp, 0) AS total_socso_emp, COALESCE(total_socso_empr, 0) AS total_socso_empr,
                COALESCE(total_eis_emp, 0) AS total_eis_emp, COALESCE(total_eis_empr, 0) AS total_eis_empr,
                {hrdf} AS total_hrdf, COALESCE(total_pcb, 0) AS total_pcb,
                COALESCE(remarks, '') AS remarks, COALESCE(created_by, '') AS created_by, created_at::timestamp AS created_at,
                {finBy} AS finalized_by, {finAt}::timestamp AS finalized_at, {voidedBy} AS voided_by, {voidedAt}::timestamp AS voided_at,
                {voidReason} AS void_reason, {replaces} AS replaces_run_id
            FROM payroll_runs";
    }

    public PayrollRunRecord? GetRun(long runId)
    {
        var cols = new Dictionary<string, bool>();
        bool Has(string c) => cols.TryGetValue(c, out var v) ? v : cols[c] = HasColumn("payroll_runs", c);
        var sql = BuildRunSelect(Has) + " WHERE run_id = @RunId";
        return db.Query<RunRow>(sql, new { RunId = runId }).FirstOrDefault()?.ToRecord();
    }

    public IReadOnlyList<PayrollRunRecord> ListRuns(string? company = null, int? payYear = null, int? payMonth = null, int limit = 50)
    {
        var cols = new Dictionary<string, bool>();
        bool Has(string c) => cols.TryGetValue(c, out var v) ? v : cols[c] = HasColumn("payroll_runs", c);
        var sql = BuildRunSelect(Has) + @" WHERE (@Company::text IS NULL OR company = @Company)
              AND (@PayYear::int IS NULL OR pay_year = @PayYear) AND (@PayMonth::int IS NULL OR pay_month = @PayMonth)
            ORDER BY pay_year DESC, pay_month DESC, run_id DESC LIMIT @Limit";
        var co = string.IsNullOrWhiteSpace(company) ? null : company;
        return db.Query<RunRow>(sql, new { Company = co, PayYear = payYear, PayMonth = payMonth, Limit = Math.Max(1, limit) })
            .Select(r => r.ToRecord()).ToList();
    }

    private static PayrollRunRecord? GetRunForUpdate(IDbConnection conn, IDbTransaction trx, long runId, bool forUpdate = true)
    {
        var cols = new Dictionary<string, bool>();
        bool Has(string c) => cols.TryGetValue(c, out var v) ? v : cols[c] = HasColumn(conn, trx, "payroll_runs", c);
        var sql = BuildRunSelect(Has) + " WHERE run_id = @RunId" + (forUpdate ? " FOR UPDATE" : "");
        return conn.Query<RunRow>(sql, new { RunId = runId }, trx).FirstOrDefault()?.ToRecord();
    }

    // =========================================================================
    // Validation
    // =========================================================================
    public IReadOnlyList<PayrollRunBlockingIssue> GetBlockingValidationIssues(long runId)
    {
        IReadOnlyList<PayrollRunBlockingIssue> result = Array.Empty<PayrollRunBlockingIssue>();
        db.ExecuteInTransaction((conn, trx) =>
        {
            var run = GetRunForUpdate(conn, trx, runId, forUpdate: false);
            if (run == null) throw new InvalidOperationException($"Payroll run #{runId} was not found.");
            result = ValidateNoUnapprovedBlockingErrors(conn, trx, run);
        });
        return result;
    }

    private static List<PayrollRunBlockingIssue> ValidateNoUnapprovedBlockingErrors(IDbConnection conn, IDbTransaction trx, PayrollRunRecord run)
    {
        var issues = new List<PayrollRunBlockingIssue>();
        var items = conn.Query<ItemRow>(@"SELECT i.staff_id, m.staff_name, COALESCE(i.net_pay, 0) AS net_pay, COALESCE(i.review_status, '') AS review_status, i.calc_notes::text AS calc_notes
            FROM payroll_items i LEFT JOIN staff_master m ON m.staff_id = i.staff_id
            WHERE i.run_id = @RunId ORDER BY i.staff_id", new { run.RunId }, trx).ToList();

        if (run.Headcount <= 0 || items.Count == 0)
            issues.Add(new PayrollRunBlockingIssue(null, "(Run)", "Payroll run has 0 employees / payslip items."));

        foreach (var it in items)
        {
            string name = string.IsNullOrWhiteSpace(it.StaffName) ? $"Staff #{it.StaffId}" : it.StaffName!;
            bool approved = string.Equals(it.ReviewStatus, "Approved", StringComparison.Ordinal);
            if (string.Equals(it.ReviewStatus, "Rejected", StringComparison.Ordinal))
                issues.Add(new PayrollRunBlockingIssue(it.StaffId, name, "Payslip item is marked Rejected."));
            if (it.NetPay < 0 && !approved)
                issues.Add(new PayrollRunBlockingIssue(it.StaffId, name, $"Negative net pay (RM {it.NetPay:0.00})."));
            if (!approved && !string.IsNullOrWhiteSpace(it.CalcNotes))
            {
                try
                {
                    using var doc = JsonDocument.Parse(it.CalcNotes);
                    JsonElement? notesArray = null;
                    if (doc.RootElement.ValueKind == JsonValueKind.Array)
                        notesArray = doc.RootElement;
                    else if (doc.RootElement.ValueKind == JsonValueKind.Object
                        && doc.RootElement.TryGetProperty("notes", out var notesEl)
                        && notesEl.ValueKind == JsonValueKind.Array)
                        notesArray = notesEl;
                    if (notesArray is { } notes)
                        foreach (var n in notes.EnumerateArray())
                            if (n.ValueKind == JsonValueKind.String && n.GetString() is { } s && s.StartsWith("ERROR:", StringComparison.OrdinalIgnoreCase))
                                issues.Add(new PayrollRunBlockingIssue(it.StaffId, name, s));
                }
                catch (JsonException) { /* non-JSON notes are not blocking */ }
            }
        }
        return issues;
    }

    // =========================================================================
    // Transitions
    // =========================================================================
    public PayrollLifecycleResult ApproveRun(long runId, string actor, string? reason = null)
    {
        if (string.IsNullOrWhiteSpace(actor)) throw new ArgumentException("Actor is required.", nameof(actor));
        EnsureLifecycleSchema();
        PayrollLifecycleResult? result = null;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var run = GetRunForUpdate(conn, trx, runId) ?? throw new InvalidOperationException($"Payroll run #{runId} was not found.");
            if (run.IsLocked || run.RunStatus is PayrollRunStatuses.Finalized or PayrollRunStatuses.Voided)
                throw new InvalidOperationException($"Run #{runId} is '{run.RunStatus}' and locked; it cannot be approved.");
            if (!PayrollRunStatuses.IsPendingReview(run.RunStatus))
                throw new InvalidOperationException($"Run #{runId} is currently '{run.RunStatus}'; only Pending Review runs can be approved.");

            conn.Execute(@"UPDATE payroll_runs SET run_status = 'Approved', status = 'Verified', updated_at = CURRENT_TIMESTAMP WHERE run_id = @RunId", new { RunId = runId }, trx);
            InsertAudit(conn, trx, runId, "APPROVE", actor, reason?.Trim() ?? "", BuildSnapshotTotalsJson(run, PayrollRunStatuses.Approved));
            result = new PayrollLifecycleResult(runId, run.RunStatus, PayrollRunStatuses.Approved, false, actor, DateTime.UtcNow);
        });
        return result!;
    }

    public PayrollLifecycleResult FinalizeRun(long runId, string actor, string? reason = null)
    {
        if (string.IsNullOrWhiteSpace(actor)) throw new ArgumentException("Actor is required.", nameof(actor));
        EnsureLifecycleSchema();
        PayrollLifecycleResult? result = null;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var run = GetRunForUpdate(conn, trx, runId) ?? throw new InvalidOperationException($"Payroll run #{runId} was not found.");
            if (run.IsLocked || run.RunStatus is PayrollRunStatuses.Finalized or PayrollRunStatuses.Voided)
                throw new InvalidOperationException($"Run #{runId} is '{run.RunStatus}' and locked; it cannot be finalized.");
            if (run.RunStatus != PayrollRunStatuses.Approved)
                throw new InvalidOperationException($"Run #{runId} is currently '{run.RunStatus}'. Approve the run before finalizing.");

            var issues = ValidateNoUnapprovedBlockingErrors(conn, trx, run);
            if (issues.Count > 0)
                throw new InvalidOperationException($"Run #{runId} has {issues.Count} blocking issue(s):\n" +
                    string.Join("\n", issues.Take(15).Select(i => $"- {i.StaffName}: {i.Issue}")));

            var existingId = conn.Query<long?>(@"SELECT run_id FROM payroll_runs WHERE company = @Company AND pay_year = @PayYear AND pay_month = @PayMonth
                AND run_status = 'Finalized' AND run_id <> @RunId LIMIT 1 FOR UPDATE", new { run.Company, run.PayYear, run.PayMonth, RunId = runId }, trx).FirstOrDefault();
            if (existingId.HasValue)
                throw new InvalidOperationException($"Cannot finalize run #{runId}: finalized run #{existingId.Value} already exists for {run.Company} {run.PayYear:0000}-{run.PayMonth:00}. Void the existing finalized run first.");

            conn.Execute(@"UPDATE payroll_runs SET run_status = 'Finalized', status = 'Finalized', is_shadow_run = FALSE, is_locked = TRUE,
                finalized_by = @Actor, finalized_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP WHERE run_id = @RunId", new { RunId = runId, Actor = actor }, trx);
            InsertAudit(conn, trx, runId, "FINALIZE", actor, reason?.Trim() ?? "", BuildSnapshotTotalsJson(run, PayrollRunStatuses.Finalized));
            GenerateCashOutObligations(conn, trx, run, actor);
            MarkStaffClaimsFinalized(conn, trx, run);
            result = new PayrollLifecycleResult(runId, run.RunStatus, PayrollRunStatuses.Finalized, true, actor, DateTime.UtcNow);
        });
        return result!;
    }

    public PayrollLifecycleResult VoidRun(long runId, string actor, string reason, bool adminOverride = false)
    {
        if (string.IsNullOrWhiteSpace(actor)) throw new ArgumentException("Actor is required.", nameof(actor));
        if (string.IsNullOrWhiteSpace(reason)) throw new ArgumentException("A void reason is required.", nameof(reason));
        EnsureLifecycleSchema();
        PayrollLifecycleResult? result = null;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var run = GetRunForUpdate(conn, trx, runId) ?? throw new InvalidOperationException($"Payroll run #{runId} was not found.");
            if (run.RunStatus == PayrollRunStatuses.Voided)
                throw new InvalidOperationException($"Run #{runId} is already voided.");

            bool exportLocked = IsStatutoryExportLocked(conn, trx, run);
            if (exportLocked && !adminOverride)
                throw new InvalidOperationException($"Cannot void run #{runId}: downstream statutory export is locked. An administrator override is required.");

            if (HasTable(conn, trx, "claims_master") && HasColumn(conn, trx, "claims_master", "payroll_run_id"))
            {
                int paidCount = conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM claims_master
                    WHERE payroll_run_id = @RunId AND (status = 'Paid' OR erp_dtlkey IS NOT NULL)", new { RunId = runId }, trx);
                if (paidCount > 0 && !adminOverride)
                    throw new InvalidOperationException($"Cannot void run #{runId}: {paidCount} payout row(s) in Claim Manager (Cash Out) are already marked Paid. Revert/adjust them or use an administrator override.");
                conn.Execute(@"UPDATE claims_master
                    SET status = 'Rejected', review_status = 'Rejected', is_approved = FALSE,
                        review_reason = @VoidNote, updated_at = CURRENT_TIMESTAMP
                    WHERE payroll_run_id = @RunId AND status <> 'Paid'",
                    new { RunId = runId, VoidNote = $"Voided Payroll Run #{runId}: {reason.Trim()}" }, trx);

                // Release Staff Claims consumed by this run (never Rejected) so they carry forward into the next run.
                EnsureSettledPayrollColumn(conn, trx);
                if (HasColumn(conn, trx, "claims_master", "settled_payroll_run_id"))
                    conn.Execute(@"UPDATE claims_master
                        SET settled_payroll_run_id = NULL,
                            status = CASE WHEN COALESCE(is_approved, FALSE) = TRUE THEN 'Unpaid' ELSE 'Pending_Approval' END,
                            payout_date = CASE WHEN pv_no LIKE 'PAY-%' THEN NULL ELSE payout_date END,
                            pv_no = CASE WHEN pv_no LIKE 'PAY-%' THEN '' ELSE pv_no END,
                            remarks = BTRIM(REGEXP_REPLACE(COALESCE(remarks, ''), '\s*\[(Settled in )?Payroll Run #[0-9]+[^\]]*\]', '', 'g')),
                            updated_at = CURRENT_TIMESTAMP
                        WHERE payroll_run_id IS NULL
                          AND (
                              settled_payroll_run_id = @RunId
                              OR (settled_payroll_run_id IS NULL AND claim_id IN (
                                  SELECT NULLIF(SUBSTRING(pil.source_ref FROM 7), '')::bigint
                                  FROM payroll_item_lines pil
                                  JOIN payroll_items pi ON pi.item_id = pil.item_id
                                  WHERE pi.run_id = @RunId
                                    AND pil.source_ref ~ '^CLAIM:[0-9]+$'))
                          )", new { RunId = runId }, trx);
            }

            conn.Execute(@"UPDATE payroll_runs SET run_status = 'Voided', status = 'Void', is_locked = TRUE, voided_by = @Actor, voided_at = CURRENT_TIMESTAMP,
                void_reason = @Reason, updated_at = CURRENT_TIMESTAMP WHERE run_id = @RunId", new { RunId = runId, Actor = actor, Reason = reason.Trim() }, trx);
            InsertAudit(conn, trx, runId, exportLocked && adminOverride ? "VOID_ADMIN_OVERRIDE" : "VOID", actor, reason.Trim(), BuildSnapshotTotalsJson(run, PayrollRunStatuses.Voided));
            result = new PayrollLifecycleResult(runId, run.RunStatus, PayrollRunStatuses.Voided, true, actor, DateTime.UtcNow);
        });
        return result!;
    }

    // =========================================================================
    // Cash-out obligations (Claim Manager "Cash Out")
    // =========================================================================
    private sealed class PayoutItemRow
    {
        public long StaffId { get; set; }
        public decimal NetPay { get; set; }
        public string StaffName { get; set; } = "";
        public string? PayeeName { get; set; }
        public string? BankName { get; set; }
        public string? BankAccount { get; set; }
    }

    private const string SqlUpsertPayout = @"
INSERT INTO claims_master (receipt_date, due_date, project_id, staff_id, claim_type_code, resolved_gl_code, vendor_name, description, receipt_no,
    amount, tax_code, tax_amount, status, review_status, is_approved, reviewed_by, reviewed_at, approved_by, approved_date, submitted_via,
    direction, flow_type, paying_company, payroll_run_id, payroll_payout_key, payroll_pay_code, remarks)
VALUES (@ReceiptDate, @DueDate, '', @StaffId, @Gl, @Gl, @Vendor, @Description, @ReceiptNo,
    @Amount, '', 0, 'Unpaid', 'Approved', TRUE, @Actor, CURRENT_TIMESTAMP, @Actor, CURRENT_DATE, 'SKSB App',
    'Out', @FlowType, @Company, @RunId, @Key, NULL, @Remarks)
ON CONFLICT (payroll_payout_key) WHERE payroll_payout_key IS NOT NULL DO UPDATE SET
    amount = EXCLUDED.amount, description = EXCLUDED.description, vendor_name = EXCLUDED.vendor_name, due_date = EXCLUDED.due_date,
    paying_company = EXCLUDED.paying_company, status = 'Unpaid', review_status = 'Approved', is_approved = TRUE,
    remarks = EXCLUDED.remarks, updated_at = CURRENT_TIMESTAMP
WHERE claims_master.status <> 'Paid'";

    /// <summary>Idempotently adds claims_master.settled_payroll_run_id (Staff Claims consumed by a payroll run). Only issues DDL when missing.</summary>
    private static void EnsureSettledPayrollColumn(IDbConnection conn, IDbTransaction trx)
    {
        if (!HasTable(conn, trx, "claims_master") || HasColumn(conn, trx, "claims_master", "settled_payroll_run_id")) return;
        conn.Execute(@"ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS settled_payroll_run_id BIGINT NULL;
            CREATE INDEX IF NOT EXISTS ix_claims_master_settled_payroll_run_id
                ON claims_master (settled_payroll_run_id) WHERE settled_payroll_run_id IS NOT NULL;", transaction: trx);
    }

    /// <summary>On Finalize: lock the Staff Claims consumed by this run (Paid + PAY ref + [Settled in Payroll Run #] tag).</summary>
    private static void MarkStaffClaimsFinalized(IDbConnection conn, IDbTransaction trx, PayrollRunRecord run)
    {
        if (!HasTable(conn, trx, "claims_master") || !HasColumn(conn, trx, "claims_master", "settled_payroll_run_id")) return;
        conn.Execute(@"UPDATE claims_master
            SET settled_payroll_run_id = @RunId,
                status = 'Paid',
                pv_no = CASE WHEN COALESCE(TRIM(pv_no), '') = '' OR pv_no LIKE 'PAY-%' THEN @PayRef ELSE pv_no END,
                payout_date = COALESCE(payout_date, @PeriodEnd),
                remarks = BTRIM(REGEXP_REPLACE(COALESCE(remarks, ''), '\s*\[(Settled in )?Payroll Run #[0-9]+[^\]]*\]', '', 'g') || ' ' || @Tag),
                updated_at = CURRENT_TIMESTAMP
            WHERE payroll_run_id IS NULL
              AND status <> 'Rejected'
              AND (
                  settled_payroll_run_id = @RunId
                  OR claim_id IN (
                      SELECT NULLIF(SUBSTRING(pil.source_ref FROM 7), '')::bigint
                      FROM payroll_item_lines pil
                      JOIN payroll_items pi ON pi.item_id = pil.item_id
                      WHERE pi.run_id = @RunId
                        AND pil.source_ref ~ '^CLAIM:[0-9]+$'
                  )
              )",
            new
            {
                RunId = run.RunId,
                PayRef = $"PAY-{run.PayYear:0000}{run.PayMonth:00}-R{run.RunId}",
                PeriodEnd = run.PeriodEnd.Date,
                Tag = $"[Settled in Payroll Run #{run.RunId} ({run.PayYear:0000}-{run.PayMonth:00})]"
            }, trx);
    }

    private static void GenerateCashOutObligations(IDbConnection conn, IDbTransaction trx, PayrollRunRecord run, string actor)
    {
        if (!HasTable(conn, trx, "claims_master"))
            throw new InvalidOperationException("Cannot finalize: Claim Manager table 'claims_master' does not exist. Open Claim Manager once (or run claim_manager_migration.sql) first.");
        string[] needed = { "paying_company", "payroll_run_id", "payroll_payout_key" };
        if (needed.Any(c => !HasColumn(conn, trx, "claims_master", c)))
        {
            try
            {
                conn.Execute(@"ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS paying_company VARCHAR(120) NOT NULL DEFAULT '';
                    ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS payroll_run_id BIGINT NULL;
                    ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS payroll_payout_key VARCHAR(64) NULL;
                    CREATE UNIQUE INDEX IF NOT EXISTS uq_claims_master_payroll_payout_key ON claims_master (payroll_payout_key) WHERE payroll_payout_key IS NOT NULL;
                    CREATE INDEX IF NOT EXISTS ix_claims_master_payroll_run_id ON claims_master (payroll_run_id) WHERE payroll_run_id IS NOT NULL;", transaction: trx);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("Cannot finalize: claims_master is missing payroll columns (paying_company / payroll_run_id / payroll_payout_key) and they could not be added automatically. " +
                    "Run Core/Integration/Database/Schema/claim_manager_migration.sql as sksb_server. " + ex.Message, ex);
            }
            if (needed.Any(c => !HasColumn(conn, trx, "claims_master", c)))
                throw new InvalidOperationException("Cannot finalize: claims_master is missing payroll columns. Run claim_manager_migration.sql as sksb_server.");
        }

        long runId = run.RunId;
        string shortCompany = conn.Query<string?>(@"SELECT NULLIF(TRIM(short_company_name), '') FROM company_master
            WHERE is_internal = TRUE AND (LOWER(TRIM(legal_company_name)) = LOWER(TRIM(@Co)) OR LOWER(TRIM(short_company_name)) = LOWER(TRIM(@Co)))
            ORDER BY company_id LIMIT 1", new { Co = run.Company }, trx).FirstOrDefault() ?? run.Company;
        if (string.IsNullOrWhiteSpace(shortCompany)) shortCompany = run.Company;

        var nextMonth = new DateTime(run.PayYear, run.PayMonth, 1).AddMonths(1);
        var periodEnd = run.PeriodEnd.Date;
        var salaryDueDate = new DateTime(nextMonth.Year, nextMonth.Month, 7);
        var statDueDate = new DateTime(nextMonth.Year, nextMonth.Month, 15);

        // Best-effort GL lookup; never fails the finalize.
        var glCodes = new List<string>();
        try
        {
            if (HasTable(conn, trx, "lookup_sql_claim_types"))
                glCodes = conn.Query<string>("SELECT gl_code FROM lookup_sql_claim_types WHERE is_active = TRUE", transaction: trx).ToList();
        }
        catch { glCodes = new List<string>(); }
        string FindGl(string exact, string? like = null) =>
            glCodes.FirstOrDefault(g => string.Equals(g, exact, StringComparison.OrdinalIgnoreCase)) ??
            (like == null ? "" : glCodes.FirstOrDefault(g => g.Contains(like, StringComparison.OrdinalIgnoreCase)) ?? "");
        string salaryGl = FindGl("904-000", "SALAR");
        string epfGl = FindGl("908-000");
        string socsoGl = FindGl("909-000");

        string ym = $"{run.PayYear:0000}-{run.PayMonth:00}";
        string Trunc(string s, int n) => s.Length <= n ? s : s[..n];

        bool hasPayeeName = HasColumn(conn, trx, "payroll_items", "payee_name_override");
        string payeeSel = hasPayeeName ? "NULLIF(TRIM(pi.payee_name_override), '')" : "NULL::text";
        var items = conn.Query<PayoutItemRow>($@"SELECT pi.staff_id, COALESCE(pi.net_pay, 0) AS net_pay,
                COALESCE(NULLIF(TRIM(sm.staff_name), ''), NULLIF(TRIM(sm.short_name), ''), 'Staff #' || pi.staff_id) AS staff_name,
                {payeeSel} AS payee_name,
                COALESCE(NULLIF(TRIM(pi.bank_name), ''), sm.bank_name) AS bank_name,
                COALESCE(NULLIF(TRIM(pi.bank_account), ''), sm.bank_account) AS bank_account
            FROM payroll_items pi LEFT JOIN staff_master sm ON sm.staff_id = pi.staff_id
            WHERE pi.run_id = @RunId AND COALESCE(pi.net_pay, 0) > 0 ORDER BY pi.staff_id", new { RunId = runId }, trx).ToList();

        foreach (var item in items)
        {
            string bankRemarks = string.IsNullOrWhiteSpace(item.BankName) && string.IsNullOrWhiteSpace(item.BankAccount)
                ? "" : $"Bank: {item.BankName} {item.BankAccount}".Trim();
            bool paidOnBehalf = !string.IsNullOrWhiteSpace(item.PayeeName)
                && !string.Equals(item.PayeeName!.Trim(), item.StaffName.Trim(), StringComparison.OrdinalIgnoreCase);
            conn.Execute(SqlUpsertPayout, new
            {
                ReceiptDate = periodEnd, DueDate = salaryDueDate, item.StaffId, Gl = salaryGl,
                Vendor = Trunc(paidOnBehalf ? item.PayeeName!.Trim() : item.StaffName, 256),
                Description = $"{ym} Net Salary ({shortCompany} Run #{runId})" + (paidOnBehalf ? $" (Paid on behalf of {item.StaffName})" : ""),
                ReceiptNo = $"PAY-{run.PayYear:0000}{run.PayMonth:00}-R{runId}-S{item.StaffId:0000}",
                Amount = Math.Round(item.NetPay, 2), Actor = actor, FlowType = ClaimFlowPayroll, Company = shortCompany,
                RunId = runId, Key = $"RUN:{runId}:STAFF:{item.StaffId}", Remarks = bankRemarks
            }, trx);
        }

        var stats = new (string Key, string Vendor, decimal Amount, string Desc, string Gl)[]
        {
            ("EPF", "KWSP (EPF)", run.TotalEpfEmp + run.TotalEpfEmpr,
                $"{ym} EPF (Employer RM {run.TotalEpfEmpr:N2} + Employee RM {run.TotalEpfEmp:N2}) — Run #{runId}", epfGl),
            ("SOCSO_EIS", "PERKESO (SOCSO & EIS)", run.TotalSocsoEmp + run.TotalSocsoEmpr + run.TotalEisEmp + run.TotalEisEmpr,
                $"{ym} SOCSO & EIS (Employer RM {(run.TotalSocsoEmpr + run.TotalEisEmpr):N2} + Employee RM {(run.TotalSocsoEmp + run.TotalEisEmp):N2}) — Run #{runId}", socsoGl),
            ("PCB", "LHDN (PCB / MTD)", run.TotalPcb, $"{ym} Monthly Tax Deduction (PCB) — Run #{runId}", ""),
            ("HRDF", "HRD Corp (HRDF)", run.TotalHrdf, $"{ym} HRDF Levy — Run #{runId}", "")
        };
        foreach (var s in stats)
        {
            if (s.Amount <= 0m) continue;
            conn.Execute(SqlUpsertPayout, new
            {
                ReceiptDate = periodEnd, DueDate = statDueDate, StaffId = 0L, Gl = s.Gl, Vendor = s.Vendor, Description = s.Desc,
                ReceiptNo = $"STAT-{run.PayYear:0000}{run.PayMonth:00}-R{runId}-{s.Key}",
                Amount = Math.Round(s.Amount, 2), Actor = actor, FlowType = ClaimFlowStatutory, Company = shortCompany,
                RunId = runId, Key = $"RUN:{runId}:STAT:{s.Key}", Remarks = ""
            }, trx);
        }
    }

    private const string ClaimFlowPayroll = "Payroll Payout";
    private const string ClaimFlowStatutory = "Statutory Payout";

    /// <summary>Paid / still-owed totals (amount + tax) of generated payout rows per payroll run; empty until claims_master is migrated.</summary>
    public Dictionary<long, (decimal Paid, decimal Unpaid)> GetRunPayoutTotals(IEnumerable<long> runIds)
    {
        var result = new Dictionary<long, (decimal Paid, decimal Unpaid)>();
        var ids = runIds.Distinct().ToArray();
        if (ids.Length == 0 || !HasTable("claims_master") || !HasColumn("claims_master", "payroll_run_id")) return result;
        var rows = db.Query<(long RunId, decimal Paid, decimal Unpaid)>(@"SELECT payroll_run_id AS run_id,
                COALESCE(SUM(CASE WHEN status = 'Paid' THEN COALESCE(amount, 0) + COALESCE(tax_amount, 0) ELSE 0 END), 0) AS paid,
                COALESCE(SUM(CASE WHEN status <> 'Paid' THEN COALESCE(amount, 0) + COALESCE(tax_amount, 0) ELSE 0 END), 0) AS unpaid
            FROM claims_master WHERE payroll_run_id = ANY(@Ids) AND status <> 'Rejected' GROUP BY payroll_run_id", new { Ids = ids });
        foreach (var r in rows) result[r.RunId] = (r.Paid, r.Unpaid);
        return result;
    }

    public bool CheckStatutoryExportLocked(long runId)
    {
        bool locked = false;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var run = GetRunForUpdate(conn, trx, runId, forUpdate: false);
            locked = run != null && IsStatutoryExportLocked(conn, trx, run);
        });
        return locked;
    }

    private static bool IsStatutoryExportLocked(IDbConnection conn, IDbTransaction trx, PayrollRunRecord run)
    {
        if (run.StatutoryExportLocked) return true;
        foreach (var table in new[] { "payroll_statutory_exports", "payroll_exports" })
        {
            if (!HasTable(conn, trx, table)) continue;
            bool hasLocked = HasColumn(conn, trx, table, "is_locked");
            bool hasStatus = HasColumn(conn, trx, table, "status");
            if (!hasLocked && !hasStatus) continue;
            var conds = new List<string>();
            if (hasLocked) conds.Add("COALESCE(is_locked, FALSE) = TRUE");
            if (hasStatus) conds.Add("LOWER(COALESCE(status, '')) IN ('locked', 'submitted', 'finalized')");
            if (conn.ExecuteScalar<int>($"SELECT COUNT(*)::int FROM {table} WHERE run_id = @RunId AND ({string.Join(" OR ", conds)})", new { run.RunId }, trx) > 0)
                return true;
        }
        return false;
    }

    private static void InsertAudit(IDbConnection conn, IDbTransaction trx, long runId, string action, string actor, string reason, string snapshotJson) =>
        conn.Execute(@"INSERT INTO payroll_run_audit_log (run_id, action, actor, reason, snapshot_totals)
            VALUES (@RunId, @Action, @Actor, @Reason, @Snapshot::jsonb)", new { RunId = runId, Action = action, Actor = actor, Reason = reason, Snapshot = snapshotJson }, trx);

    internal static string BuildSnapshotTotalsJson(PayrollRunRecord run, string status) => JsonSerializer.Serialize(new Dictionary<string, object?>
    {
        ["run_status"] = status,
        ["run_type"] = run.RunType,
        ["company"] = run.Company,
        ["pay_year"] = run.PayYear,
        ["pay_month"] = run.PayMonth,
        ["headcount"] = run.Headcount,
        ["total_gross"] = run.TotalGross,
        ["total_deductions"] = run.TotalDeductions,
        ["total_net"] = run.TotalNet,
        ["total_epf_emp"] = run.TotalEpfEmp,
        ["total_epf_empr"] = run.TotalEpfEmpr,
        ["total_socso_emp"] = run.TotalSocsoEmp,
        ["total_socso_empr"] = run.TotalSocsoEmpr,
        ["total_eis_emp"] = run.TotalEisEmp,
        ["total_eis_empr"] = run.TotalEisEmpr,
        ["total_hrdf"] = run.TotalHrdf,
        ["total_pcb"] = run.TotalPcb
    });
}
