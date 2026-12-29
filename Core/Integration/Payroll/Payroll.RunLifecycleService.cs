namespace SKSB_App.Core.Integration.Payroll;

using Dapper;
using SKSB_App.Core.Integration.Database;
using System.Data;
using System.Text.Json;

public static class PayrollRunStatuses
{
    public const string Shadow = "Shadow";
    public const string Draft = "Draft";
    public const string Approved = "Approved";
    public const string Finalized = "Finalized";
    public const string Voided = "Voided";
}

public sealed record PayrollRunRecord(long RunId, string Company, int PayYear, int PayMonth, string RunType, DateTime PeriodStart, DateTime PeriodEnd,
    string RunStatus, bool IsShadowRun, bool IsLocked, bool StatutoryExportLocked, int Headcount,
    decimal TotalGross, decimal TotalDeductions, decimal TotalNet, decimal TotalEpfEmp, decimal TotalEpfEmpr,
    decimal TotalSocsoEmp, decimal TotalSocsoEmpr, decimal TotalEisEmp, decimal TotalEisEmpr, decimal TotalHrdf, decimal TotalPcb,
    string Remarks, string CreatedBy, DateTime? CreatedAt, string? FinalizedBy, DateTime? FinalizedAt,
    string? VoidedBy, DateTime? VoidedAt, string? VoidReason, long? ReplacesRunId);

public sealed record PayrollRunBlockingIssue(long? StaffId, string StaffName, string Issue);

public sealed record PayrollLifecycleResult(long RunId, string PreviousStatus, string NewStatus, bool IsLocked, string Actor, DateTime TimestampUtc);

/// <summary>Payroll run lifecycle: Shadow/Draft -> Approved -> Finalized -> Voided, with append-only audit trail.</summary>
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
        db.Query<int>(@"SELECT COUNT(*)::int FROM information_schema.columns WHERE table_schema = 'public' AND table_name = @Table AND column_name = @Col",
            new { Table = table, Col = column }).FirstOrDefault() > 0;

    private bool HasTable(string table) =>
        db.Query<int>(@"SELECT COUNT(*)::int FROM information_schema.tables WHERE table_schema = 'public' AND table_name = @Table",
            new { Table = table }).FirstOrDefault() > 0;

    private static bool HasColumn(IDbConnection conn, IDbTransaction trx, string table, string column) =>
        conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM information_schema.columns WHERE table_schema = 'public' AND table_name = @Table AND column_name = @Col",
            new { Table = table, Col = column }, trx) > 0;

    private static bool HasTable(IDbConnection conn, IDbTransaction trx, string table) =>
        conn.ExecuteScalar<int>(@"SELECT COUNT(*)::int FROM information_schema.tables WHERE table_schema = 'public' AND table_name = @Table",
            new { Table = table }, trx) > 0;

    public void EnsureLifecycleSchema()
    {
        bool ok = HasTable("payroll_run_audit_log");
        foreach (var col in new[] { "run_status", "is_locked", "voided_by", "voided_at", "void_reason", "replaces_run_id" })
            ok = ok && HasColumn("payroll_runs", col);
        if (!ok)
            throw new InvalidOperationException("Payroll lifecycle schema migration has not been applied yet. Please run Core/Integration/Database/Schema/payroll_schema.sql.");
    }

    // =========================================================================
    // Queries
    // =========================================================================
    private static string BuildRunSelect(Func<string, bool> hasCol)
    {
        string runStatus = hasCol("run_status")
            ? "COALESCE(run_status, 'Shadow')"
            : "CASE WHEN status = 'Finalized' THEN 'Finalized' WHEN status = 'Void' THEN 'Voided' WHEN status = 'Verified' THEN 'Approved' WHEN COALESCE(is_shadow_run, FALSE) THEN 'Shadow' ELSE 'Draft' END";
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
            FROM public.payroll_runs";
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
            FROM public.payroll_items i LEFT JOIN public.staff_master m ON m.staff_id = i.staff_id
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
                    if (doc.RootElement.ValueKind == JsonValueKind.Array)
                        foreach (var n in doc.RootElement.EnumerateArray())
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
            if (run.RunStatus is not (PayrollRunStatuses.Shadow or PayrollRunStatuses.Draft))
                throw new InvalidOperationException($"Run #{runId} is currently '{run.RunStatus}'; only Shadow or Draft runs can be approved.");

            conn.Execute(@"UPDATE public.payroll_runs SET run_status = 'Approved', status = 'Verified', updated_at = CURRENT_TIMESTAMP WHERE run_id = @RunId", new { RunId = runId }, trx);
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

            var existingId = conn.Query<long?>(@"SELECT run_id FROM public.payroll_runs WHERE company = @Company AND pay_year = @PayYear AND pay_month = @PayMonth
                AND run_status = 'Finalized' AND run_id <> @RunId LIMIT 1 FOR UPDATE", new { run.Company, run.PayYear, run.PayMonth, RunId = runId }, trx).FirstOrDefault();
            if (existingId.HasValue)
                throw new InvalidOperationException($"Cannot finalize run #{runId}: finalized run #{existingId.Value} already exists for {run.Company} {run.PayYear:0000}-{run.PayMonth:00}. Void the existing finalized run first.");

            conn.Execute(@"UPDATE public.payroll_runs SET run_status = 'Finalized', status = 'Finalized', is_shadow_run = FALSE, is_locked = TRUE,
                finalized_by = @Actor, finalized_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP WHERE run_id = @RunId", new { RunId = runId, Actor = actor }, trx);
            InsertAudit(conn, trx, runId, "FINALIZE", actor, reason?.Trim() ?? "", BuildSnapshotTotalsJson(run, PayrollRunStatuses.Finalized));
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

            conn.Execute(@"UPDATE public.payroll_runs SET run_status = 'Voided', status = 'Void', is_locked = TRUE, voided_by = @Actor, voided_at = CURRENT_TIMESTAMP,
                void_reason = @Reason, updated_at = CURRENT_TIMESTAMP WHERE run_id = @RunId", new { RunId = runId, Actor = actor, Reason = reason.Trim() }, trx);
            InsertAudit(conn, trx, runId, exportLocked && adminOverride ? "VOID_ADMIN_OVERRIDE" : "VOID", actor, reason.Trim(), BuildSnapshotTotalsJson(run, PayrollRunStatuses.Voided));
            result = new PayrollLifecycleResult(runId, run.RunStatus, PayrollRunStatuses.Voided, true, actor, DateTime.UtcNow);
        });
        return result!;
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
            if (conn.ExecuteScalar<int>($"SELECT COUNT(*)::int FROM public.{table} WHERE run_id = @RunId AND ({string.Join(" OR ", conds)})", new { run.RunId }, trx) > 0)
                return true;
        }
        return false;
    }

    private static void InsertAudit(IDbConnection conn, IDbTransaction trx, long runId, string action, string actor, string reason, string snapshotJson) =>
        conn.Execute(@"INSERT INTO public.payroll_run_audit_log (run_id, action, actor, reason, snapshot_totals)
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
