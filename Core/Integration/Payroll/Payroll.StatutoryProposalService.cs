namespace SKSB_App.Core.Integration.Payroll;

using Dapper;
using SKSB_App.Core.Integration.Database;

public sealed record StatutoryProposalRecord(long ProposalId, string Scheme, string ResidencyGroup, DateTime EffectiveFrom, string ProposedParamsJson, string ChangeType,
    string? DiffSummary, string? ShadowImpactJson, string? SourceUrl, string? SourceHash, string? Remarks, string Status, long? AppliedConfigId,
    string? ReviewedBy, DateTime? ReviewedAt, DateTime CreatedAt, DateTime UpdatedAt);

public sealed record StatutoryProposalDetail(StatutoryProposalRecord Proposal, string? CurrentParamsJson, DateTime? CurrentEffectiveFrom, DateTime? CurrentEffectiveTo,
    IReadOnlyList<StatutoryProposalConfigDiff> ConfigDiffs, StatutoryParityReport? ParityReport, string? ParityError);

/// <summary>Admin review of statutory regulation proposals (list, detail/parity, approve-and-apply, reject).</summary>
public sealed class PayrollStatutoryProposalService(PostgreSqlService db)
{
    private sealed class ProposalRow
    {
        public long ProposalId { get; set; }
        public string Scheme { get; set; } = "";
        public string ResidencyGroup { get; set; } = "";
        public DateTime EffectiveFrom { get; set; }
        public string ProposedParams { get; set; } = "{}";
        public string ChangeType { get; set; } = "";
        public string? DiffSummary { get; set; }
        public string? ShadowImpactJson { get; set; }
        public string? SourceUrl { get; set; }
        public string? SourceHash { get; set; }
        public string? Remarks { get; set; }
        public string Status { get; set; } = "";
        public long? AppliedConfigId { get; set; }
        public string? ReviewedBy { get; set; }
        public DateTime? ReviewedAt { get; set; }
        public DateTime CreatedAt { get; set; }
        public DateTime UpdatedAt { get; set; }

        public StatutoryProposalRecord ToRecord() => new(ProposalId, Scheme, ResidencyGroup, EffectiveFrom, ProposedParams, ChangeType, DiffSummary, ShadowImpactJson,
            SourceUrl, SourceHash, Remarks, Status, AppliedConfigId, ReviewedBy, ReviewedAt, CreatedAt, UpdatedAt);
    }

    private sealed class ConfigRow
    {
        public string Params { get; set; } = "{}";
        public DateTime EffectiveFrom { get; set; }
        public DateTime? EffectiveTo { get; set; }
    }

    private const string SelectColumns = @"proposal_id AS ProposalId, scheme AS Scheme, residency_group AS ResidencyGroup, effective_from AS EffectiveFrom,
        proposed_params::text AS ProposedParams, change_type AS ChangeType, diff_summary AS DiffSummary, shadow_impact_json::text AS ShadowImpactJson,
        source_url AS SourceUrl, source_hash AS SourceHash, remarks AS Remarks, status AS Status, applied_config_id AS AppliedConfigId,
        reviewed_by AS ReviewedBy, reviewed_at AS ReviewedAt, created_at AS CreatedAt, updated_at AS UpdatedAt";

    public IReadOnlyList<StatutoryProposalRecord> ListProposals(string? statusFilter = null, int limit = 100)
    {
        var all = string.IsNullOrWhiteSpace(statusFilter) || statusFilter.Trim().Equals("ALL", StringComparison.OrdinalIgnoreCase);
        var sql = $"SELECT {SelectColumns} FROM public.payroll_statutory_proposals " +
                  (all ? "" : "WHERE status = @Status ") +
                  "ORDER BY CASE WHEN status = 'PENDING' THEN 0 ELSE 1 END, effective_from ASC, proposal_id DESC LIMIT @Limit";
        return db.Query<ProposalRow>(sql, new { Status = statusFilter?.Trim().ToUpperInvariant(), Limit = Math.Max(1, limit) })
            .Select(r => r.ToRecord()).ToList();
    }

    public int GetPendingCount() =>
        db.ExecuteScalar<int>("SELECT COUNT(*)::int FROM public.payroll_statutory_proposals WHERE status = 'PENDING'");

    public StatutoryProposalDetail? GetProposalDetail(long proposalId)
    {
        var row = db.Query<ProposalRow>($"SELECT {SelectColumns} FROM public.payroll_statutory_proposals WHERE proposal_id = @ProposalId",
            new { ProposalId = proposalId }).FirstOrDefault();
        if (row == null) return null;
        var proposal = row.ToRecord();

        var cfg = db.Query<ConfigRow>(@"SELECT params::text AS Params, effective_from AS EffectiveFrom, effective_to AS EffectiveTo
            FROM public.payroll_statutory_configs WHERE scheme = @Scheme AND residency_group = @Residency
            ORDER BY effective_from DESC LIMIT 1", new { Scheme = proposal.Scheme, Residency = proposal.ResidencyGroup }).FirstOrDefault();

        var currentJson = cfg?.Params;
        var diffs = PayrollStatutoryParityService.BuildConfigDiff(currentJson ?? "{}", proposal.ProposedParamsJson);

        StatutoryParityReport? report = null;
        string? parityError = null;
        if (string.Equals(proposal.ChangeType, "DATA_ONLY", StringComparison.OrdinalIgnoreCase))
        {
            try { report = PayrollStatutoryParityService.CompareProposal(proposal.Scheme, proposal.ResidencyGroup, currentJson ?? "{}", proposal.ProposedParamsJson); }
            catch (Exception ex) { parityError = ex.Message; }
        }

        return new StatutoryProposalDetail(proposal, currentJson, cfg?.EffectiveFrom, cfg?.EffectiveTo, diffs, report, parityError);
    }

    public long ApproveAndApplyProposal(long proposalId, string approver)
    {
        if (string.IsNullOrWhiteSpace(approver)) throw new ArgumentException("Approver is required.", nameof(approver));
        return db.ExecuteScalar<long>("SELECT public.apply_statutory_proposal(@ProposalId, @Approver)",
            new { ProposalId = proposalId, Approver = approver.Trim() });
    }

    public bool RejectProposal(long proposalId, string reviewer, string? remarks = null)
    {
        if (string.IsNullOrWhiteSpace(reviewer)) throw new ArgumentException("Reviewer is required.", nameof(reviewer));
        var affected = 0;
        db.ExecuteInTransaction((conn, trx) =>
        {
            affected = conn.Execute(@"UPDATE public.payroll_statutory_proposals
                SET status = 'REJECTED', reviewed_by = @Reviewer, reviewed_at = NOW(), remarks = COALESCE(@Remarks, remarks), updated_at = NOW()
                WHERE proposal_id = @ProposalId AND status = 'PENDING'",
                new { ProposalId = proposalId, Reviewer = reviewer.Trim(), Remarks = string.IsNullOrWhiteSpace(remarks) ? null : remarks.Trim() }, trx);
        });
        return affected > 0;
    }
}
