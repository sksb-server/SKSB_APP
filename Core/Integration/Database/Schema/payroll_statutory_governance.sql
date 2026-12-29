-- =============================================================================
-- Phase 1: Statutory payroll regulation governance
-- Idempotent: safe to re-run. Run on sksb_db as sksb_server (DDL ownership).
-- =============================================================================

BEGIN;

-- -----------------------------------------------------------------------------
-- 1. Close overlapping HRDF 2020-01-01 open-ended rows that are superseded
--    by the HRDF 2024-01-01 rows (same residency_group). No-op on re-run.
-- -----------------------------------------------------------------------------
UPDATE public.payroll_statutory_configs old_c
SET effective_to = DATE '2023-12-31',
    updated_at   = CURRENT_TIMESTAMP
WHERE old_c.scheme = 'HRDF'
  AND old_c.effective_from = DATE '2020-01-01'
  AND old_c.effective_to IS NULL
  AND EXISTS (
        SELECT 1
        FROM public.payroll_statutory_configs new_c
        WHERE new_c.scheme = old_c.scheme
          AND new_c.residency_group = old_c.residency_group
          AND new_c.effective_from = DATE '2024-01-01'
      );

-- -----------------------------------------------------------------------------
-- 2. Extension required for scalar '=' operators inside the GiST exclusion.
-- -----------------------------------------------------------------------------
CREATE EXTENSION IF NOT EXISTS btree_gist;

-- -----------------------------------------------------------------------------
-- 3. Provenance / approval columns on configs.
-- -----------------------------------------------------------------------------
ALTER TABLE public.payroll_statutory_configs
    ADD COLUMN IF NOT EXISTS source_url  TEXT,
    ADD COLUMN IF NOT EXISTS approved_by TEXT,
    ADD COLUMN IF NOT EXISTS approved_at TIMESTAMPTZ;

-- -----------------------------------------------------------------------------
-- 4. Prevent overlapping effective periods per (scheme, residency_group).
--    NULL effective_to is treated as open-ended (9999-12-31).
-- -----------------------------------------------------------------------------
DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conname = 'ex_payroll_statutory_configs_no_overlap'
    ) THEN
        ALTER TABLE public.payroll_statutory_configs
            ADD CONSTRAINT ex_payroll_statutory_configs_no_overlap
            EXCLUDE USING gist (
                scheme WITH =,
                residency_group WITH =,
                daterange(effective_from, COALESCE(effective_to, DATE '9999-12-31'), '[]') WITH &&
            );
    END IF;
END
$$;

-- -----------------------------------------------------------------------------
-- 5. Proposal queue: regulation changes awaiting review/approval.
-- -----------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.payroll_statutory_proposals (
    proposal_id       BIGSERIAL PRIMARY KEY,
    scheme            VARCHAR(20)  NOT NULL
                      CHECK (scheme IN ('EPF','SOCSO','EIS','PCB','HRDF')),
    residency_group   VARCHAR(40)  NOT NULL,
    effective_from    DATE         NOT NULL,
    proposed_params   JSONB        NOT NULL,
    change_type       VARCHAR(30)  NOT NULL DEFAULT 'DATA_ONLY'
                      CHECK (change_type IN ('DATA_ONLY','CODE_OR_FORMAT_CHANGE')),
    diff_summary      TEXT         NOT NULL DEFAULT '',
    shadow_impact_json JSONB,
    source_url        TEXT,
    source_hash       TEXT,
    remarks           TEXT         NOT NULL DEFAULT '',
    status            VARCHAR(20)  NOT NULL DEFAULT 'PENDING'
                      CHECK (status IN ('PENDING','APPROVED','REJECTED','APPLIED')),
    applied_config_id BIGINT       NULL
                      REFERENCES public.payroll_statutory_configs(config_id),
    reviewed_by       TEXT,
    reviewed_at       TIMESTAMPTZ,
    created_at        TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at        TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);

-- Dedup: the same source payload cannot be queued twice while it is live.
CREATE UNIQUE INDEX IF NOT EXISTS uq_payroll_statutory_proposals_dedup
    ON public.payroll_statutory_proposals (scheme, residency_group, effective_from, source_hash)
    WHERE source_hash IS NOT NULL AND status IN ('PENDING','APPROVED','APPLIED');

CREATE INDEX IF NOT EXISTS idx_payroll_statutory_proposals_status
    ON public.payroll_statutory_proposals (status, created_at DESC);

-- -----------------------------------------------------------------------------
-- 6. Apply an approved proposal: close prior active row, insert new open-ended
--    config row, and mark the proposal APPLIED. Re-applying raises (status gate).
-- -----------------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.apply_statutory_proposal(p_proposal_id BIGINT, p_approver TEXT)
RETURNS BIGINT
LANGUAGE plpgsql
AS $$
DECLARE
    v_prop        public.payroll_statutory_proposals%ROWTYPE;
    v_required    TEXT[];
    v_key         TEXT;
    v_config_id   BIGINT;
BEGIN
    -- Lock the proposal row for the duration of the transaction.
    SELECT * INTO v_prop
    FROM public.payroll_statutory_proposals
    WHERE proposal_id = p_proposal_id
    FOR UPDATE;

    IF NOT FOUND THEN
        RAISE EXCEPTION 'Statutory proposal % not found', p_proposal_id
            USING ERRCODE = 'P0002';
    END IF;

    IF btrim(COALESCE(p_approver, '')) = '' THEN
        RAISE EXCEPTION 'Approver is required to apply proposal %', p_proposal_id
            USING ERRCODE = '22023';
    END IF;

    IF v_prop.status NOT IN ('PENDING','APPROVED') THEN
        RAISE EXCEPTION 'Proposal % has status %; only PENDING or APPROVED can be applied',
            p_proposal_id, v_prop.status
            USING ERRCODE = 'P0001';
    END IF;

    -- Code/format changes need a deployment, not a data-only apply.
    IF v_prop.change_type <> 'DATA_ONLY' THEN
        RAISE EXCEPTION 'Proposal % is % and cannot be applied as data',
            p_proposal_id, v_prop.change_type
            USING ERRCODE = 'P0001';
    END IF;

    IF jsonb_typeof(v_prop.proposed_params) IS DISTINCT FROM 'object' THEN
        RAISE EXCEPTION 'Proposal % proposed_params must be a JSON object', p_proposal_id
            USING ERRCODE = '22023';
    END IF;

    -- Required keys per scheme.
    v_required := CASE v_prop.scheme
        WHEN 'EPF' THEN ARRAY['ee_rate','er_rate_low','er_rate_high','min_wage',
                              'high_threshold','bracket_step_low','bracket_step_high']
        WHEN 'SOCSO' THEN ARRAY['ee_rate','er_rate','category','wage_ceiling',
                                'max_assumed_wage','er_half_down_5sen']
        WHEN 'EIS' THEN CASE
            WHEN COALESCE((v_prop.proposed_params->>'exempt')::boolean, false)
                THEN ARRAY['ee_rate','er_rate']
            ELSE ARRAY['ee_rate','er_rate','wage_ceiling','max_assumed_wage','max_contribution']
        END
        WHEN 'HRDF' THEN ARRAY['ee_rate','er_rate']
        WHEN 'PCB'  THEN ARRAY['bands','personal_relief','spouse_relief','child_relief',
                               'epf_relief_cap','rebate_threshold','rebate_amount']
        ELSE ARRAY[]::TEXT[]
    END;

    FOREACH v_key IN ARRAY v_required LOOP
        IF NOT (v_prop.proposed_params ? v_key) THEN
            RAISE EXCEPTION 'Proposal % (%) missing required key "%"',
                p_proposal_id, v_prop.scheme, v_key
                USING ERRCODE = '22023';
        END IF;
    END LOOP;

    -- The new range is open-ended, so any existing row starting on or after
    -- the new effective date would overlap it. Refuse rather than rewrite history.
    IF EXISTS (
        SELECT 1
        FROM public.payroll_statutory_configs c
        WHERE c.scheme = v_prop.scheme
          AND c.residency_group = v_prop.residency_group
          AND c.effective_from >= v_prop.effective_from
    ) THEN
        RAISE EXCEPTION 'Proposal % overlaps existing % / % configs starting on or after %',
            p_proposal_id, v_prop.scheme, v_prop.residency_group, v_prop.effective_from
            USING ERRCODE = 'P0001';
    END IF;

    -- Close the prior active row for the same scheme and residency group.
    UPDATE public.payroll_statutory_configs
    SET effective_to = v_prop.effective_from - 1,
        updated_at   = CURRENT_TIMESTAMP
    WHERE scheme = v_prop.scheme
      AND residency_group = v_prop.residency_group
      AND effective_from < v_prop.effective_from
      AND (effective_to IS NULL OR effective_to >= v_prop.effective_from);

    INSERT INTO public.payroll_statutory_configs (
        scheme, residency_group, effective_from, effective_to, params,
        remarks, source_url, approved_by, approved_at, updated_at
    )
    VALUES (
        v_prop.scheme, v_prop.residency_group, v_prop.effective_from, NULL,
        v_prop.proposed_params, v_prop.remarks, v_prop.source_url,
        p_approver, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP
    )
    RETURNING config_id INTO v_config_id;

    UPDATE public.payroll_statutory_proposals
    SET status            = 'APPLIED',
        applied_config_id = v_config_id,
        reviewed_by       = p_approver,
        reviewed_at       = CURRENT_TIMESTAMP,
        updated_at        = CURRENT_TIMESTAMP
    WHERE proposal_id = p_proposal_id;

    RETURN v_config_id;
END;
$$;

-- -----------------------------------------------------------------------------
-- 7. DDL ownership: keep new objects owned by sksb_server so Release clients'
--    EnsureSchema() does not fail with 42501. Skipped if role does not exist.
-- -----------------------------------------------------------------------------
DO $$
BEGIN
    IF EXISTS (SELECT 1 FROM pg_roles WHERE rolname = 'sksb_server') THEN
        ALTER TABLE public.payroll_statutory_proposals OWNER TO sksb_server;
        ALTER FUNCTION public.apply_statutory_proposal(BIGINT, TEXT) OWNER TO sksb_server;
    END IF;
END
$$;

COMMIT;
