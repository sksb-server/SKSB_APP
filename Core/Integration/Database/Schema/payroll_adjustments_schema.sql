-- Phase 4: variable pay inputs (recurring allowances, one-off adjustments) + Claim Manager link.
-- Idempotent. Run manually in pgAdmin as sksb_server (or append OWNER TO sksb_server).

CREATE TABLE IF NOT EXISTS public.payroll_adjustments (
    adjustment_id   BIGSERIAL PRIMARY KEY,
    staff_id        BIGINT NOT NULL REFERENCES public.staff_master(staff_id),
    employment_id   BIGINT NULL REFERENCES public.staff_employment_history(employment_id),
    company         VARCHAR(120) NOT NULL,
    pay_year        SMALLINT NULL CHECK (pay_year IS NULL OR pay_year BETWEEN 2010 AND 2100),
    pay_month       SMALLINT NULL CHECK (pay_month IS NULL OR pay_month BETWEEN 1 AND 12),
    pay_code        VARCHAR(32) NOT NULL REFERENCES public.payroll_pay_codes(pay_code),
    description     TEXT NOT NULL DEFAULT '',
    units           NUMERIC(12,4) NOT NULL DEFAULT 1,
    rate            NUMERIC(14,4) NOT NULL DEFAULT 0,
    amount          NUMERIC(14,2) NOT NULL,
    is_recurring    BOOLEAN NOT NULL DEFAULT FALSE,
    effective_from  DATE NULL,
    effective_to    DATE NULL,
    source_claim_id BIGINT NULL REFERENCES public.claims_master(claim_id),
    source_file_id  BIGINT NULL,
    review_status   VARCHAR(32) NOT NULL DEFAULT 'Pending',
    review_reason   TEXT NOT NULL DEFAULT 'No Source',
    reviewed_by     VARCHAR(100) NULL,
    reviewed_at     TIMESTAMPTZ NULL,
    created_by      VARCHAR(100) NOT NULL DEFAULT '',
    created_at      TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at      TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT ck_payroll_adj_period_or_recurring
        CHECK ((is_recurring = TRUE AND effective_from IS NOT NULL) OR (is_recurring = FALSE AND pay_year IS NOT NULL AND pay_month IS NOT NULL)),
    CONSTRAINT ck_payroll_adj_review_status
        CHECK (review_status IN ('Pending', 'Approved', 'Rejected')),
    CONSTRAINT ck_payroll_adj_effective_range
        CHECK (effective_to IS NULL OR effective_from IS NULL OR effective_to >= effective_from)
);

CREATE INDEX IF NOT EXISTS ix_payroll_adjustments_period
    ON public.payroll_adjustments (company, pay_year, pay_month, staff_id) WHERE is_recurring = FALSE;
CREATE INDEX IF NOT EXISTS ix_payroll_adjustments_recurring
    ON public.payroll_adjustments (company, staff_id, is_recurring) WHERE is_recurring = TRUE;
CREATE UNIQUE INDEX IF NOT EXISTS ux_payroll_adjustments_claim
    ON public.payroll_adjustments (source_claim_id) WHERE source_claim_id IS NOT NULL;

ALTER TABLE public.payroll_adjustments OWNER TO sksb_server;

-- Claim Manager link (non-breaking, nullable)
ALTER TABLE public.claims_master ADD COLUMN IF NOT EXISTS payroll_pay_code VARCHAR(32) NULL REFERENCES public.payroll_pay_codes(pay_code);
ALTER TABLE public.claims_master ADD COLUMN IF NOT EXISTS payroll_period_year SMALLINT NULL CHECK (payroll_period_year IS NULL OR payroll_period_year BETWEEN 2010 AND 2100);
ALTER TABLE public.claims_master ADD COLUMN IF NOT EXISTS payroll_period_month SMALLINT NULL CHECK (payroll_period_month IS NULL OR payroll_period_month BETWEEN 1 AND 12);

CREATE INDEX IF NOT EXISTS ix_claims_master_payroll_period
    ON public.claims_master (payroll_period_year, payroll_period_month, staff_id)
    WHERE payroll_pay_code IS NOT NULL AND direction = 'Out';
