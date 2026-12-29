-- =========================================================================
-- Payroll schema (Phase 0). Idempotent; run as sksb_server (or add OWNER TO sksb_server).
-- Phase 0: ADDITIVE ONLY. Does NOT alter any existing staff_master columns and does NOT break running apps.
-- Tables: staff_employment_history, payroll_pay_codes, payroll_statutory_configs,
--         payroll_runs, payroll_items, payroll_item_lines
-- source_file_id is nullable everywhere (unified No Source rule).
-- =========================================================================

-- =========================================================================
-- 1. staff_employment_history (effective-dated employer stints; permanent staff_id)
-- =========================================================================
CREATE TABLE IF NOT EXISTS public.staff_employment_history (
    employment_id    bigserial    PRIMARY KEY,
    staff_id         bigint       NOT NULL REFERENCES public.staff_master(staff_id) ON DELETE RESTRICT,
    company          varchar(150) NOT NULL,
    payroll_emp_code varchar(40)  NULL,
    department       varchar(80)  NOT NULL DEFAULT '',
    job_title        varchar(120) NOT NULL DEFAULT '',
    effective_from   date         NOT NULL,
    effective_to     date         NULL,
    reason           text         NOT NULL DEFAULT '',
    source_file_id   bigint       NULL,
    review_status    varchar(20)  NOT NULL DEFAULT 'Pending_Review',
    review_reason    text         NULL,
    reviewed_by      text         NULL,
    reviewed_at      timestamptz  NULL,
    created_at       timestamptz  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at       timestamptz  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT ck_staff_employment_history_range CHECK (effective_to IS NULL OR effective_to >= effective_from)
);

-- At most one open (current) employment row per staff per company (dual employment across companies is allowed).
CREATE UNIQUE INDEX IF NOT EXISTS uq_staff_employment_history_open
    ON public.staff_employment_history (staff_id, company)
    WHERE effective_to IS NULL;

CREATE INDEX IF NOT EXISTS ix_staff_employment_history_company
    ON public.staff_employment_history (company, effective_from, effective_to);

CREATE INDEX IF NOT EXISTS ix_staff_employment_history_staff
    ON public.staff_employment_history (staff_id, effective_from DESC);

-- Backfill: one initial row per staff_master row (only when the staff has no history yet).
-- effective_to is clamped to effective_from so a bad resign_date cannot violate the CHECK.
INSERT INTO public.staff_employment_history
    (staff_id, company, department, job_title, effective_from, effective_to, reason, review_status)
SELECT s.staff_id,
       s.company,
       COALESCE(s.department, ''),
       COALESCE(s.job_title, ''),
       COALESCE(s.join_date, CURRENT_DATE),
       CASE WHEN s.resign_date IS NULL THEN NULL
            ELSE GREATEST(s.resign_date, COALESCE(s.join_date, CURRENT_DATE)) END,
       'Initial backfill from staff_master',
       'Approved'
  FROM public.staff_master s
 WHERE s.company <> ''
   AND NOT EXISTS (SELECT 1 FROM public.staff_employment_history h WHERE h.staff_id = s.staff_id);

-- =========================================================================
-- 2. payroll_pay_codes (configurable earning/deduction catalog)
-- =========================================================================
CREATE TABLE IF NOT EXISTS public.payroll_pay_codes (
    pay_code            varchar(30)  PRIMARY KEY,
    label               varchar(120) NOT NULL,
    category            varchar(20)  NOT NULL,
    is_epf_applicable   boolean      NOT NULL DEFAULT false,
    is_socso_applicable boolean      NOT NULL DEFAULT false,
    is_eis_applicable   boolean      NOT NULL DEFAULT false,
    is_pcb_applicable   boolean      NOT NULL DEFAULT false,
    is_active           boolean      NOT NULL DEFAULT true,
    sort_order          integer      NOT NULL DEFAULT 100,
    remarks             text         NOT NULL DEFAULT '',
    CONSTRAINT ck_payroll_pay_codes_category CHECK (category IN ('Earning','Deduction','Statutory','Adjustment'))
);

INSERT INTO public.payroll_pay_codes
    (pay_code, label, category, is_epf_applicable, is_socso_applicable, is_eis_applicable, is_pcb_applicable, sort_order, remarks)
VALUES
    ('BASIC',  'Basic Salary',          'Earning',    true,  true,  true,  true,  10, 'Monthly / daily / hourly base pay'),
    -- OT: excluded from EPF/KWSP wages (is_epf_applicable = false); SOCSO, EIS and PCB still include it.
    ('OT_1_5', 'Overtime 1.5x',         'Earning',    false, true,  true,  true,  20, 'Normal working day overtime'),
    ('OT_2_0', 'Overtime 2.0x',         'Earning',    false, true,  true,  true,  30, 'Rest day overtime'),
    ('OT_3_0', 'Overtime 3.0x',         'Earning',    false, true,  true,  true,  40, 'Public holiday overtime'),
    -- UL: reduces statutory wages before contribution calculation (verified on PMSB Dzulkarnain Nov 2026 payslip: Basic 2,080 - UL 240 = 1,840 EPF base).
    ('UL',     'Unpaid Leave',          'Deduction',  true,  true,  true,  true,  50, 'Unpaid leave: reduces statutory wages before EPF/SOCSO/EIS/PCB calculation'),
    ('ALLOW',  'Allowance',             'Earning',    true,  true,  true,  true,  60, 'Generic allowance'),
    ('ADV',    'Salary Advance',        'Deduction',  false, false, false, false, 70, 'Advance recovery'),
    ('DED',    'Other Deduction',       'Deduction',  false, false, false, false, 80, 'Generic deduction'),
    ('SUNDAY',     'Sunday / PH Work',     'Earning',   false, true,  true,  true,  25, 'Sunday and public holiday work pay (excluded from EPF wages per live payslips)'),
    ('IJOB_ADD',   'IJOB Add Paid',        'Earning',   false, true,  true,  true,  35, 'Additional job/OT payment line (excluded from EPF wages per live payslips)'),
    ('PAID_LEAVE', 'Paid Leave',           'Earning',   true,  true,  true,  true,  15, 'Paid leave earnings'),
    ('COMM',       'Commission',           'Earning',   true,  true,  true,  true,  62, 'Sales or job commission'),
    ('BONUS',      'Bonus',                'Earning',   true,  false, false, true,  64, 'Annual/performance bonus (verify SOCSO/EIS treatment on next bonus run)'),
    ('DIR_FEE',    'Director Fee',         'Earning',   false, false, false, true,  66, 'Director fee'),
    ('CLAIM',      'Claim Reimbursement',  'Earning',   false, false, false, false, 68, 'Expense/medical claim reimbursement paid with salary'),
    ('ADV_PAID',   'Advance OT Paid',      'Deduction', false, false, false, false, 72, 'Mid-month advance / OT advance paid earlier (e.g. 10th)'),
    ('LOAN',       'Loan Repayment',       'Deduction', false, false, false, false, 74, 'Employee loan deduction'),
    ('CP38',       'Income Tax CP 38',     'Statutory', false, false, false, false, 90, 'LHDN CP 38 tax arrears deduction')
ON CONFLICT (pay_code) DO NOTHING;

-- =========================================================================
-- 3. payroll_statutory_configs (effective-dated EPF / SOCSO / EIS / PCB rule versions)
-- =========================================================================
CREATE TABLE IF NOT EXISTS public.payroll_statutory_configs (
    config_id       bigserial   PRIMARY KEY,
    scheme          varchar(20) NOT NULL,
    residency_group varchar(20) NOT NULL DEFAULT 'ALL',
    effective_from  date        NOT NULL,
    effective_to    date        NULL,
    params          jsonb       NOT NULL DEFAULT '{}'::jsonb,
    remarks         text        NOT NULL DEFAULT '',
    updated_at      timestamptz NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT ck_payroll_statutory_configs_scheme CHECK (scheme IN ('EPF','SOCSO','EIS','PCB','HRDF')),
    CONSTRAINT ck_payroll_statutory_configs_range  CHECK (effective_to IS NULL OR effective_to >= effective_from)
);

-- Existing DBs: widen the scheme CHECK to include HRDF.
ALTER TABLE public.payroll_statutory_configs DROP CONSTRAINT IF EXISTS ck_payroll_statutory_configs_scheme;
ALTER TABLE public.payroll_statutory_configs
    ADD CONSTRAINT ck_payroll_statutory_configs_scheme CHECK (scheme IN ('EPF','SOCSO','EIS','PCB','HRDF'));

CREATE UNIQUE INDEX IF NOT EXISTS uq_payroll_statutory_configs_version
    ON public.payroll_statutory_configs (scheme, residency_group, effective_from);

-- HRD Corp levy (employer-only): 1.0% for Malaysian citizens/PR; foreign workers exempt.
INSERT INTO public.payroll_statutory_configs (scheme, residency_group, effective_from, params, remarks)
VALUES
    ('HRDF', 'LOCAL_UNDER_60', DATE '2020-01-01', '{"ee_rate": 0.0, "er_rate": 0.01}'::jsonb, 'HRD Corp levy 1.0% employer-only'),
    ('HRDF', 'LOCAL_60_PLUS',  DATE '2020-01-01', '{"ee_rate": 0.0, "er_rate": 0.01}'::jsonb, 'HRD Corp levy 1.0% employer-only'),
    ('HRDF', 'FOREIGN',        DATE '2020-01-01', '{"exempt": true, "ee_rate": 0.0, "er_rate": 0.0}'::jsonb, 'Foreign workers exempt')
ON CONFLICT (scheme, residency_group, effective_from) DO NOTHING;

-- =========================================================================
-- 4. payroll_runs (one run per legal entity + period)
-- =========================================================================
CREATE TABLE IF NOT EXISTS public.payroll_runs (
    run_id           bigserial     PRIMARY KEY,
    company          varchar(150)  NOT NULL,
    pay_year         integer       NOT NULL CHECK (pay_year BETWEEN 2010 AND 2100),
    pay_month        integer       NOT NULL CHECK (pay_month BETWEEN 1 AND 12),
    run_type         varchar(20)   NOT NULL DEFAULT 'Regular',
    period_start     date          NOT NULL,
    period_end       date          NOT NULL,
    status           varchar(20)   NOT NULL DEFAULT 'Draft',
    is_shadow_run    boolean       NOT NULL DEFAULT true,
    headcount        integer       NOT NULL DEFAULT 0,
    total_gross      numeric(14,2) NOT NULL DEFAULT 0,
    total_deductions numeric(14,2) NOT NULL DEFAULT 0,
    total_net        numeric(14,2) NOT NULL DEFAULT 0,
    total_epf_emp    numeric(14,2) NOT NULL DEFAULT 0,
    total_epf_empr   numeric(14,2) NOT NULL DEFAULT 0,
    total_socso_emp  numeric(14,2) NOT NULL DEFAULT 0,
    total_socso_empr numeric(14,2) NOT NULL DEFAULT 0,
    total_eis_emp    numeric(14,2) NOT NULL DEFAULT 0,
    total_eis_empr   numeric(14,2) NOT NULL DEFAULT 0,
    total_hrdf       numeric(14,2) NOT NULL DEFAULT 0.00,
    total_pcb        numeric(14,2) NOT NULL DEFAULT 0,
    remarks          text          NOT NULL DEFAULT '',
    finalized_by     text          NULL,
    finalized_at     timestamptz   NULL,
    created_by       text          NULL,
    created_at       timestamptz   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at       timestamptz   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT ck_payroll_runs_type   CHECK (run_type IN ('Regular','Bonus','Adjustment','OffCycle')),
    CONSTRAINT ck_payroll_runs_status CHECK (status IN ('Draft','Verified','Finalized','Void')),
    CONSTRAINT ck_payroll_runs_period CHECK (period_end >= period_start)
);

ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS total_hrdf numeric(14,2) NOT NULL DEFAULT 0.00;

-- Legacy unconditional unique index is superseded by Section 7 (partial unique index on Finalized runs);
-- intentionally NOT recreated so voided/historical runs never block replacement runs.
-- CREATE UNIQUE INDEX IF NOT EXISTS uq_payroll_runs_period
--     ON public.payroll_runs (company, pay_year, pay_month, run_type, is_shadow_run);

-- =========================================================================
-- 5. payroll_items (one payslip per employee per run)
-- =========================================================================
CREATE TABLE IF NOT EXISTS public.payroll_items (
    item_id           bigserial     PRIMARY KEY,
    run_id            bigint        NOT NULL REFERENCES public.payroll_runs(run_id) ON DELETE CASCADE,
    staff_id          bigint        NOT NULL REFERENCES public.staff_master(staff_id) ON DELETE RESTRICT,
    employment_id     bigint        NULL REFERENCES public.staff_employment_history(employment_id) ON DELETE SET NULL,
    salary_basis      varchar(20)   NOT NULL DEFAULT 'Monthly',
    salary_rate       numeric(12,2) NOT NULL DEFAULT 0,
    days_worked       numeric(6,2)  NOT NULL DEFAULT 0,
    ot_hours          numeric(8,2)  NOT NULL DEFAULT 0,
    unpaid_leave_days numeric(6,2)  NOT NULL DEFAULT 0,
    gross_pay         numeric(14,2) NOT NULL DEFAULT 0,
    total_deductions  numeric(14,2) NOT NULL DEFAULT 0,
    net_pay           numeric(14,2) NOT NULL DEFAULT 0,
    epf_emp           numeric(12,2) NOT NULL DEFAULT 0,
    epf_empr          numeric(12,2) NOT NULL DEFAULT 0,
    socso_emp         numeric(12,2) NOT NULL DEFAULT 0,
    socso_empr        numeric(12,2) NOT NULL DEFAULT 0,
    eis_emp           numeric(12,2) NOT NULL DEFAULT 0,
    eis_empr          numeric(12,2) NOT NULL DEFAULT 0,
    hrdf_empr         numeric(14,2) NOT NULL DEFAULT 0.00,
    pcb               numeric(12,2) NOT NULL DEFAULT 0,
    bank_name         varchar(80)   NOT NULL DEFAULT '',
    bank_account      varchar(60)   NOT NULL DEFAULT '',
    source_file_id    bigint        NULL,
    review_status     varchar(20)   NOT NULL DEFAULT 'Pending_Review',
    review_reason     text          NULL,
    reviewed_by       text          NULL,
    reviewed_at       timestamptz   NULL,
    calc_notes        jsonb         NOT NULL DEFAULT '{}'::jsonb,
    updated_at        timestamptz   NOT NULL DEFAULT CURRENT_TIMESTAMP
);

ALTER TABLE public.payroll_items ADD COLUMN IF NOT EXISTS hrdf_empr numeric(14,2) NOT NULL DEFAULT 0.00;

CREATE UNIQUE INDEX IF NOT EXISTS uq_payroll_items_run_staff
    ON public.payroll_items (run_id, staff_id);

-- =========================================================================
-- 6. payroll_item_lines (itemized earnings/deductions/adjustments per payslip)
-- =========================================================================
CREATE TABLE IF NOT EXISTS public.payroll_item_lines (
    line_id        bigserial     PRIMARY KEY,
    item_id        bigint        NOT NULL REFERENCES public.payroll_items(item_id) ON DELETE CASCADE,
    pay_code       varchar(30)   NOT NULL REFERENCES public.payroll_pay_codes(pay_code) ON DELETE RESTRICT,
    description    varchar(200)  NOT NULL DEFAULT '',
    units          numeric(10,4) NOT NULL DEFAULT 0,
    rate           numeric(12,4) NOT NULL DEFAULT 0,
    amount         numeric(14,2) NOT NULL DEFAULT 0,
    source_ref     varchar(120)  NOT NULL DEFAULT '',
    source_file_id bigint        NULL,
    created_at     timestamptz   NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS ix_payroll_item_lines_item
    ON public.payroll_item_lines (item_id);

CREATE INDEX IF NOT EXISTS ix_payroll_item_lines_pay_code
    ON public.payroll_item_lines (pay_code);

-- Per-company HRDF exemption (e.g. <10 employees)
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS hrdf_exempt boolean NOT NULL DEFAULT FALSE;

-- HRDF wage base tracked independently of EPF (SQL Payroll CONTRIBATTR parity)
ALTER TABLE public.payroll_pay_codes ADD COLUMN IF NOT EXISTS is_hrdf_applicable boolean NOT NULL DEFAULT FALSE;
UPDATE public.payroll_pay_codes SET is_hrdf_applicable = TRUE WHERE pay_code IN ('BASIC', 'UL');
UPDATE public.payroll_pay_codes SET is_hrdf_applicable = FALSE WHERE pay_code NOT IN ('BASIC', 'UL');
UPDATE public.payroll_pay_codes SET is_epf_applicable = FALSE WHERE pay_code = 'PAID_LEAVE';

-- =========================================================================
-- 7. Payroll Run Lifecycle & Audit Log
--    Pending Review -> Approved -> Finalized -> Voided
-- =========================================================================
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS run_status varchar(20) NOT NULL DEFAULT 'Pending Review';
ALTER TABLE public.payroll_runs ALTER COLUMN run_status SET DEFAULT 'Pending Review';
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS is_locked boolean NOT NULL DEFAULT false;
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS finalized_by text NULL;
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS finalized_at timestamptz NULL;
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS voided_by text NULL;
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS voided_at timestamptz NULL;
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS void_reason text NULL;
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS replaces_run_id bigint NULL REFERENCES public.payroll_runs(run_id) ON DELETE SET NULL;
ALTER TABLE public.payroll_runs ADD COLUMN IF NOT EXISTS statutory_export_locked boolean NOT NULL DEFAULT false;

DO $$
BEGIN
    IF EXISTS (
        SELECT 1 FROM pg_constraint
         WHERE conrelid = 'public.payroll_runs'::regclass
           AND conname = 'ck_payroll_runs_run_status'
           AND pg_get_constraintdef(oid) NOT LIKE '%Pending Review%'
    ) THEN
        ALTER TABLE public.payroll_runs DROP CONSTRAINT ck_payroll_runs_run_status;
    END IF;

    IF NOT EXISTS (SELECT 1 FROM pg_constraint WHERE conrelid = 'public.payroll_runs'::regclass AND conname = 'ck_payroll_runs_run_status') THEN
        ALTER TABLE public.payroll_runs
            ADD CONSTRAINT ck_payroll_runs_run_status
            CHECK (run_status IN ('Pending Review', 'Shadow', 'Draft', 'Approved', 'Finalized', 'Voided'));
    END IF;
END $$;

-- Idempotent backfill from legacy status / is_shadow_run
UPDATE public.payroll_runs SET run_status = 'Finalized', is_locked = true
 WHERE status = 'Finalized' AND (run_status <> 'Finalized' OR is_locked = false);
UPDATE public.payroll_runs SET run_status = 'Voided', is_locked = true
 WHERE status = 'Void' AND (run_status <> 'Voided' OR is_locked = false);
UPDATE public.payroll_runs SET run_status = 'Approved'
 WHERE status = 'Verified' AND run_status IN ('Pending Review', 'Shadow', 'Draft');
UPDATE public.payroll_runs SET run_status = 'Pending Review'
 WHERE run_status IN ('Shadow', 'Draft');

-- Voided/historical runs must never block replacement runs
DROP INDEX IF EXISTS public.uq_payroll_runs_period;

CREATE UNIQUE INDEX IF NOT EXISTS uq_payroll_runs_one_finalized_per_period
    ON public.payroll_runs (company, pay_year, pay_month)
    WHERE run_status = 'Finalized';

CREATE INDEX IF NOT EXISTS ix_payroll_runs_company_period_status
    ON public.payroll_runs (company, pay_year, pay_month, run_status);

-- Append-only audit log
CREATE TABLE IF NOT EXISTS public.payroll_run_audit_log (
    audit_id        bigserial   PRIMARY KEY,
    run_id          bigint      NOT NULL REFERENCES public.payroll_runs(run_id) ON DELETE RESTRICT,
    action          varchar(40) NOT NULL,
    actor           text        NOT NULL,
    reason          text        NOT NULL DEFAULT '',
    snapshot_totals jsonb       NOT NULL DEFAULT '{}'::jsonb,
    created_at      timestamptz NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_payroll_run_audit_log_run_id
    ON public.payroll_run_audit_log (run_id, created_at DESC);
ALTER TABLE public.payroll_run_audit_log OWNER TO sksb_server;

CREATE OR REPLACE FUNCTION public.fn_payroll_run_audit_log_immutable()
RETURNS trigger AS $fn$
BEGIN
    RAISE EXCEPTION 'payroll_run_audit_log is append-only';
END;
$fn$ LANGUAGE plpgsql;
ALTER FUNCTION public.fn_payroll_run_audit_log_immutable() OWNER TO sksb_server;

DO $$
BEGIN
    IF NOT EXISTS (SELECT 1 FROM pg_trigger WHERE tgname = 'trg_payroll_run_audit_log_immutable'
                   AND tgrelid = 'public.payroll_run_audit_log'::regclass) THEN
        CREATE TRIGGER trg_payroll_run_audit_log_immutable
            BEFORE UPDATE OR DELETE ON public.payroll_run_audit_log
            FOR EACH ROW EXECUTE FUNCTION public.fn_payroll_run_audit_log_immutable();
    END IF;
END $$;

-- ============================================================================
-- LHDN cumulative YTD PCB/MTD: per-employee tax profile and YTD opening balances
-- ============================================================================
CREATE TABLE IF NOT EXISTS public.staff_tax_profiles (
    staff_id BIGINT PRIMARY KEY REFERENCES public.staff_master(staff_id) ON DELETE CASCADE,
    tax_no VARCHAR(40) NOT NULL DEFAULT '',
    marital_status VARCHAR(20) NOT NULL DEFAULT 'Single', -- Single, Married, Divorced, Widowed
    spouse_working BOOLEAN NOT NULL DEFAULT FALSE,
    children_under_18 INT NOT NULL DEFAULT 0,
    children_higher_ed INT NOT NULL DEFAULT 0,
    children_disabled INT NOT NULL DEFAULT 0,
    is_disabled_self BOOLEAN NOT NULL DEFAULT FALSE,
    is_disabled_spouse BOOLEAN NOT NULL DEFAULT FALSE,
    zakat_monthly NUMERIC(12,2) NOT NULL DEFAULT 0.00,
    additional_reliefs_json JSONB NOT NULL DEFAULT '{}'::jsonb,
    updated_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);
ALTER TABLE public.staff_tax_profiles OWNER TO sksb_server;

CREATE TABLE IF NOT EXISTS public.staff_ytd_opening (
    id BIGSERIAL PRIMARY KEY,
    staff_id BIGINT NOT NULL REFERENCES public.staff_master(staff_id) ON DELETE CASCADE,
    company VARCHAR(150) NOT NULL,
    tax_year INT NOT NULL,
    ytd_gross NUMERIC(14,2) NOT NULL DEFAULT 0.00,
    ytd_epf NUMERIC(14,2) NOT NULL DEFAULT 0.00,
    ytd_pcb NUMERIC(14,2) NOT NULL DEFAULT 0.00,
    ytd_zakat NUMERIC(14,2) NOT NULL DEFAULT 0.00,
    ytd_bik NUMERIC(14,2) NOT NULL DEFAULT 0.00,
    months_processed INT NOT NULL DEFAULT 0,
    updated_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (staff_id, company, tax_year)
);
ALTER TABLE public.staff_ytd_opening OWNER TO sksb_server;
