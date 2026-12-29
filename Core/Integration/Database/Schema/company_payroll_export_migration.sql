-- =============================================================================
-- Company Master statutory & bank export columns migration (idempotent).
-- Run on sksb_db AS sksb_server (or SET ROLE sksb_server first).
-- =============================================================================
BEGIN;

ALTER TABLE public.company_master
    ADD COLUMN IF NOT EXISTS hrdf_exempt       BOOLEAN     NOT NULL DEFAULT FALSE,
    ADD COLUMN IF NOT EXISTS epf_employer_no   VARCHAR(32),
    ADD COLUMN IF NOT EXISTS socso_employer_no VARCHAR(32),
    ADD COLUMN IF NOT EXISTS eis_employer_no   VARCHAR(32),
    ADD COLUMN IF NOT EXISTS lhdn_employer_no  VARCHAR(32),
    ADD COLUMN IF NOT EXISTS hrdf_employer_no  VARCHAR(32),
    ADD COLUMN IF NOT EXISTS bank_code         VARCHAR(16);

ALTER TABLE public.company_master OWNER TO sksb_server;

COMMIT;
