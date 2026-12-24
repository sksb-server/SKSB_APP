-- Company Manager v2 migration:
--   1. Add file-driven document_path + review_status/reviewed_by/reviewed_at to public.company_master.
--   2. Auto-approve existing internal companies (is_internal = TRUE).
--   3. Default existing workshops' category to 'Workshop' when blank (so Vendors tab categorises them cleanly).
--   4. Add is_primary, proof_file_path, review_status/reviewed_by/reviewed_at to public.company_bank_accounts.
--   5. Enforce at most one active primary bank account per company.
-- Idempotent and safe to re-run.

BEGIN;

-- 1. company_master: document attachment + review workflow
ALTER TABLE public.company_master
    ADD COLUMN IF NOT EXISTS document_path TEXT NOT NULL DEFAULT '',
    ADD COLUMN IF NOT EXISTS review_status VARCHAR(30) NOT NULL DEFAULT 'Pending_Review',
    ADD COLUMN IF NOT EXISTS reviewed_by   VARCHAR(100) NOT NULL DEFAULT '',
    ADD COLUMN IF NOT EXISTS reviewed_at   TIMESTAMPTZ NULL;

-- 2. Auto-approve existing internal companies
UPDATE public.company_master
SET review_status = 'Approved',
    reviewed_by   = 'migration',
    reviewed_at   = CURRENT_TIMESTAMP
WHERE is_internal = TRUE
  AND COALESCE(TRIM(reviewed_by), '') = ''
  AND review_status = 'Pending_Review';

-- 3. Tag existing workshops with Category = 'Workshop' if blank
UPDATE public.company_master
SET category = 'Workshop'
WHERE is_workshop = TRUE
  AND COALESCE(TRIM(category), '') = '';

-- 4. company_bank_accounts: primary flag, proof document, and review workflow
ALTER TABLE public.company_bank_accounts
    ADD COLUMN IF NOT EXISTS is_primary      BOOLEAN NOT NULL DEFAULT FALSE,
    ADD COLUMN IF NOT EXISTS proof_file_path TEXT NOT NULL DEFAULT '',
    ADD COLUMN IF NOT EXISTS review_status   VARCHAR(30) NOT NULL DEFAULT 'Pending_Review',
    ADD COLUMN IF NOT EXISTS reviewed_by     VARCHAR(100) NOT NULL DEFAULT '',
    ADD COLUMN IF NOT EXISTS reviewed_at     TIMESTAMPTZ NULL;

-- 5. At most one active primary bank account per company
CREATE UNIQUE INDEX IF NOT EXISTS ux_company_bank_accounts_one_primary
    ON public.company_bank_accounts (company_id)
    WHERE is_primary = TRUE AND is_active = TRUE;

COMMIT;
