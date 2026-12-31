-- Company registrations migration:
--   Creates public.company_registrations to track company tender registrations / certificates
--   (CIDB, SPKK, STB, SCORE, SPAN, MOF, TCC_LHDN, UPEN, OTHER). Each row belongs to a company
--   (company_master) and may optionally link back to the supporting document in public.company_files.
--   No seed rows are inserted.
-- Idempotent and safe to re-run.

BEGIN;

CREATE TABLE IF NOT EXISTS public.company_registrations (
    registration_id BIGSERIAL PRIMARY KEY,
    company_id      INTEGER      NOT NULL REFERENCES public.company_master(company_id) ON DELETE CASCADE,
    scheme          VARCHAR(30)  NOT NULL,
    grade_or_class  VARCHAR(50),
    sub_codes       TEXT[]       NOT NULL DEFAULT '{}',
    state_scope     VARCHAR(50),
    certificate_no  VARCHAR(100),
    issue_date      DATE,
    expiry_date     DATE,
    status          VARCHAR(20)  NOT NULL DEFAULT 'Active',
    source_file_id  BIGINT       REFERENCES public.company_files(file_id) ON DELETE SET NULL,
    notes           TEXT,
    created_at      TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at      TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CONSTRAINT chk_company_registrations_status CHECK (status IN ('Active', 'Expired', 'Pending', 'Suspended')),
    CONSTRAINT chk_company_registrations_scheme CHECK (scheme IN ('CIDB', 'SPKK', 'STB', 'SCORE', 'SPAN', 'MOF', 'TCC_LHDN', 'UPEN', 'OTHER'))
);

CREATE INDEX IF NOT EXISTS ix_company_registrations_company_scheme
    ON public.company_registrations (company_id, scheme);

CREATE INDEX IF NOT EXISTS ix_company_registrations_expiry_date
    ON public.company_registrations (expiry_date);

COMMIT;
