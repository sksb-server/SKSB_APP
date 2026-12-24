-- =============================================================================
-- Company Manager migration (idempotent). Run on sksb_db AS sksb_server (or SET ROLE sksb_server first)
-- so Release clients' EnsureSchema() never hits 42501. Mirrors ServerDispatcher.EnsureCompanySchema.
-- vehicle_workshops is NOT dropped (kept read-only until the migration is verified).
-- =============================================================================
BEGIN;

ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS updated_at      TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS default_sql_account_project VARCHAR(80);
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS ar_code         VARCHAR(40);
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS ap_code         VARCHAR(40);
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS is_internal     BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS is_customer     BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS is_supplier     BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS is_workshop     BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS is_active       BOOLEAN NOT NULL DEFAULT TRUE;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS category        VARCHAR(120)  NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS brn             VARCHAR(60)   NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS tin             VARCHAR(60)   NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS contact_person  VARCHAR(160)  NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS phone_primary   VARCHAR(80)   NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS phone_secondary VARCHAR(80)   NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS email           VARCHAR(160)  NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS address         TEXT          NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS postcode        VARCHAR(20)   NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS city            VARCHAR(80)   NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS state           VARCHAR(80)   NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS credit_term     VARCHAR(40)   NOT NULL DEFAULT '';
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS credit_limit    NUMERIC(15,2) NOT NULL DEFAULT 0;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS ar_outstanding  NUMERIC(15,2) NOT NULL DEFAULT 0;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS ap_outstanding  NUMERIC(15,2) NOT NULL DEFAULT 0;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS last_txn_date   DATE;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS erp_synced_at   TIMESTAMPTZ;
ALTER TABLE public.company_master ADD COLUMN IF NOT EXISTS notes           TEXT          NOT NULL DEFAULT '';

-- Existing rows (IDs 1-14) are the SKSB group companies: preserved intact, flagged internal + active.
UPDATE public.company_master
SET is_internal = TRUE, is_active = TRUE
WHERE company_id BETWEEN 1 AND 14
  AND (is_internal IS DISTINCT FROM TRUE OR is_active IS DISTINCT FROM TRUE);

CREATE UNIQUE INDEX IF NOT EXISTS ux_company_master_ar_code
    ON public.company_master (ar_code) WHERE COALESCE(ar_code, '') <> '';
CREATE UNIQUE INDEX IF NOT EXISTS ux_company_master_ap_code
    ON public.company_master (ap_code) WHERE COALESCE(ap_code, '') <> '';
CREATE INDEX IF NOT EXISTS ix_company_master_internal_active ON public.company_master (is_internal, is_active);
CREATE INDEX IF NOT EXISTS ix_company_master_workshop_active ON public.company_master (is_workshop, is_active);

CREATE TABLE IF NOT EXISTS public.company_bank_accounts (
    id           BIGSERIAL PRIMARY KEY,
    company_id   BIGINT       NOT NULL REFERENCES public.company_master(company_id) ON DELETE CASCADE,
    source_role  VARCHAR(16)  NOT NULL,            -- 'AR' | 'AP'
    erp_code     VARCHAR(40)  NOT NULL,
    bank_name    VARCHAR(120) NOT NULL DEFAULT '',
    account_no   VARCHAR(80)  NOT NULL,
    account_name VARCHAR(160) NOT NULL DEFAULT '',
    is_active    BOOLEAN      NOT NULL DEFAULT TRUE,
    updated_at   TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_company_bank_accounts_key
    ON public.company_bank_accounts (company_id, source_role, account_no);

-- vehicle_workshops -> company_master (idempotent; the source table is left untouched).
DO $mig$
BEGIN
    IF to_regclass('public.vehicle_workshops') IS NOT NULL THEN
        -- 1. Match existing companies by legal name: flag as workshop, fill only EMPTY fields.
        UPDATE public.company_master c
        SET is_workshop    = TRUE,
            is_active      = TRUE,
            address        = CASE WHEN COALESCE(c.address, '') = ''         THEN COALESCE(w.workshop_address, '')  ELSE c.address END,
            contact_person = CASE WHEN COALESCE(c.contact_person, '') = ''  THEN COALESCE(w.workshop_owner, '')    ELSE c.contact_person END,
            phone_primary  = CASE WHEN COALESCE(c.phone_primary, '') = ''   THEN COALESCE(w.primary_contact, '')   ELSE c.phone_primary END,
            phone_secondary= CASE WHEN COALESCE(c.phone_secondary, '') = '' THEN COALESCE(w.secondary_contact, '') ELSE c.phone_secondary END,
            updated_at     = CURRENT_TIMESTAMP
        FROM public.vehicle_workshops w
        WHERE UPPER(TRIM(c.legal_company_name)) = UPPER(TRIM(w.workshop_name))
          AND COALESCE(TRIM(w.workshop_name), '') <> ''
          AND (c.is_workshop IS DISTINCT FROM TRUE
               OR COALESCE(c.address, '') = '' OR COALESCE(c.contact_person, '') = ''
               OR COALESCE(c.phone_primary, '') = '' OR COALESCE(c.phone_secondary, '') = '');

        -- 2. Insert unmatched workshops with fresh IDs (>= 101, never colliding with 1-14 or existing rows).
        INSERT INTO public.company_master
            (company_id, legal_company_name, short_company_name, is_workshop, is_active,
             address, contact_person, phone_primary, phone_secondary, updated_at)
        SELECT (SELECT GREATEST(COALESCE(MAX(company_id), 0), 100) FROM public.company_master) + ROW_NUMBER() OVER (ORDER BY n.name),
               n.name, LEFT(n.name, 128), TRUE, TRUE,
               n.address, n.owner, n.p1, n.p2, CURRENT_TIMESTAMP
        FROM (
            SELECT DISTINCT ON (UPPER(TRIM(w.workshop_name)))
                   TRIM(w.workshop_name) AS name,
                   COALESCE(w.workshop_address, '')  AS address,
                   COALESCE(w.workshop_owner, '')    AS owner,
                   COALESCE(w.primary_contact, '')   AS p1,
                   COALESCE(w.secondary_contact, '') AS p2
            FROM public.vehicle_workshops w
            WHERE COALESCE(TRIM(w.workshop_name), '') <> ''
              AND NOT EXISTS (SELECT 1 FROM public.company_master c
                              WHERE UPPER(TRIM(c.legal_company_name)) = UPPER(TRIM(w.workshop_name)))
            ORDER BY UPPER(TRIM(w.workshop_name)), w.workshop_id
        ) n;
    END IF;
END
$mig$;

COMMIT;
