-- Company Manager resource ownership & sharing migration (Step 1):
--   1. vehicle_master: owner_company_id (nullable FK to company_master) + sharing_scope ('Shared' | 'Exclusive').
--   2. inventory_tools: sharing_scope added (owner_company_id already exists as BIGINT NULL).
--   3. staff_master: company_id (nullable FK to company_master) + sharing_scope.
--   4. Safe backfill of staff_master.company_id from the legacy company name text. Exact (trimmed,
--      case-insensitive) legal/short name matches only. Blank rows and non-matching external entities
--      (e.g. CLAB) are left NULL rather than guessed.
-- Idempotent and safe to re-run.

BEGIN;

-- 1. vehicle_master: owner + sharing scope
ALTER TABLE public.vehicle_master
    ADD COLUMN IF NOT EXISTS owner_company_id BIGINT NULL REFERENCES public.company_master(company_id) ON DELETE SET NULL,
    ADD COLUMN IF NOT EXISTS sharing_scope    VARCHAR(20) NOT NULL DEFAULT 'Shared';

DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conname = 'chk_vehicle_master_sharing_scope'
          AND conrelid = 'public.vehicle_master'::regclass
    ) THEN
        ALTER TABLE public.vehicle_master
            ADD CONSTRAINT chk_vehicle_master_sharing_scope
            CHECK (sharing_scope IN ('Shared', 'Exclusive'));
    END IF;
END $$;

CREATE INDEX IF NOT EXISTS ix_vehicle_master_owner_company_id
    ON public.vehicle_master (owner_company_id);

-- 2. inventory_tools: sharing scope (owner_company_id already exists)
ALTER TABLE public.inventory_tools
    ADD COLUMN IF NOT EXISTS sharing_scope VARCHAR(20) NOT NULL DEFAULT 'Shared';

DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conname = 'chk_inventory_tools_sharing_scope'
          AND conrelid = 'public.inventory_tools'::regclass
    ) THEN
        ALTER TABLE public.inventory_tools
            ADD CONSTRAINT chk_inventory_tools_sharing_scope
            CHECK (sharing_scope IN ('Shared', 'Exclusive'));
    END IF;
END $$;

CREATE INDEX IF NOT EXISTS ix_inventory_tools_owner_company_id
    ON public.inventory_tools (owner_company_id);

-- 3. staff_master: company link + sharing scope
ALTER TABLE public.staff_master
    ADD COLUMN IF NOT EXISTS company_id    BIGINT NULL REFERENCES public.company_master(company_id) ON DELETE SET NULL,
    ADD COLUMN IF NOT EXISTS sharing_scope VARCHAR(20) NOT NULL DEFAULT 'Shared';

DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conname = 'chk_staff_master_sharing_scope'
          AND conrelid = 'public.staff_master'::regclass
    ) THEN
        ALTER TABLE public.staff_master
            ADD CONSTRAINT chk_staff_master_sharing_scope
            CHECK (sharing_scope IN ('Shared', 'Exclusive'));
    END IF;
END $$;

CREATE INDEX IF NOT EXISTS ix_staff_master_company_id
    ON public.staff_master (company_id);

-- 4. Safe backfill: exact (trimmed, case-insensitive) name matches only.
--    Blank rows and non-matching external entities (e.g. CLAB) stay NULL.
UPDATE public.staff_master s
SET company_id = c.company_id
FROM public.company_master c
WHERE s.company_id IS NULL
  AND COALESCE(TRIM(s.company), '') <> ''
  AND (LOWER(TRIM(s.company)) = LOWER(TRIM(c.legal_company_name))
       OR LOWER(TRIM(s.company)) = LOWER(TRIM(c.short_company_name)));

COMMIT;
