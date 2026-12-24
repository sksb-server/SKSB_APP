-- Company Manager links migration (idempotent). Run as sksb_server.
-- Does NOT drop vehicle_workshops, vehicle_insurance_companies or lookup_fuel_companies.
BEGIN;

DO $$
BEGIN
    IF NOT EXISTS (SELECT 1 FROM pg_constraint WHERE conname = 'fk_project_master_company') THEN
        ALTER TABLE public.project_master ADD CONSTRAINT fk_project_master_company
            FOREIGN KEY (company_id) REFERENCES public.company_master(company_id) ON UPDATE CASCADE;
    END IF;
    IF NOT EXISTS (SELECT 1 FROM pg_constraint WHERE conname = 'fk_airselangor_ijobs_company') THEN
        ALTER TABLE public.airselangor_ijobs ADD CONSTRAINT fk_airselangor_ijobs_company
            FOREIGN KEY (company_id) REFERENCES public.company_master(company_id) ON UPDATE CASCADE;
    END IF;
    IF NOT EXISTS (SELECT 1 FROM pg_constraint WHERE conname = 'fk_daily_dispatch_templates_company') THEN
        ALTER TABLE public.daily_dispatch_templates ADD CONSTRAINT fk_daily_dispatch_templates_company
            FOREIGN KEY (company_id) REFERENCES public.company_master(company_id) ON UPDATE CASCADE;
    END IF;
    IF NOT EXISTS (SELECT 1 FROM pg_constraint WHERE conname = 'fk_user_pic_scopes_company') THEN
        ALTER TABLE public.user_pic_scopes ADD CONSTRAINT fk_user_pic_scopes_company
            FOREIGN KEY (company_id) REFERENCES public.company_master(company_id) ON UPDATE CASCADE;
    END IF;
END $$;

-- Copy insurer contact details into company_master (id 393) only where the target is blank.
UPDATE public.company_master cm
SET phone_primary   = CASE WHEN COALESCE(NULLIF(TRIM(cm.phone_primary), ''), '') = ''
                           THEN COALESCE(NULLIF(TRIM(vic.company_contact_number), ''), cm.phone_primary) ELSE cm.phone_primary END,
    address         = CASE WHEN COALESCE(NULLIF(TRIM(cm.address), ''), '') = ''
                           THEN COALESCE(NULLIF(TRIM(vic.company_address), ''), cm.address) ELSE cm.address END,
    contact_person  = CASE WHEN COALESCE(NULLIF(TRIM(cm.contact_person), ''), '') = ''
                           THEN COALESCE(NULLIF(TRIM(vic.insurance_agent), ''), cm.contact_person) ELSE cm.contact_person END,
    phone_secondary = CASE WHEN COALESCE(NULLIF(TRIM(cm.phone_secondary), ''), '') = ''
                           THEN COALESCE(NULLIF(TRIM(vic.agent_contact_number), ''), cm.phone_secondary) ELSE cm.phone_secondary END,
    updated_at      = CURRENT_TIMESTAMP
FROM public.vehicle_insurance_companies vic
WHERE cm.company_id = 393
  AND UPPER(TRIM(vic.insurance_company)) = 'LIBERTY GENERAL INSURANCE BERHAD'
  AND (   (COALESCE(NULLIF(TRIM(cm.phone_primary), ''), '') = ''  AND COALESCE(NULLIF(TRIM(vic.company_contact_number), ''), '') <> '')
       OR (COALESCE(NULLIF(TRIM(cm.address), ''), '') = ''        AND COALESCE(NULLIF(TRIM(vic.company_address), ''), '') <> '')
       OR (COALESCE(NULLIF(TRIM(cm.contact_person), ''), '') = '' AND COALESCE(NULLIF(TRIM(vic.insurance_agent), ''), '') <> '')
       OR (COALESCE(NULLIF(TRIM(cm.phone_secondary), ''), '') = '' AND COALESCE(NULLIF(TRIM(vic.agent_contact_number), ''), '') <> ''));

COMMIT;
