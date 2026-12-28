-- Phase 3 Payroll schema tweaks (safe/idempotent).
-- Adds optional per-spell EPF employee rate override (e.g. 60+ staff opting into 11% EE)
-- and optional employment_id linkage on staff_salaries.

ALTER TABLE public.staff_employment_history
    ADD COLUMN IF NOT EXISTS epf_ee_rate_override NUMERIC(6,4) NULL;

DO $$
BEGIN
    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint WHERE conname = 'ck_staff_employment_history_epf_override'
    ) THEN
        ALTER TABLE public.staff_employment_history
            ADD CONSTRAINT ck_staff_employment_history_epf_override
            CHECK (epf_ee_rate_override IS NULL OR (epf_ee_rate_override >= 0 AND epf_ee_rate_override <= 1));
    END IF;
END $$;

ALTER TABLE public.staff_salaries
    ADD COLUMN IF NOT EXISTS employment_id BIGINT NULL
        REFERENCES public.staff_employment_history(employment_id) ON DELETE SET NULL;

CREATE INDEX IF NOT EXISTS ix_staff_salaries_staff_emp_eff
    ON public.staff_salaries (staff_id, employment_id, effective_date DESC, salary_id DESC);

-- Optional seed for verified 60+ staff who elect 11% EPF EE on 2026 payslips
-- (review before uncommenting if any override changed):
-- UPDATE public.staff_employment_history h
-- SET epf_ee_rate_override = 0.1100, updated_at = CURRENT_TIMESTAMP
-- FROM public.staff_master m
-- WHERE m.staff_id = h.staff_id
--   AND h.effective_to IS NULL
--   AND UPPER(m.staff_name) IN ('DZULKARNAIN BIN ADNAN', 'YAP HOOI TECK');
