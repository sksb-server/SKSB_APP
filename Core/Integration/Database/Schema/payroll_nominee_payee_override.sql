-- =============================================================================
-- Payroll nominee / redirected-payee support (idempotent; safe to re-run)
-- Run as sksb_server (or add OWNER TO sksb_server) on sksb_db.
-- Statutory filings (EPF/SOCSO/EIS/PCB/EA) stay under the employee of record;
-- only the bank payout / payslip payee line is redirected.
-- =============================================================================

ALTER TABLE public.staff_employment_history
    ADD COLUMN IF NOT EXISTS is_nominee_spell boolean NOT NULL DEFAULT false,
    ADD COLUMN IF NOT EXISTS skip_attendance_sync boolean NOT NULL DEFAULT false,
    ADD COLUMN IF NOT EXISTS payee_staff_id bigint NULL REFERENCES public.staff_master(staff_id) ON DELETE SET NULL,
    ADD COLUMN IF NOT EXISTS payee_name_override varchar(150) NULL,
    ADD COLUMN IF NOT EXISTS payee_nric_override varchar(40) NULL,
    ADD COLUMN IF NOT EXISTS payee_bank_name_override varchar(80) NULL,
    ADD COLUMN IF NOT EXISTS payee_bank_acct_override varchar(60) NULL,
    ADD COLUMN IF NOT EXISTS payee_override_reason text NULL;

DO $$
BEGIN
    IF NOT EXISTS (SELECT 1 FROM pg_constraint WHERE conname = 'ck_staff_employment_history_payee_override'
                   AND conrelid = 'public.staff_employment_history'::regclass) THEN
        ALTER TABLE public.staff_employment_history
            ADD CONSTRAINT ck_staff_employment_history_payee_override CHECK (
                (NULLIF(BTRIM(payee_name_override), '') IS NULL
                 AND NULLIF(BTRIM(payee_nric_override), '') IS NULL
                 AND NULLIF(BTRIM(payee_bank_name_override), '') IS NULL
                 AND NULLIF(BTRIM(payee_bank_acct_override), '') IS NULL)
                OR
                (NULLIF(BTRIM(payee_name_override), '') IS NOT NULL
                 AND NULLIF(BTRIM(payee_bank_name_override), '') IS NOT NULL
                 AND NULLIF(BTRIM(payee_bank_acct_override), '') IS NOT NULL)
            );
    END IF;
END $$;

ALTER TABLE public.payroll_items
    ADD COLUMN IF NOT EXISTS payee_staff_id bigint NULL REFERENCES public.staff_master(staff_id) ON DELETE SET NULL,
    ADD COLUMN IF NOT EXISTS payee_name_override varchar(150) NULL,
    ADD COLUMN IF NOT EXISTS payee_nric_override varchar(40) NULL;

-- -----------------------------------------------------------------------------
-- TEMPLATE (commented out): HR to update Deenia (staff_id = 8, Pipesmore Sdn. Bhd.)
-- once the actual recipient's details are provided. Do NOT leave 'verify DB error'
-- or any placeholder text in these columns.
-- -----------------------------------------------------------------------------
-- UPDATE public.staff_employment_history
--    SET is_nominee_spell = true,
--        skip_attendance_sync = true,
--        payee_staff_id = NULL,                       -- or the recipient's staff_id if they are staff
--        payee_name_override = '<recipient full name>',
--        payee_nric_override = '<recipient NRIC/passport>',
--        payee_bank_name_override = '<recipient bank>',
--        payee_bank_acct_override = '<recipient account no>',
--        payee_override_reason = '<reason / approval reference>',
--        updated_at = CURRENT_TIMESTAMP
--  WHERE staff_id = 8
--    AND company = 'Pipesmore Sdn. Bhd.'
--    AND effective_to IS NULL;
