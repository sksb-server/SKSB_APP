-- Payroll tax foundation (idempotent): additional remuneration flag, non-resident tax flag, non-resident PCB config.
-- Run as sksb_server (owner) so Release clients never hit 42501.

ALTER TABLE public.payroll_pay_codes
    ADD COLUMN IF NOT EXISTS is_additional_remuneration BOOLEAN NOT NULL DEFAULT FALSE;

UPDATE public.payroll_pay_codes
   SET is_additional_remuneration = TRUE
 WHERE pay_code IN ('BONUS', 'DIR_FEE') AND is_additional_remuneration = FALSE;

ALTER TABLE public.staff_tax_profiles
    ADD COLUMN IF NOT EXISTS is_tax_non_resident BOOLEAN NOT NULL DEFAULT FALSE;

INSERT INTO public.payroll_statutory_configs (scheme, residency_group, effective_from, effective_to, params, remarks)
VALUES ('PCB', 'NON_RESIDENT', DATE '2024-01-01', NULL, '{"flat_rate": 0.30}'::jsonb, 'Non-resident flat-rate PCB (30%, no reliefs/rebates)')
ON CONFLICT (scheme, residency_group, effective_from) DO NOTHING;
