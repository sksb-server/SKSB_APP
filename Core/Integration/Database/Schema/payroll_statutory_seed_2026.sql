-- =========================================================================
-- payroll_statutory_seed_2026.sql
-- Malaysian statutory payroll seed (EPF / SOCSO / EIS / PCB) + pay-code flag fixes.
-- Idempotent: safe to re-run (UPDATEs are absolute; INSERTs use ON CONFLICT DO UPDATE).
-- Empirically verified against 178 real Sept & Nov 2026 SQL Payroll payslips.
-- =========================================================================

-- UL (Unpaid Leave) reduces all statutory wage bases.
UPDATE public.payroll_pay_codes SET is_epf_applicable = true, is_socso_applicable = true, is_eis_applicable = true, is_pcb_applicable = true WHERE pay_code = 'UL';

-- COMM excluded from EPF wages (verified: BALU, PIRAKASH, ANPALAGAN, TAN CHI KEONG 2026 payslips).
UPDATE public.payroll_pay_codes SET is_epf_applicable = false WHERE pay_code = 'COMM';

INSERT INTO public.payroll_statutory_configs (scheme, residency_group, effective_from, effective_to, params, remarks)
VALUES
 ('EPF',   'LOCAL_UNDER_60', '2025-10-01', NULL, '{"ee_rate":0.11,"er_rate_low":0.13,"er_rate_high":0.12,"high_threshold":5000,"min_wage":10,"bracket_step_low":20,"bracket_step_high":100}'::jsonb, 'EPF local under 60'),
 ('EPF',   'LOCAL_60_PLUS',  '2025-10-01', NULL, '{"ee_rate":0.00,"er_rate_low":0.04,"er_rate_high":0.04,"high_threshold":5000,"min_wage":10,"bracket_step_low":20,"bracket_step_high":100,"note":"ee_rate overridable per employee (e.g. 0.11)"}'::jsonb, 'EPF local 60+'),
 ('EPF',   'FOREIGN',        '2025-10-01', NULL, '{"ee_rate":0.02,"er_rate_low":0.02,"er_rate_high":0.02,"high_threshold":5000,"min_wage":10,"bracket_step_low":20,"bracket_step_high":100}'::jsonb, 'EPF foreign worker'),
 ('SOCSO', 'LOCAL_UNDER_60', '2026-01-01', NULL, '{"category":1,"ee_rate":0.0125,"er_rate":0.0175,"wage_ceiling":6000,"max_assumed_wage":5950,"er_half_down_5sen":true}'::jsonb, 'SOCSO category 1'),
 ('SOCSO', 'FOREIGN',        '2026-01-01', NULL, '{"category":1,"ee_rate":0.0125,"er_rate":0.0175,"wage_ceiling":6000,"max_assumed_wage":5950,"er_half_down_5sen":true}'::jsonb, 'SOCSO category 1 (foreign)'),
 ('SOCSO', 'LOCAL_60_PLUS',  '2026-01-01', NULL, '{"category":2,"ee_rate":0.0075,"er_rate":0.0125,"wage_ceiling":6000,"max_assumed_wage":5950,"er_half_down_5sen":false}'::jsonb, 'SOCSO category 2'),
 ('EIS',   'LOCAL_UNDER_60', '2024-10-01', NULL, '{"ee_rate":0.002,"er_rate":0.002,"wage_ceiling":6000,"max_assumed_wage":5950,"max_contribution":11.90}'::jsonb, 'EIS local under 60'),
 ('EIS',   'LOCAL_60_PLUS',  '2024-10-01', NULL, '{"ee_rate":0.0,"er_rate":0.0,"exempt":true}'::jsonb, 'EIS exempt 60+'),
 ('EIS',   'FOREIGN',        '2024-10-01', NULL, '{"ee_rate":0.0,"er_rate":0.0,"exempt":true}'::jsonb, 'EIS exempt foreign'),
 ('PCB',   'RESIDENT',       '2024-01-01', NULL, '{"personal_relief":9000,"epf_relief_cap":4000,"spouse_relief":4000,"child_relief":2000,"rebate_threshold":35000,"rebate_amount":400,"bands":[[5000,0.00],[20000,0.01],[35000,0.03],[50000,0.06],[70000,0.11],[100000,0.19],[400000,0.25],[600000,0.26],[2000000,0.28],[999999999,0.30]]}'::jsonb, 'PCB resident annualized')
ON CONFLICT (scheme, residency_group, effective_from)
DO UPDATE SET params = EXCLUDED.params, remarks = EXCLUDED.remarks, updated_at = CURRENT_TIMESTAMP;
