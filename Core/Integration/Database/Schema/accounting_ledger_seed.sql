-- =============================================================================
-- Accounting Ledger seed, Phase 0. Run AFTER accounting_ledger_schema.sql, AS sksb_server
-- (or SET ROLE sksb_server first). Safe to re-run: every insert is ON CONFLICT DO NOTHING.
-- =============================================================================
BEGIN;

-- Per-company settings for internal active companies
INSERT INTO public.accounting_company_settings (company_id, fiscal_year_start_month, cutover_date)
SELECT c.company_id, 4, DATE '2027-04-01'
FROM public.company_master c
WHERE c.is_internal = TRUE AND c.is_active = TRUE
ON CONFLICT DO NOTHING;

-- Document sequences per internal active company
INSERT INTO public.accounting_doc_sequences (company_id, doc_type, prefix, next_number, padding)
SELECT c.company_id, v.doc_type, v.prefix, v.next_number, v.padding
FROM public.company_master c
CROSS JOIN (VALUES
    ('PV', 'PV-', 1, 0),
    ('OR', 'OR-', 1, 0),
    ('CF', 'CF-', 1, 0),
    ('IV', 'IV-', 1, 0),
    ('PI', 'PI-', 1, 0),
    ('CN', 'CN-', 1, 0),
    ('DN', 'DN-', 1, 0),
    ('JV', 'JV-', 1, 0)
) AS v(doc_type, prefix, next_number, padding)
WHERE c.is_internal = TRUE AND c.is_active = TRUE
ON CONFLICT DO NOTHING;

-- Malaysian tax codes
INSERT INTO public.accounting_tax_codes (tax_code, description, tax_type, rate_pct) VALUES
    ('ST-6',  'Service Tax 6%',      'SERVICE_TAX',  6),
    ('ST-8',  'Service Tax 8%',      'SERVICE_TAX',  8),
    ('SL-5',  'Sales Tax 5%',        'SALES_TAX',    5),
    ('SL-10', 'Sales Tax 10%',       'SALES_TAX',    10),
    ('ES',    'Exempt Supply',       'EXEMPT',       0),
    ('ZR',    'Zero Rated',          'ZERO',         0),
    ('OS',    'Out of Scope',        'OUT_OF_SCOPE', 0)
ON CONFLICT DO NOTHING;

-- Feature flag (only when app.settings exists)
DO $$
BEGIN
    IF to_regclass('app.settings') IS NOT NULL THEN
        INSERT INTO app.settings (setting_key, setting_value)
        VALUES ('accounting_backend', 'sqlacc')
        ON CONFLICT DO NOTHING;
    END IF;
END $$;

-- -----------------------------------------------------------------------------
-- Reference templates for public.accounting_gl_mappings (COMMENTED OUT).
-- They fail the (company_id, gl_code) FK until accounting_accounts is imported from
-- SQL Accounting. Uncomment per company after import and adjust GL codes.
-- -----------------------------------------------------------------------------
-- INSERT INTO public.accounting_gl_mappings (company_id, mapping_key, gl_code, notes) VALUES
--     (:company_id, 'VEHICLE_REPAIR_PARENT',  '906-000', 'Vehicle repair parent'),
--     (:company_id, 'VEHICLE_UPKEEP_PARENT',  '960-000', 'Vehicle upkeep parent'),
--     (:company_id, 'VEHICLE_ASSET_PARENT',   '200-400', 'Vehicle asset parent'),
--     (:company_id, 'PAYROLL_SALARY_EXP',     '<gl>', 'Salary expense'),
--     (:company_id, 'PAYROLL_OT_EXP',         '<gl>', 'Overtime expense'),
--     (:company_id, 'PAYROLL_ALLOWANCE_EXP',  '<gl>', 'Allowance expense'),
--     (:company_id, 'PAYROLL_EPF_ER_EXP',     '<gl>', 'EPF employer expense'),
--     (:company_id, 'PAYROLL_SOCSO_ER_EXP',   '<gl>', 'SOCSO employer expense'),
--     (:company_id, 'PAYROLL_EIS_ER_EXP',     '<gl>', 'EIS employer expense'),
--     (:company_id, 'PAYROLL_HRDF_ER_EXP',    '<gl>', 'HRDF employer expense'),
--     (:company_id, 'PAYROLL_NET_PAYABLE',    '<gl>', 'Net salary payable'),
--     (:company_id, 'PAYROLL_EPF_PAYABLE',    '<gl>', 'EPF payable'),
--     (:company_id, 'PAYROLL_SOCSO_PAYABLE',  '<gl>', 'SOCSO payable'),
--     (:company_id, 'PAYROLL_EIS_PAYABLE',    '<gl>', 'EIS payable'),
--     (:company_id, 'PAYROLL_HRDF_PAYABLE',   '<gl>', 'HRDF payable'),
--     (:company_id, 'PAYROLL_PCB_PAYABLE',    '<gl>', 'PCB (MTD) payable')
-- ON CONFLICT DO NOTHING;

COMMIT;
