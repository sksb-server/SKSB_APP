-- ============================================================================
-- payroll_hr_salary_cleanup_2026.sql
-- Backfills 6 confirmed 2026 salary diffs into public.staff_salaries.
-- Idempotent: ON CONFLICT (staff_id, effective_date, salary_basis, salary_rate) DO NOTHING.
-- No schema changes; INSERT only.
--
-- INTENTIONALLY OMITTED (pending HR confirmation):
--   * MUHAMMAD RAMLEE BIN ABDULLAH (staff_id = 37)
--   * DEENIA BINTI ZULKEFLY        (staff_id = 8)
--
-- "No Source" rule: source_file_id = NULL, review_status = 'Pending_Review'.
-- ============================================================================
BEGIN;

INSERT INTO public.staff_salaries
    (staff_id, employment_id, effective_date, salary_before, salary_before_basis,
     salary_basis, salary_rate, remarks, source_file_id, review_status, review_reason)
SELECT
    v.staff_id,
    (SELECT eh.employment_id
       FROM public.staff_employment_history eh
      WHERE eh.staff_id = v.staff_id
        AND eh.effective_from <= v.effective_date
        AND (eh.effective_to IS NULL OR eh.effective_to >= v.effective_date)
      ORDER BY eh.effective_from DESC
      LIMIT 1),
    v.effective_date, v.salary_before, v.salary_before_basis,
    v.salary_basis, v.salary_rate, v.remarks,
    NULL,
    'Pending_Review',
    'Backfilled from 2026 golden baseline payslips; attach signed increment/contract letter to approve.'
FROM (VALUES
    (81,  DATE '2026-01-01', 55000.00, 'Monthly', 'Monthly', 100000.00, '2026 baseline cleanup (Sep & Nov payslips show RM 100,000.00).'),
    (82,  DATE '2026-11-01', 55000.00, 'Monthly', 'Monthly',  65000.00, '2026 baseline cleanup (Sep RM 55,000.00 -> Nov RM 65,000.00; verify exact effective date).'),
    (15,  DATE '2026-01-01',  2340.00, 'Monthly', 'Daily',       90.00, '2026 baseline cleanup (paid Daily RM 90/day: Sep 24x90=RM 2,160, Nov 25x90=RM 2,250).'),
    (1,   DATE '2026-01-01',  5000.00, 'Monthly', 'Monthly',   6000.00, '2026 baseline cleanup (Sep & Nov payslips show RM 6,000.00).'),
    (291, DATE '2026-01-01',  3500.00, 'Monthly', 'Monthly',   4000.00, '2026 baseline cleanup (Sep & Nov payslips show RM 4,000.00).'),
    (152, DATE '2026-01-01', 10000.00, 'Monthly', 'Monthly',      0.00, '2026 baseline cleanup (Sep & Nov payslips show RM 0.00 basic; confirm inactive/unpaid status).')
) AS v(staff_id, effective_date, salary_before, salary_before_basis, salary_basis, salary_rate, remarks)
ON CONFLICT (staff_id, effective_date, salary_basis, salary_rate) DO NOTHING;

COMMIT;

-- Verification (run manually in pgAdmin):
-- SELECT staff_id, employment_id, effective_date, salary_before, salary_before_basis,
--        salary_basis, salary_rate, review_status, source_file_id, remarks
--   FROM public.staff_salaries
--  WHERE staff_id IN (81, 82, 15, 1, 291, 152)
--    AND effective_date >= DATE '2026-01-01'
--  ORDER BY staff_id, effective_date;
