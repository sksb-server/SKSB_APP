-- Idempotent backfill for cross-company employment spells discovered in G:\Fiza_ADMIN_HR\2025-2026\SALARY\*\PAYSLIP\
-- Keeps permanent staff_id; sets source_file_id = NULL, review_status = 'Pending', review_reason = 'No Source'.

-- 1) DEENIA BINTI ZULKEFLY (staff_id = 8): appears in both SKSB and PMSB payslips (2025/01 - 2026/11).
--    Kept flagged for HR review/cleanup via error flagging rather than silently merging.
INSERT INTO public.staff_employment_history
    (staff_id, company, payroll_emp_code, department, job_title, effective_from, effective_to, reason, source_file_id, review_status, review_reason)
SELECT
    8, 'Pipesmore Sdn. Bhd.', NULL, h.department, h.job_title,
    DATE '2025-01-01', NULL,
    'Concurrent dual-company payslips detected in 2025-2026 archive (verify DB error)',
    NULL, 'Pending', 'Needs Review: Concurrent dual-company overlap (No Source)'
FROM public.staff_employment_history h
WHERE h.staff_id = 8
  AND h.company = 'Seleksi Kekal Sdn. Bhd.'
  AND NOT EXISTS (
      SELECT 1 FROM public.staff_employment_history x
      WHERE x.staff_id = 8 AND x.company = 'Pipesmore Sdn. Bhd.'
  )
LIMIT 1;

-- Verify multi-company / dual-company staff
SELECT h.staff_id, m.staff_name, h.employment_id, h.company,
       h.effective_from, h.effective_to, h.reason, h.review_status,
       (h.source_file_id IS NULL) AS no_source
FROM public.staff_employment_history h
JOIN public.staff_master m ON m.staff_id = h.staff_id
WHERE h.staff_id IN (
    SELECT staff_id FROM public.staff_employment_history
    GROUP BY staff_id HAVING COUNT(DISTINCT company) > 1
)
ORDER BY h.staff_id, h.effective_from;
