-- Phase 4: seed recurring fixed ALLOW rows verified identical across the 9-SEPT and 11-NOV 2026 payroll PDFs.
-- Idempotent (skips any staff/company that already has a recurring ALLOW row). Run manually as sksb_server.
-- All rows are saved Pending / No Source and cannot be approved until a source is attached.
--
-- Intentionally EXCLUDED (non-constant allowances between the two PDFs):
--   CHEN KUM WAH               (76)  : Sept 260.00 / Nov 240.00
--   MOHD HIDAYAT BIN ABD GHANI (86)  : Sept 658.00 / Nov 568.00
--   NARMATHA A/P VASADAN       (282) : Sept 25.05 one-off
-- NOTE: DEENIA BINTI ZULKEFLY (8) has a known dual-company DB error flag - HR to review.

INSERT INTO public.payroll_adjustments
    (staff_id, employment_id, company, pay_year, pay_month, pay_code, description, units, rate, amount,
     is_recurring, effective_from, effective_to, source_claim_id, source_file_id, review_status, review_reason, created_by)
SELECT v.staff_id,
       (SELECT eh.employment_id FROM public.staff_employment_history eh
         WHERE eh.staff_id = v.staff_id AND eh.company = v.company AND eh.effective_to IS NULL
         ORDER BY eh.effective_from DESC LIMIT 1),
       v.company, NULL, NULL, 'ALLOW', 'Recurring fixed allowance (2026 PDF baseline)', 1, v.amount, v.amount,
       TRUE, DATE '2025-01-01', NULL, NULL, NULL, 'Pending', 'No Source (PDF baseline recurring allowance)', 'seed_2026_baseline'
FROM (VALUES
    (64,  'Call Times Engineering Sdn. Bhd.', 500.00),   -- SLAMET ZAELANI
    (21,  'Pipesmore Sdn. Bhd.',             1000.00),   -- HENI WIGIANTO
    (1,   'Pipesmore Sdn. Bhd.',             1610.00),   -- LEE YUAN LI
    (291, 'Pipesmore Sdn. Bhd.',             1610.00),   -- NUR FARHANA BINTI MOHD JEFRI
    (8,   'Seleksi Kekal Sdn. Bhd.',         1610.00),   -- DEENIA BINTI ZULKEFLY (dual-company flag)
    (6,   'Seleksi Kekal Sdn. Bhd.',         1610.00),   -- IKA FAHLEHEEN BINTI HAIRUL ANUAR
    (99,  'Seleksi Kekal Sdn. Bhd.',         1000.00),   -- LEE CHYI
    (35,  'Seleksi Kekal Sdn. Bhd.',          300.00),   -- LEE KENG YONG
    (114, 'Seleksi Kekal Sdn. Bhd.',          658.00),   -- MOHD HASZRIL BIN HASNAN
    (4,   'Seleksi Kekal Sdn. Bhd.',         1610.00),   -- NORHAFIZA BINTI ABDUL KHALID
    (71,  'Seleksi Kekal Sdn. Bhd.',         1610.00),   -- NORNABILAANIS BINTI SABARUDIN
    (53,  'Seleksi Kekal Sdn. Bhd.',         1610.00),   -- NUR FAEZAH BINTI OMAR
    (5,   'Seleksi Kekal Sdn. Bhd.',         1610.00),   -- NUR SYUHADA BINTI MOHAMAD ISHAK
    (123, 'Seleksi Kekal Sdn. Bhd.',         1610.00),   -- SITI NURFARHANA BINTI ABDUL HADI
    (3,   'Seleksi Kekal Sdn. Bhd.',         1610.00),   -- SITI SALWA BINTI ABD KADIR
    (31,  'Seleksi Kekal Sdn. Bhd.',          300.00)    -- SURESH A/L MURUGAYA
) AS v(staff_id, company, amount)
WHERE EXISTS (SELECT 1 FROM public.staff_master m WHERE m.staff_id = v.staff_id)
  AND NOT EXISTS (SELECT 1 FROM public.payroll_adjustments x
                   WHERE x.staff_id = v.staff_id AND x.company = v.company
                     AND x.pay_code = 'ALLOW' AND x.is_recurring = TRUE);

-- Verification
SELECT company, COUNT(*) AS row_count, SUM(amount) AS total_amount
FROM public.payroll_adjustments
WHERE created_by = 'seed_2026_baseline' AND pay_code = 'ALLOW' AND is_recurring = TRUE
GROUP BY company
ORDER BY company;
