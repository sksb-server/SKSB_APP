-- Payroll allowance type catalog (AllowanceTypesTable) + auto-picked Claims Out mapping.
-- Idempotent. Run manually in pgAdmin as sksb_server (or append OWNER TO sksb_server).

CREATE TABLE IF NOT EXISTS public.payroll_allowance_types (
    allowance_type_id BIGSERIAL PRIMARY KEY,
    allowance_name    VARCHAR(100) NOT NULL UNIQUE,
    pay_code          VARCHAR(32) NOT NULL DEFAULT 'ALLOW' REFERENCES public.payroll_pay_codes(pay_code),
    default_amount    NUMERIC(14,2) NOT NULL DEFAULT 0,
    is_recurring      BOOLEAN NOT NULL DEFAULT TRUE,
    is_active         BOOLEAN NOT NULL DEFAULT TRUE,
    remarks           TEXT NOT NULL DEFAULT '',
    created_at        TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at        TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);

ALTER TABLE public.payroll_allowance_types OWNER TO sksb_server;

ALTER TABLE public.payroll_adjustments
    ADD COLUMN IF NOT EXISTS allowance_type_id BIGINT NULL REFERENCES public.payroll_allowance_types(allowance_type_id);

ALTER TABLE public.lookup_sql_claim_types
    ADD COLUMN IF NOT EXISTS payroll_pay_code VARCHAR(32) NULL REFERENCES public.payroll_pay_codes(pay_code);

INSERT INTO public.payroll_allowance_types (allowance_name, pay_code, default_amount, is_recurring, remarks) VALUES
    ('Fixed Allowance RM1610', 'ALLOW', 1610.00, TRUE, 'Verified 2026 recurring allowance'),
    ('Fixed Allowance RM1000', 'ALLOW', 1000.00, TRUE, 'Verified 2026 recurring allowance'),
    ('Fixed Allowance RM658',  'ALLOW',  658.00, TRUE, 'Verified 2026 recurring allowance'),
    ('Fixed Allowance RM500',  'ALLOW',  500.00, TRUE, 'Verified 2026 recurring allowance'),
    ('Fixed Allowance RM300',  'ALLOW',  300.00, TRUE, 'Verified 2026 recurring allowance')
ON CONFLICT (allowance_name) DO NOTHING;

-- Backfill existing recurring ALLOW adjustments whose amount matches a catalog default.
UPDATE public.payroll_adjustments a
   SET allowance_type_id = t.allowance_type_id
  FROM public.payroll_allowance_types t
 WHERE a.is_recurring = TRUE AND a.pay_code = 'ALLOW' AND a.allowance_type_id IS NULL
   AND t.pay_code = a.pay_code AND t.default_amount = a.amount
   AND (SELECT COUNT(*) FROM public.payroll_allowance_types t2
         WHERE t2.pay_code = a.pay_code AND t2.default_amount = a.amount) = 1;
