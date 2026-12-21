-- =========================================================================
-- Unified ReviewStatus migration (Phase 1). Idempotent; run as sksb_server (or add OWNER TO sksb_server).
-- Columns: review_status / review_reason / reviewed_by / reviewed_at
-- NOTE: vehicle_maintenance and vehicle_services are intentionally excluded (FileRole = ProofOnly, ReviewMode = None).
-- NOTE: attendance_entries.is_approved is KEPT for DMZ_Bots backward compatibility (app writes is_approved = review_status = 'Approved').
-- =========================================================================

DO $$
DECLARE
    t text;
    tables text[] := ARRAY[
        -- ApprovableRejectable
        'attendance_entries','staff_master','staff_skill_licenses','staff_vehicle_licenses','staff_work_permits',
        'staff_salaries','staff_bank_history','project_master','vehicle_master','vehicle_permits',
        'vehicle_road_taxes','vehicle_inspections','vehicle_insurances','vehicle_odometers',
        -- VerifyOnly
        'oracle_invoices','oracle_orders','airselangor_ijobs','staff_files','vehicle_files','project_files',
        -- Unified leave review
        'staff_leaves'
    ];
BEGIN
    FOREACH t IN ARRAY tables LOOP
        IF to_regclass('public.' || t) IS NULL THEN
            RAISE NOTICE 'Skipping missing table public.%', t;
            CONTINUE;
        END IF;
        EXECUTE format('ALTER TABLE public.%I ADD COLUMN IF NOT EXISTS review_status varchar(20) NOT NULL DEFAULT ''Approved''', t);
        EXECUTE format('ALTER TABLE public.%I ADD COLUMN IF NOT EXISTS review_reason text', t);
        EXECUTE format('ALTER TABLE public.%I ADD COLUMN IF NOT EXISTS reviewed_by text', t);
        EXECUTE format('ALTER TABLE public.%I ADD COLUMN IF NOT EXISTS reviewed_at timestamptz', t);
    END LOOP;
END $$;

-- Backfill: attendance_entries (only rows never reviewed: still at the default and not yet reviewed).
UPDATE public.attendance_entries
   SET review_status = CASE WHEN is_approved THEN 'Approved' ELSE 'Pending_Review' END
 WHERE reviewed_at IS NULL
   AND review_reason IS NULL
   AND review_status = 'Approved'
   AND is_approved = FALSE;

-- Backfill: staff_leaves (only rows never reviewed through the new column).
UPDATE public.staff_leaves
   SET review_status = CASE WHEN status = 'Rejected' THEN 'Rejected'
                            WHEN status = 'Approved' THEN 'Approved'
                            ELSE 'Pending_Review' END
 WHERE reviewed_at IS NULL
   AND review_reason IS NULL
   AND review_status IS DISTINCT FROM CASE WHEN status = 'Rejected' THEN 'Rejected'
                                           WHEN status = 'Approved' THEN 'Approved'
                                           ELSE 'Pending_Review' END;
