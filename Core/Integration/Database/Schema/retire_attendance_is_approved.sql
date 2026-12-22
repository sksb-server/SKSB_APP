-- Retire legacy public.attendance_entries.is_approved (replaced by review_status).
-- Run ONLY after updated SKSB_App and DMZ_Bots are deployed.
-- NOTE: claims_master.is_approved is untouched (Claims PV posting gate).
ALTER TABLE public.attendance_entries DROP COLUMN IF EXISTS is_approved;
