-- Retire legacy license skills (GDL_License, CDL_License):
--   License-derived role skills (Driver, Lorry Driver, Excavator Operator, Forklift Operator,
--   Motorcycle Rider) are now derived directly from public.staff_vehicle_licenses via
--   RoleSkillFor(VehicleLicenseClass) in Core/Types/Types.StaffRecord.cs. The GDL_License and
--   CDL_License tokens are therefore obsolete and are removed from:
--   1. worker_preferences.other_skills (and blacklisted_skills, if that column exists).
--   2. lookup_schedule_skills (the skill catalogue).
-- Idempotent and safe to re-run: UPDATEs only touch rows still containing a retired token, and
-- DELETE is a no-op once the catalogue rows are gone.

BEGIN;

-- 1. worker_preferences: strip retired tokens; touch updated_at only on rows actually changed.
UPDATE public.worker_preferences
SET other_skills = array_remove(array_remove(other_skills, 'GDL_License'), 'CDL_License'),
    updated_at   = CURRENT_TIMESTAMP
WHERE 'GDL_License' = ANY(other_skills)
   OR 'CDL_License' = ANY(other_skills);

-- 1b. Defensive: blacklisted_skills is applied only when the column exists.
DO $$
BEGIN
    IF EXISTS (
        SELECT 1 FROM information_schema.columns
        WHERE table_schema = 'public'
          AND table_name   = 'worker_preferences'
          AND column_name  = 'blacklisted_skills'
    ) THEN
        EXECUTE $sql$
            UPDATE public.worker_preferences
            SET blacklisted_skills = array_remove(array_remove(blacklisted_skills, 'GDL_License'), 'CDL_License'),
                updated_at         = CURRENT_TIMESTAMP
            WHERE 'GDL_License' = ANY(blacklisted_skills)
               OR 'CDL_License' = ANY(blacklisted_skills)
        $sql$;
    END IF;
END $$;

-- 2. lookup_schedule_skills: retire the catalogue entries.
DELETE FROM public.lookup_schedule_skills
WHERE skill_name IN ('GDL_License', 'CDL_License');

COMMIT;
