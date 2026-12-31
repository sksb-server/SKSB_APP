-- ============================================================================
-- company_capability_view_migration.sql
-- ----------------------------------------------------------------------------
-- View   : public.v_company_capability_matrix   (read-only)
-- Purpose: One-stop capability matrix for tender / resource-allocation
--          decisions: registrations & compliance, vehicles & tools, active
--          manpower & skills, and project track record per internal company.
-- Grain  : EXACTLY 1 row per internal company
--          (public.company_master WHERE is_internal = TRUE), ordered by
--          c.company_id.
-- Depends: public.company_master, public.company_registrations,
--          public.vehicle_master, public.inventory_tools,
--          public.staff_master, public.worker_preferences,
--          public.staff_vehicle_licenses, public.project_master
--          (sharing columns come from company_resource_sharing_migration.sql;
--           company_registrations from company_registrations_migration.sql).
-- Notes  : "Owned" = owner/company id matches; "Available" = owned OR
--          sharing_scope = 'Shared'. Only staff with contract_status = 'Active'
--          are counted. License-to-role mapping mirrors
--          RoleSkillFor(VehicleLicenseClass) in Core/Types/Types.StaffRecord.cs
--          -- keep both in sync.
-- Idempotent: CREATE OR REPLACE VIEW + ALTER ... OWNER TO sksb_server.
-- ============================================================================

BEGIN;

CREATE OR REPLACE VIEW public.v_company_capability_matrix AS
WITH active_staff AS (
    SELECT s.staff_id, s.company_id, s.sharing_scope
    FROM public.staff_master s
    WHERE s.contract_status = 'Active'
),
staff_skills AS (
    SELECT a.staff_id, btrim(wp.primary_skill) AS skill_name
    FROM active_staff a
    JOIN public.worker_preferences wp ON wp.staff_id = a.staff_id
    WHERE wp.primary_skill IS NOT NULL AND btrim(wp.primary_skill) <> ''
    UNION
    SELECT a.staff_id, btrim(o.skill) AS skill_name
    FROM active_staff a
    JOIN public.worker_preferences wp ON wp.staff_id = a.staff_id
    CROSS JOIN LATERAL unnest(wp.other_skills) AS o(skill)
    WHERE o.skill IS NOT NULL AND btrim(o.skill) <> ''
    UNION
    SELECT a.staff_id,
           CASE l.vehicle_license_class
               WHEN 'D' THEN 'Driver'
               WHEN 'DA' THEN 'Driver'
               WHEN 'E' THEN 'Lorry Driver'
               WHEN 'E1' THEN 'Lorry Driver'
               WHEN 'E2' THEN 'Lorry Driver'
               WHEN 'GDL_D' THEN 'Lorry Driver'
               WHEN 'GDL_E' THEN 'Lorry Driver'
               WHEN 'GDL_E_Full' THEN 'Lorry Driver'
               WHEN 'GDL' THEN 'Lorry Driver'
               WHEN 'PSV' THEN 'Lorry Driver'
               WHEN 'H' THEN 'Excavator Operator'
               WHEN 'I' THEN 'Excavator Operator'
               WHEN 'Forklift' THEN 'Forklift Operator'
               WHEN 'B' THEN 'Motorcycle Rider'
               WHEN 'B2' THEN 'Motorcycle Rider'
               ELSE NULL
           END AS skill_name
    FROM active_staff a
    JOIN public.staff_vehicle_licenses l ON l.staff_id = a.staff_id
    WHERE l.status = 'Valid'
      AND (l.expiry_date IS NULL OR l.expiry_date >= CURRENT_DATE)
)
SELECT
    c.company_id,
    c.short_company_name,
    c.legal_company_name,
    c.brn,
    c.is_active,

    -- Registrations & compliance
    cidb.grade_or_class                                  AS cidb_grade,
    NULLIF(array_to_string(ARRAY(SELECT x FROM unnest(cidb.sub_codes) AS x ORDER BY x), ','), '') AS cidb_sub_codes,
    cidb.expiry_date                                     AS cidb_expiry_date,
    spkk.status                                          AS spkk_status,
    score.grade_or_class                                 AS score_rating,
    mof.status                                           AS mof_status,
    COALESCE(cardinality(mof_active.sub_codes), 0)       AS mof_code_count,
    span.summary                                         AS span_active_summary,
    COALESCE(span.cnt, 0)                                AS span_active_count,
    tcc.status                                           AS tcc_lhdn_status,
    upen.status                                          AS upen_status,
    COALESCE(regs.active_cnt, 0)                         AS active_reg_count,
    COALESCE(regs.expired_cnt, 0)                        AS expired_reg_count,
    regs.next_expiry                                     AS next_reg_expiry_date,

    -- Vehicles & tools
    (SELECT COUNT(*) FROM public.vehicle_master v
      WHERE v.owner_company_id = c.company_id AND v.status = 'Active')                      AS owned_active_vehicles,
    (SELECT COUNT(*) FROM public.vehicle_master v
      WHERE (v.owner_company_id = c.company_id OR v.sharing_scope = 'Shared')
        AND v.status = 'Active')                                                            AS available_active_vehicles,
    (SELECT COUNT(*) FROM public.inventory_tools t
      WHERE t.owner_company_id = c.company_id AND t.status = 'Available')                   AS owned_available_tools,
    (SELECT COUNT(*) FROM public.inventory_tools t
      WHERE (t.owner_company_id = c.company_id OR t.sharing_scope = 'Shared')
        AND t.status = 'Available')                                                         AS available_tools,

    -- Manpower & skills (active staff only)
    (SELECT COUNT(*) FROM active_staff a WHERE a.company_id = c.company_id)                 AS owned_active_staff,
    (SELECT COUNT(*) FROM active_staff a
      WHERE a.company_id = c.company_id OR a.sharing_scope = 'Shared')                      AS available_active_staff,
    (SELECT string_agg(q.skill_name || ':' || q.staff_cnt::text, ', ' ORDER BY q.skill_name)
       FROM (SELECT ss.skill_name, COUNT(DISTINCT ss.staff_id) AS staff_cnt
               FROM staff_skills ss
               JOIN active_staff a ON a.staff_id = ss.staff_id
              WHERE ss.skill_name IS NOT NULL AND a.company_id = c.company_id
              GROUP BY ss.skill_name) q)                                                    AS owned_skills_summary,
    (SELECT string_agg(q.skill_name || ':' || q.staff_cnt::text, ', ' ORDER BY q.skill_name)
       FROM (SELECT ss.skill_name, COUNT(DISTINCT ss.staff_id) AS staff_cnt
               FROM staff_skills ss
               JOIN active_staff a ON a.staff_id = ss.staff_id
              WHERE ss.skill_name IS NOT NULL
                AND (a.company_id = c.company_id OR a.sharing_scope = 'Shared')
              GROUP BY ss.skill_name) q)                                                    AS available_skills_summary,

    -- Track record
    COALESCE(pr.project_count, 0)                        AS project_count,
    COALESCE(pr.completed_project_count, 0)              AS completed_project_count,
    pt.summary                                           AS project_types_summary
FROM public.company_master c
LEFT JOIN LATERAL (
    SELECT r.grade_or_class, r.sub_codes, r.expiry_date
    FROM public.company_registrations r
    WHERE r.company_id = c.company_id AND r.scheme = 'CIDB'
    ORDER BY (r.status = 'Active') DESC, r.expiry_date DESC NULLS LAST, r.registration_id DESC
    LIMIT 1
) cidb ON TRUE
LEFT JOIN LATERAL (
    SELECT r.status
    FROM public.company_registrations r
    WHERE r.company_id = c.company_id AND r.scheme = 'SPKK'
    ORDER BY r.expiry_date DESC NULLS LAST, r.registration_id DESC
    LIMIT 1
) spkk ON TRUE
LEFT JOIN LATERAL (
    SELECT r.grade_or_class
    FROM public.company_registrations r
    WHERE r.company_id = c.company_id AND r.scheme = 'SCORE' AND r.status = 'Active'
    ORDER BY r.expiry_date DESC NULLS LAST, r.registration_id DESC
    LIMIT 1
) score ON TRUE
LEFT JOIN LATERAL (
    SELECT r.status
    FROM public.company_registrations r
    WHERE r.company_id = c.company_id AND r.scheme = 'MOF'
    ORDER BY r.expiry_date DESC NULLS LAST, r.registration_id DESC
    LIMIT 1
) mof ON TRUE
LEFT JOIN LATERAL (
    SELECT r.sub_codes
    FROM public.company_registrations r
    WHERE r.company_id = c.company_id AND r.scheme = 'MOF' AND r.status = 'Active'
    ORDER BY r.expiry_date DESC NULLS LAST, r.registration_id DESC
    LIMIT 1
) mof_active ON TRUE
LEFT JOIN LATERAL (
    SELECT string_agg(e.entry, ', ' ORDER BY e.entry) AS summary, COUNT(*) AS cnt
    FROM (SELECT r.grade_or_class
                 || CASE WHEN r.state_scope IS NOT NULL AND btrim(r.state_scope) <> ''
                         THEN ' (' || r.state_scope || ')' ELSE '' END AS entry
            FROM public.company_registrations r
           WHERE r.company_id = c.company_id AND r.scheme = 'SPAN' AND r.status = 'Active') e
) span ON TRUE
LEFT JOIN LATERAL (
    SELECT r.status
    FROM public.company_registrations r
    WHERE r.company_id = c.company_id AND r.scheme = 'TCC_LHDN'
    ORDER BY r.expiry_date DESC NULLS LAST, r.registration_id DESC
    LIMIT 1
) tcc ON TRUE
LEFT JOIN LATERAL (
    SELECT r.status
    FROM public.company_registrations r
    WHERE r.company_id = c.company_id AND r.scheme = 'UPEN'
    ORDER BY r.expiry_date DESC NULLS LAST, r.registration_id DESC
    LIMIT 1
) upen ON TRUE
LEFT JOIN LATERAL (
    SELECT COUNT(*) FILTER (WHERE r.status = 'Active')  AS active_cnt,
           COUNT(*) FILTER (WHERE r.status = 'Expired') AS expired_cnt,
           MIN(r.expiry_date) FILTER (WHERE r.status = 'Active') AS next_expiry
    FROM public.company_registrations r
    WHERE r.company_id = c.company_id
) regs ON TRUE
LEFT JOIN LATERAL (
    SELECT COUNT(*) AS project_count,
           COUNT(*) FILTER (WHERE p.status IN ('Completed', 'Work_Done', 'Pending_Claim', 'Claimed')) AS completed_project_count
    FROM public.project_master p
    WHERE p.company_id = c.company_id
      AND COALESCE(p.status, '') <> 'Cancelled'
      AND COALESCE(p.project_type, '') NOT LIKE 'Vehicle\_%'
      AND COALESCE(p.project_type, '') <> 'Admin_Internal'
) pr ON TRUE
LEFT JOIN LATERAL (
    SELECT string_agg(d.token, ', ' ORDER BY d.token) AS summary
    FROM (SELECT DISTINCT btrim(tok) AS token
            FROM public.project_master p
            CROSS JOIN LATERAL unnest(string_to_array(COALESCE(p.project_type, ''), ',')) AS tok
           WHERE p.company_id = c.company_id
             AND COALESCE(p.status, '') <> 'Cancelled'
             AND COALESCE(p.project_type, '') NOT LIKE 'Vehicle\_%'
             AND COALESCE(p.project_type, '') <> 'Admin_Internal'
             AND btrim(tok) <> ''
             AND btrim(tok) <> 'None') d
) pt ON TRUE
WHERE c.is_internal = TRUE
ORDER BY c.company_id;

ALTER VIEW public.v_company_capability_matrix OWNER TO sksb_server;

COMMIT;
