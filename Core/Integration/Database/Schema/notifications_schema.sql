-- =========================================================================
-- PER-USER NOTIFICATIONS + SERVER-SIDE EVALUATION ENGINE
-- Idempotent; safe to re-run on every app start.
-- Debug builds rewrite the notification objects (app.user_notifications,
-- app.notification_eval_state, app.<notification functions>, NOTIFY channel,
-- advisory-lock tags) to the debug schema. app.users / app.user_permissions /
-- app.access_delegations / app.localization_suggestions / app.client_devices /
-- public.bug_reports are shared and never rewritten.
-- Unqualified domain tables (staff_master, vehicle_master, ...) resolve via
-- the caller's search_path (debug vs public).
-- =========================================================================
CREATE SCHEMA IF NOT EXISTS app;

CREATE TABLE IF NOT EXISTS app.user_notifications (
    notification_id    BIGSERIAL PRIMARY KEY,
    user_id            INTEGER NOT NULL REFERENCES app.users(user_id) ON DELETE CASCADE,
    category           VARCHAR(40) NOT NULL,
    priority           VARCHAR(16) NOT NULL DEFAULT 'normal' CHECK (priority IN ('normal', 'urgent')),
    title              VARCHAR(180) NOT NULL,
    body               TEXT NOT NULL DEFAULT '',
    manager_key        VARCHAR(40) NULL,
    source_type        VARCHAR(40) NULL,
    source_id          VARCHAR(120) NULL,
    actor_user_id      INTEGER NULL REFERENCES app.users(user_id) ON DELETE SET NULL,
    actor_display_name VARCHAR(120) NOT NULL DEFAULT '',
    action_type        VARCHAR(30) NOT NULL DEFAULT 'none',
    action_payload     TEXT NOT NULL DEFAULT '',
    is_read            BOOLEAN NOT NULL DEFAULT FALSE,
    read_at            TIMESTAMPTZ NULL,
    is_resolved        BOOLEAN NOT NULL DEFAULT FALSE,
    resolved_at        TIMESTAMPTZ NULL,
    created_at         TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at         TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);

-- -------------------------------------------------------------------------
-- Cadence / push-tracking columns (idempotent migration)
-- -------------------------------------------------------------------------
ALTER TABLE app.user_notifications ADD COLUMN IF NOT EXISTS cadence VARCHAR(20) NOT NULL DEFAULT 'event';
ALTER TABLE app.user_notifications ADD COLUMN IF NOT EXISTS content_fingerprint VARCHAR(128) NULL;
ALTER TABLE app.user_notifications ADD COLUMN IF NOT EXISTS last_pushed_date DATE NULL;

DO $$
BEGIN
    -- First run only: existing unresolved rows were already shown by the old client-side logic,
    -- so mark them pushed to avoid a one-off toast burst on upgrade.
    IF NOT EXISTS (
        SELECT 1 FROM pg_attribute
        WHERE attrelid = 'app.user_notifications'::regclass AND attname = 'last_pushed_at' AND NOT attisdropped
    ) THEN
        ALTER TABLE app.user_notifications ADD COLUMN last_pushed_at TIMESTAMPTZ NULL;
        UPDATE app.user_notifications
        SET last_pushed_at = updated_at,
            last_pushed_date = (CURRENT_TIMESTAMP AT TIME ZONE 'Asia/Singapore')::date
        WHERE NOT is_resolved;
    END IF;

    IF NOT EXISTS (
        SELECT 1 FROM pg_constraint
        WHERE conrelid = 'app.user_notifications'::regclass AND conname = 'ck_user_notifications_cadence'
    ) THEN
        ALTER TABLE app.user_notifications
            ADD CONSTRAINT ck_user_notifications_cadence CHECK (cadence IN ('event', 'daily', 'sticky_urgent'));
    END IF;
END $$;

-- Backfill: condition-backed expiry rows move to their proper cadence.
UPDATE app.user_notifications
SET cadence = CASE WHEN priority = 'urgent' THEN 'sticky_urgent' ELSE 'daily' END
WHERE source_type = 'expiry_summary' AND NOT is_resolved AND cadence = 'event';

CREATE INDEX IF NOT EXISTS ix_user_notifications_inbox
    ON app.user_notifications (user_id, is_resolved, priority, updated_at DESC);
CREATE INDEX IF NOT EXISTS ix_user_notifications_source
    ON app.user_notifications (source_type, source_id) WHERE NOT is_resolved;
CREATE INDEX IF NOT EXISTS ix_user_notifications_user_source
    ON app.user_notifications (user_id, source_type, source_id, notification_id DESC);

CREATE TABLE IF NOT EXISTS app.notification_eval_state (
    scope_key         VARCHAR(60) PRIMARY KEY,
    last_evaluated_at TIMESTAMPTZ NOT NULL DEFAULT '1970-01-01 00:00:00+00',
    last_eval_date    DATE NOT NULL DEFAULT DATE '1970-01-01'
);

-- =========================================================================
-- HELPERS
-- =========================================================================
CREATE OR REPLACE FUNCTION app.compare_semver(a TEXT, b TEXT)
RETURNS INT
LANGUAGE plpgsql
IMMUTABLE
AS $$
DECLARE
    pa  TEXT[];
    pb  TEXT[];
    n   INT;
    i   INT;
    va  BIGINT;
    vb  BIGINT;
    seg TEXT;
BEGIN
    pa := string_to_array(regexp_replace(lower(trim(COALESCE(a, ''))), '^v', ''), '.');
    pb := string_to_array(regexp_replace(lower(trim(COALESCE(b, ''))), '^v', ''), '.');
    n := GREATEST(COALESCE(array_length(pa, 1), 0), COALESCE(array_length(pb, 1), 0));
    FOR i IN 1..n LOOP
        seg := substring(COALESCE(pa[i], '') FROM '^[0-9]+');
        va := CASE WHEN seg IS NULL OR seg = '' THEN 0 ELSE LEAST(seg::NUMERIC, 999999999999)::BIGINT END;
        seg := substring(COALESCE(pb[i], '') FROM '^[0-9]+');
        vb := CASE WHEN seg IS NULL OR seg = '' THEN 0 ELSE LEAST(seg::NUMERIC, 999999999999)::BIGINT END;
        IF va > vb THEN RETURN 1; END IF;
        IF va < vb THEN RETURN -1; END IF;
    END LOOP;
    RETURN 0;
END;
$$;

-- Upserts one condition-backed notification (same source for every recipient) and applies the
-- cadence rules. Returns user_ids that must receive a pg_notify push.
--   * Non-recipients' unresolved rows are auto-resolved.
--   * Unresolved row: content changes update in place; only an escalation to urgent or an increased
--     numeric fingerprint (new bug / suggestion) resets read + push state.
--   * Resolved row: re-created when urgent (sticky), on a new calendar day, or on an increased fingerprint.
CREATE OR REPLACE FUNCTION app.apply_condition_notification(
    p_recipients     INT[],
    p_category       TEXT,
    p_source_type    TEXT,
    p_source_id      TEXT,
    p_manager_key    TEXT,
    p_priority       TEXT,
    p_cadence        TEXT,
    p_title          TEXT,
    p_body           TEXT,
    p_action_type    TEXT,
    p_action_payload TEXT,
    p_fingerprint    TEXT,
    p_today          DATE)
RETURNS INT[]
LANGUAGE plpgsql
AS $$
DECLARE
    v_notify        INT[] := ARRAY[]::INT[];
    v_uid           INT;
    v_row           RECORD;
    v_is_urgent     BOOLEAN := (p_priority = 'urgent');
    v_escalated     BOOLEAN;
    v_fp_increased  BOOLEAN;
    v_resolved_date DATE;
    v_title         TEXT := left(COALESCE(p_title, ''), 180);
BEGIN
    p_recipients := COALESCE(p_recipients, ARRAY[]::INT[]);

    WITH r AS (
        UPDATE app.user_notifications
        SET is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
        WHERE source_type = p_source_type AND source_id = p_source_id AND NOT is_resolved
          AND NOT (user_id = ANY(p_recipients))
        RETURNING user_id)
    SELECT v_notify || COALESCE(array_agg(user_id), ARRAY[]::INT[]) INTO v_notify FROM r;

    FOREACH v_uid IN ARRAY p_recipients LOOP
        SELECT n.notification_id, n.priority, n.cadence, n.title, n.body, n.action_payload,
               n.content_fingerprint, n.is_resolved, n.resolved_at
        INTO v_row
        FROM app.user_notifications n
        WHERE n.user_id = v_uid AND n.source_type = p_source_type AND n.source_id = p_source_id
        ORDER BY n.notification_id DESC
        LIMIT 1;

        IF NOT FOUND THEN
            INSERT INTO app.user_notifications
                (user_id, category, priority, cadence, title, body, manager_key, source_type, source_id,
                 action_type, action_payload, content_fingerprint, last_pushed_at, last_pushed_date)
            VALUES
                (v_uid, p_category, p_priority, p_cadence, v_title, COALESCE(p_body, ''), p_manager_key,
                 p_source_type, p_source_id, p_action_type, COALESCE(p_action_payload, ''), p_fingerprint, NULL, NULL);
            v_notify := v_notify || v_uid;
            CONTINUE;
        END IF;

        v_fp_increased := p_fingerprint ~ '^[0-9]{1,18}$'
            AND (v_row.content_fingerprint IS NULL OR v_row.content_fingerprint !~ '^[0-9]{1,18}$'
                 OR p_fingerprint::BIGINT > v_row.content_fingerprint::BIGINT);

        IF NOT v_row.is_resolved THEN
            v_escalated := (v_row.priority <> 'urgent' AND v_is_urgent);
            IF v_row.priority IS DISTINCT FROM p_priority
               OR v_row.cadence IS DISTINCT FROM p_cadence
               OR v_row.title IS DISTINCT FROM v_title
               OR v_row.body IS DISTINCT FROM COALESCE(p_body, '')
               OR v_row.action_payload IS DISTINCT FROM COALESCE(p_action_payload, '')
               OR v_row.content_fingerprint IS DISTINCT FROM p_fingerprint THEN
                IF v_escalated OR v_fp_increased THEN
                    UPDATE app.user_notifications
                    SET priority = p_priority, cadence = p_cadence, title = v_title, body = COALESCE(p_body, ''),
                        action_payload = COALESCE(p_action_payload, ''), content_fingerprint = p_fingerprint,
                        is_read = FALSE, read_at = NULL, last_pushed_at = NULL, last_pushed_date = NULL,
                        updated_at = CURRENT_TIMESTAMP
                    WHERE notification_id = v_row.notification_id;
                    v_notify := v_notify || v_uid;
                ELSE
                    -- Routine change (e.g. daily countdown text): keep push state, no pg_notify.
                    UPDATE app.user_notifications
                    SET priority = p_priority, cadence = p_cadence, title = v_title, body = COALESCE(p_body, ''),
                        action_payload = COALESCE(p_action_payload, ''), content_fingerprint = p_fingerprint,
                        updated_at = CURRENT_TIMESTAMP
                    WHERE notification_id = v_row.notification_id;
                END IF;
            END IF;
        ELSE
            v_resolved_date := (COALESCE(v_row.resolved_at, CURRENT_TIMESTAMP) AT TIME ZONE 'Asia/Singapore')::date;
            IF v_is_urgent OR v_resolved_date < p_today OR v_fp_increased THEN
                INSERT INTO app.user_notifications
                    (user_id, category, priority, cadence, title, body, manager_key, source_type, source_id,
                     action_type, action_payload, content_fingerprint, last_pushed_at, last_pushed_date)
                VALUES
                    (v_uid, p_category, p_priority, p_cadence, v_title, COALESCE(p_body, ''), p_manager_key,
                     p_source_type, p_source_id, p_action_type, COALESCE(p_action_payload, ''), p_fingerprint, NULL, NULL);
                v_notify := v_notify || v_uid;
            END IF;
            -- else: daily notification already dismissed today -> stays hidden until tomorrow.
        END IF;
    END LOOP;

    RETURN v_notify;
END;
$$;

CREATE OR REPLACE FUNCTION app.resolve_condition_notification(p_source_type TEXT, p_source_id TEXT)
RETURNS INT[]
LANGUAGE sql
AS $$
    WITH r AS (
        UPDATE app.user_notifications
        SET is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
        WHERE source_type = p_source_type AND source_id = p_source_id AND NOT is_resolved
        RETURNING user_id)
    SELECT COALESCE(array_agg(user_id), ARRAY[]::INT[]) FROM r;
$$;

-- =========================================================================
-- MANAGER EXPIRY EVALUATION (Staff / Vehicle / Project)
-- =========================================================================
CREATE OR REPLACE FUNCTION app.evaluate_manager_expiry(p_mk TEXT, p_today DATE)
RETURNS INT[]
LANGUAGE plpgsql
AS $$
DECLARE
    v_mk         TEXT := lower(trim(COALESCE(p_mk, '')));
    v_display    TEXT;
    v_total      INT;
    v_expired    INT;
    v_urgent     INT;
    v_soon       INT;
    v_is_urgent  BOOLEAN;
    v_priority   TEXT;
    v_cadence    TEXT;
    v_title      TEXT;
    v_body       TEXT;
    v_recipients INT[];
    v_veh_ok     TEXT;
BEGIN
    IF v_mk NOT IN ('staff', 'vehicle', 'project') THEN
        RETURN ARRAY[]::INT[];
    END IF;
    IF NOT pg_try_advisory_xact_lock(hashtext('sksb_expiry_app_' || v_mk)) THEN
        RETURN ARRAY[]::INT[];
    END IF;

    v_display := CASE v_mk WHEN 'staff' THEN 'Staff Manager' WHEN 'vehicle' THEN 'Vehicle Manager' ELSE 'Project Manager' END;

    CREATE TEMP TABLE IF NOT EXISTS pg_temp.sksb_expiry_items (label TEXT, expiry_date DATE) ON COMMIT DROP;
    TRUNCATE pg_temp.sksb_expiry_items;

    IF v_mk = 'staff' THEN
        BEGIN
            INSERT INTO pg_temp.sksb_expiry_items (label, expiry_date)
            SELECT x.staff_label || ' — License ' || x.item_type, x.expiry_date
            FROM (
              SELECT DISTINCT ON (l.staff_id, l.vehicle_license_class)
                     COALESCE(NULLIF(TRIM(s.short_name), ''), NULLIF(TRIM(s.staff_name), ''), 'Staff #' || s.staff_id) AS staff_label,
                     l.vehicle_license_class::TEXT AS item_type, l.expiry_date::DATE AS expiry_date
              FROM staff_vehicle_licenses l
              INNER JOIN staff_master s ON s.staff_id = l.staff_id
              WHERE s.contract_status = 'Active' AND (s.resign_date IS NULL OR s.resign_date >= p_today)
                AND COALESCE(l.status, '') <> 'Suspended' AND l.expiry_date > DATE '1900-01-01'
              ORDER BY l.staff_id, l.vehicle_license_class, l.expiry_date DESC, l.vehicle_license_id DESC
            ) x WHERE x.expiry_date <= p_today + 30;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;
        BEGIN
            INSERT INTO pg_temp.sksb_expiry_items (label, expiry_date)
            SELECT x.staff_label || ' — ' || x.item_type, x.expiry_date
            FROM (
              SELECT DISTINCT ON (l.staff_id, l.skill_license_type)
                     COALESCE(NULLIF(TRIM(s.short_name), ''), NULLIF(TRIM(s.staff_name), ''), 'Staff #' || s.staff_id) AS staff_label,
                     l.skill_license_type::TEXT AS item_type, l.expiry_date::DATE AS expiry_date
              FROM staff_skill_licenses l
              INNER JOIN staff_master s ON s.staff_id = l.staff_id
              WHERE s.contract_status = 'Active' AND (s.resign_date IS NULL OR s.resign_date >= p_today)
                AND COALESCE(l.status, '') <> 'Suspended' AND l.expiry_date > DATE '1900-01-01'
              ORDER BY l.staff_id, l.skill_license_type, l.expiry_date DESC, l.skill_license_id DESC
            ) x WHERE x.expiry_date <= p_today + 30;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;

    ELSIF v_mk = 'vehicle' THEN
        BEGIN
            INSERT INTO pg_temp.sksb_expiry_items (label, expiry_date)
            SELECT x.vehicle_plate || ' — Road Tax', x.expiry_date
            FROM (
              SELECT DISTINCT ON (t.vehicle_plate) t.vehicle_plate::TEXT AS vehicle_plate, t.expiry_date::DATE AS expiry_date
              FROM vehicle_road_taxes t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
              WHERE COALESCE(v.status, '') NOT IN ('Decommissioned', 'None') AND v.sold_date IS NULL
                AND t.expiry_date > DATE '1900-01-01'
              ORDER BY t.vehicle_plate, t.expiry_date DESC, t.road_tax_id DESC
            ) x WHERE x.expiry_date <= p_today + 30;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;
        BEGIN
            INSERT INTO pg_temp.sksb_expiry_items (label, expiry_date)
            SELECT x.vehicle_plate || ' — Inspection', x.expiry_date
            FROM (
              SELECT DISTINCT ON (t.vehicle_plate) t.vehicle_plate::TEXT AS vehicle_plate, t.expiry_date::DATE AS expiry_date
              FROM vehicle_inspections t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
              WHERE COALESCE(v.status, '') NOT IN ('Decommissioned', 'None') AND v.sold_date IS NULL
                AND COALESCE(t.status, '') <> 'Failed' AND t.expiry_date > DATE '1900-01-01'
              ORDER BY t.vehicle_plate, t.expiry_date DESC, t.inspection_id DESC
            ) x WHERE x.expiry_date <= p_today + 30;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;
        BEGIN
            INSERT INTO pg_temp.sksb_expiry_items (label, expiry_date)
            SELECT x.vehicle_plate || ' — Insurance', x.expiry_date
            FROM (
              SELECT DISTINCT ON (t.vehicle_plate) t.vehicle_plate::TEXT AS vehicle_plate, t.expiry_date::DATE AS expiry_date
              FROM vehicle_insurances t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
              WHERE COALESCE(v.status, '') NOT IN ('Decommissioned', 'None') AND v.sold_date IS NULL
                AND COALESCE(t.status, '') <> 'Cancelled' AND t.expiry_date > DATE '1900-01-01'
              ORDER BY t.vehicle_plate, t.expiry_date DESC, t.insurance_id DESC
            ) x WHERE x.expiry_date <= p_today + 30;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;
        BEGIN
            INSERT INTO pg_temp.sksb_expiry_items (label, expiry_date)
            SELECT x.vehicle_plate || ' — ' || replace(COALESCE(x.permit_type, ''), '_', ' '), x.expiry_date
            FROM (
              SELECT DISTINCT ON (t.vehicle_plate, t.permit_type)
                     t.vehicle_plate::TEXT AS vehicle_plate, t.permit_type::TEXT AS permit_type, t.expiry_date::DATE AS expiry_date
              FROM vehicle_permits t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
              WHERE COALESCE(v.status, '') NOT IN ('Decommissioned', 'None') AND v.sold_date IS NULL
                AND COALESCE(t.status, '') <> 'Cancelled' AND t.expiry_date > DATE '1900-01-01'
              ORDER BY t.vehicle_plate, t.permit_type, t.expiry_date DESC, t.permit_id DESC
            ) x WHERE x.expiry_date <= p_today + 30;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;
        BEGIN
            INSERT INTO pg_temp.sksb_expiry_items (label, expiry_date)
            SELECT x.vehicle_plate || ' — ' || replace(COALESCE(x.service_category, ''), '_', ' '), x.next_service_date
            FROM (
              SELECT DISTINCT ON (t.vehicle_plate, t.service_category)
                     t.vehicle_plate::TEXT AS vehicle_plate, t.service_category::TEXT AS service_category,
                     t.next_service_date::DATE AS next_service_date
              FROM vehicle_services t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
              WHERE COALESCE(v.status, '') NOT IN ('Decommissioned', 'None') AND v.sold_date IS NULL
                AND COALESCE(t.status, '') <> 'Cancelled'
              ORDER BY t.vehicle_plate, t.service_category, t.service_date DESC, t.service_id DESC
            ) x WHERE x.next_service_date IS NOT NULL AND x.next_service_date > DATE '1900-01-01'
                  AND x.next_service_date <= p_today + 30;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;

    ELSE
        BEGIN
            INSERT INTO pg_temp.sksb_expiry_items (label, expiry_date)
            SELECT CASE
                     WHEN NULLIF(TRIM(COALESCE(p.project_name, '')), '') IS NULL THEN COALESCE(p.project_id::TEXT, '')
                     ELSE COALESCE(p.project_id::TEXT, '') || ' (' ||
                          CASE WHEN char_length(nm) <= 28 THEN nm ELSE left(nm, 27) || '…' END || ')'
                   END,
                   p.target_end_date::DATE
            FROM project_master p
            CROSS JOIN LATERAL (SELECT replace(replace(TRIM(COALESCE(p.project_name, '')), E'\r', ' '), E'\n', ' ') AS nm) n
            WHERE COALESCE(p.status, '') NOT IN ('Completed', 'Cancelled', 'None')
              AND p.actual_end_date IS NULL AND p.target_end_date IS NOT NULL
              AND p.target_end_date > DATE '1900-01-01' AND p.target_end_date <= p_today + 30;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;
    END IF;

    SELECT COUNT(*),
           COUNT(*) FILTER (WHERE expiry_date - p_today <= 0),
           COUNT(*) FILTER (WHERE expiry_date - p_today <= 7),
           COUNT(*) FILTER (WHERE expiry_date - p_today > 0)
    INTO v_total, v_expired, v_urgent, v_soon
    FROM pg_temp.sksb_expiry_items;

    IF v_total = 0 THEN
        RETURN app.resolve_condition_notification('expiry_summary', v_mk);
    END IF;

    v_is_urgent := v_urgent > 0;
    v_priority := CASE WHEN v_is_urgent THEN 'urgent' ELSE 'normal' END;
    v_cadence := CASE WHEN v_is_urgent THEN 'sticky_urgent' ELSE 'daily' END;
    v_title := CASE
        WHEN v_expired > 0 AND v_soon > 0 THEN v_display || ': ' || v_expired || ' expired, ' || v_soon || ' expiring soon'
        WHEN v_expired > 0 THEN v_display || ': ' || v_expired || ' expired'
        ELSE v_display || ': ' || v_soon || ' expiring soon'
    END;

    SELECT string_agg('• ' || t.label || ' (' ||
               CASE
                   WHEN t.d < 0 THEN 'expired ' || (-t.d) || 'd ago'
                   WHEN t.d = 0 THEN 'expires today'
                   WHEN t.d = 1 THEN 'tomorrow'
                   ELSE 'in ' || t.d || 'd'
               END || ')', E'\n' ORDER BY t.expiry_date, t.label COLLATE "C")
    INTO v_body
    FROM (
        SELECT label, expiry_date, (expiry_date - p_today) AS d
        FROM pg_temp.sksb_expiry_items
        ORDER BY expiry_date, label COLLATE "C"
        LIMIT 4
    ) t;
    IF v_total > 4 THEN
        v_body := v_body || E'\n+' || (v_total - 4) || ' more';
    END IF;

    SELECT COALESCE(array_agg(DISTINCT u.user_id), ARRAY[]::INT[])
    INTO v_recipients
    FROM app.users u
    WHERE u.is_active = TRUE AND u.is_admin = FALSE
      AND (
        EXISTS (SELECT 1 FROM app.user_permissions p
                WHERE p.user_id = u.user_id AND p.manager_key = v_mk
                  AND (p.access_level = 'edit' OR (v_is_urgent AND p.access_level = 'read_only')))
        OR EXISTS (SELECT 1 FROM app.access_delegations d
                   WHERE d.to_user_id = u.user_id AND (d.manager_key = v_mk OR d.manager_key IS NULL)
                     AND (d.granted_level = 'edit' OR (v_is_urgent AND d.granted_level = 'read_only'))
                     AND d.revoked_at IS NULL
                     AND p_today BETWEEN d.starts_on AND d.ends_on)
      );

    RETURN app.apply_condition_notification(
        v_recipients, 'expiry_summary', 'expiry_summary', v_mk, v_mk,
        v_priority, v_cadence, v_title, v_body, 'open_manager', v_mk, NULL, p_today);
END;
$$;

-- =========================================================================
-- MANAGER FILE EVALUATION ERRORS (Project / Claim / Vehicle)
-- =========================================================================
CREATE OR REPLACE FUNCTION app.evaluate_manager_file_eval_errors(p_mk TEXT, p_today DATE)
RETURNS INT[]
LANGUAGE plpgsql
AS $$
DECLARE
    v_mk         TEXT := lower(trim(COALESCE(p_mk, '')));
    v_display    TEXT;
    v_cnt        INT;
    v_fp         TEXT;
    v_title      TEXT;
    v_body       TEXT;
    v_recipients INT[];
BEGIN
    IF v_mk NOT IN ('project', 'claim', 'vehicle') THEN
        RETURN ARRAY[]::INT[];
    END IF;
    IF NOT pg_try_advisory_xact_lock(hashtext('sksb_notif_eval_app_file_eval_' || v_mk)) THEN
        RETURN ARRAY[]::INT[];
    END IF;

    v_display := CASE v_mk WHEN 'project' THEN 'Project Manager' WHEN 'claim' THEN 'Claim Manager' ELSE 'Vehicle Manager' END;

    CREATE TEMP TABLE IF NOT EXISTS pg_temp.sksb_file_eval_errors
        (file_id BIGINT, label TEXT, err TEXT, failed_at TIMESTAMPTZ) ON COMMIT DROP;
    TRUNCATE pg_temp.sksb_file_eval_errors;

    BEGIN
        IF v_mk = 'vehicle' THEN
            INSERT INTO pg_temp.sksb_file_eval_errors (file_id, label, err, failed_at)
            SELECT f.file_id,
                   COALESCE(NULLIF(TRIM(f.display_name), ''), NULLIF(TRIM(f.original_name), ''), 'File #' || f.file_id),
                   COALESCE(NULLIF(TRIM(f.eval_result_json->>'error'), ''), 'Evaluation failed'),
                   COALESCE(f.evaluated_at, f.updated_at::timestamptz, CURRENT_TIMESTAMP)
            FROM vehicle_files f
            WHERE f.is_deleted = FALSE AND f.eval_status = 'Failed';
        ELSIF v_mk = 'claim' THEN
            INSERT INTO pg_temp.sksb_file_eval_errors (file_id, label, err, failed_at)
            SELECT f.file_id,
                   COALESCE(NULLIF(TRIM(f.display_name), ''), NULLIF(TRIM(f.original_name), ''), 'File #' || f.file_id),
                   COALESCE(NULLIF(TRIM(f.eval_result_json->>'error'), ''), 'Evaluation failed'),
                   COALESCE(f.evaluated_at, f.updated_at::timestamptz, CURRENT_TIMESTAMP)
            FROM project_files f
            WHERE f.is_deleted = FALSE AND f.eval_status = 'Failed'
              AND (f.category IN ('Claim', 'Claim_Receipt')
                   OR LOWER(COALESCE(f.linked_entity_type, '')) = 'claim'
                   OR f.relative_path ILIKE '_Inbox/Claims/%'
                   OR f.relative_path ILIKE '%/05_Claims/%');
        ELSE
            INSERT INTO pg_temp.sksb_file_eval_errors (file_id, label, err, failed_at)
            SELECT f.file_id,
                   COALESCE(NULLIF(TRIM(f.display_name), ''), NULLIF(TRIM(f.original_name), ''), 'File #' || f.file_id),
                   COALESCE(NULLIF(TRIM(f.eval_result_json->>'error'), ''), 'Evaluation failed'),
                   COALESCE(f.evaluated_at, f.updated_at::timestamptz, CURRENT_TIMESTAMP)
            FROM project_files f
            WHERE f.is_deleted = FALSE AND f.eval_status = 'Failed'
              AND NOT (f.category IN ('Claim', 'Claim_Receipt')
                   OR LOWER(COALESCE(f.linked_entity_type, '')) = 'claim'
                   OR f.relative_path ILIKE '_Inbox/Claims/%'
                   OR f.relative_path ILIKE '%/05_Claims/%');
        END IF;
    EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
    END;

    SELECT COUNT(*), COALESCE(EXTRACT(EPOCH FROM MAX(failed_at))::BIGINT, 0)::TEXT
    INTO v_cnt, v_fp
    FROM pg_temp.sksb_file_eval_errors;

    IF v_cnt = 0 THEN
        RETURN app.resolve_condition_notification('file_eval_error', v_mk);
    END IF;

    v_title := v_display || ': ' || v_cnt || ' file evaluation error(s)';

    SELECT string_agg('• ' || left(replace(replace(t.label, E'\r', ' '), E'\n', ' '), 60) || ': ' ||
                      left(replace(replace(t.err, E'\r', ' '), E'\n', ' '), 80),
                      E'\n' ORDER BY t.failed_at DESC, t.file_id DESC)
    INTO v_body
    FROM (
        SELECT file_id, label, err, failed_at
        FROM pg_temp.sksb_file_eval_errors
        ORDER BY failed_at DESC, file_id DESC
        LIMIT 3
    ) t;
    IF v_cnt > 3 THEN
        v_body := v_body || E'\n+' || (v_cnt - 3) || ' more';
    END IF;
    v_body := v_body || E'\nOpen Server Files to review or re-evaluate.';

    SELECT COALESCE(array_agg(DISTINCT u.user_id), ARRAY[]::INT[])
    INTO v_recipients
    FROM app.users u
    WHERE u.is_active = TRUE AND u.is_admin = FALSE
      AND (
        EXISTS (SELECT 1 FROM app.user_permissions p
                WHERE p.user_id = u.user_id AND p.manager_key = v_mk AND p.access_level = 'edit')
        OR EXISTS (SELECT 1 FROM app.access_delegations d
                   WHERE d.to_user_id = u.user_id AND (d.manager_key = v_mk OR d.manager_key IS NULL)
                     AND d.granted_level = 'edit'
                     AND d.revoked_at IS NULL
                     AND p_today BETWEEN d.starts_on AND d.ends_on)
      );

    RETURN app.apply_condition_notification(
        v_recipients, 'file_eval_error', 'file_eval_error', v_mk, v_mk,
        'urgent', 'sticky_urgent', v_title, v_body, 'open_manager', v_mk, v_fp, p_today);
END;
$$;

-- =========================================================================
-- DEBUG ADMIN EVALUATION (Bug Inbox / Dictionary / Office Manager)
-- =========================================================================
CREATE OR REPLACE FUNCTION app.evaluate_debug_notifications(p_today DATE, p_latest_release_version TEXT DEFAULT NULL)
RETURNS INT[]
LANGUAGE plpgsql
AS $$
DECLARE
    v_notify   INT[] := ARRAY[]::INT[];
    v_admins   INT[];
    v_cnt      INT;
    v_max_id   BIGINT;
    v_title    TEXT;
    v_module   TEXT;
    v_csv      TEXT;
    v_first5   TEXT;
    v_latest   TEXT := NULLIF(TRIM(COALESCE(p_latest_release_version, '')), '');
BEGIN
    IF NOT pg_try_advisory_xact_lock(hashtext('sksb_notif_eval_app_debug_sources')) THEN
        RETURN v_notify;
    END IF;

    SELECT COALESCE(array_agg(user_id ORDER BY user_id), ARRAY[]::INT[])
    INTO v_admins
    FROM app.users WHERE is_active = TRUE AND is_admin = TRUE;

    -- 1. Bug Inbox (sticky urgent; a brand-new bug re-pushes immediately)
    BEGIN
        SELECT COUNT(*) INTO v_cnt FROM public.bug_reports WHERE LOWER(COALESCE(status, '')) = 'open';
        IF v_cnt = 0 THEN
            v_notify := v_notify || app.resolve_condition_notification('debug_bug_inbox', 'open_bugs');
        ELSE
            SELECT b.bug_id, COALESCE(b.title, ''), COALESCE(b.source_module, '')
            INTO v_max_id, v_title, v_module
            FROM public.bug_reports b
            WHERE LOWER(COALESCE(b.status, '')) = 'open'
            ORDER BY b.bug_id DESC LIMIT 1;
            v_notify := v_notify || app.apply_condition_notification(
                v_admins, 'debug_bug_inbox', 'debug_bug_inbox', 'open_bugs', NULL,
                'urgent', 'sticky_urgent',
                'Bug Inbox: ' || v_cnt || ' open bug(s)',
                'Latest #' || v_max_id || ': ' || v_title || ' (' || v_module || ')',
                'open_bug_inbox', v_max_id::TEXT, v_max_id::TEXT, p_today);
        END IF;
    EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
    END;

    -- 2. Collective Dictionary (daily; a new suggestion re-pushes immediately)
    BEGIN
        SELECT COUNT(*), MAX(suggestion_id) INTO v_cnt, v_max_id
        FROM app.localization_suggestions WHERE status = 'pending';
        IF v_cnt = 0 THEN
            v_notify := v_notify || app.resolve_condition_notification('debug_dictionary', 'pending');
        ELSE
            v_notify := v_notify || app.apply_condition_notification(
                v_admins, 'debug_dictionary', 'debug_dictionary', 'pending', NULL,
                'normal', 'daily',
                'Dictionary: ' || v_cnt || ' pending suggestion(s)',
                'Community translation suggestions awaiting review.',
                'open_dictionary', v_max_id::TEXT, v_max_id::TEXT, p_today);
        END IF;
    EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
    END;

    -- 3. Office Manager outdated PCs (daily)
    IF v_latest IS NOT NULL THEN
        BEGIN
            SELECT COUNT(*),
                   string_agg(m, ',' ORDER BY m),
                   array_to_string((array_agg(m ORDER BY m))[1:5], ', ')
            INTO v_cnt, v_csv, v_first5
            FROM (
                SELECT DISTINCT TRIM(machine_name) AS m
                FROM app.client_devices
                WHERE last_seen_at >= CURRENT_TIMESTAMP - INTERVAL '7 days'
                  AND NULLIF(TRIM(machine_name), '') IS NOT NULL
                  AND NULLIF(TRIM(app_version), '') IS NOT NULL
                  AND app.compare_semver(v_latest, app_version) > 0
            ) d;
            IF v_cnt = 0 THEN
                v_notify := v_notify || app.resolve_condition_notification('debug_office_manager', 'outdated_pcs');
            ELSE
                v_notify := v_notify || app.apply_condition_notification(
                    v_admins, 'debug_office_manager', 'debug_office_manager', 'outdated_pcs', NULL,
                    'normal', 'daily',
                    'Office Manager: ' || v_cnt || ' outdated PC(s)',
                    'Older than v' || v_latest || ': ' || v_first5,
                    'open_office_manager', v_csv, left(v_csv, 128), p_today);
            END IF;
        EXCEPTION WHEN undefined_table OR undefined_column THEN NULL;
        END;
    END IF;

    RETURN v_notify;
END;
$$;

-- =========================================================================
-- MAIN ENTRY POINT (server-throttled, advisory-locked)
-- =========================================================================
CREATE OR REPLACE FUNCTION app.evaluate_notifications(
    p_scope                  TEXT DEFAULT 'all',
    p_force                  BOOLEAN DEFAULT FALSE,
    p_min_interval_seconds   INT DEFAULT 900,
    p_include_debug          BOOLEAN DEFAULT FALSE,
    p_latest_release_version TEXT DEFAULT NULL)
RETURNS BOOLEAN
LANGUAGE plpgsql
AS $$
DECLARE
    v_today  DATE := (CURRENT_TIMESTAMP AT TIME ZONE 'Asia/Singapore')::date;
    v_scope  TEXT := lower(trim(COALESCE(p_scope, 'all')));
    v_state  RECORD;
    v_notify INT[] := ARRAY[]::INT[];
    v_ids    INT[];
BEGIN
    IF NOT pg_try_advisory_xact_lock(hashtext('sksb_notif_eval_app_' || v_scope)) THEN
        RETURN FALSE;
    END IF;

    SELECT last_evaluated_at, last_eval_date INTO v_state
    FROM app.notification_eval_state WHERE scope_key = v_scope;
    IF FOUND AND NOT COALESCE(p_force, FALSE)
       AND v_state.last_eval_date = v_today
       AND v_state.last_evaluated_at > CURRENT_TIMESTAMP - make_interval(secs => GREATEST(COALESCE(p_min_interval_seconds, 0), 0)) THEN
        RETURN FALSE;
    END IF;

    INSERT INTO app.notification_eval_state (scope_key, last_evaluated_at, last_eval_date)
    VALUES (v_scope, CURRENT_TIMESTAMP, v_today)
    ON CONFLICT (scope_key) DO UPDATE
        SET last_evaluated_at = EXCLUDED.last_evaluated_at, last_eval_date = EXCLUDED.last_eval_date;

    IF v_scope = 'all' THEN
        v_notify := v_notify || app.evaluate_manager_expiry('staff', v_today);
        v_notify := v_notify || app.evaluate_manager_expiry('vehicle', v_today);
        v_notify := v_notify || app.evaluate_manager_expiry('project', v_today);
        v_notify := v_notify || app.evaluate_manager_file_eval_errors('project', v_today);
        v_notify := v_notify || app.evaluate_manager_file_eval_errors('claim', v_today);
        v_notify := v_notify || app.evaluate_manager_file_eval_errors('vehicle', v_today);
        IF COALESCE(p_include_debug, FALSE) THEN
            v_notify := v_notify || app.evaluate_debug_notifications(v_today, p_latest_release_version);
        END IF;
    ELSIF v_scope IN ('expiry:staff', 'expiry:vehicle', 'expiry:project') THEN
        v_notify := v_notify || app.evaluate_manager_expiry(substr(v_scope, 8), v_today);
    ELSIF v_scope IN ('file_eval:project', 'file_eval:claim', 'file_eval:vehicle') THEN
        v_notify := v_notify || app.evaluate_manager_file_eval_errors(substr(v_scope, 11), v_today);
    ELSIF v_scope = 'debug' THEN
        v_notify := v_notify || app.evaluate_debug_notifications(v_today, p_latest_release_version);
    END IF;

    SELECT COALESCE(array_agg(DISTINCT x ORDER BY x), ARRAY[]::INT[]) INTO v_ids
    FROM unnest(v_notify) AS x WHERE x IS NOT NULL;
    IF array_length(v_ids, 1) > 0 THEN
        PERFORM pg_notify('sksb_notify_app', array_to_string(v_ids, ','));
    END IF;

    RETURN TRUE;
END;
$$;

-- =========================================================================
-- FETCH & PUSH TRACKING
-- =========================================================================
CREATE OR REPLACE FUNCTION app.fetch_user_notifications(p_user_id INT, p_limit INT DEFAULT 50)
RETURNS TABLE (
    notification_id     BIGINT,
    user_id             INTEGER,
    category            VARCHAR(40),
    priority            VARCHAR(16),
    cadence             VARCHAR(20),
    title               VARCHAR(180),
    body                TEXT,
    manager_key         VARCHAR(40),
    source_type         VARCHAR(40),
    source_id           VARCHAR(120),
    actor_user_id       INTEGER,
    actor_display_name  VARCHAR(120),
    action_type         VARCHAR(30),
    action_payload      TEXT,
    content_fingerprint VARCHAR(128),
    is_read             BOOLEAN,
    read_at             TIMESTAMPTZ,
    is_resolved         BOOLEAN,
    resolved_at         TIMESTAMPTZ,
    created_at          TIMESTAMPTZ,
    updated_at          TIMESTAMPTZ,
    last_pushed_at      TIMESTAMPTZ,
    last_pushed_date    DATE,
    should_push         BOOLEAN)
LANGUAGE sql
STABLE
AS $$
    SELECT n.notification_id, n.user_id, n.category, n.priority, n.cadence, n.title, n.body,
           n.manager_key, n.source_type, n.source_id, n.actor_user_id, n.actor_display_name,
           n.action_type, n.action_payload, n.content_fingerprint, n.is_read, n.read_at,
           n.is_resolved, n.resolved_at, n.created_at, n.updated_at, n.last_pushed_at, n.last_pushed_date,
           CASE
               WHEN n.cadence IN ('daily', 'sticky_urgent')
                   THEN (n.last_pushed_date IS NULL
                         OR n.last_pushed_date < (CURRENT_TIMESTAMP AT TIME ZONE 'Asia/Singapore')::date)
               ELSE (n.last_pushed_at IS NULL OR n.updated_at > n.last_pushed_at)
           END
    FROM app.user_notifications n
    WHERE n.user_id = p_user_id AND NOT n.is_resolved
    ORDER BY CASE WHEN n.priority = 'urgent' THEN 0 ELSE 1 END, n.updated_at DESC
    LIMIT GREATEST(COALESCE(p_limit, 50), 1);
$$;

CREATE OR REPLACE FUNCTION app.mark_notifications_pushed(p_user_id INT, p_ids BIGINT[])
RETURNS VOID
LANGUAGE sql
AS $$
    UPDATE app.user_notifications
    SET last_pushed_at = CURRENT_TIMESTAMP,
        last_pushed_date = (CURRENT_TIMESTAMP AT TIME ZONE 'Asia/Singapore')::date
    WHERE user_id = p_user_id AND notification_id = ANY(p_ids);
$$;

-- Per-user notification delivery preferences (toast / sound / quiet hours / muted categories)
CREATE TABLE IF NOT EXISTS app.user_notification_preferences (
    user_id             INT PRIMARY KEY,
    toast_enabled       BOOLEAN NOT NULL DEFAULT TRUE,
    sound_enabled       BOOLEAN NOT NULL DEFAULT TRUE,
    quiet_hours_enabled BOOLEAN NOT NULL DEFAULT FALSE,
    quiet_start         TIME NOT NULL DEFAULT '22:00',
    quiet_end           TIME NOT NULL DEFAULT '07:00',
    muted_categories    TEXT[] NOT NULL DEFAULT '{}',
    updated_at          TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);
