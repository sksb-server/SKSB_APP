-- Append-only entity change audit log (field-level diffs per row).
-- NOTE: This migration is EXPLICITLY APPLIED to PostgreSQL by an operator (pilot triggers on
-- public.project_master and public.daily_project_schedules). It is NOT run automatically by client
-- startup (EnsureSchema), so it never touches prod unexpectedly.
-- Actor/source/reason come from transaction-local settings (app.actor / app.source / app.reason),
-- set by PostgreSqlService.ExecuteInTransaction via set_config(..., true).
CREATE SCHEMA IF NOT EXISTS app;

CREATE TABLE IF NOT EXISTS app.entity_change_log (
    id             BIGSERIAL   PRIMARY KEY,
    schema_name    TEXT        NOT NULL,
    table_name     TEXT        NOT NULL,
    row_key        TEXT        NOT NULL,
    action         TEXT        NOT NULL CHECK (action IN ('INSERT', 'UPDATE', 'DELETE')),
    changed_fields JSONB       NULL,  -- UPDATE: {"col": {"old": <old>, "new": <new>}}
    old_row        JSONB       NULL,  -- DELETE
    new_row        JSONB       NULL,  -- INSERT
    changed_by     TEXT        NOT NULL DEFAULT '',
    source         TEXT        NOT NULL DEFAULT '',
    reason         TEXT        NOT NULL DEFAULT '',
    tx_id          BIGINT      NOT NULL DEFAULT txid_current(),
    changed_at     TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS ix_entity_change_log_lookup
    ON app.entity_change_log (table_name, row_key, changed_at DESC);

CREATE INDEX IF NOT EXISTS ix_entity_change_log_changed_at
    ON app.entity_change_log (changed_at DESC);

-- Generic audit trigger. TG_ARGV = primary-key column names joined with '|' to form row_key.
CREATE OR REPLACE FUNCTION app.trg_log_entity_change() RETURNS trigger
LANGUAGE plpgsql AS $fn$
DECLARE
    v_actor  TEXT := COALESCE(NULLIF(current_setting('app.actor', true), ''), '');
    v_source TEXT := COALESCE(NULLIF(current_setting('app.source', true), ''), '');
    v_reason TEXT := COALESCE(NULLIF(current_setting('app.reason', true), ''), '');
    v_old_j  JSONB;
    v_new_j  JSONB;
    v_key_j  JSONB;
    v_key    TEXT := '';
    v_diff   JSONB := '{}'::jsonb;
    v_col    TEXT;
    i        INT;
BEGIN
    IF TG_OP = 'DELETE' THEN
        v_old_j := to_jsonb(OLD);
        v_key_j := v_old_j;
    ELSE
        v_new_j := to_jsonb(NEW);
        v_key_j := v_new_j;
        IF TG_OP = 'UPDATE' THEN v_old_j := to_jsonb(OLD); END IF;
    END IF;

    FOR i IN 0 .. TG_NARGS - 1 LOOP
        v_key := v_key || CASE WHEN i > 0 THEN '|' ELSE '' END || COALESCE(v_key_j ->> TG_ARGV[i], '');
    END LOOP;

    IF TG_OP = 'INSERT' THEN
        INSERT INTO app.entity_change_log (schema_name, table_name, row_key, action, new_row, changed_by, source, reason)
        VALUES (TG_TABLE_SCHEMA, TG_TABLE_NAME, v_key, 'INSERT', v_new_j, v_actor, v_source, v_reason);
        RETURN NEW;
    ELSIF TG_OP = 'DELETE' THEN
        INSERT INTO app.entity_change_log (schema_name, table_name, row_key, action, old_row, changed_by, source, reason)
        VALUES (TG_TABLE_SCHEMA, TG_TABLE_NAME, v_key, 'DELETE', v_old_j, v_actor, v_source, v_reason);
        RETURN OLD;
    END IF;

    -- UPDATE: diff over the union of keys, ignoring bookkeeping timestamps.
    FOR v_col IN
        SELECT k FROM (SELECT jsonb_object_keys(v_old_j) AS k UNION SELECT jsonb_object_keys(v_new_j)) u
        WHERE k NOT IN ('updated_at', 'status_updated_at')
    LOOP
        IF (v_old_j -> v_col) IS DISTINCT FROM (v_new_j -> v_col) THEN
            v_diff := v_diff || jsonb_build_object(v_col, jsonb_build_object('old', v_old_j -> v_col, 'new', v_new_j -> v_col));
        END IF;
    END LOOP;

    IF v_diff = '{}'::jsonb THEN
        RETURN NEW; -- no meaningful change; skip noisy row
    END IF;

    INSERT INTO app.entity_change_log (schema_name, table_name, row_key, action, changed_fields, changed_by, source, reason)
    VALUES (TG_TABLE_SCHEMA, TG_TABLE_NAME, v_key, 'UPDATE', v_diff, v_actor, v_source, v_reason);
    RETURN NEW;
END
$fn$;

DO $$ BEGIN
    ALTER TABLE app.entity_change_log OWNER TO sksb_server;
    ALTER FUNCTION app.trg_log_entity_change() OWNER TO sksb_server;
EXCEPTION WHEN insufficient_privilege THEN NULL;
END $$;

-- Audit triggers (idempotent; skipped when the target table does not exist).
DO $$ BEGIN
    IF to_regclass('public.project_master') IS NOT NULL THEN
        DROP TRIGGER IF EXISTS trg_audit_project_master ON public.project_master;
        CREATE TRIGGER trg_audit_project_master
            AFTER INSERT OR UPDATE OR DELETE ON public.project_master
            FOR EACH ROW EXECUTE FUNCTION app.trg_log_entity_change('project_id');
    END IF;
END $$;

DO $$ BEGIN
    IF to_regclass('public.daily_project_schedules') IS NOT NULL THEN
        DROP TRIGGER IF EXISTS trg_audit_daily_project_schedules ON public.daily_project_schedules;
        CREATE TRIGGER trg_audit_daily_project_schedules
            AFTER INSERT OR UPDATE OR DELETE ON public.daily_project_schedules
            FOR EACH ROW EXECUTE FUNCTION app.trg_log_entity_change('schedule_date', 'shift', 'slot_index');
    END IF;
END $$;

DO $$
DECLARE
    t RECORD;
BEGIN
    FOR t IN SELECT * FROM (VALUES
        ('claims_master', 'claim_id'),
        ('vehicle_master', 'vehicle_plate'),
        ('vehicle_maintenance', 'maintenance_id'),
        ('vehicle_services', 'service_id'),
        ('vehicle_road_taxes', 'road_tax_id'),
        ('vehicle_inspections', 'inspection_id'),
        ('vehicle_permits', 'permit_id'),
        ('vehicle_insurances', 'insurance_id'),
        ('vehicle_insurance_claims', 'claim_id'),
        ('vehicle_odometers', 'odometer_id'),
        ('staff_master', 'staff_id'),
        ('staff_leaves', 'leave_id'),
        ('staff_salaries', 'salary_id'),
        ('staff_skill_licenses', 'skill_license_id'),
        ('staff_vehicle_licenses', 'vehicle_license_id'),
        ('staff_work_permits', 'permit_id'),
        ('staff_bank_history', 'bank_history_id'),
        ('company_master', 'company_id'),
        ('company_bank_accounts', 'id')
    ) AS v(tbl, pk)
    LOOP
        IF to_regclass('public.' || t.tbl) IS NOT NULL THEN
            EXECUTE format('DROP TRIGGER IF EXISTS %I ON public.%I', 'trg_audit_' || t.tbl, t.tbl);
            EXECUTE format('CREATE TRIGGER %I AFTER INSERT OR UPDATE OR DELETE ON public.%I '
                           'FOR EACH ROW EXECUTE FUNCTION app.trg_log_entity_change(%L)',
                           'trg_audit_' || t.tbl, t.tbl, t.pk);
        END IF;
    END LOOP;
END $$;

DO $$ BEGIN
    GRANT USAGE ON SCHEMA app TO sksb_ai_reader;
    GRANT SELECT ON app.entity_change_log TO sksb_ai_reader;
EXCEPTION WHEN OTHERS THEN NULL;
END $$;
