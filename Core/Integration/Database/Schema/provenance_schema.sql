-- Reference migration for per-row / per-cell data provenance (Layer 2).
-- Release: app.row_provenance. Debug builds use debug.row_provenance (ProvenanceRepository.BuildSchemaSql rewrites the schema).
CREATE SCHEMA IF NOT EXISTS app;

CREATE TABLE IF NOT EXISTS app.row_provenance (
    table_key  TEXT        NOT NULL,
    row_key    TEXT        NOT NULL,
    row_source TEXT        NOT NULL DEFAULT '',
    created_by TEXT        NOT NULL DEFAULT '',
    created_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_by TEXT        NOT NULL DEFAULT '',
    updated_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    fields     JSONB       NOT NULL DEFAULT '{}'::jsonb,
    approved_by TEXT       NOT NULL DEFAULT '',
    approved_at TIMESTAMPTZ NULL,
    PRIMARY KEY (table_key, row_key)
);

ALTER TABLE app.row_provenance ADD COLUMN IF NOT EXISTS approved_by TEXT NOT NULL DEFAULT '', ADD COLUMN IF NOT EXISTS approved_at TIMESTAMPTZ NULL;

CREATE INDEX IF NOT EXISTS ix_row_provenance_table_updated
    ON app.row_provenance (table_key, updated_at DESC);

CREATE TABLE IF NOT EXISTS app.row_provenance_history (
    id         BIGSERIAL   PRIMARY KEY,
    table_key  TEXT        NOT NULL,
    row_key    TEXT        NOT NULL,
    field_key  TEXT        NOT NULL,
    old_value  TEXT        NULL,
    new_value  TEXT        NULL,
    changed_by TEXT        NOT NULL DEFAULT '',
    changed_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    via        TEXT        NULL
);
CREATE INDEX IF NOT EXISTS ix_row_prov_hist_lookup
    ON app.row_provenance_history (table_key, row_key, field_key, changed_at DESC);

DO $$ BEGIN
    ALTER TABLE app.row_provenance OWNER TO sksb_server;
    ALTER TABLE app.row_provenance_history OWNER TO sksb_server;
EXCEPTION WHEN insufficient_privilege THEN NULL;
END $$;

DO $$ BEGIN
    GRANT USAGE ON SCHEMA app TO sksb_ai_reader;
    GRANT SELECT ON app.row_provenance TO sksb_ai_reader;
    GRANT SELECT ON app.row_provenance_history TO sksb_ai_reader;
EXCEPTION WHEN OTHERS THEN NULL;
END $$;
