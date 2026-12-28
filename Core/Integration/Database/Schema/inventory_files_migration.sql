-- =============================================================================
-- INVENTORY FILES (File Vault table for Inventory Manager photos / check-in / check-out evidence)
-- entity_type: 'item' (item_code) | 'tool' (asset_code) | 'tx' (tx_id::text)
-- Idempotent: safe to re-run. Run as sksb_server (or append OWNER TO sksb_server).
-- =============================================================================

CREATE TABLE IF NOT EXISTS public.inventory_files (
    file_id            BIGSERIAL PRIMARY KEY,
    entity_type        VARCHAR(16)  NOT NULL CHECK (entity_type IN ('item', 'tool', 'tx')),
    entity_id          VARCHAR(80)  NOT NULL,
    category           VARCHAR(64)  NOT NULL DEFAULT 'Photo',
    display_name       VARCHAR(255) NOT NULL DEFAULT '',
    original_name      VARCHAR(255) NOT NULL DEFAULT '',
    content_type       VARCHAR(128) NOT NULL DEFAULT 'application/octet-stream',
    file_size          BIGINT       NOT NULL DEFAULT 0,
    sha256_hash        VARCHAR(64)  NOT NULL DEFAULT '',
    relative_path      TEXT         NOT NULL,
    source             VARCHAR(64)  NOT NULL DEFAULT 'Manual',
    document_date      DATE         NULL,
    description        TEXT         NOT NULL DEFAULT '',
    uploaded_by        VARCHAR(128) NOT NULL DEFAULT '',
    uploaded_machine   VARCHAR(128) NOT NULL DEFAULT '',
    uploaded_at        TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at         TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_by         VARCHAR(128) NULL,
    is_deleted         BOOLEAN      NOT NULL DEFAULT FALSE,
    deleted_at         TIMESTAMPTZ  NULL,
    deleted_by         TEXT         NULL,
    file_origin        TEXT         NOT NULL DEFAULT 'AppUpload',
    eval_status        TEXT         NOT NULL DEFAULT 'PreExisting',
    eval_result_json   JSONB        NOT NULL DEFAULT '{}'::jsonb,
    evaluated_at       TIMESTAMPTZ  NULL,
    evaluated_by       TEXT         NULL,
    review_status      VARCHAR(32)  NOT NULL DEFAULT 'Pending_Review',
    review_reason      TEXT         NULL,
    reviewed_by        TEXT         NULL,
    reviewed_at        TIMESTAMPTZ  NULL
);

CREATE INDEX IF NOT EXISTS ix_inventory_files_entity
    ON public.inventory_files (entity_type, entity_id) WHERE NOT is_deleted;

CREATE INDEX IF NOT EXISTS ix_inventory_files_category
    ON public.inventory_files (category) WHERE NOT is_deleted;

CREATE UNIQUE INDEX IF NOT EXISTS ux_inventory_files_relative_path
    ON public.inventory_files (relative_path) WHERE NOT is_deleted;

CREATE INDEX IF NOT EXISTS ix_inventory_files_review_status
    ON public.inventory_files (review_status) WHERE NOT is_deleted;

DO $$
BEGIN
    IF EXISTS (SELECT 1 FROM pg_roles WHERE rolname = 'sksb_server') THEN
        GRANT SELECT, INSERT, UPDATE, DELETE ON TABLE public.inventory_files TO sksb_server;
        GRANT USAGE, SELECT ON SEQUENCE public.inventory_files_file_id_seq TO sksb_server;
    END IF;
END $$;
