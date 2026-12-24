-- =============================================================================
-- COMPANY FILES (File Vault table for Company Manager Documents tab)
-- Mirrors public.staff_files / public.vehicle_files with company_id FK.
-- Idempotent: safe to re-run.
-- =============================================================================

CREATE TABLE IF NOT EXISTS public.company_files (
    file_id            BIGSERIAL PRIMARY KEY,
    company_id         INTEGER REFERENCES public.company_master(company_id) ON UPDATE CASCADE ON DELETE SET NULL,
    category           VARCHAR(64)  NOT NULL DEFAULT 'Other',
    display_name       VARCHAR(255) NOT NULL DEFAULT '',
    original_name      VARCHAR(255) NOT NULL DEFAULT '',
    content_type       VARCHAR(128) NOT NULL DEFAULT 'application/octet-stream',
    file_size          BIGINT       NOT NULL DEFAULT 0,
    sha256_hash        VARCHAR(64)  NOT NULL DEFAULT '',
    relative_path      TEXT         NOT NULL,
    source             VARCHAR(64)  NOT NULL DEFAULT 'Manual',
    document_date      DATE         NULL,
    expiry_date        DATE         NULL,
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
    linked_entity_type TEXT         NULL,
    linked_entity_id   TEXT         NULL,
    review_status      VARCHAR(32)  NOT NULL DEFAULT 'Pending_Review',
    review_reason      TEXT         NULL,
    reviewed_by        TEXT         NULL,
    reviewed_at        TIMESTAMPTZ  NULL
);

CREATE INDEX IF NOT EXISTS ix_company_files_company_id
    ON public.company_files (company_id) WHERE NOT is_deleted;

CREATE INDEX IF NOT EXISTS ix_company_files_category
    ON public.company_files (category) WHERE NOT is_deleted;

CREATE UNIQUE INDEX IF NOT EXISTS ux_company_files_relative_path
    ON public.company_files (relative_path) WHERE NOT is_deleted;

CREATE INDEX IF NOT EXISTS ix_company_files_review_status
    ON public.company_files (review_status) WHERE NOT is_deleted;

DO $$
BEGIN
    IF EXISTS (SELECT 1 FROM pg_roles WHERE rolname = 'sksb_server') THEN
        GRANT SELECT, INSERT, UPDATE, DELETE ON TABLE public.company_files TO sksb_server;
        GRANT USAGE, SELECT ON SEQUENCE public.company_files_file_id_seq TO sksb_server;
    END IF;
END $$;
