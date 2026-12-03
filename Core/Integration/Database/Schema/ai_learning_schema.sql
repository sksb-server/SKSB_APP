CREATE SCHEMA IF NOT EXISTS app;

CREATE TABLE IF NOT EXISTS app.ai_import_patterns (
    domain           VARCHAR(16)  NOT NULL,
    pattern_kind     VARCHAR(24)  NOT NULL,
    pattern_key      VARCHAR(160) NOT NULL,
    target_value     VARCHAR(80)  NOT NULL,
    secondary_value  VARCHAR(160) NOT NULL DEFAULT '',
    hit_count        INT          NOT NULL DEFAULT 1,
    correction_count INT          NOT NULL DEFAULT 0,
    updated_at       TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (domain, pattern_kind, pattern_key, target_value)
);

CREATE INDEX IF NOT EXISTS ix_ai_import_patterns_domain
    ON app.ai_import_patterns (domain, pattern_kind);
