-- =========================================================================
-- Central application settings (shared 'app' schema). Idempotent DDL.
-- =========================================================================
CREATE SCHEMA IF NOT EXISTS app;

CREATE TABLE IF NOT EXISTS app.settings (
    setting_key   VARCHAR(100) PRIMARY KEY,
    setting_value TEXT         NOT NULL DEFAULT '',
    description   TEXT         NOT NULL DEFAULT '',
    updated_by    VARCHAR(120) NOT NULL DEFAULT '',
    updated_at    TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);

INSERT INTO app.settings (setting_key, setting_value, description)
VALUES
    ('gemini_api_key', '', 'Google Gemini API key for AI document extraction'),
    ('gemini_model', 'gemini-4-helium', 'Default Gemini model for AI document extraction'),
    ('gemini_fallback_models', 'gemini-3.8-flash,gemini-3.5-flash-lite', 'Comma-separated fallback Gemini models, tried in order'),
    ('gemini_lite_model', 'gemini-3.5-flash-lite', 'Lightweight Gemini model for fast file classification'),
    ('min_compatible_version', '1.0.0', 'Minimum client version allowed to commit saves to PostgreSQL')
ON CONFLICT (setting_key) DO NOTHING;
