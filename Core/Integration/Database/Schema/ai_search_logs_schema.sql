CREATE SCHEMA IF NOT EXISTS app;

CREATE TABLE IF NOT EXISTS app.ai_search_logs (
    log_id          BIGSERIAL PRIMARY KEY,
    session_id      UUID        NOT NULL,
    turn_index      INT         NOT NULL DEFAULT 0,
    user_id         INT         NULL,
    username        TEXT        NULL,
    surface         TEXT        NOT NULL DEFAULT 'portal',
    user_query      TEXT        NOT NULL,
    ai_answer       TEXT        NULL,
    tools_used      TEXT        NULL,
    display_manager TEXT        NULL,
    success         BOOLEAN     NOT NULL DEFAULT TRUE,
    error_message   TEXT        NULL,
    duration_ms     INT         NULL,
    created_at      TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS ix_ai_search_logs_created_at
    ON app.ai_search_logs (created_at DESC);

CREATE INDEX IF NOT EXISTS ix_ai_search_logs_user_created
    ON app.ai_search_logs (user_id, created_at DESC);
