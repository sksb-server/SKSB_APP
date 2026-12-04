-- =========================================================================
-- PER-USER NOTIFICATIONS (idempotent; Debug builds rewrite app.user_notifications -> debug.user_notifications)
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

CREATE INDEX IF NOT EXISTS ix_user_notifications_inbox
    ON app.user_notifications (user_id, is_resolved, priority, updated_at DESC);
CREATE INDEX IF NOT EXISTS ix_user_notifications_source
    ON app.user_notifications (source_type, source_id) WHERE NOT is_resolved;
