-- =========================================================================
-- AUTH & ACCESS CONTROL (always lives in schema 'app'; never mirrored to 'debug')
-- Idempotent: safe to run on every app start.
-- =========================================================================
CREATE SCHEMA IF NOT EXISTS app;

CREATE TABLE IF NOT EXISTS app.users (
    user_id              SERIAL PRIMARY KEY,
    staff_id             BIGINT NULL UNIQUE,
    username             VARCHAR(60) NOT NULL UNIQUE,
    display_name         VARCHAR(120) NOT NULL DEFAULT '',
    email                VARCHAR(200) NULL,
    email_notify_mode    VARCHAR(20) NOT NULL DEFAULT 'daily_digest',
    fallback_managers    TEXT NOT NULL DEFAULT '',
    password_hash        TEXT NULL,
    is_admin             BOOLEAN NOT NULL DEFAULT FALSE,
    is_active            BOOLEAN NOT NULL DEFAULT TRUE,
    erp_username         VARCHAR(80) NULL,
    must_change_password BOOLEAN NOT NULL DEFAULT FALSE,
    created_at           TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at           TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    last_login_at        TIMESTAMPTZ NULL,
    avatar_png           BYTEA NULL
);

ALTER TABLE app.users ADD COLUMN IF NOT EXISTS avatar_png BYTEA NULL;

CREATE TABLE IF NOT EXISTS app.user_permissions (
    user_id      INTEGER NOT NULL REFERENCES app.users(user_id) ON DELETE CASCADE,
    manager_key  VARCHAR(40) NOT NULL,
    access_level VARCHAR(20) NOT NULL CHECK (access_level IN ('none', 'read_only', 'edit')),
    updated_by   VARCHAR(60) NOT NULL DEFAULT '',
    updated_at   TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (user_id, manager_key)
);

CREATE TABLE IF NOT EXISTS app.access_delegations (
    delegation_id BIGSERIAL PRIMARY KEY,
    from_user_id  INTEGER NOT NULL REFERENCES app.users(user_id) ON DELETE CASCADE,
    to_user_id    INTEGER NOT NULL REFERENCES app.users(user_id) ON DELETE CASCADE,
    manager_key   VARCHAR(40) NULL,
    granted_level VARCHAR(20) NOT NULL DEFAULT 'edit' CHECK (granted_level IN ('read_only', 'edit')),
    starts_on     DATE NOT NULL,
    ends_on       DATE NOT NULL,
    reason        TEXT NOT NULL DEFAULT '',
    revoked_at    TIMESTAMPTZ NULL,
    created_by    VARCHAR(60) NOT NULL DEFAULT '',
    created_at    TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CHECK (from_user_id <> to_user_id),
    CHECK (ends_on >= starts_on)
);

CREATE TABLE IF NOT EXISTS app.device_bindings (
    machine_guid    VARCHAR(80) PRIMARY KEY,
    machine_name    VARCHAR(120) NOT NULL DEFAULT '',
    default_user_id INTEGER NOT NULL REFERENCES app.users(user_id) ON DELETE CASCADE,
    bound_by        VARCHAR(60) NOT NULL DEFAULT '',
    bound_at        TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    last_seen_at    TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS app.known_devices (
    machine_guid VARCHAR(80)  PRIMARY KEY,
    machine_name VARCHAR(120) NOT NULL DEFAULT '',
    windows_user VARCHAR(120) NOT NULL DEFAULT '',
    last_seen_at TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS app.user_templates (
    user_id         INTEGER NOT NULL REFERENCES app.users(user_id) ON DELETE CASCADE,
    template_name   VARCHAR(120) NOT NULL,
    file_bytes      BYTEA NOT NULL,
    sha256          VARCHAR(64) NOT NULL,
    updated_at      TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_machine VARCHAR(120) NOT NULL DEFAULT '',
    PRIMARY KEY (user_id, template_name)
);

CREATE TABLE IF NOT EXISTS app.auth_audit_log (
    log_id             BIGSERIAL PRIMARY KEY,
    event_type         VARCHAR(30) NOT NULL,
    username           VARCHAR(60) NOT NULL,
    acting_as_override BOOLEAN NOT NULL DEFAULT FALSE,
    default_username   VARCHAR(60) NULL,
    machine_guid       VARCHAR(80) NOT NULL DEFAULT '',
    machine_name       VARCHAR(120) NOT NULL DEFAULT '',
    windows_user       VARCHAR(120) NOT NULL DEFAULT '',
    build_mode         VARCHAR(16) NOT NULL DEFAULT 'Release',
    created_at         TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS ix_access_delegations_to_user
    ON app.access_delegations (to_user_id, starts_on, ends_on);
CREATE INDEX IF NOT EXISTS ix_auth_audit_log_created_at
    ON app.auth_audit_log (created_at DESC);
CREATE INDEX IF NOT EXISTS ix_users_staff_id
    ON app.users (staff_id);
