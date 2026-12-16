-- In-app manager comments. Release uses app.*; Debug builds rewrite to debug.* (created empty on debug mirror, never copied from app).
CREATE SCHEMA IF NOT EXISTS app;

CREATE TABLE IF NOT EXISTS app.manager_comments (
    comment_id          BIGSERIAL PRIMARY KEY,
    manager_key         VARCHAR(40)  NOT NULL CHECK (manager_key IN ('schedule', 'project', 'staff', 'vehicle', 'claim')),
    scope_type          VARCHAR(20)  NOT NULL CHECK (scope_type IN ('record', 'sheet', 'manager')),
    sheet_name          VARCHAR(120) NOT NULL DEFAULT '',
    table_name          VARCHAR(120) NOT NULL DEFAULT '',
    record_key          VARCHAR(200) NOT NULL DEFAULT '',
    record_label        VARCHAR(240) NOT NULL DEFAULT '',
    column_header       VARCHAR(120) NOT NULL DEFAULT '',
    cell_address        VARCHAR(20)  NOT NULL DEFAULT '',
    parent_comment_id   BIGINT NULL REFERENCES app.manager_comments(comment_id) ON DELETE CASCADE,
    author_user_id      INTEGER NOT NULL REFERENCES app.users(user_id) ON DELETE RESTRICT,
    body                TEXT NOT NULL CHECK (LENGTH(TRIM(body)) > 0),
    mentioned_user_ids  INTEGER[] NOT NULL DEFAULT '{}',
    edited_at          TIMESTAMPTZ NULL,
    status              VARCHAR(20) NOT NULL DEFAULT 'open' CHECK (status IN ('open', 'resolved', 'archived')),
    resolved_by_user_id INTEGER NULL REFERENCES app.users(user_id) ON DELETE SET NULL,
    resolved_at         TIMESTAMPTZ NULL,
    archived_by_user_id INTEGER NULL REFERENCES app.users(user_id) ON DELETE SET NULL,
    archived_at         TIMESTAMPTZ NULL,
    created_at          TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at          TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
);

ALTER TABLE app.manager_comments ADD COLUMN IF NOT EXISTS mentioned_user_ids INTEGER[] NOT NULL DEFAULT '{}';

CREATE TABLE IF NOT EXISTS app.manager_comment_reads (
    user_id      INTEGER NOT NULL REFERENCES app.users(user_id) ON DELETE CASCADE,
    manager_key  VARCHAR(40) NOT NULL CHECK (manager_key IN ('schedule', 'project', 'staff', 'vehicle', 'claim')),
    last_read_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (user_id, manager_key)
);

CREATE INDEX IF NOT EXISTS ix_manager_comments_lookup
    ON app.manager_comments (manager_key, status, created_at DESC);
CREATE INDEX IF NOT EXISTS ix_manager_comments_anchor
    ON app.manager_comments (manager_key, table_name, record_key) WHERE scope_type = 'record';
CREATE INDEX IF NOT EXISTS ix_manager_comments_parent
    ON app.manager_comments (parent_comment_id) WHERE parent_comment_id IS NOT NULL;
CREATE INDEX IF NOT EXISTS ix_manager_comments_mentioned
    ON app.manager_comments USING GIN (mentioned_user_ids);
