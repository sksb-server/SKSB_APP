-- =========================================================================
-- ClaimManager Phase A — idempotent PostgreSQL migration.
-- Mirrors ServerDispatcher.SqlEnsureClaimSchema (Database.ServerDispatcher.Claim.cs); keep both in sync.
-- Safe to re-run: CREATE ... IF NOT EXISTS / ADD COLUMN IF NOT EXISTS only, never drops data.
-- =========================================================================

-- 1. SQL Accounting claim types (GL_ACC 'CO' / 'EP', per-vehicle children collapsed out)
CREATE TABLE IF NOT EXISTS lookup_sql_claim_types (
    gl_code                VARCHAR(40)  PRIMARY KEY,
    description            VARCHAR(320) NOT NULL DEFAULT '',
    acc_type               VARCHAR(8)   NOT NULL DEFAULT '',
    requires_vehicle_plate BOOLEAN      NOT NULL DEFAULT FALSE,
    is_active              BOOLEAN      NOT NULL DEFAULT TRUE,
    updated_at             TIMESTAMP    DEFAULT CURRENT_TIMESTAMP
);

-- 2. Per-vehicle GL sub-accounts (children of 906-000 / 960-000)
CREATE TABLE IF NOT EXISTS lookup_sql_vehicle_gl_accounts (
    gl_code            VARCHAR(40)  PRIMARY KEY,
    parent_gl_code     VARCHAR(40)  NOT NULL,
    vehicle_plate_norm VARCHAR(32)  NOT NULL DEFAULT '',
    description        VARCHAR(320) NOT NULL DEFAULT '',
    is_disposed        BOOLEAN      NOT NULL DEFAULT FALSE,
    is_active          BOOLEAN      NOT NULL DEFAULT TRUE,
    updated_at         TIMESTAMP    DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS ix_lookup_sql_vehicle_gl_parent_plate
    ON lookup_sql_vehicle_gl_accounts (parent_gl_code, vehicle_plate_norm);

-- 3. Claims
CREATE TABLE IF NOT EXISTS claims_master (
    claim_id         BIGSERIAL     PRIMARY KEY,
    receipt_date     DATE          NOT NULL,
    project_id       VARCHAR(80)   NOT NULL,
    staff_id         BIGINT        NOT NULL,
    other_staffs     TEXT          DEFAULT '',
    claim_type_code  VARCHAR(40)   NOT NULL,
    vehicle_plate    VARCHAR(32)   DEFAULT '',
    resolved_gl_code VARCHAR(40)   DEFAULT '',
    description      TEXT          DEFAULT '',
    vendor_name      VARCHAR(256)  DEFAULT '',
    receipt_no       VARCHAR(80)   DEFAULT '',
    amount           NUMERIC(14,2) NOT NULL DEFAULT 0,
    tax_code         VARCHAR(16)   DEFAULT '',
    tax_amount       NUMERIC(14,2) NOT NULL DEFAULT 0,
    status           VARCHAR(16)   NOT NULL DEFAULT 'Draft',
    pv_no            VARCHAR(80)   DEFAULT '',
    payout_date      DATE          NULL,
    remarks          TEXT          DEFAULT '',
    receipt_file_id   BIGINT        NULL,
    receipt_file_name VARCHAR(255)  NOT NULL DEFAULT '',
    approved_by       VARCHAR(120)  NOT NULL DEFAULT '',
    approved_date     DATE          NULL,
    submitted_via     VARCHAR(32)   NOT NULL DEFAULT 'Excel',
    created_at       TIMESTAMP     DEFAULT CURRENT_TIMESTAMP,
    updated_at       TIMESTAMP     DEFAULT CURRENT_TIMESTAMP
);
-- Phase B: receipt file + approval tracking + submission source (idempotent for existing databases)
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS receipt_file_id   BIGINT       NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS receipt_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS approved_by       VARCHAR(120) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS approved_date     DATE         NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS submitted_via     VARCHAR(32)  NOT NULL DEFAULT 'Excel';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS erp_dockey       BIGINT      NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS erp_dtlkey       BIGINT      NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS erp_project_code VARCHAR(40) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS sql_account_project_code VARCHAR(40) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS direction        VARCHAR(8)  NOT NULL DEFAULT 'Out';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS flow_type        VARCHAR(32) NOT NULL DEFAULT 'Petty Cash';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS due_date         DATE        NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS erp_source_table VARCHAR(16) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS company_code     VARCHAR(40) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS payment_method_gl VARCHAR(40) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS paying_company VARCHAR(120) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS payroll_run_id BIGINT NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS payroll_payout_key VARCHAR(64) NULL;
CREATE UNIQUE INDEX IF NOT EXISTS uq_claims_master_payroll_payout_key
    ON claims_master (payroll_payout_key) WHERE payroll_payout_key IS NOT NULL;
CREATE INDEX IF NOT EXISTS ix_claims_master_payroll_run_id
    ON claims_master (payroll_run_id) WHERE payroll_run_id IS NOT NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS settled_payroll_run_id BIGINT NULL;
CREATE INDEX IF NOT EXISTS ix_claims_master_settled_payroll_run_id
    ON claims_master (settled_payroll_run_id) WHERE settled_payroll_run_id IS NOT NULL;
CREATE TABLE IF NOT EXISTS lookup_sql_payment_accounts (
    gl_code          VARCHAR(40)  PRIMARY KEY,
    description      VARCHAR(160) NOT NULL DEFAULT '',
    special_acc_type VARCHAR(8)   NOT NULL DEFAULT '',
    updated_at       TIMESTAMP    DEFAULT CURRENT_TIMESTAMP
);
UPDATE claims_master SET erp_source_table = 'GL_CBDTL' WHERE erp_source_table = '' AND erp_dtlkey IS NOT NULL;
CREATE UNIQUE INDEX IF NOT EXISTS ux_claims_master_erp_dtlkey
    ON claims_master (erp_dtlkey) WHERE erp_dtlkey IS NOT NULL;
CREATE UNIQUE INDEX IF NOT EXISTS ux_claims_master_erp_doc
    ON claims_master (erp_source_table, erp_dockey) WHERE erp_source_table IN ('AP_PI', 'AR_IV') AND erp_dockey IS NOT NULL;
CREATE INDEX IF NOT EXISTS ix_claims_master_direction_flow ON claims_master (direction, flow_type);
CREATE INDEX IF NOT EXISTS ix_claims_master_project_id   ON claims_master (project_id);
CREATE INDEX IF NOT EXISTS ix_claims_master_staff_id     ON claims_master (staff_id);
CREATE INDEX IF NOT EXISTS ix_claims_master_receipt_date ON claims_master (receipt_date);
CREATE INDEX IF NOT EXISTS ix_claims_master_status       ON claims_master (status);
CREATE INDEX IF NOT EXISTS ix_claims_master_pv_no        ON claims_master (pv_no);
CREATE TABLE IF NOT EXISTS claim_files (
    claim_id   BIGINT       NOT NULL REFERENCES claims_master(claim_id) ON DELETE CASCADE,
    file_id    BIGINT       NOT NULL,
    file_name  VARCHAR(255) NOT NULL DEFAULT '',
    doc_type   VARCHAR(40)  NOT NULL DEFAULT 'Receipt',
    sort_order INT          NOT NULL DEFAULT 0,
    linked_at  TIMESTAMP    NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (claim_id, file_id)
);
CREATE INDEX IF NOT EXISTS ix_claim_files_claim_id ON claim_files (claim_id);
INSERT INTO claim_files (claim_id, file_id, file_name, doc_type, sort_order)
SELECT claim_id, receipt_file_id, receipt_file_name, 'Receipt', 0
FROM claims_master
WHERE receipt_file_id IS NOT NULL AND receipt_file_id > 0
ON CONFLICT (claim_id, file_id) DO NOTHING;

-- 3b. Backfill paying_company from the project's company (idempotent)
UPDATE claims_master c
SET paying_company = TRIM(cm.short_company_name)
FROM project_master pm
JOIN company_master cm ON cm.company_id = pm.company_id
WHERE COALESCE(TRIM(c.paying_company), '') = ''
  AND COALESCE(TRIM(c.project_id), '') <> ''
  AND UPPER(TRIM(pm.project_id)) = UPPER(TRIM(c.project_id))
  AND COALESCE(TRIM(cm.short_company_name), '') <> '';

-- 4. Forward-only sequence sync (never moves backwards past in-flight nextval values)
SELECT setval('claims_master_claim_id_seq', m.max_id, true)
FROM (SELECT MAX(claim_id) AS max_id FROM claims_master) m
WHERE m.max_id IS NOT NULL
  AND m.max_id > (SELECT CASE WHEN is_called THEN last_value ELSE last_value - 1 END FROM claims_master_claim_id_seq);
