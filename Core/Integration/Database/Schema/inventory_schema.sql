CREATE TABLE IF NOT EXISTS inventory_locations (
    location_code    VARCHAR(40)  PRIMARY KEY,
    location_name    VARCHAR(160) NOT NULL,
    location_type    VARCHAR(24)  NOT NULL DEFAULT 'Store',
    project_id       VARCHAR(80)  NULL,
    owner_company_id BIGINT       NULL,
    is_active        BOOLEAN      NOT NULL DEFAULT TRUE,
    remarks          TEXT         NOT NULL DEFAULT '',
    created_at       TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at       TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS inventory_items (
    item_code             VARCHAR(60)   PRIMARY KEY,
    item_name             VARCHAR(240)  NOT NULL,
    category              VARCHAR(40)   NOT NULL DEFAULT 'Other',
    uom                   VARCHAR(24)   NOT NULL DEFAULT 'PCS',
    standard_cost         NUMERIC(14,4) NOT NULL DEFAULT 0,
    reorder_level         NUMERIC(14,4) NOT NULL DEFAULT 0,
    default_location_code VARCHAR(40)   NULL REFERENCES inventory_locations(location_code),
    storage_room          VARCHAR(60)   NOT NULL DEFAULT '',
    shelf_code            VARCHAR(40)   NOT NULL DEFAULT '',
    shelf_row             VARCHAR(20)   NOT NULL DEFAULT '',
    shelf_col             VARCHAR(20)   NOT NULL DEFAULT '',
    sql_item_code         VARCHAR(120)  NOT NULL DEFAULT '',
    is_active             BOOLEAN       NOT NULL DEFAULT TRUE,
    remarks               TEXT          NOT NULL DEFAULT '',
    created_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS inventory_tools (
    asset_code            VARCHAR(60)   PRIMARY KEY,
    tool_name             VARCHAR(240)  NOT NULL,
    category              VARCHAR(40)   NOT NULL DEFAULT 'Other',
    brand                 VARCHAR(120)  NOT NULL DEFAULT '',
    model                 VARCHAR(120)  NOT NULL DEFAULT '',
    serial_no             VARCHAR(120)  NOT NULL DEFAULT '',
    purchase_date         DATE          NULL,
    purchase_price        NUMERIC(14,2) NOT NULL DEFAULT 0,
    expected_uses         INT           NULL,
    cost_per_use          NUMERIC(14,2) NOT NULL DEFAULT 0,
    owner_company_id      BIGINT        NULL,
    current_location_code VARCHAR(40)   NULL REFERENCES inventory_locations(location_code),
    storage_room          VARCHAR(60)   NOT NULL DEFAULT '',
    shelf_code            VARCHAR(40)   NOT NULL DEFAULT '',
    shelf_row             VARCHAR(20)   NOT NULL DEFAULT '',
    shelf_col             VARCHAR(20)   NOT NULL DEFAULT '',
    assigned_staff_id     BIGINT        NULL,
    status                VARCHAR(24)   NOT NULL DEFAULT 'Available',
    remarks               TEXT          NOT NULL DEFAULT '',
    created_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at            TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS inventory_transactions (
    tx_id           BIGSERIAL     PRIMARY KEY,
    tx_date         DATE          NOT NULL,
    tx_type         VARCHAR(24)   NOT NULL,
    item_code       VARCHAR(60)   NULL REFERENCES inventory_items(item_code),
    location_code   VARCHAR(40)   NOT NULL REFERENCES inventory_locations(location_code),
    qty_change      NUMERIC(14,4) NOT NULL,
    unit_cost       NUMERIC(14,4) NOT NULL DEFAULT 0,
    total_cost      NUMERIC(14,2) NOT NULL DEFAULT 0,
    project_id      VARCHAR(80)   NULL,
    tool_asset_code VARCHAR(60)   NULL REFERENCES inventory_tools(asset_code),
    vehicle_plate   VARCHAR(32)   NOT NULL DEFAULT '',
    staff_id        BIGINT        NULL,
    company_id      BIGINT        NULL,
    reference_no    VARCHAR(80)   NOT NULL DEFAULT '',
    claim_id        BIGINT        NULL,
    remarks         TEXT          NOT NULL DEFAULT '',
    created_at      TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at      TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);
ALTER TABLE inventory_transactions ALTER COLUMN item_code DROP NOT NULL;
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_item_location ON inventory_transactions (item_code, location_code);
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_tx_date       ON inventory_transactions (tx_date);
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_project_id    ON inventory_transactions (project_id);
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_tool_asset    ON inventory_transactions (tool_asset_code);
CREATE INDEX IF NOT EXISTS ix_inventory_transactions_claim_id      ON inventory_transactions (claim_id) WHERE claim_id IS NOT NULL;
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS storage_room VARCHAR(60) NOT NULL DEFAULT '';
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS shelf_code   VARCHAR(40) NOT NULL DEFAULT '';
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS shelf_row    VARCHAR(20) NOT NULL DEFAULT '';
ALTER TABLE inventory_items ADD COLUMN IF NOT EXISTS shelf_col    VARCHAR(20) NOT NULL DEFAULT '';
ALTER TABLE inventory_tools ADD COLUMN IF NOT EXISTS storage_room VARCHAR(60) NOT NULL DEFAULT '';
ALTER TABLE inventory_tools ADD COLUMN IF NOT EXISTS shelf_code   VARCHAR(40) NOT NULL DEFAULT '';
ALTER TABLE inventory_tools ADD COLUMN IF NOT EXISTS shelf_row    VARCHAR(20) NOT NULL DEFAULT '';
ALTER TABLE inventory_tools ADD COLUMN IF NOT EXISTS shelf_col    VARCHAR(20) NOT NULL DEFAULT '';
