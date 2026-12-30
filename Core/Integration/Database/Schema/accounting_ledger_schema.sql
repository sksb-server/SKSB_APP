-- =============================================================================
-- Accounting Ledger schema, Phase 0 (additive-only, idempotent).
-- Run on sksb_db AS sksb_server (or SET ROLE sksb_server first) so Release clients'
-- EnsureSchema() never hits 42501 (must be owner of function/table).
-- Nothing here drops or alters existing objects. Re-running is safe.
-- Run accounting_ledger_seed.sql afterwards.
-- =============================================================================
BEGIN;

-- ---------------------------------------------------------------------------
-- 1. Company settings
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_company_settings (
    company_id              BIGINT       PRIMARY KEY REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    fiscal_year_start_month SMALLINT     NOT NULL DEFAULT 4 CHECK (fiscal_year_start_month BETWEEN 1 AND 12),
    base_currency           CHAR(3)      NOT NULL DEFAULT 'MYR',
    cutover_date            DATE         NULL,
    sst_reg_no              VARCHAR(40)  NOT NULL DEFAULT '',
    msic_code               VARCHAR(20)  NOT NULL DEFAULT '',
    einvoice_enabled        BOOLEAN      NOT NULL DEFAULT FALSE,
    updated_at              TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);

-- ---------------------------------------------------------------------------
-- 2. Chart of accounts
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_accounts (
    company_id             BIGINT       NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    gl_code                VARCHAR(40)  NOT NULL,
    parent_gl_code         VARCHAR(40)  NOT NULL DEFAULT '',
    description            VARCHAR(200) NOT NULL DEFAULT '',
    account_category       VARCHAR(12)  NOT NULL
        CHECK (account_category IN ('ASSET','LIABILITY','EQUITY','REVENUE','COGS','EXPENSE')),
    special_acc_type       VARCHAR(40)  NOT NULL DEFAULT '',
    normal_balance         CHAR(1)      NOT NULL CHECK (normal_balance IN ('D','C')),
    is_header              BOOLEAN      NOT NULL DEFAULT FALSE,
    is_active              BOOLEAN      NOT NULL DEFAULT TRUE,
    requires_vehicle_plate BOOLEAN      NOT NULL DEFAULT FALSE,
    legacy_erp_acc_type    VARCHAR(40)  NOT NULL DEFAULT '',
    updated_at             TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (company_id, gl_code)
);

-- ---------------------------------------------------------------------------
-- 3. Tax codes
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_tax_codes (
    tax_code       VARCHAR(20)   PRIMARY KEY,
    description    VARCHAR(200)  NOT NULL DEFAULT '',
    tax_type       VARCHAR(16)   NOT NULL
        CHECK (tax_type IN ('SALES_TAX','SERVICE_TAX','EXEMPT','ZERO','OUT_OF_SCOPE','GST')),
    rate_pct       NUMERIC(6,3)  NOT NULL DEFAULT 0,
    output_gl_code VARCHAR(40)   NOT NULL DEFAULT '',
    input_gl_code  VARCHAR(40)   NOT NULL DEFAULT '',
    is_active      BOOLEAN       NOT NULL DEFAULT TRUE
);

-- ---------------------------------------------------------------------------
-- 4. GL mappings (logical key -> GL code)
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_gl_mappings (
    company_id  BIGINT       NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    mapping_key VARCHAR(60)  NOT NULL,
    gl_code     VARCHAR(40)  NOT NULL,
    notes       VARCHAR(400) NOT NULL DEFAULT '',
    updated_at  TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (company_id, mapping_key),
    FOREIGN KEY (company_id, gl_code) REFERENCES public.accounting_accounts (company_id, gl_code)
);

-- ---------------------------------------------------------------------------
-- 5. Document number sequences
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_doc_sequences (
    company_id  BIGINT       NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    doc_type    VARCHAR(8)   NOT NULL,
    prefix      VARCHAR(20)  NOT NULL DEFAULT '',
    next_number BIGINT       NOT NULL DEFAULT 1 CHECK (next_number >= 1),
    padding     SMALLINT     NOT NULL DEFAULT 0,
    updated_at  TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (company_id, doc_type)
);

-- ---------------------------------------------------------------------------
-- 6. Accounting periods
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_periods (
    company_id   BIGINT       NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    period_year  INT          NOT NULL,
    period_month SMALLINT     NOT NULL CHECK (period_month BETWEEN 1 AND 12),
    status       VARCHAR(10)  NOT NULL DEFAULT 'Open' CHECK (status IN ('Open','Reviewed','Locked')),
    locked_by    VARCHAR(120) NULL,
    locked_at    TIMESTAMPTZ  NULL,
    PRIMARY KEY (company_id, period_year, period_month)
);

-- ---------------------------------------------------------------------------
-- 7. Opening balances
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_opening_balances (
    company_id   BIGINT        NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    opening_date DATE          NOT NULL,
    gl_code      VARCHAR(40)   NOT NULL,
    project_code VARCHAR(80)   NOT NULL DEFAULT '',
    debit        NUMERIC(16,2) NOT NULL DEFAULT 0 CHECK (debit >= 0),
    credit       NUMERIC(16,2) NOT NULL DEFAULT 0 CHECK (credit >= 0),
    source_note  VARCHAR(400)  NOT NULL DEFAULT '',
    PRIMARY KEY (company_id, opening_date, gl_code, project_code),
    FOREIGN KEY (company_id, gl_code) REFERENCES public.accounting_accounts (company_id, gl_code)
);

-- ---------------------------------------------------------------------------
-- 8. Journal entries (header)
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.journal_entries (
    journal_id       BIGSERIAL    PRIMARY KEY,
    company_id       BIGINT       NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    doc_type         VARCHAR(8)   NOT NULL,
    doc_no           VARCHAR(40)  NOT NULL,
    doc_date         DATE         NOT NULL,
    description      VARCHAR(400) NOT NULL DEFAULT '',
    status           VARCHAR(10)  NOT NULL DEFAULT 'Draft'
        CHECK (status IN ('Draft','Shadow','Reviewed','Posted','Voided','Reversed')),
    reversal_of_id   BIGINT       NULL REFERENCES public.journal_entries(journal_id) ON DELETE RESTRICT,
    source_module    VARCHAR(40)  NOT NULL DEFAULT 'Manual',
    source_ref_id    VARCHAR(120) NOT NULL DEFAULT '',
    erp_source_table VARCHAR(60)  NULL,
    erp_dockey       BIGINT       NULL,
    created_by       VARCHAR(120) NULL,
    posted_by        VARCHAR(120) NULL,
    posted_at        TIMESTAMPTZ  NULL,
    created_at       TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (company_id, doc_type, doc_no)
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_journal_entries_source_idempotent
    ON public.journal_entries (company_id, source_module, source_ref_id)
    WHERE source_ref_id <> '' AND status NOT IN ('Voided', 'Reversed');
CREATE INDEX IF NOT EXISTS ix_journal_entries_company_date_status
    ON public.journal_entries (company_id, doc_date, status);
CREATE INDEX IF NOT EXISTS ix_journal_entries_erp_legacy
    ON public.journal_entries (erp_source_table, erp_dockey) WHERE erp_dockey IS NOT NULL;

-- ---------------------------------------------------------------------------
-- 9. Journal lines
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.journal_lines (
    line_id          BIGSERIAL     PRIMARY KEY,
    journal_id       BIGINT        NOT NULL REFERENCES public.journal_entries(journal_id) ON DELETE RESTRICT,
    line_seq         INT           NOT NULL,
    company_id       BIGINT        NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    gl_code          VARCHAR(40)   NOT NULL,
    project_code     VARCHAR(80)   NOT NULL DEFAULT '',
    party_company_id BIGINT        NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    vehicle_plate    VARCHAR(20)   NOT NULL DEFAULT '',
    description      VARCHAR(400)  NOT NULL DEFAULT '',
    debit            NUMERIC(16,2) NOT NULL DEFAULT 0 CHECK (debit >= 0),
    credit           NUMERIC(16,2) NOT NULL DEFAULT 0 CHECK (credit >= 0),
    tax_code         VARCHAR(20)   NULL REFERENCES public.accounting_tax_codes(tax_code),
    tax_amount       NUMERIC(16,2) NOT NULL DEFAULT 0,
    is_reconciled    BOOLEAN       NOT NULL DEFAULT FALSE,
    reconciled_date  DATE          NULL,
    erp_dtlkey       BIGINT        NULL,
    CONSTRAINT ck_journal_lines_one_side
        CHECK ((debit > 0 AND credit = 0) OR (credit > 0 AND debit = 0)),
    FOREIGN KEY (company_id, gl_code) REFERENCES public.accounting_accounts (company_id, gl_code)
);
CREATE INDEX IF NOT EXISTS ix_journal_lines_journal_seq ON public.journal_lines (journal_id, line_seq);
CREATE INDEX IF NOT EXISTS ix_journal_lines_company_gl_project ON public.journal_lines (company_id, gl_code, project_code);

-- ---------------------------------------------------------------------------
-- 10. Sub-ledger documents (IV / PI / CN / DN)
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_documents (
    doc_id           BIGSERIAL     PRIMARY KEY,
    company_id       BIGINT        NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    party_company_id BIGINT        NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    doc_type         VARCHAR(4)    NOT NULL CHECK (doc_type IN ('IV','PI','CN','DN')),
    doc_no           VARCHAR(40)   NOT NULL,
    doc_date         DATE          NOT NULL,
    due_date         DATE          NULL,
    currency         CHAR(3)       NOT NULL DEFAULT 'MYR',
    subtotal         NUMERIC(16,2) NOT NULL DEFAULT 0,
    tax_total        NUMERIC(16,2) NOT NULL DEFAULT 0,
    grand_total      NUMERIC(16,2) NOT NULL DEFAULT 0,
    journal_id       BIGINT        NULL REFERENCES public.journal_entries(journal_id) ON DELETE RESTRICT,
    status           VARCHAR(10)   NOT NULL DEFAULT 'Draft' CHECK (status IN ('Draft','Shadow','Posted','Voided')),
    einvoice_uuid    VARCHAR(80)   NULL,
    einvoice_status  VARCHAR(20)   NOT NULL DEFAULT 'NotSubmitted',
    erp_dockey       BIGINT        NULL,
    created_at       TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (company_id, doc_type, doc_no)
);

-- ---------------------------------------------------------------------------
-- 11. Payment allocations
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.accounting_allocations (
    allocation_id      BIGSERIAL     PRIMARY KEY,
    company_id         BIGINT        NOT NULL REFERENCES public.company_master(company_id) ON DELETE RESTRICT,
    payment_journal_id BIGINT        NOT NULL REFERENCES public.journal_entries(journal_id) ON DELETE RESTRICT,
    target_doc_id      BIGINT        NOT NULL REFERENCES public.accounting_documents(doc_id) ON DELETE RESTRICT,
    allocated_amount   NUMERIC(16,2) NOT NULL CHECK (allocated_amount > 0),
    allocated_date     DATE          NOT NULL,
    created_at         TIMESTAMPTZ   NOT NULL DEFAULT CURRENT_TIMESTAMP
);

-- ---------------------------------------------------------------------------
-- 12. e-Invoice submissions
-- ---------------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS public.einvoice_submissions (
    submission_id   BIGSERIAL    PRIMARY KEY,
    doc_id          BIGINT       NOT NULL REFERENCES public.accounting_documents(doc_id) ON DELETE RESTRICT,
    payload_json    JSONB        NULL,
    myinvois_uuid   VARCHAR(80)  NULL,
    myinvois_long_id VARCHAR(200) NULL,
    status          VARCHAR(12)  NOT NULL DEFAULT 'Queued'
        CHECK (status IN ('Queued','Submitted','Valid','Invalid','Cancelled')),
    error_detail    TEXT         NULL,
    submitted_at    TIMESTAMPTZ  NULL,
    validated_at    TIMESTAMPTZ  NULL
);

-- =============================================================================
-- Anti-corruption functions & triggers
-- =============================================================================

-- 1. Balanced-journal check (deferred constraint triggers) -------------------
CREATE OR REPLACE FUNCTION public.fn_journal_check_balanced() RETURNS TRIGGER AS $$
DECLARE
    v_ids    BIGINT[];
    v_id     BIGINT;
    v_status VARCHAR;
    v_cnt    BIGINT;
    v_debit  NUMERIC;
    v_credit NUMERIC;
BEGIN
    IF TG_TABLE_NAME = 'journal_entries' THEN
        v_ids := ARRAY[NEW.journal_id];
    ELSIF TG_OP = 'INSERT' THEN
        v_ids := ARRAY[NEW.journal_id];
    ELSIF TG_OP = 'DELETE' THEN
        v_ids := ARRAY[OLD.journal_id];
    ELSE
        v_ids := ARRAY[OLD.journal_id, NEW.journal_id];
    END IF;

    FOREACH v_id IN ARRAY v_ids LOOP
        SELECT status INTO v_status FROM public.journal_entries WHERE journal_id = v_id;
        IF v_status = 'Posted' THEN
            SELECT COUNT(*), COALESCE(SUM(debit), 0), COALESCE(SUM(credit), 0)
              INTO v_cnt, v_debit, v_credit
              FROM public.journal_lines WHERE journal_id = v_id;
            IF v_cnt < 2 THEN
                RAISE EXCEPTION 'Journal % cannot be Posted: it needs at least 2 lines (found %).', v_id, v_cnt;
            END IF;
            IF v_debit <> v_credit OR v_debit <= 0 THEN
                RAISE EXCEPTION 'Journal % is unbalanced or empty: debit % <> credit %.', v_id, v_debit, v_credit;
            END IF;
        END IF;
    END LOOP;
    RETURN NULL;
END;
$$ LANGUAGE plpgsql;

DROP TRIGGER IF EXISTS trg_journal_entries_balanced ON public.journal_entries;
CREATE CONSTRAINT TRIGGER trg_journal_entries_balanced
    AFTER INSERT OR UPDATE ON public.journal_entries
    DEFERRABLE INITIALLY DEFERRED
    FOR EACH ROW EXECUTE FUNCTION public.fn_journal_check_balanced();

DROP TRIGGER IF EXISTS trg_journal_lines_balanced ON public.journal_lines;
CREATE CONSTRAINT TRIGGER trg_journal_lines_balanced
    AFTER INSERT OR UPDATE OR DELETE ON public.journal_lines
    DEFERRABLE INITIALLY DEFERRED
    FOR EACH ROW EXECUTE FUNCTION public.fn_journal_check_balanced();

-- 2. Immutability of journal_entries -------------------------------------------
CREATE OR REPLACE FUNCTION public.fn_journal_entries_immutable() RETURNS TRIGGER AS $$
BEGIN
    IF TG_OP = 'DELETE' THEN
        IF OLD.status IN ('Posted', 'Reversed') THEN
            RAISE EXCEPTION 'Journal % is % and cannot be deleted; post a reversal instead.', OLD.journal_id, OLD.status;
        END IF;
        RETURN OLD;
    END IF;

    -- UPDATE
    IF OLD.status IN ('Posted', 'Reversed') THEN
        IF OLD.status = 'Posted' AND NEW.status = 'Reversed'
           AND NEW.company_id     IS NOT DISTINCT FROM OLD.company_id
           AND NEW.doc_type       IS NOT DISTINCT FROM OLD.doc_type
           AND NEW.doc_no         IS NOT DISTINCT FROM OLD.doc_no
           AND NEW.doc_date       IS NOT DISTINCT FROM OLD.doc_date
           AND NEW.source_module  IS NOT DISTINCT FROM OLD.source_module
           AND NEW.source_ref_id  IS NOT DISTINCT FROM OLD.source_ref_id
           AND NEW.reversal_of_id IS NOT DISTINCT FROM OLD.reversal_of_id THEN
            RETURN NEW;
        END IF;
        RAISE EXCEPTION 'Journal % is % and is immutable (only Posted -> Reversed is allowed).', OLD.journal_id, OLD.status;
    END IF;
    RETURN NEW;
END;
$$ LANGUAGE plpgsql;

DROP TRIGGER IF EXISTS trg_journal_entries_immutable ON public.journal_entries;
CREATE TRIGGER trg_journal_entries_immutable
    BEFORE UPDATE OR DELETE ON public.journal_entries
    FOR EACH ROW EXECUTE FUNCTION public.fn_journal_entries_immutable();

-- 3. Immutability + company consistency of journal_lines ---------------------------
CREATE OR REPLACE FUNCTION public.fn_journal_lines_immutable() RETURNS TRIGGER AS $$
DECLARE
    v_status  VARCHAR;
    v_company BIGINT;
BEGIN
    IF TG_OP = 'DELETE' THEN
        SELECT status INTO v_status FROM public.journal_entries WHERE journal_id = OLD.journal_id;
        IF v_status IN ('Posted', 'Reversed') THEN
            RAISE EXCEPTION 'Lines of journal % are immutable (journal is %).', OLD.journal_id, v_status;
        END IF;
        RETURN OLD;
    END IF;

    IF TG_OP = 'UPDATE' THEN
        SELECT status INTO v_status FROM public.journal_entries WHERE journal_id = OLD.journal_id;
        IF v_status IN ('Posted', 'Reversed') THEN
            -- Allow bank reconciliation flag updates on Posted lines when all accounting fields are unchanged
            IF v_status = 'Posted'
               AND NEW.journal_id       IS NOT DISTINCT FROM OLD.journal_id
               AND NEW.line_seq         IS NOT DISTINCT FROM OLD.line_seq
               AND NEW.company_id       IS NOT DISTINCT FROM OLD.company_id
               AND NEW.gl_code          IS NOT DISTINCT FROM OLD.gl_code
               AND NEW.project_code     IS NOT DISTINCT FROM OLD.project_code
               AND NEW.party_company_id IS NOT DISTINCT FROM OLD.party_company_id
               AND NEW.vehicle_plate    IS NOT DISTINCT FROM OLD.vehicle_plate
               AND NEW.description      IS NOT DISTINCT FROM OLD.description
               AND NEW.debit            IS NOT DISTINCT FROM OLD.debit
               AND NEW.credit           IS NOT DISTINCT FROM OLD.credit
               AND NEW.tax_code         IS NOT DISTINCT FROM OLD.tax_code
               AND NEW.tax_amount       IS NOT DISTINCT FROM OLD.tax_amount
               AND NEW.erp_dtlkey       IS NOT DISTINCT FROM OLD.erp_dtlkey THEN
                RETURN NEW;
            END IF;
            RAISE EXCEPTION 'Lines of journal % are immutable (journal is %).', OLD.journal_id, v_status;
        END IF;
    END IF;

    IF TG_OP IN ('INSERT', 'UPDATE') THEN
        SELECT status, company_id INTO v_status, v_company
          FROM public.journal_entries WHERE journal_id = NEW.journal_id;
        IF v_status IN ('Posted', 'Reversed') THEN
            RAISE EXCEPTION 'Cannot add or move lines into journal % (journal is %).', NEW.journal_id, v_status;
        END IF;
        IF v_company IS DISTINCT FROM NEW.company_id THEN
            RAISE EXCEPTION 'Line company % does not match journal % company %.', NEW.company_id, NEW.journal_id, v_company;
        END IF;
        RETURN NEW;
    END IF;
    RETURN OLD;
END;
$$ LANGUAGE plpgsql;

DROP TRIGGER IF EXISTS trg_journal_lines_immutable ON public.journal_lines;
CREATE TRIGGER trg_journal_lines_immutable
    BEFORE INSERT OR UPDATE OR DELETE ON public.journal_lines
    FOR EACH ROW EXECUTE FUNCTION public.fn_journal_lines_immutable();

-- 4. Period lock -------------------------------------------------------------------
CREATE OR REPLACE FUNCTION public.fn_journal_entries_period_lock() RETURNS TRIGGER AS $$
DECLARE
    v_locked BOOLEAN;
BEGIN
    IF NEW.status = 'Posted'
       AND (TG_OP = 'INSERT'
            OR OLD.status IS DISTINCT FROM 'Posted'
            OR OLD.doc_date IS DISTINCT FROM NEW.doc_date) THEN
        SELECT EXISTS (
            SELECT 1 FROM public.accounting_periods p
             WHERE p.company_id   = NEW.company_id
               AND p.period_year  = EXTRACT(YEAR  FROM NEW.doc_date)::int
               AND p.period_month = EXTRACT(MONTH FROM NEW.doc_date)::int
               AND p.status = 'Locked'
        ) INTO v_locked;
        IF v_locked THEN
            RAISE EXCEPTION 'Accounting period %-% is Locked for company %; cannot post journal dated %.',
                EXTRACT(YEAR FROM NEW.doc_date)::int, EXTRACT(MONTH FROM NEW.doc_date)::int, NEW.company_id, NEW.doc_date;
        END IF;
    END IF;
    RETURN NEW;
END;
$$ LANGUAGE plpgsql;

DROP TRIGGER IF EXISTS trg_journal_entries_period_lock ON public.journal_entries;
CREATE TRIGGER trg_journal_entries_period_lock
    BEFORE INSERT OR UPDATE ON public.journal_entries
    FOR EACH ROW EXECUTE FUNCTION public.fn_journal_entries_period_lock();

-- 5. Atomic document number generator -------------------------------------------------
CREATE OR REPLACE FUNCTION public.next_accounting_doc_no(p_company_id BIGINT, p_doc_type VARCHAR)
RETURNS TEXT AS $$
DECLARE
    v_prefix  VARCHAR;
    v_seq     BIGINT;
    v_padding SMALLINT;
BEGIN
    UPDATE public.accounting_doc_sequences s
       SET next_number = s.next_number + 1, updated_at = CURRENT_TIMESTAMP
     WHERE s.company_id = p_company_id AND s.doc_type = p_doc_type
    RETURNING s.prefix, s.next_number - 1, s.padding
      INTO v_prefix, v_seq, v_padding;

    IF NOT FOUND THEN
        RAISE EXCEPTION 'No accounting_doc_sequences row for company % and doc type %.', p_company_id, p_doc_type;
    END IF;

    RETURN v_prefix || CASE WHEN v_padding > 0 THEN lpad(v_seq::text, v_padding, '0') ELSE v_seq::text END;
END;
$$ LANGUAGE plpgsql;

COMMIT;
