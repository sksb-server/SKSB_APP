namespace SKSB_App.Core.Integration.Database;

using System.Data;
using System.Globalization;
using Dapper;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookSave.SheetMapper;

public static partial class ServerDispatcher
{
    // =========================================================================
    // 1. CLAIM SCHEMA (idempotent; mirrors Schema/claim_manager_migration.sql)
    // =========================================================================

    /// <summary>Set once the claim schema migration ran and the claim sequence was synced in this process.</summary>
    private static volatile bool _claimSchemaEnsured;

    private const string ClaimsTableName = "claims_master";
    private const string ClaimsOutExcelTable = "ClaimsOutTable";
    private const string ClaimsInExcelTable = "ClaimsInTable";

    private const string SqlEnsureClaimSchema = @"
CREATE TABLE IF NOT EXISTS lookup_sql_claim_types (
    gl_code                VARCHAR(40)  PRIMARY KEY,
    description            VARCHAR(320) NOT NULL DEFAULT '',
    acc_type               VARCHAR(8)   NOT NULL DEFAULT '',
    requires_vehicle_plate BOOLEAN      NOT NULL DEFAULT FALSE,
    is_active              BOOLEAN      NOT NULL DEFAULT TRUE,
    updated_at             TIMESTAMP    DEFAULT CURRENT_TIMESTAMP
);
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
CREATE TABLE IF NOT EXISTS claims_master (
    claim_id         BIGSERIAL     PRIMARY KEY,
    receipt_date     DATE          NOT NULL,
    project_id       VARCHAR(80)   NOT NULL,
    sql_account_project_code VARCHAR(40) NOT NULL DEFAULT '',
    staff_id        BIGINT        NOT NULL,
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
    status           VARCHAR(32)   NOT NULL DEFAULT 'Pending_Approval',
    pv_no            VARCHAR(80)   DEFAULT '',
    payout_date      DATE          NULL,
    remarks          TEXT          DEFAULT '',
    receipt_file_id   BIGINT        NULL,
    receipt_file_name VARCHAR(255)  NOT NULL DEFAULT '',
    approved_by       VARCHAR(120)  NOT NULL DEFAULT '',
    approved_date     DATE          NULL,
    submitted_via     VARCHAR(32)   NOT NULL DEFAULT 'SKSB App',
    created_at       TIMESTAMP     DEFAULT CURRENT_TIMESTAMP,
    updated_at       TIMESTAMP     DEFAULT CURRENT_TIMESTAMP
);
ALTER TABLE claims_master ALTER COLUMN receipt_date DROP NOT NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS receipt_file_id   BIGINT       NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS receipt_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS approved_by       VARCHAR(120) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS approved_date     DATE         NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS submitted_via     VARCHAR(32)  NOT NULL DEFAULT 'SKSB App';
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
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS item_code VARCHAR(60) NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS tool_asset_code VARCHAR(60) NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS qty NUMERIC(14,4) NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS location_code VARCHAR(40) NULL;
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
DO $mig$
BEGIN
    IF EXISTS (
        SELECT 1 FROM information_schema.columns
        WHERE table_schema = current_schema()
          AND table_name = 'claims_master'
          AND column_name = 'status'
          AND COALESCE(character_maximum_length, 0) < 32
    ) THEN
        ALTER TABLE claims_master ALTER COLUMN status TYPE VARCHAR(32);
    END IF;
END
$mig$;
ALTER TABLE claims_master ALTER COLUMN status SET DEFAULT 'Pending_Approval';
UPDATE claims_master SET status = 'Unpaid' WHERE erp_source_table = 'AP_PI' AND status IN ('Draft', 'Pending_Approval');
UPDATE claims_master SET status = 'Pending_Approval' WHERE status = 'Draft';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS is_approved BOOLEAN NOT NULL DEFAULT FALSE;
UPDATE claims_master SET is_approved = TRUE WHERE is_approved = FALSE AND (status = 'Approved' OR COALESCE(TRIM(approved_by), '') <> '');
UPDATE claims_master SET is_approved = TRUE WHERE is_approved = FALSE AND submitted_via = 'SQL Accounting' AND status <> 'Rejected';
UPDATE claims_master SET status = CASE WHEN erp_source_table = 'AP_PI' THEN 'Unpaid' ELSE 'Pending_Approval' END WHERE status = 'Approved';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS review_status VARCHAR(24) NOT NULL DEFAULT 'Pending_Review';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS review_reason TEXT         NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS reviewed_by   VARCHAR(120) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS reviewed_at   TIMESTAMP    NULL;
UPDATE claims_master SET review_status = 'Rejected', is_approved = FALSE
 WHERE review_status = 'Pending_Review' AND COALESCE(TRIM(reviewed_by), '') = '' AND reviewed_at IS NULL AND status = 'Rejected';
UPDATE claims_master SET review_status = 'Approved'
 WHERE review_status = 'Pending_Review' AND COALESCE(TRIM(reviewed_by), '') = '' AND reviewed_at IS NULL
   AND status <> 'Rejected' AND (is_approved = TRUE OR submitted_via = 'SQL Accounting');
UPDATE claims_master SET reviewed_by = approved_by WHERE reviewed_by = '' AND COALESCE(TRIM(approved_by), '') <> '';
UPDATE claims_master SET reviewed_at = approved_date::timestamp WHERE reviewed_at IS NULL AND approved_date IS NOT NULL;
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
UPDATE claims_master c
SET paying_company = TRIM(cm.short_company_name)
FROM project_master pm
JOIN company_master cm ON cm.company_id = pm.company_id
WHERE COALESCE(TRIM(c.paying_company), '') = ''
  AND COALESCE(TRIM(c.project_id), '') <> ''
  AND UPPER(TRIM(pm.project_id)) = UPPER(TRIM(c.project_id))
  AND COALESCE(TRIM(cm.short_company_name), '') <> '';";

    /// <summary>Forward-only: moves the sequence past MAX(claim_id), never backwards (in-flight nextval values stay unique).</summary>
    private const string SqlSyncClaimSequence = @"
SELECT setval('claims_master_claim_id_seq', m.max_id, true)
FROM (SELECT MAX(claim_id) AS max_id FROM claims_master) m
WHERE m.max_id IS NOT NULL
  AND m.max_id > (SELECT CASE WHEN is_called THEN last_value ELSE last_value - 1 END FROM claims_master_claim_id_seq);";

    /// <summary>Idempotent claim DDL + forward-only sequence sync. Runs once per process; returns true when it ran.</summary>
    /// <remarks>Never sets <c>_claimSchemaEnsured</c>: the surrounding transaction may still roll back. <see cref="EnsureClaimSchema"/> sets it after commit.</remarks>
    private static bool EnsureClaimSchemaAndSequences(IDbConnection conn, IDbTransaction trans)
    {
        if (_claimSchemaEnsured) return false;
        if (IsSchemaAtVersion(conn, trans, ClaimSchemaKey, ClaimSchemaVersion)) return true; // already current: caller flags after commit
        conn.Execute(SqlEnsureClaimSchema, transaction: trans);
        conn.Execute(SqlSyncClaimSequence, transaction: trans);
        RecordSchemaVersion(conn, trans, ClaimSchemaKey, ClaimSchemaVersion);
        return true;
    }

    private static readonly object _claimSchemaLock = new();

    /// <summary>Runs the claim DDL + sequence sync in its own transaction; flags success only after commit.</summary>
    public static void EnsureClaimSchema()
    {
        if (_claimSchemaEnsured) return;
        lock (_claimSchemaLock)
        {
            if (_claimSchemaEnsured) return;
            Db.ExecuteInTransaction((conn, trans) =>
            {
                if (IsSchemaAtVersion(conn, trans, ClaimSchemaKey, ClaimSchemaVersion)) return;
                conn.Execute(SqlEnsureClaimSchema, transaction: trans);
                conn.Execute(SqlSyncClaimSequence, transaction: trans);
                RecordSchemaVersion(conn, trans, ClaimSchemaKey, ClaimSchemaVersion);
            });
            _claimSchemaEnsured = true;
        }
    }

    // =========================================================================
    // 2. SQL ACCOUNTING CLAIM ACCOUNT SYNC (lookup_sql_claim_types / lookup_sql_vehicle_gl_accounts)
    // =========================================================================
    private const string SqlClaimTypeUpsert = @"
INSERT INTO lookup_sql_claim_types (gl_code, description, acc_type, requires_vehicle_plate, is_active, updated_at)
VALUES (@GlCode, @Description, @AccType, @RequiresVehiclePlate, TRUE, CURRENT_TIMESTAMP)
ON CONFLICT (gl_code) DO UPDATE SET
    description            = EXCLUDED.description,
    acc_type               = EXCLUDED.acc_type,
    requires_vehicle_plate = EXCLUDED.requires_vehicle_plate,
    is_active              = TRUE,
    updated_at             = CURRENT_TIMESTAMP;";

    private const string SqlVehicleGlUpsert = @"
INSERT INTO lookup_sql_vehicle_gl_accounts (gl_code, parent_gl_code, vehicle_plate_norm, description, is_disposed, is_active, updated_at)
VALUES (@GlCode, @ParentGlCode, @VehiclePlateNorm, @Description, @IsDisposed, TRUE, CURRENT_TIMESTAMP)
ON CONFLICT (gl_code) DO UPDATE SET
    parent_gl_code     = EXCLUDED.parent_gl_code,
    vehicle_plate_norm = EXCLUDED.vehicle_plate_norm,
    description        = EXCLUDED.description,
    is_disposed        = EXCLUDED.is_disposed,
    is_active          = TRUE,
    updated_at         = CURRENT_TIMESTAMP;";

    /// <summary>
    /// Mirrors SQL Accounting claim accounts into PostgreSQL: upserts every claim type / vehicle sub-account, then
    /// marks codes no longer returned as inactive (never hard-deleted).
    /// </summary>
    public static void SyncSqlClaimAccounts(AccountingClaimAccountsResult result)
    {
        var types = (result?.ClaimTypes ?? new List<AccountingClaimTypeRow>())
            .Where(r => !string.IsNullOrWhiteSpace(r.GlCode))
            .GroupBy(r => r.GlCode.Trim(), StringComparer.OrdinalIgnoreCase)
            .Select(g => g.First())
            .Select(r => new
            {
                GlCode = r.GlCode.Trim(),
                Description = (r.Description ?? string.Empty).Trim(),
                AccType = (r.AccType ?? string.Empty).Trim().ToUpperInvariant(),
                r.RequiresVehiclePlate
            })
            .ToList();

        var vehicles = (result?.VehicleGlAccounts ?? new List<AccountingVehicleGlRow>())
            .Where(r => !string.IsNullOrWhiteSpace(r.GlCode))
            .GroupBy(r => r.GlCode.Trim(), StringComparer.OrdinalIgnoreCase)
            .Select(g => g.First())
            .Select(r => new
            {
                GlCode = r.GlCode.Trim(),
                ParentGlCode = (r.ParentGlCode ?? string.Empty).Trim(),
                VehiclePlateNorm = VehicleGlAccountRecord.NormalizePlateKey(r.VehiclePlateNorm),
                Description = (r.Description ?? string.Empty).Trim(),
                r.IsDisposed
            })
            .ToList();

        string[] typeCodes = types.Select(t => t.GlCode).ToArray();
        string[] vehicleCodes = vehicles.Select(v => v.GlCode).ToArray();

        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            if (types.Count > 0) conn.Execute(SqlClaimTypeUpsert, types, trans);
            if (vehicles.Count > 0) conn.Execute(SqlVehicleGlUpsert, vehicles, trans);

            // Guard against an empty ERP response wiping the whole lookup.
            if (typeCodes.Length > 0)
            {
                conn.Execute(
                    "UPDATE lookup_sql_claim_types SET is_active = FALSE, updated_at = CURRENT_TIMESTAMP WHERE is_active = TRUE AND NOT (gl_code = ANY(@Codes));",
                    new { Codes = typeCodes }, trans);
                conn.Execute(
                    "UPDATE lookup_sql_vehicle_gl_accounts SET is_active = FALSE, updated_at = CURRENT_TIMESTAMP WHERE is_active = TRUE AND NOT (gl_code = ANY(@Codes));",
                    new { Codes = vehicleCodes }, trans);
            }
        });

        AppLogger.Info($"[ServerDispatcher] Claim accounts synced ({types.Count} claim type(s), {vehicles.Count} vehicle sub-account(s)).");
    }

    // =========================================================================
    // 2b. PAYMENT ACCOUNTS (lookup_sql_payment_accounts)
    // =========================================================================
    /// <summary>Upserts bank / cash GL accounts mirrored from SQL Accounting.</summary>
    public static void SyncSqlPaymentAccounts(IEnumerable<AccountingPaymentAccountRow> rows)
    {
        var clean = (rows ?? Enumerable.Empty<AccountingPaymentAccountRow>())
            .Where(r => !string.IsNullOrWhiteSpace(r.GlCode))
            .GroupBy(r => r.GlCode.Trim(), StringComparer.OrdinalIgnoreCase)
            .Select(g => g.First())
            .Select(r => new
            {
                GlCode = r.GlCode.Trim(),
                Description = Truncate((r.Description ?? string.Empty).Trim(), 160),
                SpecialAccType = Truncate((r.SpecialAccType ?? string.Empty).Trim().ToUpperInvariant(), 8)
            })
            .ToList();
        if (clean.Count == 0) return;

        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            conn.Execute(@"
INSERT INTO lookup_sql_payment_accounts (gl_code, description, special_acc_type, updated_at)
VALUES (@GlCode, @Description, @SpecialAccType, CURRENT_TIMESTAMP)
ON CONFLICT (gl_code) DO UPDATE SET
    description      = EXCLUDED.description,
    special_acc_type = EXCLUDED.special_acc_type,
    updated_at       = CURRENT_TIMESTAMP;", clean, trans);
        });
        AppLogger.Info($"[ServerDispatcher] Payment accounts synced ({clean.Count}).");
    }

    /// <summary>Active payroll pay codes for the Claims Out "Payroll Pay Code" dropdown; empty on error / missing table.</summary>
    public static List<string> FetchActivePayrollPayCodes()
    {
        var list = new List<string>();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            list = conn.Query<string>(
                    "SELECT pay_code FROM payroll_pay_codes WHERE is_active = TRUE ORDER BY sort_order, pay_code;", transaction: trans)
                .Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim().ToUpperInvariant()).Distinct().ToList();
        });
        return list;
    }

    public static List<AccountingPaymentAccountRow> FetchSqlPaymentAccounts()
    {
        var list = new List<AccountingPaymentAccountRow>();
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            list = conn.Query<(string GlCode, string Description, string SpecialAccType)>(
                    "SELECT gl_code AS GlCode, description AS Description, special_acc_type AS SpecialAccType FROM lookup_sql_payment_accounts ORDER BY gl_code;",
                    transaction: trans)
                .Select(r => new AccountingPaymentAccountRow(r.GlCode, r.Description, r.SpecialAccType))
                .ToList();
        });
        return list;
    }

    // =========================================================================
    // 3. CLAIM LOOKUP READS
    // =========================================================================
    /// <summary>Active claim types with the count of non-disposed, active vehicle sub-accounts under each.</summary>
    public static List<ClaimTypeRecord> FetchClaimTypes()
    {
        var list = new List<ClaimTypeRecord>();
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            list = conn.Query<ClaimTypeRecord>(@"
SELECT t.gl_code, t.description, t.acc_type, t.requires_vehicle_plate, t.is_active,
       COALESCE(v.cnt, 0)::int AS vehicle_sub_account_count
FROM lookup_sql_claim_types t
LEFT JOIN (
    SELECT parent_gl_code, COUNT(*) AS cnt
    FROM lookup_sql_vehicle_gl_accounts
    WHERE is_active = TRUE AND is_disposed = FALSE
    GROUP BY parent_gl_code
) v ON v.parent_gl_code = t.gl_code
WHERE t.is_active = TRUE
ORDER BY t.gl_code;", transaction: trans).ToList();
        });
        return list;
    }

    /// <summary>Active per-vehicle GL sub-accounts (disposed ones included so historical claims still resolve).</summary>
    public static List<VehicleGlAccountRecord> FetchVehicleGlAccounts()
    {
        var list = new List<VehicleGlAccountRecord>();
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            list = conn.Query<VehicleGlAccountRecord>(@"
SELECT gl_code, parent_gl_code, vehicle_plate_norm, description, is_disposed
FROM lookup_sql_vehicle_gl_accounts
WHERE is_active = TRUE
ORDER BY parent_gl_code, gl_code;", transaction: trans).ToList();
        });
        return list;
    }

    /// <summary>
    /// Resolves the GL code to post a claim to. For parents with per-vehicle sub-accounts (906-000 / 960-000) the
    /// plate picks the matching child (active before disposed); a missing plate or unmatched plate falls back to the
    /// parent code with <c>IsFallbackWarning = true</c>. Other claim types resolve to their own code.
    /// </summary>
    public static (string ResolvedCode, bool IsFallbackWarning) ResolveVehicleGlCode(
        string claimTypeCode, string? vehiclePlate, IReadOnlyList<VehicleGlAccountRecord> vehicleGlAccounts)
    {
        string code = ClaimTypeRecord.ExtractGlCode(claimTypeCode);
        if (code.Length == 0) return (string.Empty, false);

        var index = VehicleGlIndex.For(vehicleGlAccounts);
        bool hasChildren = index.ByParent.TryGetValue(code, out var byPlate);
        bool isVehicleParent = hasChildren ||
            code is FirebirdAccountingService.VehicleRepairGlCode or FirebirdAccountingService.VehicleUpkeepGlCode
                or FirebirdAccountingService.VehicleAssetGlCode;
        if (!isVehicleParent) return (code, false);

        string plateKey = VehicleGlAccountRecord.NormalizePlateKey(vehiclePlate);
        if (plateKey.Length == 0) return (code, true);

        return byPlate != null && byPlate.TryGetValue(plateKey, out string? gl) ? (gl, false) : (code, true);
    }

    /// <summary>Maps a per-vehicle sub-account (906-012) back to its parent (906-000); other codes / labels pass through trimmed.</summary>
    public static string ResolveParentGlCode(string? glCodeOrClaimType, IReadOnlyList<VehicleGlAccountRecord>? vehicleGl)
    {
        string code = ClaimTypeRecord.ExtractGlCode(glCodeOrClaimType);
        if (code.Length == 0 || vehicleGl == null) return code;
        foreach (var v in vehicleGl)
            if (v != null && string.Equals(v.GlCode?.Trim(), code, StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(v.ParentGlCode))
                return v.ParentGlCode.Trim();
        return code;
    }

    /// <summary>Authoritative parent claim_type_code of a claim: ResolvedGlCode (sub-account mapped to parent), else legacy ClaimType code.</summary>
    public static string ResolveClaimTypeCode(ClaimRecord c, IReadOnlyList<VehicleGlAccountRecord>? vehicleGl = null) =>
        !string.IsNullOrWhiteSpace(c.ResolvedGlCode)
            ? ResolveParentGlCode(c.ResolvedGlCode, vehicleGl)
            : ClaimTypeRecord.ExtractGlCode(c.ClaimType);

    /// <summary>
    /// O(1) lookup over a vehicle GL list: parent code (case-insensitive) -> plate key (ordinal) -> best GL code
    /// (active before disposed, then GL code ordinal). Cached per list instance (weakly, so lists are not kept alive).
    /// </summary>
    private sealed class VehicleGlIndex
    {
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IReadOnlyList<VehicleGlAccountRecord>, VehicleGlIndex> Cache = new();
        private static readonly VehicleGlIndex Empty = new(Array.Empty<VehicleGlAccountRecord>());

        public Dictionary<string, Dictionary<string, string>> ByParent { get; }

        private VehicleGlIndex(IReadOnlyList<VehicleGlAccountRecord> accounts)
        {
            ByParent = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
            foreach (var v in accounts
                         .Where(v => v != null)
                         .OrderBy(v => v.IsDisposed)
                         .ThenBy(v => v.GlCode ?? string.Empty, StringComparer.Ordinal))
            {
                string parent = v.ParentGlCode ?? string.Empty;
                if (!ByParent.TryGetValue(parent, out var byPlate)) ByParent[parent] = byPlate = new Dictionary<string, string>(StringComparer.Ordinal);
                byPlate.TryAdd(v.VehiclePlateNorm ?? string.Empty, v.GlCode ?? string.Empty); // first (best) wins
            }
        }

        public static VehicleGlIndex For(IReadOnlyList<VehicleGlAccountRecord>? accounts)
        {
            if (accounts == null || accounts.Count == 0) return Empty;
            return Cache.GetValue(accounts, a => new VehicleGlIndex(a));
        }
    }

    // =========================================================================
    // 4. CLAIM READS
    // =========================================================================
    private const string SqlClaimSelect = @"
SELECT c.*,
       COALESCE(t.description, '')              AS claim_type_description,
       COALESCE(NULLIF(TRIM(c.sql_account_project_code), ''), NULLIF(TRIM(c.erp_project_code), ''), '') AS sql_account_project_code
FROM claims_master c
LEFT JOIN lookup_sql_claim_types t ON t.gl_code = c.claim_type_code";

    /// <summary>All claims, with Claim Type display labels, SQL Account Project and freshly resolved GL codes.</summary>
    public static List<ClaimRecord> FetchClaims() => FetchClaims(FetchVehicleGlAccounts());

    private static List<ClaimRecord> FetchClaims(IReadOnlyList<VehicleGlAccountRecord> vehicleGl)
    {
        var list = new List<ClaimRecord>();
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            var finalizedRuns = FetchFinalizedPayrollRunIds(conn, trans);
            list = conn.Query(SqlClaimSelect + " WHERE c.status <> 'Settled' ORDER BY (CASE WHEN c.receipt_date IS NULL THEN 0 WHEN c.submitted_via = 'SKSB App' AND c.status = 'Pending_Approval' THEN 1 ELSE 2 END), c.receipt_date DESC NULLS FIRST, c.claim_id DESC;", transaction: trans)
                .Select(r => MapClaimRow((object)r, vehicleGl, finalizedRuns))
                .ToList();
            AttachFileLinks(conn, trans, list, (long[]?)null);
        });
        return list;
    }

    /// <summary>
    /// Approved claims only (no claim_files links, Resolved GL Code not resolved against vehicle sub-accounts):
    /// a lightweight read for the close-time SQL Accounting sync check.
    /// </summary>
    public static List<ClaimRecord> FetchApprovedClaims()
    {
        var list = new List<ClaimRecord>();
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            list = conn.Query(SqlClaimSelect + " WHERE (c.is_approved = TRUE OR c.status = 'Approved') AND c.status NOT IN ('Paid', 'Rejected') ORDER BY c.receipt_date, c.claim_id;", transaction: trans)
                .Select(r => MapClaimRow((object)r, Array.Empty<VehicleGlAccountRecord>()))
                .ToList();
        });
        return list;
    }

    /// <summary>
    /// Approved / Paid / Settled claims attributable to a vehicle (explicit plate or a per-vehicle GL sub-account):
    /// the source of Vehicle Manager's claim-linked costs. Newest first.
    /// </summary>
    public static List<VehicleClaimLinkRow> FetchVehicleQualifyingClaims()
    {
        var list = new List<VehicleClaimLinkRow>();
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            list = conn.Query(@"
SELECT c.claim_id,
       COALESCE(NULLIF(TRIM(c.direction), ''), 'Out')                                   AS direction,
       c.receipt_date,
       COALESCE(NULLIF(UPPER(TRIM(c.vehicle_plate)), ''), NULLIF(UPPER(TRIM(p.vehicle_plate)), ''), vg.vehicle_plate_norm, '') AS effective_plate,
       UPPER(TRIM(COALESCE(c.project_id, '')))                                          AS project_id,
       COALESCE(c.claim_type_code, '')                                                  AS claim_type_code,
       COALESCE(c.resolved_gl_code, '')                                                 AS resolved_gl_code,
       COALESCE(c.description, '')                                                      AS description,
       COALESCE(c.vendor_name, '')                                                      AS vendor_name,
       COALESCE(c.receipt_no, '')                                                       AS receipt_no,
       (c.amount + c.tax_amount)                                                        AS total_amount,
       c.status
FROM claims_master c
LEFT JOIN lookup_sql_vehicle_gl_accounts vg ON vg.gl_code = c.resolved_gl_code
LEFT JOIN project_master p ON UPPER(TRIM(p.project_id)) = UPPER(TRIM(c.project_id))
WHERE (c.status IN ('Approved', 'Paid', 'Settled') OR (c.is_approved = TRUE AND c.status <> 'Rejected'))
  AND (NULLIF(TRIM(c.vehicle_plate), '') IS NOT NULL OR NULLIF(TRIM(p.vehicle_plate), '') IS NOT NULL OR vg.vehicle_plate_norm IS NOT NULL)
ORDER BY c.receipt_date DESC, c.claim_id DESC;", transaction: trans)
                .Select(r =>
                {
                    object row = r;
                    return new VehicleClaimLinkRow(
                        Convert.ToInt64(ServerSyncHelper.Col(row, "claim_id") ?? 0L, CultureInfo.InvariantCulture),
                        NormalizeClaimDirection(ServerSyncHelper.ColumnText(row, "direction")),
                        ServerSyncHelper.DateOrDefault(ServerSyncHelper.Col(row, "receipt_date"), DateOnly.FromDateTime(DateTime.Today)),
                        ServerSyncHelper.ColumnText(row, "effective_plate").Trim().ToUpperInvariant(),
                        ServerSyncHelper.ColumnText(row, "claim_type_code").Trim(),
                        ServerSyncHelper.ColumnText(row, "resolved_gl_code").Trim(),
                        ServerSyncHelper.ColumnText(row, "description"),
                        ServerSyncHelper.ColumnText(row, "vendor_name"),
                        ServerSyncHelper.ColumnText(row, "receipt_no"),
                        ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "total_amount")),
                        ServerSyncHelper.ColumnText(row, "status").Trim(),
                        ServerSyncHelper.ColumnText(row, "project_id").Trim().ToUpperInvariant());
                })
                .Where(c => c.ClaimId > 0)
                .ToList();
        });
        return list;
    }

    /// <summary>Batch-loads claim_files (all rows, or one claim) onto <paramref name="claims"/> and syncs the legacy receipt fields.</summary>
    private static void AttachFileLinks(IDbConnection conn, IDbTransaction trans, List<ClaimRecord> claims, long? onlyClaimId)
        => AttachFileLinks(conn, trans, claims, onlyClaimId.HasValue ? new[] { onlyClaimId.Value } : null);

    /// <summary>Batch-loads claim_files (all rows, or only <paramref name="onlyClaimIds"/>) onto <paramref name="claims"/>.</summary>
    private static void AttachFileLinks(IDbConnection conn, IDbTransaction trans, List<ClaimRecord> claims, long[]? onlyClaimIds)
    {
        if (claims.Count == 0) return;
        var rows = onlyClaimIds != null
            ? conn.Query("SELECT claim_id, file_id, file_name, doc_type, sort_order FROM claim_files WHERE claim_id = ANY(@Ids) ORDER BY claim_id, sort_order, linked_at;",
                new { Ids = onlyClaimIds }, trans)
            : conn.Query("SELECT claim_id, file_id, file_name, doc_type, sort_order FROM claim_files ORDER BY claim_id, sort_order, linked_at;", transaction: trans);
        var byClaim = new Dictionary<long, List<ClaimFileLink>>();
        foreach (var r in rows)
        {
            object row = r;
            long cid = Convert.ToInt64(ServerSyncHelper.Col(row, "claim_id") ?? 0L, CultureInfo.InvariantCulture);
            long fid = Convert.ToInt64(ServerSyncHelper.Col(row, "file_id") ?? 0L, CultureInfo.InvariantCulture);
            if (cid <= 0 || fid <= 0) continue;
            if (!byClaim.TryGetValue(cid, out var l)) byClaim[cid] = l = new List<ClaimFileLink>();
            l.Add(new ClaimFileLink(fid, ServerSyncHelper.ColumnText(row, "file_name"), ServerSyncHelper.ColumnText(row, "doc_type"),
                Convert.ToInt32(ServerSyncHelper.Col(row, "sort_order") ?? 0, CultureInfo.InvariantCulture)));
        }
        foreach (var c in claims)
        {
            if (!byClaim.TryGetValue(c.ClaimId, out var links)) continue;
            c.AttachedFiles = links;
            c.ReceiptFileId = links[0].FileId;
            c.ReceiptFileName = links[0].FileName;
            c.ReceiptFileDisplay = links[0].FileName;
        }
    }

    /// <summary>Finalized payroll run ids; empty when payroll tables do not exist yet.</summary>
    private static HashSet<long> FetchFinalizedPayrollRunIds(IDbConnection conn, IDbTransaction trans)
    {
        try
        {
            // Probe columns first: a failing statement would abort the surrounding PostgreSQL transaction.
            var cols = conn.Query<string>(
                "SELECT column_name FROM information_schema.columns WHERE table_schema = current_schema() AND table_name = 'payroll_runs' AND column_name IN ('run_id', 'run_status', 'status');",
                transaction: trans).ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (!cols.Contains("run_id")) return new HashSet<long>();
            string statusExpr = cols.Contains("run_status") && cols.Contains("status") ? "COALESCE(run_status, status, '')"
                : cols.Contains("run_status") ? "COALESCE(run_status, '')"
                : cols.Contains("status") ? "COALESCE(status, '')" : "''";
            return conn.Query<long>($"SELECT run_id FROM payroll_runs WHERE {statusExpr} = 'Finalized';", transaction: trans).ToHashSet();
        }
        catch { return new HashSet<long>(); }
    }

    private static ClaimRecord MapClaimRow(object row, IReadOnlyList<VehicleGlAccountRecord> vehicleGl, IReadOnlySet<long>? finalizedPayrollRunIds = null)
    {
        string code = ServerSyncHelper.ColumnText(row, "claim_type_code").Trim();
        string typeDesc = ServerSyncHelper.ColumnText(row, "claim_type_description").Trim();
        string plate = NormalizePlate(ServerSyncHelper.ColumnText(row, "vehicle_plate"));
        string statusText = ServerSyncHelper.ColumnText(row, "status");

        string erpProj = ServerSyncHelper.ColumnText(row, "erp_project_code").Trim();
        string sqlProj = ServerSyncHelper.ColumnText(row, "sql_account_project_code").Trim();

        var claim = new ClaimRecord
        {
            ClaimId = Convert.ToInt64(ServerSyncHelper.Col(row, "claim_id") ?? 0L, CultureInfo.InvariantCulture),
            ReceiptDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "receipt_date")),
            ProjectId = RowDelta.NormUpperKey(ServerSyncHelper.ColumnText(row, "project_id")),
            SqlAccountProject = sqlProj.Length > 0 ? sqlProj : erpProj,
            StaffId = Convert.ToInt64(ServerSyncHelper.Col(row, "staff_id") ?? 0L, CultureInfo.InvariantCulture),
            OtherStaffs = ServerSyncHelper.ColumnText(row, "other_staffs"),
            ClaimType = code.Length == 0 ? string.Empty : typeDesc.Length > 0 ? typeDesc : code,
            VehiclePlate = plate,
            Description = ServerSyncHelper.ColumnText(row, "description"),
            ItemCode = ServerSyncHelper.ColumnText(row, "item_code").Trim(),
            ToolAssetCode = ServerSyncHelper.ColumnText(row, "tool_asset_code").Trim(),
            Qty = ServerSyncHelper.Col(row, "qty") is null or DBNull ? null : ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "qty")),
            LocationCode = ServerSyncHelper.ColumnText(row, "location_code").Trim(),
            VendorName = ServerSyncHelper.ColumnText(row, "vendor_name"),
            ReceiptNo = ServerSyncHelper.ColumnText(row, "receipt_no"),
            Amount = ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "amount")),
            TaxCode = ServerSyncHelper.ColumnText(row, "tax_code"),
            TaxAmount = ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "tax_amount")),
            Status = Enum.TryParse<ClaimStatus>(statusText, ignoreCase: true, out var st) ? st : ClaimStatus.Pending_Approval,
            PvNo = ServerSyncHelper.ColumnText(row, "pv_no"),
            PayoutDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "payout_date")),
            Remarks = ServerSyncHelper.ColumnText(row, "remarks"),
            SubmittedVia = NormalizeClaimSource(ServerSyncHelper.ColumnText(row, "submitted_via")),
            ReceiptFileId = ReadReceiptFileId(ServerSyncHelper.Col(row, "receipt_file_id")),
            ReceiptFileName = ServerSyncHelper.ColumnText(row, "receipt_file_name"),
            ServerUpdatedAt = RowDelta.ReadUpdatedAt(row),
            ErpDocKey = ReadReceiptFileId(ServerSyncHelper.Col(row, "erp_dockey")),
            ErpDtlKey = ReadReceiptFileId(ServerSyncHelper.Col(row, "erp_dtlkey")),
            ErpProjectCode = erpProj,
            Direction = NormalizeClaimDirection(ServerSyncHelper.ColumnText(row, "direction")),
            FlowType = NormalizeClaimFlowType(ServerSyncHelper.ColumnText(row, "flow_type")),
            DueDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "due_date")),
            ErpSourceTable = ServerSyncHelper.ColumnText(row, "erp_source_table").Trim(),
            CompanyCode = ServerSyncHelper.ColumnText(row, "company_code").Trim(),
            PaymentMethodGl = ServerSyncHelper.ColumnText(row, "payment_method_gl").Trim(),
            PayrollPayCode = ServerSyncHelper.ColumnText(row, "payroll_pay_code").Trim().ToUpperInvariant(),
            PayingCompany = ServerSyncHelper.ColumnText(row, "paying_company").Trim(),
            PayrollRunId = ReadReceiptFileId(ServerSyncHelper.Col(row, "payroll_run_id")),
            PayrollPayoutKey = ServerSyncHelper.ColumnText(row, "payroll_payout_key").Trim() is { Length: > 0 } pk ? pk : null,
            SettledPayrollRunId = ReadReceiptFileId(ServerSyncHelper.Col(row, "settled_payroll_run_id"))
        };
        claim.IsSettledInFinalizedPayroll = claim.SettledPayrollRunId is > 0
            && finalizedPayrollRunIds != null
            && finalizedPayrollRunIds.Contains(claim.SettledPayrollRunId.Value);
        // Telegram / AI receipt uploads of staff expenses land on "Staff Claims" for month-end payroll.
        string rawSubmittedVia = ServerSyncHelper.ColumnText(row, "submitted_via").Trim();
        string rawFlow = ServerSyncHelper.ColumnText(row, "flow_type").Trim();
        bool explicitNonStaffFlow = rawFlow.Equals(ClaimFlowTypes.PayrollPayout, StringComparison.OrdinalIgnoreCase)
            || rawFlow.Equals(ClaimFlowTypes.StatutoryPayout, StringComparison.OrdinalIgnoreCase)
            || rawFlow.Equals(ClaimFlowTypes.SupplierPayment, StringComparison.OrdinalIgnoreCase)
            || rawFlow.Equals(ClaimFlowTypes.DirectExpense, StringComparison.OrdinalIgnoreCase);
        if (!explicitNonStaffFlow
            && claim.Direction == ClaimDirections.Out
            && claim.PayrollRunId is not > 0
            && string.IsNullOrWhiteSpace(claim.ErpSourceTable)
            && !claim.IsFromSqlAccounting
            && claim.StaffId > 0
            && string.IsNullOrWhiteSpace(claim.PayrollPayCode)
            && (string.Equals(rawSubmittedVia, ClaimSources.Telegram, StringComparison.OrdinalIgnoreCase)
                || string.Equals(rawSubmittedVia, "ReceiptImport", StringComparison.OrdinalIgnoreCase)))
        {
            claim.FlowType = ClaimFlowTypes.StaffClaim;
            claim.PayrollPayCode = "CLAIM";
        }
        string reviewText = ServerSyncHelper.ColumnText(row, "review_status").Trim();
        if (reviewText.Length > 0 && Enum.TryParse<ReviewStatus>(reviewText, ignoreCase: true, out var rs))
            claim.ReviewStatus = rs;
        else
            claim.IsApproved = ReadBool(ServerSyncHelper.Col(row, "is_approved"));
        claim.ReviewReason = ServerSyncHelper.ColumnText(row, "review_reason");
        string reviewedBy = ServerSyncHelper.ColumnText(row, "reviewed_by");
        claim.ReviewedBy = reviewedBy.Length > 0 ? reviewedBy : ServerSyncHelper.ColumnText(row, "approved_by");
        var reviewedAtRaw = ServerSyncHelper.Col(row, "reviewed_at");
        if (reviewedAtRaw is DateTime rdt) claim.ReviewedAt = rdt;
        else claim.ApprovedDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "approved_date"));
        claim.ReceiptFileDisplay = claim.ReceiptFileId is > 0 ? claim.ReceiptFileName : string.Empty;
        claim.TotalAmount = claim.Amount + claim.TaxAmount;
        claim.ResolvedGlCode = ResolveVehicleGlCode(code, plate, vehicleGl).ResolvedCode;
        if (claim.ResolvedGlCode.Length == 0) claim.ResolvedGlCode = ServerSyncHelper.ColumnText(row, "resolved_gl_code").Trim();
        return claim;
    }

    // =========================================================================
    // 5. CLAIM DELTA SAVE (optimistic row-delta concurrency; never bulk-deletes)
    // =========================================================================
    private const string SqlClaimInsertColumns = @"
INSERT INTO claims_master (claim_id, receipt_date, project_id, sql_account_project_code, staff_id, other_staffs, claim_type_code, vehicle_plate,
    resolved_gl_code, description, vendor_name, receipt_no, amount, tax_code, tax_amount, status, pv_no, payout_date,
    remarks, receipt_file_id, receipt_file_name, is_approved, approved_by, approved_date, review_status, review_reason, reviewed_by, reviewed_at, submitted_via,
    direction, flow_type, due_date, erp_source_table, company_code, payment_method_gl, payroll_pay_code, item_code, tool_asset_code, qty, location_code, paying_company, payroll_run_id, payroll_payout_key, settled_payroll_run_id, created_at, updated_at)
VALUES (@ClaimId, @ReceiptDate, @ProjectId, @SqlAccountProjectCode, @StaffId, @OtherStaffs, @ClaimTypeCode, @VehiclePlate,
    @ResolvedGlCode, @Description, @VendorName, @ReceiptNo, @Amount, @TaxCode, @TaxAmount, @Status, @PvNo, @PayoutDate,
    @Remarks, @ReceiptFileId, @ReceiptFileName, @IsApproved, @ApprovedBy, @ApprovedDate, @ReviewStatus, @ReviewReason, @ReviewedBy, @ReviewedAt, @SubmittedVia,
    @Direction, @FlowType, @DueDate, @ErpSourceTable, @CompanyCode, @PaymentMethodGl, @PayrollPayCode, @ItemCode, @ToolAssetCode, @Qty, @LocationCode, @PayingCompany, @PayrollRunId, @PayrollPayoutKey, @SettledPayrollRunId, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)";

    private const string SqlClaimSetColumns = @"
    receipt_date     = @ReceiptDate,
    project_id       = @ProjectId,
    sql_account_project_code = COALESCE(NULLIF(@SqlAccountProjectCode, ''), claims_master.sql_account_project_code),
    payment_method_gl = @PaymentMethodGl,
    payroll_pay_code = @PayrollPayCode,
    staff_id        = @StaffId,
    other_staffs     = @OtherStaffs,
    claim_type_code  = @ClaimTypeCode,
    vehicle_plate    = @VehiclePlate,
    resolved_gl_code = @ResolvedGlCode,
    description      = @Description,
    item_code        = @ItemCode,
    tool_asset_code  = @ToolAssetCode,
    qty              = @Qty,
    location_code    = @LocationCode,
    vendor_name      = @VendorName,
    receipt_no       = @ReceiptNo,
    amount           = @Amount,
    tax_code         = @TaxCode,
    tax_amount       = @TaxAmount,
    status           = @Status,
    pv_no            = @PvNo,
    payout_date      = @PayoutDate,
    remarks          = @Remarks,
    is_approved     = @IsApproved,
    approved_by      = @ApprovedBy,
    approved_date    = @ApprovedDate,
    review_status    = @ReviewStatus,
    review_reason    = @ReviewReason,
    reviewed_by      = @ReviewedBy,
    reviewed_at      = @ReviewedAt,
    direction        = @Direction,
    flow_type        = @FlowType,
    due_date         = @DueDate,
    paying_company   = @PayingCompany,
    -- payroll_run_id / payroll_payout_key are generated by payroll finalize and preserved on update.
    -- settled_payroll_run_id is managed by payroll calculate/finalize/void and preserved on update.
    -- submitted_via / erp_source_table / company_code are creation-time facts (set on INSERT only; sheet rows do not carry them).
    -- Receipt file is attached via UpdateClaimReceiptFile; a row without one (sheet / offline snapshot) never clears it.
    receipt_file_id   = COALESCE(@ReceiptFileId, claims_master.receipt_file_id),
    receipt_file_name = CASE WHEN @ReceiptFileId IS NULL THEN claims_master.receipt_file_name ELSE @ReceiptFileName END,
    updated_at       = GREATEST(CURRENT_TIMESTAMP, claims_master.updated_at + INTERVAL '1 millisecond')";

    private const string SqlClaimUpsert = SqlClaimInsertColumns + @"
ON CONFLICT (claim_id) DO UPDATE SET" + SqlClaimSetColumns + ";";

    private const string SqlClaimInsertIfAbsent = SqlClaimInsertColumns + @"
ON CONFLICT (claim_id) DO NOTHING;";

    private const string SqlClaimConditionalUpdate = @"
UPDATE claims_master SET" + SqlClaimSetColumns + @"
WHERE claim_id = @ClaimId
  AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    private static bool IsValidClaim(ClaimRecord c) =>
        c.IsFromSqlAccounting
            ? ResolveClaimTypeCode(c).Length > 0 || c.Amount != 0m
            : c.IsStaffClaim
                ? c.StaffId > 0 && !string.IsNullOrWhiteSpace(c.ProjectId) && c.Amount != 0m
                : c.Amount != 0m;

    private static string? NullIfBlankUpper(string? s, int max)
    {
        var t = (s ?? string.Empty).Trim().ToUpperInvariant();
        if (t.Length == 0) return null;
        return t.Length <= max ? t : t[..max];
    }

    private static object ToClaimRow(ClaimRecord c, IReadOnlyList<VehicleGlAccountRecord> vehicleGl, DateTime? expectedUpdatedAt = null)
    {
        string code = ResolveClaimTypeCode(c, vehicleGl);
        string plate = NormalizePlate(c.VehiclePlate);
        return new
        {
            c.ClaimId,
            ReceiptDate = ToDbDateN(ValidExpiry(c.ReceiptDate)),
            ProjectId = RowDelta.NormUpperKey(c.ProjectId),
            SqlAccountProjectCode = Truncate(RowDelta.Norm(c.SqlAccountProject), 40),
            c.StaffId,
            OtherStaffs = RowDelta.Norm(c.OtherStaffs),
            ClaimTypeCode = code,
            VehiclePlate = plate,
            ResolvedGlCode = ResolveVehicleGlCode(code, plate, vehicleGl).ResolvedCode,
            Description = RowDelta.Norm(c.Description),
            ItemCode = NullIfBlankUpper(c.ItemCode, 60),
            ToolAssetCode = NullIfBlankUpper(c.ToolAssetCode, 60),
            Qty = c.Qty is > 0m ? decimal.Round(c.Qty.Value, 4) : (decimal?)null,
            LocationCode = NullIfBlankUpper(c.LocationCode, 40),
            VendorName = RowDelta.Norm(c.VendorName),
            ReceiptNo = RowDelta.Norm(c.ReceiptNo),
            Amount = decimal.Round(c.Amount, 2),
            TaxCode = RowDelta.Norm(c.TaxCode),
            TaxAmount = decimal.Round(c.TaxAmount, 2),
            Status = c.Status.ToString(),
            PvNo = RowDelta.Norm(c.PvNo),
            PayoutDate = ToDbDateN(ValidExpiry(c.PayoutDate)),
            Remarks = RowDelta.Norm(c.Remarks),
            ReceiptFileId = c.ReceiptFileId is > 0 ? c.ReceiptFileId : null,
            ReceiptFileName = c.ReceiptFileId is > 0 ? Truncate(RowDelta.Norm(c.ReceiptFileName), 255) : string.Empty,
            c.IsApproved,
            ApprovedBy = Truncate(RowDelta.Norm(c.ApprovedBy), 120),
            ApprovedDate = ToDbDateN(ValidExpiry(c.ApprovedDate)),
            ReviewStatus = c.ReviewStatus.ToString(),
            ReviewReason = RowDelta.Norm(c.ReviewReason),
            ReviewedBy = Truncate(RowDelta.Norm(c.ReviewedBy), 120),
            ReviewedAt = c.ReviewedAt,
            SubmittedVia = NormalizeClaimSource(c.SubmittedVia),
            Direction = NormalizeClaimDirection(c.Direction),
            FlowType = NormalizeClaimFlowType(c.FlowType),
            DueDate = ToDbDateN(ValidExpiry(c.DueDate)),
            ErpSourceTable = Truncate(RowDelta.Norm(c.ErpSourceTable), 16),
            CompanyCode = Truncate(RowDelta.Norm(c.CompanyCode), 40),
            PaymentMethodGl = Truncate(RowDelta.Norm(c.PaymentMethodGl), 40),
            PayrollPayCode = string.IsNullOrWhiteSpace(c.PayrollPayCode) ? null : Truncate(c.PayrollPayCode.Trim().ToUpperInvariant(), 40),
            PayingCompany = Truncate(RowDelta.Norm(c.PayingCompany), 120),
            PayrollRunId = c.PayrollRunId is > 0 ? c.PayrollRunId : null,
            PayrollPayoutKey = string.IsNullOrWhiteSpace(c.PayrollPayoutKey) ? null : Truncate(c.PayrollPayoutKey.Trim(), 64),
            SettledPayrollRunId = c.SettledPayrollRunId is > 0 ? c.SettledPayrollRunId : null,
            ExpectedUpdatedAt = expectedUpdatedAt
        };
    }

    private static string Truncate(string s, int max) => s.Length <= max ? s : s[..max];

    /// <summary>"SQL Accounting" / "Telegram" keep canonical casing; everything else (empty, legacy "Excel"/"ReceiptImport", unknown) -> "SKSB App".</summary>
    public static string NormalizeClaimSource(string? source)
    {
        string s = (source ?? string.Empty).Trim();
        if (s.Equals(ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase)) return ClaimSources.SqlAccounting;
        if (s.Equals(ClaimSources.Telegram, StringComparison.OrdinalIgnoreCase)) return ClaimSources.Telegram;
        return ClaimSources.SksbApp;
    }

    /// <summary>"" / unknown -> "Out"; "in" -> "In".</summary>
    public static string NormalizeClaimDirection(string? direction) =>
        string.Equals((direction ?? string.Empty).Trim(), ClaimDirections.In, StringComparison.OrdinalIgnoreCase)
            ? ClaimDirections.In : ClaimDirections.Out;

    /// <summary>Canonical flow type casing; "" / unknown -> "Petty Cash".</summary>
    public static string NormalizeClaimFlowType(string? flowType)
    {
        string s = (flowType ?? string.Empty).Trim();
        foreach (string known in ClaimFlowTypes.All)
            if (string.Equals(s, known, StringComparison.OrdinalIgnoreCase)) return known;
        return ClaimFlowTypes.PettyCash;
    }

    private static bool ReadBool(object? raw)
    {
        if (raw == null || raw is DBNull) return false;
        if (raw is bool b) return b;
        try { return Convert.ToBoolean(raw, CultureInfo.InvariantCulture); } catch { return false; }
    }

    private static long? ReadReceiptFileId(object? raw)
    {
        if (raw == null || raw is DBNull) return null;
        try
        {
            long id = Convert.ToInt64(raw, CultureInfo.InvariantCulture);
            return id > 0 ? id : null;
        }
        catch { return null; }
    }

    /// <summary>Culture-invariant fingerprint of every persisted claim column (TableBaseline&lt;long&gt; diffing).</summary>
    public static string ClaimFingerprint(ClaimRecord c) => RowDelta.JoinFields(
        RowDelta.Norm(c.ReceiptDate),
        RowDelta.NormUpperKey(c.ProjectId),
        RowDelta.Norm(c.PaymentMethodGl),
        RowDelta.Norm(c.StaffId),
        RowDelta.Norm(c.OtherStaffs),
        (!string.IsNullOrWhiteSpace(c.ResolvedGlCode) ? c.ResolvedGlCode : ClaimTypeRecord.ExtractGlCode(c.ClaimType)).Trim().ToUpperInvariant(),
        VehicleGlAccountRecord.NormalizePlateKey(c.VehiclePlate),
        RowDelta.Norm(c.Description),
        RowDelta.Norm(c.VendorName),
        RowDelta.Norm(c.ReceiptNo),
        RowDelta.Norm(c.Amount),
        RowDelta.Norm(c.TaxCode),
        RowDelta.Norm(c.TaxAmount),
        c.Status.ToString(),
        RowDelta.Norm(c.PvNo),
        RowDelta.Norm(c.PayoutDate),
        RowDelta.Norm(c.Remarks),
        c.IsApproved ? "1" : "0",
        RowDelta.Norm(c.ApprovedBy),
        RowDelta.Norm(c.ApprovedDate),
        c.ReviewStatus.ToString(),
        RowDelta.Norm(c.ReviewReason),
        c.ReviewedAt?.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) ?? string.Empty,
        NormalizeClaimSource(c.SubmittedVia),
        c.ReceiptFileId is > 0 ? RowDelta.Norm(c.ReceiptFileId) : string.Empty,
        c.ReceiptFileId is > 0 ? RowDelta.Norm(c.ReceiptFileName) : string.Empty,
        NormalizeClaimDirection(c.Direction),
        NormalizeClaimFlowType(c.FlowType),
        RowDelta.Norm(c.DueDate),
        (c.PayrollPayCode ?? string.Empty).Trim().ToUpperInvariant(),
        RowDelta.Norm(c.PayingCompany));

    /// <summary>
    /// Saves new / changed claims in one transaction. New rows (<c>ClaimId &lt;= 0</c>) take
    /// <c>nextval('claims_master_claim_id_seq')</c>; modified rows update only when the server <c>updated_at</c> still
    /// matches the baseline (unless <paramref name="forceOverwrite"/>), otherwise a
    /// <see cref="ConcurrencyConflictException"/> rolls the whole batch back. Omitted rows are never deleted.
    /// Returns the fresh server list and re-captures <paramref name="baseline"/> from it.
    /// </summary>
    public static List<ClaimRecord> PersistClaimsDelta(List<ClaimRecord> claims, TableBaseline<long> baseline, bool forceOverwrite = false)
        => PersistClaimsDeltaWithRemoteCheck(claims, baseline, forceOverwrite, precomputedDelta: null, cachedVehicleGl: null,
            lastMaxServerUpdatedAt: null, lastServerCount: null).FullList ?? new List<ClaimRecord>();

    /// <summary>
    /// Outcome of <see cref="PersistClaimsDeltaWithRemoteCheck"/>. <see cref="FullList"/> is null on the surgical
    /// fast path (no other changes on the server): only <see cref="TouchedServerRows"/> (fresh copies of the rows this
    /// save inserted / updated) need to be applied to the sheet.
    /// </summary>
    public sealed record ClaimDeltaSaveResult(
        List<ClaimRecord>? FullList,
        List<ClaimRecord> TouchedServerRows,
        bool HasRemoteChanges,
        DateTime? MaxServerUpdatedAt,
        int ServerTotalCount);

    /// <summary>
    /// <see cref="PersistClaimsDelta"/> with a surgical post-save refresh: when a baseline exists and the server shows no
    /// rows changed by anyone else since <paramref name="lastMaxServerUpdatedAt"/> (and the row count matches
    /// <paramref name="lastServerCount"/> plus this save's inserts), only the touched rows are re-read and re-baselined.
    /// Otherwise the full list is fetched and the baseline re-captured. Reuses <paramref name="precomputedDelta"/> and
    /// <paramref name="cachedVehicleGl"/> when supplied.
    /// </summary>
    public static ClaimDeltaSaveResult PersistClaimsDeltaWithRemoteCheck(
        List<ClaimRecord> claims,
        TableBaseline<long> baseline,
        bool forceOverwrite,
        TableDelta<ClaimRecord>? precomputedDelta,
        IReadOnlyList<VehicleGlAccountRecord>? cachedVehicleGl,
        DateTime? lastMaxServerUpdatedAt,
        int? lastServerCount)
    {
        var valid = (claims ?? new List<ClaimRecord>()).Where(IsValidClaim).ToList();
        var newRows = valid.Where(c => c.ClaimId <= 0).ToList();
        TableDelta<ClaimRecord> delta;
        if (precomputedDelta != null)
        {
            // The caller diffed every ClaimId > 0 row: keep only the rows that pass IsValidClaim (same as the full path).
            delta = new TableDelta<ClaimRecord>
            {
                HasBaseline = precomputedDelta.HasBaseline,
                Added = precomputedDelta.Added.Where(IsValidClaim).ToList(),
                Modified = precomputedDelta.Modified.Where(m => IsValidClaim(m.Record)).ToList(),
                FallbackUpsert = precomputedDelta.FallbackUpsert.Where(IsValidClaim).ToList(),
                UnchangedCount = precomputedDelta.UnchangedCount
            };
        }
        else
        {
            var existing = valid.Where(c => c.ClaimId > 0).ToList();
            delta = baseline.Diff(existing, c => c.ClaimId, ClaimFingerprint);
        }
        IReadOnlyList<VehicleGlAccountRecord> vehicleGl = cachedVehicleGl is { Count: > 0 } ? cachedVehicleGl : FetchVehicleGlAccounts();
        var assigned = new List<(ClaimRecord Claim, long Id)>();
        var touchedIds = new HashSet<long>();
        bool canSurgical = delta.HasBaseline && lastMaxServerUpdatedAt.HasValue && lastServerCount.HasValue;
        List<ClaimRecord>? touchedFresh = null;
        int serverTotal = 0;

        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            var conflicts = new List<ConcurrencyConflict>();

            void AddClaimConflict(ClaimRecord c, string what, DateTime? expected)
            {
                var serverRow = conn.QueryFirstOrDefault(SqlClaimSelect + " WHERE c.claim_id = @ClaimId;", new { c.ClaimId }, trans);
                ClaimRecord? server = serverRow == null ? null : MapClaimRow((object)serverRow, vehicleGl, FetchFinalizedPayrollRunIds(conn, trans));
                string key = c.ClaimId.ToString(CultureInfo.InvariantCulture);
                conflicts.Add(new ConcurrencyConflict(ClaimsTableName, $"Claim {key}",
                    $"Claim {key} {what}",
                    expected, server?.ServerUpdatedAt,
                    ExcelTableName: string.Equals(c.Direction, ClaimDirections.In, StringComparison.OrdinalIgnoreCase) ? ClaimsInExcelTable : ClaimsOutExcelTable,
                    KeyColumnHeader: "Claim ID",
                    RawKeyValue: key,
                    FieldDiffs: server == null ? null : ClaimFieldDiffs(server, c)));
            }

            // a. New rows: server-assigned ids.
            foreach (var c in newRows)
            {
                long id = conn.ExecuteScalar<long>("SELECT nextval('claims_master_claim_id_seq');", transaction: trans);
                var row = ToClaimRow(c with { ClaimId = id }, vehicleGl);
                conn.Execute(SqlClaimInsertColumns + ";", row, trans);
                assigned.Add((c, id));
                touchedIds.Add(id);
                if (c.ClaimId > 0 && c.ClaimId != id)
                    SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.RemapKey("ClaimsTable",
                        c.ClaimId.ToString(CultureInfo.InvariantCulture), id.ToString(CultureInfo.InvariantCulture));
            }

            // b. No baseline (offline start): unconditional upsert by id.
            foreach (var c in delta.FallbackUpsert)
            {
                conn.Execute(SqlClaimUpsert, ToClaimRow(c, vehicleGl), trans);
                touchedIds.Add(c.ClaimId);
            }

            // c. Ids unknown to the baseline (e.g. pasted rows).
            foreach (var c in delta.Added)
            {
                touchedIds.Add(c.ClaimId);
                if (forceOverwrite) { conn.Execute(SqlClaimUpsert, ToClaimRow(c, vehicleGl), trans); continue; }
                if (conn.Execute(SqlClaimInsertIfAbsent, ToClaimRow(c, vehicleGl), trans) == 0)
                    AddClaimConflict(c, "already exists on the server (added by another user).", null);
            }

            // c2. Advance the sequence past any client-assigned ids so nextval never collides with them.
            if (delta.Added.Count > 0 || delta.FallbackUpsert.Count > 0)
                conn.Execute(SqlSyncClaimSequence, transaction: trans);

            // d. Modified rows: conditional on the loaded updated_at.
            foreach (var item in delta.Modified)
            {
                var c = item.Record;
                touchedIds.Add(c.ClaimId);
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    if (conn.Execute(SqlClaimConditionalUpdate, ToClaimRow(c, vehicleGl, item.ExpectedUpdatedAt), trans) == 0)
                        AddClaimConflict(c, "was modified on the server.", item.ExpectedUpdatedAt);
                }
                else
                {
                    conn.Execute(SqlClaimUpsert, ToClaimRow(c, vehicleGl), trans);
                }
            }

            if (conflicts.Count > 0) throw new ConcurrencyConflictException(conflicts);

            // d2. Payroll Payout transfer date/status flows back to the Staff Claims settled by that run.
            foreach (var item in delta.Modified)
            {
                var c = item.Record;
                if (c.PayrollRunId is > 0 && c.StaffId > 0
                    && string.Equals(c.FlowType, ClaimFlowTypes.PayrollPayout, StringComparison.OrdinalIgnoreCase)
                    && c.Status == ClaimStatus.Paid && c.PayoutDate.HasValue)
                {
                    int affected = conn.Execute(@"
UPDATE claims_master
SET payout_date = @PayoutDate, status = 'Paid', updated_at = CURRENT_TIMESTAMP
WHERE settled_payroll_run_id = @RunId
  AND staff_id = @StaffId
  AND payroll_run_id IS NULL
  AND (payout_date IS DISTINCT FROM @PayoutDate OR status <> 'Paid');",
                        new { PayoutDate = ToDbDateN(ValidExpiry(c.PayoutDate)), RunId = c.PayrollRunId.Value, c.StaffId }, trans);
                    if (affected > 0) canSurgical = false;
                }
            }

            // e. Surgical fast path: nobody else inserted / deleted / updated claims since the last load.
            if (!canSurgical) return;
            long[] touchedIdsArray = touchedIds.ToArray();
            serverTotal = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM claims_master;", transaction: trans);
            int expectedTotal = lastServerCount!.Value + newRows.Count + delta.Added.Count;
            if (serverTotal != expectedTotal) return;

            bool remoteUpdated = conn.ExecuteScalar<bool>(
                "SELECT EXISTS (SELECT 1 FROM claims_master WHERE updated_at > @LastMax AND NOT (claim_id = ANY(@TouchedIds)));",
                new { LastMax = lastMaxServerUpdatedAt!.Value, TouchedIds = touchedIdsArray }, trans);
            if (remoteUpdated) return;

            var rows = new List<ClaimRecord>();
            if (touchedIdsArray.Length > 0)
            {
                var finalizedRuns = FetchFinalizedPayrollRunIds(conn, trans);
                rows = conn.Query(SqlClaimSelect + " WHERE c.claim_id = ANY(@Ids) ORDER BY c.receipt_date DESC, c.claim_id DESC;",
                        new { Ids = touchedIdsArray }, trans)
                    .Select(r => MapClaimRow((object)r, vehicleGl, finalizedRuns))
                    .ToList();
                AttachFileLinks(conn, trans, rows, touchedIdsArray);
            }
            touchedFresh = rows;
        });

        foreach (var (claim, id) in assigned) claim.ClaimId = id;

        // Best-effort Inventory Check In stubs (runs after commit; never throws).
        var savedClaimsForInventory = new List<ClaimRecord>(assigned.Select(a => a.Claim));
        savedClaimsForInventory.AddRange(delta.FallbackUpsert);
        savedClaimsForInventory.AddRange(delta.Added);
        savedClaimsForInventory.AddRange(delta.Modified.Select(m => m.Record));
        EnsureClaimInventoryStubsBestEffort(savedClaimsForInventory, vehicleGl);

        AppLogger.Info($"[ServerDispatcher] Claim delta saved (force={forceOverwrite}): new {newRows.Count}, " +
            $"+{delta.Added.Count}/~{delta.Modified.Count}/fallback {delta.FallbackUpsert.Count}/={delta.UnchangedCount}.");

        if (touchedFresh != null)
        {
            // Committed: re-baseline only the touched rows.
            DateTime? newMax = lastMaxServerUpdatedAt;
            foreach (var c in touchedFresh)
            {
                baseline.UpsertEntry(c.ClaimId, ClaimFingerprint(c), c.ServerUpdatedAt);
                if (c.ServerUpdatedAt.HasValue && (!newMax.HasValue || c.ServerUpdatedAt.Value > newMax.Value)) newMax = c.ServerUpdatedAt;
            }
            AppLogger.Info($"[ServerDispatcher] Claim save: surgical refresh ({touchedFresh.Count} touched row(s), server total {serverTotal}).");
            return new ClaimDeltaSaveResult(null, touchedFresh, false, newMax, serverTotal);
        }

        var fresh = FetchClaims(vehicleGl);
        baseline.Capture(fresh, c => c.ClaimId, ClaimFingerprint, c => c.ServerUpdatedAt);
        DateTime? maxUpdatedAt = null;
        foreach (var c in fresh)
            if (c.ServerUpdatedAt.HasValue && (!maxUpdatedAt.HasValue || c.ServerUpdatedAt.Value > maxUpdatedAt.Value)) maxUpdatedAt = c.ServerUpdatedAt;
        var touchedFromFull = touchedIds.Count == 0 ? new List<ClaimRecord>() : fresh.Where(c => touchedIds.Contains(c.ClaimId)).ToList();
        return new ClaimDeltaSaveResult(fresh, touchedFromFull, true, maxUpdatedAt, fresh.Count);
    }

    private static List<FieldConflict> ClaimFieldDiffs(ClaimRecord server, ClaimRecord local)
    {
        var diffs = new List<FieldConflict>();
        void Add(string header, string s, string l, object? excel)
        {
            if (!string.Equals(s, l, StringComparison.Ordinal)) diffs.Add(new FieldConflict(header, s, l, excel));
        }
        static object? Text(string s) => s.Length == 0 ? null : s;
        static object? Date(DateOnly? d) => d.HasValue ? d.Value.ToDateTime(TimeOnly.MinValue) : null;

        Add("Receipt Date", RowDelta.Norm(server.ReceiptDate), RowDelta.Norm(local.ReceiptDate), Date(server.ReceiptDate));
        Add("Project Code", server.ProjectId, RowDelta.NormUpperKey(local.ProjectId), Text(server.ProjectId));
        Add("Payment Account", RowDelta.Norm(server.PaymentMethodGl), RowDelta.Norm(local.PaymentMethodGl), Text(RowDelta.Norm(server.PaymentMethodGl)));
        Add("Staff ID", RowDelta.Norm(server.StaffId), RowDelta.Norm(local.StaffId), server.StaffId);
        Add("Other Staffs", RowDelta.Norm(server.OtherStaffs), RowDelta.Norm(local.OtherStaffs), Text(RowDelta.Norm(server.OtherStaffs)));
        Add("GL Code", server.ResolvedGlCode.Trim().ToUpperInvariant(), local.ResolvedGlCode.Trim().ToUpperInvariant(), Text(server.ResolvedGlCode));
        if (!string.Equals(VehicleGlAccountRecord.NormalizePlateKey(server.VehiclePlate), VehicleGlAccountRecord.NormalizePlateKey(local.VehiclePlate), StringComparison.Ordinal))
            diffs.Add(new FieldConflict("Vehicle Plate", server.VehiclePlate, NormalizePlate(local.VehiclePlate), Text(server.VehiclePlate)));
        Add("Description", RowDelta.Norm(server.Description), RowDelta.Norm(local.Description), Text(RowDelta.Norm(server.Description)));
        Add("Vendor / Merchant", RowDelta.Norm(server.VendorName), RowDelta.Norm(local.VendorName), Text(RowDelta.Norm(server.VendorName)));
        Add("Receipt / Inv No", RowDelta.Norm(server.ReceiptNo), RowDelta.Norm(local.ReceiptNo), Text(RowDelta.Norm(server.ReceiptNo)));
        Add("Amount (Ex-Tax)", RowDelta.Norm(server.Amount), RowDelta.Norm(local.Amount), server.Amount);
        Add("Tax Code", RowDelta.Norm(server.TaxCode), RowDelta.Norm(local.TaxCode), Text(RowDelta.Norm(server.TaxCode)));
        Add("Tax Amount", RowDelta.Norm(server.TaxAmount), RowDelta.Norm(local.TaxAmount), server.TaxAmount);
        Add("Status", server.Status.ToString(), local.Status.ToString(), server.Status.ToString());
        Add("PV No", RowDelta.Norm(server.PvNo), RowDelta.Norm(local.PvNo), Text(RowDelta.Norm(server.PvNo)));
        Add("Payout Date", RowDelta.Norm(server.PayoutDate), RowDelta.Norm(local.PayoutDate), Date(server.PayoutDate));
        Add("Remarks", RowDelta.Norm(server.Remarks), RowDelta.Norm(local.Remarks), Text(RowDelta.Norm(server.Remarks)));
        Add("Review Status", server.ReviewStatus.ToString(), local.ReviewStatus.ToString(), server.ReviewStatus.ToString());
        Add("Review Reason", RowDelta.Norm(server.ReviewReason), RowDelta.Norm(local.ReviewReason), Text(RowDelta.Norm(server.ReviewReason)));
        Add("Reviewed By", RowDelta.Norm(server.ReviewedBy), RowDelta.Norm(local.ReviewedBy), Text(RowDelta.Norm(server.ReviewedBy)));
        Add("Reviewed At", RowDelta.Norm(server.ApprovedDate), RowDelta.Norm(local.ApprovedDate), Date(server.ApprovedDate));
        Add("Source", NormalizeClaimSource(server.SubmittedVia), NormalizeClaimSource(local.SubmittedVia), server.SubmittedVia);
        // Only compared when the local row carries a file: a sheet row without one never clears the server's.
        if (local.ReceiptFileId is > 0)
            Add("Receipt File", server.ReceiptFileId is > 0 ? RowDelta.Norm(server.ReceiptFileName) : string.Empty,
                RowDelta.Norm(local.ReceiptFileName), Text(server.ReceiptFileDisplay));
        return diffs;
    }

    // =========================================================================
    // 5b. RECEIPT FILE ATTACH (File Vault, category Claim_Receipt)
    // =========================================================================
    /// <summary>
    /// Links an uploaded receipt (<paramref name="fileId"/>) to an existing saved claim and bumps <c>updated_at</c>.
    /// Returns the fresh server row (so callers can re-baseline it), or null when the claim does not exist.
    /// </summary>
    public static ClaimRecord? UpdateClaimReceiptFile(long claimId, long fileId, string fileName)
        => fileId <= 0 ? null : LinkClaimFiles(claimId, new[] { new ClaimFileLink(fileId, fileName) });

    /// <summary>
    /// Links uploaded File Vault files to a saved claim (claim_files), syncs the legacy receipt columns to the first
    /// link and bumps <c>updated_at</c>. Returns the fresh row (AttachedFiles loaded) or null when the claim is missing.
    /// </summary>
    public static ClaimRecord? LinkClaimFiles(long claimId, IEnumerable<ClaimFileLink> files)
    {
        var list = (files ?? Enumerable.Empty<ClaimFileLink>()).Where(f => f.FileId > 0).ToList();
        if (claimId <= 0 || list.Count == 0) return null;
        return MutateClaimFiles(claimId, (conn, trans) =>
        {
            int next = conn.ExecuteScalar<int>("SELECT COALESCE(MAX(sort_order) + 1, 0) FROM claim_files WHERE claim_id = @ClaimId;", new { ClaimId = claimId }, trans);
            foreach (var f in list)
            {
                conn.Execute(@"
INSERT INTO claim_files (claim_id, file_id, file_name, doc_type, sort_order)
VALUES (@ClaimId, @FileId, @FileName, @DocType, @Sort)
ON CONFLICT (claim_id, file_id) DO UPDATE SET file_name = EXCLUDED.file_name, doc_type = EXCLUDED.doc_type;",
                    new { ClaimId = claimId, f.FileId, FileName = Truncate(RowDelta.Norm(f.FileName), 255), DocType = NormalizeDocType(f.DocType), Sort = next++ }, trans);
            }
        });
    }

    /// <summary>Changes claim_files.doc_type for one link; returns the fresh claim row.</summary>
    public static ClaimRecord? UpdateClaimFileDocType(long claimId, long fileId, string docType)
    {
        if (claimId <= 0 || fileId <= 0) return null;
        return MutateClaimFiles(claimId, (conn, trans) => conn.Execute(
            "UPDATE claim_files SET doc_type = @DocType WHERE claim_id = @ClaimId AND file_id = @FileId;",
            new { ClaimId = claimId, FileId = fileId, DocType = NormalizeDocType(docType) }, trans));
    }

    /// <summary>Removes ONLY the claim_files link (project_files is never touched); returns the fresh claim row.</summary>
    public static ClaimRecord? UnlinkClaimFile(long claimId, long fileId)
    {
        if (claimId <= 0 || fileId <= 0) return null;
        return MutateClaimFiles(claimId, (conn, trans) => conn.Execute(
            "DELETE FROM claim_files WHERE claim_id = @ClaimId AND file_id = @FileId;",
            new { ClaimId = claimId, FileId = fileId }, trans));
    }

    private static string NormalizeDocType(string? docType)
    {
        string t = RowDelta.Norm(docType);
        return t.Length == 0 ? ClaimDocTypes.Receipt : Truncate(t, 40);
    }

    /// <summary>Runs <paramref name="mutate"/>, syncs receipt_file_id/name to the first link, bumps updated_at and re-reads the claim.</summary>
    private static ClaimRecord? MutateClaimFiles(long claimId, Action<IDbConnection, IDbTransaction> mutate)
    {
        var vehicleGl = FetchVehicleGlAccounts();
        ClaimRecord? fresh = null;
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            if (conn.ExecuteScalar<int>("SELECT COUNT(1) FROM claims_master WHERE claim_id = @ClaimId;", new { ClaimId = claimId }, trans) == 0) return;
            mutate(conn, trans);
            conn.Execute(@"
UPDATE claims_master c SET
    receipt_file_id   = f.file_id,
    receipt_file_name = COALESCE(f.file_name, ''),
    updated_at        = GREATEST(CURRENT_TIMESTAMP, c.updated_at + INTERVAL '1 millisecond')
FROM (SELECT CAST(@ClaimId AS bigint) AS claim_id) k
LEFT JOIN LATERAL (SELECT file_id, file_name FROM claim_files WHERE claim_id = k.claim_id ORDER BY sort_order, linked_at LIMIT 1) f ON TRUE
WHERE c.claim_id = k.claim_id;", new { ClaimId = claimId }, trans);
            var row = conn.QueryFirstOrDefault(SqlClaimSelect + " WHERE c.claim_id = @ClaimId;", new { ClaimId = claimId }, trans);
            if (row == null) return;
            var claim = MapClaimRow((object)row, vehicleGl, FetchFinalizedPayrollRunIds(conn, trans));
            AttachFileLinks(conn, trans, new List<ClaimRecord> { claim }, claimId);
            fresh = claim;
        });
        AppLogger.Info($"[ServerDispatcher] Claim {claimId} files updated ({fresh?.AttachedFiles.Count ?? 0} linked).");
        return fresh;
    }

    // =========================================================================
    // 6. PAYOUT & PROJECT ROLL-UPS
    // =========================================================================
    /// <summary>Marks Approved (or already-Paid, to correct PV details) claims as Paid. Returns the rows updated.</summary>
    public static int MarkClaimsPaid(IEnumerable<long> claimIds, string pvNo, DateOnly payoutDate)
    {
        long[] ids = (claimIds ?? Enumerable.Empty<long>()).Where(id => id > 0).Distinct().ToArray();
        if (ids.Length == 0) return 0;

        int updated = 0;
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            updated = conn.Execute(@"
UPDATE claims_master SET
    status      = @Status,
    pv_no       = @PvNo,
    payout_date = @PayoutDate,
    updated_at  = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE claim_id = ANY(@Ids)
  AND (is_approved = TRUE OR status IN ('Approved', 'Paid'));",
                new { Status = ClaimStatus.Paid.ToString(), PvNo = RowDelta.Norm(pvNo), PayoutDate = ToDbDate(payoutDate), Ids = ids }, trans);
        });

        AppLogger.Info($"[ServerDispatcher] {updated} claim(s) marked Paid (PV {pvNo}).");
        return updated;
    }

    /// <summary>Legacy overload (no DOCKEY / DTLKEY soft-link).</summary>
    public static List<ClaimRecord> MarkClaimsSyncedToErp(IEnumerable<long> claimIds, string pvNo, DateOnly payoutDate, string paymentMethodGl)
        => MarkClaimsSyncedToErp((claimIds ?? Enumerable.Empty<long>()).Select(id => (id, (long?)null)).ToList(), pvNo, 0L, payoutDate, paymentMethodGl);

    /// <summary>
    /// Marks Approved claims Paid after the SQL Accounting bridge created their PV and soft-links each row to its
    /// GL_CB.DOCKEY / GL_CBDTL.DTLKEY so later SQL Accounting edits flow back in-place (no delete / re-insert).
    /// App-owned columns (submitted_via, claim_files, remarks, approval trail, project_id, staff_id, other_staffs) are untouched.
    /// Returns the updated rows.
    /// </summary>
    public static List<ClaimRecord> MarkClaimsSyncedToErp(IReadOnlyList<(long ClaimId, long? DtlKey)> lineMappings, string pvNo, long docKey,
        DateOnly payoutDate, string paymentMethodGl)
    {
        var pairs = (lineMappings ?? Array.Empty<(long, long?)>())
            .Where(p => p.ClaimId > 0)
            .GroupBy(p => p.ClaimId).Select(g => g.First())
            .ToList();
        if (pairs.Count == 0) return new List<ClaimRecord>();

        var vehicleGl = FetchVehicleGlAccounts();
        var rows = new List<ClaimRecord>();
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            var updated = new List<long>();
            string normPv = RowDelta.Norm(pvNo);
            var payout = ToDbDate(payoutDate);
            string pmGl = Truncate(RowDelta.Norm(paymentMethodGl), 40);
            foreach (var (claimId, dtlKey) in pairs)
            {
                long? id = conn.ExecuteScalar<long?>(@"
UPDATE claims_master SET
    status            = 'Paid',
    pv_no             = @PvNo,
    payout_date       = @PayoutDate,
    payment_method_gl = @PaymentMethodGl,
    erp_source_table  = 'GL_CBDTL',
    erp_dockey        = CASE WHEN @DocKey > 0 THEN @DocKey ELSE erp_dockey END,
    erp_dtlkey        = COALESCE(@DtlKey, erp_dtlkey),
    updated_at        = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE claim_id = @ClaimId
  AND (is_approved = TRUE OR status = 'Approved')
RETURNING claim_id;",
                    new { PvNo = normPv, PayoutDate = payout, PaymentMethodGl = pmGl, DocKey = docKey, DtlKey = dtlKey is > 0 ? dtlKey : null, ClaimId = claimId }, trans);
                if (id is > 0) updated.Add(id.Value);
            }
            long[] updatedIds = updated.ToArray();
            if (updatedIds.Length == 0) return;
            var finalizedRuns = FetchFinalizedPayrollRunIds(conn, trans);
            rows = conn.Query(SqlClaimSelect + " WHERE c.claim_id = ANY(@Ids) ORDER BY c.receipt_date, c.claim_id;", new { Ids = updatedIds }, trans)
                .Select(r => MapClaimRow((object)r, vehicleGl, finalizedRuns))
                .ToList();
            LinkStoredPaymentVouchers(conn, trans);
            AttachFileLinks(conn, trans, rows, updatedIds);
        });

        AppLogger.Info($"[ServerDispatcher] {rows.Count} claim(s) marked Paid via SQL Accounting bridge (PV {pvNo}).");
        return rows;
    }

    /// <summary>
    /// Stamps PV no / payout date on Approved claims without changing status; the live SQL Accounting sync
    /// (<see cref="SyncErpPettyCashClaims"/>) promotes them to Paid once the PV exists in the ERP. Returns the rows updated.
    /// </summary>
    public static int StampClaimsPv(IEnumerable<long> claimIds, string pvNo, DateOnly payoutDate)
    {
        long[] ids = (claimIds ?? Enumerable.Empty<long>()).Where(id => id > 0).Distinct().ToArray();
        if (ids.Length == 0) return 0;

        int updated = 0;
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            updated = conn.Execute(@"
UPDATE claims_master SET
    pv_no       = @PvNo,
    payout_date = @PayoutDate,
    updated_at  = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE claim_id = ANY(@Ids)
  AND (is_approved = TRUE OR status = 'Approved')
  AND status NOT IN ('Paid', 'Rejected');",
                new { PvNo = RowDelta.Norm(pvNo), PayoutDate = ToDbDate(payoutDate), Ids = ids }, trans);
            LinkStoredPaymentVouchers(conn, trans);
        });

        AppLogger.Info($"[ServerDispatcher] {updated} claim(s) stamped with PV {pvNo}.");
        return updated;
    }

    /// <summary>Links Payment Voucher files stored in project_files (linked to a claim's pv_no) into claim_files.</summary>
    private static void LinkStoredPaymentVouchers(IDbConnection conn, IDbTransaction trans)
    {
        string? exists = conn.ExecuteScalar<string>("SELECT to_regclass('project_files')::text;", transaction: trans);
        if (string.IsNullOrEmpty(exists)) return;

        conn.Execute(@"
INSERT INTO claim_files (claim_id, file_id, file_name, doc_type, sort_order)
SELECT c.claim_id, pf.file_id, pf.display_name, 'Payment Voucher', 10
FROM claims_master c
JOIN project_files pf
  ON pf.is_deleted = FALSE
 AND pf.category = 'Payment_Voucher'
 AND pf.linked_entity_type = 'PaymentVoucher'
 AND UPPER(TRIM(COALESCE(pf.linked_entity_id, ''))) = UPPER(TRIM(COALESCE(c.pv_no, '')))
WHERE COALESCE(TRIM(c.pv_no), '') <> ''
ON CONFLICT (claim_id, file_id) DO NOTHING;", transaction: trans);
    }

    // =========================================================================
    // 6b. SQL ACCOUNTING PETTY CASH MIRROR (read-only ERP -> claims_master)
    // =========================================================================
    private const string SqlErpClaimBulkUpsert = @"
INSERT INTO claims_master (
    receipt_date, project_id, staff_id, other_staffs, claim_type_code, vehicle_plate,
    resolved_gl_code, description, vendor_name, receipt_no, amount, tax_code, tax_amount,
    status, pv_no, payout_date, remarks, is_approved, approved_by, approved_date, review_status, submitted_via,
    erp_dockey, erp_dtlkey, erp_project_code, created_at, updated_at)
SELECT
    u.receipt_date, u.project_id, u.staff_id, '', u.claim_type_code, u.vehicle_plate,
    u.resolved_gl_code, u.description, u.vendor_name, u.receipt_no, u.amount, u.tax_code, u.tax_amount,
    'Paid', u.pv_no, u.payout_date, '', TRUE, '', NULL, 'Approved', @ErpSource,
    u.erp_dockey, u.erp_dtlkey, u.erp_project_code, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP
FROM UNNEST(
    @ReceiptDates::date[], @ProjectIds::text[], @StaffIds::bigint[], @ClaimTypeCodes::text[],
    @VehiclePlates::text[], @ResolvedGlCodes::text[], @Descriptions::text[], @VendorNames::text[],
    @ReceiptNos::text[], @Amounts::numeric[], @TaxCodes::text[], @TaxAmounts::numeric[],
    @PvNos::text[], @PayoutDates::date[], @ErpDocKeys::bigint[], @ErpDtlKeys::bigint[],
    @ErpProjectCodes::text[]
) AS u(
    receipt_date, project_id, staff_id, claim_type_code, vehicle_plate, resolved_gl_code,
    description, vendor_name, receipt_no, amount, tax_code, tax_amount,
    pv_no, payout_date, erp_dockey, erp_dtlkey, erp_project_code)
ON CONFLICT (erp_dtlkey) WHERE erp_dtlkey IS NOT NULL DO UPDATE SET
    receipt_date     = EXCLUDED.receipt_date,
    project_id       = CASE WHEN COALESCE(TRIM(claims_master.project_id), '') = '' THEN EXCLUDED.project_id ELSE claims_master.project_id END,
    staff_id         = CASE WHEN claims_master.staff_id <= 0 THEN EXCLUDED.staff_id ELSE claims_master.staff_id END,
    claim_type_code  = EXCLUDED.claim_type_code,
    vehicle_plate    = EXCLUDED.vehicle_plate,
    resolved_gl_code = EXCLUDED.resolved_gl_code,
    description      = EXCLUDED.description,
    vendor_name      = EXCLUDED.vendor_name,
    receipt_no       = EXCLUDED.receipt_no,
    amount           = EXCLUDED.amount,
    tax_code         = EXCLUDED.tax_code,
    tax_amount       = EXCLUDED.tax_amount,
    status           = 'Paid',
    is_approved      = TRUE,
    review_status    = 'Approved',
    pv_no            = EXCLUDED.pv_no,
    payout_date      = EXCLUDED.payout_date,
    erp_dockey       = EXCLUDED.erp_dockey,
    erp_project_code = EXCLUDED.erp_project_code,
    updated_at       = CURRENT_TIMESTAMP
WHERE claims_master.receipt_date     IS DISTINCT FROM EXCLUDED.receipt_date
   OR claims_master.claim_type_code  IS DISTINCT FROM EXCLUDED.claim_type_code
   OR claims_master.vehicle_plate    IS DISTINCT FROM EXCLUDED.vehicle_plate
   OR claims_master.resolved_gl_code IS DISTINCT FROM EXCLUDED.resolved_gl_code
   OR claims_master.description      IS DISTINCT FROM EXCLUDED.description
   OR claims_master.vendor_name      IS DISTINCT FROM EXCLUDED.vendor_name
   OR claims_master.receipt_no       IS DISTINCT FROM EXCLUDED.receipt_no
   OR claims_master.amount           IS DISTINCT FROM EXCLUDED.amount
   OR claims_master.tax_code         IS DISTINCT FROM EXCLUDED.tax_code
   OR claims_master.tax_amount       IS DISTINCT FROM EXCLUDED.tax_amount
   OR claims_master.status           IS DISTINCT FROM 'Paid'
   OR claims_master.is_approved      IS DISTINCT FROM TRUE
   OR claims_master.review_status    IS DISTINCT FROM 'Approved'
   OR claims_master.pv_no           IS DISTINCT FROM EXCLUDED.pv_no
   OR claims_master.payout_date      IS DISTINCT FROM EXCLUDED.payout_date
   OR claims_master.erp_project_code IS DISTINCT FROM EXCLUDED.erp_project_code
   OR (COALESCE(TRIM(claims_master.project_id), '') = '' AND EXCLUDED.project_id <> '')
   OR (claims_master.staff_id <= 0 AND EXCLUDED.staff_id > 0);";

    public static string TryMatchProject(string? text, IReadOnlyList<string> sortedProjectsUpper)
    {
        if (string.IsNullOrWhiteSpace(text) || sortedProjectsUpper == null || sortedProjectsUpper.Count == 0)
            return string.Empty;
        foreach (string p in sortedProjectsUpper)
            if (ContainsProjectCodeToken(text, p)) return p;
        return string.Empty;
    }

    /// <summary>
    /// Zero-allocation whole-token match of a project code. Tolerates optional ' '/'-' where the code
    /// has a separator or at ASCII letter&lt;-&gt;digit transitions; digit-digit/letter-letter runs stay exact.
    /// </summary>
    private static bool IsProjectCodeSeparator(char c) => c is ' ' or '-' or '/' or '.' or '_';

    private static bool ContainsProjectCodeToken(string text, string projectCode)
    {
        char firstChar = '\0';
        int firstIdx = -1;
        for (int k = 0; k < projectCode.Length; k++)
        {
            char c = projectCode[k];
            if (!IsProjectCodeSeparator(c)) { firstChar = c; firstIdx = k; break; }
        }
        if (firstIdx < 0) return false;
        char firstUp = char.ToUpperInvariant(firstChar);

        for (int i = 0; i < text.Length; i++)
        {
            if (i > 0 && char.IsAsciiLetterOrDigit(text[i - 1])) continue;
            if (char.ToUpperInvariant(text[i]) != firstUp) continue;

            int ti = i + 1;
            char prevCodeChar = firstChar;
            bool hadCodeSep = false;
            bool ok = true;
            for (int pi = firstIdx + 1; pi < projectCode.Length; pi++)
            {
                char pChar = projectCode[pi];
                if (IsProjectCodeSeparator(pChar)) { hadCodeSep = true; continue; }

                bool lenient = hadCodeSep ||
                    (char.IsAsciiLetterOrDigit(prevCodeChar) && char.IsAsciiLetterOrDigit(pChar) &&
                     char.IsAsciiLetter(prevCodeChar) != char.IsAsciiLetter(pChar));
                if (lenient)
                    while (ti < text.Length && IsProjectCodeSeparator(text[ti])) ti++;

                if (ti >= text.Length || char.ToUpperInvariant(text[ti]) != char.ToUpperInvariant(pChar))
                { ok = false; break; }
                ti++;
                prevCodeChar = pChar;
                hadCodeSep = false;
            }
            if (ok && (ti >= text.Length || !char.IsAsciiLetterOrDigit(text[ti]))) return true;
        }
        return false;
    }

    // ===========================================================================
    // Claim -> project targeting (general / iJob / MWO / PVT / F-series + vehicle project codes)
    // ===========================================================================

    public sealed record ClaimProjectCandidate(string ProjectId, string ReferenceNo, string SqlAccountProjectCode,
        string VehiclePlate, string ProjectType, DateOnly? StartDate, DateOnly? TargetEndDate, string Status,
        bool IsAuthoritativeVehicleLink);

    public sealed class ClaimProjectMatcher
    {
        public sealed record VehicleProjectEntry(string ProjectId, string Kind, DateOnly? StartDate, DateOnly? EndDate,
            bool IsAuthoritativeVehicleLink, bool IsActive);

        public static ClaimProjectMatcher Empty { get; } = new(Array.Empty<ClaimProjectCandidate>());

        private static readonly System.Text.RegularExpressions.Regex DocTokenRegex =
            new(@"SA-\d{5,}|\b\d{6,10}\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.Compiled);

        public IReadOnlyList<string> SortedProjectsUpper { get; }
        public IReadOnlyList<(string RefNorm, string ProjectId)> ReferenceNoEntries { get; }
        public IReadOnlyDictionary<string, string> UniqueSqlAccountProjectMap { get; }
        public IReadOnlyDictionary<string, List<VehicleProjectEntry>> VehicleProjectsByPlate { get; }
        public IReadOnlyList<string> KnownVehiclePlates { get; }
        private readonly HashSet<string> _ambiguousSqlCodes = new(StringComparer.OrdinalIgnoreCase);

        public ClaimProjectMatcher(IEnumerable<ClaimProjectCandidate> candidates)
        {
            var list = (candidates ?? Array.Empty<ClaimProjectCandidate>())
                .Where(c => !string.IsNullOrWhiteSpace(c.ProjectId)).ToList();

            SortedProjectsUpper = list.Select(c => c.ProjectId.Trim().ToUpperInvariant())
                .Distinct().OrderByDescending(p => p.Length).ThenBy(p => p, StringComparer.Ordinal).ToList();

            // Reference numbers: unique across projects only.
            var refOwners = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            void AddRef(string r, string pid)
            {
                if (!refOwners.TryGetValue(r, out var set)) refOwners[r] = set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                set.Add(pid);
            }
            foreach (var c in list)
            {
                string r = (c.ReferenceNo ?? string.Empty).Trim().ToUpperInvariant();
                string pid = c.ProjectId.Trim().ToUpperInvariant();
                if (r.Length >= 5) AddRef(r, pid);
                string t = r.TrimStart('0');
                if (t.Length >= 6 && t != r) AddRef(t, pid);
            }
            ReferenceNoEntries = refOwners.Where(kv => kv.Value.Count == 1)
                .Select(kv => (kv.Key, kv.Value.First()))
                .OrderByDescending(e => e.Key.Length).ThenBy(e => e.Key, StringComparer.Ordinal).ToList();

            // SQL Account project code -> project (only when exactly one project owns the code and it is non-vehicle).
            var bySql = list.Select(c => (Code: (c.SqlAccountProjectCode ?? string.Empty).Trim().ToUpperInvariant(), C: c))
                .Where(x => x.Code.Length > 0 && x.Code != "----")
                .GroupBy(x => x.Code, StringComparer.OrdinalIgnoreCase);
            var uniq = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var g in bySql)
            {
                var ids = g.Select(x => x.C.ProjectId.Trim().ToUpperInvariant()).Distinct().ToList();
                if (ids.Count > 1) { _ambiguousSqlCodes.Add(g.Key); continue; }
                if (string.IsNullOrWhiteSpace(g.First().C.VehiclePlate)) uniq[g.Key] = ids[0];
            }
            UniqueSqlAccountProjectMap = uniq;

            var veh = new Dictionary<string, List<VehicleProjectEntry>>(StringComparer.OrdinalIgnoreCase);
            foreach (var c in list)
            {
                if (string.IsNullOrWhiteSpace(c.VehiclePlate)) continue;
                if ((c.Status ?? string.Empty).Equals("Cancelled", StringComparison.OrdinalIgnoreCase)) continue;
                string plate = VehicleGlAccountRecord.NormalizePlateKey(c.VehiclePlate);
                if (plate.Length == 0) continue;
                string pid = c.ProjectId.Trim().ToUpperInvariant();
                if (!veh.TryGetValue(plate, out var l)) veh[plate] = l = new List<VehicleProjectEntry>();
                l.Add(new VehicleProjectEntry(pid, DeriveKind(pid, c.ProjectType), c.StartDate, c.TargetEndDate ?? c.StartDate,
                    c.IsAuthoritativeVehicleLink, (c.Status ?? string.Empty).Equals("Active", StringComparison.OrdinalIgnoreCase)));
            }
            VehicleProjectsByPlate = veh;
            KnownVehiclePlates = veh.Keys.OrderByDescending(k => k.Length).ThenBy(k => k, StringComparer.Ordinal).ToList();

            var ij = new Dictionary<string, List<IJobDateEntry>>(StringComparer.OrdinalIgnoreCase);
            foreach (var c in list)
            {
                if (!c.ProjectId.Trim().StartsWith("IJOB-", StringComparison.OrdinalIgnoreCase)) continue;
                if ((c.Status ?? string.Empty).Equals("Cancelled", StringComparison.OrdinalIgnoreCase)) continue;
                if (!c.StartDate.HasValue) continue;
                string sk = (c.SqlAccountProjectCode ?? string.Empty).Trim().ToUpperInvariant();
                if (sk.Length == 0 || sk == "----") continue;
                var sd = c.StartDate.Value;
                var ed = c.TargetEndDate.HasValue && c.TargetEndDate.Value >= sd ? c.TargetEndDate.Value : sd;
                if (!ij.TryGetValue(sk, out var il)) ij[sk] = il = new List<IJobDateEntry>();
                il.Add(new IJobDateEntry(c.ProjectId.Trim().ToUpperInvariant(), sd, ed));
            }
            _ijobsBySqlCode = ij;
        }

        private sealed record IJobDateEntry(string ProjectId, DateOnly StartDate, DateOnly EndDate);

        private readonly IReadOnlyDictionary<string, List<IJobDateEntry>> _ijobsBySqlCode;

        private static readonly System.Text.RegularExpressions.Regex ExplicitDescDateRegex =
            new(@"\b(\d{2})[./](\d{2})[./](20\d{2})\b", System.Text.RegularExpressions.RegexOptions.Compiled);

        private static DateOnly? TryParseDateFromDescription(string? description)
        {
            if (string.IsNullOrWhiteSpace(description)) return null;
            foreach (System.Text.RegularExpressions.Match m in ExplicitDescDateRegex.Matches(description))
            {
                int d = int.Parse(m.Groups[1].Value), mo = int.Parse(m.Groups[2].Value), y = int.Parse(m.Groups[3].Value);
                if (mo is < 1 or > 12 || d < 1 || d > DateTime.DaysInMonth(y, mo)) continue;
                return new DateOnly(y, mo, d);
            }
            return null;
        }

        private static string DeriveKind(string projectIdUpper, string? projectType)
        {
            foreach (var k in new[] { "RTX", "INS", "ISP", "PRM", "SVC", "MNT", "CLM" })
                if (projectIdUpper.Contains("-" + k + "-", StringComparison.Ordinal)) return k;
            return (projectType ?? string.Empty).Trim().ToLowerInvariant() switch
            {
                "vehicle_inspection" => "ISP",
                "vehicle_service" => "SVC",
                "vehicle_maintenance" => "MNT",
                _ => string.Empty
            };
        }

        private static bool Has(string up, params string[] needles)
        {
            foreach (var n in needles) if (up.Contains(n, StringComparison.Ordinal)) return true;
            return false;
        }

        private static string InferClaimKind(string? description, string? claimTypeCode)
        {
            string up = (description ?? string.Empty).ToUpperInvariant();
            if (Has(up, "ROADTAX", "ROAD TAX", "R/TAX", "LESEN KENDERAAN") || ContainsProjectCodeToken(up, "LKM")) return "RTX";
            if (Has(up, "INSUR", "TAKAFUL", "MOTOR POLICY", "COVER NOTE")) return "INS";
            if (Has(up, "PUSPAKOM", "INSPECT", "BERKALA", "PEMERIKSAAN")) return "ISP";
            if (Has(up, "PERMIT", "APAD", "SPAD", "LPKP")) return "PRM";
            if (Has(up, "ACCIDENT", "INSURANCE CLAIM")) return "CLM";
            if (Has(up, "SERVIS", "ENGINE OIL", "OIL FILTER", "MINYAK HITAM") ||
                (up.Contains("SERVICE", StringComparison.Ordinal) && !up.Contains("SERVICE CHARGE", StringComparison.Ordinal) && !up.Contains("CALIBRATION", StringComparison.Ordinal)))
                return "SVC";
            return "MNT"; // 906-000 or default fallback for vehicle-linked claims
        }

        private static bool KindCompatible(string claimKind, string candKind) => claimKind switch
        {
            "SVC" or "MNT" => candKind is "SVC" or "MNT",
            _ => candKind == claimKind
        };

        private static int DiffDays(DateOnly d, DateOnly? start, DateOnly? end)
        {
            if (!start.HasValue) return int.MaxValue;
            var s = start.Value; var e = end ?? s;
            if (e < s) e = s;
            if (d >= s && d <= e) return 0;
            return Math.Min(Math.Abs(d.DayNumber - s.DayNumber), Math.Abs(d.DayNumber - e.DayNumber));
        }

        public (string ProjectId, string MatchedVehiclePlate) Match(string? description, string? receiptNo = null,
            string? erpProjectCode = null, string? vehiclePlate = null, string? claimTypeCode = null, DateOnly? receiptDate = null,
            string? docRef1 = null)
        {
            // 1. Direct project code token.
            string hit = TryMatchProject(description, SortedProjectsUpper);
            if (hit.Length == 0) hit = TryMatchProject(receiptNo, SortedProjectsUpper);
            if (hit.Length == 0) hit = TryMatchProject(docRef1, SortedProjectsUpper);
            if (hit.Length > 0) return (hit, string.Empty);

            // 2. IJOB prefix fallback.
            string desc = description ?? string.Empty;
            string docNo = (receiptNo ?? string.Empty).Trim();
            bool ijob = (erpProjectCode?.Contains("IJOB", StringComparison.OrdinalIgnoreCase) ?? false)
                || desc.Contains("IJOB", StringComparison.OrdinalIgnoreCase)
                || desc.Contains("CLAIM NO", StringComparison.OrdinalIgnoreCase);
            if (ijob)
            {
                // Matches legacy IJOB-<code> and IJOB-<COMPANYTAG>-<code>.
                string SuffixMatch(string tok) => tok.Length == 0 ? string.Empty
                    : SortedProjectsUpper.FirstOrDefault(p => p.StartsWith("IJOB-", StringComparison.Ordinal)
                        && p.EndsWith("-" + tok, StringComparison.Ordinal)) ?? string.Empty;
                if (docNo.Any(char.IsDigit))
                {
                    hit = TryMatchProject("IJOB-" + docNo.TrimStart('0') + " IJOB-" + docNo, SortedProjectsUpper);
                    if (hit.Length == 0) hit = SuffixMatch(docNo.TrimStart('0'));
                    if (hit.Length == 0) hit = SuffixMatch(docNo);
                    if (hit.Length > 0) return (hit, string.Empty);
                }
                string ref1 = (docRef1 ?? string.Empty).Trim();
                if (ref1.Any(char.IsDigit))
                {
                    hit = TryMatchProject("IJOB-" + ref1.TrimStart('0') + " IJOB-" + ref1, SortedProjectsUpper);
                    if (hit.Length == 0) hit = SuffixMatch(ref1.TrimStart('0'));
                    if (hit.Length == 0) hit = SuffixMatch(ref1);
                    if (hit.Length > 0) return (hit, string.Empty);
                }
                foreach (System.Text.RegularExpressions.Match m in DocTokenRegex.Matches(desc))
                {
                    foreach (string tok in new[] { m.Value, m.Value.TrimStart('0') }.Where(t => t.Length > 0).Distinct())
                    {
                        hit = TryMatchProject("IJOB-" + tok, SortedProjectsUpper);
                        if (hit.Length == 0) hit = SuffixMatch(tok);
                        if (hit.Length > 0) return (hit, string.Empty);
                    }
                }
            }

            // 3. Reference number.
            foreach (string? text in new[] { description, receiptNo, docRef1 })
            {
                if (string.IsNullOrWhiteSpace(text)) continue;
                foreach (var (refNorm, pid) in ReferenceNoEntries)
                {
                    if (refNorm.All(char.IsAsciiDigit) && refNorm.Length < 6) continue;
                    if (ContainsProjectCodeToken(text, refNorm)) return (pid, string.Empty);
                }
            }

            // 4. Vehicle project code.
            string plateNorm = VehicleGlAccountRecord.NormalizePlateKey(vehiclePlate);
            if (plateNorm.Length == 0 && !string.IsNullOrWhiteSpace(description))
            {
                foreach (string plate in KnownVehiclePlates)
                    if (ContainsProjectCodeToken(description, plate)) { plateNorm = plate; break; }
            }
            if (plateNorm.Length > 0 && receiptDate.HasValue && VehicleProjectsByPlate.TryGetValue(plateNorm, out var cands))
            {
                string claimKind = InferClaimKind(description, claimTypeCode);
                var best = cands
                    .Where(c => KindCompatible(claimKind, c.Kind))
                    .Select(c => (C: c, Diff: DiffDays(receiptDate.Value, c.StartDate, c.EndDate)))
                    .Where(x => x.C.StartDate.HasValue && x.Diff <= 30)
                    .OrderByDescending(x => x.C.Kind == claimKind)
                    .ThenBy(x => x.Diff)
                    .ThenByDescending(x => x.C.IsAuthoritativeVehicleLink)
                    .ThenByDescending(x => x.C.IsActive)
                    .ThenByDescending(x => !x.C.ProjectId.StartsWith("VEH-", StringComparison.OrdinalIgnoreCase))
                    .ThenBy(x => x.C.ProjectId, StringComparer.Ordinal)
                    .Select(x => x.C).FirstOrDefault();
                if (best != null) return (best.ProjectId, plateNorm);
            }

            // 5. Unique 1-to-1 SQL Account project code fallback.
            if (!string.IsNullOrWhiteSpace(erpProjectCode))
            {
                string code = erpProjectCode.Trim().ToUpperInvariant();
                if (UniqueSqlAccountProjectMap.TryGetValue(code, out var pid)) return (pid, string.Empty);
                if (code != "----" && !_ambiguousSqlCodes.Contains(code))
                {
                    hit = TryMatchProject(code, SortedProjectsUpper);
                    if (hit.Length > 0) return (hit, string.Empty);
                }
            }

            // 6. iJob-by-date targeting: closest IJOB-* project under the same SQL Account project code (<= 3 days).
            if (!string.IsNullOrWhiteSpace(erpProjectCode))
            {
                string sqlKey = erpProjectCode.Trim().ToUpperInvariant();
                if (sqlKey.Contains("IJOB", StringComparison.Ordinal) && _ijobsBySqlCode.TryGetValue(sqlKey, out var ijobs))
                {
                    DateOnly? targetDate = TryParseDateFromDescription(description) ?? receiptDate;
                    if (targetDate.HasValue)
                    {
                        var bestIjob = ijobs
                            .Select(c => (C: c, Diff: DiffDays(targetDate.Value, c.StartDate, c.EndDate)))
                            .Where(x => x.Diff <= 3)
                            .OrderBy(x => x.Diff)
                            .ThenByDescending(x => x.C.StartDate == targetDate.Value)
                            .ThenBy(x => x.C.ProjectId, StringComparer.Ordinal)
                            .Select(x => x.C).FirstOrDefault();
                        if (bestIjob != null) return (bestIjob.ProjectId, string.Empty);
                    }
                }
            }
            return (string.Empty, string.Empty);
        }
    }

    private static ClaimProjectMatcher LoadClaimProjectMatcher(IDbConnection conn, IDbTransaction trans)
    {
        var linked = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string table in new[] { "vehicle_road_taxes", "vehicle_inspections", "vehicle_insurances", "vehicle_permits",
                     "vehicle_maintenance", "vehicle_services", "vehicle_insurance_claims" })
        {
            bool useSp = trans != null;
            try
            {
                if (useSp) conn.Execute("SAVEPOINT sp_claim_linked_codes;", transaction: trans);
                bool exists = conn.ExecuteScalar<bool>("SELECT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = @T AND column_name = 'project_code');", new { T = table }, trans);
                if (!exists)
                {
                    if (useSp) conn.Execute("RELEASE SAVEPOINT sp_claim_linked_codes;", transaction: trans);
                    continue;
                }
                foreach (string code in conn.Query<string>($"SELECT DISTINCT TRIM(project_code) FROM {table} WHERE COALESCE(TRIM(project_code), '') <> '';", transaction: trans))
                    linked.Add(code.ToUpperInvariant());
                if (useSp) conn.Execute("RELEASE SAVEPOINT sp_claim_linked_codes;", transaction: trans);
            }
            catch (Exception ex)
            {
                if (useSp) { try { conn.Execute("ROLLBACK TO SAVEPOINT sp_claim_linked_codes;", transaction: trans); } catch { } }
                AppLogger.Info($"[ServerDispatcher] Claim project matcher: skipped {table} linked codes ({ex.Message}).");
            }
        }

        var candidates = conn.Query(@"
SELECT project_id, COALESCE(reference_no, '') AS reference_no, COALESCE(sql_account_project_code, '') AS sql_code,
       COALESCE(vehicle_plate, '') AS plate, COALESCE(project_type, '') AS project_type,
       start_date, target_end_date, COALESCE(status, '') AS status
FROM project_master;", transaction: trans)
            .Select(r =>
            {
                string pid = ((string)r.project_id).Trim();
                return new ClaimProjectCandidate(pid, (string)r.reference_no, (string)r.sql_code, (string)r.plate, (string)r.project_type,
                    ServerSyncHelper.ValidDate((object?)r.start_date),
                    ServerSyncHelper.ValidDate((object?)r.target_end_date),
                    (string)r.status, linked.Contains(pid));
            }).ToList();
        return new ClaimProjectMatcher(candidates);
    }

    /// <summary>
    /// Mirrors SQL Accounting petty cash PV lines into <c>claims_master</c> (idempotent by <c>erp_dtlkey</c>), promotes
    /// Approved SKSB_App claims whose PV is now confirmed in the ERP to Paid, and rejects mirrored rows whose PV line
    /// disappeared (cancelled / deleted). PVs owned by SKSB_App claims are never duplicated.
    /// </summary>
    public static (int Upserted, int AutoPaid) SyncErpPettyCashClaims(
        AccountingPettyCashSyncSnapshot snapshot,
        IReadOnlyList<(long StaffId, string ShortName, string FullName)> staffList,
        IReadOnlyCollection<string> projectIds)
    {
        var sortedProjects = (projectIds ?? Array.Empty<string>())
            .Select(p => (p ?? string.Empty).Trim().ToUpperInvariant())
            .Where(p => p.Length > 0)
            .Distinct()
            .OrderByDescending(p => p.Length)
            .ToList();

        var staffMatcher = StaffLookupHelper.BuildFullNameTextMatcher(
            (staffList ?? Array.Empty<(long, string, string)>()).Select(s => (s.StaffId, s.FullName ?? string.Empty)));

        int upserted = 0, autoPaid = 0;
        string erpSource = ClaimSources.SqlAccounting;

        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            var projectMatcher = LoadClaimProjectMatcher(conn, trans);

            if (snapshot.ActivePvNos.Count > 0)
            {
                autoPaid = conn.Execute(@"
UPDATE claims_master
SET status = 'Paid',
    updated_at = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE submitted_via <> @ErpSource
  AND (is_approved = TRUE OR status = 'Approved')
  AND status NOT IN ('Paid', 'Rejected')
  AND COALESCE(TRIM(pv_no), '') <> ''
  AND UPPER(TRIM(pv_no)) = ANY(@ActivePvNos);",
                    new { ErpSource = erpSource, ActivePvNos = snapshot.ActivePvNos.Select(p => p.Trim().ToUpperInvariant()).ToArray() }, trans);
            }

            var appOwnedPvNos = new HashSet<string>(
                conn.Query<string>(@"
SELECT DISTINCT UPPER(TRIM(pv_no)) FROM claims_master
WHERE submitted_via <> @ErpSource AND erp_dtlkey IS NULL AND COALESCE(TRIM(pv_no), '') <> '';",
                    new { ErpSource = erpSource }, trans),
                StringComparer.OrdinalIgnoreCase);

            var vehicleByGl = conn.Query<(string GlCode, string ParentGlCode, string VehiclePlateNorm)>(@"
SELECT gl_code AS GlCode, parent_gl_code AS ParentGlCode, vehicle_plate_norm AS VehiclePlateNorm
FROM lookup_sql_vehicle_gl_accounts;", transaction: trans)
                .GroupBy(v => v.GlCode.Trim(), StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => (Parent: g.First().ParentGlCode.Trim(), Plate: g.First().VehiclePlateNorm), StringComparer.OrdinalIgnoreCase);

            var seenKeys = new HashSet<long>();
            var receiptDates = new List<DateTime>();
            var projectIdsArr = new List<string>();
            var staffIdsArr = new List<long>();
            var claimTypeCodes = new List<string>();
            var vehiclePlates = new List<string>();
            var resolvedGlCodes = new List<string>();
            var descriptions = new List<string>();
            var vendorNames = new List<string>();
            var receiptNos = new List<string>();
            var amounts = new List<decimal>();
            var taxCodes = new List<string>();
            var taxAmounts = new List<decimal>();
            var pvNos = new List<string>();
            var payoutDates = new List<DateTime>();
            var erpDocKeys = new List<long>();
            var erpDtlKeys = new List<long>();
            var erpProjectCodes = new List<string>();

            foreach (var line in snapshot.PettyCashLines)
            {
                if (appOwnedPvNos.Contains(line.DocNo.Trim())) continue;
                if (!seenKeys.Add(line.DtlKey)) continue;

                string gl = line.GlCode.Trim();
                string claimTypeCode = gl, vehiclePlate = string.Empty;
                if (vehicleByGl.TryGetValue(gl, out var veh))
                {
                    claimTypeCode = veh.Parent;
                    vehiclePlate = veh.Plate;
                }

                var pcReceiptDate = line.GstDocDate ?? line.DocDate;
                receiptDates.Add(ToDbDate(pcReceiptDate));
                var (pcProj, pcPlate) = projectMatcher.Match(line.Description, line.GstDocNo, line.ProjectCode, vehiclePlate, claimTypeCode, pcReceiptDate);
                if (vehiclePlate.Length == 0 && pcPlate.Length > 0) vehiclePlate = pcPlate;
                projectIdsArr.Add(pcProj);
                staffIdsArr.Add(staffMatcher.MatchInText(line.Description));
                claimTypeCodes.Add(claimTypeCode);
                vehiclePlates.Add(vehiclePlate);
                resolvedGlCodes.Add(gl);
                descriptions.Add(line.Description ?? string.Empty);
                vendorNames.Add(Truncate(line.CompanyName, 256));
                receiptNos.Add(Truncate(line.GstDocNo, 80));
                amounts.Add(decimal.Round(line.Amount, 2));
                taxCodes.Add(Truncate(line.TaxCode, 16));
                taxAmounts.Add(decimal.Round(line.TaxAmount, 2));
                pvNos.Add(Truncate(line.DocNo, 80));
                payoutDates.Add(ToDbDate(line.DocDate));
                erpDocKeys.Add(line.DocKey);
                erpDtlKeys.Add(line.DtlKey);
                erpProjectCodes.Add(Truncate(line.ProjectCode, 40));
            }

            if (erpDtlKeys.Count > 0)
            {
                upserted = conn.Execute(SqlErpClaimBulkUpsert, new
                {
                    ErpSource = erpSource,
                    ReceiptDates = receiptDates.ToArray(),
                    ProjectIds = projectIdsArr.ToArray(),
                    StaffIds = staffIdsArr.ToArray(),
                    ClaimTypeCodes = claimTypeCodes.ToArray(),
                    VehiclePlates = vehiclePlates.ToArray(),
                    ResolvedGlCodes = resolvedGlCodes.ToArray(),
                    Descriptions = descriptions.ToArray(),
                    VendorNames = vendorNames.ToArray(),
                    ReceiptNos = receiptNos.ToArray(),
                    Amounts = amounts.ToArray(),
                    TaxCodes = taxCodes.ToArray(),
                    TaxAmounts = taxAmounts.ToArray(),
                    PvNos = pvNos.ToArray(),
                    PayoutDates = payoutDates.ToArray(),
                    ErpDocKeys = erpDocKeys.ToArray(),
                    ErpDtlKeys = erpDtlKeys.ToArray(),
                    ErpProjectCodes = erpProjectCodes.ToArray()
                }, trans);
            }

            if (snapshot.PettyCashLines.Count > 0)
            {
                long[] allKeys = snapshot.PettyCashLines.Select(l => l.DtlKey).Distinct().ToArray();
                conn.Execute(@"
UPDATE claims_master
SET status = 'Rejected',
    updated_at = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE submitted_via = @ErpSource
  AND erp_dtlkey IS NOT NULL
  AND status <> 'Rejected'
  AND NOT (erp_dtlkey = ANY(@Keys));",
                    new { ErpSource = erpSource, Keys = allKeys }, trans);
            }

            LinkStoredPaymentVouchers(conn, trans);
        });

        AppLogger.Info($"[ServerDispatcher] SQL Accounting petty cash sync: {upserted} upserted, {autoPaid} app claim(s) auto-marked Paid.");
        return (upserted, autoPaid);
    }

    // =========================================================================
    // 6c. SQL ACCOUNTING MONEY FLOW MIRROR (cash book + open AP/AR invoices -> claims_master)
    // =========================================================================
    private const string SqlErpCashBookBulkUpsert = @"
INSERT INTO claims_master (
    receipt_date, project_id, staff_id, other_staffs, claim_type_code, vehicle_plate,
    resolved_gl_code, description, vendor_name, receipt_no, amount, tax_code, tax_amount,
    status, pv_no, payout_date, remarks, is_approved, approved_by, approved_date, review_status, submitted_via,
    erp_dockey, erp_dtlkey, erp_project_code, direction, flow_type, erp_source_table, company_code, payment_method_gl,
    created_at, updated_at)
SELECT
    u.receipt_date, u.project_id, u.staff_id, '', u.claim_type_code, u.vehicle_plate,
    u.resolved_gl_code, u.description, u.vendor_name, u.receipt_no, u.amount, u.tax_code, u.tax_amount,
    'Paid', u.pv_no, u.payout_date, '', TRUE, '', NULL, 'Approved', @ErpSource,
    u.erp_dockey, u.erp_dtlkey, u.erp_project_code, u.direction, u.flow_type, 'GL_CBDTL', '', u.payment_method_gl,
    CURRENT_TIMESTAMP, CURRENT_TIMESTAMP
FROM UNNEST(
    @ReceiptDates::date[], @ProjectIds::text[], @StaffIds::bigint[], @ClaimTypeCodes::text[],
    @VehiclePlates::text[], @ResolvedGlCodes::text[], @Descriptions::text[], @VendorNames::text[],
    @ReceiptNos::text[], @Amounts::numeric[], @TaxCodes::text[], @TaxAmounts::numeric[],
    @PvNos::text[], @PayoutDates::date[], @ErpDocKeys::bigint[], @ErpDtlKeys::bigint[],
    @ErpProjectCodes::text[], @Directions::text[], @FlowTypes::text[], @PaymentMethodGls::text[]
) AS u(
    receipt_date, project_id, staff_id, claim_type_code, vehicle_plate, resolved_gl_code,
    description, vendor_name, receipt_no, amount, tax_code, tax_amount,
    pv_no, payout_date, erp_dockey, erp_dtlkey, erp_project_code, direction, flow_type, payment_method_gl)
ON CONFLICT (erp_dtlkey) WHERE erp_dtlkey IS NOT NULL DO UPDATE SET
    receipt_date     = EXCLUDED.receipt_date,
    project_id       = CASE WHEN COALESCE(TRIM(claims_master.project_id), '') = '' THEN EXCLUDED.project_id ELSE claims_master.project_id END,
    staff_id         = CASE WHEN claims_master.staff_id <= 0 THEN EXCLUDED.staff_id ELSE claims_master.staff_id END,
    claim_type_code  = EXCLUDED.claim_type_code,
    vehicle_plate    = EXCLUDED.vehicle_plate,
    resolved_gl_code = EXCLUDED.resolved_gl_code,
    description      = EXCLUDED.description,
    vendor_name      = EXCLUDED.vendor_name,
    receipt_no       = EXCLUDED.receipt_no,
    amount           = EXCLUDED.amount,
    tax_code         = EXCLUDED.tax_code,
    tax_amount       = EXCLUDED.tax_amount,
    status           = 'Paid',
    is_approved      = TRUE,
    review_status    = 'Approved',
    pv_no            = EXCLUDED.pv_no,
    payout_date      = EXCLUDED.payout_date,
    erp_dockey       = EXCLUDED.erp_dockey,
    erp_project_code = EXCLUDED.erp_project_code,
    direction        = EXCLUDED.direction,
    flow_type        = EXCLUDED.flow_type,
    erp_source_table = 'GL_CBDTL',
    payment_method_gl = EXCLUDED.payment_method_gl,
    updated_at       = CURRENT_TIMESTAMP
WHERE claims_master.receipt_date     IS DISTINCT FROM EXCLUDED.receipt_date
   OR claims_master.claim_type_code  IS DISTINCT FROM EXCLUDED.claim_type_code
   OR claims_master.vehicle_plate    IS DISTINCT FROM EXCLUDED.vehicle_plate
   OR claims_master.resolved_gl_code IS DISTINCT FROM EXCLUDED.resolved_gl_code
   OR claims_master.description      IS DISTINCT FROM EXCLUDED.description
   OR claims_master.vendor_name      IS DISTINCT FROM EXCLUDED.vendor_name
   OR claims_master.receipt_no       IS DISTINCT FROM EXCLUDED.receipt_no
   OR claims_master.amount           IS DISTINCT FROM EXCLUDED.amount
   OR claims_master.tax_code         IS DISTINCT FROM EXCLUDED.tax_code
   OR claims_master.tax_amount       IS DISTINCT FROM EXCLUDED.tax_amount
   OR claims_master.status           IS DISTINCT FROM 'Paid'
   OR claims_master.is_approved      IS DISTINCT FROM TRUE
   OR claims_master.review_status    IS DISTINCT FROM 'Approved'
   OR claims_master.pv_no           IS DISTINCT FROM EXCLUDED.pv_no
   OR claims_master.payout_date      IS DISTINCT FROM EXCLUDED.payout_date
   OR claims_master.erp_project_code IS DISTINCT FROM EXCLUDED.erp_project_code
   OR claims_master.direction        IS DISTINCT FROM EXCLUDED.direction
   OR claims_master.flow_type        IS DISTINCT FROM EXCLUDED.flow_type
   OR claims_master.erp_source_table IS DISTINCT FROM 'GL_CBDTL'
   OR claims_master.payment_method_gl IS DISTINCT FROM EXCLUDED.payment_method_gl
   OR (COALESCE(TRIM(claims_master.project_id), '') = '' AND EXCLUDED.project_id <> '')
   OR (claims_master.staff_id <= 0 AND EXCLUDED.staff_id > 0);";

    /// <summary>
    /// Open invoice upsert (AP_PI / AR_IV). On conflict the user's status, remarks and project_id are preserved;
    /// SQL Accounting rows are auto-approved (is_approved = TRUE) unless Rejected; only a previously Settled row is reopened with the insert status.
    /// </summary>
    private const string SqlErpInvoiceBulkUpsert = @"
INSERT INTO claims_master (
    receipt_date, due_date, project_id, staff_id, other_staffs, claim_type_code, vehicle_plate,
    resolved_gl_code, description, vendor_name, receipt_no, amount, tax_code, tax_amount,
    status, pv_no, payout_date, remarks, is_approved, approved_by, approved_date, review_status, submitted_via,
    erp_dockey, erp_dtlkey, erp_project_code, direction, flow_type, erp_source_table, company_code,
    created_at, updated_at)
SELECT
    u.receipt_date, u.due_date, u.project_id, 0, '', u.claim_type_code, u.vehicle_plate,
    u.resolved_gl_code, u.description, u.vendor_name, u.receipt_no, u.amount, '', 0,
    @InsertStatus, '', NULL, '', TRUE, '', NULL, 'Approved', @ErpSource,
    u.erp_dockey, NULL, u.erp_project_code, @Direction, @FlowType, @SourceTable, u.company_code,
    CURRENT_TIMESTAMP, CURRENT_TIMESTAMP
FROM UNNEST(
    @ReceiptDates::date[], @DueDates::date[], @ProjectIds::text[], @Descriptions::text[], @VendorNames::text[],
    @ReceiptNos::text[], @Amounts::numeric[], @ErpDocKeys::bigint[], @ErpProjectCodes::text[], @CompanyCodes::text[],
    @ClaimTypeCodes::text[], @VehiclePlates::text[], @ResolvedGlCodes::text[]
) AS u(
    receipt_date, due_date, project_id, description, vendor_name,
    receipt_no, amount, erp_dockey, erp_project_code, company_code,
    claim_type_code, vehicle_plate, resolved_gl_code)
ON CONFLICT (erp_source_table, erp_dockey) WHERE erp_source_table IN ('AP_PI', 'AR_IV') AND erp_dockey IS NOT NULL DO UPDATE SET
    claim_type_code  = EXCLUDED.claim_type_code,
    vehicle_plate    = EXCLUDED.vehicle_plate,
    resolved_gl_code = EXCLUDED.resolved_gl_code,
    receipt_date     = EXCLUDED.receipt_date,
    due_date         = EXCLUDED.due_date,
    description      = EXCLUDED.description,
    vendor_name      = EXCLUDED.vendor_name,
    company_code     = EXCLUDED.company_code,
    receipt_no       = EXCLUDED.receipt_no,
    amount           = EXCLUDED.amount,
    erp_project_code = EXCLUDED.erp_project_code,
    project_id       = CASE WHEN COALESCE(TRIM(claims_master.project_id), '') = '' THEN EXCLUDED.project_id ELSE claims_master.project_id END,
    status           = CASE WHEN claims_master.status = 'Settled' THEN EXCLUDED.status ELSE claims_master.status END,
    is_approved      = CASE WHEN claims_master.status = 'Rejected' OR claims_master.review_status = 'Rejected' THEN claims_master.is_approved ELSE TRUE END,
    review_status    = CASE WHEN claims_master.status = 'Rejected' OR claims_master.review_status = 'Rejected' THEN claims_master.review_status ELSE 'Approved' END,
    updated_at       = CURRENT_TIMESTAMP
WHERE claims_master.receipt_date     IS DISTINCT FROM EXCLUDED.receipt_date
   OR (COALESCE(TRIM(claims_master.project_id), '') = '' AND EXCLUDED.project_id <> '')
   OR claims_master.due_date         IS DISTINCT FROM EXCLUDED.due_date
   OR claims_master.description      IS DISTINCT FROM EXCLUDED.description
   OR claims_master.vendor_name      IS DISTINCT FROM EXCLUDED.vendor_name
   OR claims_master.company_code     IS DISTINCT FROM EXCLUDED.company_code
   OR claims_master.receipt_no       IS DISTINCT FROM EXCLUDED.receipt_no
   OR claims_master.amount           IS DISTINCT FROM EXCLUDED.amount
   OR claims_master.erp_project_code IS DISTINCT FROM EXCLUDED.erp_project_code
   OR claims_master.claim_type_code  IS DISTINCT FROM EXCLUDED.claim_type_code
   OR claims_master.vehicle_plate    IS DISTINCT FROM EXCLUDED.vehicle_plate
   OR claims_master.resolved_gl_code IS DISTINCT FROM EXCLUDED.resolved_gl_code
   OR (claims_master.status <> 'Rejected' AND claims_master.review_status <> 'Rejected'
       AND (claims_master.is_approved IS DISTINCT FROM TRUE OR claims_master.review_status IS DISTINCT FROM 'Approved'))
   OR claims_master.status           = 'Settled';";

    /// <summary>direction / flow_type of a settled cash book line from its document types and header description.</summary>
    private static (string Direction, string FlowType) ClassifyCashBookLine(AccountingCashBookLine line)
    {
        string docType = (line.DocType ?? string.Empty).Trim().ToUpperInvariant();
        string fromType = (line.FromDocType ?? string.Empty).Trim().ToUpperInvariant();
        if (docType == "OR")
            return fromType == "PM"
                ? (ClaimDirections.In, ClaimFlowTypes.CustomerReceipt)
                : (ClaimDirections.In, ClaimFlowTypes.OtherInflow);
        if (docType == "PV" && (line.HeaderDescription ?? string.Empty).Contains("PETTY", StringComparison.OrdinalIgnoreCase))
            return (ClaimDirections.Out, ClaimFlowTypes.PettyCash);
        if (docType == "PV" && fromType == "SP")
            return (ClaimDirections.Out, ClaimFlowTypes.SupplierPayment);
        return (ClaimDirections.Out, ClaimFlowTypes.DirectExpense);
    }

    /// <summary>
    /// Mirrors the SQL Accounting money flow into <c>claims_master</c>: auto-pays app-owned petty cash claims, upserts
    /// cash book lines (GL_CBDTL, Paid), open supplier (AP_PI) / customer (AR_IV) invoices, settles invoices that
    /// disappeared (carrying claim files over to the settling PV line) and rejects vanished cash book rows.
    /// </summary>
    public static (int Upserted, int AutoPaid, int SettledInvoices) SyncErpMoneyFlowClaims(
        AccountingMoneyFlowSyncSnapshot snapshot,
        IReadOnlyList<(long StaffId, string ShortName, string FullName)> staffList,
        IReadOnlyCollection<string> projectIds)
    {
        var sortedProjects = (projectIds ?? Array.Empty<string>())
            .Select(p => (p ?? string.Empty).Trim().ToUpperInvariant())
            .Where(p => p.Length > 0)
            .Distinct()
            .OrderByDescending(p => p.Length)
            .ToList();

        var staffMatcher = StaffLookupHelper.BuildFullNameTextMatcher(
            (staffList ?? Array.Empty<(long, string, string)>()).Select(s => (s.StaffId, s.FullName ?? string.Empty)));

        int upserted = 0, autoPaid = 0, settled = 0;
        string erpSource = ClaimSources.SqlAccounting;

        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            var projectMatcher = LoadClaimProjectMatcher(conn, trans);

            // ---- Step A: app-owned Approved petty cash claims whose PV now exists in the ERP -> Paid.
            if (snapshot.ActivePvNos.Count > 0)
            {
                autoPaid = conn.Execute(@"
UPDATE claims_master
SET status = 'Paid',
    updated_at = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE (flow_type = 'Petty Cash' OR submitted_via <> @ErpSource)
  AND submitted_via <> @ErpSource
  AND (is_approved = TRUE OR status = 'Approved')
  AND status NOT IN ('Paid', 'Rejected')
  AND COALESCE(TRIM(pv_no), '') <> ''
  AND UPPER(TRIM(pv_no)) = ANY(@ActivePvNos);",
                    new { ErpSource = erpSource, ActivePvNos = snapshot.ActivePvNos.Select(p => p.Trim().ToUpperInvariant()).ToArray() }, trans);
            }

            // Only legacy app-owned rows (no DTLKEY soft-link) block the mirror; soft-linked rows are updated in-place
            // by SqlErpCashBookBulkUpsert (ON CONFLICT (erp_dtlkey)) preserving project/staff/remarks/approval/files.
            var appOwnedPvNos = new HashSet<string>(
                conn.Query<string>(@"
SELECT DISTINCT UPPER(TRIM(pv_no)) FROM claims_master
WHERE submitted_via <> @ErpSource AND erp_dtlkey IS NULL AND COALESCE(TRIM(pv_no), '') <> '';",
                    new { ErpSource = erpSource }, trans),
                StringComparer.OrdinalIgnoreCase);

            var vehicleByGl = conn.Query<(string GlCode, string ParentGlCode, string VehiclePlateNorm)>(@"
SELECT gl_code AS GlCode, parent_gl_code AS ParentGlCode, vehicle_plate_norm AS VehiclePlateNorm
FROM lookup_sql_vehicle_gl_accounts;", transaction: trans)
                .GroupBy(v => v.GlCode.Trim(), StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => (Parent: g.First().ParentGlCode.Trim(), Plate: g.First().VehiclePlateNorm), StringComparer.OrdinalIgnoreCase);

            // ---- Backfill payment_method_gl on app-owned claims from matching cash book lines.
            var pmByDoc = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var pmLine in snapshot.CashBookLines)
            {
                string pmDoc = (pmLine.DocNo ?? string.Empty).Trim().ToUpperInvariant();
                string pmVal = Truncate((pmLine.PaymentMethod ?? string.Empty).Trim(), 40);
                if (pmDoc.Length == 0 || pmVal.Length == 0) continue;
                pmByDoc.TryAdd(pmDoc, pmVal);
            }
            if (pmByDoc.Count > 0)
            {
                conn.Execute(@"
UPDATE claims_master c
SET payment_method_gl = u.payment_method_gl,
    updated_at = GREATEST(CURRENT_TIMESTAMP, c.updated_at + INTERVAL '1 millisecond')
FROM UNNEST(@PvNos::text[], @PaymentMethodGls::text[]) AS u(pv_no, payment_method_gl)
WHERE c.submitted_via <> @ErpSource
  AND COALESCE(TRIM(c.payment_method_gl), '') = ''
  AND UPPER(TRIM(c.pv_no)) = u.pv_no;",
                    new { ErpSource = erpSource, PvNos = pmByDoc.Keys.ToArray(), PaymentMethodGls = pmByDoc.Values.ToArray() }, trans);
            }

            // ---- Step B: settled cash book lines (GL_CBDTL).
            var seenKeys = new HashSet<long>();
            var receiptDates = new List<DateTime>();
            var projectIdsArr = new List<string>();
            var staffIdsArr = new List<long>();
            var claimTypeCodes = new List<string>();
            var vehiclePlates = new List<string>();
            var resolvedGlCodes = new List<string>();
            var descriptions = new List<string>();
            var vendorNames = new List<string>();
            var receiptNos = new List<string>();
            var amounts = new List<decimal>();
            var taxCodes = new List<string>();
            var taxAmounts = new List<decimal>();
            var pvNos = new List<string>();
            var payoutDates = new List<DateTime>();
            var erpDocKeys = new List<long>();
            var erpDtlKeys = new List<long>();
            var erpProjectCodes = new List<string>();
            var directions = new List<string>();
            var flowTypes = new List<string>();
            var paymentMethodGls = new List<string>();

            var knockoffInvoicesByPv = snapshot.ApKnockoffs
                .Where(k => !string.IsNullOrWhiteSpace(k.SpDocNo) && !string.IsNullOrWhiteSpace(k.PiDocNo))
                .GroupBy(k => k.SpDocNo.Trim(), StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key,
                    g => string.Join(", ", g.Select(k => k.PiDocNo.Trim()).Distinct().OrderBy(s => s, StringComparer.Ordinal)),
                    StringComparer.OrdinalIgnoreCase);

            foreach (var line in snapshot.CashBookLines)
            {
                if (appOwnedPvNos.Contains(line.DocNo.Trim())) continue;
                if (!seenKeys.Add(line.DtlKey)) continue;

                string gl = line.GlCode.Trim();
                string claimTypeCode = gl, vehiclePlate = string.Empty;
                if (vehicleByGl.TryGetValue(gl, out var veh))
                {
                    claimTypeCode = veh.Parent;
                    vehiclePlate = veh.Plate;
                }
                var (direction, flowType) = ClassifyCashBookLine(line);

                string receiptNo = !string.IsNullOrWhiteSpace(line.GstDocNo) ? Truncate(line.GstDocNo, 80)
                    : knockoffInvoicesByPv.TryGetValue(line.DocNo.Trim(), out var invList) ? Truncate(invList, 80)
                    : string.Empty;
                var lineDate = line.GstDocDate ?? line.DocDate;
                receiptDates.Add(ToDbDate(lineDate));
                var (matchedProj, matchedPlate) = projectMatcher.Match(line.Description, receiptNo, line.ProjectCode, vehiclePlate, claimTypeCode, lineDate);
                if (vehiclePlate.Length == 0 && matchedPlate.Length > 0) vehiclePlate = matchedPlate;
                projectIdsArr.Add(matchedProj);
                staffIdsArr.Add(staffMatcher.MatchInText(line.Description));
                claimTypeCodes.Add(claimTypeCode);
                vehiclePlates.Add(vehiclePlate);
                resolvedGlCodes.Add(gl);
                descriptions.Add(line.Description ?? string.Empty);
                vendorNames.Add(Truncate(line.CompanyName, 256));
                receiptNos.Add(receiptNo);
                amounts.Add(decimal.Round(line.Amount, 2));
                taxCodes.Add(Truncate(line.TaxCode, 16));
                taxAmounts.Add(decimal.Round(line.TaxAmount, 2));
                pvNos.Add(Truncate(line.DocNo, 80));
                payoutDates.Add(ToDbDate(line.DocDate));
                erpDocKeys.Add(line.DocKey);
                erpDtlKeys.Add(line.DtlKey);
                erpProjectCodes.Add(Truncate(line.ProjectCode, 40));
                directions.Add(direction);
                flowTypes.Add(flowType);
                paymentMethodGls.Add(Truncate((line.PaymentMethod ?? string.Empty).Trim(), 40));
            }

            if (erpDtlKeys.Count > 0)
            {
                upserted += conn.Execute(SqlErpCashBookBulkUpsert, new
                {
                    ErpSource = erpSource,
                    ReceiptDates = receiptDates.ToArray(),
                    ProjectIds = projectIdsArr.ToArray(),
                    StaffIds = staffIdsArr.ToArray(),
                    ClaimTypeCodes = claimTypeCodes.ToArray(),
                    VehiclePlates = vehiclePlates.ToArray(),
                    ResolvedGlCodes = resolvedGlCodes.ToArray(),
                    Descriptions = descriptions.ToArray(),
                    VendorNames = vendorNames.ToArray(),
                    ReceiptNos = receiptNos.ToArray(),
                    Amounts = amounts.ToArray(),
                    TaxCodes = taxCodes.ToArray(),
                    TaxAmounts = taxAmounts.ToArray(),
                    PvNos = pvNos.ToArray(),
                    PayoutDates = payoutDates.ToArray(),
                    ErpDocKeys = erpDocKeys.ToArray(),
                    ErpDtlKeys = erpDtlKeys.ToArray(),
                    ErpProjectCodes = erpProjectCodes.ToArray(),
                    Directions = directions.ToArray(),
                    FlowTypes = flowTypes.ToArray(),
                    PaymentMethodGls = paymentMethodGls.ToArray()
                }, trans);
            }

            // ---- Steps C / D: open supplier (AP_PI) and customer (AR_IV) invoices.
            int UpsertInvoices(IReadOnlyList<AccountingOpenInvoiceRow> invoices, string sourceTable, string direction, string flowType, string insertStatus)
            {
                var rows = invoices.Where(i => i.DocKey > 0).GroupBy(i => i.DocKey).Select(g => g.First()).ToList();
                if (rows.Count == 0) return 0;

                var invClaimTypeCodes = new string[rows.Count];
                var invVehiclePlates = new string[rows.Count];
                var invResolvedGlCodes = new string[rows.Count];
                var invProjectIds = new string[rows.Count];
                for (int r = 0; r < rows.Count; r++)
                {
                    var i = rows[r];
                    string gl = (i.GlCode ?? string.Empty).Trim();
                    string claimTypeCode = gl, vehiclePlate = string.Empty;
                    if (gl.Length > 0 && vehicleByGl.TryGetValue(gl, out var veh))
                    {
                        claimTypeCode = veh.Parent;
                        vehiclePlate = veh.Plate;
                    }
                    string docNo = (i.DocNo ?? string.Empty).Trim();
                    string projectCode = i.ProjectCode ?? string.Empty;
                    var (matchedProj, matchedPlate) = projectMatcher.Match(i.Description, docNo, projectCode, vehiclePlate, claimTypeCode, i.DocDate, docRef1: i.DocRef1);
                    if (vehiclePlate.Length == 0 && matchedPlate.Length > 0) vehiclePlate = matchedPlate;
                    invClaimTypeCodes[r] = claimTypeCode;
                    invVehiclePlates[r] = vehiclePlate;
                    invResolvedGlCodes[r] = gl;
                    invProjectIds[r] = matchedProj;
                }

                return conn.Execute(SqlErpInvoiceBulkUpsert, new
                {
                    ErpSource = erpSource,
                    SourceTable = sourceTable,
                    Direction = direction,
                    FlowType = flowType,
                    InsertStatus = insertStatus,
                    ReceiptDates = rows.Select(i => ToDbDate(i.DocDate)).ToArray(),
                    DueDates = rows.Select(i => i.DueDate.HasValue ? (DateTime?)ToDbDate(i.DueDate.Value) : null).ToArray(),
                    ProjectIds = invProjectIds,
                    ClaimTypeCodes = invClaimTypeCodes,
                    VehiclePlates = invVehiclePlates,
                    ResolvedGlCodes = invResolvedGlCodes,
                    Descriptions = rows.Select(i => i.Description ?? string.Empty).ToArray(),
                    VendorNames = rows.Select(i => Truncate(i.CompanyName ?? string.Empty, 256)).ToArray(),
                    ReceiptNos = rows.Select(i => Truncate(i.DocNo ?? string.Empty, 80)).ToArray(),
                    Amounts = rows.Select(i => decimal.Round(i.OutstandingAmount, 2)).ToArray(),
                    ErpDocKeys = rows.Select(i => i.DocKey).ToArray(),
                    ErpProjectCodes = rows.Select(i => Truncate(i.ProjectCode ?? string.Empty, 40)).ToArray(),
                    CompanyCodes = rows.Select(i => Truncate(i.CompanyCode ?? string.Empty, 40)).ToArray()
                }, trans);
            }

            upserted += UpsertInvoices(snapshot.OpenSupplierInvoices, ClaimErpSources.ApPi,
                ClaimDirections.Out, ClaimFlowTypes.SupplierPayment, ClaimStatus.Unpaid.ToString());
            upserted += UpsertInvoices(snapshot.OpenCustomerInvoices, ClaimErpSources.ArIv,
                ClaimDirections.In, ClaimFlowTypes.CustomerInvoice, ClaimStatus.Receivable.ToString());

            // ---- Step E: invoices no longer open in the ERP -> Settled.
            long[] openApKeys = snapshot.OpenSupplierInvoices.Select(i => i.DocKey).Distinct().ToArray();
            long[] openArKeys = snapshot.OpenCustomerInvoices.Select(i => i.DocKey).Distinct().ToArray();

            var goneAp = conn.Query<(long ClaimId, long DocKey)>(@"
SELECT claim_id AS ClaimId, erp_dockey AS DocKey FROM claims_master
WHERE erp_source_table = 'AP_PI' AND erp_dockey IS NOT NULL
  AND status NOT IN ('Settled', 'Rejected')
  AND NOT (erp_dockey = ANY(@Keys));", new { Keys = openApKeys }, trans).ToList();

            foreach (var (claimId, docKey) in goneAp)
            {
                foreach (var ko in snapshot.ApKnockoffs.Where(k => k.PiDocKey == docKey && k.SpDocNo.Trim().Length > 0))
                {
                    long? targetId = conn.QueryFirstOrDefault<long?>(@"
SELECT claim_id FROM claims_master
WHERE erp_source_table = 'GL_CBDTL' AND UPPER(TRIM(pv_no)) = UPPER(TRIM(@SpDocNo))
ORDER BY claim_id LIMIT 1;", new { ko.SpDocNo }, trans);
                    if (targetId is not > 0) continue;

                    conn.Execute(@"
INSERT INTO claim_files (claim_id, file_id, file_name, doc_type, sort_order)
SELECT @Target, file_id, file_name, doc_type, sort_order FROM claim_files WHERE claim_id = @Source
ON CONFLICT (claim_id, file_id) DO NOTHING;",
                        new { Target = targetId.Value, Source = claimId }, trans);
                    conn.Execute(@"
UPDATE claims_master t SET
    receipt_file_id   = COALESCE(t.receipt_file_id, f.file_id),
    receipt_file_name = CASE WHEN t.receipt_file_id IS NULL AND f.file_id IS NOT NULL THEN COALESCE(f.file_name, '') ELSE t.receipt_file_name END,
    is_approved       = (t.is_approved OR s.is_approved),
    approved_by       = CASE WHEN COALESCE(TRIM(t.approved_by), '') = '' THEN s.approved_by ELSE t.approved_by END,
    approved_date     = COALESCE(t.approved_date, s.approved_date),
    review_status     = CASE WHEN t.review_status = 'Approved' OR s.review_status = 'Approved' THEN 'Approved' ELSE t.review_status END,
    reviewed_by       = CASE WHEN COALESCE(TRIM(t.reviewed_by), '') = '' THEN s.reviewed_by ELSE t.reviewed_by END,
    reviewed_at       = COALESCE(t.reviewed_at, s.reviewed_at),
    updated_at       = GREATEST(CURRENT_TIMESTAMP, t.updated_at + INTERVAL '1 millisecond')
FROM claims_master s
LEFT JOIN LATERAL (SELECT file_id, file_name FROM claim_files WHERE claim_id = @Target ORDER BY sort_order, linked_at LIMIT 1) f ON TRUE
WHERE t.claim_id = @Target AND s.claim_id = @Source;",
                        new { Target = targetId.Value, Source = claimId }, trans);
                    break;
                }
            }

            // Guard: a transient empty Firebird result must never settle all open invoices.
            if (snapshot.CashBookLines.Count > 0)
            {
                if (goneAp.Count > 0)
                    settled += conn.Execute(@"
UPDATE claims_master SET status = 'Settled',
    updated_at = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE claim_id = ANY(@Ids);", new { Ids = goneAp.Select(g => g.ClaimId).ToArray() }, trans);

                settled += conn.Execute(@"
UPDATE claims_master SET status = 'Settled',
    updated_at = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE erp_source_table = 'AR_IV' AND erp_dockey IS NOT NULL
  AND status NOT IN ('Settled', 'Rejected')
  AND NOT (erp_dockey = ANY(@Keys));", new { Keys = openArKeys }, trans);
            }

            // ---- Step F: mirrored cash book rows that vanished from the ERP -> Rejected.
            if (snapshot.CashBookLines.Count > 0)
            {
                long[] allKeys = snapshot.CashBookLines.Select(l => l.DtlKey).Distinct().ToArray();
                conn.Execute(@"
UPDATE claims_master
SET status = 'Rejected',
    updated_at = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE erp_source_table = 'GL_CBDTL'
  AND erp_dtlkey IS NOT NULL
  AND status <> 'Rejected'
  AND NOT (erp_dtlkey = ANY(@Keys));", new { Keys = allKeys }, trans);
            }

            // ---- Backfill: claims still without a project (any source) get a second matching pass.
            BackfillBlankClaimProjectIds(conn, trans, projectMatcher);

            LinkStoredPaymentVouchers(conn, trans);
        });

        AppLogger.Info($"[ServerDispatcher] SQL Accounting money flow sync: {upserted} upserted, {autoPaid} app claim(s) auto-marked Paid, {settled} invoice(s) settled.");
        return (upserted, autoPaid, settled);
    }

    /// <summary>Second matching pass for claims still without a project. Safe before ClaimManager has created the table.</summary>
    private static int BackfillBlankClaimProjectIds(IDbConnection conn, IDbTransaction trans, ClaimProjectMatcher? matcher = null)
    {
        if (!TableExists(conn, trans, ClaimsTableName)) return 0;
        matcher ??= LoadClaimProjectMatcher(conn, trans);

        var blanks = conn.Query(@"
SELECT claim_id, COALESCE(description, '') AS description, COALESCE(receipt_no, '') AS receipt_no,
       COALESCE(erp_project_code, '') AS erp_project_code, COALESCE(vehicle_plate, '') AS vehicle_plate,
       COALESCE(claim_type_code, '') AS claim_type_code, receipt_date
FROM claims_master
WHERE COALESCE(TRIM(project_id), '') = '' AND status <> 'Rejected';", transaction: trans).ToList();
        var bfIds = new List<long>(); var bfProjects = new List<string>(); var bfPlates = new List<string>();
        foreach (var b in blanks)
        {
            DateOnly? rd = ServerSyncHelper.ValidDate((object?)b.receipt_date);
            var (bp, bpl) = matcher.Match((string)b.description, (string)b.receipt_no, (string)b.erp_project_code,
                (string)b.vehicle_plate, (string)b.claim_type_code, rd);
            if (bp.Length == 0) continue;
            bfIds.Add((long)b.claim_id); bfProjects.Add(bp); bfPlates.Add(bpl);
        }
        if (bfIds.Count > 0)
        {
            conn.Execute(@"
UPDATE claims_master c
SET project_id = u.project_id,
    vehicle_plate = CASE WHEN COALESCE(TRIM(c.vehicle_plate), '') = '' AND u.vehicle_plate <> '' THEN u.vehicle_plate ELSE c.vehicle_plate END,
    updated_at = GREATEST(CURRENT_TIMESTAMP, c.updated_at + INTERVAL '1 millisecond')
FROM UNNEST(@Ids::bigint[], @ProjectIds::text[], @Plates::text[]) AS u(claim_id, project_id, vehicle_plate)
WHERE c.claim_id = u.claim_id AND COALESCE(TRIM(c.project_id), '') = '';",
                new { Ids = bfIds.ToArray(), ProjectIds = bfProjects.ToArray(), Plates = bfPlates.ToArray() }, trans);
        }
        AppLogger.Info($"[ServerDispatcher] Claim project backfill: {bfIds.Count} blank claim(s) matched of {blanks.Count}.");
        return bfIds.Count;
    }

    /// <summary>Approved + Paid claim totals (amount + tax) per project id (case-insensitive keys).</summary>
    public static Dictionary<string, decimal> FetchProjectClaimTotals()
    {
        var totals = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            foreach (var r in conn.Query(@"
SELECT UPPER(TRIM(project_id)) AS project_id, SUM(amount + tax_amount) AS total
FROM claims_master
WHERE (status IN ('Approved', 'Paid') OR (is_approved = TRUE AND status NOT IN ('Rejected', 'Settled')))
  AND direction = 'Out' AND status <> 'Settled'
  AND COALESCE(COALESCE(NULLIF(UPPER(TRIM(resolved_gl_code)), ''), NULLIF(UPPER(TRIM(claim_type_code)), '')) <> ALL(@InvGlCodes), TRUE)
GROUP BY UPPER(TRIM(project_id));", new { InvGlCodes = InventoryQualifyingGlCodes }, transaction: trans))
            {
                string key = ServerSyncHelper.ColumnText((object)r, "project_id");
                if (key.Length > 0) totals[key] = ServerSyncHelper.Dec(ServerSyncHelper.Col((object)r, "total"));
            }
        });
        return totals;
    }

    /// <summary>Approved + Paid + Receivable inflow totals (amount + tax) per project id (case-insensitive keys).</summary>
    public static Dictionary<string, decimal> FetchProjectActualReturnTotals()
    {
        var totals = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            foreach (var r in conn.Query(@"
SELECT UPPER(TRIM(project_id)) AS project_id, SUM(amount + tax_amount) AS total
FROM claims_master
WHERE direction = 'In'
  AND (is_approved = TRUE OR status IN ('Approved', 'Paid', 'Receivable'))
GROUP BY UPPER(TRIM(project_id));", transaction: trans))
            {
                string key = ServerSyncHelper.ColumnText((object)r, "project_id");
                if (key.Length > 0) totals[key] = ServerSyncHelper.Dec(ServerSyncHelper.Col((object)r, "total"));
            }
        });
        return totals;
    }

    /// <summary>Per project + claim type totals split by status (Rejected claims excluded; Pending_Approval = pending).</summary>
    public static List<ProjectClaimBreakdownRow> FetchProjectClaimBreakdown()
    {
        var list = new List<ProjectClaimBreakdownRow>();
        EnsureClaimSchema();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            list = conn.Query(@"
SELECT UPPER(TRIM(c.project_id))                                                AS project_id,
       c.claim_type_code,
       COALESCE(MAX(t.description), '')                                         AS claim_type_description,
       COALESCE(SUM(CASE WHEN c.status NOT IN ('Paid', 'Rejected', 'Settled') AND (c.is_approved = TRUE OR c.status = 'Approved') THEN c.amount + c.tax_amount END), 0) AS approved_total,
       COALESCE(SUM(CASE WHEN c.status = 'Paid'     THEN c.amount + c.tax_amount END), 0) AS paid_total,
       COALESCE(SUM(CASE WHEN c.status = 'Pending_Approval' AND c.is_approved = FALSE THEN c.amount + c.tax_amount END), 0) AS pending_total,
       COALESCE(SUM(c.amount + c.tax_amount), 0)                                AS total_amount,
       COUNT(*)::int                                                            AS claim_count
FROM claims_master c
LEFT JOIN lookup_sql_claim_types t ON t.gl_code = c.claim_type_code
WHERE c.status <> 'Rejected'
  AND c.direction = 'Out' AND c.status <> 'Settled'
GROUP BY UPPER(TRIM(c.project_id)), c.claim_type_code
ORDER BY 1, 2;", transaction: trans)
                .Select(r =>
                {
                    object row = r;
                    return new ProjectClaimBreakdownRow(
                        ServerSyncHelper.ColumnText(row, "project_id"),
                        ServerSyncHelper.ColumnText(row, "claim_type_code"),
                        ServerSyncHelper.ColumnText(row, "claim_type_description"),
                        ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "approved_total")),
                        ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "paid_total")),
                        ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "pending_total")),
                        ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "total_amount")),
                        Convert.ToInt32(ServerSyncHelper.Col(row, "claim_count") ?? 0, CultureInfo.InvariantCulture));
                })
                .ToList();
        });
        return list;
    }
}
