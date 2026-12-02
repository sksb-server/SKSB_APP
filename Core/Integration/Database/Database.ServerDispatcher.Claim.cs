namespace SKSB_App.Core.Integration.Database;

using System.Data;
using System.Globalization;
using Dapper;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Types;

public static partial class ServerDispatcher
{
    // =========================================================================
    // 1. CLAIM SCHEMA (idempotent; mirrors Schema/claim_manager_migration.sql)
    // =========================================================================

    /// <summary>Set once the claim schema migration ran and the claim sequence was synced in this process.</summary>
    private static volatile bool _claimSchemaEnsured;

    private const string ClaimsTableName = "claims_master";
    private const string ClaimsExcelTable = "ClaimsTable";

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
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS receipt_file_id   BIGINT       NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS receipt_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS approved_by       VARCHAR(120) NOT NULL DEFAULT '';
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS approved_date     DATE         NULL;
ALTER TABLE claims_master ADD COLUMN IF NOT EXISTS submitted_via     VARCHAR(32)  NOT NULL DEFAULT 'Excel';
CREATE INDEX IF NOT EXISTS ix_claims_master_project_id   ON claims_master (project_id);
CREATE INDEX IF NOT EXISTS ix_claims_master_staff_id     ON claims_master (staff_id);
CREATE INDEX IF NOT EXISTS ix_claims_master_receipt_date ON claims_master (receipt_date);
CREATE INDEX IF NOT EXISTS ix_claims_master_status       ON claims_master (status);
CREATE INDEX IF NOT EXISTS ix_claims_master_pv_no        ON claims_master (pv_no);";

    /// <summary>Forward-only: moves the sequence past MAX(claim_id), never backwards (in-flight nextval values stay unique).</summary>
    private const string SqlSyncClaimSequence = @"
SELECT setval('claims_master_claim_id_seq', m.max_id, true)
FROM (SELECT MAX(claim_id) AS max_id FROM claims_master) m
WHERE m.max_id IS NOT NULL
  AND m.max_id > (SELECT CASE WHEN is_called THEN last_value ELSE last_value - 1 END FROM claims_master_claim_id_seq);";

    /// <summary>Idempotent claim DDL + forward-only sequence sync. Runs once per process; returns true when it ran.</summary>
    private static bool EnsureClaimSchemaAndSequences(IDbConnection conn, IDbTransaction trans)
    {
        if (_claimSchemaEnsured) return false;
        conn.Execute(SqlEnsureClaimSchema, transaction: trans);
        conn.Execute(SqlSyncClaimSequence, transaction: trans);
        _claimSchemaEnsured = true;
        return true;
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
    // 3. CLAIM LOOKUP READS
    // =========================================================================
    /// <summary>Active claim types with the count of non-disposed, active vehicle sub-accounts under each.</summary>
    public static List<ClaimTypeRecord> FetchClaimTypes()
    {
        var list = new List<ClaimTypeRecord>();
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

        var children = (vehicleGlAccounts ?? Array.Empty<VehicleGlAccountRecord>())
            .Where(v => string.Equals(v.ParentGlCode, code, StringComparison.OrdinalIgnoreCase))
            .ToList();
        bool isVehicleParent = children.Count > 0 ||
            code is FirebirdAccountingService.VehicleRepairGlCode or FirebirdAccountingService.VehicleUpkeepGlCode;
        if (!isVehicleParent) return (code, false);

        string plateKey = VehicleGlAccountRecord.NormalizePlateKey(vehiclePlate);
        if (plateKey.Length == 0) return (code, true);

        var match = children
            .Where(v => string.Equals(v.VehiclePlateNorm, plateKey, StringComparison.Ordinal))
            .OrderBy(v => v.IsDisposed)
            .ThenBy(v => v.GlCode, StringComparer.Ordinal)
            .FirstOrDefault();
        return match != null ? (match.GlCode, false) : (code, true);
    }

    // =========================================================================
    // 4. CLAIM READS
    // =========================================================================
    private const string SqlClaimSelect = @"
SELECT c.*,
       COALESCE(t.description, '')              AS claim_type_description,
       COALESCE(p.sql_account_project_code, '') AS sql_account_project_code
FROM claims_master c
LEFT JOIN lookup_sql_claim_types t ON t.gl_code = c.claim_type_code
LEFT JOIN project_master p ON p.project_id = c.project_id";

    /// <summary>All claims, with Claim Type display labels, SQL Account Project and freshly resolved GL codes.</summary>
    public static List<ClaimRecord> FetchClaims()
    {
        var vehicleGl = FetchVehicleGlAccounts();
        var list = new List<ClaimRecord>();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            list = conn.Query(SqlClaimSelect + " ORDER BY c.receipt_date, c.claim_id;", transaction: trans)
                .Select(r => MapClaimRow((object)r, vehicleGl))
                .ToList();
        });
        return list;
    }

    private static ClaimRecord MapClaimRow(object row, IReadOnlyList<VehicleGlAccountRecord> vehicleGl)
    {
        string code = ServerSyncHelper.ColumnText(row, "claim_type_code").Trim();
        string typeDesc = ServerSyncHelper.ColumnText(row, "claim_type_description").Trim();
        string plate = NormalizePlate(ServerSyncHelper.ColumnText(row, "vehicle_plate"));
        string statusText = ServerSyncHelper.ColumnText(row, "status");

        var claim = new ClaimRecord
        {
            ClaimId = Convert.ToInt64(ServerSyncHelper.Col(row, "claim_id") ?? 0L, CultureInfo.InvariantCulture),
            ReceiptDate = ServerSyncHelper.DateOrDefault(ServerSyncHelper.Col(row, "receipt_date"), DateOnly.FromDateTime(DateTime.Today)),
            ProjectId = RowDelta.NormUpperKey(ServerSyncHelper.ColumnText(row, "project_id")),
            SqlAccountProject = ServerSyncHelper.ColumnText(row, "sql_account_project_code").Trim(),
            StaffId = Convert.ToInt64(ServerSyncHelper.Col(row, "staff_id") ?? 0L, CultureInfo.InvariantCulture),
            OtherStaffs = ServerSyncHelper.ColumnText(row, "other_staffs"),
            ClaimType = code.Length == 0 ? string.Empty : typeDesc.Length > 0 ? $"{code} - {typeDesc}" : code,
            VehiclePlate = plate,
            Description = ServerSyncHelper.ColumnText(row, "description"),
            VendorName = ServerSyncHelper.ColumnText(row, "vendor_name"),
            ReceiptNo = ServerSyncHelper.ColumnText(row, "receipt_no"),
            Amount = ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "amount")),
            TaxCode = ServerSyncHelper.ColumnText(row, "tax_code"),
            TaxAmount = ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "tax_amount")),
            Status = Enum.TryParse<ClaimStatus>(statusText, ignoreCase: true, out var st) ? st : ClaimStatus.Draft,
            PvNo = ServerSyncHelper.ColumnText(row, "pv_no"),
            PayoutDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "payout_date")),
            Remarks = ServerSyncHelper.ColumnText(row, "remarks"),
            ApprovedBy = ServerSyncHelper.ColumnText(row, "approved_by"),
            ApprovedDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "approved_date")),
            SubmittedVia = NormalizeClaimSource(ServerSyncHelper.ColumnText(row, "submitted_via")),
            ReceiptFileId = ReadReceiptFileId(ServerSyncHelper.Col(row, "receipt_file_id")),
            ReceiptFileName = ServerSyncHelper.ColumnText(row, "receipt_file_name"),
            ServerUpdatedAt = RowDelta.ReadUpdatedAt(row)
        };
        claim.ReceiptFileDisplay = claim.ReceiptFileId is > 0 ? claim.ReceiptFileName : string.Empty;
        claim.TotalAmount = claim.Amount + claim.TaxAmount;
        claim.ResolvedGlCode = ResolveVehicleGlCode(code, plate, vehicleGl).ResolvedCode;
        return claim;
    }

    // =========================================================================
    // 5. CLAIM DELTA SAVE (optimistic row-delta concurrency; never bulk-deletes)
    // =========================================================================
    private const string SqlClaimInsertColumns = @"
INSERT INTO claims_master (claim_id, receipt_date, project_id, staff_id, other_staffs, claim_type_code, vehicle_plate,
    resolved_gl_code, description, vendor_name, receipt_no, amount, tax_code, tax_amount, status, pv_no, payout_date,
    remarks, receipt_file_id, receipt_file_name, approved_by, approved_date, submitted_via, created_at, updated_at)
VALUES (@ClaimId, @ReceiptDate, @ProjectId, @StaffId, @OtherStaffs, @ClaimTypeCode, @VehiclePlate,
    @ResolvedGlCode, @Description, @VendorName, @ReceiptNo, @Amount, @TaxCode, @TaxAmount, @Status, @PvNo, @PayoutDate,
    @Remarks, @ReceiptFileId, @ReceiptFileName, @ApprovedBy, @ApprovedDate, @SubmittedVia, CURRENT_TIMESTAMP, CURRENT_TIMESTAMP)";

    private const string SqlClaimSetColumns = @"
    receipt_date     = @ReceiptDate,
    project_id       = @ProjectId,
    staff_id         = @StaffId,
    other_staffs     = @OtherStaffs,
    claim_type_code  = @ClaimTypeCode,
    vehicle_plate    = @VehiclePlate,
    resolved_gl_code = @ResolvedGlCode,
    description      = @Description,
    vendor_name      = @VendorName,
    receipt_no       = @ReceiptNo,
    amount           = @Amount,
    tax_code         = @TaxCode,
    tax_amount       = @TaxAmount,
    status           = @Status,
    pv_no            = @PvNo,
    payout_date      = @PayoutDate,
    remarks          = @Remarks,
    approved_by      = @ApprovedBy,
    approved_date    = @ApprovedDate,
    -- submitted_via is a creation-time fact (set on INSERT only).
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
        c.StaffId > 0 &&
        !string.IsNullOrWhiteSpace(c.ProjectId) &&
        ClaimTypeRecord.ExtractGlCode(c.ClaimType).Length > 0;

    private static object ToClaimRow(ClaimRecord c, IReadOnlyList<VehicleGlAccountRecord> vehicleGl, DateTime? expectedUpdatedAt = null)
    {
        string code = ClaimTypeRecord.ExtractGlCode(c.ClaimType);
        string plate = NormalizePlate(c.VehiclePlate);
        return new
        {
            c.ClaimId,
            ReceiptDate = ToDbDate(c.ReceiptDate),
            ProjectId = RowDelta.NormUpperKey(c.ProjectId),
            c.StaffId,
            OtherStaffs = RowDelta.Norm(c.OtherStaffs),
            ClaimTypeCode = code,
            VehiclePlate = plate,
            ResolvedGlCode = ResolveVehicleGlCode(code, plate, vehicleGl).ResolvedCode,
            Description = RowDelta.Norm(c.Description),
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
            ApprovedBy = Truncate(RowDelta.Norm(c.ApprovedBy), 120),
            ApprovedDate = ToDbDateN(ValidExpiry(c.ApprovedDate)),
            SubmittedVia = NormalizeClaimSource(c.SubmittedVia),
            ExpectedUpdatedAt = expectedUpdatedAt
        };
    }

    private static string Truncate(string s, int max) => s.Length <= max ? s : s[..max];

    /// <summary>"" / unknown -> "Excel"; known sources keep their canonical casing.</summary>
    public static string NormalizeClaimSource(string? source)
    {
        string s = (source ?? string.Empty).Trim();
        if (s.Equals(ClaimSources.ReceiptImport, StringComparison.OrdinalIgnoreCase)) return ClaimSources.ReceiptImport;
        if (s.Equals(ClaimSources.Telegram, StringComparison.OrdinalIgnoreCase)) return ClaimSources.Telegram;
        if (s.Length == 0 || s.Equals(ClaimSources.Excel, StringComparison.OrdinalIgnoreCase)) return ClaimSources.Excel;
        return Truncate(s, 32);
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
        RowDelta.Norm(c.StaffId),
        RowDelta.Norm(c.OtherStaffs),
        ClaimTypeRecord.ExtractGlCode(c.ClaimType),
        NormalizePlate(c.VehiclePlate),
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
        RowDelta.Norm(c.ApprovedBy),
        RowDelta.Norm(c.ApprovedDate),
        NormalizeClaimSource(c.SubmittedVia),
        c.ReceiptFileId is > 0 ? RowDelta.Norm(c.ReceiptFileId) : string.Empty,
        c.ReceiptFileId is > 0 ? RowDelta.Norm(c.ReceiptFileName) : string.Empty);

    /// <summary>
    /// Saves new / changed claims in one transaction. New rows (<c>ClaimId &lt;= 0</c>) take
    /// <c>nextval('claims_master_claim_id_seq')</c>; modified rows update only when the server <c>updated_at</c> still
    /// matches the baseline (unless <paramref name="forceOverwrite"/>), otherwise a
    /// <see cref="ConcurrencyConflictException"/> rolls the whole batch back. Omitted rows are never deleted.
    /// Returns the fresh server list and re-captures <paramref name="baseline"/> from it.
    /// </summary>
    public static List<ClaimRecord> PersistClaimsDelta(List<ClaimRecord> claims, TableBaseline<long> baseline, bool forceOverwrite = false)
    {
        var valid = (claims ?? new List<ClaimRecord>()).Where(IsValidClaim).ToList();
        var newRows = valid.Where(c => c.ClaimId <= 0).ToList();
        var existing = valid.Where(c => c.ClaimId > 0).ToList();
        var delta = baseline.Diff(existing, c => c.ClaimId, ClaimFingerprint);
        var vehicleGl = FetchVehicleGlAccounts();
        var assigned = new List<(ClaimRecord Claim, long Id)>();

        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            var conflicts = new List<ConcurrencyConflict>();

            void AddClaimConflict(ClaimRecord c, string what, DateTime? expected)
            {
                var serverRow = conn.QueryFirstOrDefault(SqlClaimSelect + " WHERE c.claim_id = @ClaimId;", new { c.ClaimId }, trans);
                ClaimRecord? server = serverRow == null ? null : MapClaimRow((object)serverRow, vehicleGl);
                string key = c.ClaimId.ToString(CultureInfo.InvariantCulture);
                conflicts.Add(new ConcurrencyConflict(ClaimsTableName, $"Claim {key}",
                    $"Claim {key} {what}",
                    expected, server?.ServerUpdatedAt,
                    ExcelTableName: ClaimsExcelTable,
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
            }

            // b. No baseline (offline start): unconditional upsert by id.
            foreach (var c in delta.FallbackUpsert)
                conn.Execute(SqlClaimUpsert, ToClaimRow(c, vehicleGl), trans);

            // c. Ids unknown to the baseline (e.g. pasted rows).
            foreach (var c in delta.Added)
            {
                if (forceOverwrite) { conn.Execute(SqlClaimUpsert, ToClaimRow(c, vehicleGl), trans); continue; }
                if (conn.Execute(SqlClaimInsertIfAbsent, ToClaimRow(c, vehicleGl), trans) == 0)
                    AddClaimConflict(c, "already exists on the server (added by another user).", null);
            }

            // d. Modified rows: conditional on the loaded updated_at.
            foreach (var item in delta.Modified)
            {
                var c = item.Record;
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
        });

        foreach (var (claim, id) in assigned) claim.ClaimId = id;

        AppLogger.Info($"[ServerDispatcher] Claim delta saved (force={forceOverwrite}): new {newRows.Count}, " +
            $"+{delta.Added.Count}/~{delta.Modified.Count}/fallback {delta.FallbackUpsert.Count}/={delta.UnchangedCount}.");

        var fresh = FetchClaims();
        baseline.Capture(fresh, c => c.ClaimId, ClaimFingerprint, c => c.ServerUpdatedAt);
        return fresh;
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
        Add("Project ID", server.ProjectId, RowDelta.NormUpperKey(local.ProjectId), Text(server.ProjectId));
        Add("Staff ID", RowDelta.Norm(server.StaffId), RowDelta.Norm(local.StaffId), server.StaffId);
        Add("Other Staffs", RowDelta.Norm(server.OtherStaffs), RowDelta.Norm(local.OtherStaffs), Text(RowDelta.Norm(server.OtherStaffs)));
        Add("Claim Type", ClaimTypeRecord.ExtractGlCode(server.ClaimType), ClaimTypeRecord.ExtractGlCode(local.ClaimType), Text(server.ClaimType));
        Add("Vehicle Plate", server.VehiclePlate, NormalizePlate(local.VehiclePlate), Text(server.VehiclePlate));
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
        Add("Approved By", RowDelta.Norm(server.ApprovedBy), RowDelta.Norm(local.ApprovedBy), Text(RowDelta.Norm(server.ApprovedBy)));
        Add("Approved Date", RowDelta.Norm(server.ApprovedDate), RowDelta.Norm(local.ApprovedDate), Date(server.ApprovedDate));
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
    {
        if (claimId <= 0 || fileId <= 0) return null;
        var vehicleGl = FetchVehicleGlAccounts();
        ClaimRecord? fresh = null;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            int n = conn.Execute(@"
UPDATE claims_master SET
    receipt_file_id   = @FileId,
    receipt_file_name = @FileName,
    updated_at        = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE claim_id = @ClaimId;",
                new { ClaimId = claimId, FileId = fileId, FileName = Truncate(RowDelta.Norm(fileName), 255) }, trans);
            if (n == 0) return;
            var row = conn.QueryFirstOrDefault(SqlClaimSelect + " WHERE c.claim_id = @ClaimId;", new { ClaimId = claimId }, trans);
            if (row != null) fresh = MapClaimRow((object)row, vehicleGl);
        });

        AppLogger.Info($"[ServerDispatcher] Claim {claimId} receipt file set to {fileId} ('{fileName}').");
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
  AND status IN ('Approved', 'Paid');",
                new { Status = ClaimStatus.Paid.ToString(), PvNo = RowDelta.Norm(pvNo), PayoutDate = ToDbDate(payoutDate), Ids = ids }, trans);
        });

        AppLogger.Info($"[ServerDispatcher] {updated} claim(s) marked Paid (PV {pvNo}).");
        return updated;
    }

    /// <summary>Approved + Paid claim totals (amount + tax) per project id (case-insensitive keys).</summary>
    public static Dictionary<string, decimal> FetchProjectClaimTotals()
    {
        var totals = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            foreach (var r in conn.Query(@"
SELECT UPPER(TRIM(project_id)) AS project_id, SUM(amount + tax_amount) AS total
FROM claims_master
WHERE status IN ('Approved', 'Paid')
GROUP BY UPPER(TRIM(project_id));", transaction: trans))
            {
                string key = ServerSyncHelper.ColumnText((object)r, "project_id");
                if (key.Length > 0) totals[key] = ServerSyncHelper.Dec(ServerSyncHelper.Col((object)r, "total"));
            }
        });
        return totals;
    }

    /// <summary>Per project + claim type totals split by status (Rejected claims excluded; Draft = pending).</summary>
    public static List<ProjectClaimBreakdownRow> FetchProjectClaimBreakdown()
    {
        var list = new List<ProjectClaimBreakdownRow>();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureClaimSchemaAndSequences(conn, trans);
            list = conn.Query(@"
SELECT UPPER(TRIM(c.project_id))                                                AS project_id,
       c.claim_type_code,
       COALESCE(MAX(t.description), '')                                         AS claim_type_description,
       COALESCE(SUM(CASE WHEN c.status = 'Approved' THEN c.amount + c.tax_amount END), 0) AS approved_total,
       COALESCE(SUM(CASE WHEN c.status = 'Paid'     THEN c.amount + c.tax_amount END), 0) AS paid_total,
       COALESCE(SUM(CASE WHEN c.status = 'Draft'    THEN c.amount + c.tax_amount END), 0) AS pending_total,
       COALESCE(SUM(c.amount + c.tax_amount), 0)                                AS total_amount,
       COUNT(*)::int                                                            AS claim_count
FROM claims_master c
LEFT JOIN lookup_sql_claim_types t ON t.gl_code = c.claim_type_code
WHERE c.status <> 'Rejected'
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
