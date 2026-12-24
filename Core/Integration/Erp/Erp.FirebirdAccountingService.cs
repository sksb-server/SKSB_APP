namespace SKSB_App.Core.Integration.Erp;

using FirebirdSql.Data.FirebirdClient;
using static SKSB_App.Core.Integration.Erp.ErpHelper;

// =========================================================================
// 1. ACCOUNTING DTOs (read-only projection of SQL Accounting tables)
// =========================================================================

/// <summary>One row of SQL Accounting <c>PROJECT</c>.</summary>
public sealed record AccountingProjectRow(string Code, string Description, bool IsActive);

/// <summary>Offline-snapshot wrapper for active SQL Accounting project codes (avoids colliding with other <c>List&lt;string&gt;</c> snapshots).</summary>
public sealed record SqlAccountProjectCache(string Code);

/// <summary>One claimable SQL Accounting GL account (<c>GL_ACC</c>, ACCTYPE 'CO' / 'EP').</summary>
public sealed record AccountingClaimTypeRow(string GlCode, string Description, string AccType, bool RequiresVehiclePlate);

/// <summary>One per-vehicle GL sub-account under 906-000 / 960-000 (collapsed out of the claim type list).</summary>
public sealed record AccountingVehicleGlRow(string GlCode, string ParentGlCode, string VehiclePlateNorm, string Description, bool IsDisposed);

/// <summary>One bank / cash GL account (<c>GL_ACC</c>, SPECIALACCTYPE 'BA' / 'CH') usable as a payment account.</summary>
public sealed record AccountingPaymentAccountRow(string GlCode, string Description, string SpecialAccType);

public sealed record AccountingClaimAccountsResult(List<AccountingClaimTypeRow> ClaimTypes, List<AccountingVehicleGlRow> VehicleGlAccounts);

/// <summary>Live read-only SQL Accounting pre-export check for a Cash Book PV CSV.</summary>
public sealed record AccountingPvPrecheckResult(
    bool PvNoExists,
    bool PvNoCancelled,
    bool PaymentMethodExists,
    string PaymentMethodDescription,
    bool PaymentMethodIsCashOrBank,
    HashSet<string> ActiveProjectCodes);

/// <summary>One detail line of a non-cancelled Petty Cash Payment Voucher in SQL Accounting (GL_CB + GL_CBDTL).</summary>
public sealed record AccountingPettyCashLine(
    long DocKey,
    long DtlKey,
    int Seq,
    string DocNo,
    DateOnly DocDate,
    string PaymentMethod,
    string GlCode,
    string ProjectCode,
    string Description,
    DateOnly? GstDocDate,
    string GstDocNo,
    string CompanyName,
    decimal Amount,
    string TaxCode,
    decimal TaxAmount);

/// <summary>Read-only snapshot of SQL Accounting Cash Book PVs for unified Claim Manager sync and next-PV suggestion.</summary>
public sealed record AccountingPettyCashSyncSnapshot(
    List<AccountingPettyCashLine> PettyCashLines,
    HashSet<string> ActivePvNos,
    string SuggestedNextPvNo);

/// <summary>One detail line of any non-cancelled Cash Book document (GL_CB + GL_CBDTL): PV / OR / CF.</summary>
public sealed record AccountingCashBookLine(
    long DocKey,
    long DtlKey,
    int Seq,
    string DocType,
    string FromDocType,
    string HeaderDescription,
    string DocNo,
    DateOnly DocDate,
    string PaymentMethod,
    string GlCode,
    string ProjectCode,
    string Description,
    DateOnly? GstDocDate,
    string GstDocNo,
    string CompanyName,
    decimal Amount,
    string TaxCode,
    decimal TaxAmount);

/// <summary>One unpaid supplier (AP_PI) or customer (AR_IV) invoice.</summary>
public sealed record AccountingOpenInvoiceRow(
    string SourceTable,
    long DocKey,
    string DocNo,
    DateOnly DocDate,
    DateOnly? DueDate,
    string CompanyCode,
    string CompanyName,
    string Description,
    string ProjectCode,
    decimal DocAmount,
    decimal PaymentAmount,
    decimal OutstandingAmount,
    string GlCode = "",
    string DocRef1 = "");

/// <summary>AP_KNOCKOFF link: supplier payment (AP_SP) settling a purchase invoice (AP_PI).</summary>
public sealed record AccountingApKnockoffLink(long SpDocKey, long PiDocKey, string SpDocNo, DateOnly? SpDocDate, string PiDocNo = "");

/// <summary>Read-only snapshot for the unified Money Flow ledger.</summary>
public sealed record AccountingMoneyFlowSyncSnapshot(
    List<AccountingCashBookLine> CashBookLines,
    List<AccountingOpenInvoiceRow> OpenSupplierInvoices,
    List<AccountingOpenInvoiceRow> OpenCustomerInvoices,
    List<AccountingApKnockoffLink> ApKnockoffs,
    HashSet<string> ActivePvNos,
    string SuggestedNextPvNo,
    DateOnly NonPettyStartDate);

/// <summary>One SQL Accounting customer (<c>AR_CUSTOMER</c>, Role "AR") or supplier (<c>AP_SUPPLIER</c>, Role "AP") with its primary branch.</summary>
public sealed record AccountingCompanyRow(
    string Role,
    string Code,
    string CompanyName,
    string Status,
    string Brn,
    string Brn2,
    string Tin,
    string CreditTerm,
    decimal CreditLimit,
    decimal Outstanding,
    string Address,
    string Postcode,
    string City,
    string State,
    string Attention,
    string Phone1,
    string Phone2,
    string Mobile,
    string Email,
    DateTime? LastModified,
    DateOnly? LastTxnDate);

/// <summary>One <c>AR_CUSTOMERBANKACC</c> / <c>AP_SUPPLIERBANKACC</c> row.</summary>
public sealed record AccountingCompanyBankAccountRow(string Role, string Code, string Bank, string AccNo, string AccName, bool IsActive);

/// <summary>Read-only AR/AP company + bank account snapshot for Company Manager.</summary>
public sealed record AccountingCompanySyncSnapshot(
    List<AccountingCompanyRow> Customers,
    List<AccountingCompanyRow> Suppliers,
    List<AccountingCompanyBankAccountRow> BankAccounts,
    DateTime FetchedAtUtc);

/// <summary>
/// Read-only access to the SKSB SQL Accounting Firebird database (<c>ACC-0007.FDB</c>). Every query runs inside a
/// read-only, read-committed transaction; this service never writes to SQL Accounting.
/// </summary>
public class FirebirdAccountingService
{
    // =========================================================================
    // 2. EMBEDDED READ-ONLY CONNECTION CONFIG
    // =========================================================================
    public const string PrimaryHost = "192.168.35.10";
    public static readonly string[] Hosts = [PrimaryHost];
    public const int Port = 3050;
#if DEBUG
    public const string DatabasePath = @"C:\eStream\SQLAccounting\DB\ACC-DEBUG.FDB";
#else
    public const string DatabasePath = @"C:\eStream\SQLAccounting\DB\ACC-0007.FDB";
#endif
    public const string UserId = "SKSB_RO";
    public const string Password = "s5PY8uhqJTYkv3lhaBV5";
    public const int ConnectionTimeoutSeconds = 5;
    public const int CommandTimeoutSeconds = 10;

    private const string ServiceTag = "SQL Accounting";
    private const string SqlProjects = "SELECT CODE, DESCRIPTION, ISACTIVE FROM PROJECT ORDER BY CODE";
    private const string SqlClaimAccounts =
        "SELECT DOCKEY, PARENT, CODE, DESCRIPTION, ACCTYPE FROM GL_ACC WHERE ACCTYPE IN ('CO', 'EP', 'FA') ORDER BY CODE";

    /// <summary>Parents whose " - "-suffixed children are per-vehicle sub-accounts.</summary>
    public const string VehicleRepairGlCode = "906-000";
    public const string VehicleUpkeepGlCode = "960-000";
    public const string VehicleAssetGlCode = "200-400";

    public static string BuildConnectionString(string host) =>
        BuildFirebirdConnectionString(host, Port, DatabasePath, UserId, Password, ConnectionTimeoutSeconds);

    // =========================================================================
    // 3. PROJECT FETCH (primary host)
    // =========================================================================
    /// <summary>Every SQL Accounting project (blank codes skipped). Throws <see cref="InvalidOperationException"/> when the host fails.</summary>
    public List<AccountingProjectRow> FetchProjects()
    {
        return RunReadOnly("projects", (conn, trans) =>
        {
            var list = new List<AccountingProjectRow>();
            using var cmd = new FbCommand(SqlProjects, conn, trans) { CommandTimeout = CommandTimeoutSeconds };
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                string code = Str(reader, 0);
                if (string.IsNullOrWhiteSpace(code)) continue;
                list.Add(new AccountingProjectRow(code, Str(reader, 1), Bool(reader, 2)));
            }
            return list;
        });
    }

    // =========================================================================
    // 4. CLAIM ACCOUNT FETCH (GL_ACC 'CO' / 'EP', per-vehicle children collapsed)
    // =========================================================================
    /// <summary>
    /// Claimable GL accounts. Children of 906-000 / 960-000 whose description carries " - &lt;plate&gt;" are split
    /// into <see cref="AccountingClaimAccountsResult.VehicleGlAccounts"/>; everything else (incl. the two parents,
    /// flagged <c>RequiresVehiclePlate</c>) is a claim type. Root nodes (<c>_CO_</c>, <c>_EP_</c>) are skipped.
    /// </summary>
    public AccountingClaimAccountsResult FetchClaimAccounts()
    {
        var raw = RunReadOnly("claim accounts", (conn, trans) =>
        {
            var rows = new List<(long DocKey, long Parent, string Code, string Description, string AccType)>();
            using var cmd = new FbCommand(SqlClaimAccounts, conn, trans) { CommandTimeout = CommandTimeoutSeconds };
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                string code = Str(reader, 2);
                if (string.IsNullOrWhiteSpace(code) || code.StartsWith('_')) continue;
                rows.Add((Long(reader, 0), reader.IsDBNull(1) ? long.MinValue : Long(reader, 1), code,
                    NormalizeDescription(Str(reader, 3)), Str(reader, 4).ToUpperInvariant()));
            }
            return rows;
        });

        long? repairKey = raw.Where(r => r.Code == VehicleRepairGlCode).Select(r => (long?)r.DocKey).FirstOrDefault();
        long? upkeepKey = raw.Where(r => r.Code == VehicleUpkeepGlCode).Select(r => (long?)r.DocKey).FirstOrDefault();

        long? assetKey = raw.Where(r => r.Code == VehicleAssetGlCode).Select(r => (long?)r.DocKey).FirstOrDefault();

        var claimTypes = new List<AccountingClaimTypeRow>();
        var vehicles = new List<AccountingVehicleGlRow>();

        foreach (var r in raw)
        {
            string? parentCode = repairKey.HasValue && r.Parent == repairKey.Value ? VehicleRepairGlCode
                : upkeepKey.HasValue && r.Parent == upkeepKey.Value ? VehicleUpkeepGlCode
                : assetKey.HasValue && r.Parent == assetKey.Value ? VehicleAssetGlCode
                : null;

            int sep = r.Description.IndexOf(" - ", StringComparison.Ordinal);
            if (parentCode != null && sep >= 0)
            {
                string rest = r.Description[(sep + 3)..];
                int sep2 = rest.IndexOf(" - ", StringComparison.Ordinal);
                string plateToken = sep2 >= 0 ? rest[..sep2] : rest;
                vehicles.Add(new AccountingVehicleGlRow(
                    r.Code,
                    parentCode,
                    SKSB_App.Core.Types.VehicleGlAccountRecord.NormalizePlateKey(plateToken),
                    r.Description,
                    r.Description.Contains("disposal", StringComparison.OrdinalIgnoreCase)));
                // Vehicle-specific GL codes are also imported as claim types (no continue).
            }

            bool isVehicleParent = r.Code is VehicleRepairGlCode or VehicleUpkeepGlCode or VehicleAssetGlCode;
            string description = r.Code == VehicleRepairGlCode
                ? r.Description.Replace("REPAIP OF MOTOR VEHICLE", "REPAIR OF MOTOR VEHICLE", StringComparison.OrdinalIgnoreCase)
                : r.Description;
            claimTypes.Add(new AccountingClaimTypeRow(r.Code, description, r.AccType, isVehicleParent));
        }

        return new AccountingClaimAccountsResult(claimTypes, vehicles);
    }

    // =========================================================================
    // 4b. PAYMENT ACCOUNT FETCH (GL_ACC 'BA' / 'CH')
    // =========================================================================
    private const string SqlPaymentAccounts =
        "SELECT CODE, DESCRIPTION, SPECIALACCTYPE FROM GL_ACC WHERE SPECIALACCTYPE IN ('BA', 'CH') ORDER BY CODE";

    /// <summary>Bank / cash GL accounts (parent root <c>310-000</c> and blank codes skipped).</summary>
    public List<AccountingPaymentAccountRow> FetchPaymentAccounts()
    {
        return RunReadOnly("payment accounts", (conn, trans) =>
        {
            var list = new List<AccountingPaymentAccountRow>();
            using var cmd = new FbCommand(SqlPaymentAccounts, conn, trans) { CommandTimeout = CommandTimeoutSeconds };
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                string code = Str(reader, 0).Trim();
                if (string.IsNullOrWhiteSpace(code) || code == "310-000") continue;
                list.Add(new AccountingPaymentAccountRow(code, NormalizeDescription(Str(reader, 1)), Str(reader, 2).Trim().ToUpperInvariant()));
            }
            return list;
        });
    }

    // =========================================================================
    // 5. PV EXPORT PRECHECK (duplicate PV No, payment method GL, active projects)
    // =========================================================================
    /// <summary>Read-only live check before writing a Cash Book PV CSV. Throws <see cref="InvalidOperationException"/> when the host fails.</summary>
    public AccountingPvPrecheckResult CheckPvExportReadiness(string pvNo, string paymentMethodCode)
    {
        return RunReadOnly("PV export precheck", (conn, trans) =>
        {
            bool pvNoExists = false, pvNoCancelled = false;
            if (!string.IsNullOrWhiteSpace(pvNo))
            {
                using var cmd = new FbCommand("SELECT FIRST 1 DOCNO, CANCELLED FROM GL_CB WHERE UPPER(TRIM(DOCNO)) = @PvNo", conn, trans)
                    { CommandTimeout = CommandTimeoutSeconds };
                cmd.Parameters.Add(new FbParameter("@PvNo", pvNo.Trim().ToUpperInvariant()));
                using var reader = cmd.ExecuteReader();
                if (reader.Read())
                {
                    pvNoExists = true;
                    pvNoCancelled = Bool(reader, 1);
                }
            }

            bool pmExists = false, pmIsCashOrBank = false;
            string pmDesc = string.Empty;
            if (!string.IsNullOrWhiteSpace(paymentMethodCode))
            {
                using var cmd = new FbCommand("SELECT FIRST 1 CODE, DESCRIPTION, SPECIALACCTYPE FROM GL_ACC WHERE UPPER(TRIM(CODE)) = @Code", conn, trans)
                    { CommandTimeout = CommandTimeoutSeconds };
                cmd.Parameters.Add(new FbParameter("@Code", paymentMethodCode.Trim().ToUpperInvariant()));
                using var reader = cmd.ExecuteReader();
                if (reader.Read())
                {
                    pmExists = true;
                    pmDesc = NormalizeDescription(Str(reader, 1));
                    string special = Str(reader, 2).ToUpperInvariant();
                    pmIsCashOrBank = special is "BA" or "CH";
                }
            }

            var activeProjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var cmd = new FbCommand(SqlProjects, conn, trans) { CommandTimeout = CommandTimeoutSeconds })
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    string code = Str(reader, 0);
                    if (!string.IsNullOrWhiteSpace(code) && Bool(reader, 2)) activeProjects.Add(code.Trim());
                }
            }

            return new AccountingPvPrecheckResult(pvNoExists, pvNoCancelled, pmExists, pmDesc, pmIsCashOrBank, activeProjects);
        });
    }

    // =========================================================================
    // 6. PETTY CASH PV SYNC SNAPSHOT (GL_CB + GL_CBDTL)
    // =========================================================================
    private const string SqlActivePvNos =
        "SELECT DOCNO FROM GL_CB WHERE COALESCE(CANCELLED, FALSE) = FALSE AND COALESCE(TRIM(DOCNO), '') <> ''";

    private const string SqlPettyCashLines = @"
SELECT h.DOCKEY, d.DTLKEY, d.SEQ, h.DOCNO, h.DOCDATE, h.PAYMENTMETHOD,
       d.CODE, d.PROJECT, d.DESCRIPTION, d.GST_DOCDATE, d.GST_DOCNO,
       d.COMPANYNAME, d.AMOUNT, d.TAX, d.TAXAMT
FROM GL_CB h
JOIN GL_CBDTL d ON d.DOCKEY = h.DOCKEY
WHERE COALESCE(h.CANCELLED, FALSE) = FALSE
  AND UPPER(COALESCE(h.DESCRIPTION, '')) LIKE '%PETTY%'
ORDER BY h.DOCDATE DESC, h.DOCNO DESC, d.SEQ ASC";

    /// <summary>Non-cancelled petty cash PV lines, all active PV numbers and the suggested next "PV-n" number.</summary>
    public AccountingPettyCashSyncSnapshot FetchPettyCashSyncSnapshot()
    {
        return RunReadOnly("petty cash PVs", (conn, trans) =>
        {
            var activePvNos = ReadActivePvNos(conn, trans);
            string suggested = SuggestNextPvNo(activePvNos);

            var lines = new List<AccountingPettyCashLine>();
            using (var cmd = new FbCommand(SqlPettyCashLines, conn, trans) { CommandTimeout = 30 })
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    long dtlKey = Long(reader, 1);
                    var docDate = Date(reader, 4);
                    if (dtlKey <= 0 || docDate == null) continue;
                    lines.Add(new AccountingPettyCashLine(
                        Long(reader, 0), dtlKey, (int)Long(reader, 2), Str(reader, 3).Trim(), docDate.Value,
                        Str(reader, 5).Trim(), Str(reader, 6).Trim(), Str(reader, 7).Trim(),
                        NormalizeDescription(Str(reader, 8)), Date(reader, 9), Str(reader, 10).Trim(),
                        NormalizeDescription(Str(reader, 11)), Dec(reader, 12), Str(reader, 13).Trim(), Dec(reader, 14)));
                }
            }

            return new AccountingPettyCashSyncSnapshot(lines, activePvNos, suggested);
        });
    }

    private static HashSet<string> ReadActivePvNos(FbConnection conn, FbTransaction trans)
    {
        var activePvNos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using var cmd = new FbCommand(SqlActivePvNos, conn, trans) { CommandTimeout = CommandTimeoutSeconds };
        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            string no = Str(reader, 0).Trim();
            if (no.Length > 0) activePvNos.Add(no);
        }
        return activePvNos;
    }

    /// <summary>Highest "PV-n" + 1 (zero-padding preserved); "" when no PV-n exists.</summary>
    private static string SuggestNextPvNo(HashSet<string> activePvNos)
    {
        long maxNum = -1;
        int width = 1;
        foreach (string no in activePvNos)
        {
            var m = System.Text.RegularExpressions.Regex.Match(no, @"^PV-(\d+)$",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);
            if (!m.Success || !long.TryParse(m.Groups[1].Value, System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out long n)) continue;
            if (n > maxNum) { maxNum = n; width = Math.Max(1, m.Groups[1].Value.Length); }
        }
        return maxNum < 0
            ? string.Empty
            : $"PV-{(maxNum + 1).ToString($"D{width}", System.Globalization.CultureInfo.InvariantCulture)}";
    }

    // =========================================================================
    // 6b. MONEY FLOW SYNC SNAPSHOT (cash book + open AP/AR invoices + AP knock-offs)
    // =========================================================================
    private const string SqlCashBookLines = @"
SELECT h.DOCKEY, d.DTLKEY, d.SEQ, COALESCE(h.DOCTYPE, ''), COALESCE(h.FROMDOCTYPE, ''),
       COALESCE(h.DESCRIPTION, ''), h.DOCNO, h.DOCDATE, COALESCE(h.PAYMENTMETHOD, ''),
       COALESCE(d.CODE, ''), COALESCE(d.PROJECT, ''), COALESCE(d.DESCRIPTION, ''),
       d.GST_DOCDATE, COALESCE(d.GST_DOCNO, ''),
       COALESCE(NULLIF(TRIM(d.COMPANYNAME), ''), NULLIF(TRIM(h.COMPANYNAME), ''), NULLIF(TRIM(sup.COMPANYNAME), ''), NULLIF(TRIM(cust.COMPANYNAME), ''), CASE WHEN UPPER(COALESCE(h.DESCRIPTION, '')) NOT LIKE '%PETTY%' AND UPPER(COALESCE(h.DESCRIPTION, '')) NOT LIKE '%SALARY%' THEN TRIM(h.DESCRIPTION) ELSE '' END, ''),
       d.AMOUNT, COALESCE(d.TAX, ''), d.TAXAMT
FROM GL_CB h
JOIN GL_CBDTL d ON d.DOCKEY = h.DOCKEY
LEFT JOIN AP_SUPPLIER sup ON sup.CODE = d.CODE
LEFT JOIN AR_CUSTOMER cust ON cust.CODE = d.CODE
WHERE COALESCE(h.CANCELLED, FALSE) = FALSE
  AND (UPPER(COALESCE(h.DESCRIPTION, '')) LIKE '%PETTY%' OR h.DOCDATE >= @StartDate)
ORDER BY h.DOCDATE DESC, h.DOCNO DESC, d.SEQ ASC";

    private const string SqlOpenSupplierInvoices = @"
SELECT i.DOCKEY, i.DOCNO, i.DOCDATE, i.DUEDATE, COALESCE(i.CODE, ''), COALESCE(s.COMPANYNAME, ''),
       COALESCE(i.DESCRIPTION, ''), COALESCE(i.PROJECT, ''), i.DOCAMT, COALESCE(i.PAYMENTAMT, 0),
       COALESCE((SELECT FIRST 1 TRIM(d.ACCOUNT) FROM AP_PIDTL d WHERE d.DOCKEY = i.DOCKEY AND COALESCE(TRIM(d.ACCOUNT), '') <> '' ORDER BY ABS(COALESCE(d.AMOUNT, 0)) DESC, d.SEQ ASC), ''), ''
FROM AP_PI i
LEFT JOIN AP_SUPPLIER s ON s.CODE = i.CODE
WHERE COALESCE(i.CANCELLED, FALSE) = FALSE
  AND (i.DOCAMT - COALESCE(i.PAYMENTAMT, 0)) > 0.01
  AND i.DOCDATE >= @StartDate
ORDER BY i.DOCDATE DESC, i.DOCKEY DESC";

    private const string SqlOpenCustomerInvoices = @"
SELECT i.DOCKEY, i.DOCNO, i.DOCDATE, i.DUEDATE, COALESCE(i.CODE, ''), COALESCE(c.COMPANYNAME, ''),
       COALESCE(i.DESCRIPTION, ''), COALESCE(i.PROJECT, ''), i.DOCAMT, COALESCE(i.PAYMENTAMT, 0),
       COALESCE((SELECT FIRST 1 TRIM(d.ACCOUNT) FROM AR_IVDTL d WHERE d.DOCKEY = i.DOCKEY AND COALESCE(TRIM(d.ACCOUNT), '') <> '' ORDER BY ABS(COALESCE(d.AMOUNT, 0)) DESC, d.SEQ ASC), ''),
       COALESCE((SELECT FIRST 1 TRIM(s.DOCREF1) FROM SL_IV s WHERE s.DOCNO = i.DOCNO AND COALESCE(s.CANCELLED, FALSE) = FALSE), '')
FROM AR_IV i
LEFT JOIN AR_CUSTOMER c ON c.CODE = i.CODE
WHERE COALESCE(i.CANCELLED, FALSE) = FALSE
  AND (i.DOCAMT - COALESCE(i.PAYMENTAMT, 0)) > 0.01
  AND i.DOCDATE >= @StartDate
ORDER BY i.DOCDATE DESC, i.DOCKEY DESC";

    private const string SqlApKnockoffs = @"
SELECT k.FROMDOCKEY, k.TODOCKEY, COALESCE(p.DOCNO, ''), p.DOCDATE, COALESCE(pi.DOCNO, '')
FROM AP_KNOCKOFF k
JOIN AP_SP p ON p.DOCKEY = k.FROMDOCKEY
LEFT JOIN AP_PI pi ON pi.DOCKEY = k.TODOCKEY
WHERE k.FROMDOCTYPE = 'SP'
  AND COALESCE(p.CANCELLED, FALSE) = FALSE
  AND p.DOCDATE >= @StartDate";

    /// <summary>
    /// Unified money-flow snapshot: every non-cancelled cash book line (petty cash PVs of any date, everything else from
    /// <paramref name="nonPettyStartDate"/>), open AP/AR invoices and AP knock-off links. Default start 2025-01-01.
    /// </summary>
    public AccountingMoneyFlowSyncSnapshot FetchMoneyFlowSyncSnapshot(DateOnly? nonPettyStartDate = null)
    {
        DateOnly start = nonPettyStartDate ?? new DateOnly(2025, 1, 1);
        DateTime startParam = start.ToDateTime(TimeOnly.MinValue);

        return RunReadOnly("money flow", (conn, trans) =>
        {
            var activePvNos = ReadActivePvNos(conn, trans);
            string suggested = SuggestNextPvNo(activePvNos);

            var cashLines = new List<AccountingCashBookLine>();
            using (var cmd = new FbCommand(SqlCashBookLines, conn, trans) { CommandTimeout = 30 })
            {
                cmd.Parameters.AddWithValue("@StartDate", startParam);
                using var reader = cmd.ExecuteReader();
                while (reader.Read())
                {
                    long dtlKey = Long(reader, 1);
                    var docDate = Date(reader, 7);
                    if (dtlKey <= 0 || docDate == null) continue;
                    cashLines.Add(new AccountingCashBookLine(
                        Long(reader, 0), dtlKey, (int)Long(reader, 2),
                        Str(reader, 3).Trim().ToUpperInvariant(), Str(reader, 4).Trim().ToUpperInvariant(),
                        NormalizeDescription(Str(reader, 5)), Str(reader, 6).Trim(), docDate.Value,
                        Str(reader, 8).Trim(), Str(reader, 9).Trim(), Str(reader, 10).Trim(),
                        NormalizeDescription(Str(reader, 11)), Date(reader, 12), Str(reader, 13).Trim(),
                        NormalizeDescription(Str(reader, 14)), Dec(reader, 15), Str(reader, 16).Trim(), Dec(reader, 17)));
                }
            }

            List<AccountingOpenInvoiceRow> ReadInvoices(string sql, string sourceTable)
            {
                var rows = new List<AccountingOpenInvoiceRow>();
                using var cmd = new FbCommand(sql, conn, trans) { CommandTimeout = 30 };
                cmd.Parameters.AddWithValue("@StartDate", startParam);
                using var reader = cmd.ExecuteReader();
                while (reader.Read())
                {
                    long docKey = Long(reader, 0);
                    var docDate = Date(reader, 2);
                    if (docKey <= 0 || docDate == null) continue;
                    decimal docAmt = Dec(reader, 8), paid = Dec(reader, 9);
                    rows.Add(new AccountingOpenInvoiceRow(
                        sourceTable, docKey, Str(reader, 1).Trim(), docDate.Value, Date(reader, 3),
                        Str(reader, 4).Trim(), NormalizeDescription(Str(reader, 5)), NormalizeDescription(Str(reader, 6)),
                        Str(reader, 7).Trim(), docAmt, paid, decimal.Round(docAmt - paid, 2),
                        Str(reader, 10).Trim(), Str(reader, 11).Trim()));
                }
                return rows;
            }

            var supplierInvoices = ReadInvoices(SqlOpenSupplierInvoices, "AP_PI");
            var customerInvoices = ReadInvoices(SqlOpenCustomerInvoices, "AR_IV");

            var knockoffs = new List<AccountingApKnockoffLink>();
            using (var cmd = new FbCommand(SqlApKnockoffs, conn, trans) { CommandTimeout = 30 })
            {
                cmd.Parameters.AddWithValue("@StartDate", startParam);
                using var reader = cmd.ExecuteReader();
                while (reader.Read())
                    knockoffs.Add(new AccountingApKnockoffLink(Long(reader, 0), Long(reader, 1), Str(reader, 2).Trim(), Date(reader, 3), Str(reader, 4).Trim()));
            }

            return new AccountingMoneyFlowSyncSnapshot(cashLines, supplierInvoices, customerInvoices, knockoffs,
                activePvNos, suggested, start);
        });
    }

    // =========================================================================
    // 6c. COMPANY SYNC SNAPSHOT (AR_CUSTOMER / AP_SUPPLIER + primary branch + bank accounts)
    // =========================================================================
    private const string SqlCustomers = "SELECT CODE, COMPANYNAME, STATUS, BRN, BRN2, TIN, CREDITTERM, CREDITLIMIT, OUTSTANDING, LASTMODIFIED FROM AR_CUSTOMER ORDER BY CODE";
    private const string SqlSuppliers = "SELECT CODE, COMPANYNAME, STATUS, BRN, BRN2, TIN, CREDITTERM, CREDITLIMIT, OUTSTANDING, LASTMODIFIED FROM AP_SUPPLIER ORDER BY CODE";
    private const string SqlCustomerBranches =
        "SELECT CODE, ADDRESS1, ADDRESS2, ADDRESS3, ADDRESS4, ATTENTION, PHONE1, PHONE2, MOBILE, EMAIL, POSTCODE, CITY, STATE FROM AR_CUSTOMERBRANCH ORDER BY CODE, DTLKEY";
    private const string SqlSupplierBranches =
        "SELECT CODE, ADDRESS1, ADDRESS2, ADDRESS3, ADDRESS4, ATTENTION, PHONE1, PHONE2, MOBILE, EMAIL, POSTCODE, CITY, STATE FROM AP_SUPPLIERBRANCH ORDER BY CODE, DTLKEY";
    private const string SqlCustomerBankAccounts = "SELECT CODE, BANK, ACCNO, ACCNAME, ISACTIVE FROM AR_CUSTOMERBANKACC ORDER BY CODE, ACCNO";
    private const string SqlSupplierBankAccounts = "SELECT CODE, BANK, ACCNO, ACCNAME, ISACTIVE FROM AP_SUPPLIERBANKACC ORDER BY CODE, ACCNO";
    private const string SqlCustomerLastTxn = "SELECT CODE, MAX(DOCDATE) FROM AR_IV WHERE COALESCE(CANCELLED, FALSE) = FALSE GROUP BY CODE";
    private const string SqlSupplierLastTxn = "SELECT CODE, MAX(DOCDATE) FROM AP_PI WHERE COALESCE(CANCELLED, FALSE) = FALSE GROUP BY CODE";

    /// <summary>
    /// Every customer and supplier with exactly one (first, by DTLKEY) branch each, all bank accounts, and a best-effort
    /// last transaction date. Strictly read-only. Throws <see cref="InvalidOperationException"/> when the host fails.
    /// </summary>
    public AccountingCompanySyncSnapshot FetchCompanySyncSnapshot()
    {
        return RunReadOnly("company sync", (conn, trans) =>
        {
            var customers = ReadCompanies(conn, trans, "AR", SqlCustomers, SqlCustomerBranches, SqlCustomerLastTxn);
            var suppliers = ReadCompanies(conn, trans, "AP", SqlSuppliers, SqlSupplierBranches, SqlSupplierLastTxn);

            var banks = new List<AccountingCompanyBankAccountRow>();
            foreach (var (role, sql) in new[] { ("AR", SqlCustomerBankAccounts), ("AP", SqlSupplierBankAccounts) })
            {
                using var cmd = new FbCommand(sql, conn, trans) { CommandTimeout = 30 };
                using var reader = cmd.ExecuteReader();
                while (reader.Read())
                {
                    string code = Str(reader, 0).Trim(), accNo = Str(reader, 2).Trim();
                    if (code.Length == 0 || accNo.Length == 0) continue;
                    banks.Add(new AccountingCompanyBankAccountRow(role, code, NormalizeDescription(Str(reader, 1)), accNo,
                        NormalizeDescription(Str(reader, 3)), Bool(reader, 4)));
                }
            }

            return new AccountingCompanySyncSnapshot(customers, suppliers, banks, DateTime.UtcNow);
        });
    }

    private static List<AccountingCompanyRow> ReadCompanies(FbConnection conn, FbTransaction trans, string role,
        string sqlCompanies, string sqlBranches, string sqlLastTxn)
    {
        // First branch per CODE (ordered by DTLKEY) so multi-branch companies never multiply rows.
        var branches = new Dictionary<string, (string Address, string Postcode, string City, string State, string Attention, string P1, string P2, string Mobile, string Email)>(StringComparer.OrdinalIgnoreCase);
        using (var cmd = new FbCommand(sqlBranches, conn, trans) { CommandTimeout = 30 })
        using (var reader = cmd.ExecuteReader())
        {
            while (reader.Read())
            {
                string code = Str(reader, 0).Trim();
                if (code.Length == 0 || branches.ContainsKey(code)) continue;
                string address = NormalizeDescription(string.Join(" ", new[] { Str(reader, 1), Str(reader, 2), Str(reader, 3), Str(reader, 4) }
                    .Select(s => s.Trim()).Where(s => s.Length > 0)));
                branches[code] = (address, Str(reader, 10).Trim(), Str(reader, 11).Trim(), Str(reader, 12).Trim(),
                    Str(reader, 5).Trim(), Str(reader, 6).Trim(), Str(reader, 7).Trim(), Str(reader, 8).Trim(), Str(reader, 9).Trim());
            }
        }

        // Best-effort: a failure here must not lose the company list.
        var lastTxn = new Dictionary<string, DateOnly>(StringComparer.OrdinalIgnoreCase);
        try
        {
            using var cmd = new FbCommand(sqlLastTxn, conn, trans) { CommandTimeout = 30 };
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                string code = Str(reader, 0).Trim();
                var d = Date(reader, 1);
                if (code.Length > 0 && d.HasValue) lastTxn[code] = d.Value;
            }
        }
        catch (Exception ex)
        {
            SKSB_App.Core.Diagnostics.AppLogger.Warn($"[{ServiceTag}] {role} last transaction date lookup skipped: {ex.Message}");
        }

        var rows = new List<AccountingCompanyRow>();
        using (var cmd = new FbCommand(sqlCompanies, conn, trans) { CommandTimeout = 30 })
        using (var reader = cmd.ExecuteReader())
        {
            while (reader.Read())
            {
                string code = Str(reader, 0).Trim();
                if (code.Length == 0) continue;
                branches.TryGetValue(code, out var b);
                DateTime? modified = ParseLastModified(reader, 9);
                rows.Add(new AccountingCompanyRow(role, code, NormalizeDescription(Str(reader, 1)), Str(reader, 2).Trim(),
                    Str(reader, 3).Trim(), Str(reader, 4).Trim(), Str(reader, 5).Trim(), Str(reader, 6).Trim(),
                    Dec(reader, 7), Dec(reader, 8),
                    b.Address ?? string.Empty, b.Postcode ?? string.Empty, b.City ?? string.Empty, b.State ?? string.Empty,
                    b.Attention ?? string.Empty, b.P1 ?? string.Empty, b.P2 ?? string.Empty, b.Mobile ?? string.Empty, b.Email ?? string.Empty,
                    modified, lastTxn.TryGetValue(code, out var ltd) ? ltd : null));
            }
        }
        return rows;
    }

    /// <summary>
    /// SQL Accounting stores LASTMODIFIED as Int64 Unix epoch seconds (0 = unset).
    /// Accepts DateTime or integer epoch; returns null for unset/invalid values.
    /// </summary>
    private static DateTime? ParseLastModified(FbDataReader reader, int ordinal)
    {
        if (reader.IsDBNull(ordinal)) return null;
        object v = reader.GetValue(ordinal);
        if (v is DateTime dt) return dt;
        if (v is long or int or short)
        {
            long unix = Convert.ToInt64(v, System.Globalization.CultureInfo.InvariantCulture);
            if (unix <= 0) return null;
            try { return DateTimeOffset.FromUnixTimeSeconds(unix).UtcDateTime; }
            catch (ArgumentOutOfRangeException) { return null; }
        }
        return null;
    }

    /// <summary>CR/LF -> space, runs of spaces collapsed, trimmed.</summary>
    private static string NormalizeDescription(string s)
    {
        s = (s ?? string.Empty).Replace("\r", " ").Replace("\n", " ");
        while (s.Contains("  ", StringComparison.Ordinal)) s = s.Replace("  ", " ");
        return s.Trim();
    }

    /// <summary>Runs <paramref name="body"/> in a read-only transaction on the primary host.</summary>
    private static T RunReadOnly<T>(string label, Func<FbConnection, FbTransaction, T> body) =>
        RunFirebirdReadOnly(ServiceTag, Hosts, BuildConnectionString, label,
            (conn, trans, _) => body(conn, trans));
}
