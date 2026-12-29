namespace SKSB_App.Core.Integration.Erp;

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
/// Read-only SQL Accounting access, routed through the authenticated SKSB_Server ERP proxy (<c>/api/erp/accounting/...</c>).
/// The client never connects to Firebird directly.
/// </summary>
public class FirebirdAccountingService
{
    private const string ServiceTag = "SQL Accounting";

    /// <summary>Parents whose " - "-suffixed children are per-vehicle sub-accounts.</summary>
    public const string VehicleRepairGlCode = "906-000";
    public const string VehicleUpkeepGlCode = "960-000";
    public const string VehicleAssetGlCode = "200-400";

    private static string Dbg => ErpProxyClient.IsDebugBuild.ToString().ToLowerInvariant();

    /// <summary>Every SQL Accounting project (blank codes skipped). Throws <see cref="InvalidOperationException"/> when the proxy fails.</summary>
    public List<AccountingProjectRow> FetchProjects() =>
        ErpProxyClient.GetJson<List<AccountingProjectRow>>($"/api/erp/accounting/projects?debug={Dbg}", ServiceTag);

    /// <summary>Claimable GL accounts plus per-vehicle GL sub-accounts.</summary>
    public AccountingClaimAccountsResult FetchClaimAccounts() =>
        ErpProxyClient.GetJson<AccountingClaimAccountsResult>($"/api/erp/accounting/claim-accounts?debug={Dbg}", ServiceTag);

    /// <summary>Bank / cash GL accounts.</summary>
    public List<AccountingPaymentAccountRow> FetchPaymentAccounts() =>
        ErpProxyClient.GetJson<List<AccountingPaymentAccountRow>>($"/api/erp/accounting/payment-accounts?debug={Dbg}", ServiceTag);

    /// <summary>Read-only live check before writing a Cash Book PV CSV.</summary>
    public AccountingPvPrecheckResult CheckPvExportReadiness(string pvNo, string paymentMethodCode) =>
        ErpProxyClient.GetJson<AccountingPvPrecheckResult>(
            $"/api/erp/accounting/pv-precheck?pvNo={Uri.EscapeDataString(pvNo ?? "")}&paymentMethodCode={Uri.EscapeDataString(paymentMethodCode ?? "")}&debug={Dbg}", ServiceTag);

    /// <summary>Non-cancelled petty cash PV lines, all active PV numbers and the suggested next "PV-n" number.</summary>
    public AccountingPettyCashSyncSnapshot FetchPettyCashSyncSnapshot() =>
        ErpProxyClient.GetJson<AccountingPettyCashSyncSnapshot>($"/api/erp/accounting/petty-cash-snapshot?debug={Dbg}", ServiceTag);

    /// <summary>Unified money-flow snapshot (default non-petty start 2025-01-01 applied server-side).</summary>
    public AccountingMoneyFlowSyncSnapshot FetchMoneyFlowSyncSnapshot(DateOnly? nonPettyStartDate = null)
    {
        string url = $"/api/erp/accounting/money-flow-snapshot?debug={Dbg}";
        if (nonPettyStartDate.HasValue)
            url += $"&nonPettyStartDate={nonPettyStartDate.Value:yyyy-MM-dd}";
        return ErpProxyClient.GetJson<AccountingMoneyFlowSyncSnapshot>(url, ServiceTag);
    }

    /// <summary>AR/AP company + bank account snapshot for Company Manager.</summary>
    public AccountingCompanySyncSnapshot FetchCompanySyncSnapshot() =>
        ErpProxyClient.GetJson<AccountingCompanySyncSnapshot>($"/api/erp/accounting/company-snapshot?debug={Dbg}", ServiceTag);
}
