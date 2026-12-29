namespace SKSB_App.ClaimManager;

using System.Globalization;
using SKSB_App.Core.Localization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;
using SKSB_App.Core.Integration.Auth;

internal static class ServerSyncCommands
{
    private const string Module = "ClaimManager";

    // =========================================================================
    // 1. DELTA BASELINE & IN-MEMORY LOOKUP CACHES
    // =========================================================================
    // Rows as last loaded from the server; diffing the sheet against them yields the delta to save.
    private static readonly TableBaseline<long> ClaimBaseline = new();

    private static readonly object _cacheSync = new();
    private static List<ClaimTypeRecord> _claimTypes = new();
    private static List<ServerDispatcher.InventoryLookupEntry> _inventoryChoices = new();
    private static List<VehicleGlAccountRecord> _vehicleGlAccounts = new();
    private static Dictionary<string, string> _projectSqlMap = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, string> _projectStatusMap = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, string> _projectVehiclePlateMap = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, string> _projectNameMap = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, string> _projectTypeMap = new(StringComparer.OrdinalIgnoreCase);
    private static Dictionary<string, string> _projectCompanyMap = new(StringComparer.OrdinalIgnoreCase);
    private static List<string> _internalCompanies = new();
    private static string? _payrollApplyError;
    private static Dictionary<string, DateOnly?> _projectStartDateMap = new(StringComparer.OrdinalIgnoreCase);
    private static List<string> _sortedProjectCodes = new();
    private static ServerDispatcher.ClaimProjectMatcher _projectMatcher = ServerDispatcher.ClaimProjectMatcher.Empty;
    private static Dictionary<long, string> _staffNameMap = new();
    private static bool _cachesLoaded;

    // ERP sync state (guarded by _cacheSync).
    private static HashSet<string> _activeErpPvNos = new(StringComparer.OrdinalIgnoreCase);
    private static string _suggestedNextPvNo = string.Empty;
    private static List<AccountingPaymentAccountRow> _paymentAccounts = new();
    private static string? _pendingErpSyncWarning;
    private static Dictionary<long, ClaimRecord> _baselineRecords = new();

    // Surgical post-save refresh state (guarded by _cacheSync): MAX(updated_at) / COUNT(*) of claims_master as last seen.
    private static DateTime? _lastServerMaxUpdatedAt;
    private static int? _lastServerCount;

    /// <summary>Records a PV number the bridge just created so its claims count as synced before the next ERP mirror.</summary>
    internal static void RecordSyncedPvNo(string pvNo)
    {
        if (string.IsNullOrWhiteSpace(pvNo)) return;
        lock (_cacheSync) _activeErpPvNos.Add(pvNo.Trim());
    }

    internal static bool IsPvSyncedInErp(string? pvNo)
    {
        if (string.IsNullOrWhiteSpace(pvNo)) return false;
        lock (_cacheSync) return _activeErpPvNos.Contains(pvNo.Trim());
    }

    private static readonly System.Text.RegularExpressions.Regex PvNumberRegex =
        new(@"^\s*PV-(\d+)\s*$", System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>
    /// Next free "PV-#####" number: max of (SQL Accounting suggestion - 1), every active ERP PV and
    /// <paramref name="usedSheetPvNos"/>, plus one. Zero-padding of the widest number seen is preserved. Empty when nothing is known.
    /// </summary>
    internal static string ComputeNextAvailablePvNo(IEnumerable<string> usedSheetPvNos)
    {
        long max = -1;
        int width = 0;
        void Consider(string? pv, long offset = 0)
        {
            var m = PvNumberRegex.Match(pv ?? string.Empty);
            if (!m.Success || !long.TryParse(m.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out long n)) return;
            n += offset;
            if (n > max) max = n;
            if (m.Groups[1].Value.Length > width) width = m.Groups[1].Value.Length;
        }

        string suggested;
        List<string> erp;
        lock (_cacheSync) { suggested = _suggestedNextPvNo; erp = _activeErpPvNos.ToList(); }
        Consider(suggested, -1);
        foreach (var pv in erp) Consider(pv);
        foreach (var pv in usedSheetPvNos ?? Enumerable.Empty<string>()) Consider(pv);

        if (max < 0) return string.Empty;
        return "PV-" + (max + 1).ToString(CultureInfo.InvariantCulture).PadLeft(width, '0');
    }

    /// <summary>Settled/locked ERP rows (open AP_PI supplier invoices stay partly editable, see <see cref="IsOpenApInvoice"/>).</summary>
    internal static bool IsClaimSyncedToErp(ClaimRecord c) =>
        c != null && ((c.IsFromSqlAccounting && !c.IsOpenErpInvoice) || IsPvSyncedInErp(c.PvNo));

    /// <summary>Staff claims already settled in a Finalized payroll run (locked except Remarks / files).</summary>
    internal static bool IsClaimLockedByPayroll(ClaimRecord? c) =>
        c != null && c.IsStaffClaim && c.SettledPayrollRunId is > 0 && c.IsSettledInFinalizedPayroll;

    internal static bool IsOpenApInvoice(ClaimRecord c) =>
        c != null && string.Equals(c.ErpSourceTable, ClaimErpSources.ApPi, StringComparison.OrdinalIgnoreCase);

    /// <summary>ERP-owned financial fields of an open AP_PI invoice (everything else stays editable).</summary>
    private static string ApInvoiceLockedFingerprint(ClaimRecord c) => RowDelta.JoinFields(
        RowDelta.Norm(c.ReceiptDate),
        RowDelta.Norm(c.DueDate),
        RowDelta.Norm(c.VendorName),
        RowDelta.Norm(c.ReceiptNo),
        RowDelta.Norm(c.Amount),
        RowDelta.Norm(c.TaxCode),
        RowDelta.Norm(c.TaxAmount),
        ServerDispatcher.NormalizeClaimDirection(c.Direction),
        ServerDispatcher.NormalizeClaimFlowType(c.FlowType),
        RowDelta.Norm(c.PvNo),
        RowDelta.Norm(c.PayoutDate),
        ServerDispatcher.NormalizeClaimSource(c.SubmittedVia),
        c.ReviewStatus.ToString(),
        RowDelta.Norm(c.ReviewReason),
        RowDelta.Norm(c.ReviewedBy),
        FormatReviewedAt(c.ReviewedAt));

    private static string FormatReviewedAt(DateTime? at) =>
        at?.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) ?? string.Empty;

    /// <summary>Shows (once) the warning left by the last post-save SQL Accounting auto-sync, if any.</summary>
    internal static void ShowPendingErpSyncWarningIfAny()
    {
        string? warn = System.Threading.Interlocked.Exchange(ref _pendingErpSyncWarning, null);
        if (string.IsNullOrWhiteSpace(warn)) return;
        try
        {
            SheetOperations.UnfreezeForModal();
            var owner = ExcelOwnerWindow.TryCreate();
            if (owner != null) MessageBox.Show(owner, warn, Loc.T("claim.sync.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else MessageBox.Show(warn, Loc.T("claim.sync.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] ERP sync warning dialog failed: {ex.Message}");
        }
    }

    internal static ClaimRecord? TryGetBaselineClaim(long claimId)
    {
        if (claimId <= 0) return null;
        lock (_cacheSync)
            return _baselineRecords.TryGetValue(claimId, out var rec) ? rec : null;
    }

    private static void CaptureBaselineRecords(IEnumerable<ClaimRecord> claims)
    {
        var list = claims as IReadOnlyCollection<ClaimRecord> ?? claims.ToList();
        var map = list.Where(c => c.ClaimId > 0).GroupBy(c => c.ClaimId).ToDictionary(g => g.Key, g => g.First());
        DateTime? max = null;
        foreach (var c in list)
            if (c.ServerUpdatedAt.HasValue && (!max.HasValue || c.ServerUpdatedAt.Value > max.Value)) max = c.ServerUpdatedAt;
        lock (_cacheSync)
        {
            _baselineRecords = map;
            _lastServerMaxUpdatedAt = max;
            _lastServerCount = list.Count;
            CaptureApprovalBaseline(map.Values);
        }
    }

    // -------------------------------------------------------------------------
    // can_approve enforcement (EditNoApprove / ApproveOnly): baseline + helpers
    // -------------------------------------------------------------------------
    private static readonly ApprovalBaseline<long> ClaimApprovalBaseline = new();

    /// <summary>ERP-synced / SQL Accounting rows are server-owned and excluded from approval enforcement.</summary>
    private static bool IsApprovalExempt(ClaimRecord c) => c.IsFromSqlAccounting || IsClaimSyncedToErp(c);

    private static RowApproval ClaimApprovalState(ClaimRecord c) =>
        c.ReviewStatus == ReviewStatus.Rejected || c.Status == ClaimStatus.Rejected ? RowApproval.Rejected
            : c.ReviewStatus == ReviewStatus.Approved ? RowApproval.Approved : RowApproval.Pending;

    /// <summary>Fingerprint of every non-approval field (Approved / By / Date and the Rejected status are ignored; Remarks included).</summary>
    private static string ClaimDataFingerprint(ClaimRecord c) => RowDelta.JoinFields(
        RowDelta.Norm(c.ReceiptDate), RowDelta.NormUpperKey(c.ProjectId), RowDelta.Norm(c.PaymentMethodGl), RowDelta.Norm(c.StaffId),
        RowDelta.Norm(c.OtherStaffs), (c.ResolvedGlCode ?? string.Empty).Trim().ToUpperInvariant(), VehicleGlAccountRecord.NormalizePlateKey(c.VehiclePlate),
        RowDelta.Norm(c.Description), RowDelta.Norm(c.VendorName), RowDelta.Norm(c.ReceiptNo), RowDelta.Norm(c.Amount), RowDelta.Norm(c.TaxCode),
        RowDelta.Norm(c.TaxAmount), (c.Status == ClaimStatus.Rejected ? ClaimStatus.Pending_Approval : c.Status).ToString(),
        RowDelta.Norm(c.PvNo), RowDelta.Norm(c.PayoutDate), ServerDispatcher.NormalizeClaimSource(c.SubmittedVia),
        ServerDispatcher.NormalizeClaimDirection(c.Direction), ServerDispatcher.NormalizeClaimFlowType(c.FlowType),
        RowDelta.Norm(c.DueDate), RowDelta.Norm(c.Remarks), (c.PayrollPayCode ?? string.Empty).Trim().ToUpperInvariant(),
        RowDelta.Norm(c.PayingCompany));

    private static void CaptureApprovalBaseline(IEnumerable<ClaimRecord> rows) =>
        ClaimApprovalBaseline.Capture(rows, c => c.ClaimId, ClaimApprovalState, ClaimDataFingerprint, c => c.ClaimId > 0 && !IsApprovalExempt(c));

    /// <summary>Applies the user's can_approve rules to the sheet claims (blocking messages to <paramref name="addIssue"/>). PV sync is NOT gated.</summary>
    internal static void EnforceApprovalPermission(IEnumerable<ClaimRecord> claims, Action<string> addIssue)
    {
        var mode = ApprovalGuard.GetMode(ManagerKeys.Claim);
        if (mode == ApprovalMode.Full) return;
        var rows = claims.Where(c => !IsApprovalExempt(c) && !(c.ClaimId <= 0 && c.Status == ClaimStatus.Draft)).ToList();
        ApprovalGuard.Enforce(mode, "Claim Manager", rows, ClaimApprovalBaseline, c => c.ClaimId, c => c.ClaimId <= 0,
            ClaimApprovalState, ClaimDataFingerprint,
            c => { c.ReviewStatus = ReviewStatus.Pending_Review; c.ReviewedBy = string.Empty; c.ReviewedAt = null; },
            c => c.ClaimId > 0 ? $"Claim {c.ClaimId.ToString(CultureInfo.InvariantCulture)}" : "New claim",
            addIssue, id => $"Claim {id.ToString(CultureInfo.InvariantCulture)}");
    }

    /// <summary>Merges fresh server rows into the baseline records (surgical save / single-row re-baseline).</summary>
    private static void MergeBaselineRecords(IEnumerable<ClaimRecord> freshRows, DateTime? newMax, int? newCount)
    {
        lock (_cacheSync)
        {
            var map = new Dictionary<long, ClaimRecord>(_baselineRecords);
            foreach (var c in freshRows)
            {
                if (c.ClaimId <= 0) continue;
                map[c.ClaimId] = c;
                if (c.ServerUpdatedAt.HasValue && _lastServerMaxUpdatedAt.HasValue && c.ServerUpdatedAt.Value > _lastServerMaxUpdatedAt.Value)
                    _lastServerMaxUpdatedAt = c.ServerUpdatedAt;
            }
            _baselineRecords = map;
            CaptureApprovalBaseline(map.Values);
            if (newMax.HasValue && (!_lastServerMaxUpdatedAt.HasValue || newMax.Value > _lastServerMaxUpdatedAt.Value))
                _lastServerMaxUpdatedAt = newMax;
            if (newCount.HasValue) _lastServerCount = newCount;
        }
    }

    /// <summary>Fingerprint of every field except Remarks, PayingCompany (Company) and the receipt file link, which remain editable on ERP-synced rows.</summary>
    internal sealed record BlockedSyncedFieldDiff(string ColumnHeader, string ServerValue, string SheetValue);
    internal sealed record BlockedSyncedEdit(ClaimRecord Record, IReadOnlyList<BlockedSyncedFieldDiff> Diffs);

    /// <summary>" (PV-16741)" style suffix; avoids doubling the PV prefix. Empty when blank.</summary>
    internal static string FormatPvSuffix(string? pvNo)
    {
        string pv = (pvNo ?? string.Empty).Trim();
        if (pv.Length == 0) return string.Empty;
        return pv.StartsWith("PV", StringComparison.OrdinalIgnoreCase) ? $" ({pv})" : $" (PV {pv})";
    }

    private static string NonRemarksFingerprint(ClaimRecord c) => RowDelta.JoinFields(
        RowDelta.Norm(c.ReceiptDate),
        RowDelta.NormUpperKey(c.ProjectId),
        RowDelta.Norm(c.PaymentMethodGl),
        RowDelta.Norm(c.StaffId),
        RowDelta.Norm(c.OtherStaffs),
        (!string.IsNullOrWhiteSpace(c.ResolvedGlCode) ? ResolveParentGlCode(c) : ClaimTypeRecord.ExtractGlCode(c.ClaimType)).ToUpperInvariant(),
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
        c.ReviewStatus.ToString(),
        RowDelta.Norm(c.ReviewReason),
        RowDelta.Norm(c.ReviewedBy),
        FormatReviewedAt(c.ReviewedAt),
        ServerDispatcher.NormalizeClaimSource(c.SubmittedVia),
        ServerDispatcher.NormalizeClaimDirection(c.Direction),
        ServerDispatcher.NormalizeClaimFlowType(c.FlowType),
        RowDelta.Norm(c.DueDate),
        (c.PayrollPayCode ?? string.Empty).Trim().ToUpperInvariant());

    private static void AddDiff(List<BlockedSyncedFieldDiff> diffs, string header, string server, string sheet)
    {
        if (!string.Equals(server, sheet, StringComparison.Ordinal))
            diffs.Add(new BlockedSyncedFieldDiff(header, server, sheet));
    }

    private static void AddReviewDiffs(List<BlockedSyncedFieldDiff> d, ClaimRecord o, ClaimRecord c)
    {
        AddDiff(d, "Review Status", o.ReviewStatus.ToString(), c.ReviewStatus.ToString());
        AddDiff(d, "Review Reason", RowDelta.Norm(o.ReviewReason), RowDelta.Norm(c.ReviewReason));
        AddDiff(d, "Reviewed By", RowDelta.Norm(o.ReviewedBy), RowDelta.Norm(c.ReviewedBy));
        AddDiff(d, "Reviewed At", FormatReviewedAt(o.ReviewedAt), FormatReviewedAt(c.ReviewedAt));
    }

    /// <summary>Per-field diff mirroring <see cref="NonRemarksFingerprint"/>.</summary>
    private static List<BlockedSyncedFieldDiff> DiffNonRemarksFields(ClaimRecord o, ClaimRecord c)
    {
        var d = new List<BlockedSyncedFieldDiff>();
        AddDiff(d, "Receipt Date", RowDelta.Norm(o.ReceiptDate), RowDelta.Norm(c.ReceiptDate));
        AddDiff(d, "Project Code", RowDelta.NormUpperKey(o.ProjectId), RowDelta.NormUpperKey(c.ProjectId));
        AddDiff(d, "Payment Account", RowDelta.Norm(o.PaymentMethodGl), RowDelta.Norm(c.PaymentMethodGl));
        AddDiff(d, "Payroll Pay Code", (o.PayrollPayCode ?? string.Empty).Trim().ToUpperInvariant(), (c.PayrollPayCode ?? string.Empty).Trim().ToUpperInvariant());
        AddDiff(d, "Staff ID", RowDelta.Norm(o.StaffId), RowDelta.Norm(c.StaffId));
        AddDiff(d, "Other Staffs", RowDelta.Norm(o.OtherStaffs), RowDelta.Norm(c.OtherStaffs));
        AddDiff(d, "GL Code", (o.ResolvedGlCode ?? string.Empty).Trim().ToUpperInvariant(), (c.ResolvedGlCode ?? string.Empty).Trim().ToUpperInvariant());
        if (!string.Equals(VehicleGlAccountRecord.NormalizePlateKey(o.VehiclePlate), VehicleGlAccountRecord.NormalizePlateKey(c.VehiclePlate), StringComparison.Ordinal))
            d.Add(new BlockedSyncedFieldDiff("Vehicle Plate", RowDelta.NormUpperKey(o.VehiclePlate), RowDelta.NormUpperKey(c.VehiclePlate)));
        AddDiff(d, "Description", RowDelta.Norm(o.Description), RowDelta.Norm(c.Description));
        AddDiff(d, "Vendor / Merchant", RowDelta.Norm(o.VendorName), RowDelta.Norm(c.VendorName));
        AddDiff(d, "Receipt / Inv No", RowDelta.Norm(o.ReceiptNo), RowDelta.Norm(c.ReceiptNo));
        AddDiff(d, "Amount (Ex-Tax)", RowDelta.Norm(o.Amount), RowDelta.Norm(c.Amount));
        AddDiff(d, "Tax Code", RowDelta.Norm(o.TaxCode), RowDelta.Norm(c.TaxCode));
        AddDiff(d, "Tax Amount", RowDelta.Norm(o.TaxAmount), RowDelta.Norm(c.TaxAmount));
        AddDiff(d, "Status", o.Status.ToString(), c.Status.ToString());
        AddDiff(d, "PV No", RowDelta.Norm(o.PvNo), RowDelta.Norm(c.PvNo));
        AddDiff(d, "Payout Date", RowDelta.Norm(o.PayoutDate), RowDelta.Norm(c.PayoutDate));
        AddReviewDiffs(d, o, c);
        AddDiff(d, "Submitted Via", ServerDispatcher.NormalizeClaimSource(o.SubmittedVia), ServerDispatcher.NormalizeClaimSource(c.SubmittedVia));
        AddDiff(d, "Direction", ServerDispatcher.NormalizeClaimDirection(o.Direction), ServerDispatcher.NormalizeClaimDirection(c.Direction));
        AddDiff(d, "Flow Type", ServerDispatcher.NormalizeClaimFlowType(o.FlowType), ServerDispatcher.NormalizeClaimFlowType(c.FlowType));
        AddDiff(d, "Due Date", RowDelta.Norm(o.DueDate), RowDelta.Norm(c.DueDate));
        return d;
    }

    /// <summary>Per-field diff mirroring <see cref="ApInvoiceLockedFingerprint"/> (+ Status when <paramref name="badStatus"/>).</summary>
    private static List<BlockedSyncedFieldDiff> DiffApInvoiceLockedFields(ClaimRecord o, ClaimRecord c, bool badStatus)
    {
        var d = new List<BlockedSyncedFieldDiff>();
        AddDiff(d, "Receipt Date", RowDelta.Norm(o.ReceiptDate), RowDelta.Norm(c.ReceiptDate));
        AddDiff(d, "Due Date", RowDelta.Norm(o.DueDate), RowDelta.Norm(c.DueDate));
        AddDiff(d, "Vendor / Merchant", RowDelta.Norm(o.VendorName), RowDelta.Norm(c.VendorName));
        AddDiff(d, "Receipt / Inv No", RowDelta.Norm(o.ReceiptNo), RowDelta.Norm(c.ReceiptNo));
        AddDiff(d, "Amount (Ex-Tax)", RowDelta.Norm(o.Amount), RowDelta.Norm(c.Amount));
        AddDiff(d, "Tax Code", RowDelta.Norm(o.TaxCode), RowDelta.Norm(c.TaxCode));
        AddDiff(d, "Tax Amount", RowDelta.Norm(o.TaxAmount), RowDelta.Norm(c.TaxAmount));
        AddDiff(d, "Direction", ServerDispatcher.NormalizeClaimDirection(o.Direction), ServerDispatcher.NormalizeClaimDirection(c.Direction));
        AddDiff(d, "Flow Type", ServerDispatcher.NormalizeClaimFlowType(o.FlowType), ServerDispatcher.NormalizeClaimFlowType(c.FlowType));
        AddDiff(d, "PV No", RowDelta.Norm(o.PvNo), RowDelta.Norm(c.PvNo));
        AddDiff(d, "Payout Date", RowDelta.Norm(o.PayoutDate), RowDelta.Norm(c.PayoutDate));
        AddDiff(d, "Submitted Via", ServerDispatcher.NormalizeClaimSource(o.SubmittedVia), ServerDispatcher.NormalizeClaimSource(c.SubmittedVia));
        AddReviewDiffs(d, o, c);
        if (badStatus) d.Add(new BlockedSyncedFieldDiff("Status", o.Status.ToString(), c.Status.ToString()));
        return d;
    }

    private static void LogBlocked(ClaimRecord c, List<BlockedSyncedFieldDiff> diffs) =>
        AppLogger.Warn($"[{Module}] Blocked synced-claim edit: ClaimId={c.ClaimId.ToString(CultureInfo.InvariantCulture)}, PV={c.PvNo}; " +
                       string.Join("; ", diffs.Select(x => $"{x.ColumnHeader}: '{x.ServerValue}' -> '{x.SheetValue}'")));

    /// <summary>Mirrors SQL Accounting money flow (cash book, open AP/AR invoices) into claims_master. Never throws.</summary>
    private static void TrySyncErpMoneyFlow()
    {
        if (!ServerEnvironment.IsOnline) return;
        try
        {
            var snapshot = new FirebirdAccountingService().FetchMoneyFlowSyncSnapshot();
            lock (_cacheSync)
            {
                _activeErpPvNos = snapshot.ActivePvNos;
                _suggestedNextPvNo = (snapshot.SuggestedNextPvNo ?? string.Empty).Trim();
            }
            var staffList = StaffLookupHelper.LoadCachedStaff()
                .Where(s => s.StaffID > 0)
                .Select(s => (s.StaffID, s.StaffDetails?.StaffShortName ?? string.Empty, s.StaffDetails?.StaffName ?? string.Empty))
                .ToList();
            ServerDispatcher.SyncErpMoneyFlowClaims(snapshot, staffList, ProjectSqlMap.Keys.ToList());
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] SQL Accounting money flow sync skipped: {ex.Message}");
        }
    }

    /// <summary>
    /// Outcome of the last successful delta save (consumed by RefreshAfterSave). <see cref="FullList"/> is set only when
    /// other users changed the server (full repopulate); otherwise only <see cref="TouchedRows"/> are patched in.
    /// </summary>
    internal sealed record SaveOutcome(List<ClaimRecord>? FullList, List<ClaimRecord> TouchedRows, bool HasRemoteChanges)
    {
        public static readonly SaveOutcome None = new(null, new List<ClaimRecord>(), true);
    }

    private static SaveOutcome? _lastSaveOutcome;

    internal static IReadOnlyList<ClaimTypeRecord> CurrentClaimTypes { get { lock (_cacheSync) return _claimTypes; } }
    internal static IReadOnlyList<ServerDispatcher.InventoryLookupEntry> CurrentInventoryChoices { get { lock (_cacheSync) return _inventoryChoices; } }
    internal static IReadOnlyList<VehicleGlAccountRecord> CurrentVehicleGlAccounts { get { lock (_cacheSync) return _vehicleGlAccounts; } }

    /// <summary>project_id (upper) -> sql_account_project_code.</summary>
    internal static IReadOnlyDictionary<string, string> ProjectSqlMap { get { lock (_cacheSync) return _projectSqlMap; } }

    /// <summary>Active internal company short names (company_master.is_internal), ordered by company_id.</summary>
    internal static IReadOnlyList<string> InternalCompanyNames { get { lock (_cacheSync) return _internalCompanies; } }

    /// <summary>Internal company short name owning <paramref name="projectId"/> (project_master.company_id -> company_master), or empty.</summary>
    internal static string CompanyOfProject(string? projectId)
    {
        string key = RowDelta.NormUpperKey(projectId ?? string.Empty);
        if (key.Length == 0) return string.Empty;
        lock (_cacheSync) return _projectCompanyMap.TryGetValue(key, out var co) ? co : string.Empty;
    }

    /// <summary>Takes (and clears) the error from the last payroll lifecycle apply so the macro thread can show it.</summary>
    internal static string? TakePayrollApplyError()
    {
        lock (_cacheSync) { var e = _payrollApplyError; _payrollApplyError = null; return e; }
    }

    /// <summary>Normalized vehicle plate of <paramref name="projectId"/> (project_master.vehicle_plate), or empty.</summary>
    internal static string VehiclePlateOf(string? projectId)
    {
        string key = RowDelta.NormUpperKey(projectId ?? string.Empty);
        if (key.Length == 0) return string.Empty;
        lock (_cacheSync) return _projectVehiclePlateMap.TryGetValue(key, out var plate) ? plate : string.Empty;
    }

    /// <summary>project_master.project_type of <paramref name="projectId"/> (e.g. "Vehicle_Maintenance"), or empty.</summary>
    internal static string ProjectTypeOf(string? projectId)
    {
        string key = RowDelta.NormUpperKey(projectId ?? string.Empty);
        if (key.Length == 0) return string.Empty;
        lock (_cacheSync) return _projectTypeMap.TryGetValue(key, out var t) ? t : string.Empty;
    }

    /// <summary>project_master.start_date of <paramref name="projectId"/>, or null.</summary>
    internal static DateOnly? ProjectStartDateOf(string? projectId)
    {
        string key = RowDelta.NormUpperKey(projectId ?? string.Empty);
        if (key.Length == 0) return null;
        lock (_cacheSync) return _projectStartDateMap.TryGetValue(key, out var d) ? d : null;
    }

    /// <summary>Snapshot ordering: dateless / SKSB App drafts first, then newest receipt date.</summary>
    private static List<ClaimRecord> OrderSnapshot(IEnumerable<ClaimRecord> claims) => claims
        .OrderBy(c => !c.ReceiptDate.HasValue ? 0 : (c.SubmittedVia == ClaimSources.SksbApp && c.Status == ClaimStatus.Pending_Approval ? 1 : 2))
        .ThenByDescending(c => c.ReceiptDate ?? DateOnly.MaxValue)
        .ThenByDescending(c => c.ClaimId)
        .Select(c => c with { }).ToList();

    /// <summary>project_master.project_name of <paramref name="projectId"/>, or empty.</summary>
    internal static string ProjectNameOf(string? projectId)
    {
        string key = RowDelta.NormUpperKey(projectId ?? string.Empty);
        if (key.Length == 0) return string.Empty;
        lock (_cacheSync) return _projectNameMap.TryGetValue(key, out var name) ? name : string.Empty;
    }

    /// <summary>project_master.status of <paramref name="projectId"/>, or empty.</summary>
    internal static string ProjectStatusOf(string? projectId)
    {
        string key = RowDelta.NormUpperKey(projectId ?? string.Empty);
        if (key.Length == 0) return string.Empty;
        lock (_cacheSync) return _projectStatusMap.TryGetValue(key, out var s) ? s : string.Empty;
    }

    /// <summary>Whole-token project code found in <paramref name="description"/>, or empty.</summary>
    internal static string TryMatchProjectFromDescription(string? description) => TryMatchClaimProject(description);

    /// <summary>Best project (general / iJob / reference no. / vehicle RTX-INS-ISP-PRM-SVC-MNT-CLM) for a claim, or empty.</summary>
    internal static string TryMatchClaimProject(string? description, string? receiptNo = null, string? erpProjectCode = null,
        string? vehiclePlate = null, string? claimTypeCode = null, DateOnly? receiptDate = null)
    {
        ServerDispatcher.ClaimProjectMatcher matcher;
        lock (_cacheSync) matcher = _projectMatcher;
        return matcher.Match(description, receiptNo, erpProjectCode, vehiclePlate, claimTypeCode, receiptDate).ProjectId;
    }

    /// <summary>staff_id -> short name (full name when no short name exists).</summary>
    internal static IReadOnlyDictionary<long, string> StaffNameMap { get { lock (_cacheSync) return _staffNameMap; } }

    internal static ClaimTypeRecord? FindClaimType(string? claimTypeOrCode)
    {
        string code = ClaimTypeRecord.ExtractGlCode(claimTypeOrCode);
        if (code.Length == 0) return null;
        var hit = CurrentClaimTypes.FirstOrDefault(t => string.Equals(t.GlCode, code, StringComparison.OrdinalIgnoreCase));
        if (hit != null) return hit;
        string parent = ServerDispatcher.ResolveParentGlCode(code, CurrentVehicleGlAccounts);
        if (string.Equals(parent, code, StringComparison.OrdinalIgnoreCase)) return null;
        return CurrentClaimTypes.FirstOrDefault(t => string.Equals(t.GlCode, parent, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Claim type by (clean) description, case-insensitive. A <paramref name="preferredGlCode"/> matching one of the duplicates wins.</summary>
    internal static ClaimTypeRecord? FindClaimTypeByDescription(string? description, string? preferredGlCode = null)
    {
        string d = (description ?? string.Empty).Trim();
        if (d.Length == 0) return null;
        var candidates = CurrentClaimTypes.Where(t => string.Equals((t.Description ?? string.Empty).Trim(), d, StringComparison.OrdinalIgnoreCase)).ToList();
        if (candidates.Count == 0) return null;
        string pref = ServerDispatcher.ResolveParentGlCode(preferredGlCode, CurrentVehicleGlAccounts);
        if (pref.Length > 0)
        {
            var p = candidates.FirstOrDefault(t => string.Equals(t.GlCode, pref, StringComparison.OrdinalIgnoreCase));
            if (p != null) return p;
        }
        return candidates[0];
    }

    /// <summary>Parent claim_type_code (906-000) of a claim from its GL Code; falls back to the Claim Type description only when GL Code is blank.</summary>
    internal static string ResolveParentGlCode(ClaimRecord c)
    {
        if (!string.IsNullOrWhiteSpace(c.ResolvedGlCode))
            return ServerDispatcher.ResolveClaimTypeCode(c, CurrentVehicleGlAccounts);
        string raw = (c.ClaimType ?? string.Empty).Trim();
        if (raw.Length == 0) return string.Empty;
        string code = ClaimTypeRecord.ExtractGlCode(raw);
        if (FindClaimType(code) != null) return ServerDispatcher.ResolveParentGlCode(code, CurrentVehicleGlAccounts);
        return FindClaimTypeByDescription(raw)?.GlCode ?? code;
    }

    /// <summary>True for 906-000 / 960-000 style parents (flagged in SQL Accounting, or the known vehicle parents).</summary>
    internal static bool RequiresVehiclePlate(string? claimTypeOrCode)
    {
        string code = ServerDispatcher.ResolveParentGlCode(ClaimTypeRecord.ExtractGlCode(claimTypeOrCode), CurrentVehicleGlAccounts);
        if (code.Length == 0) return false;
        if (code is FirebirdAccountingService.VehicleRepairGlCode or FirebirdAccountingService.VehicleUpkeepGlCode) return true;
        return FindClaimType(code)?.RequiresVehiclePlate == true;
    }

    internal static string StaffNameOf(long staffId) =>
        staffId > 0 && StaffNameMap.TryGetValue(staffId, out string? name) ? name : string.Empty;

    internal const string DefaultPaymentMethodGl = "310-002";
    internal const string DefaultPaymentAccountName = "HONG LEONG BANK";

    internal static IReadOnlyList<AccountingPaymentAccountRow> CurrentPaymentAccounts { get { lock (_cacheSync) return _paymentAccounts; } }

    /// <summary>Resolves a Payment Account label (description or GL code) to its GL code; falls back to <paramref name="fallbackGl"/>, then 310-002.</summary>
    internal static string ResolvePaymentMethodGl(string? paymentAccount, string? fallbackGl = null)
    {
        string text = (paymentAccount ?? string.Empty).Trim();
        if (text.Length > 0)
        {
            var accounts = CurrentPaymentAccounts;
            var hit = accounts.FirstOrDefault(a => string.Equals(a.Description, text, StringComparison.OrdinalIgnoreCase))
                      ?? accounts.FirstOrDefault(a => string.Equals(a.GlCode, text, StringComparison.OrdinalIgnoreCase));
            if (hit != null) return hit.GlCode;
            if (text.Equals(DefaultPaymentAccountName, StringComparison.OrdinalIgnoreCase)) return DefaultPaymentMethodGl;
        }
        string fb = (fallbackGl ?? string.Empty).Trim();
        return fb.Length > 0 ? fb : DefaultPaymentMethodGl;
    }

    /// <summary>Bank description for a GL code (e.g. "HONG LEONG BANK"); the code itself when unknown.</summary>
    internal static string PaymentAccountNameOf(string? glCode)
    {
        string code = (glCode ?? string.Empty).Trim();
        if (code.Length == 0) return string.Empty;
        var hit = CurrentPaymentAccounts.FirstOrDefault(a => string.Equals(a.GlCode, code, StringComparison.OrdinalIgnoreCase));
        if (hit != null && hit.Description.Length > 0) return hit.Description;
        return code.Equals(DefaultPaymentMethodGl, StringComparison.OrdinalIgnoreCase) ? DefaultPaymentAccountName : code;
    }

    /// <summary>Keeps PaymentMethodGl / PaymentAccount in step; unsynced Petty Cash defaults to the Hong Leong account.</summary>
    private static void SyncPaymentFields(ClaimRecord c)
    {
        if (c.PaymentMethodGl.Length == 0 && c.PaymentAccount.Length == 0 && c.IsPettyCash && !IsClaimSyncedToErp(c)
            && c.Status is ClaimStatus.Pending_Approval or ClaimStatus.Approved)
        {
            c.PaymentMethodGl = DefaultPaymentMethodGl;
        }
        else if (c.PaymentMethodGl.Length > 0 || c.PaymentAccount.Length > 0)
        {
            c.PaymentMethodGl = ResolvePaymentMethodGl(c.PaymentAccount.Length > 0 ? c.PaymentAccount : null, c.PaymentMethodGl);
        }
        c.PaymentAccount = PaymentAccountNameOf(c.PaymentMethodGl);
    }

    internal static string SqlProjectOf(string? projectId) =>
        ProjectSqlMap.TryGetValue(RowDelta.NormUpperKey(projectId), out string? sql) ? sql : string.Empty;

    /// <summary>Loads the lookup caches once per session (no Excel COM access).</summary>
    internal static void EnsureLookupCaches()
    {
        if (_cachesLoaded) return;
        LoadLookupCaches(refreshFromSqlAccounting: false);
    }

    // =========================================================================
    // 2. SAVE
    // =========================================================================
    /// <summary>Offline save: snapshots the claims and queues the pending upload.</summary>
    internal static void SaveClaimsOffline(List<ClaimRecord> claims)
        => OfflineSnapshot.SaveOfflineSnapshot(PartitionAndPersistDrafts(claims));

    /// <summary>
    /// Splits rows into personal local drafts (unsaved <see cref="ClaimStatus.Draft"/> with no queued/attached files) and
    /// server claims. Drafts are persisted to <see cref="PersonalDraftStore"/>; unsaved Draft rows that carry files (or
    /// already have a server id) are promoted to <see cref="ClaimStatus.Pending_Approval"/>. Returns only the server claims.
    /// </summary>
    private static List<ClaimRecord> PartitionAndPersistDrafts(List<ClaimRecord>? claims)
    {
        return PersonalDraftStore.PartitionAndPersist(claims, c =>
        {
            if (c.Status != ClaimStatus.Draft) return false;
            if (c.ClaimId <= 0 && !HasQueuedOrAttachedFiles(c)) return true;
            c.Status = ClaimStatus.Pending_Approval;
            return false;
        }).Committed;
    }

    private static bool HasQueuedOrAttachedFiles(ClaimRecord c)
        => c.ReceiptFileId is > 0
           || (c.AttachedFiles is { Count: > 0 })
           || ClaimFilesCoordinator.GetPendingFor(0, ClaimFilesCoordinator.SignatureOf(c)).Count > 0
           || ClaimFilesCoordinator.HasPendingExistingLinks(c);

    /// <summary>Non-interactive save (startup pending upload): upsert-only, overwriting the server on conflict.</summary>
    internal static bool SaveClaimsSilent(List<ClaimRecord> claims, out string errorMessage) =>
        SaveClaimsWithDelta(claims, forceOverwrite: true, out errorMessage, out _);

    /// <summary>
    /// Delta save: new rows take server ids, modified rows are checked against their server <c>updated_at</c>; on
    /// conflict nothing is saved and <paramref name="conflicts"/> lists the affected rows. Never deletes claims.
    /// </summary>
    internal static bool SaveClaimsWithDelta(List<ClaimRecord> claims, bool forceOverwrite, out string errorMessage,
        out IReadOnlyList<ConcurrencyConflict>? conflicts)
    {
        return ServerSyncHelper.ExecuteDeltaSave(Module, "SaveClaimsWithDelta", out errorMessage, out conflicts, setError =>
        {
            claims = PartitionAndPersistDrafts(claims);
            AppLogger.Info($"[{Module}.SaveClaimsWithDelta] force={forceOverwrite}, Claims={claims.Count}");

            // One fingerprint diff over every saved row, reused by learning, the synced-edit guard and the save itself.
            var existing = claims.Where(c => c.ClaimId > 0).ToList();
            var preDelta = ClaimBaseline.Diff(existing, c => c.ClaimId, ServerDispatcher.ClaimFingerprint);

            // Only genuinely new / edited claims feed self-learning (captured before the baseline is refreshed).
            List<ClaimRecord> learnable = new();
            try
            {
                learnable.AddRange(claims.Where(c => c.ClaimId <= 0));
                if (preDelta.HasBaseline) learnable.AddRange(preDelta.Modified.Select(m => m.Record));
            }
            catch (Exception ex) { AppLogger.Warn($"[{Module}] Learning delta capture failed: {ex.Message}"); }

            // Synced-record edit guard: ERP-synced claims only accept Remarks edits.
            var blocked = FindBlockedSyncedEdits(preDelta);

            if (blocked.Count > 0)
            {
                bool isPayLocked = blocked.Any(b => IsClaimLockedByPayroll(TryGetBaselineClaim(b.Record.ClaimId)));
                string list = string.Join("\n", blocked.Take(10).Select(b =>
                {
                    var orig = TryGetBaselineClaim(b.Record.ClaimId);
                    string idText = b.Record.ClaimId.ToString(CultureInfo.InvariantCulture);
                    string tag = IsClaimLockedByPayroll(orig) ? $" (Payroll Run #{orig!.SettledPayrollRunId})" : FormatPvSuffix(b.Record.PvNo);
                    return $"• Claim {idText}{tag} — {string.Join(", ", b.Diffs.Select(x => x.ColumnHeader))}";
                }));
                if (blocked.Count > 10) list += $"\n... and {blocked.Count - 10} more";
                setError(isPayLocked
                    ? $"Cannot save edits to {blocked.Count} claim(s) locked by a Finalized Payroll Run (or synced to SQL Accounting):\n\n{list}\n\n" +
                      "Void the payroll run on 'Payroll Runs' first (staff claims), or edit ERP-synced records directly in SQL Accounting. You can also click 'Load from System' to revert your sheet changes."
                    : $"Cannot save edits to {blocked.Count} claim(s) already synced to SQL Accounting:\n\n{list}\n\n" +
                      "Edit these records directly in SQL Accounting instead (or click 'Load from System' to revert your sheet changes).");
                return false;
            }

            DateTime? lastMax;
            int? lastCount;
            lock (_cacheSync) { lastMax = _lastServerMaxUpdatedAt; lastCount = _lastServerCount; }

            EnsureLookupCaches();
            ServerDispatcher.ClaimDeltaSaveResult res;
            using (PostgreSqlService.UseAuditSource("Claim Manager"))
            {
                res = ServerDispatcher.PersistClaimsDeltaWithRemoteCheck(claims, ClaimBaseline, forceOverwrite, preDelta,
                    CurrentVehicleGlAccounts, lastMax, lastCount);
            }

            // Payroll Runs status changes (approve / finalize / void) apply after the claims are committed. A failure is
            // reported on the macro thread (claims stay saved; the user retries the run transition).
            bool payrollChanged = false;
            if (SheetMapper.HasPendingPayrollTransitions)
            {
                if (!SheetMapper.ApplyPendingPayrollTransitions(out payrollChanged, out string? payrollErr) && !string.IsNullOrWhiteSpace(payrollErr))
                    lock (_cacheSync) _payrollApplyError = payrollErr;
            }
            // Finalize / void generate or reject Payroll Payout + Statutory Payout rows: always reload the full list.
            var fullList = payrollChanged ? FetchClaimRecords() : res.FullList;

            List<ClaimRecord> snapshotCopy;
            if (fullList == null)
            {
                // Surgical fast path: nobody else changed the server; merge only the touched rows.
                var touched = res.TouchedServerRows;
                ClaimFilesCoordinator.RememberServerRows(touched);
                EnrichClaims(touched);
                MergeBaselineRecords(touched, res.MaxServerUpdatedAt, res.ServerTotalCount);
                // Shallow copies: the background serializer never races macro-thread mutations of the live records.
                lock (_cacheSync) snapshotCopy = OrderSnapshot(_baselineRecords.Values);
_lastSaveOutcome = new SaveOutcome(null, touched, false);
            }
            else
            {
                var fresh = fullList;
                CaptureBaselineRecords(fresh);
                ClaimFilesCoordinator.RememberServerRows(fresh);
                EnrichClaims(fresh);
                snapshotCopy = fresh.Select(c => c with { }).ToList();
                _lastSaveOutcome = new SaveOutcome(fresh, res.TouchedServerRows, true);
            }

            // Best-effort File Tree folders for fileless Draft claims (never fails the save).
            if (!ServerEnvironment.IsOffline)
            {
                try
                {
                    var draftRows = res.TouchedServerRows
                        .Where(c => c.ClaimId > 0 && c.Status == ClaimStatus.Pending_Approval && !c.IsFromSqlAccounting
                                    && c.ReceiptFileId is not > 0 && (c.AttachedFiles == null || c.AttachedFiles.Count == 0))
                        .ToList();
                    foreach (var c in draftRows)
                    {
                        try
                        {
                            Task.Run(() => SKSB_App.Core.Integration.Files.FileTreeClient.EnsureFolderAsync(
                                new SKSB_App.Core.Integration.Files.FileTreeEnsureFolderRequest
                                {
                                    Manager = "claim",
                                    EntityId = c.ClaimId.ToString(CultureInfo.InvariantCulture),
                                    ProjectCode = c.ProjectId
                                })).GetAwaiter().GetResult();
                        }
                        catch (Exception ex) { AppLogger.Warn($"[{Module}] EnsureFolder for claim {c.ClaimId} skipped: {ex.Message}"); }
                    }
                }
                catch (Exception ex) { AppLogger.Warn($"[{Module}] Draft folder creation skipped: {ex.Message}"); }
            }

            // SQL Accounting PV sync is NOT automatic: RefreshAfterSave prompts the user (ClaimExporter.PromptAndSyncApprovedPvs).

            // Local snapshot (server ids included) + self-learning off the macro thread, after the commit succeeded.
            _ = Task.Run(() =>
            {
                try { OfflineSnapshot.Save(snapshotCopy, writeToDatabase: false); }
                catch (Exception ex) { AppLogger.Warn($"[{Module}] Post-save offline snapshot failed: {ex.Message}"); }
                try
                {
                    foreach (var c in learnable)
                    {
                        if (c.Status == ClaimStatus.Rejected || string.IsNullOrWhiteSpace(c.VendorName) || (string.IsNullOrWhiteSpace(c.ClaimType) && string.IsNullOrWhiteSpace(c.ResolvedGlCode))) continue;
                        AiLearningRepository.RecordClaimPattern(c.VendorName, ResolveParentGlCode(c), c.TaxCode);
                    }
                }
                catch (Exception ex) { AppLogger.Warn($"[{Module}] Claim learning skipped: {ex.Message}"); }
            });

            // Warn admins when claims were saved under a still-unapproved internal project.
            try
            {
                var actor = SKSB_App.Core.Integration.Auth.AuthContext.CurrentSession;
                foreach (var g in claims.Where(c => !string.IsNullOrWhiteSpace(c.ProjectId)
                             && string.Equals(ProjectStatusOf(c.ProjectId), "Pending_Approval", StringComparison.OrdinalIgnoreCase))
                         .GroupBy(c => RowDelta.NormUpperKey(c.ProjectId)))
                {
                    NotificationsRepository.NotifyAdminsPendingProjectClaim(g.Key, ProjectNameOf(g.Key), g.Count(),
                        actor?.UserId, actor?.DisplayName ?? actor?.Username ?? "Staff");
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[{Module}] Pending-approval admin notification skipped: {ex.Message}"); }
            return true;
        });
    }

    /// <summary>Saved, Approved, unsynced Petty Cash claims (baseline = last server state) ready for a PV.</summary>
    internal static List<ClaimRecord> GetUnsyncedApprovedPettyCashClaims()
    {
        List<ClaimRecord> all;
        lock (_cacheSync) all = _baselineRecords.Values.ToList();
        return all.Where(c => c.ClaimId > 0 && c.IsPettyCash && c.ReviewStatus == ReviewStatus.Approved && !c.IsAddToPayroll && !IsClaimSyncedToErp(c)
                              && c.Status != ClaimStatus.Rejected && c.Status != ClaimStatus.Paid).ToList();
    }

    /// <summary>Saved, unsynced Petty Cash claims (approved or not) — used to detect partially-approved PV batches.</summary>
    internal static List<ClaimRecord> GetUnsyncedPettyCashClaims()
    {
        List<ClaimRecord> all;
        lock (_cacheSync) all = _baselineRecords.Values.ToList();
        return all.Where(c => c.ClaimId > 0 && c.IsPettyCash && !c.IsAddToPayroll && !c.IsFromSqlAccounting && !IsClaimSyncedToErp(c)
                              && c.Status != ClaimStatus.Rejected && c.Status != ClaimStatus.Paid).ToList();
    }

    /// <summary>Re-baselines rows the user just synced to SQL Accounting (baseline, records cache, offline snapshot).</summary>
    internal static void ApplySyncedClaimsToBaseline(List<ClaimRecord> paid)
    {
        if (paid == null || paid.Count == 0) return;
        try
        {
            ClaimFilesCoordinator.RememberServerRows(paid);
            EnsureLookupCaches();
            EnrichClaims(paid);
            foreach (var p in paid) ClaimBaseline.UpsertEntry(p.ClaimId, ServerDispatcher.ClaimFingerprint(p), p.ServerUpdatedAt);
            MergeBaselineRecords(paid, newMax: null, newCount: null);
            List<ClaimRecord> snapshotCopy;
            lock (_cacheSync) snapshotCopy = OrderSnapshot(_baselineRecords.Values);
            _ = Task.Run(() =>
            {
                try { OfflineSnapshot.Save(snapshotCopy, writeToDatabase: false); }
                catch (Exception ex) { AppLogger.Warn($"[{Module}] Post-sync offline snapshot failed: {ex.Message}"); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] ApplySyncedClaimsToBaseline failed: {ex.Message}");
        }
    }

    /// <summary>True for unsaved claims and claims whose fingerprint differs from the server baseline.</summary>
    internal static bool IsClaimNewOrModified(ClaimRecord c)
    {
        if (c.ClaimId <= 0) return true;
        var d = ClaimBaseline.Diff(new[] { c }, x => x.ClaimId, ServerDispatcher.ClaimFingerprint);
        return !d.HasBaseline || d.Added.Count > 0 || d.Modified.Count > 0;
    }

    /// <summary>ERP-synced claims whose non-Remarks fields differ from the last server baseline (edits are not allowed).</summary>
    internal static List<BlockedSyncedEdit> FindBlockedSyncedEdits(IEnumerable<ClaimRecord>? claims)
    {
        var blocked = new List<BlockedSyncedEdit>();
        if (claims == null) return blocked;
        try
        {
            var existing = claims.Where(c => c.ClaimId > 0).ToList();
            return FindBlockedSyncedEdits(ClaimBaseline.Diff(existing, c => c.ClaimId, ServerDispatcher.ClaimFingerprint));
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Synced-edit guard failed: {ex.Message}"); }
        return blocked;
    }

    /// <summary><see cref="FindBlockedSyncedEdits(IEnumerable{ClaimRecord})"/> over an already computed baseline diff.</summary>
    private static List<BlockedSyncedEdit> FindBlockedSyncedEdits(TableDelta<ClaimRecord> diff)
    {
        var blocked = new List<BlockedSyncedEdit>();
        try
        {
            Dictionary<long, ClaimRecord> origs;
            lock (_cacheSync) origs = _baselineRecords;
            if (diff.HasBaseline)
            {
                foreach (var m in diff.Modified)
                {
                    var c = m.Record;
                    if (!origs.TryGetValue(c.ClaimId, out var orig)) continue;
                    if (IsClaimSyncedToErp(orig))
                    {
                        var diffs = DiffNonRemarksFields(orig, c);
                        if (diffs.Count > 0)
                        {
                            LogBlocked(c, diffs);
                            blocked.Add(new BlockedSyncedEdit(c, diffs));
                        }
                    }
                    else if (IsClaimLockedByPayroll(orig))
                    {
                        var diffs = DiffNonRemarksFields(orig, c);
                        if (diffs.Count > 0)
                        {
                            LogBlocked(c, diffs);
                            blocked.Add(new BlockedSyncedEdit(c, diffs));
                        }
                    }
                    else if (orig.IsOpenErpInvoice)
                    {
                        // Editable: Status (Draft/Approved/Rejected), ProjectId, Remarks, ClaimType, GL Code.
                        bool isAr = string.Equals(orig.ErpSourceTable, ClaimErpSources.ArIv, StringComparison.OrdinalIgnoreCase);
                        bool badStatus = (isAr
                            ? c.Status is not (ClaimStatus.Pending_Approval or ClaimStatus.Receivable or ClaimStatus.Approved or ClaimStatus.Rejected)
                            : c.Status is not (ClaimStatus.Pending_Approval or ClaimStatus.Unpaid or ClaimStatus.Approved or ClaimStatus.Rejected)) && c.Status != orig.Status;
                        var diffs = DiffApInvoiceLockedFields(orig, c, badStatus);
                        if (diffs.Count > 0)
                        {
                            LogBlocked(c, diffs);
                            blocked.Add(new BlockedSyncedEdit(c, diffs));
                        }
                    }
                }
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Synced-edit guard failed: {ex.Message}"); }
        return blocked;
    }

    /// <summary>Returns (and clears) the outcome of the last successful delta save (<see cref="SaveOutcome.None"/> when absent).</summary>
    internal static SaveOutcome TakeLastSaveOutcome()
    {
        var outcome = _lastSaveOutcome;
        _lastSaveOutcome = null;
        return outcome ?? SaveOutcome.None;
    }

    /// <summary>True when the sheet rows differ from the last server load (new rows, edits, or no baseline).</summary>
    internal static bool HasUnsavedChanges(IEnumerable<ClaimRecord> sheetRows)
    {
        var rows = sheetRows.Where(c => c.IsFromSqlAccounting || c.Amount != 0m || !string.IsNullOrWhiteSpace(c.VendorName) ||
                                        (c.StaffId > 0 && !string.IsNullOrWhiteSpace(c.ProjectId))).ToList();
        if (rows.Any(c => c.ClaimId <= 0)) return true;
        var delta = ClaimBaseline.Diff(rows, c => c.ClaimId, ServerDispatcher.ClaimFingerprint);
        return !delta.HasBaseline || delta.Added.Count > 0 || delta.Modified.Count > 0;
    }

    // =========================================================================
    // 2b. CONCURRENCY CONFLICT RESOLUTION ("Keep Server Values")
    // =========================================================================
    internal static void AcceptServerConflictBaselines(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        ServerSyncHelper.RefreshConflictBaselines(Module, conflicts, db =>
        {
            int refreshed = RowDelta.RefreshByIds(db, conflicts, "claims_master", "claim_id", ClaimBaseline,
                r => MapClaimForFingerprint((object)r), c => c.ClaimId, ServerDispatcher.ClaimFingerprint, c => c.ServerUpdatedAt);
            AppLogger.Info($"[{Module}] Keep Server Values: refreshed {refreshed} claim baseline(s).");
            if (refreshed > 0) CaptureBaselineRecords(ServerDispatcher.FetchClaims());
        });
    }

    /// <summary>Raw claims_master row -> the fields covered by <see cref="ServerDispatcher.ClaimFingerprint"/>.</summary>
    private static ClaimRecord MapClaimForFingerprint(object row)
    {
        string statusText = ServerSyncHelper.ColumnText(row, "status");
        string sqlProj = ServerSyncHelper.ColumnText(row, "sql_account_project_code").Trim();
        if (sqlProj.Length == 0) sqlProj = ServerSyncHelper.ColumnText(row, "erp_project_code").Trim();
        string paymentGl = ServerSyncHelper.ColumnText(row, "payment_method_gl").Trim();
        var mapped = new ClaimRecord
        {
            ClaimId = Convert.ToInt64(ServerSyncHelper.Col(row, "claim_id") ?? 0L, CultureInfo.InvariantCulture),
            ReceiptDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "receipt_date")),
            ProjectId = RowDelta.NormUpperKey(ServerSyncHelper.ColumnText(row, "project_id")),
            SqlAccountProject = sqlProj,
            PaymentMethodGl = paymentGl,
            PaymentAccount = paymentGl.Length > 0 ? PaymentAccountNameOf(paymentGl) : string.Empty,
            StaffId = Convert.ToInt64(ServerSyncHelper.Col(row, "staff_id") ?? 0L, CultureInfo.InvariantCulture),
            OtherStaffs = ServerSyncHelper.ColumnText(row, "other_staffs"),
            ClaimType = ServerSyncHelper.ColumnText(row, "claim_type_code").Trim(),
            ResolvedGlCode = ResolvedGlFromRow(row),
            VehiclePlate = ServerSyncHelper.ColumnText(row, "vehicle_plate"),
            Description = ServerSyncHelper.ColumnText(row, "description"),
            VendorName = ServerSyncHelper.ColumnText(row, "vendor_name"),
            ReceiptNo = ServerSyncHelper.ColumnText(row, "receipt_no"),
            Amount = ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "amount")),
            TaxCode = ServerSyncHelper.ColumnText(row, "tax_code"),
            TaxAmount = ServerSyncHelper.Dec(ServerSyncHelper.Col(row, "tax_amount")),
            Status = Enum.TryParse<ClaimStatus>(statusText, ignoreCase: true, out var st) ? st : ClaimStatus.Pending_Approval,
            PvNo = ServerSyncHelper.ColumnText(row, "pv_no"),
            PayoutDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "payout_date")),
            Remarks = ServerSyncHelper.ColumnText(row, "remarks"),
            SubmittedVia = ServerDispatcher.NormalizeClaimSource(ServerSyncHelper.ColumnText(row, "submitted_via")),
            Direction = ServerDispatcher.NormalizeClaimDirection(ServerSyncHelper.ColumnText(row, "direction")),
            FlowType = ServerDispatcher.NormalizeClaimFlowType(ServerSyncHelper.ColumnText(row, "flow_type")),
            DueDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "due_date")),
            ErpSourceTable = ServerSyncHelper.ColumnText(row, "erp_source_table").Trim(),
            CompanyCode = ServerSyncHelper.ColumnText(row, "company_code").Trim(),
            ReceiptFileId = ReadFileId(ServerSyncHelper.Col(row, "receipt_file_id")),
            ReceiptFileName = ServerSyncHelper.ColumnText(row, "receipt_file_name"),
            ServerUpdatedAt = RowDelta.ReadUpdatedAt(row)
        };
        string reviewText = ServerSyncHelper.ColumnText(row, "review_status").Trim();
        if (reviewText.Length > 0 && Enum.TryParse<ReviewStatus>(reviewText, ignoreCase: true, out var rs))
            mapped.ReviewStatus = rs;
        else
            mapped.IsApproved = ServerSyncHelper.Col(row, "is_approved") is bool approved && approved;
        mapped.ReviewReason = ServerSyncHelper.ColumnText(row, "review_reason");
        string reviewedBy = ServerSyncHelper.ColumnText(row, "reviewed_by");
        mapped.ReviewedBy = reviewedBy.Length > 0 ? reviewedBy : ServerSyncHelper.ColumnText(row, "approved_by");
        if (ServerSyncHelper.Col(row, "reviewed_at") is DateTime reviewedAt) mapped.ReviewedAt = reviewedAt;
        else mapped.ApprovedDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(row, "approved_date"));
        return mapped;
    }

    private static string ResolvedGlFromRow(object row)
    {
        string gl = ServerSyncHelper.ColumnText(row, "resolved_gl_code").Trim();
        return gl.Length > 0 ? gl : ServerSyncHelper.ColumnText(row, "claim_type_code").Trim();
    }

    private static long? ReadFileId(object? raw)
    {
        if (raw == null || raw is DBNull) return null;
        try { long id = Convert.ToInt64(raw, CultureInfo.InvariantCulture); return id > 0 ? id : null; }
        catch { return null; }
    }

    // =========================================================================
    // 2c. RECEIPT ATTACH ON A SAVED CLAIM (keeps the delta baseline in step)
    // =========================================================================
    /// <summary>
    /// Links an uploaded receipt to saved claim <paramref name="claimId"/> and re-baselines that row so the
    /// <c>updated_at</c> bump is not reported as a concurrency conflict on the next save.
    /// </summary>
    internal static ClaimRecord? AttachReceiptToSavedClaim(long claimId, long fileId, string fileName)
        => AttachFilesToSavedClaim(claimId, new[] { new ClaimFileLink(fileId, fileName) });

    internal static ClaimRecord? AttachFilesToSavedClaim(long claimId, IEnumerable<ClaimFileLink> files)
        => Rebaseline(ServerDispatcher.LinkClaimFiles(claimId, files));

    internal static ClaimRecord? UpdateFileDocTypeOnSavedClaim(long claimId, long fileId, string docType)
        => Rebaseline(ServerDispatcher.UpdateClaimFileDocType(claimId, fileId, docType));

    internal static ClaimRecord? UnlinkFileFromSavedClaim(long claimId, long fileId)
        => Rebaseline(ServerDispatcher.UnlinkClaimFile(claimId, fileId));

    /// <summary>Caches the fresh row's files and re-baselines it so the updated_at bump is not a concurrency conflict.</summary>
    private static ClaimRecord? Rebaseline(ClaimRecord? fresh)
    {
        if (fresh == null) return null;
        ClaimFilesCoordinator.RememberServerRows(new[] { fresh });
        ClaimBaseline.UpsertEntry(fresh.ClaimId, ServerDispatcher.ClaimFingerprint(fresh), fresh.ServerUpdatedAt);
        // Our own updated_at bump must not read as a remote change on the next surgical save.
        EnsureLookupCaches();
        EnrichClaims(new List<ClaimRecord> { fresh });
        MergeBaselineRecords(new[] { fresh }, newMax: null, newCount: null);
        return fresh;
    }

    // =========================================================================
    // 3. FETCH CLAIMS WITH OFFLINE FALLBACK
    // =========================================================================
    internal static List<ClaimRecord> FetchClaimRecords()
    {
        EnsureLookupCaches();
        if (ServerEnvironment.IsOnline) TrySyncErpMoneyFlow();
        var list = ServerSyncHelper.FetchAuthoritativeList(Module, "ClaimRecord (claims_master)", _ =>
        {
            var claims = ServerDispatcher.FetchClaims();
            AppLogger.Info($"[PostgreSQL Query] claims_master returned {claims.Count} record(s).");
            // Enrich first so the baseline fingerprints match the rows the sheet will show (default Payment Account).
            EnrichClaims(claims);
            // Only reached when the server answered: an empty result is an authoritative (empty) baseline.
            ClaimBaseline.Capture(claims, c => c.ClaimId, ServerDispatcher.ClaimFingerprint, c => c.ServerUpdatedAt);
            CaptureBaselineRecords(claims);
            ClaimFilesCoordinator.RememberServerRows(claims);
            return claims;
        });
        EnrichClaims(list);
        return list;
    }

    /// <summary>Fills the UI-only columns ([JsonIgnore]: lost in offline snapshots) from the lookup caches.</summary>
    internal static void EnrichClaims(List<ClaimRecord> claims)
    {
        var vehicleGl = CurrentVehicleGlAccounts;
        foreach (var c in claims)
        {
            c.ProjectId = RowDelta.NormUpperKey(c.ProjectId);
            if (c.ProjectId.Length == 0 && !c.IsFromSqlAccounting)
            {
                string matched = TryMatchClaimProject(c.Description, c.ReceiptNo, c.ErpProjectCode, c.VehiclePlate, ResolveParentGlCode(c), c.ReceiptDate);
                if (matched.Length > 0)
                {
                    c.ProjectId = matched;
                    if (string.IsNullOrWhiteSpace(c.VehiclePlate)) c.VehiclePlate = VehiclePlateOf(matched);
                }
            }
            c.ProjectName = ProjectNameOf(c.ProjectId);
            c.PayingCompany = (c.PayingCompany ?? string.Empty).Trim();
            if (c.PayingCompany.Length == 0 && c.ProjectId.Length > 0)
                c.PayingCompany = CompanyOfProject(c.ProjectId);
            c.SqlAccountProject = (c.SqlAccountProject ?? string.Empty).Trim();
            if (c.SqlAccountProject.Length == 0 && c.ProjectId.Length > 0) c.SqlAccountProject = SqlProjectOf(c.ProjectId);
            if (c.SqlAccountProject.Length == 0) c.SqlAccountProject = (c.ErpProjectCode ?? string.Empty).Trim();
            SyncPaymentFields(c);
            if (string.IsNullOrWhiteSpace(c.StaffName)) c.StaffName = StaffNameOf(c.StaffId);

            // Clean description in Claim Type; authoritative GL Code (per-vehicle sub-account when a plate matches).
            string parentCode = ResolveParentGlCode(c);
            var type = FindClaimType(parentCode);
            c.ClaimType = type != null && !string.IsNullOrWhiteSpace(type.Description)
                ? type.Description
                : (string.IsNullOrWhiteSpace(c.ClaimType) ? parentCode : c.ClaimType);
            string existingGl = (c.ResolvedGlCode ?? string.Empty).Trim();
            var exactSub = existingGl.Length == 0 ? null
                : vehicleGl.FirstOrDefault(v => string.Equals(v.GlCode, existingGl, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(v.ParentGlCode, parentCode, StringComparison.OrdinalIgnoreCase));
            string plateKeyOfClaim = VehicleGlAccountRecord.NormalizePlateKey(c.VehiclePlate);
            if (exactSub != null && (plateKeyOfClaim.Length == 0
                    || string.Equals(exactSub.VehiclePlateNorm, plateKeyOfClaim, StringComparison.OrdinalIgnoreCase)))
                c.ResolvedGlCode = exactSub.GlCode;
            else
                c.ResolvedGlCode = ServerDispatcher.ResolveVehicleGlCode(parentCode, c.VehiclePlate, vehicleGl).ResolvedCode;
            c.TotalAmount = c.Amount + c.TaxAmount;

            // Receipt file / Source are [JsonIgnore] or creation-only: restore from the server cache, then label.
            ClaimFilesCoordinator.RestoreServerFields(c);
            c.ReceiptFileDisplay = ClaimFilesCoordinator.DisplayFor(c);
        }
    }

    // =========================================================================
    // 4. LOOKUP LISTS FOR THE 'Data' SHEET (server first, offline cache second)
    // =========================================================================
    /// <summary>
    /// Refreshes the in-memory caches (SQL Accounting claim accounts mirrored first when reachable) and writes
    /// ProjectIDList / StaffIDList / StaffShortNameList / VehiclePlateList / ClaimTypeList / TaxCodeList.
    /// Runs on the Excel macro thread (ManagerEventsBase.SyncLookups).
    /// </summary>
    internal static void SyncLookupLists()
    {
        LoadLookupCaches(refreshFromSqlAccounting: true);
        WriteLookupLists();
    }

    private static void WriteLookupLists()
    {
        try
        {
            var projects = ProjectSqlMap.Keys.OrderBy(k => k, StringComparer.OrdinalIgnoreCase).ToList();
            if (projects.Count > 0)
            {
                DataList.SyncAlignedLists(new Dictionary<string, IEnumerable<string>>
                {
                    ["ProjectIDList"] = projects,
                    ["ProjectNameList"] = projects.Select(ProjectNameOf).ToList()
                });
            }

            // StaffIDList and StaffShortNameList are index-aligned ([ColumnSync] Staff ID <-> Staff Name).
            var staff = StaffNameMap.Where(kv => kv.Key > 0 && kv.Value.Length > 0).OrderBy(kv => kv.Key).ToList();
            if (staff.Count > 0)
            {
                DataList.SyncAlignedLists(new Dictionary<string, IEnumerable<string>>
                {
                    ["StaffIDList"] = staff.Select(s => s.Key.ToString(CultureInfo.InvariantCulture)).ToList(),
                    ["StaffShortNameList"] = staff.Select(s => s.Value).ToList()
                });
            }

            DataList.SyncVehiclePlateLists(ServerSyncHelper.LoadVehiclePlateDirectory(Module));

            var claimTypes = CurrentClaimTypes.Select(t => (t.Description ?? string.Empty).Trim()).Where(l => l.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (claimTypes.Count > 0) DataList.SyncValues("ClaimTypeList", claimTypes);

            var paymentNames = CurrentPaymentAccounts.Select(a => a.Description.Trim()).Where(n => n.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (paymentNames.Count > 0) DataList.SyncValues("PaymentAccountList", paymentNames);

            var payCodes = new List<string>();
            try { if (!ServerEnvironment.SimulateOffline) payCodes = ServerDispatcher.FetchActivePayrollPayCodes(); }
            catch (Exception ex) { AppLogger.Warn($"[{Module}] Payroll pay code list fetch failed: {ex.Message}"); }
            if (payCodes.Count == 0) payCodes = new List<string> { "CLAIM", "ADV_PAID", "ADV", "ALLOW", "BONUS", "COMM", "DED", "LOAN" };
            DataList.SyncValues("PayrollPayCodeList", payCodes);

            DataList.SyncValues("TaxCodeList", ClaimTaxCodes.All.Where(c => c.Length > 0).ToList());
            DataList.SyncValues("ClaimDirectionList", ClaimDirections.All.Where(c => c.Length > 0).ToList());
            DataList.SyncValues("ClaimFlowTypeList", ClaimFlowTypes.All.Where(c => c.Length > 0).ToList());
            DataList.SyncValues("ClaimStatusList", new List<string>
            {
                nameof(ClaimStatus.Draft), nameof(ClaimStatus.Pending_Approval), nameof(ClaimStatus.Unpaid), nameof(ClaimStatus.In_Payroll), nameof(ClaimStatus.Approved), nameof(ClaimStatus.Paid),
                nameof(ClaimStatus.Rejected), nameof(ClaimStatus.Receivable)
            });
            DataList.SyncValues("StaffClaimStatusList", new List<string>
            {
                nameof(ClaimStatus.Draft), nameof(ClaimStatus.Pending_Approval), nameof(ClaimStatus.Unpaid),
                nameof(ClaimStatus.In_Payroll), nameof(ClaimStatus.Paid), nameof(ClaimStatus.Rejected)
            });
            // Per-sheet lists: "Claims Out" (ClaimsOutTable) / "Claims In" (ClaimsInTable).
            DataList.SyncValues("ClaimOutFlowTypeList", ClaimFlowTypes.OutTypes.ToList());
            DataList.SyncValues("ClaimInFlowTypeList", ClaimFlowTypes.InTypes.ToList());
            DataList.SyncValues("StaffClaimFlowTypeList", ClaimFlowTypes.StaffClaimTypes.ToList());
            DataList.SyncValues("PayrollRunStatusList", new List<string> { SKSB_App.Core.Integration.Payroll.PayrollRunStatuses.PendingReview, SKSB_App.Core.Integration.Payroll.PayrollRunStatuses.Approved, SKSB_App.Core.Integration.Payroll.PayrollRunStatuses.Finalized, SKSB_App.Core.Integration.Payroll.PayrollRunStatuses.Voided });
            var companies = InternalCompanyNames.Where(n => n.Length > 0).ToList();
            if (companies.Count > 0) DataList.SyncValues("InternalCompanyList", companies);
            DataList.SyncValues("ClaimOutStatusList", new List<string>
            {
                nameof(ClaimStatus.Draft), nameof(ClaimStatus.Pending_Approval), nameof(ClaimStatus.Unpaid), nameof(ClaimStatus.Paid), nameof(ClaimStatus.Rejected)
            });
            DataList.SyncValues("ClaimInStatusList", new List<string>
            {
                nameof(ClaimStatus.Draft), nameof(ClaimStatus.Pending_Approval), nameof(ClaimStatus.Receivable), nameof(ClaimStatus.Paid),
                nameof(ClaimStatus.Settled), nameof(ClaimStatus.Rejected)
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Lookup list sync failed: {ex.Message}");
        }
    }

    private static void LoadLookupCaches(bool refreshFromSqlAccounting)
    {
        var staffMap = new Dictionary<long, string>();
        try
        {
            foreach (var s in StaffLookupHelper.LoadCachedStaff().Where(s => s.StaffID > 0))
            {
                string name = s.StaffDetails?.PreferredShortName?.Trim() ?? string.Empty;
                if (name.Length > 0) staffMap[s.StaffID] = name;
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Staff lookup failed: {ex.Message}"); }

        var projectMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var projectPlateMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var projectNameMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var statusMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var projectTypeMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var projectStartMap = new Dictionary<string, DateOnly?>(StringComparer.OrdinalIgnoreCase);
        var matcherCandidates = new List<ServerDispatcher.ClaimProjectCandidate>();
        try
        {
            var linkedVehicleCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var rows = ServerSyncHelper.LookupFromServerOrSnapshot(Module, "project_master",
                db =>
                {
                    foreach (string table in new[] { "vehicle_road_taxes", "vehicle_inspections", "vehicle_insurances", "vehicle_permits", "vehicle_maintenance", "vehicle_services", "vehicle_insurance_claims" })
                    {
                        try
                        {
                            foreach (string code in db.Query<string>($"SELECT DISTINCT TRIM(project_code) FROM {table} WHERE COALESCE(TRIM(project_code), '') <> '';"))
                                linkedVehicleCodes.Add(code.ToUpperInvariant());
                        }
                        catch (Exception) { /* table/column may not exist yet */ }
                    }
                    return db.Query<dynamic>("SELECT project_id, COALESCE(sql_account_project_code, '') AS sql_code, COALESCE(vehicle_plate, '') AS plate, COALESCE(project_name, '') AS project_name, COALESCE(project_type, '') AS project_type, start_date, COALESCE(reference_no, '') AS ref_no, target_end_date, COALESCE(status, '') AS status FROM project_master ORDER BY project_id;")
                        .Select(r => (Id: ((object?)r.project_id)?.ToString() ?? string.Empty, Sql: ((object?)r.sql_code)?.ToString() ?? string.Empty, Plate: ((object?)r.plate)?.ToString() ?? string.Empty, Name: ((object?)r.project_name)?.ToString() ?? string.Empty, Type: ((object?)r.project_type)?.ToString() ?? string.Empty, Start: ServerSyncHelper.ValidDate((object?)r.start_date), Ref: ((object?)r.ref_no)?.ToString() ?? string.Empty, End: ServerSyncHelper.ValidDate((object?)r.target_end_date), Status: ((object?)r.status)?.ToString() ?? string.Empty))
                        .ToList();
                },
                () => (OfflineSnapshot.Load<List<ProjectRecord>>() ?? new List<ProjectRecord>())
                    .Select(p => (Id: p.ProjectCode ?? string.Empty, Sql: p.ProjectDetails?.SqlAccountProjectCode ?? string.Empty, Plate: p.ProjectDetails?.VehiclePlate ?? string.Empty, Name: p.ProjectDetails?.ProjectName ?? string.Empty, Type: p.ProjectDetails?.ProjectType.ToString() ?? string.Empty, Start: p.ProjectDetails == null ? (DateOnly?)null : (DateOnly?)p.ProjectDetails.StartDate, Ref: p.ProjectDetails?.ReferenceNo ?? string.Empty, End: p.ProjectDetails == null ? (DateOnly?)null : (DateOnly?)p.ProjectDetails.TargetEndDate, Status: p.ProjectDetails?.Status.ToString() ?? string.Empty))
                    .ToList());
            foreach (var (id, sql, plate, pname, ptype, pstart, pref, pend, pstatus) in rows)
            {
                string key = RowDelta.NormUpperKey(id);
                if (key.Length == 0) continue;
                matcherCandidates.Add(new ServerDispatcher.ClaimProjectCandidate(key, pref.Trim(), sql.Trim(), plate.Trim(), ptype.Trim(),
                    pstart, pend, pstatus.Trim(), linkedVehicleCodes.Contains(key)));
                projectStartMap[key] = pstart;
                projectMap[key] = sql.Trim();
                projectNameMap[key] = pname.Trim();
                statusMap[key] = pstatus.Trim();
                projectTypeMap[key] = ptype.Trim();
                string p = plate.Trim().ToUpperInvariant();
                if (p.Length > 0) projectPlateMap[key] = p;
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Project lookup failed: {ex.Message}"); }

        // Internal companies + project -> company map (best effort; never blocks the claim lookups).
        var projectCompanyMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var internalCompanies = new List<string>();
        try
        {
            if (ServerEnvironment.IsOnline)
            {
                var db = new PostgreSqlService();
                foreach (string name in db.Query<string>("SELECT short_company_name FROM company_master WHERE is_internal = TRUE AND is_active = TRUE AND COALESCE(TRIM(short_company_name), '') <> '' ORDER BY company_id;"))
                    internalCompanies.Add(name.Trim());
                foreach (var r in db.Query<dynamic>("SELECT pm.project_id, cm.short_company_name FROM project_master pm JOIN company_master cm ON cm.company_id = pm.company_id WHERE COALESCE(TRIM(cm.short_company_name), '') <> '';"))
                {
                    string pid = RowDelta.NormUpperKey(((object?)r.project_id)?.ToString() ?? string.Empty);
                    string co = (((object?)r.short_company_name)?.ToString() ?? string.Empty).Trim();
                    if (pid.Length > 0 && co.Length > 0) projectCompanyMap[pid] = co;
                }
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Company lookup failed: {ex.Message}"); }

        if (refreshFromSqlAccounting) TryMirrorSqlClaimAccounts();
        var (types, vehicles) = LoadClaimAccountsFromServerOrSnapshot();
        var paymentAccounts = LoadPaymentAccounts(refreshFromSqlAccounting);

        List<ServerDispatcher.InventoryLookupEntry>? inventoryChoices = null;
        if (!ServerEnvironment.SimulateOffline)
        {
            try { inventoryChoices = ServerDispatcher.FetchInventoryDropdownEntries(); }
            catch (Exception ex) { AppLogger.Warn($"[{Module}] Inventory lookup failed: {ex.Message}"); }
        }

        var sortedCodes = projectMap.Keys.Where(k => k.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderByDescending(k => k.Length).ThenBy(k => k, StringComparer.Ordinal).ToList();
        lock (_cacheSync)
        {
            _paymentAccounts = paymentAccounts;
            _staffNameMap = staffMap;
            _projectNameMap = projectNameMap;
            _projectTypeMap = projectTypeMap;
            _projectStartDateMap = projectStartMap;
            _sortedProjectCodes = sortedCodes;
            _projectMatcher = new ServerDispatcher.ClaimProjectMatcher(matcherCandidates);
            _projectSqlMap = projectMap;
            if (internalCompanies.Count > 0 || ServerEnvironment.IsOnline) { _internalCompanies = internalCompanies; _projectCompanyMap = projectCompanyMap; }
            _projectStatusMap = statusMap;
            _projectVehiclePlateMap = projectPlateMap;
            _claimTypes = types;
            if (inventoryChoices != null) _inventoryChoices = inventoryChoices;
            _vehicleGlAccounts = vehicles;
            _cachesLoaded = true;
        }
        AppLogger.Info($"[{Module}] Lookup caches: {staffMap.Count} staff, {projectMap.Count} project(s), " +
            $"{types.Count} claim type(s), {vehicles.Count} vehicle GL sub-account(s).");
    }

    /// <summary>Bank / cash accounts: SQL Accounting -> PostgreSQL mirror when requested, else server cache, else offline snapshot. Never throws.</summary>
    private static List<AccountingPaymentAccountRow> LoadPaymentAccounts(bool refreshFromSqlAccounting)
    {
        List<AccountingPaymentAccountRow>? rows = null;
        try
        {
            if (ServerEnvironment.IsOnline)
            {
                if (refreshFromSqlAccounting)
                {
                    try
                    {
                        var fb = new FirebirdAccountingService().FetchPaymentAccounts();
                        if (fb.Count > 0) ServerDispatcher.SyncSqlPaymentAccounts(fb);
                    }
                    catch (Exception ex) { AppLogger.Warn($"[{Module}] Payment account mirror skipped: {ex.Message}"); }
                }
                rows = ServerDispatcher.FetchSqlPaymentAccounts();
                if (rows.Count > 0) OfflineSnapshot.Save(rows, writeToDatabase: false);
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Payment account lookup failed: {ex.Message}"); }

        if (rows == null || rows.Count == 0)
            rows = OfflineSnapshot.Load<List<AccountingPaymentAccountRow>>() ?? new List<AccountingPaymentAccountRow>();
        return rows.OrderBy(r => r.GlCode, StringComparer.Ordinal).ToList();
    }

    /// <summary>
    /// SQL Accounting (Firebird) -> PostgreSQL mirror. Never throws: an unreachable Firebird host is logged and the
    /// cached PostgreSQL lookup is used instead.
    /// </summary>
    private static void TryMirrorSqlClaimAccounts()
    {
        if (!ServerEnvironment.IsOnline) return;

        AccountingClaimAccountsResult result;
        try
        {
            result = new FirebirdAccountingService().FetchClaimAccounts();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Firebird SQL Accounting unreachable ({ex.Message}); using cached PostgreSQL claim accounts.");
            return;
        }

        try
        {
            ServerDispatcher.SyncSqlClaimAccounts(result);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] lookup_sql_claim_types sync failed: {ex.Message}");
        }
    }

    private static (List<ClaimTypeRecord> Types, List<VehicleGlAccountRecord> Vehicles) LoadClaimAccountsFromServerOrSnapshot()
    {
        List<ClaimTypeRecord>? types = null;
        List<VehicleGlAccountRecord>? vehicles = null;

        if (ServerEnvironment.IsOnline)
        {
            types = ServerSyncHelper.FetchWithOfflineFallback<List<ClaimTypeRecord>>($"{Module}.ClaimTypes", _ => ServerDispatcher.FetchClaimTypes());
            vehicles = ServerSyncHelper.FetchWithOfflineFallback<List<VehicleGlAccountRecord>>($"{Module}.VehicleGlAccounts", _ => ServerDispatcher.FetchVehicleGlAccounts());

            // Cache for offline sessions only when the server actually answered.
            if (ServerEnvironment.IsOnline)
            {
                if (types is { Count: > 0 }) OfflineSnapshot.Save(types, writeToDatabase: false);
                if (vehicles is { Count: > 0 }) OfflineSnapshot.Save(vehicles, writeToDatabase: false);
            }
        }

        types ??= OfflineSnapshot.Load<List<ClaimTypeRecord>>() ?? new List<ClaimTypeRecord>();
        vehicles ??= OfflineSnapshot.Load<List<VehicleGlAccountRecord>>() ?? new List<VehicleGlAccountRecord>();

        // Snapshots drop [JsonIgnore] VehicleSubAccountCount: derive it again.
        foreach (var t in types.Where(t => t.VehicleSubAccountCount == 0))
            t.VehicleSubAccountCount = vehicles.Count(v => !v.IsDisposed &&
                string.Equals(v.ParentGlCode, t.GlCode, StringComparison.OrdinalIgnoreCase));

        return (types.OrderBy(t => t.GlCode, StringComparer.Ordinal).ToList(), vehicles);
    }

}
