namespace SKSB_App.StaffManager;

using System.Globalization;
using System.Text;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.Types.Attributes;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;

public static class ServerSyncCommands
{
    /// <summary>
    /// Fills a blank <see cref="StaffDetails.StaffShortName"/> from the staff name (first 2 + last word), so saving never
    /// overwrites staff_master.short_name with an empty string when the sheet has no Short Name value.
    /// </summary>
    internal static void DeriveShortNames(IEnumerable<StaffRecord>? staffList)
    {
        if (staffList == null) return;
        foreach (var staff in staffList)
        {
            var details = staff.StaffDetails;
            if (details == null || !string.IsNullOrWhiteSpace(details.StaffShortName)) continue;
            details.StaffShortName = RuleEvaluator.ApplyTextTransform(details.StaffName ?? string.Empty, TransformKind.ShortNameFirstLast);
        }
    }

    // =========================================================================
    // 1. DELTA BASELINES & FINGERPRINTS
    // =========================================================================
    // Rows as last loaded from the server; diffing the sheet against them yields the delta to save.
    private static readonly TableBaseline<long> StaffBaseline = new();
    private static readonly TableBaseline<long> VehicleLicenseBaseline = new();
    private static readonly TableBaseline<long> SkillLicenseBaseline = new();
    private static readonly TableBaseline<long> WorkPermitBaseline = new();
    private static readonly TableBaseline<long> StaffSalaryBaseline = new();
    private static readonly TableBaseline<long> StaffLeaveBaseline = new();

    // Delta (save) fingerprints = data-only fingerprint + review columns, so Review Status / Reason-only edits persist.
    private static string StaffFingerprint(StaffRecord s) => RowDelta.JoinFields(StaffDataFingerprint(s), s.ReviewStatus.ToString(), RowDelta.Norm(s.ReviewReason));

    private static string StaffDataFingerprint(StaffRecord s)
    {
        var d = s.StaffDetails ?? new StaffDetails();
        return RowDelta.JoinFields(
            RowDelta.Norm(s.StaffID),
            RowDelta.Norm(d.StaffName),
            RowDelta.Norm(d.StaffShortName),
            RowDelta.Norm(d.Department),
            RowDelta.Norm(d.NRIC),
            RowDelta.Norm(d.Passport),
            RowDelta.Norm(d.Phone),
            RowDelta.Norm(d.Email),
            RowDelta.Norm(d.Company),
            RowDelta.Norm(d.JoinDate),
            RowDelta.Norm(d.ResignDate),
            d.ContractStatus.ToString(),
            RowDelta.Norm(d.JobTitle),
            RowDelta.Norm(d.Nationality),
            RowDelta.Norm(d.Nickname),
            RowDelta.Norm(d.PassportExpiryDate),
            RowDelta.Norm(d.BankName),
            RowDelta.Norm(d.BankAccount),
            RowDelta.Norm(d.EpfNo),
            RowDelta.Norm(d.SocsoNo),
            RowDelta.Norm(d.TaxNo),
            RowDelta.Norm(d.AnnualLeaveEntitlement),
            RowDelta.Norm(d.MedicalLeaveEntitlement));
    }

    private static string WorkPermitFingerprint(WorkPermit p) => RowDelta.JoinFields(WorkPermitDataFingerprint(p), p.ReviewStatus.ToString(), RowDelta.Norm(p.ReviewReason));

    private static string WorkPermitDataFingerprint(WorkPermit p) => RowDelta.JoinFields(
        RowDelta.Norm(p.PermitID),
        RowDelta.Norm(p.StaffID),
        RowDelta.Norm(p.PermitNumber),
        RowDelta.Norm(p.RenewDate),
        RowDelta.Norm(p.ExpiryDate),
        p.Status.ToString(),
        RowDelta.Norm(p.Cost),
        RowDelta.Norm(p.Remarks));

    private static string VehicleLicenseFingerprint(VehicleLicense l) => RowDelta.JoinFields(VehicleLicenseDataFingerprint(l), l.ReviewStatus.ToString(), RowDelta.Norm(l.ReviewReason));

    private static string VehicleLicenseDataFingerprint(VehicleLicense l) => RowDelta.JoinFields(
        RowDelta.Norm(l.VehicleLicenseID),
        RowDelta.Norm(l.StaffID),
        l.VehicleLicenseClass.ToString(),
        RowDelta.Norm(l.RenewDate),
        RowDelta.Norm(l.ExpiryDate),
        l.VehicleLicenseStatus.ToString(),
        RowDelta.Norm(l.Cost));

    private static string SkillLicenseFingerprint(SkillLicense l) => RowDelta.JoinFields(SkillLicenseDataFingerprint(l), l.ReviewStatus.ToString(), RowDelta.Norm(l.ReviewReason));

    private static string SkillLicenseDataFingerprint(SkillLicense l) => RowDelta.JoinFields(
        RowDelta.Norm(l.SkillLicenseID),
        RowDelta.Norm(l.StaffID),
        RowDelta.Norm(l.SkillLicenseType),
        RowDelta.Norm(l.RenewDate),
        RowDelta.Norm(l.ExpiryDate),
        l.SkillLicenseStatus.ToString(),
        RowDelta.Norm(l.Cost));

    private static string StaffSalaryFingerprint(StaffSalary s) => RowDelta.JoinFields(
        StaffSalaryDataFingerprint(s), RowDelta.Norm(s.SalaryBefore), s.ReviewStatus.ToString(), RowDelta.Norm(s.ReviewReason));

    /// <summary>Approval-neutral salary data; excludes computed SalaryBefore so auto-chain shifts never reset approvals.</summary>
    private static string StaffSalaryDataFingerprint(StaffSalary s) => RowDelta.JoinFields(
        RowDelta.Norm(s.SalaryID),
        RowDelta.Norm(s.StaffID),
        RowDelta.Norm(s.EffectiveDate),
        s.SalaryBasis.ToString(),
        RowDelta.Norm(s.SalaryRate),
        RowDelta.Norm(s.Remarks));

    private static string StaffLeaveFingerprint(StaffLeave l) => RowDelta.JoinFields(
        RowDelta.Norm(l.LeaveID),
        RowDelta.Norm(l.StaffID),
        RowDelta.Norm(l.LeaveDate),
        RowDelta.Norm(l.LeaveEndDate),
        RowDelta.Norm(l.LeaveType),
        RowDelta.Norm(l.LeaveDay),
        RowDelta.Norm(l.Description),
        l.Status.ToString(),
        RowDelta.Norm(l.ApprovedBy),
        RowDelta.Norm(l.ApprovedDate),
        l.ReviewStatus.ToString(),
        RowDelta.Norm(l.ReviewReason));

    // -------------------------------------------------------------------------
    // Core fingerprints (Source File policy): Remarks / Description-only edits never require proof, and computed
    // SalaryBefore is excluded so auto-chain shifts never flag untouched legacy salary rows as user-edited.
    // -------------------------------------------------------------------------
    private static string VehicleLicenseCoreFingerprint(VehicleLicense l) => VehicleLicenseDataFingerprint(l);

    private static string SkillLicenseCoreFingerprint(SkillLicense l) => SkillLicenseDataFingerprint(l);

    private static string WorkPermitCoreFingerprint(WorkPermit p) => RowDelta.JoinFields(
        RowDelta.Norm(p.PermitID),
        RowDelta.Norm(p.StaffID),
        RowDelta.Norm(p.PermitNumber),
        RowDelta.Norm(p.RenewDate),
        RowDelta.Norm(p.ExpiryDate),
        p.Status.ToString(),
        RowDelta.Norm(p.Cost));

    private static string StaffSalaryCoreFingerprint(StaffSalary w) => RowDelta.JoinFields(
        w.StaffID.ToString(CultureInfo.InvariantCulture),
        RowDelta.Norm(w.EffectiveDate),
        w.SalaryBasis.ToString(),
        RowDelta.Norm(w.SalaryRate));

    private static string StaffLeaveCoreFingerprint(StaffLeave l) => RowDelta.JoinFields(
        RowDelta.Norm(l.StaffID),
        RowDelta.Norm(l.LeaveDate),
        RowDelta.Norm(l.LeaveEndDate),
        RowDelta.Norm(l.LeaveType),
        RowDelta.Norm(l.LeaveDay),
        l.Status.ToString());

    // -------------------------------------------------------------------------
    // can_approve enforcement (EditNoApprove / ApproveOnly)
    // -------------------------------------------------------------------------
    private static readonly ApprovalBaseline<long> LeaveApprovalBaseline = new();
    private static readonly ApprovalBaseline<long> StaffApprovalBaseline = new();
    private static readonly ApprovalBaseline<long> VehicleLicenseApprovalBaseline = new();
    private static readonly ApprovalBaseline<long> SkillLicenseApprovalBaseline = new();
    private static readonly ApprovalBaseline<long> WorkPermitApprovalBaseline = new();
    private static readonly ApprovalBaseline<long> SalaryApprovalBaseline = new();

    private static RowApproval LeaveApprovalState(StaffLeave l) => l.Status switch
    {
        StaffLeaveStatus.Approved => RowApproval.Approved,
        StaffLeaveStatus.Rejected => RowApproval.Rejected,
        _ => RowApproval.Pending
    };

    /// <summary>Every leave field except the approval state / trail (Unapproved, Pending_Claims, Approved and Rejected are equivalent here).</summary>
    private static string LeaveDataFingerprint(StaffLeave l) => RowDelta.JoinFields(
        RowDelta.Norm(l.StaffID), RowDelta.Norm(l.LeaveDate), RowDelta.Norm(l.LeaveEndDate), RowDelta.Norm(l.LeaveType), RowDelta.Norm(l.LeaveDay), RowDelta.Norm(l.Description));

    private static void CaptureApprovalBaselines(List<StaffRecord> serverList)
    {
        var staff = serverList.Where(s => s != null).ToList();
        StaffApprovalBaseline.Capture(staff, s => s.StaffID, ApprovalGuard.ReviewState, StaffDataFingerprint, s => s.StaffID > 0);
        VehicleLicenseApprovalBaseline.Capture(staff.SelectMany(s => s.VehicleLicenses ?? new()), l => l.VehicleLicenseID, ApprovalGuard.ReviewState, VehicleLicenseDataFingerprint, l => l.VehicleLicenseID > 0);
        SkillLicenseApprovalBaseline.Capture(staff.SelectMany(s => s.SkillLicenses ?? new()), l => l.SkillLicenseID, ApprovalGuard.ReviewState, SkillLicenseDataFingerprint, l => l.SkillLicenseID > 0);
        WorkPermitApprovalBaseline.Capture(staff.SelectMany(s => s.WorkPermits ?? new()), p => p.PermitID, ApprovalGuard.ReviewState, WorkPermitDataFingerprint, p => p.PermitID > 0);
        SalaryApprovalBaseline.Capture(staff.SelectMany(s => s.Salaries ?? new()), w => w.SalaryID, ApprovalGuard.ReviewState, StaffSalaryDataFingerprint, w => w.SalaryID > 0);
        LeaveApprovalBaseline.Capture(staff.SelectMany(s => s.Leaves ?? new()), l => l.LeaveID, LeaveApprovalState, LeaveDataFingerprint, l => l.LeaveID > 0);
    }

    /// <summary>
    /// Applies the user's can_approve rules. EditNoApprove: leaves cannot be newly Approved / Rejected, and editing an Approved leave
    /// resets it to Pending. ApproveOnly: only leave approval fields may change (any other table edit / added / deleted row is blocked).
    /// <paramref name="addIssue"/> receives (table label, message).
    /// </summary>
    internal static void EnforceApprovalPermission(IReadOnlyList<StaffRecord> staff, Action<string, string> addIssue)
    {
        var mode = ApprovalGuard.GetMode(ManagerKeys.Staff);
        if (mode == ApprovalMode.Full) return;
        var all = staff.Where(s => s != null).ToList();

        // Only EditNoApprove resets an edited Approved row to Pending_Review (matches ProjectManager/ClaimManager/ScheduleManager);
        // Full/Admin edits stay Approved.
        void Table<T>(string label, IEnumerable<T> src, ApprovalBaseline<long> bl, Func<T, long> id, Func<T, string> fp) where T : class, IReviewableRow
        {
            var rows = src.Where(r => r != null).ToList();
            ApprovalGuard.Enforce(mode, "Staff Manager", rows, bl, id, r => id(r) <= 0, ApprovalGuard.ReviewState, fp,
                ApprovalGuard.ResetReview, r => $"{label}: {(id(r) > 0 ? "#" + id(r) : "new row")}", msg => addIssue(label, msg), k => $"{label}: #{k}");
        }
        Table("Staff Details", all, StaffApprovalBaseline, s => s.StaffID, StaffDataFingerprint);
        Table("Vehicle Licenses", all.SelectMany(s => s.VehicleLicenses ?? new()), VehicleLicenseApprovalBaseline, l => l.VehicleLicenseID, VehicleLicenseDataFingerprint);
        Table("Skill Licenses", all.SelectMany(s => s.SkillLicenses ?? new()), SkillLicenseApprovalBaseline, l => l.SkillLicenseID, SkillLicenseDataFingerprint);
        Table("Work Permits", all.SelectMany(s => s.WorkPermits ?? new()), WorkPermitApprovalBaseline, p => p.PermitID, WorkPermitDataFingerprint);
        Table("Staff Salaries", all.SelectMany(s => s.Salaries ?? new()), SalaryApprovalBaseline, w => w.SalaryID, StaffSalaryDataFingerprint);

        var leaves = all.SelectMany(s => s.Leaves ?? new()).Where(l => l != null).ToList();
        void ResetLeave(StaffLeave l)
        {
            l.Status = StaffLeaveStatus.Unapproved;
            l.ReviewStatus = ReviewStatus.Pending_Review;
            l.ApprovedBy = string.Empty; l.ApprovedDate = null;
            l.ReviewedBy = string.Empty; l.ReviewedAt = null;
        }
        ApprovalGuard.Enforce(mode, "Staff Manager", leaves, LeaveApprovalBaseline,
            l => l.LeaveID, l => l.LeaveID <= 0, LeaveApprovalState, LeaveDataFingerprint, ResetLeave,
            l => l.LeaveID > 0 ? $"Staff Leaves: Leave #{l.LeaveID}" : $"Staff Leaves: new leave (Staff #{l.StaffID})",
            msg => addIssue("StaffLeavesTable", msg), id => $"Staff Leaves: Leave #{id}");
    }

    private static void CaptureBaselines(List<StaffRecord> serverList)
    {
        CaptureApprovalBaselines(serverList);
        StaffBaseline.Capture(serverList, s => s.StaffID, StaffFingerprint, s => s.ServerUpdatedAt);
        VehicleLicenseBaseline.Capture(serverList.SelectMany(s => s.VehicleLicenses), l => l.VehicleLicenseID, VehicleLicenseFingerprint, l => l.ServerUpdatedAt, VehicleLicenseCoreFingerprint);
        SkillLicenseBaseline.Capture(serverList.SelectMany(s => s.SkillLicenses), l => l.SkillLicenseID, SkillLicenseFingerprint, l => l.ServerUpdatedAt, SkillLicenseCoreFingerprint);
        WorkPermitBaseline.Capture(serverList.SelectMany(s => s.WorkPermits), p => p.PermitID, WorkPermitFingerprint, p => p.ServerUpdatedAt, WorkPermitCoreFingerprint);
        RememberSalaryEmploymentIds(serverList);
        StaffSalaryBaseline.Capture(serverList.SelectMany(s => s.Salaries), w => w.SalaryID, StaffSalaryFingerprint, w => w.ServerUpdatedAt, StaffSalaryCoreFingerprint);
        StaffLeaveBaseline.Capture(serverList.SelectMany(s => s.Leaves), l => l.LeaveID, StaffLeaveFingerprint, l => l.ServerUpdatedAt, StaffLeaveCoreFingerprint);
        CaptureLeaveApprovals(serverList.SelectMany(s => s.Leaves ?? new List<StaffLeave>()));
        CaptureReviewBaselines(serverList);
        CaptureStaffDetailsBaselines(serverList);
        RememberPayrollLeaveKeys(serverList);
    }

    // -------------------------------------------------------------------------
    // Baseline StaffDetails (restores columns missing from older workbooks so saves don't blank staff_master)
    // -------------------------------------------------------------------------
    private static readonly Dictionary<long, StaffDetails> _baselineStaffDetails = new();
    private static readonly object _baselineStaffDetailsLock = new();

    private static void CaptureStaffDetailsBaselines(List<StaffRecord> serverList)
    {
        lock (_baselineStaffDetailsLock)
        {
            _baselineStaffDetails.Clear();
            foreach (var s in serverList)
                if (s != null && s.StaffID > 0 && s.StaffDetails != null) _baselineStaffDetails[s.StaffID] = s.StaffDetails with { };
        }
    }

    internal static bool TryGetBaselineStaffDetails(long staffId, out StaffDetails details)
    {
        lock (_baselineStaffDetailsLock)
        {
            if (staffId > 0 && _baselineStaffDetails.TryGetValue(staffId, out var d) && d != null) { details = d; return true; }
        }
        details = null!;
        return false;
    }

    // -------------------------------------------------------------------------
    // Baseline review status (lets SheetMapper stamp ReviewedBy / ReviewedAt only when the status actually changed)
    // -------------------------------------------------------------------------
    private static readonly Dictionary<(string Table, long Id), ReviewStatus> _baselineReviews = new();
    private static readonly object _reviewSync = new();

    private static void CaptureReviewBaselines(List<StaffRecord> serverList)
    {
        lock (_reviewSync)
        {
            _baselineReviews.Clear();
            foreach (var s in serverList)
            {
                if (s == null) continue;
                if (s.StaffID > 0) _baselineReviews[("staff", s.StaffID)] = s.ReviewStatus;
                foreach (var l in s.VehicleLicenses ?? new()) if (l.VehicleLicenseID > 0) _baselineReviews[("vehicle", l.VehicleLicenseID)] = l.ReviewStatus;
                foreach (var l in s.SkillLicenses ?? new()) if (l.SkillLicenseID > 0) _baselineReviews[("skill", l.SkillLicenseID)] = l.ReviewStatus;
                foreach (var p in s.WorkPermits ?? new()) if (p.PermitID > 0) _baselineReviews[("permit", p.PermitID)] = p.ReviewStatus;
                foreach (var w in s.Salaries ?? new()) if (w.SalaryID > 0) _baselineReviews[("salary", w.SalaryID)] = w.ReviewStatus;
            }
        }
    }

    internal static bool TryGetBaselineReview(string table, long id, out ReviewStatus status)
    {
        lock (_reviewSync)
        {
            if (id > 0 && _baselineReviews.TryGetValue((table, id), out status)) return true;
        }
        status = default;
        return false;
    }

    // -------------------------------------------------------------------------
    // Baseline leave approval trail (lets SheetMapper keep Approved By / Date and handle sheets without 'Status')
    // -------------------------------------------------------------------------
    private static readonly Dictionary<long, (StaffLeaveStatus Status, string ApprovedBy, DateOnly? ApprovedDate)> _baselineLeaveApprovals = new();
    private static readonly object _leaveApprovalSync = new();

    private static void CaptureLeaveApprovals(IEnumerable<StaffLeave> leaves)
    {
        lock (_leaveApprovalSync)
        {
            _baselineLeaveApprovals.Clear();
            foreach (var l in leaves)
                if (l != null && l.LeaveID > 0) _baselineLeaveApprovals[l.LeaveID] = (l.Status, l.ApprovedBy ?? string.Empty, l.ApprovedDate);
        }
    }

    private static void RememberLeaveApproval(StaffLeave l)
    {
        if (l == null || l.LeaveID <= 0) return;
        lock (_leaveApprovalSync) _baselineLeaveApprovals[l.LeaveID] = (l.Status, l.ApprovedBy ?? string.Empty, l.ApprovedDate);
    }

    internal static bool TryGetBaselineLeaveApproval(long leaveId, out (StaffLeaveStatus Status, string ApprovedBy, DateOnly? ApprovedDate) info)
    {
        lock (_leaveApprovalSync)
        {
            if (leaveId > 0 && _baselineLeaveApprovals.TryGetValue(leaveId, out info)) return true;
        }
        info = default;
        return false;
    }

    // -------------------------------------------------------------------------
    // Saved-row / core-modified probes (SourceFilePolicy rules)
    // -------------------------------------------------------------------------
    /// <summary>True once a server load captured the staff baselines (Draft partitioning is unsafe before that).</summary>
    internal static bool HasServerBaseline => StaffBaseline.HasBaseline;

    internal static bool IsSavedVehicleLicense(long id) => id > 0 && VehicleLicenseBaseline.ContainsKey(id);
    internal static bool IsSavedSkillLicense(long id) => id > 0 && SkillLicenseBaseline.ContainsKey(id);
    internal static bool IsSavedWorkPermit(long id) => id > 0 && WorkPermitBaseline.ContainsKey(id);
    internal static bool IsSavedSalary(long id) => id > 0 && StaffSalaryBaseline.ContainsKey(id);
    internal static bool IsSavedLeave(long id) => id > 0 && StaffLeaveBaseline.ContainsKey(id);

    internal static bool IsVehicleLicenseCoreModified(VehicleLicense l) => VehicleLicenseBaseline.IsCoreModified(l.VehicleLicenseID, l, VehicleLicenseCoreFingerprint);
    internal static bool IsSkillLicenseCoreModified(SkillLicense l) => SkillLicenseBaseline.IsCoreModified(l.SkillLicenseID, l, SkillLicenseCoreFingerprint);
    internal static bool IsWorkPermitCoreModified(WorkPermit p) => WorkPermitBaseline.IsCoreModified(p.PermitID, p, WorkPermitCoreFingerprint);
    internal static bool IsSalaryCoreModified(StaffSalary w) => StaffSalaryBaseline.IsCoreModified(w.SalaryID, w, StaffSalaryCoreFingerprint);
    internal static bool IsLeaveCoreModified(StaffLeave l) => StaffLeaveBaseline.IsCoreModified(l.LeaveID, l, StaffLeaveCoreFingerprint);

    /// <summary>True when the leave is new or any persisted field (incl. approval trail / Description) differs from the baseline.</summary>
    internal static bool IsLeaveModified(StaffLeave l) =>
        !StaffLeaveBaseline.TryGetFingerprint(l.LeaveID, out var fp) || !string.Equals(fp, StaffLeaveFingerprint(l), StringComparison.Ordinal);

    // SQL Payroll DOCKEYs seen on load / payroll resync. The sheet has no DOCKEY column, so extracted rows are
    // re-tagged from this set before saving (manual rows stay untagged and are keyed by leave_id).
    private static readonly HashSet<long> _payrollLeaveDocKeys = new();
    private static readonly object _payrollLeaveSync = new();

    // SalaryID -> staff_employment_history.employment_id seen on load. The sheet has no employment column, so extracted
    // salary rows are re-tagged from this map before chaining / duplicate-date validation.
    private static readonly Dictionary<long, long> _salaryEmploymentIds = new();
    private static readonly object _salaryEmploymentSync = new();

    private static void RememberSalaryEmploymentIds(IEnumerable<StaffRecord>? staffList)
    {
        if (staffList == null) return;
        lock (_salaryEmploymentSync)
        {
            foreach (var w in staffList.SelectMany(s => s.Salaries ?? new List<StaffSalary>()))
                if (w != null && w.SalaryID > 0 && w.EmploymentID.HasValue) _salaryEmploymentIds[w.SalaryID] = w.EmploymentID.Value;
        }
    }

    internal static void ApplySalaryEmploymentIds(StaffRecord? staff)
    {
        if (staff?.Salaries == null) return;
        lock (_salaryEmploymentSync)
        {
            foreach (var w in staff.Salaries)
                if (w != null && w.SalaryID > 0 && !w.EmploymentID.HasValue && _salaryEmploymentIds.TryGetValue(w.SalaryID, out var eid))
                    w.EmploymentID = eid;
        }
    }

    private static void RememberPayrollLeaveKeys(IEnumerable<StaffRecord>? staffList)
    {
        if (staffList == null) return;
        lock (_payrollLeaveSync)
        {
            foreach (var l in staffList.SelectMany(s => s.Leaves ?? new List<StaffLeave>()))
                if (l.PayrollDocKey is > 0 and var k) _payrollLeaveDocKeys.Add(k);
        }
    }

    /// <summary>Tags sheet-extracted leaves whose ID is a known SQL Payroll DOCKEY (keeps tags restored from JSON snapshots).</summary>
    private static void TagPayrollLeaves(IEnumerable<StaffRecord> staffList)
    {
        lock (_payrollLeaveSync)
        {
            foreach (var l in staffList.SelectMany(s => s.Leaves ?? new List<StaffLeave>()))
            {
                bool isPayroll = l.LeaveID > 0 && l.LeaveID < StaffLeave.ManualLeaveIdFloor &&
                    (l.PayrollDocKey == l.LeaveID || _payrollLeaveDocKeys.Contains(l.LeaveID) || !HasServerBaseline);
                l.PayrollDocKey = isPayroll ? l.LeaveID : null;
            }
        }
    }

    // =========================================================================
    // 2. SAVE COMMANDS
    // =========================================================================
    /// <summary>
    /// Non-interactive save (startup pending upload / contracts without conflict checks). Upsert-only: with no
    /// baseline every row is upserted; with a baseline only changed rows are written, overwriting the server.
    /// </summary>
    public static bool SaveStaffSilent(List<StaffRecord> staffList, out string errorMessage) =>
        SaveStaffWithDelta(staffList, forceOverwrite: true, out errorMessage, out _, allowClearDrafts: false);

    /// <summary>
    /// Delta save: only rows that differ from the last server load are written (no hard deletes). Modified rows
    /// are checked against their server <c>updated_at</c>; on conflict nothing is saved and
    /// <paramref name="conflicts"/> lists the affected rows.
    /// </summary>
    public static bool SaveStaffWithDelta(List<StaffRecord> staffList, bool forceOverwrite, out string errorMessage, out IReadOnlyList<ConcurrencyConflict>? conflicts,
        bool allowClearDrafts = true)
    {
        return ServerSyncHelper.ExecuteDeltaSave("StaffManager", "SaveStaffWithDelta", out errorMessage, out conflicts, setError =>
        {
            DeriveShortNames(staffList);

            // 1. Auxiliary SkillLicenseTypesTable. Startup pending-upload commit runs before the sheets are populated:
            //    fall back to the offline snapshot so the lookup table is never wiped.
            var skillTypes = SheetMapper.ExtractSkillLicenseTypes();
            if (skillTypes.Count == 0 && OfflineSnapshot.HasPendingSnapshot<List<StaffRecord>>())
                skillTypes = OfflineSnapshot.Load<List<SkillLicenseType>>() ?? skillTypes;

            // 2. PostgreSQL first; local snapshots only after the server accepted the data.
            if (staffList == null || staffList.Count == 0)
            {
                if (skillTypes.Count > 0)
                {
                    // ExtractSkillLicenseTypes left the overlay on "Reading table: ..."; show the commit step instead.
                    LoadingOverlay.Report(Loc.T("save.overlay.committing"), Loc.T("save.overlay.committingDetail"));
                    ServerDispatcher.Dispatch(skillTypes);
                    OfflineSnapshot.Save(skillTypes, writeToDatabase: false);
                }
                return true;
            }

            // Child rows inherit the owning staff ID when the sheet left it blank.
            foreach (var s in staffList)
            {
                foreach (var l in s.VehicleLicenses) if (l.StaffID == 0) l.StaffID = s.StaffID;
                foreach (var l in s.SkillLicenses) if (l.StaffID == 0) l.StaffID = s.StaffID;
                foreach (var p in s.WorkPermits) if (p.StaffID == 0) p.StaffID = s.StaffID;
                foreach (var w in s.Salaries) if (w.StaffID == 0) w.StaffID = s.StaffID;
                foreach (var l in s.Leaves) if (l.StaffID == 0) l.StaffID = s.StaffID;
            }

            // File-less new child rows stay on this PC as personal Drafts; the salary chain is re-derived from
            // the server-bound rows only (so a Draft revision never shifts a saved row's "Salary Before").
            SheetMapper.PartitionAndPersistChildDrafts(staffList, allowClearDrafts);
            foreach (var s in staffList) s.RecomputeSalaryChain();
            TagPayrollLeaves(staffList); // DOCKEY is not a sheet column: mirror vs. manual decides the write path

            var payload = new StaffDeltaPayload
            {
                Staff = StaffBaseline.Diff(staffList.Where(s => s.StaffID > 0), s => s.StaffID, StaffFingerprint),
                VehicleLicenses = VehicleLicenseBaseline.Diff(
                    staffList.SelectMany(s => s.VehicleLicenses).Where(l => l.StaffID > 0 && l.VehicleLicenseClass != VehicleLicenseClass.None),
                    l => l.VehicleLicenseID, VehicleLicenseFingerprint),
                SkillLicenses = SkillLicenseBaseline.Diff(
                    staffList.SelectMany(s => s.SkillLicenses).Where(l => l.StaffID > 0 && !string.IsNullOrWhiteSpace(l.SkillLicenseType)),
                    l => l.SkillLicenseID, SkillLicenseFingerprint),
                WorkPermits = WorkPermitBaseline.Diff(
                    staffList.SelectMany(s => s.WorkPermits).Where(p => p.StaffID > 0),
                    p => p.PermitID, WorkPermitFingerprint),
                Salaries = StaffSalaryBaseline.Diff(
                    staffList.SelectMany(s => s.Salaries).Where(w => w.StaffID > 0 && w.SalaryRate > 0m && w.SalaryBasis != SalaryBasis.None),
                    w => w.SalaryID, StaffSalaryFingerprint),
                Leaves = StaffLeaveBaseline.Diff(
                    staffList.SelectMany(s => s.Leaves).Where(l => l.LeaveID > 0 && l.StaffID > 0),
                    l => l.LeaveID, StaffLeaveFingerprint),
                SkillLicenseTypes = skillTypes
            };

            // Single FK-safe transaction: lookup types + staff_master + child licenses (rolled back on any conflict).
            LoadingOverlay.Report(Loc.T("save.overlay.committing"), Loc.T("save.overlay.committingDetail"));
            using (PostgreSqlService.UseAuditSource("Staff Manager"))
            {
                ServerDispatcher.PersistStaffDelta(payload, forceOverwrite);
            }

            // Sheet-first allowances (only when AllowanceTypesTable exists in the workbook; never blocks the staff save).
            try
            {
                var allowanceTypes = SheetMapper.ExtractAllowanceTypes();
                if (allowanceTypes != null && ServerEnvironment.IsOnline)
                {
                    using (PostgreSqlService.UseAuditSource("Staff Manager"))
                    {
                        SaveAllowanceTypesToDb(allowanceTypes);
                        SyncStaffAllowanceAdjustmentsFromSheet(staffList);
                    }
                }
            }
            catch (Exception allowEx)
            {
                AppLogger.Warn($"[StaffManager] Allowance sync skipped: {allowEx.Message}");
            }

            try
            {
                SKSB_App.Core.Integration.Auth.AuthRepository.SyncStaffProfilesFromStaffManager(
                    staffList.Where(s => s.StaffID > 0).Select(s => (
                        s.StaffID,
                        // Display name priority: Nickname -> Short Name (app.users.display_name).
                        !string.IsNullOrWhiteSpace(s.StaffDetails.Nickname) ? s.StaffDetails.Nickname.Trim() : s.StaffDetails.StaffShortName,
                        s.StaffDetails.AppUsername,
                        s.StaffDetails.Email,
                        s.StaffDetails.FallbackAccess)));
            }
            catch (Exception authEx)
            {
                AppLogger.Warn($"[StaffManager] app.users profile sync skipped: {authEx.Message}");
            }

            if (skillTypes.Count > 0) OfflineSnapshot.Save(skillTypes, writeToDatabase: false);
            OfflineSnapshot.Save(staffList, writeToDatabase: false);
            return true;
        });
    }

    /// <summary>Offline save: snapshots the staff list AND the skill license types, and queues the pending upload.</summary>
    public static void SaveStaffOffline(List<StaffRecord> staffList)
    {
        DeriveShortNames(staffList);
        foreach (var s in staffList)
        {
            foreach (var l in s.VehicleLicenses) if (l.StaffID == 0) l.StaffID = s.StaffID;
            foreach (var l in s.SkillLicenses) if (l.StaffID == 0) l.StaffID = s.StaffID;
            foreach (var p in s.WorkPermits) if (p.StaffID == 0) p.StaffID = s.StaffID;
            foreach (var w in s.Salaries) if (w.StaffID == 0) w.StaffID = s.StaffID;
            foreach (var l in s.Leaves) if (l.StaffID == 0) l.StaffID = s.StaffID;
        }
        SheetMapper.PartitionAndPersistChildDrafts(staffList, allowClearDrafts: true);
        foreach (var s in staffList) s.RecomputeSalaryChain();
        TagPayrollLeaves(staffList); // persisted in the JSON snapshot so the pending upload routes rows correctly
        var skillTypes = SheetMapper.ExtractSkillLicenseTypes();
        if (skillTypes.Count > 0) OfflineSnapshot.Save(skillTypes, writeToDatabase: false);
        OfflineSnapshot.SaveOfflineSnapshot(staffList);
    }

    public static List<SkillLicenseType> FetchSkillLicenseTypesFromDb() =>
        ServerSyncHelper.FetchAuthoritativeList("StaffManager", "SkillLicenseTypesTable", ServerSyncHelper.QuerySkillLicenseTypes);

    // =========================================================================
    // 2b. LOAD (PostgreSQL / offline snapshot + personal local child Drafts)
    // =========================================================================
    /// <summary>
    /// Loads staff from PostgreSQL (or the offline snapshot); PostgreSQL + Staff Files is the single source of truth
    /// (no live SQL Payroll importer). Personal local child Drafts are merged back after baselines are captured.
    /// </summary>
    public static List<StaffRecord>? FetchStaffRecords()
    {
        var pgRecords = ServerSyncHelper.FetchAuthoritativeList("StaffManager", "StaffRecord (all staff tables)", QueryStaffRecords);
        if (pgRecords == null) return null;

        RememberPayrollLeaveKeys(pgRecords);
        SheetMapper.MergePersistedChildDrafts(pgRecords);
        foreach (var s in pgRecords) s.RecomputeSalaryChain();
        RegisterSalarySchedules(pgRecords);
        return pgRecords;
    }

    /// <summary>
    /// Registers every staff salary schedule (hourly rate by effective date) into the staged <see cref="WageProvider"/>
    /// for WAGE_RATE(...) lookups.
    /// </summary>
    private static void RegisterSalarySchedules(List<StaffRecord> staffList)
    {
        try
        {
            WageProvider.ClearSchedules();
            foreach (var s in staffList)
            {
                var schedule = new Dictionary<DateTime, double>();
                foreach (var w in s.Salaries.Where(w => w.SalaryRate > 0m).OrderBy(w => w.EffectiveDate).ThenBy(w => w.SalaryID))
                    schedule[w.EffectiveDate.ToDateTime(TimeOnly.MinValue)] = (double)decimal.Round(w.GetHourlyRateExact(), 4);
                if (schedule.Count == 0) continue;

                foreach (string key in new[] { s.StaffDetails.StaffName, s.StaffDetails.StaffShortName, s.StaffID.ToString(CultureInfo.InvariantCulture) }
                             .Where(k => !string.IsNullOrWhiteSpace(k)).Distinct(StringComparer.OrdinalIgnoreCase))
                    WageProvider.RegisterWorkerWages(key, schedule);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] Registering salary schedules failed: {ex.Message}");
        }
    }

    /// <summary>Assembles every staff profile (master + licenses) from PostgreSQL. An empty server returns an empty list.</summary>
    private static List<StaffRecord> QueryStaffRecords(PostgreSqlService db)
    {
        // Creates staff_files / staff_work_permits / source_file_id columns before the joined reads below.
        bool fileJoin = true;
        try { ServerDispatcher.EnsureStaffSchema(); }
        catch (Exception ex)
        {
            fileJoin = false;
            AppLogger.Warn($"[StaffManager] Staff schema bootstrap skipped (source files not joined): {ex.Message}");
        }

        string Child(string table) => fileJoin ? ServerDispatcher.StaffChildSelectWithFile(table) : $"SELECT t.* FROM {table} t";

        const string sqlStaffs = "SELECT * FROM staff_master ORDER BY staff_id;";
        string sqlVehicleLicenses = Child("staff_vehicle_licenses") + " ORDER BY t.vehicle_license_id;";
        string sqlSkillLicenses = Child("staff_skill_licenses") + " ORDER BY t.skill_license_id;";
        string sqlWorkPermits = Child("staff_work_permits") + " ORDER BY t.permit_id;";
        string sqlSalaries = Child("staff_salaries") + " ORDER BY t.staff_id, t.effective_date, t.salary_id;";
        // All rows: SQL Payroll mirrors (LeaveID = payroll_dockey) and manual entries (LeaveID = leave_id).
        string sqlLeaves = Child("staff_leaves") + " ORDER BY t.staff_id, t.leave_date DESC, COALESCE(t.payroll_dockey, t.leave_id) DESC;";

        var rawStaffs = db.Query<dynamic>(sqlStaffs)?.ToList();
        if (rawStaffs != null && rawStaffs.Count > 0)
        {
            var staffs = new Dictionary<long, StaffRecord>();
            foreach (var w in rawStaffs)
            {
                StaffRecord record = MapStaffRow((object)w);
                staffs[record.StaffID] = record;
            }

            var vehicleLicenses = db.Query<dynamic>(sqlVehicleLicenses)?.ToList() ?? new List<dynamic>();
            foreach (var vl in vehicleLicenses)
            {
                long wid = (long)vl.staff_id;
                if (staffs.TryGetValue(wid, out var staff))
                {
                    staff.VehicleLicenses.Add(MapVehicleLicenseRow((object)vl, staff.StaffDetails.StaffName));
                }
            }

            var skillLicenses = db.Query<dynamic>(sqlSkillLicenses)?.ToList() ?? new List<dynamic>();
            foreach (var sl in skillLicenses)
            {
                long wid = (long)sl.staff_id;
                if (staffs.TryGetValue(wid, out var staff))
                {
                    staff.SkillLicenses.Add(MapSkillLicenseRow((object)sl, staff.StaffDetails.StaffName));
                }
            }

            // staff_work_permits is created lazily (schema bootstrap above): tolerate its absence.
            int permitCount = 0;
            try
            {
                var permits = db.Query<dynamic>(sqlWorkPermits)?.ToList() ?? new List<dynamic>();
                foreach (var wp in permits)
                {
                    long sid = Convert.ToInt64(wp.staff_id);
                    if (staffs.TryGetValue(sid, out var staff))
                    {
                        staff.WorkPermits.Add(MapWorkPermitRow((object)wp, staff.StaffDetails.StaffName));
                        permitCount++;
                    }
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[StaffManager] staff_work_permits not loaded (table may not exist yet): {ex.Message}");
            }

            // staff_salaries is created lazily on the first staff save: tolerate its absence on first load.
            int salaryCount = 0;
            try
            {
                var salaries = db.Query<dynamic>(sqlSalaries)?.ToList() ?? new List<dynamic>();
                foreach (var sr in salaries)
                {
                    long sid = (long)sr.staff_id;
                    if (staffs.TryGetValue(sid, out var staff))
                    {
                        staff.Salaries.Add(MapStaffSalaryRow((object)sr, staff.StaffDetails.StaffName));
                        salaryCount++;
                    }
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[StaffManager] staff_salaries not loaded (table may not exist yet): {ex.Message}");
            }

            // staff_leaves is created lazily (Schedule or Staff save): tolerate its absence on first load.
            int leaveCount = 0;
            try
            {
                var leaves = db.Query<dynamic>(sqlLeaves)?.ToList() ?? new List<dynamic>();
                foreach (var lr in leaves)
                {
                    long sid = Convert.ToInt64(lr.staff_id);
                    if (staffs.TryGetValue(sid, out var staff))
                    {
                        var leave = MapStaffLeaveRow((object)lr, staff.StaffDetails.StaffName);
                        if (leave.LeaveID <= 0) continue;
                        staff.Leaves.Add(leave);
                        leaveCount++;
                    }
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[StaffManager] staff_leaves not loaded (table may not exist yet): {ex.Message}");
            }

            var assembledList = staffs.Values.ToList();
            foreach (var s in assembledList) s.RefreshCurrentSalary();

#if DEBUG
            var sb = new StringBuilder();
            sb.AppendLine("=== POSTGRESQL DOWNLOAD SUMMARY ===");
            sb.AppendLine($"Total Staff Profiles   : {assembledList.Count}");
            sb.AppendLine($"Total Vehicle Licenses : {vehicleLicenses.Count}");
            sb.AppendLine($"Total Skill Licenses   : {skillLicenses.Count}");
            sb.AppendLine($"Total Work Permits     : {permitCount}");
            sb.AppendLine($"Total Salary Rows      : {salaryCount}");
            sb.AppendLine($"Total Staff Leaves     : {leaveCount}");
            sb.AppendLine();
            foreach (var s in assembledList)
            {
                sb.AppendLine($"  [{s.StaffID}] {s.StaffDetails.StaffName} ({s.StaffDetails.StaffShortName}) | Dept: {s.StaffDetails.Department} | Status: {s.StaffDetails.ContractStatus}");
                if (s.VehicleLicenses.Count > 0)
                {
                    sb.AppendLine($"      Vehicle Lic: " + string.Join(", ", s.VehicleLicenses.Select(v => $"{v.VehicleLicenseClass} (RM{v.Cost:F2})")));
                }
                if (s.SkillLicenses.Count > 0)
                {
                    sb.AppendLine($"      Skill Lic: " + string.Join(", ", s.SkillLicenses.Select(sk => $"{sk.SkillLicenseType} (RM{sk.Cost:F2})")));
                }
            }
            AppLogger.Info(sb.ToString());
#endif
            try
            {
                var authUsers = SKSB_App.Core.Integration.Auth.AuthRepository.GetUsersByStaffId();
                foreach (var s in assembledList)
                {
                    if (!authUsers.TryGetValue(s.StaffID, out var au)) continue;
                    s.StaffDetails.AppUsername = au.Username ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(s.StaffDetails.Email))
                        s.StaffDetails.Email = au.Email ?? string.Empty;
                    s.StaffDetails.FallbackAccess = au.FallbackManagers ?? string.Empty;
                }
            }
            catch (Exception authEx)
            {
                AppLogger.Warn($"[StaffManager] app.users profiles not loaded: {authEx.Message}");
            }

            CaptureBaselines(assembledList);
            StaffFilesCoordinator.RememberServerRows(assembledList);
            return assembledList;
        }

        // Server reachable but staff_master is empty: the (empty) result is authoritative (empty baseline: all rows are new).
        var empty = new List<StaffRecord>();
        CaptureBaselines(empty);
        StaffFilesCoordinator.RememberServerRows(empty);
        return empty;
    }

    // -------------------------------------------------------------------------
    // Row mapping (shared by the full load and conflict-baseline refresh so fingerprints always agree)
    // -------------------------------------------------------------------------
    private static StaffRecord MapStaffRow(dynamic w)
    {
        long staffId = (long)w.staff_id;
        string fullName = (string)(w.staff_name ?? string.Empty);
        string shortName = (string)(w.short_name ?? string.Empty);
        if (string.IsNullOrWhiteSpace(shortName) && !string.IsNullOrWhiteSpace(fullName))
        {
            shortName = RuleEvaluator.ApplyTextTransform(fullName, TransformKind.ShortNameFirstLast);
        }

        long parsedNric = 0;
        if (w.nric != null)
        {
            long.TryParse(w.nric.ToString(), out parsedNric);
        }

        string email = ((IDictionary<string, object>)w).TryGetValue("email", out var emObj) ? (emObj?.ToString() ?? string.Empty).Trim() : string.Empty;
        string company = ((IDictionary<string, object>)w).TryGetValue("company", out var coObj) ? (coObj?.ToString() ?? string.Empty).Trim() : string.Empty;
        object raw = w;
        string Txt(string col) => ServerSyncHelper.ColumnText(raw, col).Trim();

        var record = new StaffRecord
        {
            StaffID = staffId,
            StaffDetails = new StaffDetails
            {
                StaffName = fullName,
                StaffShortName = shortName,
                Department = (string)(w.department ?? "Worker"),
                NRIC = parsedNric,
                Passport = (string)(w.passport ?? string.Empty),
                Phone = (string)(w.phone ?? string.Empty),
                Email = email,
                Company = company,
                JoinDate = w.join_date != null ? DateOnly.FromDateTime((DateTime)w.join_date) : DateOnly.FromDateTime(DateTime.Today),
                ResignDate = w.resign_date != null ? DateOnly.FromDateTime((DateTime)w.resign_date) : null,
                ContractStatus = Enum.TryParse<ContractStatus>((string)(w.contract_status ?? "Active"), true, out var cs) ? cs : ContractStatus.Active,
                JobTitle = Txt("job_title"),
                Nationality = Txt("nationality"),
                Nickname = Txt("nickname"),
                PassportExpiryDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(raw, "passport_expiry_date")),
                BankName = Txt("bank_name"),
                BankAccount = Txt("bank_account"),
                EpfNo = Txt("epf_no"),
                SocsoNo = Txt("socso_no"),
                TaxNo = Txt("tax_no"),
                AnnualLeaveEntitlement = ServerSyncHelper.DecN(ServerSyncHelper.Col(raw, "al_entitlement")),
                MedicalLeaveEntitlement = ServerSyncHelper.DecN(ServerSyncHelper.Col(raw, "mc_entitlement"))
            },
            VehicleLicenses = new List<VehicleLicense>(),
            SkillLicenses = new List<SkillLicense>(),
            ServerUpdatedAt = RowDelta.ReadUpdatedAt(raw)
        };
        ApplyReview(record, raw);
        return record;
    }

    /// <summary>Copies <c>source_file_id</c> / joined <c>source_file_name</c> (both optional) onto a mapped child row.</summary>
    private static T WithSourceFile<T>(T row, object raw) where T : IStaffSourceFileRow
    {
        object? id = ServerSyncHelper.Col(raw, "source_file_id");
        row.SourceFileId = id != null && Convert.ToInt64(id, CultureInfo.InvariantCulture) is > 0 and var fid ? fid : null;
        row.SourceFileName = ServerSyncHelper.ColumnText(raw, "source_file_name").Trim();
        if (row is IReviewableRow reviewable) ApplyReview(reviewable, raw);
        return row;
    }

    /// <summary>
    /// Copies <c>review_status</c> / <c>review_reason</c> / <c>reviewed_by</c> / <c>reviewed_at</c> when the server row has them
    /// (pre-migration rows keep the record defaults; <see cref="StaffLeave"/> keeps its status-derived value).
    /// </summary>
    private static void ApplyReview(IReviewableRow row, object raw) => ServerSyncHelper.ApplyReview(row, raw);

    private static WorkPermit MapWorkPermitRow(dynamic wp, string staffName) => WithSourceFile(new WorkPermit
    {
        PermitID = wp.permit_id != null ? Convert.ToInt64(wp.permit_id) : 0,
        StaffID = Convert.ToInt64(wp.staff_id),
        StaffName = staffName,
        PermitNumber = (string)(wp.permit_number ?? string.Empty),
        RenewDate = wp.renew_date != null ? DateOnly.FromDateTime((DateTime)wp.renew_date) : DateOnly.FromDateTime(DateTime.Today),
        ExpiryDate = wp.expiry_date != null ? DateOnly.FromDateTime((DateTime)wp.expiry_date) : DateOnly.FromDateTime(DateTime.Today.AddYears(1)),
        Status = Enum.TryParse<WorkPermitStatus>((string)(wp.status ?? "Valid"), true, out WorkPermitStatus ps) ? ps : WorkPermitStatus.Valid,
        Cost = wp.cost != null ? Convert.ToDecimal(wp.cost) : 0.00m,
        Remarks = (string)(wp.remarks ?? string.Empty),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt((object)wp)
    }, (object)wp);

    private static VehicleLicense MapVehicleLicenseRow(dynamic vl, string staffName) => WithSourceFile(new VehicleLicense
    {
        VehicleLicenseID = vl.vehicle_license_id != null ? (long)vl.vehicle_license_id : 0,
        StaffID = (long)vl.staff_id,
        StaffName = staffName,
        VehicleLicenseClass = Enum.TryParse<VehicleLicenseClass>((string)(vl.vehicle_license_class ?? vl.license_type ?? vl.license_class ?? "None"), true, out var lc) ? lc : VehicleLicenseClass.None,
        RenewDate = vl.renew_date != null ? DateOnly.FromDateTime((DateTime)vl.renew_date) : DateOnly.FromDateTime(DateTime.Today),
        ExpiryDate = vl.expiry_date != null ? DateOnly.FromDateTime((DateTime)vl.expiry_date) : DateOnly.FromDateTime(DateTime.Today.AddYears(1)),
        VehicleLicenseStatus = Enum.TryParse<VehicleLicenseStatus>((string)(vl.status ?? "Valid"), true, out var ls) ? ls : VehicleLicenseStatus.Valid,
        Cost = vl.cost != null ? Convert.ToDecimal(vl.cost) : 0.00m,
        ServerUpdatedAt = RowDelta.ReadUpdatedAt((object)vl)
    }, (object)vl);

    private static SkillLicense MapSkillLicenseRow(dynamic sl, string staffName) => WithSourceFile(new SkillLicense
    {
        SkillLicenseID = sl.skill_license_id != null ? (long)sl.skill_license_id : 0,
        StaffID = (long)sl.staff_id,
        StaffName = staffName,
        SkillLicenseType = (string)(sl.skill_license_type ?? sl.license_type ?? string.Empty),
        RenewDate = sl.renew_date != null ? DateOnly.FromDateTime((DateTime)sl.renew_date) : DateOnly.FromDateTime(DateTime.Today),
        ExpiryDate = sl.expiry_date != null ? DateOnly.FromDateTime((DateTime)sl.expiry_date) : DateOnly.FromDateTime(DateTime.Today.AddYears(1)),
        SkillLicenseStatus = Enum.TryParse<SkillLicenseStatus>((string)(sl.status ?? "Valid"), true, out var ls) ? ls : SkillLicenseStatus.Valid,
        Cost = sl.cost != null ? Convert.ToDecimal(sl.cost) : 0.00m,
        ServerUpdatedAt = RowDelta.ReadUpdatedAt((object)sl)
    }, (object)sl);

    private static StaffSalary MapStaffSalaryRow(dynamic sr, string staffName) => WithSourceFile(new StaffSalary
    {
        SalaryID = sr.salary_id != null ? Convert.ToInt64(sr.salary_id) : 0,
        StaffID = Convert.ToInt64(sr.staff_id),
        StaffName = staffName,
        EffectiveDate = sr.effective_date != null ? DateOnly.FromDateTime((DateTime)sr.effective_date) : DateOnly.FromDateTime(DateTime.Today),
        SalaryBefore = sr.salary_before != null ? Convert.ToDecimal(sr.salary_before) : (decimal?)null,
        SalaryBeforeBasis = Enum.TryParse<SalaryBasis>((string)(sr.salary_before_basis ?? "None"), true, out SalaryBasis bb) ? bb : SalaryBasis.None,
        SalaryBasis = Enum.TryParse<SalaryBasis>((string)(sr.salary_basis ?? "Monthly"), true, out SalaryBasis sb) ? sb : SalaryBasis.Monthly,
        SalaryRate = sr.salary_rate != null ? Convert.ToDecimal(sr.salary_rate) : 0m,
        Remarks = (string)(sr.remarks ?? string.Empty),
        EmploymentID = ServerSyncHelper.Col((object)sr, "employment_id") is { } eidObj && eidObj != DBNull.Value
            ? Convert.ToInt64(eidObj)
            : (long?)null,
        ServerUpdatedAt = RowDelta.ReadUpdatedAt((object)sr)
    }, (object)sr);

    /// <summary>
    /// Maps a <c>staff_leaves</c> row; <see cref="StaffLeave.LeaveID"/> is <c>COALESCE(payroll_dockey, leave_id)</c>
    /// (SQL Payroll mirror vs. manual entry), and <see cref="StaffLeave.PayrollDocKey"/> marks mirrored rows.
    /// </summary>
    private static StaffLeave MapStaffLeaveRow(dynamic lr, string staffName)
    {
        string statusText = ServerSyncHelper.ColumnText((object)lr, "status").Trim();
        string leaveTypeText = PayrollLeaveMapper.MapStatus((string)(lr.leave_type ?? string.Empty)).ToString();
        StaffLeaveStatus st;
        if (statusText.Equals("Pending_Approval", StringComparison.OrdinalIgnoreCase))
            st = !StaffLeave.IsFileExemptLeaveType(leaveTypeText) && ServerSyncHelper.Col((object)lr, "source_file_id") == null
                ? StaffLeaveStatus.Pending_Claims : StaffLeaveStatus.Unapproved;
        else if (!Enum.TryParse<StaffLeaveStatus>(statusText, true, out st))
            st = StaffLeaveStatus.Approved;
        var leaveDate = lr.leave_date != null ? DateOnly.FromDateTime((DateTime)lr.leave_date) : DateOnly.FromDateTime(DateTime.Today);
        return WithSourceFile(new StaffLeave
    {
        LeaveID = lr.payroll_dockey != null ? Convert.ToInt64(lr.payroll_dockey) : (lr.leave_id != null ? Convert.ToInt64(lr.leave_id) : 0),
        PayrollDocKey = lr.payroll_dockey != null ? Convert.ToInt64(lr.payroll_dockey) : (long?)null,
        StaffID = Convert.ToInt64(lr.staff_id),
        StaffName = staffName,
        LeaveDate = leaveDate,
        LeaveEndDate = ToNullableDateOnly(ServerSyncHelper.Col((object)lr, "leave_end_date")) ?? leaveDate,
        LeaveType = PayrollLeaveMapper.MapStatus((string)(lr.leave_type ?? string.Empty)).ToString(),
        LeaveDay = lr.leave_day != null ? Convert.ToDecimal(lr.leave_day) : 1m,
        Description = (string)(lr.description ?? string.Empty),
        Status = st,
        ReviewStatus = ReviewPolicy.MapLeaveStatus(st),
        ApprovedBy = ServerSyncHelper.ColumnText((object)lr, "approved_by").Trim(),
        ApprovedDate = ToNullableDateOnly(ServerSyncHelper.Col((object)lr, "approved_date")),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt((object)lr)
    }, (object)lr);
    }

    private static DateOnly? ToNullableDateOnly(object? v) => v switch
    {
        DateOnly d => d,
        DateTime dt => DateOnly.FromDateTime(dt),
        DateTimeOffset dto => DateOnly.FromDateTime(dto.Date),
        string s when DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var p) => DateOnly.FromDateTime(p),
        _ => null
    };

    /// <summary>
    /// Links an uploaded source file to a saved staff child row and re-baselines it (the link bumps <c>updated_at</c>).
    /// False when the row no longer exists; <paramref name="fileName"/> is the File Vault name joined from staff_files.
    /// </summary>
    internal static bool AttachSourceFileToSavedRow(string dbTable, long rowId, long fileId, out string fileName)
    {
        fileName = string.Empty;
        var raw = ServerDispatcher.UpdateStaffChildSourceFile(dbTable, rowId, fileId);
        if (raw == null) return false;

        IStaffSourceFileRow mapped;
        switch (dbTable)
        {
            case "staff_vehicle_licenses":
                var vl = MapVehicleLicenseRow(raw, string.Empty); mapped = vl;
                VehicleLicenseBaseline.UpsertEntry(vl.VehicleLicenseID, VehicleLicenseFingerprint(vl), vl.ServerUpdatedAt, VehicleLicenseCoreFingerprint(vl)); break;
            case "staff_skill_licenses":
                var sl = MapSkillLicenseRow(raw, string.Empty); mapped = sl;
                SkillLicenseBaseline.UpsertEntry(sl.SkillLicenseID, SkillLicenseFingerprint(sl), sl.ServerUpdatedAt, SkillLicenseCoreFingerprint(sl)); break;
            case "staff_work_permits":
                var wp = MapWorkPermitRow(raw, string.Empty); mapped = wp;
                WorkPermitBaseline.UpsertEntry(wp.PermitID, WorkPermitFingerprint(wp), wp.ServerUpdatedAt, WorkPermitCoreFingerprint(wp)); break;
            case "staff_salaries":
                var sr = MapStaffSalaryRow(raw, string.Empty); mapped = sr;
                StaffSalaryBaseline.UpsertEntry(sr.SalaryID, StaffSalaryFingerprint(sr), sr.ServerUpdatedAt, StaffSalaryCoreFingerprint(sr));
                if (sr.SalaryID > 0 && sr.EmploymentID.HasValue)
                    lock (_salaryEmploymentSync) _salaryEmploymentIds[sr.SalaryID] = sr.EmploymentID.Value;
                break;
            case "staff_leaves":
                var lv = MapStaffLeaveRow(raw, string.Empty); mapped = lv;
                StaffLeaveBaseline.UpsertEntry(lv.LeaveID, StaffLeaveFingerprint(lv), lv.ServerUpdatedAt, StaffLeaveCoreFingerprint(lv));
                RememberLeaveApproval(lv); break;
            default:
                return false;
        }
        fileName = mapped.SourceFileName;
        StaffFilesCoordinator.RememberSingleRow(dbTable, rowId, mapped.SourceFileId, mapped.SourceFileName);
        return true;
    }

    // =========================================================================
    // 3. CONCURRENCY CONFLICT RESOLUTION ("Keep Server Values")
    // =========================================================================
    /// <summary>
    /// After the pane wrote the server's values into the conflicting cells, re-reads ONLY those rows and moves their
    /// delta baselines to the server's latest fingerprint + <c>updated_at</c>. The next save then treats them as
    /// unchanged, while every other edited row keeps its local edits and its original baseline.
    /// </summary>
    public static void AcceptServerConflictBaselines(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        ServerSyncHelper.RefreshConflictBaselines("StaffManager", conflicts, db =>
        {
            int staff = RowDelta.RefreshByIds(db, conflicts, "staff_master", "staff_id", StaffBaseline,
                r => MapStaffRow((object)r), s => s.StaffID, StaffFingerprint, s => s.ServerUpdatedAt);
            int vehicle = RowDelta.RefreshByIds(db, conflicts, "staff_vehicle_licenses", "vehicle_license_id", VehicleLicenseBaseline,
                r => MapVehicleLicenseRow((object)r, string.Empty), l => l.VehicleLicenseID, VehicleLicenseFingerprint, l => l.ServerUpdatedAt, VehicleLicenseCoreFingerprint);
            int skill = RowDelta.RefreshByIds(db, conflicts, "staff_skill_licenses", "skill_license_id", SkillLicenseBaseline,
                r => MapSkillLicenseRow((object)r, string.Empty), l => l.SkillLicenseID, SkillLicenseFingerprint, l => l.ServerUpdatedAt, SkillLicenseCoreFingerprint);
            int permit = RowDelta.RefreshByIds(db, conflicts, "staff_work_permits", "permit_id", WorkPermitBaseline,
                r => MapWorkPermitRow((object)r, string.Empty), p => p.PermitID, WorkPermitFingerprint, p => p.ServerUpdatedAt, WorkPermitCoreFingerprint);
            int salary = RowDelta.RefreshByIds(db, conflicts, "staff_salaries", "salary_id", StaffSalaryBaseline,
                r => MapStaffSalaryRow((object)r, string.Empty), s => s.SalaryID, StaffSalaryFingerprint, s => s.ServerUpdatedAt, StaffSalaryCoreFingerprint);
            int leave = RowDelta.RefreshByIds(db, conflicts, "staff_leaves", ServerDispatcher.StaffLeaveKeyExpr, StaffLeaveBaseline,
                r =>
                {
                    var lv = MapStaffLeaveRow((object)r, string.Empty);
                    RememberLeaveApproval(lv);
                    return lv;
                }, l => l.LeaveID, StaffLeaveFingerprint, l => l.ServerUpdatedAt, StaffLeaveCoreFingerprint);

            AppLogger.Info($"[StaffManager] Keep Server Values: refreshed {staff + vehicle + skill + permit + salary + leave} conflict baseline(s) " +
                $"(staff {staff}, vehicle lic {vehicle}, skill lic {skill}, work permits {permit}, salaries {salary}, leaves {leave}).");
        });
    }

    // =========================================================================
    // STAFF SUMMARY (READ-ONLY FETCHES)
    // =========================================================================
    private static string FormatClock(TimeOnly? t) => t.HasValue ? t.Value.ToString("HH:mm") : "—";

    private static string FormatTimeRange(TimeOnly? inT, TimeOnly? outT) =>
        !inT.HasValue && !outT.HasValue ? "—" : $"{FormatClock(inT)} - {FormatClock(outT)}";

    private static TimeOnly? ToTimeOnly(object? v) => v switch
    {
        TimeOnly t => t,
        TimeSpan ts => TimeOnly.FromTimeSpan(ts),
        DateTime dt => TimeOnly.FromDateTime(dt),
        _ => null
    };

    private static DateOnly ToDateOnly(object? v) => v switch
    {
        DateOnly d => d,
        DateTime dt => DateOnly.FromDateTime(dt),
        _ => default
    };

    private static string JoinDistinct(IEnumerable<string> items) =>
        string.Join(", ", items.Where(i => !string.IsNullOrWhiteSpace(i)).Select(i => i.Trim()).Distinct(StringComparer.OrdinalIgnoreCase));

    /// <summary>
    /// Project fallback for present workers with no check-ins: planned projects that are still on the board
    /// (greyed-out removed-slot projects never leak), else the worker's on-board projects for that date.
    /// </summary>
    private static string OnBoardFallback(AttendanceStatus status, string plannedProjects, List<string>? onBoard) =>
        string.Join(", ", ServerSyncHelper.ResolveOnBoardProjects(status, plannedProjects, onBoard));

    public static List<StaffSummaryRow> FetchStaffSummaryRows(StaffRecord staff)
    {
        var rows = new List<StaffSummaryRow>();
        var names = new[] { staff.StaffDetails.StaffShortName, staff.StaffDetails.StaffName }
            .Where(n => !string.IsNullOrWhiteSpace(n)).Select(n => n.Trim().ToLowerInvariant()).Distinct().ToArray();

        if (ServerEnvironment.IsOnline)
        {
            try
            {
                try { ServerDispatcher.EnsureScheduleSchema(); }
                catch (Exception ex) { AppLogger.Warn($"[StaffManager] Schedule schema bootstrap skipped: {ex.Message}"); }
                var db = new PostgreSqlService();
                var att = db.Query<dynamic>(
                    "SELECT schedule_date, attendance_status, clock_in_time, clock_out_time, COALESCE(project_check_ins, '') AS project_check_ins, COALESCE(planned_projects, '') AS planned_projects, projects_done, regular_shift, additional_shifts, ot_hours, additional_ot_hours, total_flattened_hours FROM daily_attendances WHERE staff_id = @StaffId ORDER BY schedule_date DESC;",
                    new { StaffId = staff.StaffID }).ToList();

                var vehicles = new Dictionary<DateOnly, List<string>>();
                var scheduledProjects = new Dictionary<DateOnly, List<string>>();
                if (names.Length > 0)
                {
                    var onBoardRows = db.Query<dynamic>(
                        "SELECT schedule_date, project_id FROM daily_project_schedules WHERE EXISTS (SELECT 1 FROM unnest(workers) w WHERE lower(trim(w)) = ANY(@NamesLower)) ORDER BY schedule_date ASC, shift, slot_index;",
                        new { NamesLower = names });
                    foreach (var v in onBoardRows)
                    {
                        DateOnly d = ToDateOnly((object?)v.schedule_date);
                        string pid = ((string?)(v.project_id ?? string.Empty)).Trim();
                        if (pid.Length == 0) continue;
                        if (!scheduledProjects.TryGetValue(d, out var plist)) scheduledProjects[d] = plist = new List<string>();
                        plist.Add(pid);
                    }

                    var veh = db.Query<dynamic>(
                        "SELECT schedule_date, vehicles FROM daily_project_schedules WHERE COALESCE(array_length(vehicles, 1), 0) > 0 AND EXISTS (SELECT 1 FROM unnest(workers) w WHERE lower(trim(w)) = ANY(@NamesLower)) ORDER BY schedule_date ASC;",
                        new { NamesLower = names });
                    foreach (var v in veh)
                    {
                        DateOnly d = ToDateOnly((object?)v.schedule_date);
                        if (!vehicles.TryGetValue(d, out var list)) vehicles[d] = list = new List<string>();
                        if ((object?)v.vehicles is IEnumerable<string> plates) list.AddRange(plates);
                    }
                }

                foreach (var a in att)
                {
                    DateOnly date = ToDateOnly((object?)a.schedule_date);
                    string projects = ((string)(a.project_check_ins ?? string.Empty)).Trim();
                    if (projects.Length == 0 && (object?)a.projects_done is IEnumerable<string> done) projects = string.Join(", ", done);
                    var st = Enum.TryParse<AttendanceStatus>((string)(a.attendance_status ?? "Absence"), true, out AttendanceStatus parsedSt) ? parsedSt : AttendanceStatus.Absence;
                    if (projects.Length == 0)
                        projects = OnBoardFallback(st, (string)(a.planned_projects ?? string.Empty), scheduledProjects.TryGetValue(date, out var sp) ? sp : null);
                    rows.Add(new StaffSummaryRow
                    {
                        Date = date,
                        Time = FormatTimeRange(ToTimeOnly((object?)a.clock_in_time), ToTimeOnly((object?)a.clock_out_time)),
                        Status = st,
                        Projects = projects,
                        VehicleDriven = vehicles.TryGetValue(date, out var vl) ? JoinDistinct(vl) : string.Empty,
                        RegularShift = a.regular_shift != null ? Convert.ToDecimal(a.regular_shift) : 0m,
                        AdditionalShifts = a.additional_shifts != null ? Convert.ToDecimal(a.additional_shifts) : 0m,
                        OTHours = a.ot_hours != null ? Convert.ToDecimal(a.ot_hours) : 0m,
                        AdditionalOTHours = a.additional_ot_hours != null ? Convert.ToDecimal(a.additional_ot_hours) : 0m,
                        FlattenHours = a.total_flattened_hours != null ? Convert.ToDecimal(a.total_flattened_hours) : 0m
                    });
                }
                var salaried = ApplySalaryRates(staff, rows);
                try
                {
                    var claimRows = db.Query<dynamic>(
                        @"SELECT receipt_date, COALESCE(project_id, '') AS project_id, COALESCE(amount, 0) + COALESCE(tax_amount, 0) AS total_amount
                          FROM claims_master
                          WHERE staff_id = @StaffId
                            AND direction = 'Out'
                            AND status <> 'Rejected'
                            AND COALESCE(review_status, '') <> 'Rejected'
                            AND COALESCE(flow_type, '') NOT IN ('Payroll Payout', 'Statutory Payout')
                            AND receipt_date IS NOT NULL
                          ORDER BY receipt_date DESC;",
                        new { StaffId = staff.StaffID })
                        .Select(r => (Date: ToDateOnly((object?)r.receipt_date), Project: ((string?)(r.project_id ?? string.Empty) ?? string.Empty).Trim(), Total: Convert.ToDecimal((object?)r.total_amount ?? 0m)))
                        .ToList();
                    salaried = MergeClaimRows(salaried, claimRows);
                }
                catch (Exception ex) { AppLogger.Warn($"[StaffManager] Staff summary claims skipped: {ex.Message}"); }
                salaried = ApplyRequestsToSummaryRows(db, staff.StaffID, salaried);
                AppendEmploymentSpellRows(db, staff.StaffID, salaried);
                return salaried;
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[StaffManager] Staff summary query failed: {ex.Message}");
                if (!ServerEnvironment.IsOffline) return rows;
                rows.Clear();
            }
        }

        var snap = OfflineSnapshot.Load<ScheduleRecord>();
        if (snap == null) return rows;
        foreach (var w in snap.WorkerAttendance.Where(w => w.StaffID == staff.StaffID))
        {
            var plates = snap.Projects
                .Where(p => p.Workers.Any(x => names.Contains((x ?? string.Empty).Trim().ToLowerInvariant())))
                .SelectMany(p => p.Vehicles);
            string snapProjects = !string.IsNullOrWhiteSpace(w.ProjectCheckIns) ? w.ProjectCheckIns.Trim() : string.Join(", ", w.ProjectsDone);
            if (snapProjects.Length == 0)
            {
                var onBoardIds = snap.Projects
                    .Where(p => p.Workers.Any(x => names.Contains((x ?? string.Empty).Trim().ToLowerInvariant())))
                    .Select(p => p.ProjectID).ToList();
                snapProjects = OnBoardFallback(w.AttendanceStatus, w.PlannedProjects ?? string.Empty, onBoardIds);
            }
            rows.Add(new StaffSummaryRow
            {
                Date = w.DailyScheduleDate == default ? snap.DailyScheduleDate : w.DailyScheduleDate,
                Time = FormatTimeRange(w.ClockInTime, w.ClockOutTime),
                Status = w.AttendanceStatus,
                Projects = snapProjects,
                VehicleDriven = JoinDistinct(plates),
                RegularShift = w.RegularShift,
                AdditionalShifts = w.AdditionalShifts,
                OTHours = w.OTHours,
                AdditionalOTHours = w.AdditionalOTHours,
                FlattenHours = w.TotalFlattenedHours
            });
        }
        var offlineRows = ApplySalaryRates(staff, rows.OrderByDescending(r => r.Date).ToList());
        try
        {
            var claimRows = (OfflineSnapshot.Load<List<ClaimRecord>>() ?? new List<ClaimRecord>())
                .Where(c => c.StaffId == staff.StaffID
                            && string.Equals(c.Direction, ClaimDirections.Out, StringComparison.OrdinalIgnoreCase)
                            && c.Status != ClaimStatus.Rejected && c.ReviewStatus != ReviewStatus.Rejected
                            && !c.IsPayrollObligation && c.ReceiptDate.HasValue)
                .Select(c => (Date: c.ReceiptDate!.Value, Project: (c.ProjectId ?? string.Empty).Trim(), Total: c.Amount + c.TaxAmount))
                .ToList();
            offlineRows = MergeClaimRows(offlineRows, claimRows);
        }
        catch (Exception ex) { AppLogger.Warn($"[StaffManager] Offline staff summary claims skipped: {ex.Message}"); }
        return offlineRows;
    }

    // =========================================================================
    // STAFF SUMMARY: KPI STRIP (A5:E5) — what SKSB still owes the staff
    // =========================================================================
    public static StaffSummaryKpis FetchStaffSummaryKpis(StaffRecord staff)
    {
        var zero = new StaffSummaryKpis(0, 0m, 0m, 0m, 0m);
        if (staff.StaffID <= 0) return zero;
        try
        {
            var items = new List<(decimal Total, bool IsPayroll, string Status, string Review, bool Settled)>();
            if (ServerEnvironment.IsOnline)
            {
                var db = new PostgreSqlService();
                bool hasSettled = db.ExecuteScalar<bool>(
                    "SELECT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = current_schema() AND table_name = 'claims_master' AND column_name = 'settled_payroll_run_id')");
                string settledSql = hasSettled ? "settled_payroll_run_id" : "NULL::bigint AS settled_payroll_run_id";
                var rows = db.Query<dynamic>(
                    $@"SELECT COALESCE(amount, 0) + COALESCE(tax_amount, 0) AS total_amount,
                              COALESCE(flow_type, '') AS flow_type, COALESCE(status, '') AS status,
                              COALESCE(review_status, '') AS review_status, {settledSql}
                       FROM claims_master
                       WHERE staff_id = @StaffId AND direction = 'Out'
                         AND status <> 'Rejected' AND COALESCE(review_status, '') <> 'Rejected'
                         AND COALESCE(flow_type, '') <> 'Statutory Payout';",
                    new { StaffId = staff.StaffID });
                foreach (var r in rows)
                    items.Add((Convert.ToDecimal((object?)r.total_amount ?? 0m),
                        string.Equals((string)r.flow_type, ClaimFlowTypes.PayrollPayout, StringComparison.OrdinalIgnoreCase),
                        (string)r.status, (string)r.review_status, (object?)r.settled_payroll_run_id != null));
            }
            else
            {
                foreach (var c in (OfflineSnapshot.Load<List<ClaimRecord>>() ?? new List<ClaimRecord>())
                    .Where(c => c.StaffId == staff.StaffID
                                && string.Equals(c.Direction, ClaimDirections.Out, StringComparison.OrdinalIgnoreCase)
                                && c.Status != ClaimStatus.Rejected && c.ReviewStatus != ReviewStatus.Rejected
                                && !string.Equals(c.FlowType, ClaimFlowTypes.StatutoryPayout, StringComparison.OrdinalIgnoreCase)))
                    items.Add((c.Amount + c.TaxAmount,
                        string.Equals(c.FlowType, ClaimFlowTypes.PayrollPayout, StringComparison.OrdinalIgnoreCase),
                        c.Status.ToString(), c.ReviewStatus.ToString(), c.SettledPayrollRunId is > 0));
            }

            int count = 0; decimal claimed = 0m, pending = 0m, owed = 0m, paid = 0m;
            foreach (var (total, isPayroll, status, review, settled) in items)
            {
                bool inPayroll = status.Equals("In_Payroll", StringComparison.OrdinalIgnoreCase);
                if (!isPayroll && inPayroll && settled) continue; // already folded into the Payroll Payout row
                bool isPaid = status.Equals("Paid", StringComparison.OrdinalIgnoreCase) || status.Equals("Settled", StringComparison.OrdinalIgnoreCase);
                count++; claimed += total;
                if (isPaid) paid += total;
                if (!isPayroll && status.Equals("Pending_Approval", StringComparison.OrdinalIgnoreCase)
                    && review.Equals("Pending_Review", StringComparison.OrdinalIgnoreCase)) pending += total;
                if (isPayroll ? !isPaid
                    : status.Equals("Unpaid", StringComparison.OrdinalIgnoreCase) || inPayroll
                      || (review.Equals("Approved", StringComparison.OrdinalIgnoreCase) && !isPaid)) owed += total;
            }
            return new StaffSummaryKpis(count, claimed, pending, owed, paid);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] Staff summary KPIs skipped: {ex.Message}");
            return zero;
        }
    }

    /// <summary>Sets Claim Made on attendance dates with claims and adds a "Claim" row per claim-only date; re-sorted newest first.</summary>
    private static List<StaffSummaryRow> MergeClaimRows(List<StaffSummaryRow> rows, IEnumerable<(DateOnly Date, string Project, decimal Total)> claims)
    {
        var byDate = claims.GroupBy(c => c.Date).ToDictionary(g => g.Key, g => (Total: g.Sum(x => x.Total),
            Projects: g.Select(x => x.Project).Where(p => p.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList()));
        if (byDate.Count == 0) return rows;
        var used = new HashSet<DateOnly>();
        foreach (var row in rows)
        {
            if (byDate.TryGetValue(row.Date, out var c) && used.Add(row.Date)) row.ClaimMade = c.Total;
        }
        foreach (var (date, c) in byDate)
        {
            if (used.Contains(date)) continue;
            rows.Add(new StaffSummaryRow { Date = date, Time = "Claim", Status = null, Projects = string.Join(", ", c.Projects), ClaimMade = c.Total });
        }
        return rows.OrderByDescending(r => r.Date).ToList();
    }

    /// <summary>Sets Request Made on dates with Telegram requests and adds a "Request" row per request-only date; re-sorted newest first. Never throws except connection errors.</summary>
    private static List<StaffSummaryRow> ApplyRequestsToSummaryRows(PostgreSqlService db, long staffId, List<StaffSummaryRow> rows)
    {
        try
        {
            var byDate = new Dictionary<DateOnly, (List<string> Items, List<string> Projects)>();
            foreach (var r in db.Query<dynamic>(
                @"SELECT (created_at AT TIME ZONE 'Asia/Singapore')::date AS req_date,
                         COALESCE(TRIM(project_id), '') AS project_id,
                         COALESCE(request_type, '') AS request_type, COALESCE(title, '') AS title,
                         quantity AS qty, COALESCE(uom, '') AS uom, COALESCE(status, '') AS status
                  FROM public.worker_requests
                  WHERE staff_id = @StaffId AND status <> 'cancelled'
                  ORDER BY created_at DESC;", new { StaffId = staffId }))
            {
                DateOnly d = ToDateOnly((object?)r.req_date);
                if (d == DateOnly.MinValue) continue;
                if (!byDate.TryGetValue(d, out var agg)) byDate[d] = agg = (new List<string>(), new List<string>());
                string proj = ((string?)r.project_id ?? string.Empty).Trim();
                string type = ((string?)r.request_type ?? string.Empty).Trim();
                string title = ((string?)r.title ?? string.Empty).Trim();
                string uom = ((string?)r.uom ?? string.Empty).Trim();
                string status = ((string?)r.status ?? string.Empty).Trim();
                string text = (proj.Length > 0 ? $"[{proj}] " : string.Empty)
                    + (type.Length > 0 && title.Length > 0 ? $"{type}: {title}" : type + title);
                if ((object?)r.qty != null)
                {
                    string qty = Convert.ToDecimal((object)r.qty, CultureInfo.InvariantCulture).ToString("0.##", CultureInfo.InvariantCulture);
                    text += $" x {qty}{(uom.Length > 0 ? " " + uom : string.Empty)}";
                }
                if (status.Length > 0) text += $" [{status}]";
                agg.Items.Add(text);
                if (proj.Length > 0 && !agg.Projects.Contains(proj, StringComparer.OrdinalIgnoreCase)) agg.Projects.Add(proj);
            }
            if (byDate.Count == 0) return rows;
            var used = new HashSet<DateOnly>();
            foreach (var row in rows)
                if (byDate.TryGetValue(row.Date, out var a) && used.Add(row.Date)) row.RequestMade = string.Join("; ", a.Items);
            foreach (var (date, a) in byDate)
            {
                if (used.Contains(date)) continue;
                rows.Add(new StaffSummaryRow { Date = date, Time = "Request", Status = null, Projects = string.Join(", ", a.Projects), RequestMade = string.Join("; ", a.Items) });
            }
            return rows.OrderByDescending(r => r.Date).ToList();
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[StaffManager] Staff summary requests skipped: {ex.Message}");
            return rows;
        }
    }

    // =========================================================================
    // STAFF SUMMARY: EMPLOYMENT SPELLS + DUAL-COMPANY / NO-SOURCE FLAGS
    // =========================================================================
    /// <summary>
    /// Appends one readable row per employment spell (Date = effective from, Time = "from -> to/Present",
    /// Projects = company + flags). Never throws: a missing table or query failure is skipped.
    /// </summary>
    private static void AppendEmploymentSpellRows(PostgreSqlService db, long staffId, List<StaffSummaryRow> rows)
    {
        try
        {
            if (!db.ExecuteScalar<bool>("SELECT to_regclass('staff_employment_history') IS NOT NULL")) return;
            bool hasNominee = db.ExecuteScalar<bool>(
                "SELECT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = current_schema() AND table_name = 'staff_employment_history' AND column_name = 'is_nominee_spell')");
            bool hasPayeeName = db.ExecuteScalar<bool>(
                "SELECT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = current_schema() AND table_name = 'staff_employment_history' AND column_name = 'payee_name_override')");
            string nomineeSel = hasNominee ? "COALESCE(h.is_nominee_spell, FALSE)" : "FALSE";
            string payeeSel = hasPayeeName ? "NULLIF(TRIM(h.payee_name_override), '')" : "NULL::text";
            var spells = db.Query<dynamic>(
                $@"SELECT h.company, h.effective_from, h.effective_to, h.source_file_id, COALESCE(h.review_status, '') AS review_status,
                         {nomineeSel} AS is_nominee_spell, {payeeSel} AS payee_name_override,
                         EXISTS (SELECT 1 FROM staff_employment_history o
                                  WHERE o.staff_id = h.staff_id AND o.employment_id <> h.employment_id AND o.company <> h.company
                                    AND o.effective_from <= COALESCE(h.effective_to, DATE '9999-12-31')
                                    AND h.effective_from <= COALESCE(o.effective_to, DATE '9999-12-31')) AS dual_overlap
                    FROM staff_employment_history h
                   WHERE h.staff_id = @StaffId
                   ORDER BY h.effective_from DESC;",
                new { StaffId = staffId }).ToList();

            foreach (var s in spells)
            {
                DateOnly from = ToDateOnly((object?)s.effective_from);
                DateOnly to = ToDateOnly((object?)s.effective_to);
                var flags = new List<string>();
                if ((bool)(s.dual_overlap ?? false))
                {
                    if ((bool)(s.is_nominee_spell ?? false))
                    {
                        string payee = ((string?)(s.payee_name_override ?? string.Empty))?.Trim() ?? string.Empty;
                        flags.Add(payee.Length > 0 ? $"DUAL-COMPANY (NOMINEE PAYEE: {payee})" : "DUAL-COMPANY (NOMINEE PAYEE)");
                    }
                    else flags.Add("DUAL-COMPANY OVERLAP");
                }
                string review = ((string?)(s.review_status ?? string.Empty)).Trim();
                if (s.source_file_id == null || review.StartsWith("Pending", StringComparison.OrdinalIgnoreCase)) flags.Add("No Source / Pending");
                rows.Add(new StaffSummaryRow
                {
                    Date = from,
                    Status = null,
                    Time = $"{from:yyyy-MM-dd} -> {(to == default ? "Present" : to.ToString("yyyy-MM-dd"))}",
                    Projects = $"Employment: {((string?)(s.company ?? string.Empty))?.Trim()}" + (flags.Count > 0 ? " | " + string.Join("; ", flags) : string.Empty)
                });
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] Employment history summary skipped: {ex.Message}");
        }
    }

    // =========================================================================
    // ALLOWANCE TYPES (AllowanceTypesTable <-> payroll_allowance_types) + STAFF ALLOWANCE SYNC
    // =========================================================================
    /// <summary>Active + inactive allowance catalog from PostgreSQL; empty when offline or the table is missing.</summary>
    public static List<AllowanceType> FetchAllowanceTypesFromDb()
    {
        var result = new List<AllowanceType>();
        if (!ServerEnvironment.IsOnline) return result;
        try
        {
            var db = new PostgreSqlService();
            if (!db.ExecuteScalar<bool>("SELECT to_regclass('payroll_allowance_types') IS NOT NULL")) return result;
            foreach (var r in db.Query<dynamic>(
                "SELECT allowance_type_id, allowance_name, pay_code, default_amount, is_recurring, is_active, remarks FROM payroll_allowance_types ORDER BY allowance_name;"))
            {
                result.Add(new AllowanceType
                {
                    AllowanceTypeID = Convert.ToInt64((object)r.allowance_type_id),
                    AllowanceName = ((string?)(r.allowance_name ?? string.Empty)) ?? string.Empty,
                    PayCode = ((string?)(r.pay_code ?? string.Empty)) ?? string.Empty,
                    DefaultAmount = r.default_amount != null ? Convert.ToDecimal((object)r.default_amount) : 0m,
                    IsRecurring = r.is_recurring != null && (bool)r.is_recurring,
                    IsActive = r.is_active != null && (bool)r.is_active,
                    Remarks = ((string?)(r.remarks ?? string.Empty)) ?? string.Empty
                });
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] Allowance types fetch skipped: {ex.Message}");
        }
        return result;
    }

    /// <summary>Idempotent upsert by allowance_name; no-op when offline, empty, or the table is missing.</summary>
    public static void SaveAllowanceTypesToDb(List<AllowanceType> types)
    {
        if (types == null || types.Count == 0 || !ServerEnvironment.IsOnline) return;
        var db = new PostgreSqlService();
        if (!db.ExecuteScalar<bool>("SELECT to_regclass('payroll_allowance_types') IS NOT NULL")) return;
        db.ExecuteInTransaction((conn, trans) =>
        {
            foreach (var t in types.Where(t => !string.IsNullOrWhiteSpace(t.AllowanceName)))
            {
                Dapper.SqlMapper.Execute(conn,
                    @"INSERT INTO payroll_allowance_types (allowance_name, pay_code, default_amount, is_recurring, is_active, remarks)
                      VALUES (@Name, @PayCode, @Amount, @Recurring, @Active, @Remarks)
                      ON CONFLICT (allowance_name) DO UPDATE SET pay_code = EXCLUDED.pay_code, default_amount = EXCLUDED.default_amount,
                          is_recurring = EXCLUDED.is_recurring, is_active = EXCLUDED.is_active, remarks = EXCLUDED.remarks, updated_at = CURRENT_TIMESTAMP;",
                    new
                    {
                        Name = t.AllowanceName.Trim(),
                        PayCode = string.IsNullOrWhiteSpace(t.PayCode) ? "ALLOW" : t.PayCode.Trim().ToUpperInvariant(),
                        Amount = t.DefaultAmount,
                        Recurring = t.IsRecurring,
                        Active = t.IsActive,
                        Remarks = t.Remarks ?? string.Empty
                    }, trans);
            }
        });
    }

    /// <summary>
    /// Mirrors each staff's multi-select "Allowance Types" cell into recurring payroll_adjustments rows: missing ones are
    /// inserted as Pending / No Source; deselected Pending No-Source rows are soft-rejected. Approved or file-backed rows are never touched.
    /// </summary>
    public static void SyncStaffAllowanceAdjustmentsFromSheet(List<StaffRecord> staffRecords)
    {
        if (staffRecords == null || staffRecords.Count == 0 || !ServerEnvironment.IsOnline) return;
        var db = new PostgreSqlService();
        if (!db.ExecuteScalar<bool>("SELECT to_regclass('payroll_allowance_types') IS NOT NULL AND to_regclass('payroll_adjustments') IS NOT NULL")) return;
        const string reason = "No Source (AllStaffsTable multi-select)";
        db.ExecuteInTransaction((conn, trans) =>
        {
            foreach (var staff in staffRecords.Where(s => s.StaffID > 0))
            {
                var names = (staff.StaffDetails?.AllowanceTypes ?? string.Empty)
                    .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                    .Select(n => n.ToLowerInvariant()).Distinct().ToArray();
                var p = new { StaffId = staff.StaffID, Names = names, Reason = reason };

                // Soft-deactivate deselected Pending / No Source rows created by this sheet flow.
                Dapper.SqlMapper.Execute(conn,
                    @"UPDATE payroll_adjustments a SET review_status = 'Rejected', review_reason = 'Deselected in AllStaffsTable', updated_at = CURRENT_TIMESTAMP
                       WHERE a.staff_id = @StaffId AND a.is_recurring = TRUE AND a.allowance_type_id IS NOT NULL
                         AND a.source_file_id IS NULL AND a.review_status = 'Pending' AND a.review_reason = @Reason
                         AND NOT EXISTS (SELECT 1 FROM payroll_allowance_types t
                                          WHERE t.allowance_type_id = a.allowance_type_id AND lower(t.allowance_name) = ANY(@Names));", p, trans);

                if (names.Length == 0) continue;
                Dapper.SqlMapper.Execute(conn,
                    @"INSERT INTO payroll_adjustments
                          (staff_id, employment_id, company, pay_code, description, units, rate, amount, is_recurring, effective_from,
                           source_file_id, review_status, review_reason, allowance_type_id, created_by)
                      SELECT @StaffId, h.employment_id, h.company, t.pay_code, t.allowance_name, 1, t.default_amount, t.default_amount, TRUE,
                             COALESCE(h.effective_from, DATE '2025-01-01'), NULL, 'Pending', @Reason, t.allowance_type_id, 'AllStaffsTable'
                        FROM payroll_allowance_types t
                        CROSS JOIN LATERAL (SELECT employment_id, company, effective_from FROM staff_employment_history
                                             WHERE staff_id = @StaffId AND (effective_to IS NULL OR effective_to >= CURRENT_DATE)
                                             ORDER BY effective_from DESC LIMIT 1) h
                       WHERE t.is_active = TRUE AND lower(t.allowance_name) = ANY(@Names)
                         AND NOT EXISTS (SELECT 1 FROM payroll_adjustments x
                                          WHERE x.staff_id = @StaffId AND x.allowance_type_id = t.allowance_type_id AND x.is_recurring = TRUE
                                            AND x.review_status <> 'Rejected' AND (x.effective_to IS NULL OR x.effective_to >= CURRENT_DATE));", p, trans);
            }
        });
    }

    /// <summary>Resolves the salary effective on each row's date: hourly Salary Rate and Flatten Hours x rate.</summary>
    private static List<StaffSummaryRow> ApplySalaryRates(StaffRecord staff, List<StaffSummaryRow> rows)
    {
        if (!AuthContext.CanViewSensitive(ManagerKeys.Staff)) return rows;
        foreach (var row in rows)
        {
            var salary = staff.GetEffectiveSalary(row.Date);
            decimal hourly = salary?.GetHourlyRateExact() ?? 0m;
            row.SalaryRate = salary != null ? decimal.Round(hourly, 2) : null;
            row.TotalSalary = salary != null ? decimal.Round(row.FlattenHours * hourly, 2) : null;
        }
        return rows;
    }
}
