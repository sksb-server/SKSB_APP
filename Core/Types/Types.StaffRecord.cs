namespace SKSB_App.Core.Types;

using System.Text.Json.Serialization;
using SKSB_App.Core.Types.Attributes;

// =========================================================================
// 1. STAFF DOMAIN ENUMS (Generates Lookups Named Ranges)
// =========================================================================

public enum Department
{
    Office,
    Worker,
    Admin,
    None
}

public enum ContractStatus
{
    Active,
    Suspended,
    Resigned,
    Terminated,
    On_Leave,
    None
}

public enum VehicleLicenseClass
{
    None,
    B2,
    B,
    D,
    DA,
    E,
    E1,
    E2,
    GDL_D,
    GDL_E,
    GDL_E_Full,
    GDL,
    PSV,
    Forklift,
    H,
    I
}

public enum VehicleLicenseStatus
{
    Valid,
    Invalid,
    Suspended
}

public enum SkillLicenseStatus
{
    Valid,
    Invalid,
    Suspended
}

public enum WorkPermitStatus
{
    Valid,
    Invalid,
    Suspended
}

public enum SalaryBasis
{
    Monthly,
    Daily,
    None
}

public enum StaffLeaveStatus
{
    Pending_Claims,
    Unapproved,
    Approved,
    Rejected
}

/// <summary>
/// Staff child rows that carry a File Vault link (<c>source_file_id</c> -> <c>staff_files</c>). The link is server-owned
/// ([JsonIgnore]); only the read-only 'Source File' label is written to the sheet.
/// </summary>
public interface IStaffSourceFileRow
{
    string SourceFileDisplay { get; set; }
    long? SourceFileId { get; set; }
    string SourceFileName { get; set; }
}

// =========================================================================
// 2. ROOT STAFF RECORD & MASTER TABLE ("AllStaffsTable")
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Staff ID", ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("AllStaffsTable")]
public record StaffRecord : IReviewableRow
{
    /// <summary>Unified review state (<c>review_status</c>); defaults to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;
    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [DataList("StaffIDList")]
    [ExcelColumn("Staff ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    [ColumnRule(IsRequired = true, IsReadOnly = true)]
    public long StaffID { get; set; } = 0;

    [DataDetail]
    public StaffDetails StaffDetails { get; set; } = new();

    // Child Collections
    public List<VehicleLicense> VehicleLicenses { get; set; } = new();
    public List<SkillLicense> SkillLicenses { get; set; } = new();
    public List<WorkPermit> WorkPermits { get; set; } = new();
    public List<StaffSalary> Salaries { get; set; } = new();
    public List<StaffLeave> Leaves { get; set; } = new();

    /// <summary>staff_master.updated_at as last read from the server (optimistic concurrency token; never in Excel/JSON).</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }

    /// <summary>
    /// Salary effective on <paramref name="asOf"/>: the latest positive-rate row on/before that date; when every row
    /// starts after it, the earliest positive-rate row (so early attendance still resolves a rate).
    /// </summary>
    public StaffSalary? GetEffectiveSalary(DateOnly asOf)
    {
        if (Salaries == null || Salaries.Count == 0) return null;
        var positive = Salaries.Where(s => s != null && s.SalaryRate > 0m).ToList();
        if (positive.Count == 0) return null;

        static StaffSalary Pick(IEnumerable<StaffSalary> rows, DateOnly asOf) =>
            rows.Where(s => s.EffectiveDate <= asOf)
                .OrderByDescending(s => s.EffectiveDate)
                .ThenByDescending(s => s.SalaryID)
                .FirstOrDefault()
            ?? rows.OrderBy(s => s.EffectiveDate)
                .ThenBy(s => s.SalaryID)
                .First();

        // Only non-null EmploymentID rows define concurrent employments. Null rows are never summed as a
        // separate employment (they are legacy/unassigned); with a single non-null group, Pick over all rows
        // so older null rows still apply and are not double-counted against the newer non-null row.
        var nonNullGroups = positive.Where(s => s.EmploymentID.HasValue)
            .GroupBy(s => s.EmploymentID!.Value)
            .ToList();
        if (nonNullGroups.Count <= 1) return Pick(positive, asOf);

        var picked = nonNullGroups.Select(g => Pick(g, asOf)).ToList();
        if (picked.Any(p => p.EffectiveDate <= asOf))
            picked = picked.Where(p => p.EffectiveDate <= asOf).ToList();

        var primary = picked
            .OrderByDescending(p => p.EffectiveDate)
            .ThenByDescending(p => p.SalaryID)
            .First();
        if (picked.Count == 1 || picked.Select(p => p.SalaryBasis).Distinct().Count() > 1)
            return Pick(positive, asOf);

        return primary with { SalaryRate = picked.Sum(p => p.SalaryRate) };
    }

    /// <summary>Re-chains "Salary Before" and copies today's effective salary into the read-only "Current Salary" column.</summary>
    public void RefreshCurrentSalary() => RecomputeSalaryChain();

    /// <summary>
    /// Walks <see cref="Salaries"/> chronologically and derives each positive-rate row's <see cref="StaffSalary.SalaryBefore"/>
    /// / <see cref="StaffSalary.SalaryBeforeBasis"/> from the preceding positive-rate row (zero-rate rows are skipped and
    /// cleared), then refreshes <see cref="StaffDetails.CurrentSalary"/> / <see cref="StaffDetails.CurrentSalaryBasis"/>.
    /// </summary>
    public void RecomputeSalaryChain()
    {
        StaffDetails ??= new StaffDetails();
        if (Salaries != null && Salaries.Count > 0)
        {
            var previousByEmployment = new Dictionary<long, StaffSalary>();
            foreach (var s in Salaries.Where(s => s != null)
                         .OrderBy(s => s.EffectiveDate)
                         .ThenBy(s => s.SalaryID > 0 ? s.SalaryID : long.MaxValue))
            {
                if (s.SalaryRate <= 0m)
                {
                    s.SalaryBefore = null;
                    s.SalaryBeforeBasis = SalaryBasis.None;
                    continue;
                }
                var key = s.EmploymentID ?? 0L;
                previousByEmployment.TryGetValue(key, out var previous);
                s.SalaryBefore = previous?.SalaryRate;
                s.SalaryBeforeBasis = previous?.SalaryBasis ?? SalaryBasis.None;
                previousByEmployment[key] = s;
            }
        }

        var salary = GetEffectiveSalary(DateOnly.FromDateTime(DateTime.Today));
        StaffDetails.CurrentSalary = salary?.SalaryRate;
        StaffDetails.CurrentSalaryBasis = salary?.SalaryBasis ?? SalaryBasis.None;
    }

    /// <summary>
    /// Re-derives the display-only <see cref="StaffSalary.SalaryBeforeBasis"/> (not an Excel column and not in JSON)
    /// from the chronologically preceding row, so rows extracted from the sheet / offline snapshot keep it.
    /// </summary>
    public void ResolveSalaryBeforeBases()
    {
        if (Salaries == null || Salaries.Count == 0) return;
        var previousByEmployment = new Dictionary<long, StaffSalary>();
        foreach (var s in Salaries.Where(s => s != null).OrderBy(s => s.EffectiveDate).ThenBy(s => s.SalaryID))
        {
            var key = s.EmploymentID ?? 0L;
            previousByEmployment.TryGetValue(key, out var previous);
            if (!s.SalaryBefore.HasValue) s.SalaryBeforeBasis = SalaryBasis.None;
            else if (s.SalaryBeforeBasis == SalaryBasis.None) s.SalaryBeforeBasis = previous?.SalaryBasis ?? s.SalaryBasis;
            previousByEmployment[key] = s;
        }
    }
}

public record StaffDetails
{
    [DataList("StaffNameList")]
    [ExcelColumn("Staff Name", isRequired: true)]
    [ColumnRule(IsRequired = true, Transform = TransformKind.Trim)]
    public string StaffName { get; set; } = string.Empty;

    [DataList("StaffShortNameList")]
    [ExcelColumn("Short Name")]
    [ColumnRule(IsRequired = false, IsWarningOnly = true, Transform = TransformKind.ShortNameFirstLast)]
    public string StaffShortName
    {
        get
        {
            if (!string.IsNullOrWhiteSpace(_staffShortName)) return _staffShortName;

            if (string.IsNullOrWhiteSpace(StaffName)) return string.Empty;

            return SKSB_App.Core.RuntimeUI.RuleEngine.RuleEvaluator.ApplyTextTransform(StaffName, TransformKind.ShortNameFirstLast);
        }
        set => _staffShortName = value;
    }
    private string _staffShortName = string.Empty;

    /// <summary>Manually-entered display nickname (never overwritten by payroll resync).</summary>
    [ExcelColumn("Nickname")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string Nickname { get; set; } = string.Empty;

    /// <summary>Display name preference: Nickname -> Short Name -> Staff Name.</summary>
    [JsonIgnore]
    public string PreferredShortName =>
        !string.IsNullOrWhiteSpace(Nickname) ? Nickname.Trim()
        : !string.IsNullOrWhiteSpace(StaffShortName) ? StaffShortName.Trim()
        : StaffName;

    [ExcelColumn("Department", isRequired: true)]
    [ColumnRule("DepartmentList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Worker")]
    public string Department { get; set; } = "Worker";

    /// <summary>Registered employer company (seeded from SQL Payroll; editable in Staff Manager).</summary>
    [ExcelColumn("Company")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string Company { get; set; } = string.Empty;

    /// <summary>Optional multi-select (comma-separated <see cref="AllowanceType.AllowanceName"/>); templates without the column still bind.</summary>
    [ExcelColumn("Allowance Types")]
    [ColumnRule("AllowanceTypeList", IsRequired = false, IsWarningOnly = true, IsMultiSelect = true, TableName = "AllStaffsTable")]
    public string AllowanceTypes { get; set; } = string.Empty;

    // Restored as long for backward compatibility with legacy importer/database mapping
    [ExcelColumn("IC Number")]
    [ColumnRule(IsRequired = false)]
    public long NRIC { get; set; } = 0;

    [ExcelColumn("Passport Number")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string Passport { get; set; } = string.Empty;

    [ExcelColumn("Phone Number")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    [ColumnFormat(ColumnFormatKind.Text)]
    public string Phone { get; set; } = string.Empty;

    [ExcelColumn("Job Title")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string JobTitle { get; set; } = string.Empty;

    [ExcelColumn("Nationality")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string Nationality { get; set; } = string.Empty;

    [ExcelColumn("Passport Expiry Date")]
    [ColumnRule(IsRequired = false)]
    public DateOnly? PassportExpiryDate { get; set; } = null;

    [ExcelColumn("Bank Name")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string BankName { get; set; } = string.Empty;

    [ExcelColumn("Bank Account")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    [ColumnFormat(ColumnFormatKind.Text)]
    public string BankAccount { get; set; } = string.Empty;

    [ExcelColumn("EPF No")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    [ColumnFormat(ColumnFormatKind.Text)]
    public string EpfNo { get; set; } = string.Empty;

    [ExcelColumn("SOCSO No")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    [ColumnFormat(ColumnFormatKind.Text)]
    public string SocsoNo { get; set; } = string.Empty;

    [ExcelColumn("Tax No")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    [ColumnFormat(ColumnFormatKind.Text)]
    public string TaxNo { get; set; } = string.Empty;

    /// <summary>Annual leave days per year.</summary>
    [ExcelColumn("AL Entitlement")]
    [ColumnRule(IsRequired = false)]
    [ColumnFormat(ColumnFormatKind.Decimal)]
    public decimal? AnnualLeaveEntitlement { get; set; } = null;

    /// <summary>Medical leave days per year.</summary>
    [ExcelColumn("MC Entitlement")]
    [ColumnRule(IsRequired = false)]
    [ColumnFormat(ColumnFormatKind.Decimal)]
    public decimal? MedicalLeaveEntitlement { get; set; } = null;

    /// <summary>
    /// Copies the Staff Manager-owned HR / Admin fields (not present in SQL Payroll) from <paramref name="source"/>, so a
    /// payroll resync that rebuilds the profile never blanks them.
    /// </summary>
    public void CopyHrFieldsFrom(StaffDetails? source)
    {
        if (source == null) return;
        JobTitle = source.JobTitle;
        Nickname = source.Nickname;
        Nationality = source.Nationality;
        PassportExpiryDate = source.PassportExpiryDate;
        BankName = source.BankName;
        BankAccount = source.BankAccount;
        EpfNo = source.EpfNo;
        SocsoNo = source.SocsoNo;
        TaxNo = source.TaxNo;
        AnnualLeaveEntitlement = source.AnnualLeaveEntitlement;
        MedicalLeaveEntitlement = source.MedicalLeaveEntitlement;
    }

    [ExcelColumn("Join Date", isRequired: true)]
    [ColumnRule(IsRequired = true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly JoinDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Resign Date")]
    [ColumnRule(IsRequired = false)]
    [ColumnDateGreaterThan("Join Date", AllowEqual = true)]
    public DateOnly? ResignDate { get; set; } = null;

    [ExcelColumn("Contract Status", isRequired: true)]
    [ColumnRule("ContractStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Active")]
    [ColumnStateGuard(1, StateConditionKind.ColumnNotEmpty, "Resigned", "Active", "Resign Date")]
    public ContractStatus ContractStatus
    {
        get => GetContractStatusOn(DateOnly.FromDateTime(DateTime.Today));
        set => _contractStatus = value;
    }
    private ContractStatus _contractStatus = ContractStatus.Active;

    public ContractStatus GetContractStatusOn(DateOnly targetDate)
    {
        if (ResignDate.HasValue && targetDate >= ResignDate.Value)
            return ContractStatus.Resigned;

        if (targetDate < JoinDate)
            return ContractStatus.Resigned;

        if (_contractStatus == ContractStatus.Suspended)
            return ContractStatus.Suspended;

        return ContractStatus.Active;
    }

    /// <summary>Today's effective salary (read-only; resolved from <see cref="StaffRecord.Salaries"/>).</summary>
    [ExcelColumn("Current Salary")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.WageDynamic)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Latest StaffSalary row", AllowManualOverride = false)]
    public decimal? CurrentSalary { get; set; } = null;

    /// <summary>Basis of <see cref="CurrentSalary"/>; drives the per-row "/mth" vs "/day" number format.</summary>
    [JsonIgnore]
    public SalaryBasis CurrentSalaryBasis { get; set; } = SalaryBasis.None;

    /// <summary>Read-only here: users are created in Office Manager.</summary>
    [ExcelColumn("App Username")]
    [ColumnRule(IsRequired = false, IsReadOnly = true, Transform = TransformKind.Trim)]
    [ColumnExternalSource(ExternalSystems.SksbAuth, "Auth users: app username")]
    public string AppUsername { get; set; } = string.Empty;

    /// <summary>Staff email address (editable in Staff Manager and My Profile; synced with app.users.email when linked).</summary>
    [ExcelColumn("Email")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string Email { get; set; } = string.Empty;

    /// <summary>Admin-managed in Office Manager; display-only in Staff Manager (never written back by Staff Manager saves).</summary>
    [ExcelColumn("Fallback Access")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnExternalSource(ExternalSystems.SksbAuth, "Auth users: fallback managers")]
    public string FallbackAccess { get; set; } = string.Empty;
}

// =========================================================================
// 2b. STAFF SALARY HISTORY ("StaffSalaryTable"; editable write sheet backed by Salary_Increment Source Files)
// =========================================================================

[TablePolicy(HistoryGuard = true, PrimaryKeyHeader = "Salary ID", RequiredFileHeader = "Source", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("StaffSalaryTable")]
public record StaffSalary : IStaffSourceFileRow, IReviewableRow
{
    /// <summary>Unified review state (<c>review_status</c>); existing rows default to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [ExcelColumn("Date", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    [ColumnRule(IsRequired = true)]
    public DateOnly EffectiveDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Salary ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public long SalaryID { get; set; } = 0;

    [ExcelColumn("Staff ID", isRequired: true)]
    [ColumnRule("AllStaffsTable[Staff ID]", IsRequired = true)]
    [ColumnSync("Staff Name", "AllStaffsTable[Staff ID]", "AllStaffsTable[Staff Name]")]
    public long StaffID { get; set; } = 0;

    [ExcelColumn("Staff Name")]
    [JsonIgnore]
    [ColumnRule("AllStaffsTable[Staff Name]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff ID", "AllStaffsTable[Staff Name]", "AllStaffsTable[Staff ID]")]
    public string StaffName { get; set; } = string.Empty;

    /// <summary>Salary in force immediately before this revision (null for the initial row).</summary>
    [ExcelColumn("Salary Before")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.WageDynamic)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Previous StaffSalary row for the same staff", AllowManualOverride = false)]
    public decimal? SalaryBefore { get; set; } = null;

    /// <summary>Basis of <see cref="SalaryBefore"/>; drives its per-row "/mth" vs "/day" number format.</summary>
    [JsonIgnore]
    public SalaryBasis SalaryBeforeBasis { get; set; } = SalaryBasis.None;

    [ExcelColumn("New Salary Basis", isRequired: true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Monthly")]
    [ColumnRule("SalaryBasisList", IsRequired = true)]
    public SalaryBasis SalaryBasis { get; set; } = SalaryBasis.Monthly;

    [ExcelColumn("Salary Rate", isRequired: true)]
    [ColumnRule(IsRequired = true, AllowNonNegativeZero = false)]
    [ColumnFormat(ColumnFormatKind.WageDynamic)]
    public decimal SalaryRate { get; set; } = 0m;

    /// <summary>Display-only hourly rate: daily / 8, or monthly / 26 / 8 (rounded to sen).</summary>
    [ExcelColumn("Hourly Rate")]
    [JsonIgnore]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.CurrencyPerHour)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Salary Rate converted by Salary Basis", AllowManualOverride = false)]
    public decimal? HourlyRate
    {
        get => SalaryRate <= 0m
            ? null
            : (SalaryBasis == SalaryBasis.Daily
                ? decimal.Round(SalaryRate / 8m, 2, MidpointRounding.AwayFromZero)
                : decimal.Round(SalaryRate / 26m / 8m, 2, MidpointRounding.AwayFromZero));
        set { /* computed: the setter only lets the sheet mapper bind the column on extraction */ }
    }

    [ExcelColumn("Remarks")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string Remarks { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Source")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SourceFileDisplay { get; set; } = string.Empty;

    [JsonIgnore]
    public long? SourceFileId { get; set; }

    [JsonIgnore]
    public string SourceFileName { get; set; } = string.Empty;

    /// <summary>staff_salaries.updated_at as last read from the server (optimistic concurrency token).</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }

    /// <summary>staff_employment_history.employment_id backing this revision (null for single/legacy rows; never in Excel/JSON).</summary>
    [JsonIgnore]
    public long? EmploymentID { get; set; }

    /// <summary>Unrounded hourly rate used for salary calculations.</summary>
    public decimal GetHourlyRateExact() =>
        SalaryRate <= 0m ? 0m : (SalaryBasis == SalaryBasis.Daily ? SalaryRate / 8m : SalaryRate / 26m / 8m);
}

// =========================================================================
// 2c. STAFF LEAVES ("StaffLeavesTable"; editable input sheet + SQL Payroll LV_APP mirror rows)
// =========================================================================

[TablePolicy(IsAdditive = true, PrimaryKeyHeader = "Leave ID", RequiredFileHeader = "Source", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("StaffLeavesTable")]
public record StaffLeave : IStaffSourceFileRow, IReviewableRow
{
    /// <summary>Manual <c>staff_leaves.leave_id</c> values start here so they never collide with SQL Payroll DOCKEYs.</summary>
    public const long ManualLeaveIdFloor = 1_000_000_000_000_000L;

    [ExcelColumn("Date From", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    [ColumnRule(IsRequired = true)]
    public DateOnly LeaveDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    /// <summary>Optional inclusive end date for long leaves; null/blank = single day (<see cref="LeaveDate"/>).</summary>
    [ExcelColumn("Date To", isRequired: false)]
    [ColumnDefault(DefaultKind.Today)]
    [ColumnRule(IsRequired = false)]
    public DateOnly? LeaveEndDate { get; set; }

    [JsonIgnore]
    public DateOnly EffectiveEndDate => LeaveEndDate.HasValue && LeaveEndDate.Value >= LeaveDate ? LeaveEndDate.Value : LeaveDate;

    /// <summary>
    /// <c>COALESCE(payroll_dockey, leave_id)</c>: SQL Payroll <c>LV_APP.DOCKEY</c> for mirrored rows, the server
    /// <c>leave_id</c> (&gt;= <see cref="ManualLeaveIdFloor"/>) for rows entered in Staff Manager.
    /// </summary>
    [ExcelColumn("Leave ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    [ColumnRule(IsRequired = true, IsReadOnly = true)]
    public long LeaveID { get; set; }

    /// <summary>Set when this row mirrors SQL Payroll <c>LV_APP</c> (= <see cref="LeaveID"/>); null for manual rows.</summary>
    public long? PayrollDocKey { get; set; }

    [ExcelColumn("Staff ID", isRequired: true)]
    [ColumnRule("AllStaffsTable[Staff ID]", IsRequired = true)]
    [ColumnSync("Staff Name", "AllStaffsTable[Staff ID]", "AllStaffsTable[Staff Name]")]
    public long StaffID { get; set; }

    [ExcelColumn("Staff Name")]
    [JsonIgnore]
    [ColumnRule("AllStaffsTable[Staff Name]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff ID", "AllStaffsTable[Staff Name]", "AllStaffsTable[Staff ID]")]
    public string StaffName { get; set; } = string.Empty;

    /// <summary><see cref="AttendanceStatus"/> name (e.g. <c>Annual_Leave</c>); mirrored rows are mapped from the raw LV_APP.LEAVETYPE.</summary>
    [ExcelColumn("Leave Type", isRequired: true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Annual_Leave")]
    [ColumnRule("LeaveTypeList", IsRequired = true)]
    public string LeaveType { get; set; } = "Annual_Leave";

    [ExcelColumn("Days", isRequired: true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "1")]
    [ColumnRule(IsRequired = true, AllowNonNegativeZero = false)]
    [ColumnFormat(ColumnFormatKind.Decimal)]
    public decimal LeaveDay { get; set; } = 1.0m;

    [ExcelColumn("Description")]
    [ColumnRule(IsRequired = false)]
    public string Description { get; set; } = string.Empty;

    /// <summary>Approval state; only <see cref="StaffLeaveStatus.Approved"/> leaves affect Schedules, Payroll and Office fallback.</summary>
    [ExcelColumn("Status")]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Unapproved")]
    [ColumnRule("StaffLeaveStatusList", IsRequired = true)]
    public StaffLeaveStatus Status { get; set; } = StaffLeaveStatus.Unapproved;

    /// <summary>Unified review state; kept in sync with <see cref="Status"/> (Approved / Rejected / otherwise Pending_Review).</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Pending_Review;

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    /// <summary>Legacy compat: true only when <see cref="ReviewStatus"/> is Approved.</summary>
    [JsonIgnore]
    public bool IsApproved
    {
        get => ReviewStatus == ReviewStatus.Approved;
        set => ReviewStatus = value ? ReviewStatus.Approved : (ReviewStatus == ReviewStatus.Rejected ? ReviewStatus.Rejected : ReviewStatus.Pending_Review);
    }

    [ExcelColumn("Approved By")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Set by leave approval workflow (Status = Approved)", AllowManualOverride = false)]
    public string ApprovedBy { get; set; } = string.Empty;

    [ExcelColumn("Approved Date")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Set by leave approval workflow (Status = Approved)", AllowManualOverride = false)]
    public DateOnly? ApprovedDate { get; set; } = null;

    /// <summary>Annual / Unpaid leaves never require a Source File (Medical / Hospitalization require <c>Leave_MC</c>).</summary>
    public static bool IsFileExemptLeaveType(string? leaveType)
    {
        string t = (leaveType ?? string.Empty).Trim();
        return t.Equals("Annual_Leave", StringComparison.OrdinalIgnoreCase)
               || t.Equals("Unpaid_Leave", StringComparison.OrdinalIgnoreCase)
               || t.Equals("AL", StringComparison.OrdinalIgnoreCase)
               || t.Equals("UL", StringComparison.OrdinalIgnoreCase);
    }

    [JsonIgnore]
    [ExcelColumn("Source")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SourceFileDisplay { get; set; } = string.Empty;

    [JsonIgnore]
    public long? SourceFileId { get; set; }

    [JsonIgnore]
    public string SourceFileName { get; set; } = string.Empty;

    /// <summary>staff_leaves.updated_at as last read from the server.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

/// <summary>Shared staff-license columns: owning Staff ID / Name (two-way lookup), renew / expiry dates, cost and source file.</summary>
public abstract record StaffLicenseBase : IStaffSourceFileRow, IReviewableRow
{
    /// <summary>Unified review state (<c>review_status</c>); existing rows default to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [ExcelColumn("Staff ID", isRequired: true)]
    [ColumnRule("AllStaffsTable[Staff ID]", IsRequired = true)]
    [ColumnSync("Staff Name", "AllStaffsTable[Staff ID]", "AllStaffsTable[Staff Name]")]
    public long StaffID { get; set; } = 0;

    [ExcelColumn("Staff Name")]
    [ColumnRule("AllStaffsTable[Staff Name]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff ID", "AllStaffsTable[Staff Name]", "AllStaffsTable[Staff ID]")]
    public string StaffName { get; set; } = string.Empty;

    [ExcelColumn("Renew Date", isRequired: true)]
    [ColumnRule(IsRequired = true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly RenewDate
    {
        get => _renewDate;
        set => _renewDate = value;
    }
    private DateOnly _renewDate = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Expiry Date", isRequired: true)]
    [ColumnRule(IsRequired = true)]
    [ColumnDefault(DefaultKind.DateOffsetDays, referenceHeader: "Renew Date", offset: 365)]
    [ColumnDateGreaterThan("Renew Date")]
    public DateOnly ExpiryDate
    {
        get => _expiryDate ?? _renewDate.AddYears(1);
        set => _expiryDate = value;
    }
    private DateOnly? _expiryDate;

    [ExcelColumn("Cost")]
    public decimal Cost { get; set; } = 0.00m;

    [JsonIgnore]
    [ExcelColumn("Source")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SourceFileDisplay { get; set; } = string.Empty;

    [JsonIgnore]
    public long? SourceFileId { get; set; }

    [JsonIgnore]
    public string SourceFileName { get; set; } = string.Empty;
}

// =========================================================================
// 3. VEHICLE LICENSES TABLE ("VehicleLicensesTable")
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Vehicle License ID", RequiredFileHeader = "Source", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("VehicleLicensesTable")]
public record VehicleLicense : StaffLicenseBase
{
    [ExcelColumn("Vehicle License ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long VehicleLicenseID { get; set; } = 0;

    /// <summary>staff_vehicle_licenses.updated_at as last read from the server (optimistic concurrency token).</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }

    [ExcelColumn("Vehicle License Class", isRequired: true)]
    [ColumnRule("VehicleLicenseClassList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "D")]
    public VehicleLicenseClass VehicleLicenseClass { get; set; } = VehicleLicenseClass.D;

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("VehicleLicenseStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Valid")]
    [ColumnStateGuard(1, StateConditionKind.DateExpired, "Invalid", "Valid", "Expiry Date")]
    public VehicleLicenseStatus VehicleLicenseStatus
    {
        get
        {
            if (_status == VehicleLicenseStatus.Suspended)
                return VehicleLicenseStatus.Suspended;

            return DateOnly.FromDateTime(DateTime.Today) > ExpiryDate
                ? VehicleLicenseStatus.Invalid
                : _status;
        }
        set => _status = value;
    }
    private VehicleLicenseStatus _status = VehicleLicenseStatus.Valid;
}

// =========================================================================
// 4. SKILL LICENSES & TYPES ("SkillLicensesTable", "SkillLicenseTypesTable")
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Skill License ID", RequiredFileHeader = "Source", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("SkillLicensesTable")]
public record SkillLicense : StaffLicenseBase
{
    [ExcelColumn("Skill License ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long SkillLicenseID { get; set; } = 0;

    /// <summary>staff_skill_licenses.updated_at as last read from the server (optimistic concurrency token).</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }

    [ExcelColumn("Skill License Type", isRequired: true)]
    [ColumnRule("SkillLicenseTypesTable[Skill License Types]", IsRequired = true)]
    public string SkillLicenseType { get; set; } = string.Empty;

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("SkillLicenseStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Valid")]
    [ColumnStateGuard(1, StateConditionKind.DateExpired, "Invalid", "Valid", "Expiry Date")]
    public SkillLicenseStatus SkillLicenseStatus
    {
        get
        {
            if (_status == SkillLicenseStatus.Suspended)
                return SkillLicenseStatus.Suspended;

            return DateOnly.FromDateTime(DateTime.Today) > ExpiryDate
                ? SkillLicenseStatus.Invalid
                : _status;
        }
        set => _status = value;
    }
    private SkillLicenseStatus _status = SkillLicenseStatus.Valid;
}

// =========================================================================
// 4b. WORK PERMITS ("WorkPermitsTable"; PLKS / foreign worker permits)
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Permit ID", RequiredFileHeader = "Source", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("WorkPermitsTable")]
public record WorkPermit : StaffLicenseBase
{
    [ExcelColumn("Permit ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long PermitID { get; set; } = 0;

    /// <summary>staff_work_permits.updated_at as last read from the server (optimistic concurrency token).</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }

    [ExcelColumn("Permit Number")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.Trim)]
    public string PermitNumber { get; set; } = string.Empty;

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("WorkPermitStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Valid")]
    [ColumnStateGuard(1, StateConditionKind.DateExpired, "Invalid", "Valid", "Expiry Date")]
    public WorkPermitStatus Status
    {
        get
        {
            if (_status == WorkPermitStatus.Suspended)
                return WorkPermitStatus.Suspended;

            return DateOnly.FromDateTime(DateTime.Today) > ExpiryDate
                ? WorkPermitStatus.Invalid
                : _status;
        }
        set => _status = value;
    }
    private WorkPermitStatus _status = WorkPermitStatus.Valid;

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;
}

[TablePolicy(PrimaryKeyHeader = "Skill License Type")]
[ExcelTable("SkillLicenseTypesTable")]
public record SkillLicenseType
{
    public long SkillLicenseTypeID { get; set; } = 0;

    [DataList("SkillLicenseTypeList")]
    [ExcelColumn("Skill License Type", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true)]
    public string SkillLicenseName { get; set; } = string.Empty;

    public string Description { get; set; } = string.Empty;

    [ExcelColumn("Display Icon")]
    [ColumnRule("DisplayIconList", IsRequired = false, IsWarningOnly = true)]
    public string DisplayIcon { get; set; } = string.Empty;
}

[TablePolicy(PrimaryKeyHeader = "Allowance Type")]
[ExcelTable("AllowanceTypesTable")]
public record AllowanceType
{
    public long AllowanceTypeID { get; set; } = 0;

    [DataList("AllowanceTypeList")]
    [ExcelColumn("Allowance Type", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true)]
    public string AllowanceName { get; set; } = string.Empty;

    [ExcelColumn("Pay Code")]
    [ColumnRule(IsRequired = false)]
    public string PayCode { get; set; } = "ALLOW";

    [ExcelColumn("Default Amount")]
    [ColumnRule(IsRequired = false)]
    public decimal DefaultAmount { get; set; }

    [ExcelColumn("Recurring")]
    public bool IsRecurring { get; set; } = true;

    [ExcelColumn("Active")]
    public bool IsActive { get; set; } = true;

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;
}

// =========================================================================
// 5. SKILL CATALOG (shared display icons + vehicle-license role skills)
// =========================================================================

/// <summary>
/// Shared skill/icon catalog: the emoji palette behind the <c>DisplayIconList</c> dropdown and the
/// built-in mapping from <see cref="VehicleLicenseClass"/> to a schedulable role skill.
/// </summary>
public static class SkillCatalog
{
    public const string GeneralWorker = "General Worker";
    public const string GeneralWorkerIcon = "🧰";

    public static readonly string[] DisplayIcons =
    {
        // Existing / core
        "🚗", "🚜", "🔧", "👷", "🧰", "🚚", "🚛", "🏗", "🏍", "🚐", "🚙", "⛏", "🛠",
        "⚡", "🔥", "🦺", "🚧", "🔨", "⚙", "🚰", "💧", "🚒", "🔗", "🛣", "📋",
        // Welding & metalwork
        "🧑‍🏭", "🥽", "🎇", "🔩", "🧲", "⛓",
        // Tools & hardware
        "🪛", "🪚", "🪜", "🪝", "🪣", "🔦", "🔌", "🔋", "📐", "📏",
        // Vehicles & traffic
        "🛻", "🚌", "⛽", "🚦", "🛑",
        // Safety & inspection
        "🧯", "🩹", "⚠", "🛡", "🔍", "✅", "🆔",
        // Site, utilities & materials
        "🧱", "🪨", "🪵", "🌲", "🌊", "📦", "🗑", "🏭", "📡",
        // Admin & general
        "📝", "📅", "🗺", "📞", "⭐"
    };

    public const string Driver = "Driver";
    public const string LorryDriver = "Lorry Driver";
    public const string ExcavatorOperator = "Excavator Operator";
    public const string ForkliftOperator = "Forklift Operator";
    public const string MotorcycleRider = "Motorcycle Rider";

    public static string? RoleSkillFor(VehicleLicenseClass licenseClass) => licenseClass switch
    {
        VehicleLicenseClass.D or VehicleLicenseClass.DA => Driver,
        VehicleLicenseClass.E or VehicleLicenseClass.E1 or VehicleLicenseClass.E2 or VehicleLicenseClass.GDL_D
            or VehicleLicenseClass.GDL_E or VehicleLicenseClass.GDL_E_Full or VehicleLicenseClass.GDL
            or VehicleLicenseClass.PSV => LorryDriver,
        VehicleLicenseClass.H or VehicleLicenseClass.I => ExcavatorOperator,
        VehicleLicenseClass.Forklift => ForkliftOperator,
        VehicleLicenseClass.B or VehicleLicenseClass.B2 => MotorcycleRider,
        _ => null
    };

    public static IReadOnlyDictionary<string, string> VehicleLicenseRoleIcons { get; } =
        new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            [Driver] = "🚗",
            [LorryDriver] = "🚚",
            [ExcavatorOperator] = "🚜",
            [ForkliftOperator] = "🏗",
            [MotorcycleRider] = "🏍"
        };

    public static IReadOnlyList<string> VehicleLicenseRoleSkills { get; } =
        new[] { Driver, LorryDriver, ExcavatorOperator, ForkliftOperator, MotorcycleRider };
}

// =========================================================================
// STAFF SUMMARY (read-only "StaffSummaryTable"; never saved)
// =========================================================================

[ColumnOrigin(DataOriginKind.Derived, Detail = "StaffManager summary mapper", AllowManualOverride = false)]
[TablePolicy(IsPersisted = false)]
[ExcelTable("StaffSummaryTable")]
public record StaffSummaryRow
{
    [ExcelColumn("Date")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly Date { get; set; }

    [ExcelColumn("Time")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Text)]
    public string Time { get; set; } = string.Empty;

    [ExcelColumn("Salary Rate")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.CurrencyPerHour)]
    public decimal? SalaryRate { get; set; }

    [ExcelColumn("Status")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public AttendanceStatus? Status { get; set; } = AttendanceStatus.Absence;

    [ExcelColumn("Projects")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string Projects { get; set; } = string.Empty;

    [ExcelColumn("Vehicle Driven")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string VehicleDriven { get; set; } = string.Empty;

    [ExcelColumn("Regular Shift")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Shifts)]
    public decimal RegularShift { get; set; }

    [ExcelColumn("Additional Shifts")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Shifts)]
    public decimal AdditionalShifts { get; set; }

    [ExcelColumn("OT Hours")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Hours)]
    public decimal OTHours { get; set; }

    [ExcelColumn("Additional OT Hours")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Hours)]
    public decimal AdditionalOTHours { get; set; }

    [ExcelColumn("Flatten Hours")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Hours)]
    public decimal FlattenHours { get; set; }

    [ExcelColumn("Total Salary")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? TotalSalary { get; set; }

    [ExcelColumn("Claim Made")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? ClaimMade { get; set; }

    [JsonIgnore]
    [ExcelColumn("Request Made")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string RequestMade { get; set; } = string.Empty;
}