namespace SKSB_App.Core.Types;

using System.Text.Json.Serialization;
using SKSB_App.Core.Types.Attributes;

// =========================================================================
// 1. PROJECT DOMAIN ENUMS (Auto-discovered into 'Lookups' sheet)
// =========================================================================

public enum ProjectType
{
    Pipe_Repair,
    Pipe_Laying,
    Pipe_Relocation,
    Comm_Pipe_Meter,
    Valve_Hydrant,
    Tapping_Connection,
    NRW_DMZ_PMZ,
    Testing_Survey,
    Road_Reinstatement,
    Civil_Earthworks,
    General_Maintenance,
    Office_Improvement,
    IT_System,
    Admin_Internal,
    Vehicle_Maintenance,
    Vehicle_Service,
    Vehicle_Renewal,
    Vehicle_Inspection,
    Vehicle_Improvement,
    Other,
    None
}

/// <summary>Project types selectable on GeneralProjectsTable (dropdown 'GeneralProjectTypeList').</summary>
public enum GeneralProjectType
{
    Pipe_Repair,
    Pipe_Laying,
    Pipe_Relocation,
    Comm_Pipe_Meter,
    Valve_Hydrant,
    Tapping_Connection,
    NRW_DMZ_PMZ,
    Testing_Survey,
    Road_Reinstatement,
    Civil_Earthworks,
    General_Maintenance,
    Other,
    None
}

/// <summary>Project types selectable on InternalProjectsTable (dropdown 'InternalProjectTypeList').</summary>
public enum InternalProjectType
{
    Office_Improvement,
    IT_System,
    Admin_Internal,
    Vehicle_Maintenance,
    Vehicle_Service,
    Vehicle_Renewal,
    Vehicle_Inspection,
    Vehicle_Improvement,
    Other,
    None
}

public enum ProjectDistrict
{
    PJ,
    KL,
    Klang,
    Gombak,
    Hulu_Langat,
    Sepang,
    Kuala_Langat,
    Hulu_Selangor,
    Kuala_Selangor,
    Sabak_Bernam,
    Putrajaya,
    Outstation,
    Other,
    None
}

public enum ProjectPriority
{
    Low,
    Standard,
    Urgent,
    Emergency,
    None
}

public enum ProjectStatus
{
    Draft,
    Pending_Approval,
    Planned,
    Scheduled,
    Active,
    Pending,
    On_Hold,
    Work_Done,
    Pending_Proof,
    Pending_Schedule,
    Pending_Claim,
    Claimed,
    Completed,
    Cancelled,
    None
}

/// <summary>PM-controlled scheduling intent: Off (not on site), Ready (queued; pick manually), Daily (auto-populates the board).</summary>
public enum ProjectScheduleMode
{
    Off,
    Ready,
    Daily
}

/// <summary>Lifecycle rules shared by ProjectManager (file gating, labour costs) and ScheduleManager (payroll bonuses).</summary>
public static class ProjectStatusRules
{
    private static readonly string[] VehicleChildCodeSegments = { "-MNT-", "-SVC-", "-INS-", "-PRM-", "-RTX-", "-ISP-", "-CLM-" };

    /// <summary>True for vehicle internal projects: type, legacy 'VEH-' prefix, or vehicle child code segment.</summary>
    public static bool IsVehicleInternalProject(string? projectCode, IEnumerable<ProjectType>? types)
    {
        if (CodeLooksVehicle(projectCode)) return true;
        return types != null && types.Any(t => t is ProjectType.Vehicle_Maintenance or ProjectType.Vehicle_Service
            or ProjectType.Vehicle_Renewal or ProjectType.Vehicle_Inspection);
    }

    public static bool IsVehicleInternalProject(string? projectCode, string? projectTypeText) =>
        CodeLooksVehicle(projectCode)
        || (projectTypeText?.Contains("Vehicle_", StringComparison.OrdinalIgnoreCase) ?? false);

    private static bool CodeLooksVehicle(string? code)
    {
        if (string.IsNullOrWhiteSpace(code)) return false;
        if (code.StartsWith("VEH-", StringComparison.OrdinalIgnoreCase)) return true;
        foreach (var seg in VehicleChildCodeSegments)
            if (code.Contains(seg, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    /// <summary>True once site work is finished (Work_Done onward through Completed).</summary>
    public static bool IsPostWork(ProjectStatus s) =>
        s is ProjectStatus.Work_Done or ProjectStatus.Pending_Proof or ProjectStatus.Pending_Claim
            or ProjectStatus.Claimed or ProjectStatus.Completed;

    /// <summary>True when the project's work is proven enough to pay project-count / premix bonuses.</summary>
    public static bool IsProvenForPayroll(ProjectStatus s, ProjectCategory cat) => s switch
    {
        ProjectStatus.Pending_Claim or ProjectStatus.Claimed or ProjectStatus.Completed => true,
        ProjectStatus.Draft or ProjectStatus.Pending_Approval or ProjectStatus.Pending_Proof or ProjectStatus.Pending_Schedule
            or ProjectStatus.Cancelled or ProjectStatus.None => false,
        ProjectStatus.Active or ProjectStatus.Planned or ProjectStatus.Scheduled or ProjectStatus.Pending
            or ProjectStatus.On_Hold or ProjectStatus.Work_Done => cat != ProjectCategory.iJob,
        _ => false
    };

    /// <summary>True when Schedule Mode is locked and must auto-reset to Off.</summary>
    public static bool ShouldResetScheduleMode(ProjectStatus s) =>
        s is ProjectStatus.Claimed or ProjectStatus.Completed or ProjectStatus.Cancelled;

    /// <summary>True when turning Schedule Mode away from Off should auto-reopen Status to Active.</summary>
    public static bool CanReopenFromScheduleMode(ProjectStatus s) =>
        s is ProjectStatus.Work_Done or ProjectStatus.Pending_Claim;

    /// <summary>True when the project must not appear in ScheduleManager at all.</summary>
    public static bool IsScheduleBlocked(ProjectStatus s) =>
        s is ProjectStatus.Pending_Approval or ProjectStatus.Pending_Claim or ProjectStatus.Claimed
            or ProjectStatus.Completed or ProjectStatus.Cancelled;

    /// <summary>Tier-1 schedulable: Active, Pending_Schedule, or Planned whose start date has arrived.</summary>
    public static bool IsSchedulableTier1(ProjectStatus s, DateOnly startDate, DateOnly boardDate) =>
        s is ProjectStatus.Active or ProjectStatus.Pending_Schedule
        || (s is ProjectStatus.Planned or ProjectStatus.Scheduled && startDate <= boardDate);

    /// <summary>True when the status may only be held once a proof file has been uploaded.</summary>
    public static bool RequiresUploadedFile(ProjectStatus s) =>
        s is not (ProjectStatus.Draft or ProjectStatus.Pending_Approval or ProjectStatus.Work_Done or ProjectStatus.Pending_Proof
            or ProjectStatus.Pending_Schedule or ProjectStatus.Cancelled or ProjectStatus.None);
}

/// <summary>
/// Project category persisted to <c>project_master.category</c>. iJob / MWO / PVT / Other live on the
/// "General Projects" sheet; Internal (non-operational) projects live on the "Internal Projects" sheet.
/// </summary>
public enum ProjectCategory
{
    iJob,
    MWO,
    PVT,
    Other,
    Internal,
    None
}

/// <summary>Categories selectable on GeneralProjectsTable (dropdown 'GeneralProjectCategoryList').</summary>
public enum GeneralProjectCategory
{
    iJob,
    MWO,
    PVT,
    Other,
    None
}

// =========================================================================
// 2. PROJECT RECORD (GeneralProjectsTable / InternalProjectsTable)
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Project Code", CanonicalTableKey = "AllProjectsTable", RequiredFileHeader = "Source", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("GeneralProjectsTable")]
[ExcelTable("InternalProjectsTable")]
[ExcelTable("AllProjectsTable")]
public record ProjectRecord : IReviewableRow
{
    /// <summary>Unified review state (<c>review_status</c>); defaults to Approved. Optional column: legacy templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;
    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [DataList("ProjectIDList")]
    [ExcelColumn("Project Code", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true, UniqueAcrossTables = new[] { "GeneralProjectsTable", "InternalProjectsTable" }, Transform = TransformKind.UpperCase)]
    public string ProjectCode { get; set; } = string.Empty;

    /// <summary>'Category' column on GeneralProjectsTable; forced to Internal for InternalProjectsTable rows (no column there).</summary>
    [ExcelColumn("Category", isRequired: false)]
    [ColumnRule("GeneralProjectCategoryList", IsRequired = true)]
    public ProjectCategory Category { get; set; } = ProjectCategory.iJob;

    [DataDetail]
    public ProjectDetails ProjectDetails { get; set; } = new();

    /// <summary>Server <c>updated_at</c> as last loaded (optimistic-concurrency token); never serialized or shown.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

public record ProjectDetails
{
    [ExcelColumn("Project Name")]
    [DataList("ProjectNameList")]
    public string ProjectName { get; set; } = string.Empty;

    [ExcelColumn("Reference No")]
    [ColumnFromFile("Source", FileExtractors.LetterIJob)]
    public string ReferenceNo { get; set; } = string.Empty;

    /// <summary>Server-side provenance of <see cref="ReferenceNo"/> (project_master.reference_no_source).</summary>
    [JsonIgnore]
    public string ReferenceNoSource { get; set; } = string.Empty;

    /// <summary>Derived hover text for the Reference No cell (not persisted).</summary>
    [JsonIgnore]
    public string ReferenceNoTooltip { get; set; } = string.Empty;

    /// <summary>Free text (e.g. "Main Office AC", "BJY 9987"); a matching vehicle plate also populates <see cref="VehiclePlate"/> on save.</summary>
    [ExcelColumn("Project Specification", isRequired: false)]
    public string ProjectSpecification { get; set; } = string.Empty;

    /// <summary>Persisted/internal; derived from Vehicle Manager or matched from <see cref="ProjectSpecification"/>.</summary>
    public string VehiclePlate { get; set; } = string.Empty;

    /// <summary>Multi-select; stored in Excel and PostgreSQL as "Pipe_Repair, Road_Reinstatement".</summary>
    [ExcelColumn("Type", isRequired: false)]
    [ColumnRule("GeneralProjectTypeList", IsRequired = false, IsMultiSelect = true, TableName = "GeneralProjectsTable")]
    [ColumnRule("InternalProjectTypeList", IsRequired = false, IsMultiSelect = true, TableName = "InternalProjectsTable")]
    [ColumnRule("ProjectTypeList", IsRequired = false, IsMultiSelect = true)]
    public List<ProjectType> ProjectType { get; set; } = new();

    [ExcelColumn("Priority", isRequired: true)]
    [ColumnRule("ProjectPriorityList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Standard")]
    public ProjectPriority Priority { get; set; } = ProjectPriority.Standard;

    [ExcelColumn("Status")]
    [ColumnRule("ProjectStatusList", IsRequired = false)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Draft")]
    public ProjectStatus Status { get; set; } = ProjectStatus.Draft;

    /// <summary>Server-side metadata (not an Excel column): true when Status was manually set to Cancelled.</summary>
    [JsonIgnore]
    public bool StatusManualOverride { get; set; }

    /// <summary>Server-side metadata (not an Excel column): human-readable reason for the evaluated Status.</summary>
    [JsonIgnore]
    public string StatusReason { get; set; } = string.Empty;

    /// <summary>Server-side metadata (not an Excel column): who created the project.</summary>
    [JsonIgnore]
    public string CreatedBy { get; set; } = string.Empty;

    /// <summary>Server-side metadata (not an Excel column): admin who approved the project.</summary>
    [JsonIgnore]
    public string ApprovedBy { get; set; } = string.Empty;

    /// <summary>Server-side metadata (not an Excel column): approval timestamp (UTC).</summary>
    [JsonIgnore]
    public DateTime? ApprovedAt { get; set; }

    [ExcelColumn("Schedule Mode", isRequired: false)]
    [ColumnRule("ProjectScheduleModeList", IsRequired = false)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Off")]
    public ProjectScheduleMode ScheduleMode { get; set; } = ProjectScheduleMode.Off;

    // Optional column: required on GeneralProjectsTable, absent on InternalProjectsTable.
    // Category-aware 'SQL Account Project' defaults are applied by ProjectManager's sheet-change observer.
    [ExcelColumn("Company ID", isRequired: false)]
    [ColumnRule("CompanyIDList", IsRequired = true)]
    [ColumnSync("Company Name", "CompanyIDList", "CompanyNameList")]
    public long CompanyID { get; set; }

    [ExcelColumn("Company Name")]
    [ColumnRule("CompanyNameList", IsRequired = false)]
    [ColumnSync("Company ID", "CompanyNameList", "CompanyIDList")]
    public string CompanyName { get; set; } = string.Empty;

    [ExcelColumn("SQL Account Project", isRequired: false)]
    [ColumnRule("SqlAccountProjectList", IsRequired = false)]
    public string SqlAccountProjectCode { get; set; } = string.Empty;

    [ExcelColumn("Staff ID")]
    [ColumnRule("StaffIDList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("PIC", "StaffIDList", "StaffShortNameList")]
    public long? StaffID { get; set; }

    [ExcelColumn("PIC")]
    [ColumnRule("StaffShortNameList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff ID", "StaffShortNameList", "StaffIDList")]
    public string PIC { get; set; } = string.Empty;

    [ExcelColumn("District")]
    [ColumnRule("ProjectDistrictList", IsRequired = false)]
    public ProjectDistrict District { get; set; } = ProjectDistrict.None;

    [ExcelColumn("Address")]
    public string Address { get; set; } = string.Empty;

    [ExcelColumn("Start Date", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly StartDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Target End Date", isRequired: true)]
    [ColumnDefault(DefaultKind.DateOffsetDays, referenceHeader: "Start Date", offset: 365)]
    [ColumnDateGreaterThan("Start Date", AllowEqual = true)]
    public DateOnly TargetEndDate { get; set; } = DateOnly.FromDateTime(DateTime.Today.AddDays(365));

    [ExcelColumn("Actual End Date")]
    [ColumnDateGreaterThan("Start Date", AllowEqual = true)]
    public DateOnly? ActualEndDate { get; set; }

    [ExcelColumn("Estimated Cost")]
    public decimal EstimatedCost { get; set; }

    [ExcelColumn("Promised Return")]
    public decimal PromisedReturn { get; set; }

    [ExcelColumn("Actual Return")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Approved/Paid/Receivable inbound claims (ClaimsInTable)", AllowManualOverride = false)]
    public decimal ActualReturn { get; set; }

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;

    /// <summary>Optional premix hole count (GeneralProjectsTable); feeds ScheduleManager Additional OT Hours.</summary>
    [ExcelColumn("Premix Holes", isRequired: false)]
    [ColumnRule(IsRequired = false, AllowNonNegativeZero = true)]
    public int? PremixHoles { get; set; }

    /// <summary>
    /// Optional crew column (GeneralProjectsTable only; ignored when absent). Read-only: derived from
    /// daily_project_schedules (edited in Schedule Manager, not Project Manager).
    /// </summary>
    [ExcelColumn("Workers", isRequired: false)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Schedule Manager (daily_project_schedules)", AllowManualOverride = false)]
    public List<string> Workers { get; set; } = new();

    /// <summary>Optional vehicle column (GeneralProjectsTable only); read-only, derived like <see cref="Workers"/>.</summary>
    [ExcelColumn("Vehicles", isRequired: false)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Schedule Manager (daily_project_schedules)", AllowManualOverride = false)]
    public List<string> Vehicles { get; set; } = new();

    // ---- Work / cost totals (plain columns; Actual Project Cost and Profit / Margin are calculated below) ----
    [ExcelColumn("Days Worked")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Schedule / attendance rollup", AllowManualOverride = false)]
    public int? DaysWorked { get; set; }

    [ExcelColumn("Total Hours")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Schedule / attendance rollup", AllowManualOverride = false)]
    public decimal? TotalHours { get; set; }

    [ExcelColumn("Total Overtime Hours")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Schedule / attendance rollup", AllowManualOverride = false)]
    public decimal? TotalOvertimeHours { get; set; }

    [ExcelColumn("Total Odometer")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Vehicle odometer rollup", AllowManualOverride = false)]
    public decimal? TotalOdometer { get; set; }

    [ExcelColumn("Fuel Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Vehicle fuel rollup", AllowManualOverride = false)]
    public decimal? FuelCost { get; set; }

    [ExcelColumn("Labour Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Attendance salary rollup", AllowManualOverride = false)]
    public decimal? LabourCost { get; set; }

    [ExcelColumn("Claim Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Linked outbound claims", AllowManualOverride = false)]
    public decimal? ClaimCost { get; set; }

    /// <summary>(derived, read-only) Summary of Telegram project requests from public.worker_requests; never written to project_master.</summary>
    [JsonIgnore]
    [ExcelColumn("Request Made", isRequired: false)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "public.worker_requests (Telegram Project Requests)", AllowManualOverride = false)]
    public string RequestMade { get; set; } = string.Empty;

    [ExcelColumn("Parts Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Inventory parts check-out rollup", AllowManualOverride = false)]
    public decimal? PartsCost { get; set; }

    [ExcelColumn("Tool Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Inventory tool issue rollup", AllowManualOverride = false)]
    public decimal? ToolCost { get; set; }

    [ExcelColumn("Parts Used", isRequired: false)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Inventory parts check-out rollup", AllowManualOverride = false)]
    public string? PartsUsed { get; set; }

    [ExcelColumn("Materials Cost", isRequired: false)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Inventory materials check-out rollup", AllowManualOverride = false)]
    public decimal? MaterialsCost { get; set; }

    [ExcelColumn("Materials Used", isRequired: false)]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Inventory materials check-out rollup", AllowManualOverride = false)]
    public string? MaterialsUsed { get; set; }

    // ---- Excel formula columns (Z:AA): never written by PopulateTableSafe; mirrored in C# for the database ----
    [ColumnCalculate("[Fuel Cost] + [Labour Cost] + [Claim Cost] + [Parts Cost] + [Materials Cost] + [Tool Cost]")]
    [ExcelColumn("Actual Project Cost")]
    public decimal? ActualProjectCost { get; set; }

    [ColumnCalculate("IF([Actual Return] > 0, [Actual Return], [Promised Return]) - [Actual Project Cost]")]
    [ExcelColumn("Profit / Margin")]
    public decimal? ProfitMargin { get; set; }

    // ---- Project File Vault action column (opens Server Files pane; never persisted in project_master) ----
    [JsonIgnore]
    [ExcelColumn("Source")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string Files { get; set; } = string.Empty;
}

// =========================================================================
// 3. COMPANY RECORD ("CompaniesTable", "AllCompaniesTable")
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Company ID", CanonicalTableKey = "CompaniesTable", RequiredFileHeader = "Source", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("CompaniesTable")]
[ExcelTable("AllCompaniesTable")]
public record CompanyRecord
{
    [DataList("CompanyIDList")]
    [ExcelColumn("Company ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long CompanyID { get; set; }

    [DataList("LegalCompanyNameList")]
    [ExcelColumn("Legal Company Name", isRequired: true)]
    public string LegalCompanyName { get; set; } = string.Empty;

    [DataList("CompanyNameList")]
    [ExcelColumn("Short Company Name", isRequired: true)]
    public string ShortCompanyName { get; set; } = string.Empty;

    [ExcelColumn("iJob SQL Account Project")]
    [ColumnRule("SqlAccountProjectList", IsRequired = false)]
    public string DefaultSqlAccountProject { get; set; } = string.Empty;

    // ---- Company Manager columns (AllCompaniesTable; optional on ProjectManager's CompaniesTable) ----
    [ExcelColumn("AR Code")] public string ArCode { get; set; } = string.Empty;
    [ExcelColumn("AP Code")] public string ApCode { get; set; } = string.Empty;
    [ExcelColumn("Internal")] public bool IsInternal { get; set; }
    [ExcelColumn("Customer")] public bool IsCustomer { get; set; }
    [ExcelColumn("Supplier")] public bool IsSupplier { get; set; }
    [ExcelColumn("Workshop")] public bool IsWorkshop { get; set; }
    [ExcelColumn("Active")] public bool IsActive { get; set; } = true;
    [ExcelColumn("Category")] public string Category { get; set; } = string.Empty;
    [ExcelColumn("BRN")] public string Brn { get; set; } = string.Empty;
    [ExcelColumn("TIN")] public string Tin { get; set; } = string.Empty;
    [ExcelColumn("Contact Person")] public string ContactPerson { get; set; } = string.Empty;
    [ExcelColumn("Phone")] public string PhonePrimary { get; set; } = string.Empty;
    [ExcelColumn("Phone 2")] public string PhoneSecondary { get; set; } = string.Empty;
    [ExcelColumn("Email")] public string Email { get; set; } = string.Empty;
    [ExcelColumn("Address")] public string Address { get; set; } = string.Empty;
    [ExcelColumn("Postcode")] public string Postcode { get; set; } = string.Empty;
    [ExcelColumn("City")] public string City { get; set; } = string.Empty;
    [ExcelColumn("State")] public string State { get; set; } = string.Empty;
    [ExcelColumn("Credit Term")] public string CreditTerm { get; set; } = string.Empty;
    [ExcelColumn("Credit Limit")] public decimal CreditLimit { get; set; }

    [ExcelColumn("AR Outstanding")]
    [ColumnRule(TableName = "AllCompaniesTable", IsRequired = false, IsReadOnly = true)]
    public decimal ArOutstanding { get; set; }

    [ExcelColumn("AP Outstanding")]
    [ColumnRule(TableName = "AllCompaniesTable", IsRequired = false, IsReadOnly = true)]
    public decimal ApOutstanding { get; set; }

    [ExcelColumn("Last Transaction")]
    [ColumnRule(TableName = "AllCompaniesTable", IsRequired = false, IsReadOnly = true)]
    public DateOnly? LastTxnDate { get; set; }

    [ExcelColumn("ERP Synced At")]
    [ColumnRule(TableName = "AllCompaniesTable", IsRequired = false, IsReadOnly = true)]
    public DateTime? ErpSyncedAt { get; set; }

    [ExcelColumn("Notes")] public string Notes { get; set; } = string.Empty;

    // ---- Inline primary bank (derived from company_bank_accounts; never stored on company_master) ----
    [JsonIgnore]
    [ExcelColumn("Bank")]
    [ColumnRule(IsRequired = false)]
    public string PrimaryBank { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Account No")]
    [ColumnRule(IsRequired = false)]
    public string PrimaryAccountNo { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Account Name")]
    [ColumnRule(IsRequired = false)]
    public string PrimaryAccountName { get; set; } = string.Empty;

    /// <summary>"+N" when the company has N additional active bank accounts; otherwise empty.</summary>
    [JsonIgnore]
    [ExcelColumn("Extra Banks")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ExtraBanks { get; set; } = string.Empty;

    // ---- File-driven document + review workflow ----
    [ExcelColumn("Source")]
    [ColumnRule(IsRequired = false)]
    public string DocumentPath { get; set; } = string.Empty;

    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public string ReviewStatus { get; set; } = "Pending_Review";

    [ExcelColumn("Reviewed By")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ReviewedBy { get; set; } = string.Empty;

    [ExcelColumn("Reviewed At")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateTime? ReviewedAt { get; set; }

    /// <summary>Server <c>updated_at</c> as last loaded (optimistic-concurrency token); never serialized or shown.</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

// =========================================================================
// 4. PROJECT SUMMARY ROW ("ProjectSummaryTable")
// One row per working day of the project picked in the sheet's selector cells (Project Summary!A2 = project,
// B2 = date filter; see ParameterCells). The table is a derived VIEW: nothing here is persisted to PostgreSQL.
//
// Source wiring is not implemented yet. Columns marked "(derived)" are meant to be filled from the daily
// schedule / attendance tables and the vehicle module, and must never be typed by the user. Only
// "Total Hours" is computed in-row today; the others stay plain properties marked IsReadOnly = true,
// so RuleRegistry.ApplyCalculatedColumnLock auto-applies the '=FALSE' DV lock (and OnSheetChange guards paste/Delete).
// =========================================================================

[ColumnOrigin(DataOriginKind.Derived, Detail = "ProjectManager summary mapper", AllowManualOverride = false)]
[TablePolicy(IsPersisted = false)]
[ExcelTable("ProjectSummaryTable")]
public record ProjectSummaryRow
{
    [ExcelColumn("Date")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly Date { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Team Lead")]
    [ColumnRule("StaffNameList", IsRequired = false, IsWarningOnly = true, IsReadOnly = true)]
    public string TeamLead { get; set; } = string.Empty;

    [ExcelColumn("Time Start")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public TimeOnly TimeStart { get; set; } = TimeOnly.MinValue;

    [ExcelColumn("Time End")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public TimeOnly TimeEnd { get; set; } = TimeOnly.MinValue;

    /// <summary>Strictly calculated: worked hours between Time Start and Time End, rounded down to 0.5.</summary>
    [JsonIgnore]
    [ColumnCalculate("FLOOR(HOURS([Time Start], [Time End]), 0.5)")]
    [ExcelColumn("Total Hours")]
    public decimal? TotalHours { get; set; }

    /// <summary>(derived) Count of distinct workers present that day.</summary>
    [ExcelColumn("Workers")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int Workers { get; set; }

    [ExcelColumn("Regular Shifts")]
    [ColumnRule(IsRequired = false, IsReadOnly = true, AllowNonNegativeZero = true, RoundDownStep = 0.5)]
    public decimal RegularShifts { get; set; }

    [ExcelColumn("Overtime Shifts")]
    [ColumnRule(IsRequired = false, IsReadOnly = true, AllowNonNegativeZero = true, RoundDownStep = 0.5)]
    public decimal OvertimeShifts { get; set; }

    [ExcelColumn("Overtime Hours")]
    [ColumnRule(IsRequired = false, IsReadOnly = true, AllowNonNegativeZero = true, RoundDownStep = 0.5)]
    public decimal OvertimeHours { get; set; }

    [ExcelColumn("Additional OT Hours")]
    [ColumnRule(IsRequired = false, IsReadOnly = true, AllowNonNegativeZero = true, RoundDownStep = 0.5)]
    public decimal AdditionalOTHours { get; set; }

    [ExcelColumn("Is Holiday")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public bool IsHoliday { get; set; }

    /// <summary>(derived) Sum of the day's attendance salaries (DailyAttendanceTable "Total Earned").</summary>
    [ExcelColumn("Labour Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public decimal? LabourCost { get; set; }

    /// <summary>(derived, multi-select, not an input) Plates of every vehicle used that day, e.g. "VAB1234, WXY5678".</summary>
    [ExcelColumn("Vehicles Used")]
    [ColumnRule("VehiclePlateList", IsRequired = false, IsReadOnly = true, IsMultiSelect = true)]
    public List<string> VehiclesUsed { get; set; } = new();

    /// <summary>(derived, multi-select, not an input) Distinct types of the Vehicles Used, e.g. "Lorry, Van".</summary>
    [JsonIgnore]
    [ExcelColumn("Vehicle Types")]
    [ColumnRule("VehicleTypeList", IsRequired = false, IsReadOnly = true, IsMultiSelect = true)]
    public List<VehicleType> VehicleTypes { get; set; } = new();

    /// <summary>(derived) Distance / engine hours of the vehicles used (per-row unit follows the vehicle type).</summary>
    [ExcelColumn("Odometer Used")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public decimal? OdometerUsed { get; set; }

    [ExcelColumn("Fuel Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public decimal? FuelCost { get; set; }

    [ExcelColumn("Claims Made")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public decimal? ClaimsMade { get; set; }

    [ExcelColumn("Pending Claims")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public decimal? PendingClaims { get; set; }

    [ExcelColumn("Claim Type")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ClaimType { get; set; } = string.Empty;

    [ExcelColumn("Rejected Claims")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string RejectedClaims { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Requests Made")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string RequestsMade { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Pending Requests")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public int? PendingRequests { get; set; }

    [JsonIgnore]
    [ExcelColumn("Claim Files")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string ClaimFiles { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Daily Reports")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string DailyReports { get; set; } = string.Empty;
}
