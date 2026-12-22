namespace SKSB_App.Core.Types;

using SKSB_App.Core.Types.Attributes;
using System.Text.Json.Serialization;

// =========================================================================
// 1. VEHICLE DOMAIN ENUMS (Generates Lookups Named Ranges)
// =========================================================================

public enum VehicleType
{
    None, Car, SUV, EV_Car, EV_SUV, Hilux, Van, Lorry, Tipper_Lorry, Roro_Lorry, Crane_Lorry,
    Skylift, Backhoe, Excavator, Roller, Compressor, Generator, Motorcycle, Machinery
}

public enum VehicleStatus
{
    Draft, Pending_Document, Active, Service_Needed, In_Shop, Expired, Reserved, Decommissioned, Suspended, None
}

public enum ServiceType
{
    Breakdown_Repair, Tyre_Service, Battery_Replacement,
    Aircond_Service, Bodywork_Paint, Puspakom_Prep, Accident_Repair, Other, None
}

public enum ServiceCategory
{
    General_Service, Major_Service, Gearbox_ATF, Timing_Belt, Hydraulic_Service, Coolant_Flush, Other, None
}

public enum VehicleServiceStatus
{
    Scheduled, Completed, Cancelled, None
}

public enum MaintenanceStatus
{
    Scheduled, In_Progress, Completed, Cancelled, None
}

public enum VehiclePermitType
{
    None, APAD_Carrier_A, APAD_Carrier_C, APAD_Carrier_KA, APAD_Decontrolled,
    SPAN_Permit, Bomba_Compliance, JKR_JPJ_Special,
    DBKL_Permit, Local_Council_Permit, PMA_Permit, PMT_Permit,
    CIDB_Permit, Airport_Port_Pass, PETRONAS_Permit, Other
}

public enum VehiclePermitStatus
{
    Active, Expired, Pending_Renewal, Cancelled, None
}

public enum RoadTaxStatus
{
    Active, Expired, Pending_Renewal, None
}

public enum InspectionStatus
{
    Scheduled, Completed, Expired, Failed, None
}

public enum InsuranceType
{
    Comprehensive, Third_Party_Fire_Theft, Third_Party, None
}

public enum InsuranceStatus
{
    Active, Expired, Cancelled, None
}

public enum InsuranceClaimStatus
{
    Pending, In_Review, Approved, Settled, Rejected, Cancelled, None
}

// =========================================================================
// 2. ROOT VEHICLE RECORD & MASTER TABLE ("AllVehiclesTable")
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Vehicle Plate", RequiredFileHeader = "Source File", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("AllVehiclesTable")]
public record VehicleRecord : IReviewableRow
{
    /// <summary>Heavy machinery tracks engine hours (1 decimal place) instead of kilometres.</summary>
    public static bool IsHourMeterType(VehicleType type) =>
        type is VehicleType.Backhoe or VehicleType.Excavator or VehicleType.Roller
             or VehicleType.Compressor or VehicleType.Generator or VehicleType.Machinery;

    [DataList("VehiclePlateList")]
    [ExcelColumn("Vehicle Plate")]
    [ColumnRule(IsRequired = true, IsUnique = true, Transform = TransformKind.UpperCase)]
    public string VehiclePlate { get; set; } = string.Empty;

    [DataDetail]
    public VehicleDetail VehicleDetail { get; set; } = new();

    /// <summary>Unified review state (<c>review_status</c>); defaults to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;
    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [ExcelColumn("Status")]
    [ColumnRule("VehicleStatusList", IsWarningOnly = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Pending_Document")]
    [ColumnStateGuard(1, StateConditionKind.ColumnNotEmpty, "Decommissioned", "Active", "Sold Date", DisallowForcedValueWhenFalse = true)]
    [ColumnStateGuard(2, StateConditionKind.DateExpired, "Expired", "Active", "Road Tax Expiry", "Inspection Expiry", "Insurance Expiry", "Permit Expiry", SkipIfCurrentEquals = "Draft,Pending_Document")]
    [ColumnStateGuard(3, StateConditionKind.DateExpiredOrNumberReached, "Service_Needed", "Active", "Next Service Date", "Current Odometer", "Next Service Odometer", SkipIfCurrentEquals = "Draft,Pending_Document,In_Shop,Reserved,Suspended", DisallowForcedValueWhenFalse = true)]
    public VehicleStatus VehicleStatus { get; set; } = VehicleStatus.Pending_Document;

    public List<Maintenance> Maintenances { get; set; } = new();
    public List<VehicleService> Services { get; set; } = new();
    public List<VehiclePermit> Permits { get; set; } = new();
    public List<RoadTax> RoadTaxes { get; set; } = new();
    public List<Inspection> Inspections { get; set; } = new();
    public List<VehicleInsurance> Insurances { get; set; } = new();
    public List<InsuranceClaim> InsuranceClaims { get; set; } = new();
    public List<OdometerLog> OdometerLogs { get; set; } = new();

    /// <summary>Server <c>vehicle_master.updated_at</c> as loaded (optimistic-concurrency token; never persisted).</summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

public record VehicleDetail
{
    // ❌ REMOVED: VehiclePlate (Properly exists only as the Primary Key in VehicleRecord now)

    [DataList("VehicleTypeList")]
    [ExcelColumn("Vehicle Type")]
    [ColumnRule("VehicleTypeList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Lorry")]
    public VehicleType Type { get; set; } = VehicleType.Lorry;

    [ExcelColumn("Brand")]
    public string Brand { get; set; } = string.Empty;

    [ExcelColumn("Model")]
    public string Model { get; set; } = string.Empty;

    [ExcelColumn("VIN")]
    [ColumnRule(IsRequired = false, Transform = TransformKind.UpperCase)]
    public string VIN { get; set; } = string.Empty;

    [ExcelColumn("Bought Date")]
    public DateOnly? BoughtDate { get; set; }

    /// <summary>Claim Manager "Out" claim(s) sourcing <see cref="BoughtPrice"/> (canonical "7, 9, 12").</summary>
    [ExcelColumn("Bought Claim ID")]
    public string BoughtClaimIds { get; set; } = string.Empty;

    /// <summary>Claim-sourced (sum of linked claims) or read-only legacy DB value.</summary>
    [ExcelColumn("Bought Price")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Sum of linked bought claims", AllowManualOverride = false)]
    public decimal? BoughtPrice { get; set; }

    [ExcelColumn("Sold Date")]
    [ColumnDateGreaterThan("Bought Date", AllowEqual = true)]
    public DateOnly? SoldDate { get; set; }

    /// <summary>Claim Manager "In" claim(s) sourcing <see cref="SoldPrice"/>.</summary>
    [ExcelColumn("Sold Claim ID")]
    public string SoldClaimIds { get; set; } = string.Empty;

    [ExcelColumn("Sold Price")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Sum of linked sold claims", AllowManualOverride = false)]
    public decimal? SoldPrice { get; set; }

    [ColumnRollup(nameof(VehicleRecord.Insurances), RollupKind.Max, nameof(VehicleInsurance.ExpiryDate))]
    [ExcelColumn("Insurance Expiry")]
    public DateOnly? InsuranceExpiry { get; set; }

    [ColumnRollup(nameof(VehicleRecord.Permits), RollupKind.Min, nameof(VehiclePermit.ExpiryDate))]
    [ExcelColumn("Permit Expiry")]
    public DateOnly? PermitExpiry { get; set; }

    [ColumnRollup(nameof(VehicleRecord.RoadTaxes), RollupKind.Max, nameof(RoadTax.ExpiryDate))]
    [ExcelColumn("Road Tax Expiry")]
    public DateOnly? RoadTaxExpiry { get; set; }

    [ColumnRollup(nameof(VehicleRecord.Inspections), RollupKind.Max, nameof(Inspection.ExpiryDate))]
    [ExcelColumn("Inspection Expiry")]
    public DateOnly? InspectionExpiry { get; set; }

    [ColumnRollup(nameof(VehicleRecord.OdometerLogs), RollupKind.Max, nameof(OdometerLog.CurrentOdometer))]
    [ExcelColumn("Current Odometer")]
    public decimal? CurrentOdometer { get; set; }

    // ---- UI-only next-service rollups from 'ServicesTable' (computed in ApplyNextServiceRollup; never persisted) ----

    [JsonIgnore]
    [ExcelColumn("Next Service Type")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Next ServicesTable rollup", AllowManualOverride = false)]
    public string NextServiceType { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Next Service Odometer")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Next ServicesTable rollup", AllowManualOverride = false)]
    [ColumnFormat(ColumnFormatKind.OdometerDynamic)]
    public decimal? NextServiceOdometer { get; set; }

    [JsonIgnore]
    [ExcelColumn("Next Service Date")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Next ServicesTable rollup", AllowManualOverride = false)]
    public DateOnly? NextServiceDate { get; set; }

    // ---- UI-only calculated / rollup columns of 'AllVehiclesTable' (never persisted) ----
    // Cost rollups are All-Time totals; the per-date breakdown lives on the 'Vehicle Summary' sheet.

    [JsonIgnore]
    [ExcelColumn("Years Old")]
    [ColumnCalculate("IF([Bought Date] > 0, YEARS_BETWEEN([Bought Date], IF([Sold Date] > 0, [Sold Date], TODAY())), null)", DecimalPlaces = 0)]
    public int? YearsOld { get; set; }

    [JsonIgnore]
    [ExcelColumn("Return")]
    [ColumnCalculate("IF([Sold Price] > 0, [Sold Price] - [Bought Price], null)")]
    public decimal? ReturnAmount { get; set; }

    [JsonIgnore]
    [ColumnRollup(nameof(VehicleRecord.OdometerLogs), RollupKind.Sum, nameof(OdometerLog.Amount), DateProperty = nameof(OdometerLog.Date))]
    [ExcelColumn("Fuel Cost")]
    public decimal? FuelCost { get; set; }

    [JsonIgnore]
    [ColumnRollup(nameof(VehicleRecord.Services), RollupKind.Sum, nameof(VehicleService.Cost), DateProperty = nameof(VehicleService.ServiceDate))]
    [ExcelColumn("Service Cost")]
    public decimal? ServiceCost { get; set; }

    [JsonIgnore]
    [ColumnRollup(nameof(VehicleRecord.Maintenances), RollupKind.Sum, nameof(Maintenance.RepairCost), DateProperty = nameof(Maintenance.DateIn))]
    [ExcelColumn("Maintenance Cost")]
    public decimal? MaintenanceCost { get; set; }

    [JsonIgnore]
    [ColumnRollup(nameof(VehicleRecord.Insurances), RollupKind.Sum, nameof(VehicleInsurance.Amount), DateProperty = nameof(VehicleInsurance.RenewDate))]
    [ExcelColumn("Insurance Cost")]
    public decimal? InsuranceCost { get; set; }

    [JsonIgnore]
    [ColumnRollup(nameof(VehicleRecord.Permits), RollupKind.Sum, nameof(VehiclePermit.Amount), DateProperty = nameof(VehiclePermit.RenewDate))]
    [ExcelColumn("Permit Cost")]
    public decimal? PermitCost { get; set; }

    [JsonIgnore]
    [ColumnRollup(nameof(VehicleRecord.RoadTaxes), RollupKind.Sum, nameof(RoadTax.Amount), DateProperty = nameof(RoadTax.RenewDate))]
    [ColumnRollup(nameof(VehicleRecord.Inspections), RollupKind.Sum, nameof(Inspection.Amount), DateProperty = nameof(Inspection.ScheduleDateIn))]
    [ExcelColumn("Road Tax and Inspection Cost")]
    public decimal? RoadTaxAndInspectionCost { get; set; }

    [JsonIgnore]
    [ColumnRollup(nameof(VehicleRecord.InsuranceClaims), RollupKind.Sum, nameof(InsuranceClaim.ClaimAmount), DateProperty = nameof(InsuranceClaim.ClaimDate))]
    [ExcelColumn("Insurance Claim")]
    public decimal? InsuranceClaimAmount { get; set; }

    /// <summary>Unlinked "Out" claims for this plate outside the 906-* / 960-* buckets (All-Time).</summary>
    [JsonIgnore]
    [ExcelColumn("Other Claim Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Unlinked Out claims for this plate", AllowManualOverride = false)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? OtherClaimCost { get; set; }

    [JsonIgnore]
    [ColumnCalculate("[Fuel Cost] + [Service Cost] + [Maintenance Cost] + [Insurance Cost] + [Permit Cost] + [Road Tax and Inspection Cost] + [Other Claim Cost] + IF([Insurance Claim] > 0, -[Insurance Claim], null)")]
    [ExcelColumn("Total Cost")]
    public decimal? TotalCost { get; set; }

    [JsonIgnore]
    [ExcelColumn("Source File")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SourceFileDisplay { get; set; } = string.Empty;

    [JsonIgnore]
    public long? SourceFileId { get; set; }

    [JsonIgnore]
    public string SourceFileName { get; set; } = string.Empty;
}

// =========================================================================
// SHARED BASE: every record owned by a vehicle (Vehicle Plate + two-way Vehicle Type lookup)
// =========================================================================

public abstract record VehicleChildRecord
{
    [ExcelColumn("Vehicle Plate", isRequired: true)]
    [ColumnRule("AllVehiclesTable[Vehicle Plate]", IsRequired = true)]
    [ColumnSync("Vehicle Type", "AllVehiclesTable[Vehicle Plate]", "AllVehiclesTable[Vehicle Type]")]
    public string VehiclePlate { get; set; } = string.Empty;

    [JsonIgnore] // UI-only helper derived from Vehicle Plate: never duplicated into DB / JSON snapshots
    [ExcelColumn("Vehicle Type")]
    [ColumnRule("VehicleTypeList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Vehicle Plate", "AllVehiclesTable[Vehicle Type]", "AllVehiclesTable[Vehicle Plate]")]
    public VehicleType VehicleType { get; set; } = VehicleType.None;

    /// <summary>
    /// Server <c>updated_at</c> of this child row as loaded (optimistic-concurrency token; never persisted). Shared by
    /// Maintenance, RoadTax, Inspection, VehiclePermit, VehicleInsurance, InsuranceClaim and OdometerLog.
    /// </summary>
    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

/// <summary>Shared renewal-cycle columns (insurance, permit, road tax): renewal / expiry dates, cost, remarks.</summary>
public abstract record VehicleRenewalRecord : VehicleChildRecord
{
    [ExcelColumn("Renewal Date", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly RenewDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Expiry Date", isRequired: true)]
    [ColumnDefault(DefaultKind.DateOffsetDays, referenceHeader: "Renewal Date", offset: 365)]
    [ColumnDateGreaterThan("Renewal Date")]
    public DateOnly ExpiryDate { get; set; } = DateOnly.FromDateTime(DateTime.Today.AddDays(365));

    [ExcelColumn("Claim ID")]
    public string ClaimIds { get; set; } = string.Empty;

    /// <summary>Server-assigned 1:1 Internal Project (project_master.project_id) whose claims price this row.</summary>
    [ExcelColumn("Project Code")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Server-assigned internal project", AllowManualOverride = false)]
    public string ProjectCode { get; set; } = string.Empty;

    [ExcelColumn("Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Sum of linked claims", AllowManualOverride = false)]
    public decimal? Amount { get; set; }

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Source File")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SourceFileDisplay { get; set; } = string.Empty;

    [JsonIgnore]
    public long? SourceFileId { get; set; }

    [JsonIgnore]
    public string SourceFileName { get; set; } = string.Empty;
}

// =========================================================================
// 3. MAINTENANCE TABLE ("MaintenancesTable")
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Maintenance ID", FileRole = FileAttachmentRole.ProofOnly, ReviewMode = ReviewMode.None)]
[ExcelTable("MaintenancesTable")]
public record Maintenance : VehicleChildRecord
{
    [ExcelColumn("Maintenance ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long MaintenanceID { get; set; }

    [ExcelColumn("Service Type", isRequired: true)]
    [ColumnRule("ServiceTypeList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Breakdown_Repair")]
    public ServiceType ServiceType { get; set; } = ServiceType.Breakdown_Repair;

    [ExcelColumn("Date In", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly DateIn { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Estimated Return")]
    [ColumnRule(IsRequired = false, IsWarningOnly = true)]
    [ColumnDefault(DefaultKind.DateOffsetDays, referenceHeader: "Date In", offset: 3)]
    public DateOnly EstimatedReturn { get; set; } = DateOnly.FromDateTime(DateTime.Today.AddDays(3));

    [ExcelColumn("Date Completed")]
    [ColumnDateGreaterThan("Date In", AllowEqual = true)]
    public DateOnly? DateCompleted { get; set; }

    [ExcelColumn("Odometer In")]
    public decimal OdometerIn { get; set; } = 0m;

    [ExcelColumn("Odometer Out")]
    public decimal OdometerOut { get; set; } = 0m;

    [ExcelColumn("Workshop Name")]
    [ColumnRule("WorkshopsTable[Workshop Name]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Workshop Address", "WorkshopsTable[Workshop Name]", "WorkshopsTable[Workshop Address]")]
    public string WorkshopName { get; set; } = string.Empty;

    // Persisted to vehicle_maintenance.workshop_address (two-way synced from Workshops).
    [ExcelColumn("Workshop Address")]
    [ColumnRule("WorkshopsTable[Workshop Address]", IsWarningOnly = true, IsRequired = false)]
    [ColumnSync("Workshop Name", "WorkshopsTable[Workshop Address]", "WorkshopsTable[Workshop Name]")]
    public string WorkshopAddress { get; set; } = string.Empty;

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("MaintenanceStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "In_Progress")]
    [ColumnStateGuard(1, StateConditionKind.DateExpired, "Completed", "In_Progress", "Date Completed", SkipIfCurrentEquals = "Cancelled", DisallowForcedValueWhenFalse = true)]
    [ColumnStateGuard(2, StateConditionKind.DateExpired, "In_Progress", "Scheduled", "Date in", SkipIfCurrentEquals = "Cancelled")]
    public MaintenanceStatus MaintenanceStatus { get; set; } = MaintenanceStatus.In_Progress;

    [ExcelColumn("Claim ID")]
    public string ClaimIds { get; set; } = string.Empty;

    /// <summary>Server-assigned 1:1 Internal Project (project_master.project_id) whose claims price this row.</summary>
    [ExcelColumn("Project Code")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Server-assigned internal project", AllowManualOverride = false)]
    public string ProjectCode { get; set; } = string.Empty;

    /// <summary>Claim-sourced (sum of linked claims) or read-only legacy DB value.</summary>
    [ExcelColumn("Repair Total Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Sum of linked claims", AllowManualOverride = false)]
    public decimal? RepairCost { get; set; }

    // ---- Optional manual breakdown notes (no longer summed into Repair Total Cost) ----

    [ExcelColumn("Tyre")]
    public decimal? TyreCost { get; set; }

    [ExcelColumn("Brake")]
    public decimal? BrakeCost { get; set; }

    [ExcelColumn("Clutch")]
    public decimal? ClutchCost { get; set; }

    [ExcelColumn("Fuel Pump")]
    public decimal? FuelPumpCost { get; set; }

    [ExcelColumn("Aircond")]
    public decimal? AircondCost { get; set; }

    [ExcelColumn("Wiring")]
    public decimal? WiringCost { get; set; }

    [ExcelColumn("Battery")]
    public decimal? BatteryCost { get; set; }

    [ExcelColumn("Towing")]
    public decimal? TowingCost { get; set; }

    [ExcelColumn("Cushion")]
    public decimal? CushionCost { get; set; }

    [ExcelColumn("Parts")]
    public decimal? PartsCost { get; set; }

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;
}

// =========================================================================
// 3b. VEHICLE SERVICE TABLE ("ServicesTable") - multi-cycle routine servicing
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Service ID", FileRole = FileAttachmentRole.ProofOnly, ReviewMode = ReviewMode.None)]
[ExcelTable("ServicesTable")]
public record VehicleService : VehicleChildRecord
{
    [ExcelColumn("Service ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long ServiceID { get; set; }

    [ExcelColumn("Service Category", isRequired: true)]
    [ColumnRule("ServiceCategoryList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "General_Service")]
    public ServiceCategory ServiceCategory { get; set; } = ServiceCategory.General_Service;

    [ExcelColumn("Service Date", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly ServiceDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Odometer at Service")]
    [ColumnFormat(ColumnFormatKind.OdometerDynamic)]
    public decimal? OdometerAtService { get; set; }

    [ExcelColumn("Next Service Odometer")]
    [ColumnFormat(ColumnFormatKind.OdometerDynamic)]
    public decimal? NextServiceOdometer { get; set; }

    [ExcelColumn("Next Service Date")]
    [ColumnDefault(DefaultKind.DateOffsetMonths, referenceHeader: "Service Date", offset: 6)]
    [ColumnDateGreaterThan("Service Date")]
    public DateOnly? NextServiceDate { get; set; }

    [ExcelColumn("Workshop Name")]
    [ColumnRule("WorkshopsTable[Workshop Name]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Workshop Address", "WorkshopsTable[Workshop Name]", "WorkshopsTable[Workshop Address]")]
    public string WorkshopName { get; set; } = string.Empty;

    [ExcelColumn("Workshop Address")]
    [ColumnRule("WorkshopsTable[Workshop Address]", IsWarningOnly = true, IsRequired = false)]
    [ColumnSync("Workshop Name", "WorkshopsTable[Workshop Address]", "WorkshopsTable[Workshop Name]")]
    public string WorkshopAddress { get; set; } = string.Empty;

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("VehicleServiceStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Completed")]
    public VehicleServiceStatus Status { get; set; } = VehicleServiceStatus.Completed;

    [ExcelColumn("Claim ID")]
    public string ClaimIds { get; set; } = string.Empty;

    /// <summary>Server-assigned 1:1 Internal Project (project_master.project_id) whose claims price this row.</summary>
    [ExcelColumn("Project Code")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Server-assigned internal project", AllowManualOverride = false)]
    public string ProjectCode { get; set; } = string.Empty;

    [ExcelColumn("Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Sum of linked claims", AllowManualOverride = false)]
    public decimal? Cost { get; set; }

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;
}

// =========================================================================
// 4. WORKSHOPS DIRECTORY TABLE ("WorkshopsTable")
// =========================================================================

[TablePolicy(PrimaryKeyHeader = "Workshop ID")]
[ExcelTable("WorkshopsTable")]
public record Workshop
{
    [ExcelColumn("Workshop ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long WorkshopID { get; set; }

    [DataList("WorkshopNameList")]
    [ExcelColumn("Workshop Name", isRequired: true)]
    public string WorkshopName { get; set; } = string.Empty;

    [DataList("WorkshopAddressList")]
    [ExcelColumn("Workshop Address")]
    public string WorkshopAddress { get; set; } = string.Empty;

    [ExcelColumn("Workshop Owner")]
    public string WorkshopOwner { get; set; } = string.Empty;

    [ExcelColumn("Workshop Primary Contact")]
    public string PrimaryContact { get; set; } = string.Empty;

    [ExcelColumn("Workshop Secondary Contact")]
    public string SecondaryContact { get; set; } = string.Empty;

    // ---- UI-only cross-table rollups from 'MaintenancesTable' (never persisted) ----
    [JsonIgnore]
    [ColumnRollup("MaintenancesTable", RollupKind.Count, "Maintenance ID", ForeignKeyHeader = "Workshop Name", LocalKeyHeader = "Workshop Name", DateProperty = "Date In")]
    [ColumnRollup("ServicesTable", RollupKind.Count, "Service ID", ForeignKeyHeader = "Workshop Name", LocalKeyHeader = "Workshop Name", DateProperty = "Service Date")]
    [ExcelColumn("Number of Vehicle Fixed")]
    public int? NumberOfVehiclesFixed { get; set; }

    [JsonIgnore]
    [ColumnRollup("MaintenancesTable", RollupKind.DistinctJoin, "Vehicle Plate", ForeignKeyHeader = "Workshop Name", LocalKeyHeader = "Workshop Name", DateProperty = "Date In")]
    [ColumnRollup("ServicesTable", RollupKind.DistinctJoin, "Vehicle Plate", ForeignKeyHeader = "Workshop Name", LocalKeyHeader = "Workshop Name", DateProperty = "Service Date")]
    [ExcelColumn("Fixed Vehicle Plates")]
    public string FixedVehiclePlates { get; set; } = string.Empty;

    [JsonIgnore]
    [ColumnRollup("MaintenancesTable", RollupKind.Sum, "Repair Total Cost", ForeignKeyHeader = "Workshop Name", LocalKeyHeader = "Workshop Name", DateProperty = "Date In")]
    [ColumnRollup("ServicesTable", RollupKind.Sum, "Cost", ForeignKeyHeader = "Workshop Name", LocalKeyHeader = "Workshop Name", DateProperty = "Service Date")]
    [ExcelColumn("Total Cost")]
    public decimal? TotalCost { get; set; }

    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

// =========================================================================
// 5. VEHICLE INSURANCE & INSURANCE COMPANIES ("InsurancesTable", "InsuranceCompaniesTable")
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Insurance Renewal ID", RequiredFileHeader = "Source File", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("InsurancesTable")]
public record VehicleInsurance : VehicleRenewalRecord, IReviewableRow
{
    [ExcelColumn("Insurance Renewal ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long InsuranceID { get; set; }

    /// <summary>Unified review state (<c>review_status</c>); existing rows default to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    // 1. Primary Mapped Column (Stored in Database)
    [ExcelColumn("Insurance Number", isRequired: true)]
    public string InsuranceNumber { get; set; } = string.Empty;

    [ExcelColumn("Insurance Company", isRequired: true)]
    [ColumnRule("InsuranceCompaniesTable[Insurance Company]", IsRequired = true)]
    [ColumnSync("Company Contact Number", "InsuranceCompaniesTable[Insurance Company]", "InsuranceCompaniesTable[Company Contact Number]")]
    [ColumnSync("Insurance Agent", "InsuranceCompaniesTable[Insurance Company]", "InsuranceCompaniesTable[Insurance Agent]")]
    public string InsuranceCompany { get; set; } = string.Empty;

    // 2. Unmapped Helper Column (UI / Display only)
    [JsonIgnore]
    [ExcelColumn("Company Contact Number")]
    [ColumnRule("InsuranceCompaniesTable[Company Contact Number]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Insurance Company", "InsuranceCompaniesTable[Company Contact Number]", "InsuranceCompaniesTable[Insurance Company]")]
    [ColumnSync("Insurance Agent", "InsuranceCompaniesTable[Company Contact Number]", "InsuranceCompaniesTable[Insurance Agent]")]
    public string CompanyContactNumber { get; set; } = string.Empty;

    // 3. Unmapped Helper Column (UI / Display only)
    [JsonIgnore]
    [ExcelColumn("Insurance Agent")]
    [ColumnRule("InsuranceCompaniesTable[Insurance Agent]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Insurance Company", "InsuranceCompaniesTable[Insurance Agent]", "InsuranceCompaniesTable[Insurance Company]")]
    [ColumnSync("Company Contact Number", "InsuranceCompaniesTable[Insurance Agent]", "InsuranceCompaniesTable[Company Contact Number]")]
    public string InsuranceAgent { get; set; } = string.Empty;

    [ExcelColumn("Insurance Type")]
    [ColumnRule("InsuranceTypeList", IsRequired = false)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Comprehensive")]
    public InsuranceType InsuranceType { get; set; } = InsuranceType.Comprehensive;

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("InsuranceStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Active")]
    [ColumnStateGuard(1, StateConditionKind.DateExpired, "Expired", "Active", "Expiry Date")]
    public InsuranceStatus Status { get; set; } = InsuranceStatus.Active;
}

[TablePolicy(PrimaryKeyHeader = "Insurance Company")]
[ExcelTable("InsuranceCompaniesTable")]
public record InsuranceCompanyRecord
{
    [DataList("InsuranceCompanyList")]
    [ExcelColumn("Insurance Company", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true)]
    public string InsuranceCompany { get; set; } = string.Empty;

    [ExcelColumn("Company Contact Number")]
    public string CompanyContactNumber { get; set; } = string.Empty;

    [ExcelColumn("Company Address")]
    public string CompanyAddress { get; set; } = string.Empty;

    [ExcelColumn("Insurance Agent")]
    public string InsuranceAgent { get; set; } = string.Empty;

    [ExcelColumn("Agent Contact Number")]
    public string AgentContactNumber { get; set; } = string.Empty;

    // ---- UI-only cross-table rollups from 'InsurancesTable' (never persisted) ----
    [JsonIgnore]
    [ColumnRollup("InsurancesTable", RollupKind.Count, "Vehicle Plate", ForeignKeyHeader = "Insurance Agent", LocalKeyHeader = "Insurance Agent")]
    [ExcelColumn("Number of Vehicles Under Agent")]
    public int? NumberOfVehiclesUnderAgent { get; set; }

    [JsonIgnore]
    [ColumnRollup("InsurancesTable", RollupKind.DistinctJoin, "Vehicle Plate", ForeignKeyHeader = "Insurance Agent", LocalKeyHeader = "Insurance Agent")]
    [ExcelColumn("Vehicle Plates Under Agent")]
    public string VehiclePlatesUnderAgent { get; set; } = string.Empty;

    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Insurance Claim ID", FileRole = FileAttachmentRole.ProofOnly, ReviewMode = ReviewMode.WorkflowStatus)]
[ExcelTable("InsuranceClaimsTable")]
public record InsuranceClaim : VehicleChildRecord
{
    [ExcelColumn("Insurance Claim ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long ClaimID { get; set; }

    [ExcelColumn("Claim Date", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly ClaimDate { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Settlement Date")]
    [ColumnDateGreaterThan("Claim Date")]
    public DateOnly? SettlementDate { get; set; }

    [ExcelColumn("Staff ID")]
    [ColumnRule("StaffIDList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff Name", "StaffIDList", "StaffShortNameList")]
    public long StaffID { get; set; }

    [JsonIgnore] // UI-only helper: derived from Staff ID
    [ExcelColumn("Staff Name")]
    [ColumnRule("StaffShortNameList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff ID", "StaffShortNameList", "StaffIDList")]
    public string StaffName { get; set; } = string.Empty;

    [ExcelColumn("Maintenance ID")]
    [ColumnRule("MaintenancesTable[Maintenance ID]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Workshop Name", "MaintenancesTable[Maintenance ID]", "MaintenancesTable[Workshop Name]")]
    [ColumnSync("Workshop Address", "MaintenancesTable[Maintenance ID]", "MaintenancesTable[Workshop Address]")]
    public long MaintenanceID { get; set; } = 0;

    [ExcelColumn("Workshop Name")]
    [ColumnRule("WorkshopsTable[Workshop Name]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Workshop Address", "WorkshopsTable[Workshop Name]", "WorkshopsTable[Workshop Address]")]
    public string WorkshopName { get; set; } = string.Empty;

    [JsonIgnore] // UI-only helper: derived from Maintenance ID / Workshop Name
    [ExcelColumn("Workshop Address")]
    [ColumnRule("WorkshopsTable[Workshop Address]", IsWarningOnly = true, IsRequired = false)]
    public string WorkshopAddress { get; set; } = string.Empty;

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("InsuranceClaimStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Pending")]
    [ColumnStateGuard(1, StateConditionKind.ColumnNotEmpty, "Settled", "Pending", "Settlement Date", SkipIfCurrentEquals = "Rejected", DisallowForcedValueWhenFalse = true)]
    public InsuranceClaimStatus Status { get; set; } = InsuranceClaimStatus.Pending;

    [ExcelColumn("Claim ID")]
    public string ClaimIds { get; set; } = string.Empty;

    /// <summary>Server-assigned 1:1 Internal Project (project_master.project_id) whose claims price this row.</summary>
    [ExcelColumn("Project Code")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Server-assigned internal project", AllowManualOverride = false)]
    public string ProjectCode { get; set; } = string.Empty;

    /// <summary>Claim-sourced (sum of linked "In" claims) or read-only legacy DB value.</summary>
    [ExcelColumn("Claim Amount")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Sum of linked In claims", AllowManualOverride = false)]
    public decimal? ClaimAmount { get; set; }

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;
}

// =========================================================================
// 6. PERMITS, ROAD TAXES, AND INSPECTIONS TABLES
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Permit ID", RequiredFileHeader = "Source File", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("PermitsTable")]
public record VehiclePermit : VehicleRenewalRecord, IReviewableRow
{
    [ExcelColumn("Permit ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long PermitID { get; set; }

    /// <summary>Unified review state (<c>review_status</c>); existing rows default to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [ExcelColumn("Permit Type")]
    [ColumnRule("VehiclePermitTypeList", IsRequired = false)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "APAD_Carrier_A")]
    public VehiclePermitType PermitType { get; set; } = VehiclePermitType.APAD_Carrier_A;

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("VehiclePermitStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Active")]
    [ColumnStateGuard(1, StateConditionKind.DateExpired, "Expired", "Active", "Expiry Date")]
    public VehiclePermitStatus Status { get; set; } = VehiclePermitStatus.Active;
}

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Road Tax ID", RequiredFileHeader = "Source File", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("RoadTaxesTable")]
public record RoadTax : VehicleRenewalRecord, IReviewableRow
{
    [ExcelColumn("Road Tax ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long RoadTaxID { get; set; }

    /// <summary>Unified review state (<c>review_status</c>); existing rows default to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [ExcelColumn("Status", isRequired: true)]
    [ColumnRule("RoadTaxStatusList", IsRequired = true)]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Active")]
    [ColumnStateGuard(1, StateConditionKind.DateExpired, "Expired", "Active", "Expiry Date")]
    public RoadTaxStatus Status { get; set; } = RoadTaxStatus.Active;
}

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Inspection ID", RequiredFileHeader = "Source File", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("InspectionsTable")]
public record Inspection : VehicleChildRecord, IReviewableRow
{
    [ExcelColumn("Inspection ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long InspectionID { get; set; }

    /// <summary>Unified review state (<c>review_status</c>); existing rows default to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [ExcelColumn("Schedule Date In")]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly ScheduleDateIn { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Date Out", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    public DateOnly DateOut { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    [ExcelColumn("Expiry Date", isRequired: true)]
    [ColumnDefault(DefaultKind.DateOffsetMonths, referenceHeader: "Date Out", offset: 6)]
    [ColumnDateGreaterThan("Date Out")]
    public DateOnly ExpiryDate { get; set; } = DateOnly.FromDateTime(DateTime.Today.AddMonths(6));

    [ExcelColumn("Claim ID")]
    public string ClaimIds { get; set; } = string.Empty;

    /// <summary>Server-assigned 1:1 Internal Project (project_master.project_id) whose claims price this row.</summary>
    [ExcelColumn("Project Code")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Server-assigned internal project", AllowManualOverride = false)]
    public string ProjectCode { get; set; } = string.Empty;

    [ExcelColumn("Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnOrigin(DataOriginKind.Derived, Detail = "Sum of linked claims", AllowManualOverride = false)]
    public decimal? Amount { get; set; }

    [ExcelColumn("Status")]
    [ColumnRule("InspectionStatusList")]
    [ColumnDefault(DefaultKind.Literal, literalValue: "Scheduled")]
    [ColumnStateGuard(1, StateConditionKind.DateExpired, "Expired", "Completed", "Expiry Date", SkipIfCurrentEquals = "Failed", DisallowForcedValueWhenFalse = true)]
    [ColumnStateGuard(2, StateConditionKind.DateReached, "Completed", "Scheduled", "Date Out", SkipIfCurrentEquals = "Failed", DisallowForcedValueWhenFalse = true)]
    public InspectionStatus Status { get; set; } = InspectionStatus.Scheduled;

    [ExcelColumn("Address")]
    public string Address { get; set; } = string.Empty;

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Source File")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SourceFileDisplay { get; set; } = string.Empty;

    [JsonIgnore]
    public long? SourceFileId { get; set; }

    [JsonIgnore]
    public string SourceFileName { get; set; } = string.Empty;
}

// =========================================================================
// 7. ODOMETER LOGS & FUEL CARDS ("OdometersTable", "FuelCardsTable")
// =========================================================================

[TablePolicy(IsAdditive = true, HistoryGuard = true, PrimaryKeyHeader = "Fuel Transaction ID", RequiredFileHeader = "Source File", FileRole = FileAttachmentRole.DataSource, ReviewMode = ReviewMode.ApprovableRejectable)]
[ExcelTable("OdometersTable")]
public record OdometerLog : VehicleChildRecord, IReviewableRow
{
    [ExcelColumn("Fuel Transaction ID", isRequired: true)]
    [ColumnDefault(DefaultKind.AutoIncrement)]
    public long OdometerID { get; set; }

    /// <summary>Unified review state (<c>review_status</c>); existing rows default to Approved. Optional column: templates without it still bind.</summary>
    [ExcelColumn("Review Status")]
    [ColumnRule("ReviewStatusList", IsRequired = false)]
    public ReviewStatus ReviewStatus { get; set; } = ReviewStatus.Approved;

    public string ReviewReason { get; set; } = string.Empty;
    public string ReviewedBy { get; set; } = string.Empty;
    public DateTime? ReviewedAt { get; set; }

    [ExcelColumn("Date", isRequired: true)]
    [ColumnDefault(DefaultKind.Today)]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public DateOnly Date { get; set; } = DateOnly.FromDateTime(DateTime.Today);

    // 1. Stored Primary Foreign Key
    [ExcelColumn("Staff ID")]
    [ColumnRule("StaffIDList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff Name", "StaffIDList", "StaffShortNameList")]
    public long StaffID { get; set; } = 0;

    // 2. Unmapped Helper Column (Two-Way Auto-Evaluated in Excel)
    [JsonIgnore]
    [ExcelColumn("Staff Name")]
    [ColumnRule("StaffShortNameList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Staff ID", "StaffShortNameList", "StaffIDList")]
    public string StaffName { get; set; } = string.Empty;

    [ExcelColumn("Project")]
    [ColumnRule("ProjectIDList", IsRequired = false, IsWarningOnly = true)]
    public string Project { get; set; } = string.Empty;

    [ColumnRollup("OdometersTable", RollupKind.PriorMax, "Current Odometer", ForeignKeyHeader = "Vehicle Plate", LocalKeyHeader = "Vehicle Plate", DateProperty = "Date", Mode = CalculationMode.Always)]
    [ExcelColumn("Odometer Before")]
    public decimal? OdometerBefore { get; set; }

    [ExcelColumn("Current Odometer", isRequired: true)]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public decimal CurrentOdometer { get; set; } = 0m;

    [JsonIgnore]
    [ExcelColumn("Odometer Difference")]
    [ColumnCalculate("IF([Current Odometer] > [Odometer Before], MIN([Current Odometer] - [Odometer Before], IF(IS_HOUR_METER([Vehicle Type]), 50, 1000)), 0)", DecimalPlaces = 1)]
    public decimal? OdometerDifference { get; set; }

    [ExcelColumn("Fuel Card Number")]
    [ColumnRule("FuelCardsTable[Fuel Card Number]", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Fuel Company", "FuelCardsTable[Fuel Card Number]", "FuelCardsTable[Fuel Company Names]")]
    [ColumnSync("Card Owner", "FuelCardsTable[Fuel Card Number]", "FuelCardsTable[Card Owner Name]")]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public string FuelCardNumber { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Card Owner")]
    [ColumnRule(IsRequired = false, IsWarningOnly = true)]
    public string CardOwner { get; set; } = string.Empty;

    [ExcelColumn("Fuel Company")]
    [ColumnRule("FuelCompanyNamesTable[Fuel Company Names]", IsRequired = false, IsWarningOnly = true)]
    public string FuelCompany { get; set; } = string.Empty;

    [ExcelColumn("Station Name")]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public string StationName { get; set; } = string.Empty;

    [ExcelColumn("Receipt Number")]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public string ReceiptNumber { get; set; } = string.Empty;

    [ExcelColumn("Fuel Type")]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public string FuelType { get; set; } = string.Empty;

    [ExcelColumn("Price at Fueling")]
    [ColumnFormat(ColumnFormatKind.PricePerLiter)]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public decimal PriceAtFueling { get; set; } = 0.00m;

    [ExcelColumn("Fuel Amount")]
    [ColumnFormat(ColumnFormatKind.Liters)]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public decimal FuelAmount { get; set; } = 0.00m;

    [ExcelColumn("Transaction Amount")]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public decimal Amount { get; set; } = 0.00m;

    [ExcelColumn("Time")]
    [ColumnFromFile("Source File", FileExtractors.FuelStatementImport)]
    public string Time { get; set; } = string.Empty;

    [ExcelColumn("Remarks")]
    public string Remarks { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Source File")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string SourceFileDisplay { get; set; } = string.Empty;

    [JsonIgnore]
    public long? SourceFileId { get; set; }

    [JsonIgnore]
    public string SourceFileName { get; set; } = string.Empty;
}

[TablePolicy(PrimaryKeyHeader = "Fuel Card Number")]
[ExcelTable("FuelCardsTable")]
public record FuelCardRecord
{
    [DataList("FuelCardNumberList")]
    [ExcelColumn("Fuel Card Number", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true)]
    public string FuelCardNumber { get; set; } = string.Empty;

    [ExcelColumn("Fuel Company Names")]
    [ColumnRule("FuelCompanyNamesTable[Fuel Company Names]", IsRequired = true)]
    public string FuelCompanyName { get; set; } = string.Empty;

    [ExcelColumn("Card Owner ID")]
    [ColumnRule("StaffIDList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Card Owner Name", "StaffIDList", "StaffShortNameList")]
    public string CardOwnerID { get; set; } = string.Empty;

    [JsonIgnore]
    [ExcelColumn("Card Owner Name")]
    [ColumnRule("StaffShortNameList", IsRequired = false, IsWarningOnly = true)]
    [ColumnSync("Card Owner ID", "StaffShortNameList", "StaffIDList")]
    public string CardOwnerName { get; set; } = string.Empty;

    [ExcelColumn("Vehicle Plate")]
    [ColumnRule("AllVehiclesTable[Vehicle Plate]", IsRequired = false, IsWarningOnly = true, Transform = TransformKind.UpperCase)]
    public string VehiclePlate { get; set; } = string.Empty;

    [ExcelColumn("Password")]
    [ColumnRule(IsRequired = false)]
    public string Password { get; set; } = string.Empty;

    [JsonIgnore]
    public DateTime? ServerUpdatedAt { get; set; }
}

[TablePolicy(PrimaryKeyHeader = "Fuel Company Names")]
[ExcelTable("FuelCompanyNamesTable")]
public record FuelCompanyNameRecord
{
    [DataList("FuelCompanyNameList")]
    [ExcelColumn("Fuel Company Names", isRequired: true)]
    [ColumnRule(IsRequired = true, IsUnique = true)]
    public string FuelCompanyName { get; set; } = string.Empty;
}

// =========================================================================
// 8. VEHICLE SUMMARY (read-only "VehicleSummaryTable"; never saved)
// =========================================================================

[ColumnOrigin(DataOriginKind.Derived, Detail = "VehicleManager summary mapper", AllowManualOverride = false)]
[TablePolicy(IsPersisted = false)]
[ExcelTable("VehicleSummaryTable")]
public record VehicleSummaryRow
{
    [ExcelColumn("Date")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public DateOnly Date { get; set; }

    [ExcelColumn("Status")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public VehicleStatus Status { get; set; } = VehicleStatus.Active;

    [ExcelColumn("Driven By")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string DrivenBy { get; set; } = string.Empty;

    [ExcelColumn("Used At")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    public string UsedAt { get; set; } = string.Empty;

    [ExcelColumn("Odometer Used")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.OdometerDynamic)]
    public decimal? OdometerUsed { get; set; }

    [ExcelColumn("Fuel Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? FuelCost { get; set; }

    [ExcelColumn("Service Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? ServiceCost { get; set; }

    [ExcelColumn("Maintenance Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? MaintenanceCost { get; set; }

    [ExcelColumn("Insurance Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? InsuranceCost { get; set; }

    [ExcelColumn("Permit Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? PermitCost { get; set; }

    [ExcelColumn("Road Tax and Inspection Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? RoadTaxAndInspectionCost { get; set; }

    [ExcelColumn("Insurance Claim")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? InsuranceClaimAmount { get; set; }

    [ExcelColumn("Other Claim Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? OtherClaimCost { get; set; }

    [ColumnCalculate("[Fuel Cost] + [Service Cost] + [Maintenance Cost] + [Insurance Cost] + [Permit Cost] + [Road Tax and Inspection Cost] + [Other Claim Cost] + IF([Insurance Claim] > 0, -[Insurance Claim], null)")]
    [ExcelColumn("Total Cost")]
    [ColumnRule(IsRequired = false, IsReadOnly = true)]
    [ColumnFormat(ColumnFormatKind.Currency)]
    public decimal? TotalCost { get; set; }
}