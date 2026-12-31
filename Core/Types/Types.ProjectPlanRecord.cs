namespace SKSB_App.Core.Types;

using System;
using System.Collections.Generic;

// ===========================================================================
// PROJECT PLANNER DTOs (public.plan_* tables) + CAPACITY PREDICTION MODELS
// Dapper maps snake_case columns to these PascalCase properties
// (Dapper.DefaultTypeMap.MatchNamesWithUnderscores = true). Enum values are
// parsed case-insensitively (e.g. DB 'excel' -> PlanSource.Excel).
// DB writers: pass enums via .ToString() (CLAUDE.md §4); timestamps are DateTime (Npgsql 8 + Dapper).
// ===========================================================================

// ---- Enums (match CHECK constraints in project_planner_schema.sql) ----

/// <summary>Lifecycle status of a plan project.</summary>
public enum PlanProjectStatus { Draft, Proposed, Under_Review, Approved, Active, Completed, Rejected, Cancelled }

/// <summary>Plan priority.</summary>
public enum PlanPriority { Urgent, Standard, Flexible }

/// <summary>Origin of a plan proposal.</summary>
public enum PlanSource { Excel, Telegram, Ai }

/// <summary>Scenario flavour.</summary>
public enum PlanScenarioType { Balanced, Fast_Track, Gentle, Custom }

/// <summary>Phase execution status.</summary>
public enum PlanPhaseStatus { Planned, Active, Completed, Blocked }

/// <summary>Computed impact level.</summary>
public enum PlanImpactLevel { Low, Moderate, High, Critical }

/// <summary>Resource category for allocations.</summary>
public enum PlanResourceType { Skill, Vehicle, Staff, Tool }

/// <summary>Soft (tentative) or Hard (committed) reservation.</summary>
public enum PlanReservationMode { Soft, Hard }

/// <summary>Scope of a capacity setting.</summary>
public enum PlanCapacityScope { Global, Skill, Vehicle }

// ---- JSON payload items ----

/// <summary>Skill requirement item stored in JSONB (<c>[{skill, headcount}]</c>).</summary>
public sealed record PlanSkillRequirement(string Skill, decimal Headcount);

/// <summary>Vehicle requirement item stored in JSONB (<c>[{vehicle_type, count}]</c>).</summary>
public sealed record PlanVehicleRequirement(string VehicleType, int Count);

/// <summary>Phase template item stored in JSONB (<c>[{phase_order, name, pct_duration}]</c>).</summary>
public sealed record PlanPhaseTemplateItem(int PhaseOrder, string Name, decimal PctDuration);

// ---- DB table DTOs ----

/// <summary><c>public.plan_templates</c>.</summary>
public record PlanTemplateRecord
{
    public long TemplateId { get; set; }
    public string TemplateCode { get; set; } = string.Empty;
    public string TemplateName { get; set; } = string.Empty;
    public string Category { get; set; } = "Internal";
    public string Description { get; set; } = string.Empty;
    public decimal DefaultManDays { get; set; } = 1m;
    public int DefaultDurationDays { get; set; } = 1;
    public int DefaultDaysPerWeek { get; set; } = 5;
    /// <summary>Raw JSONB: <c>[{skill, headcount}]</c>.</summary>
    public string DefaultSkills { get; set; } = "[]";
    /// <summary>Raw JSONB: <c>[{vehicle_type, count}]</c>.</summary>
    public string DefaultVehicles { get; set; } = "[]";
    public decimal DefaultOfficeHours { get; set; }
    /// <summary>Raw JSONB: <c>[{phase_order, name, pct_duration}]</c>.</summary>
    public string DefaultPhases { get; set; } = "[]";
    public bool IsActive { get; set; } = true;
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
}

/// <summary><c>public.plan_projects</c>.</summary>
public record PlanProjectRecord
{
    public long PlanId { get; set; }
    public string? ProjectId { get; set; }
    public long? TemplateId { get; set; }
    public string Title { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public string Location { get; set; } = string.Empty;
    public PlanProjectStatus Status { get; set; } = PlanProjectStatus.Draft;
    public PlanPriority Priority { get; set; } = PlanPriority.Standard;
    public PlanSource Source { get; set; } = PlanSource.Excel;
    public long? ProposedByStaffId { get; set; }
    public long? OwnerStaffId { get; set; }
    public string PicName { get; set; } = string.Empty;
    public bool IsStoreVisible { get; set; } = true;
    public string StoreDirections { get; set; } = string.Empty;
    public long? ActiveScenarioId { get; set; }
    public DateOnly? TargetStartDate { get; set; }
    public DateOnly? TargetEndDate { get; set; }
    public decimal? ImpactScore { get; set; }
    public PlanImpactLevel? ImpactLevel { get; set; }
    public decimal EstimatedCost { get; set; }
    public long? ApprovedByStaffId { get; set; }
    public DateTime? ApprovedAt { get; set; }
    public string? RejectionReason { get; set; }
    /// <summary>Raw JSONB attachment references.</summary>
    public string Attachments { get; set; } = "[]";
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
}

/// <summary><c>public.plan_scenarios</c>.</summary>
public record PlanScenarioRecord
{
    public long ScenarioId { get; set; }
    public long PlanId { get; set; }
    public string ScenarioName { get; set; } = string.Empty;
    public PlanScenarioType ScenarioType { get; set; } = PlanScenarioType.Custom;
    public DateOnly StartDate { get; set; }
    public DateOnly EndDate { get; set; }
    public int DaysPerWeek { get; set; } = 5;
    public bool OtAllowed { get; set; }
    public bool SubconFlag { get; set; }
    public bool UseDedicatedTeam { get; set; }
    public string OverridesJson { get; set; } = "{}";
    public decimal? ImpactScore { get; set; }
    public PlanImpactLevel? ImpactLevel { get; set; }
    public string ImpactBreakdownJson { get; set; } = "{}";
    public bool IsSelected { get; set; }
    public string Notes { get; set; } = string.Empty;
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
}

/// <summary><c>public.plan_phases</c>.</summary>
public record PlanPhaseRecord
{
    public long PhaseId { get; set; }
    public long ScenarioId { get; set; }
    public int PhaseOrder { get; set; } = 1;
    public string PhaseName { get; set; } = string.Empty;
    /// <summary>Surfaced to Store Workers while the phase is active.</summary>
    public string Instructions { get; set; } = string.Empty;
    public DateOnly StartDate { get; set; }
    public DateOnly EndDate { get; set; }
    public int DurationDays { get; set; } = 1;
    public long? DependsOnPhaseId { get; set; }
    public string RequiredSkills { get; set; } = "[]";
    public string RequiredVehicles { get; set; } = "[]";
    public decimal OfficeHours { get; set; }
    public PlanPhaseStatus Status { get; set; } = PlanPhaseStatus.Planned;
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
}

/// <summary><c>public.plan_resource_allocations</c>.</summary>
public record PlanResourceAllocationRecord
{
    public long AllocationId { get; set; }
    public long PlanId { get; set; }
    public long? ScenarioId { get; set; }
    public long? PhaseId { get; set; }
    public DateOnly AllocationDate { get; set; }
    public PlanResourceType ResourceType { get; set; } = PlanResourceType.Skill;
    public string ResourceKey { get; set; } = string.Empty;
    public decimal Quantity { get; set; } = 1m;
    public PlanReservationMode ReservationMode { get; set; } = PlanReservationMode.Soft;
    public DateTime CreatedAt { get; set; }
}

/// <summary><c>public.plan_capacity_settings</c>.</summary>
public record PlanCapacitySettingRecord
{
    public long SettingId { get; set; }
    public PlanCapacityScope ResourceType { get; set; } = PlanCapacityScope.Global;
    public string ResourceKey { get; set; } = "DEFAULT";
    public int RollingWindowDays { get; set; } = 60;
    public decimal UrgentJobBufferPct { get; set; }
    public decimal? ManualBufferOverride { get; set; }
    public decimal MaxUtilisationPct { get; set; } = 85m;
    public string ImpactWeightsJson { get; set; } = "{}";
    public string Notes { get; set; } = string.Empty;
    public long? UpdatedByStaffId { get; set; }
    public DateTime UpdatedAt { get; set; }
}

// ---- Prediction input / output ----

/// <summary>Worker snapshot used for skill-supply calculation.</summary>
public record WorkerCapacityProfile
{
    public long StaffID { get; set; }
    public string StaffName { get; set; } = "";
    public string PrimarySkill { get; set; } = "";
    public IReadOnlyList<string> LicensedSkills { get; set; } = Array.Empty<string>();
    public IReadOnlyList<string> OtherSkills { get; set; } = Array.Empty<string>();
    public IReadOnlyList<string> BlacklistedSkills { get; set; } = Array.Empty<string>();
    public bool IsActive { get; set; } = true;
}

/// <summary>Vehicle snapshot used for vehicle-supply calculation.</summary>
public record VehicleCapacityProfile
{
    public string VehiclePlate { get; set; } = "";
    public string VehicleType { get; set; } = "";
    public bool IsAvailable { get; set; } = true;
}

/// <summary>Input for <c>CapacityPredictor.Predict</c>.</summary>
public record CapacityPredictionInput
{
    public DateOnly StartDate { get; set; }
    public int HorizonDays { get; set; } = 90;
    public IReadOnlyList<WorkerCapacityProfile> Workers { get; set; } = Array.Empty<WorkerCapacityProfile>();
    public IReadOnlyList<VehicleCapacityProfile> Vehicles { get; set; } = Array.Empty<VehicleCapacityProfile>();
    public IReadOnlyList<StaffLeaveEntry> Leaves { get; set; } = Array.Empty<StaffLeaveEntry>();
    public IReadOnlyList<PublicHolidayRecord> PublicHolidays { get; set; } = Array.Empty<PublicHolidayRecord>();
    public IReadOnlyList<DailyProjectSchedule> HistoricalSchedules { get; set; } = Array.Empty<DailyProjectSchedule>();
    public IReadOnlyList<PlanResourceAllocationRecord> CommittedAllocations { get; set; } = Array.Empty<PlanResourceAllocationRecord>();
    public IReadOnlyList<PlanCapacitySettingRecord> CapacitySettings { get; set; } = Array.Empty<PlanCapacitySettingRecord>();
    public IReadOnlyList<string>? TrackedSkills { get; set; }
    public IReadOnlyList<string>? TrackedVehicleTypes { get; set; }
    /// <summary>Last historical day included in the rolling window; defaults to <c>StartDate - 1</c>.</summary>
    public DateOnly? HistoricalAsOfDate { get; set; }
    public IReadOnlySet<DayOfWeek>? NonWorkingDaysOfWeek { get; set; }
}

/// <summary>One (date, resource) capacity row.</summary>
public record DailyResourceCapacityPoint
{
    public DateOnly Date { get; set; }
    public PlanResourceType ResourceType { get; set; }
    public string ResourceKey { get; set; } = string.Empty;
    public bool IsPublicHoliday { get; set; }
    public bool IsNonWorkingDay { get; set; }
    public decimal TotalSupply { get; set; }
    public decimal LeaveCount { get; set; }
    public decimal AvailableSupply { get; set; }
    public decimal CommittedHardDemand { get; set; }
    public decimal CommittedSoftDemand { get; set; }
    public decimal RollingUrgentJobBuffer { get; set; }
    public decimal UrgentJobBuffer { get; set; }
    public bool UsedManualBufferOverride { get; set; }
    /// <summary><c>AvailableSupply - CommittedHardDemand - UrgentJobBuffer</c>.</summary>
    public decimal NetAvailable { get; set; }
    /// <summary><c>AvailableSupply - Hard - Soft - UrgentJobBuffer</c>.</summary>
    public decimal ProjectedNetAvailable { get; set; }
    public decimal UtilisationPct { get; set; }
    public decimal MaxUtilisationPct { get; set; }
    public bool IsOverCapacity { get; set; }
}

/// <summary>Result of a capacity forecast.</summary>
public record CapacityForecastSummary
{
    public DateOnly StartDate { get; set; }
    public DateOnly EndDate { get; set; }
    public int HorizonDays { get; set; }
    public IReadOnlyList<DailyResourceCapacityPoint> Points { get; set; } = Array.Empty<DailyResourceCapacityPoint>();
    /// <summary>Keyed <c>"{ResourceType}:{ResourceKey}"</c>.</summary>
    public IReadOnlyDictionary<string, decimal> RollingBufferByResource { get; set; } = new Dictionary<string, decimal>();
    public int OverCapacityPointCount { get; set; }
    public int PublicHolidayCount { get; set; }
}
