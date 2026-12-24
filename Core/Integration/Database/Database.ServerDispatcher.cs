namespace SKSB_App.Core.Integration.Database;

using System.Globalization;
using System.Text;
using Dapper;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Types;

public static partial class ServerDispatcher
{
    private static readonly PostgreSqlService Db = new();

    // =========================================================================
    // 1. UNIFIED DISPATCH ROUTER
    // =========================================================================
    public static void Dispatch<T>(T data)
    {
        switch (data)
        {
            // Staff Manager
            case IEnumerable<StaffRecord> staffBatch:
                PersistStaff(staffBatch.ToList(), isFullBatch: true);
                break;

            // Schedule Manager (one working date + reference tables)
            case ScheduleRecord schedule:
                PersistSchedule(schedule);
                break;

            // Standalone Child Entity Collections
            case IEnumerable<SkillLicenseType> sTypes:
                PersistSkillLicenseTypes(sTypes);
                break;
        }
    }

    // =========================================================================
    // 2. VEHICLE MANAGER PERSISTENCE
    // =========================================================================
    // History-preserving: vehicles, their child rows and the auxiliary directories are never hard-deleted. Vehicles
    // are retired via Sold Date / Status; child rows accumulate as history; lookup tables are append-only.

    /// <summary>Set once the vehicle schema migrations ran and the vehicle sequences were synced in this process.</summary>
    private static volatile bool _vehicleSchemaEnsured;

    /// <summary>Expiry dates of 1900 or earlier (0001-01-01 sentinels) are saved as NULL.</summary>
    private static DateOnly? ValidExpiry(DateOnly? d) => d.HasValue && d.Value.Year > 1900 ? d : null;

    private static string NormalizePlate(string? plate) => (plate ?? string.Empty).Trim().ToUpperInvariant();
    private static DateTime ToDbDate(DateOnly d) => d.ToDateTime(TimeOnly.MinValue);
    private static DateTime? ToDbDateN(DateOnly? d) => d.HasValue ? d.Value.ToDateTime(TimeOnly.MinValue) : null;
    private static decimal RoundOdo(decimal v) => Math.Round(v, 1);
    private static decimal? RoundOdo(decimal? v) => v.HasValue ? Math.Round(v.Value, 1) : null;

    private static bool IsValidVehicle(VehicleRecord v) => !string.IsNullOrWhiteSpace(v.VehiclePlate);
    private static bool IsValidVehicleChild(VehicleChildRecord c) => !string.IsNullOrWhiteSpace(c.VehiclePlate);
    private static bool IsValidWorkshop(Workshop w) => !string.IsNullOrWhiteSpace(w.WorkshopName);
    private static bool IsValidInsuranceCompany(InsuranceCompanyRecord c) => !string.IsNullOrWhiteSpace(c.InsuranceCompany);
    private static bool IsValidFuelCard(FuelCardRecord c) => !string.IsNullOrWhiteSpace(c.FuelCardNumber);

    // -------------------------------------------------------------------------
    // 2a. IDEMPOTENT SCHEMA MIGRATIONS & FORWARD-ONLY SEQUENCES
    // -------------------------------------------------------------------------
    /// <summary>Server-assigned PK sequences (new rows always take <c>nextval</c>, so concurrent users never collide).</summary>
    private static readonly (string Table, string IdColumn, string Sequence)[] VehicleSequences =
    {
        ("vehicle_maintenance", "maintenance_id", "vehicle_maintenance_maintenance_id_seq"),
        ("vehicle_services", "service_id", "vehicle_services_service_id_seq"),
        ("vehicle_road_taxes", "road_tax_id", "vehicle_road_taxes_road_tax_id_seq"),
        ("vehicle_inspections", "inspection_id", "vehicle_inspections_inspection_id_seq"),
        ("vehicle_permits", "permit_id", "vehicle_permits_permit_id_seq"),
        ("vehicle_insurances", "insurance_id", "vehicle_insurances_insurance_id_seq"),
        ("vehicle_insurance_claims", "claim_id", "vehicle_insurance_claims_claim_id_seq"),
        ("vehicle_odometers", "odometer_id", "vehicle_odometers_odometer_id_seq"),
        ("vehicle_workshops", "workshop_id", "vehicle_workshops_workshop_id_seq")
    };

    private static readonly string[] VehicleConcurrencyTables =
    {
        "vehicle_master", "vehicle_maintenance", "vehicle_services", "vehicle_road_taxes", "vehicle_inspections", "vehicle_permits",
        "vehicle_insurances", "vehicle_insurance_claims", "vehicle_odometers",
        "vehicle_workshops", "vehicle_insurance_companies", "vehicle_fuel_cards"
    };

    /// <summary>
    /// Idempotent migration: legacy vehicle columns / tables, an <c>updated_at</c> concurrency column on every vehicle
    /// table, and the child PK sequences moved forward past existing PKs (never backwards, so in-flight
    /// <c>nextval</c> values from other sessions stay unique). Runs once per process; returns true when it ran.
    /// </summary>
    private static bool EnsureVehicleSchemaAndSequences(System.Data.IDbConnection conn, System.Data.IDbTransaction trans)
    {
        if (_vehicleSchemaEnsured) return false;

        conn.Execute(@"
CREATE TABLE IF NOT EXISTS vehicle_insurance_claims (
    claim_id        BIGINT PRIMARY KEY,
    claim_date      DATE NOT NULL,
    settlement_date DATE NULL,
    vehicle_plate   VARCHAR(32) NOT NULL,
    vehicle_type    VARCHAR(64) DEFAULT '',
    staff_id        BIGINT NULL,
    maintenance_id  BIGINT NULL,
    workshop_name   VARCHAR(256) DEFAULT '',
    status          VARCHAR(32) NOT NULL DEFAULT 'Pending',
    claim_amount    NUMERIC(14,2) NULL,
    remarks         TEXT DEFAULT '',
    updated_at      TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);", transaction: trans);

        // Routine multi-cycle servicing (split out of vehicle_maintenance).
        conn.Execute(@"
CREATE TABLE IF NOT EXISTS vehicle_services (
    service_id            BIGINT PRIMARY KEY,
    vehicle_plate         VARCHAR(32) NOT NULL,
    service_category      VARCHAR(64) NOT NULL DEFAULT 'General_Service',
    service_date          DATE NOT NULL,
    odometer_at_service   NUMERIC(12,1) NULL,
    next_service_odometer NUMERIC(12,1) NULL,
    next_service_date     DATE NULL,
    workshop_name         VARCHAR(256) DEFAULT '',
    workshop_address      TEXT DEFAULT '',
    status                VARCHAR(32) NOT NULL DEFAULT 'Completed',
    cost                  NUMERIC(14,2) NULL,
    remarks               TEXT DEFAULT '',
    created_at            TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at            TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);", transaction: trans);

        // Odometers / engine-hour meters carry 1 decimal place (NUMERIC(12,1)).
        conn.Execute(@"
DO $$
BEGIN
    IF EXISTS (SELECT 1 FROM information_schema.columns WHERE table_name = 'vehicle_master' AND column_name = 'current_odometer' AND data_type = 'integer') THEN
        ALTER TABLE vehicle_master ALTER COLUMN current_odometer TYPE NUMERIC(12,1) USING current_odometer::numeric(12,1);
    END IF;
    IF EXISTS (SELECT 1 FROM information_schema.columns WHERE table_name = 'vehicle_maintenance' AND column_name = 'odometer_in' AND data_type = 'integer') THEN
        ALTER TABLE vehicle_maintenance ALTER COLUMN odometer_in TYPE NUMERIC(12,1) USING odometer_in::numeric(12,1);
        ALTER TABLE vehicle_maintenance ALTER COLUMN odometer_out TYPE NUMERIC(12,1) USING odometer_out::numeric(12,1);
    END IF;
    IF EXISTS (SELECT 1 FROM information_schema.columns WHERE table_name = 'vehicle_odometers' AND column_name = 'current_odometer' AND data_type = 'integer') THEN
        ALTER TABLE vehicle_odometers ALTER COLUMN odometer_before TYPE NUMERIC(12,1) USING odometer_before::numeric(12,1);
        ALTER TABLE vehicle_odometers ALTER COLUMN current_odometer TYPE NUMERIC(12,1) USING current_odometer::numeric(12,1);
    END IF;
END $$;", transaction: trans);

        // No 10-year placeholder expiry defaults; Workshop Address / fuel columns.
        conn.Execute(@"
ALTER TABLE vehicle_master ALTER COLUMN road_tax_expiry DROP DEFAULT;
ALTER TABLE vehicle_master ALTER COLUMN inspection_expiry DROP DEFAULT;
ALTER TABLE vehicle_maintenance ADD COLUMN IF NOT EXISTS workshop_address TEXT DEFAULT '';
ALTER TABLE vehicle_odometers ADD COLUMN IF NOT EXISTS time VARCHAR(16) DEFAULT '';
ALTER TABLE vehicle_odometers ADD COLUMN IF NOT EXISTS fuel_type VARCHAR(64) DEFAULT '';
ALTER TABLE vehicle_odometers ADD COLUMN IF NOT EXISTS price_at_fueling NUMERIC(12,4) DEFAULT 0;
ALTER TABLE vehicle_odometers ADD COLUMN IF NOT EXISTS fuel_amount NUMERIC(12,4) DEFAULT 0;
ALTER TABLE vehicle_odometers ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
ALTER TABLE vehicle_odometers ADD COLUMN IF NOT EXISTS source_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE vehicle_insurances ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
ALTER TABLE vehicle_insurances ADD COLUMN IF NOT EXISTS source_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE vehicle_permits ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
ALTER TABLE vehicle_permits ADD COLUMN IF NOT EXISTS source_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE vehicle_road_taxes ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
ALTER TABLE vehicle_road_taxes ADD COLUMN IF NOT EXISTS source_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE vehicle_inspections ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
ALTER TABLE vehicle_inspections ADD COLUMN IF NOT EXISTS source_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE vehicle_master ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
ALTER TABLE vehicle_master ADD COLUMN IF NOT EXISTS source_file_name VARCHAR(255) NOT NULL DEFAULT '';
ALTER TABLE vehicle_fuel_cards ADD COLUMN IF NOT EXISTS vehicle_plate VARCHAR(32) NOT NULL DEFAULT '';
ALTER TABLE vehicle_fuel_cards ADD COLUMN IF NOT EXISTS password VARCHAR(64) NOT NULL DEFAULT '';
ALTER TABLE vehicle_odometers ALTER COLUMN staff_id DROP NOT NULL;
ALTER TABLE vehicle_odometers ALTER COLUMN staff_id DROP DEFAULT;
ALTER TABLE vehicle_insurance_claims ALTER COLUMN staff_id DROP NOT NULL;
ALTER TABLE vehicle_insurance_claims ALTER COLUMN staff_id DROP DEFAULT;
ALTER TABLE vehicle_insurance_claims ALTER COLUMN maintenance_id DROP NOT NULL;
ALTER TABLE vehicle_insurance_claims ALTER COLUMN maintenance_id DROP DEFAULT;
ALTER TABLE vehicle_inspections ALTER COLUMN amount DROP NOT NULL;
ALTER TABLE vehicle_inspections ALTER COLUMN amount DROP DEFAULT;
ALTER TABLE vehicle_road_taxes ALTER COLUMN amount DROP NOT NULL;
ALTER TABLE vehicle_road_taxes ALTER COLUMN amount DROP DEFAULT;
ALTER TABLE vehicle_permits ALTER COLUMN amount DROP NOT NULL;
ALTER TABLE vehicle_permits ALTER COLUMN amount DROP DEFAULT;
ALTER TABLE vehicle_insurances ALTER COLUMN amount DROP NOT NULL;
ALTER TABLE vehicle_insurances ALTER COLUMN amount DROP DEFAULT;
ALTER TABLE vehicle_insurance_claims ALTER COLUMN claim_amount DROP NOT NULL;
ALTER TABLE vehicle_insurance_claims ALTER COLUMN claim_amount DROP DEFAULT;", transaction: trans);

        // Claim-sourced costing: multi-select Claim Manager links (canonical "7, 9, 12").
        conn.Execute(@"
ALTER TABLE vehicle_master ADD COLUMN IF NOT EXISTS bought_claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_master ADD COLUMN IF NOT EXISTS sold_claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_maintenance ADD COLUMN IF NOT EXISTS claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_services ADD COLUMN IF NOT EXISTS claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_road_taxes ADD COLUMN IF NOT EXISTS claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_inspections ADD COLUMN IF NOT EXISTS claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_permits ADD COLUMN IF NOT EXISTS claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_insurances ADD COLUMN IF NOT EXISTS claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_insurance_claims ADD COLUMN IF NOT EXISTS claim_ids TEXT NOT NULL DEFAULT '';
ALTER TABLE vehicle_maintenance ADD COLUMN IF NOT EXISTS project_code VARCHAR(64) NOT NULL DEFAULT '';
ALTER TABLE vehicle_services ADD COLUMN IF NOT EXISTS project_code VARCHAR(64) NOT NULL DEFAULT '';
ALTER TABLE vehicle_road_taxes ADD COLUMN IF NOT EXISTS project_code VARCHAR(64) NOT NULL DEFAULT '';
ALTER TABLE vehicle_inspections ADD COLUMN IF NOT EXISTS project_code VARCHAR(64) NOT NULL DEFAULT '';
ALTER TABLE vehicle_permits ADD COLUMN IF NOT EXISTS project_code VARCHAR(64) NOT NULL DEFAULT '';
ALTER TABLE vehicle_insurances ADD COLUMN IF NOT EXISTS project_code VARCHAR(64) NOT NULL DEFAULT '';
ALTER TABLE vehicle_insurance_claims ADD COLUMN IF NOT EXISTS project_code VARCHAR(64) NOT NULL DEFAULT '';", transaction: trans);

        foreach (var table in VehicleConcurrencyTables)
            conn.Execute($"ALTER TABLE {table} ADD COLUMN IF NOT EXISTS updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP;", transaction: trans);

        foreach (var (table, idColumn, sequence) in VehicleSequences)
        {
            conn.Execute($"CREATE SEQUENCE IF NOT EXISTS {sequence};", transaction: trans);
            conn.Execute($@"
                SELECT setval('{sequence}',
                    GREATEST(COALESCE((SELECT MAX({idColumn}) FROM {table}), 0),
                             (SELECT last_value FROM {sequence}), 1),
                    (SELECT COUNT(*) > 0 FROM {table}) OR (SELECT is_called FROM {sequence}));", transaction: trans);
        }

        return true;
    }

    // -------------------------------------------------------------------------
    // 2b. ROW PARAMETER MODELS (DateOnly projected to DateTime; odometers rounded to 1 decimal place)
    // -------------------------------------------------------------------------
    private static object ToVehicleMasterParams(VehicleRecord v, DateTime? expectedUpdatedAt = null)
    {
        var d = v.VehicleDetail ?? new VehicleDetail();
        DateOnly? roadTaxExpiry = ValidExpiry(d.RoadTaxExpiry ?? (v.RoadTaxes ?? new List<RoadTax>()).OrderByDescending(r => r.ExpiryDate).FirstOrDefault()?.ExpiryDate);
        DateOnly? inspectionExpiry = ValidExpiry(d.InspectionExpiry ?? (v.Inspections ?? new List<Inspection>()).OrderByDescending(i => i.ExpiryDate).FirstOrDefault()?.ExpiryDate);
        return new
        {
            VehiclePlate = NormalizePlate(v.VehiclePlate),
            Vin = d.VIN ?? string.Empty,
            VehicleType = d.Type.ToString(),
            Brand = d.Brand ?? string.Empty,
            Model = d.Model ?? string.Empty,
            RoadTaxExpiry = ToDbDateN(roadTaxExpiry),
            InspectionExpiry = ToDbDateN(inspectionExpiry),
            CurrentOdometer = RoundOdo(d.CurrentOdometer),
            BoughtDate = ToDbDateN(d.BoughtDate),
            BoughtPrice = d.BoughtPrice,
            SoldDate = ToDbDateN(d.SoldDate),
            SoldPrice = d.SoldPrice,
            BoughtClaimIds = ClaimIdLinkHelper.NormalizeIds(d.BoughtClaimIds),
            SoldClaimIds = ClaimIdLinkHelper.NormalizeIds(d.SoldClaimIds),
            Status = v.VehicleStatus.ToString(),
            ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
        };
    }

    private static object ToMaintenanceParams(Maintenance m, DateTime? expectedUpdatedAt = null) => new
    {
        MaintenanceId = m.MaintenanceID,
        VehiclePlate = NormalizePlate(m.VehiclePlate),
        ServiceType = m.ServiceType.ToString(),
        DateIn = ToDbDate(m.DateIn),
        EstimatedReturn = ToDbDate(m.EstimatedReturn),
        DateCompleted = ToDbDateN(m.DateCompleted),
        OdometerIn = RoundOdo(m.OdometerIn),
        OdometerOut = RoundOdo(m.OdometerOut),
        RepairCost = m.RepairCost,
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(m.ClaimIds),
        WorkshopName = m.WorkshopName ?? string.Empty,
        WorkshopAddress = m.WorkshopAddress ?? string.Empty,
        Status = m.MaintenanceStatus.ToString(),
        Remarks = m.Remarks ?? string.Empty,
        TyreCost = m.TyreCost,
        BrakeCost = m.BrakeCost,
        ClutchCost = m.ClutchCost,
        FuelPumpCost = m.FuelPumpCost,
        AircondCost = m.AircondCost,
        WiringCost = m.WiringCost,
        BatteryCost = m.BatteryCost,
        TowingCost = m.TowingCost,
        CushionCost = m.CushionCost,
        PartsCost = m.PartsCost,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToServiceParams(VehicleService s, DateTime? expectedUpdatedAt = null) => new
    {
        ServiceId = s.ServiceID,
        VehiclePlate = NormalizePlate(s.VehiclePlate),
        ServiceCategory = s.ServiceCategory.ToString(),
        ServiceDate = ToDbDate(s.ServiceDate),
        OdometerAtService = RoundOdo(s.OdometerAtService),
        NextServiceOdometer = RoundOdo(s.NextServiceOdometer),
        NextServiceDate = ToDbDateN(s.NextServiceDate),
        WorkshopName = s.WorkshopName ?? string.Empty,
        WorkshopAddress = s.WorkshopAddress ?? string.Empty,
        Status = s.Status.ToString(),
        Cost = s.Cost,
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(s.ClaimIds),
        Remarks = s.Remarks ?? string.Empty,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToInspectionParams(Inspection i, DateTime? expectedUpdatedAt = null) => new
    {
        InspectionId = i.InspectionID,
        VehiclePlate = NormalizePlate(i.VehiclePlate),
        ScheduleDateIn = ToDbDate(i.ScheduleDateIn),
        DateOut = ToDbDate(i.DateOut),
        ExpiryDate = ToDbDate(i.ExpiryDate),
        Amount = i.Amount,
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(i.ClaimIds),
        Status = i.Status.ToString(),
        Address = i.Address ?? string.Empty,
        Remarks = i.Remarks ?? string.Empty,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToRoadTaxParams(RoadTax rt, DateTime? expectedUpdatedAt = null) => new
    {
        RoadTaxId = rt.RoadTaxID,
        VehiclePlate = NormalizePlate(rt.VehiclePlate),
        VehicleType = rt.VehicleType.ToString(),
        RenewDate = ToDbDate(rt.RenewDate),
        ExpiryDate = ToDbDate(rt.ExpiryDate),
        Amount = rt.Amount,
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(rt.ClaimIds),
        Status = rt.Status.ToString(),
        Remarks = rt.Remarks ?? string.Empty,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToPermitParams(VehiclePermit p, DateTime? expectedUpdatedAt = null) => new
    {
        PermitId = p.PermitID,
        VehiclePlate = NormalizePlate(p.VehiclePlate),
        VehicleType = p.VehicleType.ToString(),
        PermitType = p.PermitType.ToString(),
        RenewDate = ToDbDate(p.RenewDate),
        ExpiryDate = ToDbDate(p.ExpiryDate),
        Amount = p.Amount,
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(p.ClaimIds),
        Status = p.Status.ToString(),
        Remarks = p.Remarks ?? string.Empty,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToInsuranceParams(VehicleInsurance ins, DateTime? expectedUpdatedAt = null) => new
    {
        InsuranceId = ins.InsuranceID,
        VehiclePlate = NormalizePlate(ins.VehiclePlate),
        VehicleType = ins.VehicleType.ToString(),
        InsuranceCompany = ins.InsuranceCompany ?? string.Empty,
        InsuranceType = ins.InsuranceType.ToString(),
        InsuranceNumber = ins.InsuranceNumber ?? string.Empty,
        RenewDate = ToDbDate(ins.RenewDate),
        ExpiryDate = ToDbDate(ins.ExpiryDate),
        Amount = ins.Amount,
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(ins.ClaimIds),
        Status = ins.Status.ToString(),
        Remarks = ins.Remarks ?? string.Empty,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToInsuranceClaimParams(InsuranceClaim c, DateTime? expectedUpdatedAt = null) => new
    {
        ClaimId = c.ClaimID,
        ClaimDate = ToDbDate(c.ClaimDate),
        SettlementDate = ToDbDateN(c.SettlementDate),
        VehiclePlate = NormalizePlate(c.VehiclePlate),
        VehicleType = c.VehicleType.ToString(),
        StaffId = c.StaffID,
        MaintenanceId = c.MaintenanceID,
        WorkshopName = c.WorkshopName ?? string.Empty,
        Status = c.Status.ToString(),
        ClaimAmount = c.ClaimAmount,
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(c.ClaimIds),
        Remarks = c.Remarks ?? string.Empty,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToOdometerParams(OdometerLog o, DateTime? expectedUpdatedAt = null) => new
    {
        OdometerId = o.OdometerID,
        Date = ToDbDate(o.Date),
        VehiclePlate = NormalizePlate(o.VehiclePlate),
        VehicleType = o.VehicleType.ToString(),
        StaffId = o.StaffID,
        Project = o.Project ?? string.Empty,
        OdometerBefore = RoundOdo(o.OdometerBefore),
        CurrentOdometer = RoundOdo(o.CurrentOdometer),
        FuelCardNumber = o.FuelCardNumber ?? string.Empty,
        FuelCompany = o.FuelCompany ?? string.Empty,
        StationName = o.StationName ?? string.Empty,
        ReceiptNumber = o.ReceiptNumber ?? string.Empty,
        Amount = o.Amount,
        Remarks = o.Remarks ?? string.Empty,
        Time = o.Time ?? string.Empty,
        FuelType = o.FuelType ?? string.Empty,
        PriceAtFueling = o.PriceAtFueling,
        FuelAmount = o.FuelAmount,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToWorkshopParams(Workshop w, DateTime? expectedUpdatedAt = null) => new
    {
        WorkshopId = w.WorkshopID,
        WorkshopName = (w.WorkshopName ?? string.Empty).Trim(),
        WorkshopAddress = w.WorkshopAddress ?? string.Empty,
        WorkshopOwner = w.WorkshopOwner ?? string.Empty,
        PrimaryContact = w.PrimaryContact ?? string.Empty,
        SecondaryContact = w.SecondaryContact ?? string.Empty,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToInsuranceCompanyParams(InsuranceCompanyRecord c, DateTime? expectedUpdatedAt = null) => new
    {
        InsuranceCompany = (c.InsuranceCompany ?? string.Empty).Trim(),
        CompanyContactNumber = c.CompanyContactNumber ?? string.Empty,
        CompanyAddress = c.CompanyAddress ?? string.Empty,
        InsuranceAgent = c.InsuranceAgent ?? string.Empty,
        AgentContactNumber = c.AgentContactNumber ?? string.Empty,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static object ToFuelCardParams(FuelCardRecord c, DateTime? expectedUpdatedAt = null) => new
    {
        FuelCardNumber = (c.FuelCardNumber ?? string.Empty).Trim(),
        FuelCompanyName = c.FuelCompanyName ?? string.Empty,
        CardOwnerId = c.CardOwnerID ?? string.Empty,
        CardOwnerName = c.CardOwnerName ?? string.Empty,
        VehiclePlate = (c.VehiclePlate ?? string.Empty).Trim(),
        Password = (c.Password ?? string.Empty).Trim(),
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    // -------------------------------------------------------------------------
    // 2c. SQL (updated_at always strictly increases so concurrency tokens never repeat)
    // -------------------------------------------------------------------------
    private sealed record VehicleTableSql(string InsertNewId, string Upsert, string InsertIfAbsent, string ConditionalUpdate);

    private static string SnakeToPascal(string snake) =>
        string.Concat(snake.Split('_', StringSplitOptions.RemoveEmptyEntries).Select(p => char.ToUpperInvariant(p[0]) + p.Substring(1)));

    /// <summary>
    /// Builds the four statements for one table keyed by <paramref name="keyColumn"/>. Parameter names are the
    /// PascalCase form of each column (matching the <c>To*Params</c> models). <paramref name="sequence"/> enables
    /// <see cref="VehicleTableSql.InsertNewId"/> (server-assigned PK).
    /// </summary>
    private static VehicleTableSql BuildVehicleTableSql(string table, string keyColumn, string? sequence, params string[] columns)
        => BuildVehicleTableSqlPreserving(table, keyColumn, sequence, Array.Empty<string>(), columns);

    /// <summary>
    /// As <see cref="BuildVehicleTableSql"/>, but <paramref name="insertOnlyColumns"/> are written on INSERT only and
    /// never overwritten on UPDATE (read-only legacy claim-sourced price columns stay as the DB fallback).
    /// </summary>
    private static VehicleTableSql BuildVehicleTableSqlPreserving(string table, string keyColumn, string? sequence, string[] insertOnlyColumns, params string[] columns)
    {
        string keyParam = "@" + SnakeToPascal(keyColumn);
        string columnList = string.Join(", ", columns);
        string valueList = string.Join(", ", columns.Select(c => "@" + SnakeToPascal(c)));
        string insertHead = $"INSERT INTO {table} ({keyColumn}, {columnList}, updated_at) VALUES (";
        string insertTail = $", {valueList}, clock_timestamp())";
        string insert = insertHead + keyParam + insertTail;
        var updatable = columns.Where(c => !insertOnlyColumns.Contains(c, StringComparer.OrdinalIgnoreCase)).ToArray();

        return new VehicleTableSql(
            InsertNewId: sequence == null ? string.Empty : $"{insertHead}nextval('{sequence}'){insertTail};",
            Upsert: $"{insert} ON CONFLICT ({keyColumn}) DO UPDATE SET " +
                    string.Join(", ", updatable.Select(c => $"{c} = EXCLUDED.{c}")) +
                    $", updated_at = GREATEST(clock_timestamp(), {table}.updated_at + INTERVAL '1 millisecond');",
            InsertIfAbsent: $"{insert} ON CONFLICT ({keyColumn}) DO NOTHING;",
            ConditionalUpdate: $"UPDATE {table} SET " +
                    string.Join(", ", updatable.Select(c => $"{c} = @{SnakeToPascal(c)}")) +
                    ", updated_at = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond') " +
                    $"WHERE {keyColumn} = {keyParam} AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;");
    }

    private const string SqlVehicleMasterInsert = @"
INSERT INTO vehicle_master (
    vehicle_plate, vin, vehicle_type, brand, model,
    road_tax_expiry, inspection_expiry, current_odometer,
    bought_date, bought_price, sold_date, sold_price,
    bought_claim_ids, sold_claim_ids,
    status, updated_at
) VALUES (
    @VehiclePlate, @Vin, @VehicleType, @Brand, @Model,
    @RoadTaxExpiry, @InspectionExpiry, @CurrentOdometer,
    @BoughtDate, @BoughtPrice, @SoldDate, @SoldPrice,
    @BoughtClaimIds, @SoldClaimIds,
    @Status, clock_timestamp()
)";

    // bought_price / sold_price are claim-sourced in the sheet: written on INSERT only; UPDATE never clobbers the legacy DB value.

    private static readonly VehicleTableSql VehicleMasterSql = new(
        InsertNewId: string.Empty,
        Upsert: SqlVehicleMasterInsert + @"
ON CONFLICT (vehicle_plate) DO UPDATE SET
    vin               = COALESCE(NULLIF(EXCLUDED.vin, ''), vehicle_master.vin),
    vehicle_type      = EXCLUDED.vehicle_type,
    brand             = COALESCE(NULLIF(EXCLUDED.brand, ''), vehicle_master.brand),
    model             = COALESCE(NULLIF(EXCLUDED.model, ''), vehicle_master.model),
    road_tax_expiry   = EXCLUDED.road_tax_expiry,
    inspection_expiry = EXCLUDED.inspection_expiry,
    current_odometer  = CASE WHEN EXCLUDED.current_odometer > 0 THEN EXCLUDED.current_odometer ELSE vehicle_master.current_odometer END,
    bought_date       = EXCLUDED.bought_date,
    sold_date         = EXCLUDED.sold_date,
    bought_claim_ids  = EXCLUDED.bought_claim_ids,
    sold_claim_ids    = EXCLUDED.sold_claim_ids,
    status            = EXCLUDED.status,
    updated_at        = GREATEST(clock_timestamp(), vehicle_master.updated_at + INTERVAL '1 millisecond');",
        InsertIfAbsent: SqlVehicleMasterInsert + @"
ON CONFLICT (vehicle_plate) DO NOTHING;",
        ConditionalUpdate: @"
UPDATE vehicle_master SET
    vin               = COALESCE(NULLIF(@Vin, ''), vin),
    vehicle_type      = @VehicleType,
    brand             = COALESCE(NULLIF(@Brand, ''), brand),
    model             = COALESCE(NULLIF(@Model, ''), model),
    road_tax_expiry   = @RoadTaxExpiry,
    inspection_expiry = @InspectionExpiry,
    current_odometer  = CASE WHEN @CurrentOdometer > 0 THEN @CurrentOdometer ELSE current_odometer END,
    bought_date       = @BoughtDate,
    sold_date         = @SoldDate,
    bought_claim_ids  = @BoughtClaimIds,
    sold_claim_ids    = @SoldClaimIds,
    status            = @Status,
    updated_at        = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
WHERE vehicle_plate = @VehiclePlate
  AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;");

    // Claim-sourced price columns (repair_cost / cost / amount / claim_amount) are INSERT-only: legacy DB values are preserved on UPDATE.
    private static readonly VehicleTableSql MaintenanceSql = BuildVehicleTableSqlPreserving(
        "vehicle_maintenance", "maintenance_id", "vehicle_maintenance_maintenance_id_seq", ["repair_cost"],
        "vehicle_plate", "service_type", "date_in", "estimated_return", "date_completed", "odometer_in", "odometer_out",
        "repair_cost", "claim_ids", "workshop_name", "workshop_address", "status", "remarks",
        "tyre_cost", "brake_cost", "clutch_cost", "fuel_pump_cost",
        "aircond_cost", "wiring_cost", "battery_cost", "towing_cost", "cushion_cost", "parts_cost");

    private static readonly VehicleTableSql ServiceSql = BuildVehicleTableSqlPreserving(
        "vehicle_services", "service_id", "vehicle_services_service_id_seq", ["cost"],
        "vehicle_plate", "service_category", "service_date", "odometer_at_service", "next_service_odometer",
        "next_service_date", "workshop_name", "workshop_address", "status", "cost", "claim_ids", "remarks");

    private static readonly VehicleTableSql InspectionSql = BuildVehicleTableSqlPreserving(
        "vehicle_inspections", "inspection_id", "vehicle_inspections_inspection_id_seq", ["amount"],
        "vehicle_plate", "schedule_date_in", "date_out", "expiry_date", "amount", "claim_ids", "status", "address", "remarks");

    private static readonly VehicleTableSql RoadTaxSql = BuildVehicleTableSqlPreserving(
        "vehicle_road_taxes", "road_tax_id", "vehicle_road_taxes_road_tax_id_seq", ["amount"],
        "vehicle_plate", "vehicle_type", "renew_date", "expiry_date", "amount", "claim_ids", "status", "remarks");

    private static readonly VehicleTableSql PermitSql = BuildVehicleTableSqlPreserving(
        "vehicle_permits", "permit_id", "vehicle_permits_permit_id_seq", ["amount"],
        "vehicle_plate", "vehicle_type", "permit_type", "renew_date", "expiry_date", "amount", "claim_ids", "status", "remarks");

    private static readonly VehicleTableSql InsuranceSql = BuildVehicleTableSqlPreserving(
        "vehicle_insurances", "insurance_id", "vehicle_insurances_insurance_id_seq", ["amount"],
        "vehicle_plate", "vehicle_type", "insurance_company", "insurance_type", "insurance_number",
        "renew_date", "expiry_date", "amount", "claim_ids", "status", "remarks");

    private static readonly VehicleTableSql InsuranceClaimSql = BuildVehicleTableSqlPreserving(
        "vehicle_insurance_claims", "claim_id", "vehicle_insurance_claims_claim_id_seq", ["claim_amount"],
        "claim_date", "settlement_date", "vehicle_plate", "vehicle_type", "staff_id", "maintenance_id",
        "workshop_name", "status", "claim_amount", "claim_ids", "remarks");

    private static readonly VehicleTableSql OdometerSql = BuildVehicleTableSql(
        "vehicle_odometers", "odometer_id", "vehicle_odometers_odometer_id_seq",
        "date", "vehicle_plate", "vehicle_type", "staff_id", "project", "odometer_before", "current_odometer",
        "fuel_card_number", "fuel_company", "station_name", "receipt_number", "amount", "remarks",
        "time", "fuel_type", "price_at_fueling", "fuel_amount");

    private static readonly VehicleTableSql WorkshopSql = BuildVehicleTableSql(
        "vehicle_workshops", "workshop_id", "vehicle_workshops_workshop_id_seq",
        "workshop_name", "workshop_address", "workshop_owner", "primary_contact", "secondary_contact");

    private static readonly VehicleTableSql InsuranceCompanySql = BuildVehicleTableSql(
        "vehicle_insurance_companies", "insurance_company", null,
        "company_contact_number", "company_address", "insurance_agent", "agent_contact_number");

    private static readonly VehicleTableSql FuelCardSql = BuildVehicleTableSql(
        "vehicle_fuel_cards", "fuel_card_number", null,
        "fuel_company_name", "card_owner_id", "card_owner_name", "vehicle_plate", "password");

    // -------------------------------------------------------------------------
    // 2d. TABLE SPECS (SQL + Excel locator + conflict diff per vehicle table)
    // -------------------------------------------------------------------------
    private sealed class VehicleTableSpec<T>
    {
        public required string DbTable { get; init; }
        public required string KeyColumn { get; init; }
        public required string Label { get; init; }
        public required string ExcelTable { get; init; }
        public required string KeyHeader { get; init; }
        public required VehicleTableSql Sql { get; init; }
        /// <summary>True = numeric PK from a sequence (new rows take <c>nextval</c>); false = natural key.</summary>
        public bool UsesSequence { get; init; }
        public required Func<T, bool> IsValid { get; init; }
        public required Func<T, object> Key { get; init; }
        public required Func<T, DateTime?, object> ToParams { get; init; }
        public required Func<T, string> Describe { get; init; }
        public required Func<System.Data.IDbConnection, System.Data.IDbTransaction, T, List<FieldConflict>> Diff { get; init; }
    }

    private static readonly VehicleTableSpec<VehicleRecord> VehicleMasterSpec = new()
    {
        DbTable = "vehicle_master", KeyColumn = "vehicle_plate", Label = "Vehicle",
        ExcelTable = "AllVehiclesTable", KeyHeader = "Vehicle Plate", Sql = VehicleMasterSql,
        IsValid = IsValidVehicle, Key = v => NormalizePlate(v.VehiclePlate), ToParams = ToVehicleMasterParams,
        Describe = v => $"{v.VehicleDetail?.Brand} {v.VehicleDetail?.Model}".Trim(),
        Diff = ConflictDiff.ForVehicle
    };

    private static readonly VehicleTableSpec<Maintenance> MaintenanceSpec = new()
    {
        DbTable = "vehicle_maintenance", KeyColumn = "maintenance_id", Label = "Maintenance",
        ExcelTable = "MaintenancesTable", KeyHeader = "Maintenance ID", Sql = MaintenanceSql, UsesSequence = true,
        IsValid = IsValidVehicleChild, Key = m => m.MaintenanceID, ToParams = ToMaintenanceParams,
        Describe = m => $"{NormalizePlate(m.VehiclePlate)}, {m.ServiceType}",
        Diff = ConflictDiff.ForMaintenance
    };

    private static readonly VehicleTableSpec<VehicleService> ServiceSpec = new()
    {
        DbTable = "vehicle_services", KeyColumn = "service_id", Label = "Service",
        ExcelTable = "ServicesTable", KeyHeader = "Service ID", Sql = ServiceSql, UsesSequence = true,
        IsValid = IsValidVehicleChild, Key = s => s.ServiceID, ToParams = ToServiceParams,
        Describe = s => $"{NormalizePlate(s.VehiclePlate)}, {s.ServiceCategory}",
        Diff = ConflictDiff.ForService
    };

    private static readonly VehicleTableSpec<RoadTax> RoadTaxSpec = new()
    {
        DbTable = "vehicle_road_taxes", KeyColumn = "road_tax_id", Label = "Road Tax",
        ExcelTable = "RoadTaxesTable", KeyHeader = "Road Tax ID", Sql = RoadTaxSql, UsesSequence = true,
        IsValid = IsValidVehicleChild, Key = r => r.RoadTaxID, ToParams = ToRoadTaxParams,
        Describe = r => NormalizePlate(r.VehiclePlate),
        Diff = ConflictDiff.ForRoadTax
    };

    private static readonly VehicleTableSpec<Inspection> InspectionSpec = new()
    {
        DbTable = "vehicle_inspections", KeyColumn = "inspection_id", Label = "Inspection",
        ExcelTable = "InspectionsTable", KeyHeader = "Inspection ID", Sql = InspectionSql, UsesSequence = true,
        IsValid = IsValidVehicleChild, Key = i => i.InspectionID, ToParams = ToInspectionParams,
        Describe = i => NormalizePlate(i.VehiclePlate),
        Diff = ConflictDiff.ForInspection
    };

    private static readonly VehicleTableSpec<VehiclePermit> PermitSpec = new()
    {
        DbTable = "vehicle_permits", KeyColumn = "permit_id", Label = "Permit",
        ExcelTable = "PermitsTable", KeyHeader = "Permit ID", Sql = PermitSql, UsesSequence = true,
        IsValid = IsValidVehicleChild, Key = p => p.PermitID, ToParams = ToPermitParams,
        Describe = p => $"{NormalizePlate(p.VehiclePlate)}, {p.PermitType}",
        Diff = ConflictDiff.ForPermit
    };

    private static readonly VehicleTableSpec<VehicleInsurance> InsuranceSpec = new()
    {
        DbTable = "vehicle_insurances", KeyColumn = "insurance_id", Label = "Insurance Renewal",
        ExcelTable = "InsurancesTable", KeyHeader = "Insurance Renewal ID", Sql = InsuranceSql, UsesSequence = true,
        IsValid = IsValidVehicleChild, Key = i => i.InsuranceID, ToParams = ToInsuranceParams,
        Describe = i => $"{NormalizePlate(i.VehiclePlate)}, {i.InsuranceCompany}".TrimEnd(' ', ','),
        Diff = ConflictDiff.ForInsurance
    };

    private static readonly VehicleTableSpec<InsuranceClaim> InsuranceClaimSpec = new()
    {
        DbTable = "vehicle_insurance_claims", KeyColumn = "claim_id", Label = "Insurance Claim",
        ExcelTable = "InsuranceClaimsTable", KeyHeader = "Insurance Claim ID", Sql = InsuranceClaimSql, UsesSequence = true,
        IsValid = IsValidVehicleChild, Key = c => c.ClaimID, ToParams = ToInsuranceClaimParams,
        Describe = c => NormalizePlate(c.VehiclePlate),
        Diff = ConflictDiff.ForInsuranceClaim
    };

    private static readonly VehicleTableSpec<OdometerLog> OdometerSpec = new()
    {
        DbTable = "vehicle_odometers", KeyColumn = "odometer_id", Label = "Fuel Transaction",
        ExcelTable = "OdometersTable", KeyHeader = "Fuel Transaction ID", Sql = OdometerSql, UsesSequence = true,
        IsValid = IsValidVehicleChild, Key = o => o.OdometerID, ToParams = ToOdometerParams,
        Describe = o => $"{NormalizePlate(o.VehiclePlate)}, {o.Date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)}",
        Diff = ConflictDiff.ForOdometer
    };

    private static readonly VehicleTableSpec<Workshop> WorkshopSpec = new()
    {
        DbTable = "vehicle_workshops", KeyColumn = "workshop_id", Label = "Workshop",
        ExcelTable = "WorkshopsTable", KeyHeader = "Workshop ID", Sql = WorkshopSql, UsesSequence = true,
        IsValid = IsValidWorkshop, Key = w => w.WorkshopID, ToParams = ToWorkshopParams,
        Describe = w => (w.WorkshopName ?? string.Empty).Trim(),
        Diff = ConflictDiff.ForWorkshop
    };

    private static readonly VehicleTableSpec<InsuranceCompanyRecord> InsuranceCompanySpec = new()
    {
        DbTable = "vehicle_insurance_companies", KeyColumn = "insurance_company", Label = "Insurance Company",
        ExcelTable = "InsuranceCompaniesTable", KeyHeader = "Insurance Company", Sql = InsuranceCompanySql,
        IsValid = IsValidInsuranceCompany, Key = c => (c.InsuranceCompany ?? string.Empty).Trim(), ToParams = ToInsuranceCompanyParams,
        Describe = _ => string.Empty,
        Diff = ConflictDiff.ForInsuranceCompany
    };

    private static readonly VehicleTableSpec<FuelCardRecord> FuelCardSpec = new()
    {
        DbTable = "vehicle_fuel_cards", KeyColumn = "fuel_card_number", Label = "Fuel Card",
        ExcelTable = "FuelCardsTable", KeyHeader = "Fuel Card Number", Sql = FuelCardSql,
        IsValid = IsValidFuelCard, Key = c => (c.FuelCardNumber ?? string.Empty).Trim(), ToParams = ToFuelCardParams,
        Describe = c => (c.FuelCompanyName ?? string.Empty).Trim(),
        Diff = ConflictDiff.ForFuelCard
    };

    /// <summary>
    /// Applies one table's delta. FallbackUpsert: unconditional upsert by key (sequence tables: rows without an ID take
    /// <c>nextval</c>). Added: sequence tables ALWAYS take <c>nextval</c> (client AutoIncrement placeholders are
    /// ignored); natural-key tables insert-if-absent and report a conflict when the key already exists. Modified:
    /// conditional update on the loaded <c>updated_at</c>; 0 rows = conflict. <paramref name="forceOverwrite"/>
    /// turns every check into an unconditional upsert.
    /// </summary>
    private static void ApplyVehicleTableDelta<T>(
        System.Data.IDbConnection conn, System.Data.IDbTransaction trans,
        VehicleTableSpec<T> spec, TableDelta<T> delta, bool forceOverwrite, List<ConcurrencyConflict> conflicts)
    {
        bool HasKey(T r) => !spec.UsesSequence || (spec.Key(r) is long id && id > 0);

        void AddConflict(T r, string what, DateTime? expected)
        {
            object key = spec.Key(r);
            string raw = Convert.ToString(key, CultureInfo.InvariantCulture) ?? string.Empty;
            string display = key is long ? $"{spec.Label} #{raw}" : $"{spec.Label} {raw}";
            string detail = spec.Describe(r);
            var serverTs = conn.ExecuteScalar<DateTime?>(
                $"SELECT updated_at FROM {spec.DbTable} WHERE {spec.KeyColumn} = @Key;", new { Key = key }, trans);
            conflicts.Add(new ConcurrencyConflict(spec.DbTable, display,
                string.IsNullOrWhiteSpace(detail) ? $"{display} {what}" : $"{display} ({detail}) {what}",
                expected, serverTs,
                ExcelTableName: spec.ExcelTable,
                KeyColumnHeader: spec.KeyHeader,
                RawKeyValue: raw,
                FieldDiffs: spec.Diff(conn, trans, r)));
        }

        // a. No baseline: batched unconditional upsert.
        var fallback = delta.FallbackUpsert.Where(spec.IsValid).ToList();
        var fallbackKeyed = fallback.Where(HasKey).Select(r => spec.ToParams(r, null)).ToList();
        var fallbackNew = fallback.Where(r => !HasKey(r)).Select(r => spec.ToParams(r, null)).ToList();
        if (fallbackKeyed.Count > 0) conn.Execute(spec.Sql.Upsert, fallbackKeyed, trans);
        if (fallbackNew.Count > 0) conn.Execute(spec.Sql.InsertNewId, fallbackNew, trans);

        // b. Added rows.
        var added = delta.Added.Where(spec.IsValid).ToList();
        if (spec.UsesSequence)
        {
            var rows = added.Select(r => spec.ToParams(r, null)).ToList();
            if (rows.Count > 0) conn.Execute(spec.Sql.InsertNewId, rows, trans);
        }
        else
        {
            foreach (var r in added)
            {
                if (forceOverwrite)
                    conn.Execute(spec.Sql.Upsert, spec.ToParams(r, null), trans);
                else if (conn.Execute(spec.Sql.InsertIfAbsent, spec.ToParams(r, null), trans) == 0)
                    AddConflict(r, "already exists on the server (added by another user).", null);
            }
        }

        // c. Modified rows (optimistic concurrency on updated_at).
        foreach (var item in delta.Modified.Where(m => spec.IsValid(m.Record)))
        {
            var r = item.Record;
            if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
            {
                if (conn.Execute(spec.Sql.ConditionalUpdate, spec.ToParams(r, item.ExpectedUpdatedAt), trans) == 0)
                    AddConflict(r, "was modified on the server.", item.ExpectedUpdatedAt);
            }
            else
            {
                conn.Execute(HasKey(r) ? spec.Sql.Upsert : spec.Sql.InsertNewId, spec.ToParams(r, null), trans);
            }
        }
    }

    // -------------------------------------------------------------------------
    // 2e. VEHICLE CHILD ROW -> INTERNAL PROJECT (project_master, sql_account_project_code = '----')
    // -------------------------------------------------------------------------
    private sealed record VehicleProjectKind(
        string Table, string IdColumn, string Abbrev, InternalProjectType Type, string Label,
        string StartExpr, string EndExpr);

    private static readonly VehicleProjectKind[] VehicleProjectKinds =
    {
        new("vehicle_maintenance", "maintenance_id", "MNT", InternalProjectType.Vehicle_Maintenance, "Maintenance", "date_in", "COALESCE(date_completed, estimated_return)"),
        new("vehicle_services", "service_id", "SVC", InternalProjectType.Vehicle_Service, "Service", "service_date", "service_date"),
        new("vehicle_insurances", "insurance_id", "INS", InternalProjectType.Vehicle_Renewal, "Insurance", "renew_date", "renew_date"),
        new("vehicle_permits", "permit_id", "PRM", InternalProjectType.Vehicle_Renewal, "Permit", "renew_date", "renew_date"),
        new("vehicle_road_taxes", "road_tax_id", "RTX", InternalProjectType.Vehicle_Renewal, "Road Tax", "renew_date", "renew_date"),
        new("vehicle_inspections", "inspection_id", "ISP", InternalProjectType.Vehicle_Inspection, "Inspection", "schedule_date_in", "date_out"),
        new("vehicle_insurance_claims", "claim_id", "CLM", InternalProjectType.Vehicle_Maintenance, "Insurance Claim", "claim_date", "COALESCE(settlement_date, claim_date)"),
    };

    private sealed class VehicleProjectSourceRow
    {
        public long Id { get; set; }
        public string? Plate { get; set; }
        public string? Status { get; set; }
        public DateTime? StartDate { get; set; }
        public DateTime? EndDate { get; set; }
        public string? Code { get; set; }
    }

    private static string MapVehicleChildProjectStatus(string? status, DateTime startDate)
    {
        string s = (status ?? string.Empty).Trim();
        if (s.Equals("Completed", StringComparison.OrdinalIgnoreCase) || s.Equals("Settled", StringComparison.OrdinalIgnoreCase)
            || s.Equals("Expired", StringComparison.OrdinalIgnoreCase)) return "Completed";
        if (s.Equals("Cancelled", StringComparison.OrdinalIgnoreCase) || s.Equals("Rejected", StringComparison.OrdinalIgnoreCase)) return "Cancelled";
        if (startDate.Date > DateTime.Today) return "Scheduled";
        return "Active";
    }

    /// <summary>
    /// Upserts a project_master row for every child row written in this transaction (updated_at >= transaction start)
    /// or still lacking a project_code, then stamps blank child project_code values. Non-empty codes are never overwritten.
    /// </summary>
    private static void SyncVehicleChildProjects(System.Data.IDbConnection conn, System.Data.IDbTransaction trans)
    {
        const string UpsertProject = @"
INSERT INTO project_master (project_id, project_name, project_type, category, sql_account_project_code, priority,
                            vehicle_plate, project_specification, status, start_date, target_end_date, pic, staff_id)
VALUES (@ProjectCode, @ProjectName, @ProjectType, 'Internal', '----', 'Standard',
        @VehiclePlate, @VehiclePlate, @Status, @StartDate, @TargetEndDate, 'SITI NURFARHANA HADI', 123)
ON CONFLICT (project_id) DO UPDATE SET
    pic             = CASE WHEN COALESCE(project_master.pic, '') = '' THEN 'SITI NURFARHANA HADI' ELSE project_master.pic END,
    staff_id        = CASE WHEN COALESCE(project_master.pic, '') = '' THEN 123 ELSE project_master.staff_id END,
    vehicle_plate   = EXCLUDED.vehicle_plate,
    project_specification = EXCLUDED.project_specification,
    project_name    = EXCLUDED.project_name,
    status          = EXCLUDED.status,
    start_date      = EXCLUDED.start_date,
    target_end_date = EXCLUDED.target_end_date,
    updated_at      = GREATEST(clock_timestamp(), project_master.updated_at + INTERVAL '1 millisecond');";

        foreach (var k in VehicleProjectKinds)
        {
            var rows = conn.Query<VehicleProjectSourceRow>($@"
SELECT {k.IdColumn} AS Id, vehicle_plate AS Plate, status AS Status,
       {k.StartExpr} AS StartDate, {k.EndExpr} AS EndDate, COALESCE(project_code, '') AS Code
FROM {k.Table}
WHERE COALESCE(project_code, '') = '' OR updated_at >= CURRENT_TIMESTAMP;", transaction: trans).ToList();
            if (rows.Count == 0) continue;

            var projects = new List<object>();
            var stamps = new List<object>();
            foreach (var r in rows)
            {
                string plate = NormalizePlate(r.Plate ?? string.Empty);
                string plateKey = VehicleGlAccountRecord.NormalizePlateKey(plate);
                if (plateKey.Length == 0) continue;

                string code = string.IsNullOrWhiteSpace(r.Code)
                    ? $"{plateKey}-{k.Abbrev}-{r.Id.ToString(CultureInfo.InvariantCulture)}"
                    : r.Code!.Trim();
                DateTime start = (r.StartDate ?? r.EndDate ?? DateTime.Today).Date;
                DateTime end = (r.EndDate ?? start).Date;
                if (end < start) end = start;

                projects.Add(new
                {
                    ProjectCode = code,
                    ProjectName = $"{plateKey} {k.Abbrev} ({start.ToString("MMM yyyy", CultureInfo.InvariantCulture).ToUpperInvariant()})",
                    ProjectType = k.Type.ToString(),
                    VehiclePlate = plate,
                    Status = MapVehicleChildProjectStatus(r.Status, start),
                    StartDate = start,
                    TargetEndDate = end
                });
                if (string.IsNullOrWhiteSpace(r.Code)) stamps.Add(new { ProjectCode = code, Id = r.Id });
            }

            if (projects.Count > 0) conn.Execute(UpsertProject, projects, trans);
            if (stamps.Count > 0)
                conn.Execute($"UPDATE {k.Table} SET project_code = @ProjectCode WHERE {k.IdColumn} = @Id AND COALESCE(project_code, '') = '';", stamps, trans);
        }
    }

    private static string[] NormalizeFuelCompanies(IEnumerable<string>? names) =>
        names?
            .Where(n => !string.IsNullOrWhiteSpace(n))
            .Select(n => n.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray() ?? Array.Empty<string>();

    /// <summary>Append-only: fuel companies are never deleted (historical cards and fuel transactions keep their company).</summary>
    private static void InsertFuelCompanies(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, string[] names)
    {
        if (names.Length == 0) return;
        conn.Execute(@"
            INSERT INTO lookup_fuel_companies (fuel_company_name)
            VALUES (@Name)
            ON CONFLICT (fuel_company_name) DO NOTHING;", names.Select(n => new { Name = n }).ToList(), trans);
    }

    // -------------------------------------------------------------------------
    // 2f. DELTA SAVE WITH OPTIMISTIC CONCURRENCY
    // -------------------------------------------------------------------------
    /// <summary>
    /// Writes only Added / Modified rows of every vehicle table in ONE transaction (lookup + auxiliary directories
    /// first, then vehicle_master, then the 7 child tables). Modified rows are updated only when the server
    /// <c>updated_at</c> still matches the loaded baseline; any mismatch (or a natural key added concurrently by
    /// another user) is collected and raised as <see cref="ConcurrencyConflictException"/>, rolling back the entire
    /// batch. New child / workshop rows always take a server sequence ID. <paramref name="forceOverwrite"/> skips
    /// the checks and upserts unconditionally. Never hard-deletes.
    /// </summary>
    public static void PersistVehicleDelta(VehicleDeltaPayload delta, bool forceOverwrite = false)
    {
        var fuelCompanies = NormalizeFuelCompanies(delta.FuelCompanies);

        bool ensured = false;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            ensured = EnsureVehicleSchemaAndSequences(conn, trans);
            var conflicts = new List<ConcurrencyConflict>();

            // a. Lookup + auxiliary directories (fuel companies before fuel cards).
            InsertFuelCompanies(conn, trans, fuelCompanies);
            ApplyVehicleTableDelta(conn, trans, WorkshopSpec, delta.Workshops, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, InsuranceCompanySpec, delta.InsuranceCompanies, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, FuelCardSpec, delta.FuelCards, forceOverwrite, conflicts);

            // b. vehicle_master, then its child tables.
            ApplyVehicleTableDelta(conn, trans, VehicleMasterSpec, delta.Vehicles, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, MaintenanceSpec, delta.Maintenances, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, ServiceSpec, delta.Services, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, RoadTaxSpec, delta.RoadTaxes, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, InspectionSpec, delta.Inspections, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, PermitSpec, delta.Permits, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, InsuranceSpec, delta.Insurances, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, InsuranceClaimSpec, delta.InsuranceClaims, forceOverwrite, conflicts);
            ApplyVehicleTableDelta(conn, trans, OdometerSpec, delta.OdometerLogs, forceOverwrite, conflicts);

            // c. Any conflict rolls back the whole batch (ExecuteInTransaction catches, rolls back, rethrows).
            if (conflicts.Count > 0) throw new ConcurrencyConflictException(conflicts);

            // c2. Review columns (probe-gated; reached only when no row conflicted).
            PersistVehicleReviewColumns(conn, trans, delta);

            // d. 1:1 Internal Projects for every touched / unlinked child row (project_code is server-assigned).
            EnsureProjectSchema(conn, trans);
            SyncVehicleChildProjects(conn, trans);
        });
        if (ensured) _vehicleSchemaEnsured = true;

        static string Stats<T>(string name, TableDelta<T> d) =>
            $"{name} +{d.Added.Count}/~{d.Modified.Count}/fallback {d.FallbackUpsert.Count}/={d.UnchangedCount}";

        AppLogger.Info($"[ServerDispatcher] Vehicle delta saved (force={forceOverwrite}): " + string.Join("; ",
            Stats("vehicles", delta.Vehicles),
            Stats("maintenance", delta.Maintenances),
            Stats("services", delta.Services),
            Stats("road tax", delta.RoadTaxes),
            Stats("inspections", delta.Inspections),
            Stats("permits", delta.Permits),
            Stats("insurances", delta.Insurances),
            Stats("claims", delta.InsuranceClaims),
            Stats("odometers", delta.OdometerLogs),
            Stats("workshops", delta.Workshops),
            Stats("insurers", delta.InsuranceCompanies),
            Stats("fuel cards", delta.FuelCards)) + $"; fuel companies {fuelCompanies.Length}.");
    }

    // -------------------------------------------------------------------------
    // 2g. ODOMETER SOURCE FILE LINKS (File Vault, category Fuel_Statement; never written by sheet saves)
    // -------------------------------------------------------------------------
    /// <summary>Links one uploaded source file to many odometer rows in a single batch. Returns rows affected.</summary>
    public static int UpdateOdometerSourceFiles(IEnumerable<long> odometerIds, long fileId, string fileName)
    {
        long[] ids = (odometerIds ?? Enumerable.Empty<long>()).Where(id => id > 0).Distinct().ToArray();
        if (ids.Length == 0 || fileId <= 0) return 0;
        string name = (fileName ?? string.Empty).Trim();
        if (name.Length > 255) name = name[..255];

        int updated = 0;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureVehicleSchemaAndSequences(conn, trans);
            updated = conn.Execute(@"
UPDATE vehicle_odometers SET
    source_file_id   = @FileId,
    source_file_name = @FileName,
    updated_at       = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE odometer_id = ANY(@Ids);", new { FileId = fileId, FileName = name, Ids = ids }, trans);
        });
        AppLogger.Info($"[ServerDispatcher] {updated} odometer row(s) linked to source file {fileId} ('{name}').");
        return updated;
    }

    /// <summary>Links a source file to one odometer row; returns the refreshed raw row (for re-baselining) or null if not found.</summary>
    public static object? UpdateOdometerSourceFile(long odometerId, long fileId, string fileName)
    {
        if (odometerId <= 0 || fileId <= 0) return null;
        string name = (fileName ?? string.Empty).Trim();
        if (name.Length > 255) name = name[..255];

        object? fresh = null;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureVehicleSchemaAndSequences(conn, trans);
            int n = conn.Execute(@"
UPDATE vehicle_odometers SET
    source_file_id   = @FileId,
    source_file_name = @FileName,
    updated_at       = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE odometer_id = @Id;", new { FileId = fileId, FileName = name, Id = odometerId }, trans);
            if (n == 0) return;
            fresh = conn.QueryFirstOrDefault("SELECT * FROM vehicle_odometers WHERE odometer_id = @Id;", new { Id = odometerId }, trans);
        });
        AppLogger.Info($"[ServerDispatcher] Odometer {odometerId} source file set to {fileId} ('{name}').");
        return fresh;
    }

    private static readonly Dictionary<string, string> ComplianceIdColumns = new(StringComparer.Ordinal)
    {
        ["vehicle_insurances"] = "insurance_id",
        ["vehicle_permits"] = "permit_id",
        ["vehicle_road_taxes"] = "road_tax_id",
        ["vehicle_inspections"] = "inspection_id"
    };

    /// <summary>Links a source file to one compliance row (insurance/permit/road tax/inspection); returns the refreshed raw row or null.</summary>
    public static object? UpdateVehicleComplianceSourceFile(string tableName, long rowId, long fileId, string fileName)
    {
        if (rowId <= 0 || fileId <= 0) return null;
        if (!ComplianceIdColumns.TryGetValue(tableName ?? string.Empty, out var idCol)) return null;
        string name = (fileName ?? string.Empty).Trim();
        if (name.Length > 255) name = name[..255];

        object? fresh = null;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureVehicleSchemaAndSequences(conn, trans);
            int n = conn.Execute($@"
UPDATE {tableName} SET
    source_file_id   = @FileId,
    source_file_name = @FileName,
    updated_at       = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE {idCol} = @Id;", new { FileId = fileId, FileName = name, Id = rowId }, trans);
            if (n == 0) return;
            fresh = conn.QueryFirstOrDefault($"SELECT * FROM {tableName} WHERE {idCol} = @Id;", new { Id = rowId }, trans);
        });
        AppLogger.Info($"[ServerDispatcher] {tableName} {rowId} source file set to {fileId} ('{name}').");
        return fresh;
    }

    /// <summary>Links a VOC / Geran source file to a vehicle_master row; returns the refreshed raw row or null.</summary>
    public static object? UpdateVehicleMasterSourceFile(string vehiclePlate, long fileId, string fileName)
    {
        string plate = NormalizePlate(vehiclePlate);
        if (plate.Length == 0 || fileId <= 0) return null;
        string name = (fileName ?? string.Empty).Trim();
        if (name.Length > 255) name = name[..255];

        object? fresh = null;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureVehicleSchemaAndSequences(conn, trans);
            int n = conn.Execute(@"
UPDATE vehicle_master SET
    source_file_id   = @FileId,
    source_file_name = @FileName,
    updated_at       = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE UPPER(TRIM(vehicle_plate)) = @Plate;", new { FileId = fileId, FileName = name, Plate = plate }, trans);
            if (n == 0) return;
            fresh = conn.QueryFirstOrDefault("SELECT * FROM vehicle_master WHERE UPPER(TRIM(vehicle_plate)) = @Plate;", new { Plate = plate }, trans);
        });
        AppLogger.Info($"[ServerDispatcher] vehicle_master {plate} source file set to {fileId} ('{name}').");
        return fresh;
    }

    // =========================================================================
    // 3. STAFF MANAGER PERSISTENCE
    // =========================================================================
    // History-preserving: staff, licenses and skill types are never hard-deleted. Staff are deactivated via
    // Resign Date / Contract Status; licenses accumulate as history rows (one row per renewal).

    /// <summary>Set once the legacy unique constraints are dropped and sequences synced in this process.</summary>
    private static volatile bool _staffHistoryConstraintsEnsured;

    /// <summary>
    /// Upsert-only staff save (no deletes, no concurrency checks). Used for the offline pending-upload commit where
    /// no server baseline exists. <paramref name="isFullBatch"/> is kept for call-site compatibility only.
    /// </summary>
    public static void PersistStaff(IList<StaffRecord> staffList, bool isFullBatch, IEnumerable<SkillLicenseType>? skillLicenseTypes = null)
    {
        _ = isFullBatch;
        var staffItems = staffList.Where(s => s.StaffID > 0).ToList();
        if (!staffItems.Any()) return;

        var typeItems = NormalizeSkillLicenseTypes(skillLicenseTypes);

        var allVLicenses = staffItems.SelectMany(s => s.VehicleLicenses.Select(l => { if (l.StaffID == 0) l.StaffID = s.StaffID; return l; })).ToList();
        var allSLicenses = staffItems.SelectMany(s => s.SkillLicenses.Select(l => { if (l.StaffID == 0) l.StaffID = s.StaffID; return l; })).ToList();
        var allPermits = staffItems.SelectMany(s => (s.WorkPermits ?? new List<WorkPermit>()).Select(p => { if (p.StaffID == 0) p.StaffID = s.StaffID; return p; })).ToList();
        var allSalaries = staffItems.SelectMany(s => (s.Salaries ?? new List<StaffSalary>()).Select(w => { if (w.StaffID == 0) w.StaffID = s.StaffID; return w; })).ToList();
        var allLeaves = staffItems.SelectMany(s => (s.Leaves ?? new List<StaffLeave>()).Select(l => { if (l.StaffID == 0) l.StaffID = s.StaffID; return l; })).ToList();

        bool ensured = false;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            ensured = EnsureStaffHistoryConstraints(conn, trans);

            // a. Lookup types first so license FK references stay valid.
            if (typeItems.Count > 0) UpsertSkillLicenseTypes(conn, trans, typeItems);

            // b. Masters, then child licenses and salary history.
            UpsertStaffRows(conn, trans, staffItems);
            PersistStaffVehicleLicenses(conn, trans, allVLicenses);
            PersistStaffSkillLicenses(conn, trans, allSLicenses);
            PersistStaffWorkPermits(conn, trans, allPermits);
            PersistStaffSalaries(conn, trans, allSalaries);
            PersistStaffLeaves(conn, trans, allLeaves);
            PersistStaffReviewColumns(conn, trans, staffItems, allVLicenses, allSLicenses, allPermits, allSalaries, allLeaves);
        });
        if (ensured) _staffHistoryConstraintsEnsured = true;
    }

    /// <summary>
    /// Idempotent migration: drops the legacy one-license-per-class/type unique constraints (licenses are now history
    /// rows) and moves the license sequences forward past existing PKs (never backwards, so in-flight
    /// <c>nextval</c> values from other sessions stay unique). Runs once per process; returns true when it ran.
    /// </summary>
    private static bool EnsureStaffHistoryConstraints(System.Data.IDbConnection conn, System.Data.IDbTransaction trans)
    {
        if (_staffHistoryConstraintsEnsured) return false;

        conn.Execute("ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS email VARCHAR(200) NOT NULL DEFAULT '';", transaction: trans);
        conn.Execute("ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS company VARCHAR(120) NOT NULL DEFAULT '';", transaction: trans);

        conn.Execute(@"
            ALTER TABLE staff_vehicle_licenses DROP CONSTRAINT IF EXISTS staff_vehicle_licenses_staff_id_vehicle_license_class_key;
            ALTER TABLE staff_vehicle_licenses DROP CONSTRAINT IF EXISTS uq_staff_vehicle_license;
            DROP INDEX IF EXISTS uq_staff_vehicle_license;
            ALTER TABLE staff_skill_licenses DROP CONSTRAINT IF EXISTS staff_skill_licenses_staff_id_skill_license_type_key;
            ALTER TABLE staff_skill_licenses DROP CONSTRAINT IF EXISTS uq_staff_skill_license;
            DROP INDEX IF EXISTS uq_staff_skill_license;", transaction: trans);

        conn.Execute(@"
            SELECT setval('staff_vehicle_licenses_vehicle_license_id_seq',
                GREATEST(COALESCE((SELECT MAX(vehicle_license_id) FROM staff_vehicle_licenses), 0),
                         (SELECT last_value FROM staff_vehicle_licenses_vehicle_license_id_seq), 1),
                (SELECT COUNT(*) > 0 FROM staff_vehicle_licenses) OR (SELECT is_called FROM staff_vehicle_licenses_vehicle_license_id_seq));
            SELECT setval('staff_skill_licenses_skill_license_id_seq',
                GREATEST(COALESCE((SELECT MAX(skill_license_id) FROM staff_skill_licenses), 0),
                         (SELECT last_value FROM staff_skill_licenses_skill_license_id_seq), 1),
                (SELECT COUNT(*) > 0 FROM staff_skill_licenses) OR (SELECT is_called FROM staff_skill_licenses_skill_license_id_seq));", transaction: trans);

        // Salary history synced from SQL Payroll (one row per effective salary revision).
        conn.Execute(@"
            CREATE TABLE IF NOT EXISTS staff_salaries (
                salary_id           BIGSERIAL PRIMARY KEY,
                staff_id            BIGINT NOT NULL REFERENCES staff_master(staff_id),
                effective_date      DATE NOT NULL,
                salary_before       NUMERIC(12,2) NULL,
                salary_before_basis VARCHAR(32) NOT NULL DEFAULT 'None',
                salary_basis        VARCHAR(32) NOT NULL DEFAULT 'Monthly',
                salary_rate         NUMERIC(12,2) NOT NULL DEFAULT 0,
                remarks             TEXT DEFAULT '',
                updated_at          TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE (staff_id, effective_date, salary_basis, salary_rate)
            );", transaction: trans);

        // One-time carry-over from the legacy staff_wages table (left in place, never dropped).
        conn.Execute(@"
            DO $$
            BEGIN
                IF to_regclass('public.staff_wages') IS NOT NULL AND NOT EXISTS (SELECT 1 FROM staff_salaries) THEN
                    INSERT INTO staff_salaries (salary_id, staff_id, effective_date, salary_basis, salary_rate, remarks, updated_at)
                    SELECT wage_id, staff_id, effective_date, wage_basis, wage_rate, COALESCE(remarks, ''), updated_at
                    FROM staff_wages
                    ON CONFLICT DO NOTHING;
                END IF;
            END $$;", transaction: trans);

        SyncStaffSalarySequence(conn, trans);

        // Leave applications mirrored from SQL Payroll LV_APP (same schema as the Schedule calendar cache).
        conn.Execute(@"
            CREATE TABLE IF NOT EXISTS staff_leaves (
                leave_id       BIGSERIAL PRIMARY KEY,
                payroll_dockey BIGINT UNIQUE,
                staff_id       BIGINT NOT NULL,
                leave_date     DATE NOT NULL,
                leave_type     VARCHAR(64) NOT NULL,
                leave_end_date DATE NULL,
                leave_day      NUMERIC(5,2) NOT NULL DEFAULT 1.0,
                description    TEXT DEFAULT '',
                updated_at     TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );
            ALTER TABLE staff_leaves ADD COLUMN IF NOT EXISTS leave_end_date DATE NULL;
            CREATE INDEX IF NOT EXISTS ix_staff_leaves_leave_date ON staff_leaves (leave_date);
            CREATE INDEX IF NOT EXISTS ix_staff_leaves_leave_end_date ON staff_leaves (leave_end_date);", transaction: trans);

        // Manual (Staff Manager-entered) leaves are keyed by leave_id, payroll mirrors by payroll_dockey: keep manual
        // leave_ids at/above the floor so COALESCE(payroll_dockey, leave_id) never collides with a DOCKEY.
        conn.Execute($@"
            DO $$
            DECLARE seq text := pg_get_serial_sequence('staff_leaves', 'leave_id'); lv bigint;
            BEGIN
                UPDATE staff_leaves SET leave_id = leave_id + {StaffLeave.ManualLeaveIdFloor}
                WHERE payroll_dockey IS NULL AND leave_id < {StaffLeave.ManualLeaveIdFloor};
                IF seq IS NOT NULL THEN
                    EXECUTE format('SELECT last_value FROM %s', seq) INTO lv;
                    IF lv < {StaffLeave.ManualLeaveIdFloor} THEN
                        PERFORM setval(seq, GREATEST({StaffLeave.ManualLeaveIdFloor},
                            COALESCE((SELECT MAX(leave_id) + 1 FROM staff_leaves), 0)), false);
                    END IF;
                END IF;
            END $$;", transaction: trans);

        // HR / Admin profile fields (Staff Manager-owned; never overwritten by the SQL Payroll resync).
        conn.Execute(@"
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS job_title            VARCHAR(120) NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS nationality          VARCHAR(80)  NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS nickname             VARCHAR(80) NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS passport_expiry_date DATE NULL;
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS bank_name            VARCHAR(120) NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS bank_account         VARCHAR(64)  NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS epf_no               VARCHAR(64)  NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS socso_no             VARCHAR(64)  NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS tax_no               VARCHAR(64)  NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS al_entitlement       NUMERIC(6,2) NULL;
            ALTER TABLE IF EXISTS staff_master ADD COLUMN IF NOT EXISTS mc_entitlement       NUMERIC(6,2) NULL;", transaction: trans);

        // File Vault index for /api/staff-files (mirrors vehicle_files; staff_id instead of vehicle_plate).
        conn.Execute(@"
            CREATE TABLE IF NOT EXISTS staff_files (
                file_id          BIGSERIAL PRIMARY KEY,
                category         VARCHAR(64)  NOT NULL DEFAULT 'Personal_File',
                staff_id         BIGINT NULL,
                display_name     VARCHAR(255) NOT NULL DEFAULT '',
                original_name    VARCHAR(255) NOT NULL DEFAULT '',
                content_type     VARCHAR(128) NOT NULL DEFAULT '',
                file_size        BIGINT NOT NULL DEFAULT 0,
                sha256_hash      VARCHAR(64)  NOT NULL DEFAULT '',
                relative_path    TEXT NOT NULL DEFAULT '',
                source           VARCHAR(64)  NOT NULL DEFAULT 'Manual',
                description      TEXT NOT NULL DEFAULT '',
                uploaded_by      VARCHAR(120) NOT NULL DEFAULT '',
                uploaded_machine VARCHAR(120) NOT NULL DEFAULT '',
                uploaded_at      TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP,
                updated_at       TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP,
                updated_by       VARCHAR(120) NULL,
                document_date    DATE NULL,
                is_deleted       BOOLEAN NOT NULL DEFAULT FALSE,
                eval_status      VARCHAR(32) NULL,
                eval_result_json JSONB NULL,
                evaluated_at     TIMESTAMPTZ NULL
            );
            CREATE INDEX IF NOT EXISTS ix_staff_files_staff_id ON staff_files (staff_id);", transaction: trans);

        // Work permits (PLKS) as history rows, one per renewal.
        conn.Execute(@"
            CREATE TABLE IF NOT EXISTS staff_work_permits (
                permit_id      BIGSERIAL PRIMARY KEY,
                staff_id       BIGINT NOT NULL REFERENCES staff_master(staff_id),
                permit_number  VARCHAR(80) NOT NULL DEFAULT '',
                renew_date     DATE NOT NULL,
                expiry_date    DATE NOT NULL,
                status         VARCHAR(32) NOT NULL DEFAULT 'Valid',
                cost           NUMERIC(12,2) NOT NULL DEFAULT 0,
                remarks        TEXT NOT NULL DEFAULT '',
                source_file_id BIGINT NULL,
                created_at     TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP,
                updated_at     TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP
            );", transaction: trans);

        // Bank account history (primary docs + payslip-detected mid-stream switches); latest row drives staff_master bank fields.
        conn.Execute(@"
            CREATE TABLE IF NOT EXISTS staff_bank_history (
                bank_history_id BIGSERIAL PRIMARY KEY,
                staff_id        BIGINT NOT NULL REFERENCES staff_master(staff_id),
                effective_date  DATE NULL,
                bank_name       VARCHAR(120) NOT NULL DEFAULT '',
                bank_account    VARCHAR(80) NOT NULL DEFAULT '',
                source_type     VARCHAR(32) NOT NULL DEFAULT 'Primary_Doc',
                source_file_id  BIGINT NULL,
                notes           TEXT NOT NULL DEFAULT '',
                created_at      TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
            );
            CREATE INDEX IF NOT EXISTS ix_staff_bank_history_staff_id ON staff_bank_history (staff_id);", transaction: trans);

        // Source file links (File Vault id only; the display name is joined from staff_files on load).
        conn.Execute(@"
            ALTER TABLE IF EXISTS staff_vehicle_licenses ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
            ALTER TABLE IF EXISTS staff_skill_licenses   ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
            ALTER TABLE IF EXISTS staff_work_permits     ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
            ALTER TABLE IF EXISTS staff_salaries         ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;
            ALTER TABLE IF EXISTS staff_leaves           ADD COLUMN IF NOT EXISTS source_file_id BIGINT NULL;", transaction: trans);

        // Leave approval workflow (existing / payroll-mirrored rows default to 'Approved').
        conn.Execute(@"
            ALTER TABLE IF EXISTS staff_leaves ADD COLUMN IF NOT EXISTS status VARCHAR(32) NOT NULL DEFAULT 'Approved';
            ALTER TABLE IF EXISTS staff_leaves ADD COLUMN IF NOT EXISTS approved_by VARCHAR(120) NOT NULL DEFAULT '';
            ALTER TABLE IF EXISTS staff_leaves ADD COLUMN IF NOT EXISTS approved_date DATE NULL;
            ALTER TABLE IF EXISTS staff_leaves ADD COLUMN IF NOT EXISTS leave_end_date DATE NULL;", transaction: trans);

        // Built-in skill license types for HR folders (CIDB green card, NIOSH safety passport).
        conn.Execute(@"
            DO $$
            BEGIN
                IF EXISTS (SELECT 1 FROM information_schema.columns
                           WHERE table_name = 'lookup_skill_license_types' AND column_name = 'skill_license_type') THEN
                    INSERT INTO lookup_skill_license_types (skill_license_type)
                    SELECT v.name FROM (VALUES ('CIDB'), ('NIOSH')) AS v(name)
                    WHERE NOT EXISTS (SELECT 1 FROM lookup_skill_license_types t WHERE UPPER(TRIM(t.skill_license_type)) = v.name)
                    ON CONFLICT DO NOTHING;
                END IF;
            END $$;", transaction: trans);
        return true;
    }

    /// <summary>
    /// Load-time schema bootstrap: lets the staff load LEFT JOIN <c>staff_files</c> / read <c>staff_work_permits</c> before
    /// the first staff save ran the migration in this process.
    /// </summary>
    public static void EnsureStaffSchema()
    {
        if (_staffHistoryConstraintsEnsured) return;
        bool ensured = false;
        Db.ExecuteInTransaction((conn, trans) => ensured = EnsureStaffHistoryConstraints(conn, trans));
        if (ensured) _staffHistoryConstraintsEnsured = true;
    }

    // -------------------------------------------------------------------------
    // 3-0. STAFF SOURCE FILE LINKS (File Vault /api/staff-files; never written by sheet saves)
    // -------------------------------------------------------------------------
    private static readonly Dictionary<string, string> StaffFileIdColumns = new(StringComparer.Ordinal)
    {
        ["staff_vehicle_licenses"] = "vehicle_license_id",
        ["staff_skill_licenses"] = "skill_license_id",
        ["staff_work_permits"] = "permit_id",
        ["staff_salaries"] = "salary_id",
        ["staff_leaves"] = StaffLeaveKeyExpr
    };

    /// <summary>Staff Leaves sheet key: SQL Payroll DOCKEY for mirrored rows, leave_id for manual rows.</summary>
    public const string StaffLeaveKeyExpr = "COALESCE(payroll_dockey, leave_id)";

    /// <summary>
    /// <c>SELECT</c> for a staff child table with the linked File Vault name joined in as <c>source_file_name</c>
    /// (shared by the Staff Manager load and <see cref="UpdateStaffChildSourceFile"/> so both map identically).
    /// </summary>
    public static string StaffChildSelectWithFile(string tableName) => $@"
        SELECT t.*, COALESCE(NULLIF(TRIM(f.display_name), ''), NULLIF(TRIM(f.original_name), ''), '') AS source_file_name
        FROM {tableName} t
        LEFT JOIN staff_files f ON f.file_id = t.source_file_id AND f.is_deleted = FALSE";

    /// <summary>Links a source file to one staff child row; returns the refreshed raw row (with source_file_name) or null.</summary>
    public static object? UpdateStaffChildSourceFile(string tableName, long rowId, long fileId)
    {
        if (rowId <= 0 || fileId < 0) return null; // fileId 0 = detach (NULL)
        if (!StaffFileIdColumns.TryGetValue(tableName ?? string.Empty, out var idCol)) return null;

        object? fresh = null;
        bool ensured = false;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            ensured = EnsureStaffHistoryConstraints(conn, trans);
            int n = conn.Execute($@"
UPDATE {tableName} SET
    source_file_id = NULLIF(@FileId, 0),
    updated_at     = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE {idCol} = @Id;", new { FileId = fileId, Id = rowId }, trans);
            if (n == 0) return;
            // Unqualified: id columns are unique to the child table (staff_files has none of them), and the leave key is an expression.
            fresh = conn.QueryFirstOrDefault($"{StaffChildSelectWithFile(tableName!)} WHERE {idCol} = @Id;", new { Id = rowId }, trans);
        });
        if (ensured) _staffHistoryConstraintsEnsured = true;
        AppLogger.Info($"[ServerDispatcher] {tableName} {rowId} source file set to {fileId}.");
        return fresh;
    }

    /// <summary>Moves <c>staff_salaries_salary_id_seq</c> forward past MAX(salary_id) (never backwards).</summary>
    private static void SyncStaffSalarySequence(System.Data.IDbConnection conn, System.Data.IDbTransaction trans)
    {
        conn.Execute(@"
            SELECT setval('staff_salaries_salary_id_seq',
                GREATEST(COALESCE((SELECT MAX(salary_id) FROM staff_salaries), 0),
                         (SELECT last_value FROM staff_salaries_salary_id_seq), 1),
                (SELECT COUNT(*) > 0 FROM staff_salaries) OR (SELECT is_called FROM staff_salaries_salary_id_seq));", transaction: trans);
    }

    // -------------------------------------------------------------------------
    // 3a. ROW PARAMETER MODELS (DateOnly projected to DateTime for Dapper)
    // -------------------------------------------------------------------------
    private sealed class StaffRow
    {
        public long StaffId { get; init; }
        public string StaffName { get; init; } = string.Empty;
        public string ShortName { get; init; } = string.Empty;
        public string Department { get; init; } = "Worker";
        public long Nric { get; init; }
        public string Passport { get; init; } = string.Empty;
        public string Phone { get; init; } = string.Empty;
        public string Email { get; init; } = string.Empty;
        public string Company { get; init; } = string.Empty;
        public DateTime JoinDate { get; init; }
        public DateTime? ResignDate { get; init; }
        public string ContractStatus { get; init; } = string.Empty;
        public string JobTitle { get; init; } = string.Empty;
        public string Nationality { get; init; } = string.Empty;
        public string Nickname { get; init; } = string.Empty;
        public DateTime? PassportExpiryDate { get; init; }
        public string BankName { get; init; } = string.Empty;
        public string BankAccount { get; init; } = string.Empty;
        public string EpfNo { get; init; } = string.Empty;
        public string SocsoNo { get; init; } = string.Empty;
        public string TaxNo { get; init; } = string.Empty;
        public decimal? AlEntitlement { get; init; }
        public decimal? McEntitlement { get; init; }
        public DateTime? ExpectedUpdatedAt { get; init; }
    }

    private sealed class WorkPermitRow
    {
        public long PermitId { get; init; }
        public long StaffId { get; init; }
        public string PermitNumber { get; init; } = string.Empty;
        public DateTime RenewDate { get; init; }
        public DateTime ExpiryDate { get; init; }
        public string Status { get; init; } = string.Empty;
        public decimal Cost { get; init; }
        public string Remarks { get; init; } = string.Empty;
        public DateTime? ExpectedUpdatedAt { get; init; }
    }

    private sealed class VehicleLicenseRow
    {
        public long VehicleLicenseId { get; init; }
        public long StaffId { get; init; }
        public string VehicleLicenseClass { get; init; } = string.Empty;
        public DateTime RenewDate { get; init; }
        public DateTime ExpiryDate { get; init; }
        public string Status { get; init; } = string.Empty;
        public decimal Cost { get; init; }
        public DateTime? ExpectedUpdatedAt { get; init; }
    }

    private sealed class SkillLicenseRow
    {
        public long SkillLicenseId { get; init; }
        public long StaffId { get; init; }
        public string SkillLicenseType { get; init; } = string.Empty;
        public DateTime RenewDate { get; init; }
        public DateTime ExpiryDate { get; init; }
        public string Status { get; init; } = string.Empty;
        public decimal Cost { get; init; }
        public DateTime? ExpectedUpdatedAt { get; init; }
    }

    /// <summary>
    /// Concurrency token as sent back to PostgreSQL. Npgsql reads <c>timestamptz</c> as UTC and <c>timestamp</c> as
    /// Unspecified; keeping that Kind round-trips the token with the column's own type (only Local is normalized).
    /// </summary>
    private static DateTime? ToConcurrencyToken(DateTime? d) =>
        d.HasValue && d.Value.Kind == DateTimeKind.Local ? DateTime.SpecifyKind(d.Value.ToUniversalTime(), DateTimeKind.Utc) : d;

    private static StaffRow ToStaffRow(StaffRecord s, DateTime? expectedUpdatedAt = null) => new()
    {
        StaffId = s.StaffID,
        StaffName = s.StaffDetails.StaffName ?? string.Empty,
        ShortName = s.StaffDetails.StaffShortName ?? string.Empty,
        Department = s.StaffDetails.Department ?? "Worker",
        Nric = s.StaffDetails.NRIC,
        Passport = s.StaffDetails.Passport ?? string.Empty,
        Phone = s.StaffDetails.Phone ?? string.Empty,
        Email = (s.StaffDetails.Email ?? string.Empty).Trim(),
        Company = (s.StaffDetails.Company ?? string.Empty).Trim(),
        JoinDate = s.StaffDetails.JoinDate.ToDateTime(TimeOnly.MinValue),
        ResignDate = s.StaffDetails.ResignDate.HasValue ? s.StaffDetails.ResignDate.Value.ToDateTime(TimeOnly.MinValue) : null,
        ContractStatus = s.StaffDetails.ContractStatus.ToString(),
        JobTitle = Clip(s.StaffDetails.JobTitle, 120),
        Nationality = Clip(s.StaffDetails.Nationality, 80),
        Nickname = Clip(s.StaffDetails.Nickname, 80),
        PassportExpiryDate = s.StaffDetails.PassportExpiryDate.HasValue ? s.StaffDetails.PassportExpiryDate.Value.ToDateTime(TimeOnly.MinValue) : null,
        BankName = Clip(s.StaffDetails.BankName, 120),
        BankAccount = Clip(s.StaffDetails.BankAccount, 64),
        EpfNo = Clip(s.StaffDetails.EpfNo, 64),
        SocsoNo = Clip(s.StaffDetails.SocsoNo, 64),
        TaxNo = Clip(s.StaffDetails.TaxNo, 64),
        AlEntitlement = RoundEntitlement(s.StaffDetails.AnnualLeaveEntitlement),
        McEntitlement = RoundEntitlement(s.StaffDetails.MedicalLeaveEntitlement),
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static string Clip(string? value, int maxLength)
    {
        string v = (value ?? string.Empty).Trim();
        return v.Length > maxLength ? v[..maxLength] : v;
    }

    private static decimal? RoundEntitlement(decimal? days) =>
        days.HasValue ? decimal.Round(days.Value, 2, MidpointRounding.AwayFromZero) : null;

    private static WorkPermitRow ToWorkPermitRow(WorkPermit p, DateTime? expectedUpdatedAt = null) => new()
    {
        PermitId = p.PermitID,
        StaffId = p.StaffID,
        PermitNumber = Clip(p.PermitNumber, 80),
        RenewDate = p.RenewDate.ToDateTime(TimeOnly.MinValue),
        ExpiryDate = p.ExpiryDate.ToDateTime(TimeOnly.MinValue),
        Status = p.Status.ToString(),
        Cost = p.Cost,
        Remarks = (p.Remarks ?? string.Empty).Trim(),
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static VehicleLicenseRow ToVehicleLicenseRow(VehicleLicense l, DateTime? expectedUpdatedAt = null) => new()
    {
        VehicleLicenseId = l.VehicleLicenseID,
        StaffId = l.StaffID,
        VehicleLicenseClass = l.VehicleLicenseClass.ToString(),
        RenewDate = l.RenewDate.ToDateTime(TimeOnly.MinValue),
        ExpiryDate = l.ExpiryDate.ToDateTime(TimeOnly.MinValue),
        Status = l.VehicleLicenseStatus.ToString(),
        Cost = l.Cost,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static SkillLicenseRow ToSkillLicenseRow(SkillLicense l, DateTime? expectedUpdatedAt = null) => new()
    {
        SkillLicenseId = l.SkillLicenseID,
        StaffId = l.StaffID,
        SkillLicenseType = (l.SkillLicenseType ?? string.Empty).Trim(),
        RenewDate = l.RenewDate.ToDateTime(TimeOnly.MinValue),
        ExpiryDate = l.ExpiryDate.ToDateTime(TimeOnly.MinValue),
        Status = l.SkillLicenseStatus.ToString(),
        Cost = l.Cost,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private sealed class StaffSalaryRow
    {
        public long SalaryId { get; init; }
        public long StaffId { get; init; }
        public DateTime EffectiveDate { get; init; }
        public decimal? SalaryBefore { get; init; }
        public string SalaryBeforeBasis { get; init; } = "None";
        public string SalaryBasis { get; init; } = "Monthly";
        public decimal SalaryRate { get; init; }
        public string Remarks { get; init; } = string.Empty;
        public DateTime? ExpectedUpdatedAt { get; init; }
    }

    private static StaffSalaryRow ToStaffSalaryRow(StaffSalary s, bool ignoreLocalId = false, DateTime? expectedUpdatedAt = null) => new()
    {
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt),
        SalaryId = ignoreLocalId ? 0 : s.SalaryID,
        StaffId = s.StaffID,
        EffectiveDate = s.EffectiveDate.ToDateTime(TimeOnly.MinValue),
        SalaryBefore = s.SalaryBefore.HasValue ? decimal.Round(s.SalaryBefore.Value, 2, MidpointRounding.AwayFromZero) : null,
        SalaryBeforeBasis = (s.SalaryBefore.HasValue ? s.SalaryBeforeBasis : SalaryBasis.None).ToString(),
        SalaryBasis = s.SalaryBasis.ToString(),
        SalaryRate = decimal.Round(s.SalaryRate, 2, MidpointRounding.AwayFromZero),
        Remarks = (s.Remarks ?? string.Empty).Trim()
    };

    private static bool IsValidStaffSalary(StaffSalary s) => s.StaffID > 0 && s.SalaryBasis != SalaryBasis.None && s.SalaryRate > 0m;

    private static bool IsValidVehicleLicense(VehicleLicense l) => l.StaffID > 0 && l.VehicleLicenseClass != VehicleLicenseClass.None;
    private static bool IsValidSkillLicense(SkillLicense l) => l.StaffID > 0 && !string.IsNullOrWhiteSpace(l.SkillLicenseType);
    private static bool IsValidWorkPermit(WorkPermit p) => p.StaffID > 0;

    // -------------------------------------------------------------------------
    // 3b. SQL (updated_at always strictly increases so concurrency tokens never repeat)
    // -------------------------------------------------------------------------
    private const string SqlStaffInsert = @"
        INSERT INTO staff_master (
            staff_id, staff_name, short_name, department, nric, passport, phone, email, company, join_date, resign_date, contract_status,
            job_title, nationality, nickname, passport_expiry_date, bank_name, bank_account, epf_no, socso_no, tax_no, al_entitlement, mc_entitlement, updated_at
        )
        VALUES (
            @StaffId, @StaffName, @ShortName, @Department, @Nric, @Passport, @Phone, @Email, @Company, @JoinDate, @ResignDate, @ContractStatus,
            @JobTitle, @Nationality, @Nickname, @PassportExpiryDate, @BankName, @BankAccount, @EpfNo, @SocsoNo, @TaxNo, @AlEntitlement, @McEntitlement, clock_timestamp()
        )";

    private const string SqlStaffUpsert = SqlStaffInsert + @"
        ON CONFLICT (staff_id) DO UPDATE SET
            staff_name      = EXCLUDED.staff_name,
            short_name      = EXCLUDED.short_name,
            department      = EXCLUDED.department,
            nric            = EXCLUDED.nric,
            passport        = EXCLUDED.passport,
            phone           = EXCLUDED.phone,
            email           = EXCLUDED.email,
            company         = EXCLUDED.company,
            join_date       = EXCLUDED.join_date,
            resign_date     = EXCLUDED.resign_date,
            contract_status = EXCLUDED.contract_status,
            job_title            = EXCLUDED.job_title,
            nationality          = EXCLUDED.nationality,
            nickname             = EXCLUDED.nickname,
            passport_expiry_date = EXCLUDED.passport_expiry_date,
            bank_name            = EXCLUDED.bank_name,
            bank_account         = EXCLUDED.bank_account,
            epf_no               = EXCLUDED.epf_no,
            socso_no             = EXCLUDED.socso_no,
            tax_no               = EXCLUDED.tax_no,
            al_entitlement       = EXCLUDED.al_entitlement,
            mc_entitlement       = EXCLUDED.mc_entitlement,
            updated_at      = GREATEST(clock_timestamp(), staff_master.updated_at + INTERVAL '1 millisecond');";

    private const string SqlStaffInsertIfAbsent = SqlStaffInsert + @"
        ON CONFLICT (staff_id) DO NOTHING;";

    private const string SqlStaffConditionalUpdate = @"
        UPDATE staff_master SET
            staff_name      = @StaffName,
            short_name      = @ShortName,
            department      = @Department,
            nric            = @Nric,
            passport        = @Passport,
            phone           = @Phone,
            email           = @Email,
            company         = @Company,
            join_date       = @JoinDate,
            resign_date     = @ResignDate,
            contract_status = @ContractStatus,
            job_title            = @JobTitle,
            nationality          = @Nationality,
            nickname             = @Nickname,
            passport_expiry_date = @PassportExpiryDate,
            bank_name            = @BankName,
            bank_account         = @BankAccount,
            epf_no               = @EpfNo,
            socso_no             = @SocsoNo,
            tax_no               = @TaxNo,
            al_entitlement       = @AlEntitlement,
            mc_entitlement       = @McEntitlement,
            updated_at      = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE staff_id = @StaffId
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    private const string SqlWorkPermitInsertNewId = @"
        INSERT INTO staff_work_permits (permit_id, staff_id, permit_number, renew_date, expiry_date, status, cost, remarks, updated_at)
        VALUES (nextval('staff_work_permits_permit_id_seq'), @StaffId, @PermitNumber, @RenewDate, @ExpiryDate, @Status, @Cost, @Remarks, clock_timestamp());";

    private const string SqlWorkPermitUpsert = @"
        INSERT INTO staff_work_permits (permit_id, staff_id, permit_number, renew_date, expiry_date, status, cost, remarks, updated_at)
        VALUES (@PermitId, @StaffId, @PermitNumber, @RenewDate, @ExpiryDate, @Status, @Cost, @Remarks, clock_timestamp())
        ON CONFLICT (permit_id) DO UPDATE SET
            staff_id      = EXCLUDED.staff_id,
            permit_number = EXCLUDED.permit_number,
            renew_date    = EXCLUDED.renew_date,
            expiry_date   = EXCLUDED.expiry_date,
            status        = EXCLUDED.status,
            cost          = EXCLUDED.cost,
            remarks       = EXCLUDED.remarks,
            updated_at    = GREATEST(clock_timestamp(), staff_work_permits.updated_at + INTERVAL '1 millisecond');";

    private const string SqlWorkPermitConditionalUpdate = @"
        UPDATE staff_work_permits SET
            staff_id      = @StaffId,
            permit_number = @PermitNumber,
            renew_date    = @RenewDate,
            expiry_date   = @ExpiryDate,
            status        = @Status,
            cost          = @Cost,
            remarks       = @Remarks,
            updated_at    = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE permit_id = @PermitId
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    private const string SqlVehicleLicenseInsertNewId = @"
        INSERT INTO staff_vehicle_licenses (vehicle_license_id, staff_id, vehicle_license_class, renew_date, expiry_date, status, cost, updated_at)
        VALUES (nextval('staff_vehicle_licenses_vehicle_license_id_seq'), @StaffId, @VehicleLicenseClass, @RenewDate, @ExpiryDate, @Status, @Cost, clock_timestamp());";

    private const string SqlVehicleLicenseUpsert = @"
        INSERT INTO staff_vehicle_licenses (vehicle_license_id, staff_id, vehicle_license_class, renew_date, expiry_date, status, cost, updated_at)
        VALUES (@VehicleLicenseId, @StaffId, @VehicleLicenseClass, @RenewDate, @ExpiryDate, @Status, @Cost, clock_timestamp())
        ON CONFLICT (vehicle_license_id) DO UPDATE SET
            staff_id              = EXCLUDED.staff_id,
            vehicle_license_class = EXCLUDED.vehicle_license_class,
            renew_date            = EXCLUDED.renew_date,
            expiry_date           = EXCLUDED.expiry_date,
            status                = EXCLUDED.status,
            cost                  = EXCLUDED.cost,
            updated_at            = GREATEST(clock_timestamp(), staff_vehicle_licenses.updated_at + INTERVAL '1 millisecond');";

    private const string SqlVehicleLicenseConditionalUpdate = @"
        UPDATE staff_vehicle_licenses SET
            staff_id              = @StaffId,
            vehicle_license_class = @VehicleLicenseClass,
            renew_date            = @RenewDate,
            expiry_date           = @ExpiryDate,
            status                = @Status,
            cost                  = @Cost,
            updated_at            = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE vehicle_license_id = @VehicleLicenseId
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    private const string SqlSkillLicenseInsertNewId = @"
        INSERT INTO staff_skill_licenses (skill_license_id, staff_id, skill_license_type, renew_date, expiry_date, status, cost, updated_at)
        VALUES (nextval('staff_skill_licenses_skill_license_id_seq'), @StaffId, @SkillLicenseType, @RenewDate, @ExpiryDate, @Status, @Cost, clock_timestamp());";

    private const string SqlSkillLicenseUpsert = @"
        INSERT INTO staff_skill_licenses (skill_license_id, staff_id, skill_license_type, renew_date, expiry_date, status, cost, updated_at)
        VALUES (@SkillLicenseId, @StaffId, @SkillLicenseType, @RenewDate, @ExpiryDate, @Status, @Cost, clock_timestamp())
        ON CONFLICT (skill_license_id) DO UPDATE SET
            staff_id           = EXCLUDED.staff_id,
            skill_license_type = EXCLUDED.skill_license_type,
            renew_date         = EXCLUDED.renew_date,
            expiry_date        = EXCLUDED.expiry_date,
            status             = EXCLUDED.status,
            cost               = EXCLUDED.cost,
            updated_at         = GREATEST(clock_timestamp(), staff_skill_licenses.updated_at + INTERVAL '1 millisecond');";

    private const string SqlSkillLicenseConditionalUpdate = @"
        UPDATE staff_skill_licenses SET
            staff_id           = @StaffId,
            skill_license_type = @SkillLicenseType,
            renew_date         = @RenewDate,
            expiry_date        = @ExpiryDate,
            status             = @Status,
            cost               = @Cost,
            updated_at         = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE skill_license_id = @SkillLicenseId
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    // -------------------------------------------------------------------------
    // 3b2. REVIEW COLUMNS (review_status / review_reason / reviewed_by / reviewed_at), probe-gated
    // -------------------------------------------------------------------------
    private static readonly HashSet<string> _staffReviewTablesKnown = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>True once <c>&lt;table&gt;.review_status</c> exists (migration applied). Only positive results are cached; probe errors fall back to "absent".</summary>
    private static bool ReviewColumnsAvailable(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, string table)
    {
        lock (_staffReviewTablesKnown) { if (_staffReviewTablesKnown.Contains(table)) return true; }
        try
        {
            bool has = conn.ExecuteScalar<int?>(
                "SELECT 1 FROM information_schema.columns WHERE table_name = @T AND column_name = 'review_status' LIMIT 1;",
                new { T = table }, trans) is 1;
            if (has) lock (_staffReviewTablesKnown) _staffReviewTablesKnown.Add(table);
            return has;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffDispatcher] review_status probe failed for {table}, skipping review columns: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Stamps the review columns onto already-saved rows (keyed by <paramref name="keyColumn"/> &gt; 0). Rows still at the
    /// untouched default (Approved, no reviewer/reason) are skipped so a sheet without a "Review Status" column never
    /// overwrites a server-side Pending/Rejected state. New rows (key 0) keep the column default from the migration.
    /// No-op when the migration has not been applied.
    /// </summary>
    private static void PersistReviewColumns<T>(System.Data.IDbConnection conn, System.Data.IDbTransaction trans,
        string table, string keyColumn, IEnumerable<T> rows, Func<T, long> key, string extraWhere = "") where T : IReviewableRow
    {
        var items = rows.Where(r => r != null && key(r) > 0 &&
                (r.ReviewStatus != ReviewStatus.Approved || !string.IsNullOrWhiteSpace(r.ReviewedBy) || !string.IsNullOrWhiteSpace(r.ReviewReason)))
            .GroupBy(key).Select(g => g.Last())
            .Select(r => new
            {
                Id = key(r),
                Status = r.ReviewStatus.ToString(),
                Reason = Clip(r.ReviewReason ?? string.Empty, 500),
                By = Clip(r.ReviewedBy ?? string.Empty, 120),
                At = r.ReviewedAt
            }).ToList();
        if (items.Count == 0 || !ReviewColumnsAvailable(conn, trans, table)) return;

        conn.Execute($@"
            UPDATE {table} SET
                review_status = @Status,
                review_reason = NULLIF(@Reason, ''),
                reviewed_by   = NULLIF(@By, ''),
                reviewed_at   = @At
            WHERE {keyColumn} = @Id{extraWhere}
              AND (review_status IS DISTINCT FROM @Status
                   OR review_reason IS DISTINCT FROM NULLIF(@Reason, '')
                   OR reviewed_by IS DISTINCT FROM NULLIF(@By, ''));", items, trans);
    }

    /// <summary>String-keyed variant of <see cref="PersistReviewColumns{T}"/> (vehicle_plate / project_id); keys are trimmed + upper-cased.</summary>
    private static void PersistReviewColumnsByKey<T>(System.Data.IDbConnection conn, System.Data.IDbTransaction trans,
        string table, string keyColumn, IEnumerable<T> rows, Func<T, string> key, string extraWhere = "") where T : IReviewableRow
    {
        string Norm(T r) => (key(r) ?? string.Empty).Trim().ToUpperInvariant();
        var items = rows.Where(r => r != null && Norm(r).Length > 0 &&
                (r.ReviewStatus != ReviewStatus.Approved || !string.IsNullOrWhiteSpace(r.ReviewedBy) || !string.IsNullOrWhiteSpace(r.ReviewReason)))
            .GroupBy(Norm).Select(g => g.Last())
            .Select(r => new
            {
                Id = Norm(r),
                Status = r.ReviewStatus.ToString(),
                Reason = Clip(r.ReviewReason ?? string.Empty, 500),
                By = Clip(r.ReviewedBy ?? string.Empty, 120),
                At = r.ReviewedAt
            }).ToList();
        if (items.Count == 0 || !ReviewColumnsAvailable(conn, trans, table)) return;

        conn.Execute($@"
            UPDATE {table} SET
                review_status = @Status,
                review_reason = NULLIF(@Reason, ''),
                reviewed_by   = NULLIF(@By, ''),
                reviewed_at   = @At
            WHERE UPPER({keyColumn}) = @Id{extraWhere}
              AND (review_status IS DISTINCT FROM @Status
                   OR review_reason IS DISTINCT FROM NULLIF(@Reason, '')
                   OR reviewed_by IS DISTINCT FROM NULLIF(@By, ''));", items, trans);
    }

    private static IEnumerable<T> AllDeltaRows<T>(TableDelta<T> b) => b.FallbackUpsert.Concat(b.Added).Concat(b.Modified.Select(m => m.Record));

    /// <summary>Review columns for vehicle_master + the reviewable child tables (maintenance / services are ProofOnly and untouched).</summary>
    private static void PersistVehicleReviewColumns(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, VehicleDeltaPayload delta)
    {
        PersistReviewColumnsByKey(conn, trans, "vehicle_master", "vehicle_plate", AllDeltaRows(delta.Vehicles), v => v.VehiclePlate);
        PersistReviewColumns(conn, trans, "vehicle_permits", "permit_id", AllDeltaRows(delta.Permits), p => p.PermitID);
        PersistReviewColumns(conn, trans, "vehicle_road_taxes", "road_tax_id", AllDeltaRows(delta.RoadTaxes), r => r.RoadTaxID);
        PersistReviewColumns(conn, trans, "vehicle_inspections", "inspection_id", AllDeltaRows(delta.Inspections), i => i.InspectionID);
        PersistReviewColumns(conn, trans, "vehicle_insurances", "insurance_id", AllDeltaRows(delta.Insurances), i => i.InsuranceID);
        PersistReviewColumns(conn, trans, "vehicle_odometers", "odometer_id", AllDeltaRows(delta.OdometerLogs), o => o.OdometerID);
    }

    private static void PersistStaffReviewColumns(System.Data.IDbConnection conn, System.Data.IDbTransaction trans,
        IEnumerable<StaffRecord> staff, IEnumerable<VehicleLicense> vehicle, IEnumerable<SkillLicense> skill,
        IEnumerable<WorkPermit> permits, IEnumerable<StaffSalary> salaries, IEnumerable<StaffLeave> leaves)
    {
        PersistReviewColumns(conn, trans, "staff_master", "staff_id", staff, s => s.StaffID);
        PersistReviewColumns(conn, trans, "staff_vehicle_licenses", "vehicle_license_id", vehicle, l => l.VehicleLicenseID);
        PersistReviewColumns(conn, trans, "staff_skill_licenses", "skill_license_id", skill, l => l.SkillLicenseID);
        PersistReviewColumns(conn, trans, "staff_work_permits", "permit_id", permits, p => p.PermitID);
        PersistReviewColumns(conn, trans, "staff_salaries", "salary_id", salaries, w => w.SalaryID);
        // Payroll-mirrored leaves (payroll_dockey) are SQL Payroll authoritative: only manual rows carry review state.
        PersistReviewColumns(conn, trans, "staff_leaves", "leave_id", leaves.Where(l => !IsPayrollLeave(l)), l => l.LeaveID, " AND payroll_dockey IS NULL");
    }

    // -------------------------------------------------------------------------
    // 3c. UPSERT-ONLY HELPERS (offline pending upload / no-baseline fallback)
    // -------------------------------------------------------------------------
    /// <summary>
    /// Upserts salary history. Rows with a server <c>salary_id</c> upsert by ID; new rows take a sequence ID and merge
    /// on the natural key (staff, effective date, basis, rate), so re-syncing SQL Payroll never duplicates history.
    /// </summary>
    private static void PersistStaffSalaries(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, IEnumerable<StaffSalary> salaries, bool ignoreLocalIds = false)
    {
        var items = salaries.Where(IsValidStaffSalary)
            .Select(s => ToStaffSalaryRow(s, ignoreLocalIds))
            .ToList();

        // Deduplicate on each statement's conflict key BEFORE chunking: ON CONFLICT DO UPDATE must never touch
        // the same row twice within one statement (SQLSTATE 21000).
        var withId = items.Where(i => i.SalaryId > 0)
            .GroupBy(r => r.SalaryId)
            .Select(g => g.Last())
            .ToList();
        var withoutId = items.Where(i => i.SalaryId <= 0)
            .GroupBy(r => (r.StaffId, r.EffectiveDate, r.SalaryBasis, r.SalaryRate))
            .Select(g => g.Last())
            .ToList();

        if (withId.Count > 0)
        {
            foreach (var chunk in withId.Chunk(BulkUnnestBatchSize))
                conn.Execute(SqlStaffSalaryBulkUpsertById, ToStaffSalaryArrays(chunk), trans);
            SyncStaffSalarySequence(conn, trans); // explicit IDs must never be handed out again by nextval
        }
        foreach (var chunk in withoutId.Chunk(BulkUnnestBatchSize))
            conn.Execute(SqlStaffSalaryBulkInsertNewId, ToStaffSalaryArrays(chunk), trans);
    }

    /// <summary>Rows per <c>UNNEST</c> statement: keeps each round-trip well inside Npgsql's command timeout.</summary>
    private const int BulkUnnestBatchSize = 5000;

    private const string SqlStaffSalaryBulkUpsertById = @"
        INSERT INTO staff_salaries (salary_id, staff_id, effective_date, salary_before, salary_before_basis, salary_basis, salary_rate, remarks, updated_at)
        SELECT t.salary_id, t.staff_id, t.effective_date::date, t.salary_before, t.salary_before_basis, t.salary_basis, t.salary_rate, t.remarks, clock_timestamp()
        FROM UNNEST(
            @SalaryIds::bigint[], @StaffIds::bigint[], @EffectiveDates::text[], @SalaryBefores::numeric[],
            @SalaryBeforeBases::text[], @SalaryBases::text[], @SalaryRates::numeric[], @Remarks::text[])
            AS t(salary_id, staff_id, effective_date, salary_before, salary_before_basis, salary_basis, salary_rate, remarks)
        ON CONFLICT (salary_id) DO UPDATE SET
            staff_id            = EXCLUDED.staff_id,
            effective_date      = EXCLUDED.effective_date,
            salary_before       = EXCLUDED.salary_before,
            salary_before_basis = EXCLUDED.salary_before_basis,
            salary_basis        = EXCLUDED.salary_basis,
            salary_rate         = EXCLUDED.salary_rate,
            remarks             = EXCLUDED.remarks,
            updated_at          = GREATEST(clock_timestamp(), staff_salaries.updated_at + INTERVAL '1 millisecond')
        WHERE staff_salaries.staff_id            IS DISTINCT FROM EXCLUDED.staff_id
           OR staff_salaries.effective_date      IS DISTINCT FROM EXCLUDED.effective_date
           OR staff_salaries.salary_before       IS DISTINCT FROM EXCLUDED.salary_before
           OR staff_salaries.salary_before_basis IS DISTINCT FROM EXCLUDED.salary_before_basis
           OR staff_salaries.salary_basis        IS DISTINCT FROM EXCLUDED.salary_basis
           OR staff_salaries.salary_rate         IS DISTINCT FROM EXCLUDED.salary_rate
           OR staff_salaries.remarks             IS DISTINCT FROM EXCLUDED.remarks;";

    // Shares ToStaffSalaryArrays with the by-ID upsert; SalaryIds is unused here (new rows take nextval).
    private const string SqlStaffSalaryBulkInsertNewId = @"
        INSERT INTO staff_salaries (salary_id, staff_id, effective_date, salary_before, salary_before_basis, salary_basis, salary_rate, remarks, updated_at)
        SELECT nextval('staff_salaries_salary_id_seq'), t.staff_id, t.effective_date::date, t.salary_before, t.salary_before_basis, t.salary_basis, t.salary_rate, t.remarks, clock_timestamp()
        FROM UNNEST(
            @StaffIds::bigint[], @EffectiveDates::text[], @SalaryBefores::numeric[],
            @SalaryBeforeBases::text[], @SalaryBases::text[], @SalaryRates::numeric[], @Remarks::text[])
            AS t(staff_id, effective_date, salary_before, salary_before_basis, salary_basis, salary_rate, remarks)
        ON CONFLICT (staff_id, effective_date, salary_basis, salary_rate) DO UPDATE SET
            salary_before       = EXCLUDED.salary_before,
            salary_before_basis = EXCLUDED.salary_before_basis,
            remarks             = EXCLUDED.remarks,
            updated_at          = GREATEST(clock_timestamp(), staff_salaries.updated_at + INTERVAL '1 millisecond')
        WHERE staff_salaries.salary_before       IS DISTINCT FROM EXCLUDED.salary_before
           OR staff_salaries.salary_before_basis IS DISTINCT FROM EXCLUDED.salary_before_basis
           OR staff_salaries.remarks             IS DISTINCT FROM EXCLUDED.remarks;";

    // Salary write-sheet edits never touch source_file_id (owned by File Vault link commands).
    private const string SqlStaffSalaryConditionalUpdate = @"
        UPDATE staff_salaries SET
            staff_id            = @StaffId,
            effective_date      = @EffectiveDate,
            salary_before       = @SalaryBefore,
            salary_before_basis = @SalaryBeforeBasis,
            salary_basis        = @SalaryBasis,
            salary_rate         = @SalaryRate,
            remarks             = @Remarks,
            updated_at          = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE salary_id = @SalaryId
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    private const string SqlStaffSalaryUpdateById = @"
        UPDATE staff_salaries SET
            staff_id            = @StaffId,
            effective_date      = @EffectiveDate,
            salary_before       = @SalaryBefore,
            salary_before_basis = @SalaryBeforeBasis,
            salary_basis        = @SalaryBasis,
            salary_rate         = @SalaryRate,
            remarks             = @Remarks,
            updated_at          = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE salary_id = @SalaryId;";

    private static object ToStaffSalaryArrays(StaffSalaryRow[] chunk) => new
    {
        SalaryIds = chunk.Select(r => r.SalaryId).ToArray(),
        StaffIds = chunk.Select(r => r.StaffId).ToArray(),
        EffectiveDates = chunk.Select(r => r.EffectiveDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)).ToArray(),
        SalaryBefores = chunk.Select(r => r.SalaryBefore).ToArray(),
        SalaryBeforeBases = chunk.Select(r => r.SalaryBeforeBasis).ToArray(),
        SalaryBases = chunk.Select(r => r.SalaryBasis).ToArray(),
        SalaryRates = chunk.Select(r => r.SalaryRate).ToArray(),
        Remarks = chunk.Select(r => r.Remarks).ToArray()
    };

    private const string SqlStaffLeaveBulkUpsertByDocKey = @"
        INSERT INTO staff_leaves (payroll_dockey, staff_id, leave_date, leave_type, leave_day, description, updated_at)
        SELECT t.payroll_dockey, t.staff_id, t.leave_date::date, t.leave_type, t.leave_day, t.description, clock_timestamp()
        FROM UNNEST(
            @DocKeys::bigint[], @StaffIds::bigint[], @LeaveDates::text[],
            @LeaveTypes::text[], @LeaveDays::numeric[], @Descriptions::text[])
            AS t(payroll_dockey, staff_id, leave_date, leave_type, leave_day, description)
        ON CONFLICT (payroll_dockey) DO UPDATE SET
            staff_id    = EXCLUDED.staff_id,
            leave_date  = EXCLUDED.leave_date,
            leave_type  = EXCLUDED.leave_type,
            leave_day   = EXCLUDED.leave_day,
            description = EXCLUDED.description,
            updated_at  = GREATEST(clock_timestamp(), staff_leaves.updated_at + INTERVAL '1 millisecond')
        WHERE staff_leaves.staff_id    IS DISTINCT FROM EXCLUDED.staff_id
           OR staff_leaves.leave_date  IS DISTINCT FROM EXCLUDED.leave_date
           OR staff_leaves.leave_type  IS DISTINCT FROM EXCLUDED.leave_type
           OR staff_leaves.leave_day   IS DISTINCT FROM EXCLUDED.leave_day
           OR staff_leaves.description IS DISTINCT FROM EXCLUDED.description;";

    private sealed class StaffLeaveRow
    {
        public long LeaveId { get; init; }
        public long StaffId { get; init; }
        public DateTime LeaveDate { get; init; }
        public DateTime? LeaveEndDate { get; init; }
        public string LeaveType { get; init; } = string.Empty;
        public decimal LeaveDay { get; init; }
        public string Description { get; init; } = string.Empty;
        public string Status { get; init; } = nameof(StaffLeaveStatus.Unapproved);
        public string ApprovedBy { get; init; } = string.Empty;
        public DateTime? ApprovedDate { get; init; }
        public DateTime? ExpectedUpdatedAt { get; init; }
        public string ReviewStatus { get; init; } = nameof(SKSB_App.Core.Types.ReviewStatus.Pending_Review);
    }

    private static StaffLeaveRow ToStaffLeaveRow(StaffLeave l, DateTime? expectedUpdatedAt = null) => new()
    {
        LeaveId = l.LeaveID,
        StaffId = l.StaffID,
        LeaveDate = l.LeaveDate.ToDateTime(TimeOnly.MinValue),
        LeaveEndDate = l.LeaveEndDate.HasValue && l.LeaveEndDate.Value > l.LeaveDate ? l.LeaveEndDate.Value.ToDateTime(TimeOnly.MinValue) : (DateTime?)null,
        LeaveType = Clip(l.LeaveType, 64),
        LeaveDay = decimal.Round(l.LeaveDay, 2, MidpointRounding.AwayFromZero),
        Description = (l.Description ?? string.Empty).Trim(),
        Status = l.Status.ToString(),
        ReviewStatus = ReviewPolicy.MapLeaveStatus(l.Status).ToString(),
        ApprovedBy = Clip(l.ApprovedBy ?? string.Empty, 120),
        ApprovedDate = l.ApprovedDate?.ToDateTime(TimeOnly.MinValue),
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static bool IsPayrollLeave(StaffLeave l) => l.PayrollDocKey is > 0 && l.PayrollDocKey == l.LeaveID;
    private static bool IsValidManualLeave(StaffLeave l) =>
        l != null && !IsPayrollLeave(l) && l.StaffID > 0 && l.LeaveDay > 0m && !string.IsNullOrWhiteSpace(l.LeaveType)
        && !(l.LeaveEndDate.HasValue && l.LeaveEndDate.Value < l.LeaveDate);

    private const string SqlStaffLeaveInsertNewId = @"
        INSERT INTO staff_leaves (leave_id, payroll_dockey, staff_id, leave_date, leave_end_date, leave_type, leave_day, description, status, review_status, approved_by, approved_date, updated_at)
        VALUES (nextval(pg_get_serial_sequence('staff_leaves', 'leave_id')), NULL, @StaffId, @LeaveDate, @LeaveEndDate, @LeaveType, @LeaveDay, @Description, @Status, @ReviewStatus, @ApprovedBy, @ApprovedDate, clock_timestamp());";

    /// <summary>
    /// Manual rows only (never touches a payroll-mirrored row sharing the leave_id). Never inserts a client-chosen
    /// leave_id (that would later collide with the sequence): callers insert a new ID when 0 rows were updated.
    /// </summary>
    private const string SqlStaffLeaveUpdateById = @"
        UPDATE staff_leaves SET
            staff_id    = @StaffId,
            leave_date  = @LeaveDate,
            leave_end_date = @LeaveEndDate,
            leave_type  = @LeaveType,
            leave_day   = @LeaveDay,
            description = @Description,
            status        = @Status,
            approved_by   = @ApprovedBy,
            approved_date = @ApprovedDate,
            updated_at  = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE leave_id = @LeaveId AND payroll_dockey IS NULL;";

    private static void UpdateOrInsertManualLeave(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, StaffLeaveRow row)
    {
        if (row.LeaveId >= StaffLeave.ManualLeaveIdFloor && conn.Execute(SqlStaffLeaveUpdateById, row, trans) > 0) return;
        if (row.LeaveId > 0 && row.LeaveId < StaffLeave.ManualLeaveIdFloor)
        {
            AppLogger.Warn($"UpdateOrInsertManualLeave: skipped leave_id={row.LeaveId} (staff_id={row.StaffId}); payroll-range IDs are never inserted as manual leaves.");
            return;
        }
        conn.Execute(SqlStaffLeaveInsertNewId, row, trans);
    }

    private const string SqlStaffLeaveConditionalUpdate = @"
        UPDATE staff_leaves SET
            staff_id    = @StaffId,
            leave_date  = @LeaveDate,
            leave_end_date = @LeaveEndDate,
            leave_type  = @LeaveType,
            leave_day   = @LeaveDay,
            description = @Description,
            status        = @Status,
            approved_by   = @ApprovedBy,
            approved_date = @ApprovedDate,
            updated_at  = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE leave_id = @LeaveId AND payroll_dockey IS NULL
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    /// <summary>
    /// Manual leaves (no <see cref="StaffLeave.PayrollDocKey"/>): existing server rows are updated by <c>leave_id</c>,
    /// everything else takes a new sequence ID. Payroll mirrors go through <see cref="PersistStaffLeaves"/>.
    /// </summary>
    private static void PersistManualStaffLeaves(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, IEnumerable<StaffLeave> leaves)
    {
        foreach (var row in leaves.Where(IsValidManualLeave).Select(l => ToStaffLeaveRow(l)))
            UpdateOrInsertManualLeave(conn, trans, row);
    }

    /// <summary>
    /// Upserts leave rows mirrored from SQL Payroll <c>LV_APP</c> by <c>payroll_dockey</c> (= <see cref="StaffLeave.LeaveID"/>)
    /// in chunked <c>UNNEST</c> statements (tens of thousands of rows would otherwise exceed the command timeout).
    /// SQL Payroll is authoritative, so no concurrency checks and no deletes. Manual rows are routed to
    /// <see cref="PersistManualStaffLeaves"/>.
    /// </summary>
    private static void PersistStaffLeaves(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, IEnumerable<StaffLeave> leaves)
    {
        var all = leaves.Where(l => l != null).ToList();
        PersistManualStaffLeaves(conn, trans, all.Where(l => !IsPayrollLeave(l)));

        // Deduplicate on payroll_dockey BEFORE chunking so ON CONFLICT never hits the same row twice (SQLSTATE 21000).
        var rows = all
            .Where(l => IsPayrollLeave(l) && l.StaffID > 0)
            .GroupBy(l => l.LeaveID)
            .Select(g => g.Last())
            .ToList();

        foreach (var chunk in rows.Chunk(BulkUnnestBatchSize))
        {
            conn.Execute(SqlStaffLeaveBulkUpsertByDocKey, new
            {
                DocKeys = chunk.Select(l => (long)l.LeaveID).ToArray(),
                StaffIds = chunk.Select(l => (long)l.StaffID).ToArray(),
                LeaveDates = chunk.Select(l => l.LeaveDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)).ToArray(),
                LeaveTypes = chunk.Select(l => (l.LeaveType ?? string.Empty).Trim()).ToArray(),
                LeaveDays = chunk.Select(l => l.LeaveDay).ToArray(),
                Descriptions = chunk.Select(l => (l.Description ?? string.Empty).Trim()).ToArray()
            }, trans);
        }
    }

    private static void UpsertStaffRows(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, IEnumerable<StaffRecord> staff)
    {
        var rows = staff.Where(s => s.StaffID > 0).Select(s => ToStaffRow(s)).ToList();
        if (rows.Count > 0) conn.Execute(SqlStaffUpsert, rows, trans);
    }

    /// <summary>Upserts by <c>vehicle_license_id</c>; rows without an ID get a server sequence ID.</summary>
    private static void PersistStaffVehicleLicenses(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, IEnumerable<VehicleLicense> licenses)
    {
        var items = licenses.Where(IsValidVehicleLicense).Select(l => ToVehicleLicenseRow(l)).ToList();
        var withId = items.Where(i => i.VehicleLicenseId > 0).ToList();
        var withoutId = items.Where(i => i.VehicleLicenseId <= 0).ToList();

        if (withId.Count > 0) conn.Execute(SqlVehicleLicenseUpsert, withId, trans);
        if (withoutId.Count > 0) conn.Execute(SqlVehicleLicenseInsertNewId, withoutId, trans);
    }

    /// <summary>Upserts by <c>skill_license_id</c>; rows without an ID get a server sequence ID.</summary>
    private static void PersistStaffSkillLicenses(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, IEnumerable<SkillLicense> licenses)
    {
        var items = licenses.Where(IsValidSkillLicense).Select(l => ToSkillLicenseRow(l)).ToList();
        var withId = items.Where(i => i.SkillLicenseId > 0).ToList();
        var withoutId = items.Where(i => i.SkillLicenseId <= 0).ToList();

        if (withId.Count > 0) conn.Execute(SqlSkillLicenseUpsert, withId, trans);
        if (withoutId.Count > 0) conn.Execute(SqlSkillLicenseInsertNewId, withoutId, trans);
    }

    /// <summary>Upserts by <c>permit_id</c>; rows without an ID get a server sequence ID.</summary>
    private static void PersistStaffWorkPermits(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, IEnumerable<WorkPermit> permits)
    {
        var items = permits.Where(IsValidWorkPermit).Select(p => ToWorkPermitRow(p)).ToList();
        var withId = items.Where(i => i.PermitId > 0).ToList();
        var withoutId = items.Where(i => i.PermitId <= 0).ToList();

        if (withId.Count > 0) conn.Execute(SqlWorkPermitUpsert, withId, trans);
        if (withoutId.Count > 0) conn.Execute(SqlWorkPermitInsertNewId, withoutId, trans);
    }

    // -------------------------------------------------------------------------
    // 3d. DELTA SAVE WITH OPTIMISTIC CONCURRENCY
    // -------------------------------------------------------------------------
    /// <summary>
    /// Writes only Added / Modified rows. Modified rows are updated only when the server <c>updated_at</c> still
    /// matches the loaded baseline; any mismatch (or a staff ID added concurrently by another user) is collected
    /// and raised as <see cref="ConcurrencyConflictException"/>, rolling back the entire transaction.
    /// <paramref name="forceOverwrite"/> skips the checks and upserts unconditionally.
    /// </summary>
    public static void PersistStaffDelta(StaffDeltaPayload delta, bool forceOverwrite = false)
    {
        var typeItems = NormalizeSkillLicenseTypes(delta.SkillLicenseTypes);

        bool ensured = false;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            ensured = EnsureStaffHistoryConstraints(conn, trans);
            if (typeItems.Count > 0) UpsertSkillLicenseTypes(conn, trans, typeItems);

            var conflicts = new List<ConcurrencyConflict>();

            DateTime? ServerUpdatedAt(string sql, object key) =>
                conn.ExecuteScalar<DateTime?>(sql, key, trans);

            // a. staff_master
            UpsertStaffRows(conn, trans, delta.Staff.FallbackUpsert);

            foreach (var s in delta.Staff.Added.Where(s => s.StaffID > 0))
            {
                var row = ToStaffRow(s);
                if (forceOverwrite)
                {
                    conn.Execute(SqlStaffUpsert, row, trans);
                    continue;
                }

                int affected = conn.Execute(SqlStaffInsertIfAbsent, row, trans);
                if (affected == 0)
                {
                    var serverTs = ServerUpdatedAt("SELECT updated_at FROM staff_master WHERE staff_id = @StaffId;", new { StaffId = s.StaffID });
                    conflicts.Add(new ConcurrencyConflict("staff_master", $"Staff #{s.StaffID}",
                        $"Staff #{s.StaffID} ({s.StaffDetails.StaffName}) already exists on the server (added by another user).",
                        null, serverTs,
                        ExcelTableName: "AllStaffsTable",
                        KeyColumnHeader: "Staff ID",
                        RawKeyValue: s.StaffID.ToString(CultureInfo.InvariantCulture),
                        FieldDiffs: ConflictDiff.ForStaff(conn, trans, s)));
                }
            }

            foreach (var item in delta.Staff.Modified.Where(m => m.Record.StaffID > 0))
            {
                var s = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    int affected = conn.Execute(SqlStaffConditionalUpdate, ToStaffRow(s, item.ExpectedUpdatedAt), trans);
                    if (affected == 0)
                    {
                        var serverTs = ServerUpdatedAt("SELECT updated_at FROM staff_master WHERE staff_id = @StaffId;", new { StaffId = s.StaffID });
                        conflicts.Add(new ConcurrencyConflict("staff_master", $"Staff #{s.StaffID}",
                            $"Staff #{s.StaffID} ({s.StaffDetails.StaffName}) was modified on the server.",
                            item.ExpectedUpdatedAt, serverTs,
                            ExcelTableName: "AllStaffsTable",
                            KeyColumnHeader: "Staff ID",
                            RawKeyValue: s.StaffID.ToString(CultureInfo.InvariantCulture),
                            FieldDiffs: ConflictDiff.ForStaff(conn, trans, s)));
                    }
                }
                else
                {
                    conn.Execute(SqlStaffUpsert, ToStaffRow(s), trans);
                }
            }

            // b. staff_vehicle_licenses (new rows always take a server sequence ID, so concurrent users never collide)
            PersistStaffVehicleLicenses(conn, trans, delta.VehicleLicenses.FallbackUpsert);

            var newVehicle = delta.VehicleLicenses.Added.Where(IsValidVehicleLicense).Select(l => ToVehicleLicenseRow(l)).ToList();
            if (newVehicle.Count > 0) conn.Execute(SqlVehicleLicenseInsertNewId, newVehicle, trans);

            foreach (var item in delta.VehicleLicenses.Modified.Where(m => IsValidVehicleLicense(m.Record)))
            {
                var l = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    int affected = conn.Execute(SqlVehicleLicenseConditionalUpdate, ToVehicleLicenseRow(l, item.ExpectedUpdatedAt), trans);
                    if (affected == 0)
                    {
                        var serverTs = ServerUpdatedAt("SELECT updated_at FROM staff_vehicle_licenses WHERE vehicle_license_id = @Id;", new { Id = l.VehicleLicenseID });
                        conflicts.Add(new ConcurrencyConflict("staff_vehicle_licenses", $"Vehicle License #{l.VehicleLicenseID}",
                            $"Vehicle License #{l.VehicleLicenseID} (Staff #{l.StaffID}, {l.VehicleLicenseClass}) was modified on the server.",
                            item.ExpectedUpdatedAt, serverTs,
                            ExcelTableName: "VehicleLicensesTable",
                            KeyColumnHeader: "Vehicle License ID",
                            RawKeyValue: l.VehicleLicenseID.ToString(CultureInfo.InvariantCulture),
                            FieldDiffs: ConflictDiff.ForVehicleLicense(conn, trans, l)));
                    }
                }
                else
                {
                    conn.Execute(SqlVehicleLicenseUpsert, ToVehicleLicenseRow(l), trans);
                }
            }

            // c. staff_skill_licenses
            PersistStaffSkillLicenses(conn, trans, delta.SkillLicenses.FallbackUpsert);

            var newSkill = delta.SkillLicenses.Added.Where(IsValidSkillLicense).Select(l => ToSkillLicenseRow(l)).ToList();
            if (newSkill.Count > 0) conn.Execute(SqlSkillLicenseInsertNewId, newSkill, trans);

            foreach (var item in delta.SkillLicenses.Modified.Where(m => IsValidSkillLicense(m.Record)))
            {
                var l = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    int affected = conn.Execute(SqlSkillLicenseConditionalUpdate, ToSkillLicenseRow(l, item.ExpectedUpdatedAt), trans);
                    if (affected == 0)
                    {
                        var serverTs = ServerUpdatedAt("SELECT updated_at FROM staff_skill_licenses WHERE skill_license_id = @Id;", new { Id = l.SkillLicenseID });
                        conflicts.Add(new ConcurrencyConflict("staff_skill_licenses", $"Skill License #{l.SkillLicenseID}",
                            $"Skill License #{l.SkillLicenseID} (Staff #{l.StaffID}, {l.SkillLicenseType}) was modified on the server.",
                            item.ExpectedUpdatedAt, serverTs,
                            ExcelTableName: "SkillLicensesTable",
                            KeyColumnHeader: "Skill License ID",
                            RawKeyValue: l.SkillLicenseID.ToString(CultureInfo.InvariantCulture),
                            FieldDiffs: ConflictDiff.ForSkillLicense(conn, trans, l)));
                    }
                }
                else
                {
                    conn.Execute(SqlSkillLicenseUpsert, ToSkillLicenseRow(l), trans);
                }
            }

            // c2. staff_work_permits
            PersistStaffWorkPermits(conn, trans, delta.WorkPermits.FallbackUpsert);

            var newPermits = delta.WorkPermits.Added.Where(IsValidWorkPermit).Select(p => ToWorkPermitRow(p)).ToList();
            if (newPermits.Count > 0) conn.Execute(SqlWorkPermitInsertNewId, newPermits, trans);

            foreach (var item in delta.WorkPermits.Modified.Where(m => IsValidWorkPermit(m.Record)))
            {
                var p = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    int affected = conn.Execute(SqlWorkPermitConditionalUpdate, ToWorkPermitRow(p, item.ExpectedUpdatedAt), trans);
                    if (affected == 0)
                    {
                        var serverTs = ServerUpdatedAt("SELECT updated_at FROM staff_work_permits WHERE permit_id = @Id;", new { Id = p.PermitID });
                        conflicts.Add(new ConcurrencyConflict("staff_work_permits", $"Work Permit #{p.PermitID}",
                            $"Work Permit #{p.PermitID} (Staff #{p.StaffID}, {p.PermitNumber}) was modified on the server.",
                            item.ExpectedUpdatedAt, serverTs,
                            ExcelTableName: "WorkPermitsTable",
                            KeyColumnHeader: "Permit ID",
                            RawKeyValue: p.PermitID.ToString(CultureInfo.InvariantCulture),
                            FieldDiffs: ConflictDiff.ForWorkPermit(conn, trans, p)));
                    }
                }
                else
                {
                    conn.Execute(SqlWorkPermitUpsert, ToWorkPermitRow(p), trans);
                }
            }

            // d. staff_salaries: editable write sheet (optimistic concurrency like work permits). New rows ignore any
            //    local Excel ID, take nextval and merge on the natural key (staff, date, basis, rate). source_file_id is
            //    never written here (owned by File Vault link commands).
            PersistStaffSalaries(conn, trans, delta.Salaries.FallbackUpsert);
            PersistStaffSalaries(conn, trans, delta.Salaries.Added, ignoreLocalIds: true);

            foreach (var item in delta.Salaries.Modified.Where(m => IsValidStaffSalary(m.Record)))
            {
                var w = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue && w.SalaryID > 0)
                {
                    int affected = conn.Execute(SqlStaffSalaryConditionalUpdate, ToStaffSalaryRow(w, expectedUpdatedAt: item.ExpectedUpdatedAt), trans);
                    if (affected == 0)
                    {
                        var serverTs = ServerUpdatedAt("SELECT updated_at FROM staff_salaries WHERE salary_id = @Id;", new { Id = w.SalaryID });
                        conflicts.Add(new ConcurrencyConflict("staff_salaries", $"Salary #{w.SalaryID}",
                            $"Salary #{w.SalaryID} (Staff #{w.StaffID}, {w.EffectiveDate:yyyy-MM-dd}) was modified or deleted on the server.",
                            item.ExpectedUpdatedAt, serverTs,
                            ExcelTableName: "StaffSalaryTable",
                            KeyColumnHeader: "Salary ID",
                            RawKeyValue: w.SalaryID.ToString(CultureInfo.InvariantCulture),
                            FieldDiffs: ConflictDiff.ForStaffSalary(conn, trans, w)));
                    }
                }
                else
                {
                    int affected = w.SalaryID > 0 ? conn.Execute(SqlStaffSalaryUpdateById, ToStaffSalaryRow(w), trans) : 0;
                    if (affected == 0) PersistStaffSalaries(conn, trans, new[] { w }, ignoreLocalIds: true);
                }
            }

            // e. staff_leaves, LV_APP mirror rows (SQL Payroll authoritative; upsert by payroll_dockey).
            //    One combined call so dedup spans all buckets and rows are chunked into few UNNEST round-trips.
            PersistStaffLeaves(conn, trans, delta.Leaves.FallbackUpsert.Concat(delta.Leaves.Added).Concat(delta.Leaves.Modified.Select(m => m.Record))
                .Where(IsPayrollLeave));

            // e2. staff_leaves, manual rows (keyed by leave_id; optimistic concurrency like work permits).
            PersistManualStaffLeaves(conn, trans, delta.Leaves.FallbackUpsert);

            var newLeaves = delta.Leaves.Added.Where(IsValidManualLeave).Where(l => !(l.LeaveID > 0 && l.LeaveID < StaffLeave.ManualLeaveIdFloor)).Select(l => ToStaffLeaveRow(l)).ToList();
            if (newLeaves.Count > 0) conn.Execute(SqlStaffLeaveInsertNewId, newLeaves, trans);

            foreach (var item in delta.Leaves.Modified.Where(m => IsValidManualLeave(m.Record)))
            {
                var l = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    int affected = conn.Execute(SqlStaffLeaveConditionalUpdate, ToStaffLeaveRow(l, item.ExpectedUpdatedAt), trans);
                    if (affected == 0)
                    {
                        var serverTs = ServerUpdatedAt("SELECT updated_at FROM staff_leaves WHERE leave_id = @Id;", new { Id = l.LeaveID });
                        conflicts.Add(new ConcurrencyConflict("staff_leaves", $"Leave #{l.LeaveID}",
                            $"Leave #{l.LeaveID} (Staff #{l.StaffID}, {l.LeaveDate:yyyy-MM-dd} {l.LeaveType}) was modified or deleted on the server.",
                            item.ExpectedUpdatedAt, serverTs,
                            ExcelTableName: "StaffLeavesTable",
                            KeyColumnHeader: "Leave ID",
                            RawKeyValue: l.LeaveID.ToString(CultureInfo.InvariantCulture),
                            FieldDiffs: ConflictDiff.ForStaffLeave(conn, trans, l)));
                    }
                }
                else
                {
                    UpdateOrInsertManualLeave(conn, trans, ToStaffLeaveRow(l));
                }
            }

            // e3. Review columns (probe-gated; skipped until review_status_migration.sql is applied).
            if (conflicts.Count == 0)
            {
                static IEnumerable<T> All<T>(TableDelta<T> b) => b.FallbackUpsert.Concat(b.Added).Concat(b.Modified.Select(m => m.Record));
                PersistStaffReviewColumns(conn, trans, All(delta.Staff), All(delta.VehicleLicenses), All(delta.SkillLicenses),
                    All(delta.WorkPermits), All(delta.Salaries), All(delta.Leaves));
            }

            // f. Any conflict rolls back the whole batch (ExecuteInTransaction catches, rolls back, rethrows).
            if (conflicts.Count > 0) throw new ConcurrencyConflictException(conflicts);
        });
        if (ensured) _staffHistoryConstraintsEnsured = true;

        AppLogger.Info($"[ServerDispatcher] Staff delta saved (force={forceOverwrite}): " +
            $"staff +{delta.Staff.Added.Count}/~{delta.Staff.Modified.Count}/fallback {delta.Staff.FallbackUpsert.Count}/={delta.Staff.UnchangedCount}; " +
            $"vehicle lic +{delta.VehicleLicenses.Added.Count}/~{delta.VehicleLicenses.Modified.Count}/fallback {delta.VehicleLicenses.FallbackUpsert.Count}/={delta.VehicleLicenses.UnchangedCount}; " +
            $"skill lic +{delta.SkillLicenses.Added.Count}/~{delta.SkillLicenses.Modified.Count}/fallback {delta.SkillLicenses.FallbackUpsert.Count}/={delta.SkillLicenses.UnchangedCount}; " +
            $"work permits +{delta.WorkPermits.Added.Count}/~{delta.WorkPermits.Modified.Count}/fallback {delta.WorkPermits.FallbackUpsert.Count}/={delta.WorkPermits.UnchangedCount}; " +
            $"salaries +{delta.Salaries.Added.Count}/~{delta.Salaries.Modified.Count}/fallback {delta.Salaries.FallbackUpsert.Count}/={delta.Salaries.UnchangedCount}; " +
            $"leaves +{delta.Leaves.Added.Count}/~{delta.Leaves.Modified.Count}/fallback {delta.Leaves.FallbackUpsert.Count}/={delta.Leaves.UnchangedCount}.");
    }

    // -------------------------------------------------------------------------
    // 3e. FIELD-LEVEL CONFLICT DIFFS (server row vs. the local row this save would write)
    // -------------------------------------------------------------------------
    /// <summary>
    /// Re-reads a conflicting row inside the (soon rolled back) save transaction and lists every Excel column whose
    /// server value differs from the local one. The server row is mapped through the same record types as the sheet
    /// so computed columns (Contract Status, license Status, derived Short Name) compare like-for-like.
    /// </summary>
    private static partial class ConflictDiff
    {
        private const string Empty = "(empty)";

        public static List<FieldConflict> ForStaff(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, StaffRecord local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM staff_master WHERE staff_id = @StaffId;", new { StaffId = local.StaffID });
            if (row == null) return diffs;

            string dept = Text(row, "department");
            var server = new StaffDetails
            {
                StaffName = Text(row, "staff_name"),
                StaffShortName = Text(row, "short_name"),
                Department = dept.Length > 0 ? dept : "Worker",
                NRIC = Long(row, "nric"),
                Passport = Text(row, "passport"),
                Phone = Text(row, "phone"),
                Email = Text(row, "email"),
                Company = Text(row, "company"),
                JoinDate = Date(row, "join_date") ?? DateOnly.FromDateTime(DateTime.Today),
                ResignDate = Date(row, "resign_date"),
                ContractStatus = Enum.TryParse<ContractStatus>(Text(row, "contract_status"), ignoreCase: true, out var cs) ? cs : ContractStatus.Active,
                JobTitle = Text(row, "job_title"),
                Nationality = Text(row, "nationality"),
                Nickname = Text(row, "nickname"),
                PassportExpiryDate = Date(row, "passport_expiry_date"),
                BankName = Text(row, "bank_name"),
                BankAccount = Text(row, "bank_account"),
                EpfNo = Text(row, "epf_no"),
                SocsoNo = Text(row, "socso_no"),
                TaxNo = Text(row, "tax_no"),
                AnnualLeaveEntitlement = DecN(row, "al_entitlement"),
                MedicalLeaveEntitlement = DecN(row, "mc_entitlement")
            };
            var d = local.StaffDetails ?? new StaffDetails();

            AddText(diffs, "Staff Name", server.StaffName, d.StaffName);
            AddText(diffs, "Short Name", server.StaffShortName, d.StaffShortName);
            AddText(diffs, "Department", server.Department, d.Department);
            Add(diffs, "IC Number", ShowId(server.NRIC), ShowId(d.NRIC), server.NRIC == 0 ? null : (object)server.NRIC);
            AddText(diffs, "Passport Number", server.Passport, d.Passport);
            AddText(diffs, "Phone Number", server.Phone, d.Phone);
            AddText(diffs, "Email", server.Email, d.Email);
            AddText(diffs, "Company", server.Company, d.Company);
            Add(diffs, "Join Date", ShowDate(server.JoinDate), ShowDate(d.JoinDate), ExcelDate(server.JoinDate));
            Add(diffs, "Resign Date", ShowDate(server.ResignDate), ShowDate(d.ResignDate), ExcelDate(server.ResignDate));
            AddEnum(diffs, "Contract Status", server.ContractStatus, d.ContractStatus);
            AddText(diffs, "Job Title", server.JobTitle, d.JobTitle);
            AddText(diffs, "Nationality", server.Nationality, d.Nationality);
            AddText(diffs, "Nickname", server.Nickname, d.Nickname);
            AddDate(diffs, "Passport Expiry Date", server.PassportExpiryDate, d.PassportExpiryDate);
            AddText(diffs, "Bank Name", server.BankName, d.BankName);
            AddText(diffs, "Bank Account", server.BankAccount, d.BankAccount);
            AddText(diffs, "EPF No", server.EpfNo, d.EpfNo);
            AddText(diffs, "SOCSO No", server.SocsoNo, d.SocsoNo);
            AddText(diffs, "Tax No", server.TaxNo, d.TaxNo);
            AddNum(diffs, "AL Entitlement", server.AnnualLeaveEntitlement, d.AnnualLeaveEntitlement, 2, money: false);
            AddNum(diffs, "MC Entitlement", server.MedicalLeaveEntitlement, d.MedicalLeaveEntitlement, 2, money: false);
            return diffs;
        }

        public static List<FieldConflict> ForWorkPermit(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, WorkPermit local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM staff_work_permits WHERE permit_id = @PermitId;", new { PermitId = local.PermitID });
            if (row == null) return diffs;

            var renew = Date(row, "renew_date") ?? DateOnly.FromDateTime(DateTime.Today);
            var server = new WorkPermit
            {
                PermitID = local.PermitID,
                StaffID = Long(row, "staff_id"),
                PermitNumber = Text(row, "permit_number"),
                RenewDate = renew,
                ExpiryDate = Date(row, "expiry_date") ?? renew.AddYears(1),
                Status = Enum.TryParse<WorkPermitStatus>(Text(row, "status"), ignoreCase: true, out var ps) ? ps : WorkPermitStatus.Valid,
                Cost = Decimal(row, "cost"),
                Remarks = Text(row, "remarks")
            };

            Add(diffs, "Staff ID", ShowId(server.StaffID), ShowId(local.StaffID), server.StaffID == 0 ? null : (object)server.StaffID);
            AddText(diffs, "Permit Number", server.PermitNumber, local.PermitNumber);
            AddLicenseCommon(diffs, server, local);
            AddEnum(diffs, "Status", server.Status, local.Status);
            Add(diffs, "Cost", ShowCost(server.Cost), ShowCost(local.Cost), server.Cost);
            AddText(diffs, "Remarks", server.Remarks, local.Remarks);
            return diffs;
        }

        public static List<FieldConflict> ForStaffSalary(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, StaffSalary local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM staff_salaries WHERE salary_id = @SalaryId;", new { SalaryId = local.SalaryID });
            if (row == null) return diffs;

            long staffId = Long(row, "staff_id");
            var basis = Enum.TryParse<SalaryBasis>(Text(row, "salary_basis"), ignoreCase: true, out var sb) ? sb : SalaryBasis.Monthly;

            AddDate(diffs, "Date", Date(row, "effective_date"), local.EffectiveDate);
            Add(diffs, "Staff ID", ShowId(staffId), ShowId(local.StaffID), staffId == 0 ? null : (object)staffId);
            AddEnum(diffs, "New Salary Basis", basis, local.SalaryBasis);
            AddNum(diffs, "Salary Rate", Decimal(row, "salary_rate"), local.SalaryRate, 2, money: true);
            AddText(diffs, "Remarks", Text(row, "remarks"), local.Remarks);
            return diffs;
        }

        public static List<FieldConflict> ForStaffLeave(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, StaffLeave local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM staff_leaves WHERE leave_id = @LeaveId;", new { LeaveId = local.LeaveID });
            if (row == null) return diffs;

            long staffId = Long(row, "staff_id");
            string statusRaw = Text(row, "status");
            var status = Enum.TryParse<StaffLeaveStatus>(statusRaw.Length > 0 ? statusRaw : nameof(StaffLeaveStatus.Approved), ignoreCase: true, out var st)
                ? st : StaffLeaveStatus.Approved;

            AddDate(diffs, "Date", Date(row, "leave_date"), local.LeaveDate);
            Add(diffs, "Staff ID", ShowId(staffId), ShowId(local.StaffID), staffId == 0 ? null : (object)staffId);
            AddText(diffs, "Leave Type", Text(row, "leave_type"), local.LeaveType);
            AddNum(diffs, "Days", Decimal(row, "leave_day"), local.LeaveDay, 2, money: false);
            AddText(diffs, "Description", Text(row, "description"), local.Description);
            AddEnum(diffs, "Status", status, local.Status);
            AddText(diffs, "Approved By", Text(row, "approved_by"), local.ApprovedBy);
            AddDate(diffs, "Approved Date", Date(row, "approved_date"), local.ApprovedDate);
            return diffs;
        }

        public static List<FieldConflict> ForVehicleLicense(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, VehicleLicense local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM staff_vehicle_licenses WHERE vehicle_license_id = @VehicleLicenseId;",
                new { VehicleLicenseId = local.VehicleLicenseID });
            if (row == null) return diffs;

            string cls = FirstText(row, "vehicle_license_class", "license_type", "license_class");
            var renew = Date(row, "renew_date") ?? DateOnly.FromDateTime(DateTime.Today);
            var server = new VehicleLicense
            {
                VehicleLicenseID = local.VehicleLicenseID,
                StaffID = Long(row, "staff_id"),
                VehicleLicenseClass = Enum.TryParse<VehicleLicenseClass>(cls, ignoreCase: true, out var lc) ? lc : VehicleLicenseClass.None,
                RenewDate = renew,
                ExpiryDate = Date(row, "expiry_date") ?? renew.AddYears(1),
                VehicleLicenseStatus = Enum.TryParse<VehicleLicenseStatus>(Text(row, "status"), ignoreCase: true, out var ls) ? ls : VehicleLicenseStatus.Valid,
                Cost = Decimal(row, "cost")
            };

            Add(diffs, "Staff ID", ShowId(server.StaffID), ShowId(local.StaffID), server.StaffID == 0 ? null : (object)server.StaffID);
            AddEnum(diffs, "Vehicle License Class", server.VehicleLicenseClass, local.VehicleLicenseClass);
            AddLicenseCommon(diffs, server, local);
            AddEnum(diffs, "Status", server.VehicleLicenseStatus, local.VehicleLicenseStatus);
            Add(diffs, "Cost", ShowCost(server.Cost), ShowCost(local.Cost), server.Cost);
            return diffs;
        }

        public static List<FieldConflict> ForSkillLicense(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, SkillLicense local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM staff_skill_licenses WHERE skill_license_id = @SkillLicenseId;",
                new { SkillLicenseId = local.SkillLicenseID });
            if (row == null) return diffs;

            var renew = Date(row, "renew_date") ?? DateOnly.FromDateTime(DateTime.Today);
            var server = new SkillLicense
            {
                SkillLicenseID = local.SkillLicenseID,
                StaffID = Long(row, "staff_id"),
                SkillLicenseType = FirstText(row, "skill_license_type", "license_type"),
                RenewDate = renew,
                ExpiryDate = Date(row, "expiry_date") ?? renew.AddYears(1),
                SkillLicenseStatus = Enum.TryParse<SkillLicenseStatus>(Text(row, "status"), ignoreCase: true, out var ss) ? ss : SkillLicenseStatus.Valid,
                Cost = Decimal(row, "cost")
            };

            Add(diffs, "Staff ID", ShowId(server.StaffID), ShowId(local.StaffID), server.StaffID == 0 ? null : (object)server.StaffID);
            AddText(diffs, "Skill License Type", server.SkillLicenseType, local.SkillLicenseType);
            AddLicenseCommon(diffs, server, local);
            AddEnum(diffs, "Status", server.SkillLicenseStatus, local.SkillLicenseStatus);
            Add(diffs, "Cost", ShowCost(server.Cost), ShowCost(local.Cost), server.Cost);
            return diffs;
        }

        public static List<FieldConflict> ForCompany(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, CompanyRecord local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM company_master WHERE company_id = @CompanyId;", new { CompanyId = local.CompanyID });
            if (row == null) return diffs;

            AddText(diffs, "Legal Company Name", Text(row, "legal_company_name"), local.LegalCompanyName);
            AddText(diffs, "Short Company Name", Text(row, "short_company_name"), local.ShortCompanyName);
            AddText(diffs, "iJob SQL Account Project", Text(row, "default_sql_account_project"), local.DefaultSqlAccountProject);
            AddText(diffs, "AR Code", Text(row, "ar_code"), local.ArCode);
            AddText(diffs, "AP Code", Text(row, "ap_code"), local.ApCode);
            AddText(diffs, "Category", Text(row, "category"), local.Category);
            AddText(diffs, "BRN", Text(row, "brn"), local.Brn);
            AddText(diffs, "TIN", Text(row, "tin"), local.Tin);
            AddText(diffs, "Contact Person", Text(row, "contact_person"), local.ContactPerson);
            AddText(diffs, "Phone", Text(row, "phone_primary"), local.PhonePrimary);
            AddText(diffs, "Phone 2", Text(row, "phone_secondary"), local.PhoneSecondary);
            AddText(diffs, "Email", Text(row, "email"), local.Email);
            AddText(diffs, "Address", Text(row, "address"), local.Address);
            AddText(diffs, "Postcode", Text(row, "postcode"), local.Postcode);
            AddText(diffs, "City", Text(row, "city"), local.City);
            AddText(diffs, "State", Text(row, "state"), local.State);
            AddText(diffs, "Credit Term", Text(row, "credit_term"), local.CreditTerm);
            AddText(diffs, "Notes", Text(row, "notes"), local.Notes);
            AddText(diffs, "Document", Text(row, "document_path"), local.DocumentPath);
            AddText(diffs, "Review Status", Text(row, "review_status"), local.ReviewStatus);
            return diffs;
        }

        /// <summary>User-editable project columns only; work / cost summary and formula columns are never diffed.</summary>
        public static List<FieldConflict> ForProject(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, ProjectRecord local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM project_master WHERE project_id = @ProjectId;",
                new { ProjectId = NormalizeProjectCode(local.ProjectCode) });
            if (row == null) return diffs;

            var d = local.ProjectDetails ?? new ProjectDetails();
            var start = Date(row, "start_date") ?? DateOnly.FromDateTime(DateTime.Today);
            var server = new ProjectDetails
            {
                ReferenceNo = Text(row, "reference_no"),
                VehiclePlate = Text(row, "vehicle_plate"),
                ProjectSpecification = Text(row, "project_specification"),
                ProjectType = ParseProjectTypes(Text(row, "project_type")),
                Priority = Enum.TryParse<ProjectPriority>(Text(row, "priority"), ignoreCase: true, out var pr) ? pr : ProjectPriority.None,
                Status = Enum.TryParse<ProjectStatus>(Text(row, "status"), ignoreCase: true, out var st) ? st : ProjectStatus.None,
                CompanyID = Long(row, "company_id"),
                CompanyName = Text(row, "company_name"),
                SqlAccountProjectCode = Text(row, "sql_account_project_code"),
                StaffID = Long(row, "staff_id") is long sid && sid > 0 ? sid : null,
                PIC = Text(row, "pic"),
                District = Enum.TryParse<ProjectDistrict>(Text(row, "district"), ignoreCase: true, out var di) ? di : ProjectDistrict.None,
                Address = Text(row, "address"),
                StartDate = start,
                TargetEndDate = Date(row, "target_end_date") ?? start.AddDays(365),
                ActualEndDate = Date(row, "actual_end_date"),
                EstimatedCost = Decimal(row, "estimated_cost"),
                PromisedReturn = Decimal(row, "promised_return"),
                ActualReturn = Decimal(row, "actual_return"),
                Remarks = Text(row, "remarks")
            };

            string serverTypes = JoinProjectTypes(server.ProjectType);
            long serverStaff = server.StaffID ?? 0;

            AddText(diffs, "Project Name", Text(row, "project_name"), d.ProjectName);
            AddText(diffs, "Reference No", server.ReferenceNo, d.ReferenceNo);
            AddText(diffs, "Project Specification", server.ProjectSpecification, d.ProjectSpecification);
            Add(diffs, "Type", ShowText(serverTypes), ShowText(JoinProjectTypes(d.ProjectType)), serverTypes.Length == 0 ? null : serverTypes);
            AddEnum(diffs, "Priority", server.Priority, d.Priority);
            AddEnum(diffs, "Status", server.Status, d.Status);
            Add(diffs, "Company ID", ShowId(server.CompanyID), ShowId(d.CompanyID), server.CompanyID == 0 ? null : (object)server.CompanyID);
            AddText(diffs, "Company Name", server.CompanyName, d.CompanyName);
            AddText(diffs, "SQL Account Project", server.SqlAccountProjectCode, d.SqlAccountProjectCode);
            Add(diffs, "Staff ID", ShowId(serverStaff), ShowId(d.StaffID ?? 0), serverStaff == 0 ? null : (object)serverStaff);
            AddText(diffs, "PIC", server.PIC, d.PIC);
            AddEnum(diffs, "District", server.District, d.District);
            AddText(diffs, "Address", server.Address, d.Address);
            Add(diffs, "Start Date", ShowDate(server.StartDate), ShowDate(d.StartDate), ExcelDate(server.StartDate));
            Add(diffs, "Target End Date", ShowDate(server.TargetEndDate), ShowDate(d.TargetEndDate), ExcelDate(server.TargetEndDate));
            Add(diffs, "Actual End Date", ShowDate(server.ActualEndDate), ShowDate(d.ActualEndDate), ExcelDate(server.ActualEndDate));
            Add(diffs, "Estimated Cost", ShowCost(server.EstimatedCost), ShowCost(d.EstimatedCost), server.EstimatedCost);
            Add(diffs, "Promised Return", ShowCost(server.PromisedReturn), ShowCost(d.PromisedReturn), server.PromisedReturn);
            Add(diffs, "Actual Return", ShowCost(server.ActualReturn), ShowCost(d.ActualReturn), server.ActualReturn);
            AddText(diffs, "Remarks", server.Remarks, d.Remarks);
            return diffs;
        }

        // --- Vehicle Manager (headers match Types.VehicleRecord.cs; rollup / calculated columns are never diffed) ---
        public static List<FieldConflict> ForVehicle(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, VehicleRecord local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_master WHERE vehicle_plate = @Key;", new { Key = NormalizePlate(local.VehiclePlate) });
            if (row == null) return diffs;

            var d = local.VehicleDetail ?? new VehicleDetail();
            AddText(diffs, "VIN", Text(row, "vin"), d.VIN);
            AddParsedEnum(diffs, "Vehicle Type", Text(row, "vehicle_type"), d.Type);
            AddText(diffs, "Brand", Text(row, "brand"), d.Brand);
            AddText(diffs, "Model", Text(row, "model"), d.Model);
            AddNum(diffs, "Current Odometer", DecN(row, "current_odometer"), d.CurrentOdometer, 1, money: false);
            AddDate(diffs, "Bought Date", Date(row, "bought_date"), d.BoughtDate);
            AddClaimIds(diffs, "Bought Claim ID", row, "bought_claim_ids", d.BoughtClaimIds);
            AddDate(diffs, "Sold Date", Date(row, "sold_date"), d.SoldDate);
            AddClaimIds(diffs, "Sold Claim ID", row, "sold_claim_ids", d.SoldClaimIds);
            AddParsedEnum(diffs, "Status", Text(row, "status"), local.VehicleStatus);
            return diffs;
        }

        public static List<FieldConflict> ForMaintenance(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, Maintenance local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_maintenance WHERE maintenance_id = @Key;", new { Key = local.MaintenanceID });
            if (row == null) return diffs;

            AddText(diffs, "Vehicle Plate", Text(row, "vehicle_plate"), NormalizePlate(local.VehiclePlate));
            AddParsedEnum(diffs, "Service Type", Text(row, "service_type"), local.ServiceType);
            AddDate(diffs, "Date In", Date(row, "date_in"), local.DateIn);
            AddDate(diffs, "Estimated Return", Date(row, "estimated_return"), local.EstimatedReturn);
            AddDate(diffs, "Date Completed", Date(row, "date_completed"), local.DateCompleted);
            AddNum(diffs, "Odometer In", DecN(row, "odometer_in"), local.OdometerIn, 1, money: false);
            AddNum(diffs, "Odometer Out", DecN(row, "odometer_out"), local.OdometerOut, 1, money: false);
            AddText(diffs, "Workshop Name", Text(row, "workshop_name"), local.WorkshopName);
            AddText(diffs, "Workshop Address", Text(row, "workshop_address"), local.WorkshopAddress);
            AddParsedEnum(diffs, "Status", Text(row, "status"), local.MaintenanceStatus);
            AddClaimIds(diffs, "Claim ID", row, "claim_ids", local.ClaimIds);
            AddNum(diffs, "Tyre", DecN(row, "tyre_cost"), local.TyreCost, 2, money: true);
            AddNum(diffs, "Brake", DecN(row, "brake_cost"), local.BrakeCost, 2, money: true);
            AddNum(diffs, "Clutch", DecN(row, "clutch_cost"), local.ClutchCost, 2, money: true);
            AddNum(diffs, "Fuel Pump", DecN(row, "fuel_pump_cost"), local.FuelPumpCost, 2, money: true);
            AddNum(diffs, "Aircond", DecN(row, "aircond_cost"), local.AircondCost, 2, money: true);
            AddNum(diffs, "Wiring", DecN(row, "wiring_cost"), local.WiringCost, 2, money: true);
            AddNum(diffs, "Battery", DecN(row, "battery_cost"), local.BatteryCost, 2, money: true);
            AddNum(diffs, "Towing", DecN(row, "towing_cost"), local.TowingCost, 2, money: true);
            AddNum(diffs, "Cushion", DecN(row, "cushion_cost"), local.CushionCost, 2, money: true);
            AddNum(diffs, "Parts", DecN(row, "parts_cost"), local.PartsCost, 2, money: true);
            AddText(diffs, "Remarks", Text(row, "remarks"), local.Remarks);
            return diffs;
        }

        public static List<FieldConflict> ForService(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, VehicleService local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_services WHERE service_id = @Key;", new { Key = local.ServiceID });
            if (row == null) return diffs;

            AddText(diffs, "Vehicle Plate", Text(row, "vehicle_plate"), NormalizePlate(local.VehiclePlate));
            AddParsedEnum(diffs, "Service Category", Text(row, "service_category"), local.ServiceCategory);
            AddDate(diffs, "Service Date", Date(row, "service_date"), local.ServiceDate);
            AddNum(diffs, "Odometer at Service", DecN(row, "odometer_at_service"), local.OdometerAtService, 1, money: false);
            AddNum(diffs, "Next Service Odometer", DecN(row, "next_service_odometer"), local.NextServiceOdometer, 1, money: false);
            AddDate(diffs, "Next Service Date", Date(row, "next_service_date"), local.NextServiceDate);
            AddText(diffs, "Workshop Name", Text(row, "workshop_name"), local.WorkshopName);
            AddText(diffs, "Workshop Address", Text(row, "workshop_address"), local.WorkshopAddress);
            AddParsedEnum(diffs, "Status", Text(row, "status"), local.Status);
            AddClaimIds(diffs, "Claim ID", row, "claim_ids", local.ClaimIds);
            AddText(diffs, "Remarks", Text(row, "remarks"), local.Remarks);
            return diffs;
        }

        public static List<FieldConflict> ForRoadTax(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, RoadTax local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_road_taxes WHERE road_tax_id = @Key;", new { Key = local.RoadTaxID });
            if (row == null) return diffs;

            AddRenewalCommon(diffs, row, local);
            AddParsedEnum(diffs, "Status", Text(row, "status"), local.Status);
            return diffs;
        }

        public static List<FieldConflict> ForPermit(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, VehiclePermit local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_permits WHERE permit_id = @Key;", new { Key = local.PermitID });
            if (row == null) return diffs;

            AddParsedEnum(diffs, "Permit Type", Text(row, "permit_type"), local.PermitType);
            AddRenewalCommon(diffs, row, local);
            AddParsedEnum(diffs, "Status", Text(row, "status"), local.Status);
            return diffs;
        }

        public static List<FieldConflict> ForInsurance(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, VehicleInsurance local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_insurances WHERE insurance_id = @Key;", new { Key = local.InsuranceID });
            if (row == null) return diffs;

            AddText(diffs, "Insurance Number", Text(row, "insurance_number"), local.InsuranceNumber);
            AddText(diffs, "Insurance Company", Text(row, "insurance_company"), local.InsuranceCompany);
            AddParsedEnum(diffs, "Insurance Type", Text(row, "insurance_type"), local.InsuranceType);
            AddRenewalCommon(diffs, row, local);
            AddParsedEnum(diffs, "Status", Text(row, "status"), local.Status);
            return diffs;
        }

        public static List<FieldConflict> ForInspection(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, Inspection local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_inspections WHERE inspection_id = @Key;", new { Key = local.InspectionID });
            if (row == null) return diffs;

            AddText(diffs, "Vehicle Plate", Text(row, "vehicle_plate"), NormalizePlate(local.VehiclePlate));
            AddDate(diffs, "Schedule Date In", Date(row, "schedule_date_in"), local.ScheduleDateIn);
            AddDate(diffs, "Date Out", Date(row, "date_out"), local.DateOut);
            AddDate(diffs, "Expiry Date", Date(row, "expiry_date"), local.ExpiryDate);
            AddClaimIds(diffs, "Claim ID", row, "claim_ids", local.ClaimIds);
            AddParsedEnum(diffs, "Status", Text(row, "status"), local.Status);
            AddText(diffs, "Address", Text(row, "address"), local.Address);
            AddText(diffs, "Remarks", Text(row, "remarks"), local.Remarks);
            return diffs;
        }

        public static List<FieldConflict> ForInsuranceClaim(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, InsuranceClaim local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_insurance_claims WHERE claim_id = @Key;", new { Key = local.ClaimID });
            if (row == null) return diffs;

            long staff = Long(row, "staff_id");
            long maint = Long(row, "maintenance_id");
            AddText(diffs, "Vehicle Plate", Text(row, "vehicle_plate"), NormalizePlate(local.VehiclePlate));
            AddDate(diffs, "Claim Date", Date(row, "claim_date"), local.ClaimDate);
            AddDate(diffs, "Settlement Date", Date(row, "settlement_date"), local.SettlementDate);
            Add(diffs, "Staff ID", ShowId(staff), ShowId(local.StaffID), staff == 0 ? null : (object)staff);
            Add(diffs, "Maintenance ID", ShowId(maint), ShowId(local.MaintenanceID), maint == 0 ? null : (object)maint);
            AddText(diffs, "Workshop Name", Text(row, "workshop_name"), local.WorkshopName);
            AddParsedEnum(diffs, "Status", Text(row, "status"), local.Status);
            AddClaimIds(diffs, "Claim ID", row, "claim_ids", local.ClaimIds);
            AddText(diffs, "Remarks", Text(row, "remarks"), local.Remarks);
            return diffs;
        }

        public static List<FieldConflict> ForOdometer(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, OdometerLog local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_odometers WHERE odometer_id = @Key;", new { Key = local.OdometerID });
            if (row == null) return diffs;

            long staff = Long(row, "staff_id");
            AddText(diffs, "Vehicle Plate", Text(row, "vehicle_plate"), NormalizePlate(local.VehiclePlate));
            AddDate(diffs, "Date", Date(row, "date"), local.Date);
            Add(diffs, "Staff ID", ShowId(staff), ShowId(local.StaffID), staff == 0 ? null : (object)staff);
            AddText(diffs, "Project", Text(row, "project"), local.Project);
            AddNum(diffs, "Current Odometer", DecN(row, "current_odometer"), local.CurrentOdometer, 1, money: false);
            AddText(diffs, "Fuel Card Number", Text(row, "fuel_card_number"), local.FuelCardNumber);
            AddText(diffs, "Fuel Company", Text(row, "fuel_company"), local.FuelCompany);
            AddText(diffs, "Station Name", Text(row, "station_name"), local.StationName);
            AddText(diffs, "Receipt Number", Text(row, "receipt_number"), local.ReceiptNumber);
            AddText(diffs, "Fuel Type", Text(row, "fuel_type"), local.FuelType);
            AddNum(diffs, "Price at Fueling", DecN(row, "price_at_fueling"), local.PriceAtFueling, 4, money: true);
            AddNum(diffs, "Fuel Amount", DecN(row, "fuel_amount"), local.FuelAmount, 4, money: false);
            AddNum(diffs, "Transaction Amount", DecN(row, "amount"), local.Amount, 2, money: true);
            AddText(diffs, "Time", Text(row, "time"), local.Time);
            AddText(diffs, "Remarks", Text(row, "remarks"), local.Remarks);
            return diffs;
        }

        public static List<FieldConflict> ForWorkshop(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, Workshop local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_workshops WHERE workshop_id = @Key;", new { Key = local.WorkshopID });
            if (row == null) return diffs;

            AddText(diffs, "Workshop Name", Text(row, "workshop_name"), local.WorkshopName);
            AddText(diffs, "Workshop Address", Text(row, "workshop_address"), local.WorkshopAddress);
            AddText(diffs, "Workshop Owner", Text(row, "workshop_owner"), local.WorkshopOwner);
            AddText(diffs, "Workshop Primary Contact", Text(row, "primary_contact"), local.PrimaryContact);
            AddText(diffs, "Workshop Secondary Contact", Text(row, "secondary_contact"), local.SecondaryContact);
            return diffs;
        }

        public static List<FieldConflict> ForInsuranceCompany(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, InsuranceCompanyRecord local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_insurance_companies WHERE insurance_company = @Key;",
                new { Key = (local.InsuranceCompany ?? string.Empty).Trim() });
            if (row == null) return diffs;

            AddText(diffs, "Company Contact Number", Text(row, "company_contact_number"), local.CompanyContactNumber);
            AddText(diffs, "Company Address", Text(row, "company_address"), local.CompanyAddress);
            AddText(diffs, "Insurance Agent", Text(row, "insurance_agent"), local.InsuranceAgent);
            AddText(diffs, "Agent Contact Number", Text(row, "agent_contact_number"), local.AgentContactNumber);
            return diffs;
        }

        public static List<FieldConflict> ForFuelCard(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, FuelCardRecord local)
        {
            var diffs = new List<FieldConflict>();
            var row = QueryRow(conn, trans, "SELECT * FROM vehicle_fuel_cards WHERE fuel_card_number = @Key;",
                new { Key = (local.FuelCardNumber ?? string.Empty).Trim() });
            if (row == null) return diffs;

            AddText(diffs, "Fuel Company Names", Text(row, "fuel_company_name"), local.FuelCompanyName);
            AddText(diffs, "Card Owner ID", Text(row, "card_owner_id"), local.CardOwnerID);
            AddText(diffs, "Vehicle Plate", Text(row, "vehicle_plate"), NormalizePlate(local.VehiclePlate));
            AddText(diffs, "Password", Text(row, "password"), local.Password);
            return diffs;
        }

        /// <summary>Vehicle Plate / Renewal Date / Expiry Date / Cost / Remarks shared by insurance, permit and road tax rows.</summary>
        private static void AddRenewalCommon(List<FieldConflict> diffs, IDictionary<string, object> row, VehicleRenewalRecord local)
        {
            AddText(diffs, "Vehicle Plate", Text(row, "vehicle_plate"), NormalizePlate(local.VehiclePlate));
            AddDate(diffs, "Renewal Date", Date(row, "renew_date"), local.RenewDate);
            AddDate(diffs, "Expiry Date", Date(row, "expiry_date"), local.ExpiryDate);
            AddClaimIds(diffs, "Claim ID", row, "claim_ids", local.ClaimIds);
            AddText(diffs, "Remarks", Text(row, "remarks"), local.Remarks);
        }

        /// <summary>Diffs a multi-select Claim ID cell in canonical form (read-only prices are never diffed).</summary>
        private static void AddClaimIds(List<FieldConflict> diffs, string header, IDictionary<string, object> row, string column, string? local) =>
            AddText(diffs, header, ClaimIdLinkHelper.NormalizeIds(Text(row, column)), ClaimIdLinkHelper.NormalizeIds(local));

        private static void AddDate(List<FieldConflict> diffs, string header, DateOnly? server, DateOnly? local) =>
            Add(diffs, header, ShowDate(server), ShowDate(local), ExcelDate(server));

        private static void AddNum(List<FieldConflict> diffs, string header, decimal? server, decimal? local, int decimals, bool money)
        {
            decimal? s = server.HasValue ? decimal.Round(server.Value, decimals) : null;
            Add(diffs, header, ShowNum(s, decimals, money), ShowNum(local, decimals, money), s);
        }

        /// <summary>Unparseable / NULL server text falls back to the enum's <c>None</c> member (shown as empty).</summary>
        private static void AddParsedEnum<TEnum>(List<FieldConflict> diffs, string header, string serverRaw, TEnum local) where TEnum : struct, Enum
        {
            TEnum server = Enum.TryParse<TEnum>(serverRaw, ignoreCase: true, out var parsed) ? parsed
                : Enum.TryParse<TEnum>("None", ignoreCase: true, out var none) ? none : default;
            AddEnum(diffs, header, server, local);
        }

        private static string ShowNum(decimal? v, int decimals, bool money) =>
            v.HasValue
                ? (money ? "RM " : string.Empty) + decimal.Round(v.Value, decimals).ToString("F" + decimals.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture)
                : Empty;

        private static decimal? DecN(IDictionary<string, object> row, string col) => Raw(row, col) == null ? null : Decimal(row, col);

        private static List<ProjectType> ParseProjectTypes(string raw) => raw
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(t => Enum.TryParse<ProjectType>(t, ignoreCase: true, out var pt) ? (ProjectType?)pt : null)
            .Where(t => t.HasValue && t.Value != ProjectType.None)
            .Select(t => t!.Value)
            .Distinct()
            .ToList();

        private static string JoinProjectTypes(IEnumerable<ProjectType>? types) =>
            string.Join(", ", (types ?? Enumerable.Empty<ProjectType>()).Where(t => t != ProjectType.None).Distinct().Select(t => t.ToString()));

        private static void AddLicenseCommon(List<FieldConflict> diffs, StaffLicenseBase server, StaffLicenseBase local)
        {
            Add(diffs, "Renew Date", ShowDate(server.RenewDate), ShowDate(local.RenewDate), ExcelDate(server.RenewDate));
            Add(diffs, "Expiry Date", ShowDate(server.ExpiryDate), ShowDate(local.ExpiryDate), ExcelDate(server.ExpiryDate));
        }

        // --- Diff collection ---
        private static void Add(List<FieldConflict> diffs, string header, string serverDisplay, string localDisplay, object? serverExcelValue)
        {
            if (!string.Equals(serverDisplay, localDisplay, StringComparison.Ordinal))
                diffs.Add(new FieldConflict(header, serverDisplay, localDisplay, serverExcelValue));
        }

        private static void AddText(List<FieldConflict> diffs, string header, string? server, string? local)
        {
            string s = (server ?? string.Empty).Trim();
            Add(diffs, header, ShowText(s), ShowText(local), s.Length == 0 ? null : s);
        }

        private static void AddEnum<TEnum>(List<FieldConflict> diffs, string header, TEnum server, TEnum local) where TEnum : struct, Enum
        {
            string s = server.ToString();
            bool isNone = string.Equals(s, "None", StringComparison.OrdinalIgnoreCase);
            Add(diffs, header, isNone ? Empty : s, ShowEnum(local), isNone ? null : s);
        }

        // --- Display formatting ---
        private static string ShowText(string? s) => string.IsNullOrWhiteSpace(s) ? Empty : s.Trim();
        private static string ShowId(long v) => v == 0 ? Empty : v.ToString(CultureInfo.InvariantCulture);
        private static string ShowDate(DateOnly? d) => d.HasValue ? d.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : Empty;
        private static string ShowCost(decimal m) => "RM " + decimal.Round(m, 2).ToString("0.00", CultureInfo.InvariantCulture);
        private static string ShowEnum<TEnum>(TEnum v) where TEnum : struct, Enum
        {
            string s = v.ToString();
            return string.Equals(s, "None", StringComparison.OrdinalIgnoreCase) ? Empty : s;
        }
        private static object? ExcelDate(DateOnly? d) => d.HasValue ? d.Value.ToDateTime(TimeOnly.MinValue) : null;

        // --- Server row access ---
        private static IDictionary<string, object>? QueryRow(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, string sql, object param)
        {
            try
            {
                return (object?)conn.QueryFirstOrDefault(sql, param, trans) as IDictionary<string, object>;
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ServerDispatcher] Conflict diff query failed: {ex.Message}");
                return null;
            }
        }

        private static object? Raw(IDictionary<string, object> row, string col) =>
            row.TryGetValue(col, out var v) && v is not null && v is not DBNull ? v : null;

        private static string Text(IDictionary<string, object> row, string col) =>
            (Convert.ToString(Raw(row, col), CultureInfo.InvariantCulture) ?? string.Empty).Trim();

        private static string FirstText(IDictionary<string, object> row, params string[] cols)
        {
            foreach (var c in cols)
            {
                string v = Text(row, c);
                if (v.Length > 0) return v;
            }
            return string.Empty;
        }

        private static long Long(IDictionary<string, object> row, string col) =>
            long.TryParse(Text(row, col), NumberStyles.Integer, CultureInfo.InvariantCulture, out long v) ? v : 0;

        private static decimal Decimal(IDictionary<string, object> row, string col)
        {
            var v = Raw(row, col);
            if (v == null) return 0m;
            try { return Convert.ToDecimal(v, CultureInfo.InvariantCulture); } catch { return 0m; }
        }

        private static DateOnly? Date(IDictionary<string, object> row, string col) => Raw(row, col) switch
        {
            DateTime dt => DateOnly.FromDateTime(dt),
            DateOnly d => d,
            DateTimeOffset dto => DateOnly.FromDateTime(dto.DateTime),
            _ => null
        };
    }

    private static List<SkillTypeRow> NormalizeSkillLicenseTypes(IEnumerable<SkillLicenseType>? types)
    {
        if (types == null) return new();
        return types
            .Where(t => !string.IsNullOrWhiteSpace(t.SkillLicenseName))
            .GroupBy(t => t.SkillLicenseName.Trim(), StringComparer.OrdinalIgnoreCase)
            .Select(g => new SkillTypeRow
            {
                SkillLicenseName = g.Key,
                DisplayIcon = g.Select(x => (x.DisplayIcon ?? string.Empty).Trim()).FirstOrDefault(i => i.Length > 0) ?? string.Empty
            })
            .ToList();
    }

    private sealed class SkillTypeRow
    {
        public string SkillLicenseName { get; init; } = string.Empty;
        public string DisplayIcon { get; init; } = string.Empty;
    }

    private static void UpsertSkillLicenseTypes(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, List<SkillTypeRow> items)
    {
        conn.Execute("ALTER TABLE lookup_skill_license_types ADD COLUMN IF NOT EXISTS display_icon VARCHAR(32) NOT NULL DEFAULT '';", transaction: trans);
        conn.Execute(@"
            INSERT INTO lookup_skill_license_types (skill_license_type, description, display_icon)
            VALUES (@SkillLicenseName, '', @DisplayIcon)
            ON CONFLICT (skill_license_type) DO UPDATE SET
                display_icon = EXCLUDED.display_icon;", items, trans);
    }

    /// <summary>Upsert-only (skill license types are never pruned, so historical licenses keep their type).</summary>
    private static void PersistSkillLicenseTypes(IEnumerable<SkillLicenseType> types)
    {
        var items = NormalizeSkillLicenseTypes(types);

        Db.ExecuteInTransaction((conn, trans) =>
        {
            conn.Execute("ALTER TABLE lookup_skill_license_types ADD COLUMN IF NOT EXISTS display_icon VARCHAR(32) NOT NULL DEFAULT '';", transaction: trans);
            if (items.Count == 0) return;

            UpsertSkillLicenseTypes(conn, trans, items);
        });
    }

    // =========================================================================
    // 4. PROJECT & COMPANY PERSISTENCE
    // =========================================================================
    // -------------------------------------------------------------------------
    // 4a. ROW PARAMETER MODELS (DateOnly projected to DateTime for Dapper)
    // -------------------------------------------------------------------------
    private static string NormalizeProjectCode(string? code) => (code ?? string.Empty).Trim().ToUpperInvariant();

    private sealed class ProjectRow
    {
        public string ProjectId { get; init; } = string.Empty;
        public string Category { get; init; } = string.Empty;
        public string ProjectName { get; init; } = string.Empty;
        public string ReferenceNo { get; init; } = string.Empty;
        public string ReferenceNoSource { get; init; } = string.Empty;
        public string VehiclePlate { get; init; } = string.Empty;
        public string ProjectSpecification { get; init; } = string.Empty;
        public string ProjectType { get; init; } = string.Empty;
        public string Priority { get; init; } = string.Empty;
        public string Status { get; init; } = string.Empty;
        public long? CompanyId { get; init; }
        public string CompanyName { get; init; } = string.Empty;
        public string SqlAccountProjectCode { get; init; } = string.Empty;
        public long? StaffId { get; init; }
        public string Pic { get; init; } = string.Empty;
        public string District { get; init; } = string.Empty;
        public string Address { get; init; } = string.Empty;
        public DateTime StartDate { get; init; }
        public DateTime TargetEndDate { get; init; }
        public DateTime? ActualEndDate { get; init; }
        public decimal EstimatedCost { get; init; }
        public decimal PromisedReturn { get; init; }
        public decimal ActualReturn { get; init; }
        public string Remarks { get; init; } = string.Empty;
        public int? DaysWorked { get; init; }
        public decimal? TotalHours { get; init; }
        public decimal? TotalOvertimeHours { get; init; }
        public decimal? TotalOdometer { get; init; }
        public decimal? FuelCost { get; init; }
        public decimal? LabourCost { get; init; }
        public decimal? ClaimCost { get; init; }
        public decimal? ActualProjectCost { get; init; }
        public decimal? ProfitMargin { get; init; }
        public int PremixHoles { get; init; }
        public bool StatusManualOverride { get; init; }
        public string ScheduleMode { get; init; } = nameof(ProjectScheduleMode.Off);
        public string? CreatedBy { get; init; }
        public string? ApprovedBy { get; init; }
        public DateTime? ApprovedAt { get; init; }
        public DateTime? ExpectedUpdatedAt { get; init; }
    }

    private sealed class CompanyRow
    {
        public long CompanyId { get; init; }
        public string LegalCompanyName { get; init; } = string.Empty;
        public string ShortCompanyName { get; init; } = string.Empty;
        public string DefaultSqlAccountProject { get; init; } = string.Empty;
        public string? ArCode { get; init; }
        public string? ApCode { get; init; }
        public bool IsInternal { get; init; }
        public bool IsCustomer { get; init; }
        public bool IsSupplier { get; init; }
        public bool IsWorkshop { get; init; }
        public bool IsActive { get; init; } = true;
        public string Category { get; init; } = string.Empty;
        public string Brn { get; init; } = string.Empty;
        public string Tin { get; init; } = string.Empty;
        public string ContactPerson { get; init; } = string.Empty;
        public string PhonePrimary { get; init; } = string.Empty;
        public string PhoneSecondary { get; init; } = string.Empty;
        public string Email { get; init; } = string.Empty;
        public string Address { get; init; } = string.Empty;
        public string Postcode { get; init; } = string.Empty;
        public string City { get; init; } = string.Empty;
        public string State { get; init; } = string.Empty;
        public string CreditTerm { get; init; } = string.Empty;
        public decimal CreditLimit { get; init; }
        public decimal ArOutstanding { get; init; }
        public decimal ApOutstanding { get; init; }
        public DateTime? LastTxnDate { get; init; }
        public DateTime? ErpSyncedAt { get; init; }
        public string Notes { get; init; } = string.Empty;
        public string DocumentPath { get; init; } = string.Empty;
        public string ReviewStatus { get; init; } = "Pending_Review";
        public string ReviewedBy { get; init; } = string.Empty;
        public DateTime? ReviewedAt { get; init; }
        public DateTime? ExpectedUpdatedAt { get; init; }
    }

    private static ProjectRow ToProjectRow(ProjectRecord p, DateTime? expectedUpdatedAt = null)
    {
        var d = p.ProjectDetails ?? new ProjectDetails();
        string? createdBy = string.IsNullOrWhiteSpace(d.CreatedBy) ? null : d.CreatedBy;
        string? approvedBy = string.IsNullOrWhiteSpace(d.ApprovedBy) ? null : d.ApprovedBy;
        DateTime? approvedAt = d.ApprovedAt;
        string code = NormalizeProjectCode(p.ProjectCode);
        if (p.Category == ProjectCategory.Internal
            && !ProjectStatusRules.IsVehicleInternalProject(code, d.ProjectType) && !code.StartsWith("DUTY-", StringComparison.Ordinal))
        {
            var session = SKSB_App.Core.Integration.Auth.AuthContext.CurrentSession;
            string actor = session?.DisplayName ?? session?.Username ?? "";
            bool isAdmin = session?.IsAdmin == true;
            createdBy = string.IsNullOrWhiteSpace(d.CreatedBy) ? actor : d.CreatedBy;
            approvedBy = !string.IsNullOrWhiteSpace(d.ApprovedBy) ? d.ApprovedBy : (isAdmin ? actor : null);
            approvedAt = d.ApprovedAt ?? (isAdmin && !string.IsNullOrWhiteSpace(approvedBy) ? DateTime.UtcNow : (DateTime?)null);
        }
        return new ProjectRow
        {
            CreatedBy = createdBy,
            ApprovedBy = approvedBy,
            ApprovedAt = approvedAt,
            ProjectId = NormalizeProjectCode(p.ProjectCode),
            Category = p.Category.ToString(),
            ProjectName = d.ProjectName?.Trim() ?? string.Empty,
            ReferenceNo = d.ReferenceNo ?? string.Empty,
            ReferenceNoSource = d.ReferenceNoSource ?? string.Empty,
            VehiclePlate = NormalizePlate(d.VehiclePlate),
            ProjectSpecification = d.ProjectSpecification?.Trim() ?? string.Empty,
            ProjectType = string.Join(", ", (d.ProjectType ?? new List<ProjectType>()).Select(t => t.ToString())),
            Priority = d.Priority.ToString(),
            Status = d.Status.ToString(),
            CompanyId = d.CompanyID > 0 ? d.CompanyID : null,
            CompanyName = d.CompanyName ?? string.Empty,
            SqlAccountProjectCode = d.SqlAccountProjectCode?.Trim() ?? string.Empty,
            StaffId = d.StaffID,
            Pic = d.PIC ?? string.Empty,
            District = d.District.ToString(),
            Address = d.Address ?? string.Empty,
            StartDate = d.StartDate.ToDateTime(TimeOnly.MinValue),
            TargetEndDate = d.TargetEndDate.ToDateTime(TimeOnly.MinValue),
            ActualEndDate = d.ActualEndDate.HasValue ? d.ActualEndDate.Value.ToDateTime(TimeOnly.MinValue) : null,
            EstimatedCost = d.EstimatedCost,
            PromisedReturn = d.PromisedReturn,
            ActualReturn = d.ActualReturn,
            Remarks = d.Remarks ?? string.Empty,
            DaysWorked = d.DaysWorked,
            TotalHours = d.TotalHours,
            TotalOvertimeHours = d.TotalOvertimeHours,
            TotalOdometer = d.TotalOdometer,
            FuelCost = d.FuelCost,
            LabourCost = d.LabourCost,
            ClaimCost = d.ClaimCost,
            ActualProjectCost = d.ActualProjectCost,
            ProfitMargin = d.ProfitMargin,
            PremixHoles = Math.Max(0, d.PremixHoles ?? 0),
            StatusManualOverride = d.Status == ProjectStatus.Cancelled,
            ScheduleMode = ProjectStatusRules.ShouldResetScheduleMode(d.Status) ? nameof(ProjectScheduleMode.Off) : d.ScheduleMode.ToString(),
            ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
        };
    }

    private static CompanyRow ToCompanyRow(CompanyRecord c, DateTime? expectedUpdatedAt = null) => new()
    {
        CompanyId = c.CompanyID,
        LegalCompanyName = c.LegalCompanyName ?? string.Empty,
        ShortCompanyName = c.ShortCompanyName ?? string.Empty,
        DefaultSqlAccountProject = c.DefaultSqlAccountProject?.Trim() ?? string.Empty,
        ArCode = NullIfBlank(c.ArCode),
        ApCode = NullIfBlank(c.ApCode),
        IsInternal = c.IsInternal,
        IsCustomer = c.IsCustomer,
        IsSupplier = c.IsSupplier,
        IsWorkshop = c.IsWorkshop,
        IsActive = c.IsActive,
        Category = (c.Category ?? string.Empty).Trim(),
        Brn = (c.Brn ?? string.Empty).Trim(),
        Tin = (c.Tin ?? string.Empty).Trim(),
        ContactPerson = (c.ContactPerson ?? string.Empty).Trim(),
        PhonePrimary = (c.PhonePrimary ?? string.Empty).Trim(),
        PhoneSecondary = (c.PhoneSecondary ?? string.Empty).Trim(),
        Email = (c.Email ?? string.Empty).Trim(),
        Address = (c.Address ?? string.Empty).Trim(),
        Postcode = (c.Postcode ?? string.Empty).Trim(),
        City = (c.City ?? string.Empty).Trim(),
        State = (c.State ?? string.Empty).Trim(),
        CreditTerm = (c.CreditTerm ?? string.Empty).Trim(),
        CreditLimit = c.CreditLimit,
        ArOutstanding = c.ArOutstanding,
        ApOutstanding = c.ApOutstanding,
        LastTxnDate = c.LastTxnDate?.ToDateTime(TimeOnly.MinValue),
        ErpSyncedAt = c.ErpSyncedAt,
        Notes = (c.Notes ?? string.Empty).Trim(),
        DocumentPath = (c.DocumentPath ?? string.Empty).Trim(),
        ReviewStatus = string.IsNullOrWhiteSpace(c.ReviewStatus) ? "Pending_Review" : c.ReviewStatus.Trim(),
        ReviewedBy = (c.ReviewedBy ?? string.Empty).Trim(),
        ReviewedAt = c.ReviewedAt,
        ExpectedUpdatedAt = ToConcurrencyToken(expectedUpdatedAt)
    };

    private static string? NullIfBlank(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();

    private static bool IsValidProject(ProjectRecord p) => !string.IsNullOrWhiteSpace(p.ProjectCode);
    private static bool IsValidCompany(CompanyRecord c) => c.CompanyID > 0;

    private static string ProjectExcelTable(ProjectCategory category) => category switch
    {
        ProjectCategory.Internal => "InternalProjectsTable",
        ProjectCategory.iJob or ProjectCategory.MWO or ProjectCategory.PVT or ProjectCategory.Other => "GeneralProjectsTable",
        _ => "AllProjectsTable"
    };

    // -------------------------------------------------------------------------
    // 4b. SQL (updated_at always strictly increases so concurrency tokens never repeat)
    // -------------------------------------------------------------------------
    private const string SqlProjectInsert = @"
INSERT INTO project_master (
    project_id, category, reference_no, reference_no_source, project_type, priority, status, company_id, company_name, staff_id, pic,
    district, address, start_date, target_end_date, actual_end_date, estimated_cost, promised_return, actual_return,
    remarks, days_worked, total_hours, total_overtime_hours, total_odometer, fuel_cost, labour_cost, claim_cost,
    actual_project_cost, profit_margin, sql_account_project_code, project_name, vehicle_plate, project_specification, premix_holes, status_manual_override, schedule_mode, created_by, approved_by, approved_at, updated_at
) VALUES (
    @ProjectId, @Category, @ReferenceNo, @ReferenceNoSource, @ProjectType, @Priority, @Status, @CompanyId, @CompanyName, @StaffId, @Pic,
    @District, @Address, @StartDate, @TargetEndDate, @ActualEndDate, @EstimatedCost, @PromisedReturn, @ActualReturn,
    @Remarks, @DaysWorked, @TotalHours, @TotalOvertimeHours, @TotalOdometer, @FuelCost, @LabourCost, @ClaimCost,
    @ActualProjectCost, @ProfitMargin, @SqlAccountProjectCode, @ProjectName, @VehiclePlate, @ProjectSpecification, @PremixHoles, @StatusManualOverride, @ScheduleMode, @CreatedBy, @ApprovedBy, @ApprovedAt, clock_timestamp()
)";

    private const string SqlProjectUpsert = SqlProjectInsert + @"
ON CONFLICT (project_id) DO UPDATE SET
    category            = EXCLUDED.category,
    project_name        = EXCLUDED.project_name,
    reference_no_source = CASE
        WHEN COALESCE(TRIM(EXCLUDED.reference_no), '') = '' THEN ''
        WHEN COALESCE(TRIM(EXCLUDED.reference_no_source), '') <> '' THEN EXCLUDED.reference_no_source
        WHEN COALESCE(TRIM(EXCLUDED.reference_no), '') IS DISTINCT FROM COALESCE(TRIM(project_master.reference_no), '') THEN 'Manual'
        ELSE project_master.reference_no_source
    END,
    reference_no        = EXCLUDED.reference_no,
    project_type        = EXCLUDED.project_type,
    priority            = EXCLUDED.priority,
    status              = EXCLUDED.status,
    company_id          = EXCLUDED.company_id,
    company_name        = EXCLUDED.company_name,
    staff_id            = EXCLUDED.staff_id,
    pic                 = EXCLUDED.pic,
    district            = EXCLUDED.district,
    address             = EXCLUDED.address,
    start_date          = EXCLUDED.start_date,
    target_end_date     = EXCLUDED.target_end_date,
    actual_end_date     = EXCLUDED.actual_end_date,
    estimated_cost      = EXCLUDED.estimated_cost,
    promised_return     = EXCLUDED.promised_return,
    actual_return       = EXCLUDED.actual_return,
    remarks             = EXCLUDED.remarks,
    days_worked         = EXCLUDED.days_worked,
    total_hours         = EXCLUDED.total_hours,
    total_overtime_hours = EXCLUDED.total_overtime_hours,
    total_odometer      = EXCLUDED.total_odometer,
    fuel_cost           = EXCLUDED.fuel_cost,
    labour_cost         = EXCLUDED.labour_cost,
    claim_cost          = EXCLUDED.claim_cost,
    actual_project_cost = EXCLUDED.actual_project_cost,
    profit_margin       = EXCLUDED.profit_margin,
    sql_account_project_code = EXCLUDED.sql_account_project_code,
    vehicle_plate       = EXCLUDED.vehicle_plate,
    project_specification = EXCLUDED.project_specification,
    premix_holes        = EXCLUDED.premix_holes,
    status_manual_override = EXCLUDED.status_manual_override,
    schedule_mode       = EXCLUDED.schedule_mode,
    created_by          = COALESCE(NULLIF(project_master.created_by, ''), EXCLUDED.created_by),
    approved_by         = COALESCE(NULLIF(project_master.approved_by, ''), EXCLUDED.approved_by),
    approved_at         = COALESCE(project_master.approved_at, EXCLUDED.approved_at),
    updated_at        = GREATEST(clock_timestamp(), project_master.updated_at + INTERVAL '1 millisecond');";

    private const string SqlProjectInsertIfAbsent = SqlProjectInsert + @"
ON CONFLICT (project_id) DO NOTHING;";

    private const string SqlProjectConditionalUpdate = @"
UPDATE project_master SET
    category            = @Category,
    project_name        = @ProjectName,
    reference_no_source = CASE
        WHEN COALESCE(TRIM(@ReferenceNo), '') = '' THEN ''
        WHEN COALESCE(TRIM(@ReferenceNoSource), '') <> '' THEN @ReferenceNoSource
        WHEN COALESCE(TRIM(@ReferenceNo), '') IS DISTINCT FROM COALESCE(TRIM(reference_no), '') THEN 'Manual'
        ELSE reference_no_source
    END,
    reference_no        = @ReferenceNo,
    project_type        = @ProjectType,
    priority            = @Priority,
    status              = @Status,
    company_id          = @CompanyId,
    company_name        = @CompanyName,
    staff_id            = @StaffId,
    pic                 = @Pic,
    district            = @District,
    address             = @Address,
    start_date          = @StartDate,
    target_end_date     = @TargetEndDate,
    actual_end_date     = @ActualEndDate,
    estimated_cost      = @EstimatedCost,
    promised_return     = @PromisedReturn,
    actual_return       = @ActualReturn,
    remarks             = @Remarks,
    days_worked         = @DaysWorked,
    total_hours         = @TotalHours,
    total_overtime_hours = @TotalOvertimeHours,
    total_odometer      = @TotalOdometer,
    fuel_cost           = @FuelCost,
    labour_cost         = @LabourCost,
    claim_cost          = @ClaimCost,
    actual_project_cost = @ActualProjectCost,
    profit_margin       = @ProfitMargin,
    sql_account_project_code = @SqlAccountProjectCode,
    vehicle_plate       = @VehiclePlate,
    project_specification = @ProjectSpecification,
    premix_holes        = @PremixHoles,
    status_manual_override = @StatusManualOverride,
    schedule_mode       = @ScheduleMode,
    updated_at         = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
WHERE project_id = @ProjectId
  AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    /// <summary>Renames <c>project_id</c> (@OldProjectId -> @ProjectId) and writes all other project columns.</summary>
    private const string SqlProjectRenameUpdate = @"
UPDATE project_master SET
    project_id          = @ProjectId,
    category            = @Category,
    project_name        = @ProjectName,
    reference_no_source = CASE
        WHEN COALESCE(TRIM(@ReferenceNo), '') = '' THEN ''
        WHEN COALESCE(TRIM(@ReferenceNoSource), '') <> '' THEN @ReferenceNoSource
        WHEN COALESCE(TRIM(@ReferenceNo), '') IS DISTINCT FROM COALESCE(TRIM(reference_no), '') THEN 'Manual'
        ELSE reference_no_source
    END,
    reference_no        = @ReferenceNo,
    project_type        = @ProjectType,
    priority            = @Priority,
    status              = @Status,
    company_id          = @CompanyId,
    company_name        = @CompanyName,
    staff_id            = @StaffId,
    pic                 = @Pic,
    district            = @District,
    address             = @Address,
    start_date          = @StartDate,
    target_end_date     = @TargetEndDate,
    actual_end_date     = @ActualEndDate,
    estimated_cost      = @EstimatedCost,
    promised_return     = @PromisedReturn,
    actual_return       = @ActualReturn,
    remarks             = @Remarks,
    days_worked         = @DaysWorked,
    total_hours         = @TotalHours,
    total_overtime_hours = @TotalOvertimeHours,
    total_odometer      = @TotalOdometer,
    fuel_cost           = @FuelCost,
    labour_cost         = @LabourCost,
    claim_cost          = @ClaimCost,
    actual_project_cost = @ActualProjectCost,
    profit_margin       = @ProfitMargin,
    sql_account_project_code = @SqlAccountProjectCode,
    vehicle_plate       = @VehiclePlate,
    project_specification = @ProjectSpecification,
    premix_holes        = @PremixHoles,
    status_manual_override = @StatusManualOverride,
    schedule_mode       = @ScheduleMode,
    updated_at         = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
WHERE UPPER(project_id) = @OldProjectId";

    private const string SqlProjectRenameConditionalClause = @"
  AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001";

    /// <summary>
    /// Cascades a project code rename (@OldCode -> @NewCode) into an optional table. Keys are the table names that
    /// must exist (checked via <c>to_regclass</c>) before the statement runs.
    /// </summary>
    private static readonly (string Table, string Sql)[] SqlProjectRenameCascade =
    {
        ("project_files", "UPDATE project_files SET project_id = @NewCode, updated_at = CURRENT_TIMESTAMP WHERE UPPER(project_id) = @OldCode;"),
        ("claims_master", "UPDATE claims_master SET project_id = @NewCode, updated_at = CURRENT_TIMESTAMP WHERE UPPER(project_id) = @OldCode;"),
        ("daily_project_schedules", "UPDATE daily_project_schedules SET project_id = @NewCode, updated_at = CURRENT_TIMESTAMP WHERE UPPER(project_id) = @OldCode;"),
        ("attendance_entries", "UPDATE attendance_entries SET project_id = @NewCode WHERE UPPER(project_id) = @OldCode;"),
        ("vehicle_odometers", "UPDATE vehicle_odometers SET project = @NewCode WHERE UPPER(TRIM(COALESCE(project, ''))) = @OldCode;"),
        ("daily_attendances", @"
UPDATE daily_attendances
SET projects_done = ARRAY(SELECT CASE WHEN UPPER(TRIM(x)) = @OldCode THEN @NewCode ELSE x END FROM unnest(projects_done) WITH ORDINALITY AS t(x, ord) ORDER BY ord)
WHERE EXISTS (SELECT 1 FROM unnest(projects_done) AS x WHERE UPPER(TRIM(x)) = @OldCode);"),
        ("daily_attendances", @"
UPDATE daily_attendances
SET planned_projects = (
    SELECT string_agg(CASE WHEN UPPER(TRIM(tok)) = @OldCode THEN @NewCode ELSE tok END, ',' ORDER BY ord)
    FROM unnest(string_to_array(planned_projects, ',')) WITH ORDINALITY AS t(tok, ord))
WHERE EXISTS (SELECT 1 FROM unnest(string_to_array(COALESCE(planned_projects, ''), ',')) AS tok WHERE UPPER(TRIM(tok)) = @OldCode);"),
        ("daily_attendances", @"
UPDATE daily_attendances
SET project_check_ins = (
    SELECT string_agg(CASE WHEN UPPER(TRIM(tok)) = @OldCode THEN @NewCode ELSE tok END, ',' ORDER BY ord)
    FROM unnest(string_to_array(project_check_ins, ',')) WITH ORDINALITY AS t(tok, ord))
WHERE EXISTS (SELECT 1 FROM unnest(string_to_array(COALESCE(project_check_ins, ''), ',')) AS tok WHERE UPPER(TRIM(tok)) = @OldCode);"),
        ("daily_schedule_settings", @"
UPDATE daily_schedule_settings
SET dismissed_projects = ARRAY(SELECT CASE WHEN UPPER(TRIM(x)) = @OldCode THEN @NewCode ELSE x END FROM unnest(dismissed_projects) WITH ORDINALITY AS t(x, ord) ORDER BY ord)
WHERE EXISTS (SELECT 1 FROM unnest(dismissed_projects) AS x WHERE UPPER(TRIM(x)) = @OldCode);"),
    };

    private static bool TableExists(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, string name) =>
        conn.ExecuteScalar<bool>("SELECT to_regclass(@Name) IS NOT NULL;", new { Name = name }, trans);

    private static DynamicParameters ToProjectRenameRow(ProjectCodeRename rename, string oldCode)
    {
        var prm = new DynamicParameters(ToProjectRow(rename.Record, rename.ExpectedUpdatedAt));
        prm.Add("OldProjectId", oldCode);
        return prm;
    }

    private const string CompanyColumns =
        "company_id, legal_company_name, short_company_name, default_sql_account_project, ar_code, ap_code, is_internal, is_customer, is_supplier, is_workshop, is_active, " +
        "category, brn, tin, contact_person, phone_primary, phone_secondary, email, address, postcode, city, state, credit_term, credit_limit, " +
        "ar_outstanding, ap_outstanding, last_txn_date, erp_synced_at, notes, document_path, review_status, reviewed_by, reviewed_at, updated_at";

    private const string CompanyValues =
        "@CompanyId, @LegalCompanyName, @ShortCompanyName, @DefaultSqlAccountProject, @ArCode, @ApCode, @IsInternal, @IsCustomer, @IsSupplier, @IsWorkshop, @IsActive, " +
        "@Category, @Brn, @Tin, @ContactPerson, @PhonePrimary, @PhoneSecondary, @Email, @Address, @Postcode, @City, @State, @CreditTerm, @CreditLimit, " +
        "@ArOutstanding, @ApOutstanding, @LastTxnDate, @ErpSyncedAt, @Notes, @DocumentPath, @ReviewStatus, @ReviewedBy, @ReviewedAt, clock_timestamp()";

    private const string SqlCompanyInsert = "INSERT INTO company_master (" + CompanyColumns + ") VALUES (" + CompanyValues + ")";

    // Legacy (ProjectManager) path: only the four columns its CompaniesTable owns are updated, so Company Manager data is never clobbered.
    private const string SqlCompanyUpsert = SqlCompanyInsert + @"
        ON CONFLICT (company_id) DO UPDATE SET
            legal_company_name = EXCLUDED.legal_company_name,
            short_company_name = EXCLUDED.short_company_name,
            default_sql_account_project = EXCLUDED.default_sql_account_project,
            updated_at         = GREATEST(clock_timestamp(), company_master.updated_at + INTERVAL '1 millisecond');";

    // Company Manager path: every column is written (updated_at bumped).
    private const string SqlCompanyFullSetClause = @"
            legal_company_name = EXCLUDED.legal_company_name, short_company_name = EXCLUDED.short_company_name,
            default_sql_account_project = EXCLUDED.default_sql_account_project, ar_code = EXCLUDED.ar_code, ap_code = EXCLUDED.ap_code,
            is_internal = EXCLUDED.is_internal, is_customer = EXCLUDED.is_customer, is_supplier = EXCLUDED.is_supplier,
            is_workshop = EXCLUDED.is_workshop, is_active = EXCLUDED.is_active, category = EXCLUDED.category, brn = EXCLUDED.brn,
            tin = EXCLUDED.tin, contact_person = EXCLUDED.contact_person, phone_primary = EXCLUDED.phone_primary,
            phone_secondary = EXCLUDED.phone_secondary, email = EXCLUDED.email, address = EXCLUDED.address, postcode = EXCLUDED.postcode,
            city = EXCLUDED.city, state = EXCLUDED.state, credit_term = EXCLUDED.credit_term, credit_limit = EXCLUDED.credit_limit,
            ar_outstanding = EXCLUDED.ar_outstanding, ap_outstanding = EXCLUDED.ap_outstanding, last_txn_date = EXCLUDED.last_txn_date,
            erp_synced_at = EXCLUDED.erp_synced_at, notes = EXCLUDED.notes,
            document_path = EXCLUDED.document_path, review_status = EXCLUDED.review_status,
            reviewed_by = EXCLUDED.reviewed_by, reviewed_at = EXCLUDED.reviewed_at,
            updated_at = GREATEST(clock_timestamp(), company_master.updated_at + INTERVAL '1 millisecond')";

    private const string SqlCompanyFullUpsert = SqlCompanyInsert + " ON CONFLICT (company_id) DO UPDATE SET" + SqlCompanyFullSetClause + ";";

    private const string SqlCompanyFullConditionalUpdate = @"
        UPDATE company_master SET
            legal_company_name = @LegalCompanyName, short_company_name = @ShortCompanyName,
            default_sql_account_project = @DefaultSqlAccountProject, ar_code = @ArCode, ap_code = @ApCode,
            is_internal = @IsInternal, is_customer = @IsCustomer, is_supplier = @IsSupplier, is_workshop = @IsWorkshop, is_active = @IsActive,
            category = @Category, brn = @Brn, tin = @Tin, contact_person = @ContactPerson, phone_primary = @PhonePrimary,
            phone_secondary = @PhoneSecondary, email = @Email, address = @Address, postcode = @Postcode, city = @City, state = @State,
            credit_term = @CreditTerm, credit_limit = @CreditLimit, ar_outstanding = @ArOutstanding, ap_outstanding = @ApOutstanding,
            last_txn_date = @LastTxnDate, erp_synced_at = @ErpSyncedAt, notes = @Notes,
            document_path = @DocumentPath, review_status = @ReviewStatus, reviewed_by = @ReviewedBy, reviewed_at = @ReviewedAt,
            updated_at = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE company_id = @CompanyId
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    private const string SqlCompanyInsertIfAbsent = SqlCompanyInsert + @"
        ON CONFLICT (company_id) DO NOTHING;";

    private const string SqlCompanyConditionalUpdate = @"
        UPDATE company_master SET
            legal_company_name = @LegalCompanyName,
            short_company_name = @ShortCompanyName,
            default_sql_account_project = @DefaultSqlAccountProject,
            updated_at        = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
        WHERE company_id = @CompanyId
          AND ABS(EXTRACT(EPOCH FROM (updated_at - @ExpectedUpdatedAt))) < 0.001;";

    // -------------------------------------------------------------------------
    // 4d. DELTA SAVE WITH OPTIMISTIC CONCURRENCY
    // -------------------------------------------------------------------------
    /// <summary>
    /// Writes only Added / Modified companies and projects in one transaction (companies first so project rows can
    /// resolve them). Modified rows are updated only when the server <c>updated_at</c> still matches the loaded
    /// baseline; any mismatch (or a key added concurrently by another user) is collected and raised as
    /// <see cref="ConcurrencyConflictException"/>, rolling back the entire batch. <paramref name="forceOverwrite"/>
    /// skips the checks and upserts unconditionally.
    /// </summary>
    public static void PersistProjectDelta(ProjectDeltaPayload delta, bool forceOverwrite = false)
    {
        int renamedCount = 0;
        Db.ExecuteInTransaction((conn, trans) =>
        {
            EnsureCompanySchema(conn, trans);
            EnsureProjectSchema(conn, trans);

            var conflicts = new List<ConcurrencyConflict>();

            DateTime? ServerUpdatedAt(string sql, object key) =>
                conn.ExecuteScalar<DateTime?>(sql, key, trans);

            // a. company_master
            var fallbackCompanies = delta.Companies.FallbackUpsert.Where(IsValidCompany).Select(c => ToCompanyRow(c)).ToList();
            if (fallbackCompanies.Count > 0) conn.Execute(SqlCompanyUpsert, fallbackCompanies, trans);

            void AddCompanyConflict(CompanyRecord c, string what, DateTime? expected)
            {
                var serverTs = ServerUpdatedAt("SELECT updated_at FROM company_master WHERE company_id = @CompanyId;", new { CompanyId = c.CompanyID });
                conflicts.Add(new ConcurrencyConflict("company_master", $"Company #{c.CompanyID}",
                    $"Company #{c.CompanyID} ({c.ShortCompanyName}) {what}",
                    expected, serverTs,
                    ExcelTableName: "CompaniesTable",
                    KeyColumnHeader: "Company ID",
                    RawKeyValue: c.CompanyID.ToString(CultureInfo.InvariantCulture),
                    FieldDiffs: ConflictDiff.ForCompany(conn, trans, c)));
            }

            foreach (var c in delta.Companies.Added.Where(IsValidCompany))
            {
                if (forceOverwrite)
                {
                    conn.Execute(SqlCompanyUpsert, ToCompanyRow(c), trans);
                    continue;
                }
                if (conn.Execute(SqlCompanyInsertIfAbsent, ToCompanyRow(c), trans) == 0)
                    AddCompanyConflict(c, "already exists on the server (added by another user).", null);
            }

            foreach (var item in delta.Companies.Modified.Where(m => IsValidCompany(m.Record)))
            {
                var c = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    if (conn.Execute(SqlCompanyConditionalUpdate, ToCompanyRow(c, item.ExpectedUpdatedAt), trans) == 0)
                        AddCompanyConflict(c, "was modified on the server.", item.ExpectedUpdatedAt);
                }
                else
                {
                    conn.Execute(SqlCompanyUpsert, ToCompanyRow(c), trans);
                }
            }

            // b. project_master
            // Resolve vehicle_plate from Project Specification against known vehicles.
            var knownPlates = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var plate in conn.Query<string>("SELECT vehicle_plate FROM vehicle_master;", transaction: trans))
            {
                string key = VehicleGlAccountRecord.NormalizePlateKey(plate);
                if (key.Length > 0) knownPlates[key] = NormalizePlate(plate);
            }
            foreach (var rec in delta.Projects.FallbackUpsert
                .Concat(delta.Projects.Added)
                .Concat(delta.Projects.Modified.Select(m => m.Record))
                .Concat(delta.ProjectCodeRenames.Select(r => r.Record)))
            {
                var pd = rec?.ProjectDetails;
                if (pd == null) continue;
                string spec = (pd.ProjectSpecification ?? string.Empty).Trim();
                pd.ProjectSpecification = spec;
                if (spec.Length == 0) continue;
                if (knownPlates.TryGetValue(VehicleGlAccountRecord.NormalizePlateKey(spec), out var canonical))
                    pd.VehiclePlate = canonical;
                else if (!(ProjectStatusRules.IsVehicleInternalProject(NormalizeProjectCode(rec!.ProjectCode), pd.ProjectType)
                           && !string.IsNullOrWhiteSpace(pd.VehiclePlate)))
                    pd.VehiclePlate = string.Empty;
            }

            var fallbackProjects = delta.Projects.FallbackUpsert.Where(IsValidProject).Select(p => ToProjectRow(p)).ToList();
            if (fallbackProjects.Count > 0) conn.Execute(SqlProjectUpsert, fallbackProjects, trans);

            void AddProjectConflict(ProjectRecord p, string what, DateTime? expected)
            {
                string code = NormalizeProjectCode(p.ProjectCode);
                var serverTs = ServerUpdatedAt("SELECT updated_at FROM project_master WHERE project_id = @ProjectId;", new { ProjectId = code });
                conflicts.Add(new ConcurrencyConflict("project_master", $"Project {code}",
                    $"Project {code} {what}",
                    expected, serverTs,
                    ExcelTableName: ProjectExcelTable(p.Category),
                    KeyColumnHeader: "Project Code",
                    RawKeyValue: code,
                    FieldDiffs: ConflictDiff.ForProject(conn, trans, p)));
            }

            // b0. Inline project code renames (before Added/Modified so the renamed row is never re-inserted).
            renamedCount = 0;
            foreach (var rename in delta.ProjectCodeRenames)
            {
                string oldCode = NormalizeProjectCode(rename.OldProjectCode);
                string newCode = NormalizeProjectCode(rename.NewProjectCode);
                if (oldCode.Length == 0 || newCode.Length == 0 || oldCode == newCode) continue;

                if (conn.ExecuteScalar<long>("SELECT COUNT(1) FROM project_master WHERE UPPER(project_id) = @NewCode;", new { NewCode = newCode }, trans) > 0)
                {
                    AddProjectConflict(rename.Record, "already exists on the server (cannot rename into an existing project code).", null);
                    continue;
                }

                bool conditional = !forceOverwrite && rename.ExpectedUpdatedAt.HasValue;
                string sql = SqlProjectRenameUpdate + (conditional ? SqlProjectRenameConditionalClause : string.Empty) + ";";
                if (conn.Execute(sql, ToProjectRenameRow(rename, oldCode), trans) == 0)
                {
                    var serverTs = ServerUpdatedAt("SELECT updated_at FROM project_master WHERE UPPER(project_id) = @OldCode;", new { OldCode = oldCode });
                    conflicts.Add(new ConcurrencyConflict("project_master", $"Project {oldCode}",
                        serverTs.HasValue
                            ? $"Project {oldCode} was modified on the server (cannot rename to {newCode})."
                            : $"Project {oldCode} no longer exists on the server (cannot rename to {newCode}).",
                        rename.ExpectedUpdatedAt, serverTs,
                        ExcelTableName: ProjectExcelTable(rename.Record.Category),
                        KeyColumnHeader: "Project Code",
                        RawKeyValue: newCode));
                    continue;
                }

                var cascadeArgs = new { OldCode = oldCode, NewCode = newCode };
                var tableExists = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
                foreach (var (table, cascadeSql) in SqlProjectRenameCascade)
                {
                    if (!tableExists.TryGetValue(table, out bool exists))
                        tableExists[table] = exists = TableExists(conn, trans, table);
                    if (exists) conn.Execute(cascadeSql, cascadeArgs, trans);
                }
                renamedCount++;
            }

            var crewSyncTargets = new List<ProjectRecord>();
            foreach (var p in delta.Projects.Added.Where(IsValidProject))
            {
                if (forceOverwrite)
                {
                    conn.Execute(SqlProjectUpsert, ToProjectRow(p), trans);
                    crewSyncTargets.Add(p);
                    continue;
                }
                if (conn.Execute(SqlProjectInsertIfAbsent, ToProjectRow(p), trans) == 0)
                    AddProjectConflict(p, "already exists on the server (added by another user).", null);
                else
                    crewSyncTargets.Add(p);
            }

            foreach (var item in delta.Projects.Modified.Where(m => IsValidProject(m.Record)))
            {
                var p = item.Record;
                if (!forceOverwrite && item.ExpectedUpdatedAt.HasValue)
                {
                    if (conn.Execute(SqlProjectConditionalUpdate, ToProjectRow(p, item.ExpectedUpdatedAt), trans) == 0)
                    {
                        AddProjectConflict(p, "was modified on the server.", item.ExpectedUpdatedAt);
                        continue;
                    }
                }
                else
                {
                    conn.Execute(SqlProjectUpsert, ToProjectRow(p), trans);
                }
                crewSyncTargets.Add(p);
            }

            // b1. Review columns (probe-gated; skipped on conflict).
            if (conflicts.Count == 0)
                PersistReviewColumnsByKey(conn, trans, "project_master", "project_id", AllDeltaRows(delta.Projects).Where(IsValidProject), p => p.ProjectCode);

            // b0. Newly saved projects immediately backfill existing blank claims (never blocks the project save).
            if (conflicts.Count == 0 && crewSyncTargets.Count > 0)
            {
                try
                {
                    conn.Execute("SAVEPOINT sp_pm_claim_backfill;", transaction: trans);
                    BackfillBlankClaimProjectIds(conn, trans);
                    conn.Execute("RELEASE SAVEPOINT sp_pm_claim_backfill;", transaction: trans);
                }
                catch (Exception ex)
                {
                    try { conn.Execute("ROLLBACK TO SAVEPOINT sp_pm_claim_backfill;", transaction: trans); } catch { }
                    AppLogger.Warn($"[ServerDispatcher] Claim project backfill after project save skipped: {ex.Message}");
                }
            }

            // b1. Single-day General projects: pass PM Workers / Vehicles edits through to daily_project_schedules.
            if (conflicts.Count == 0 && crewSyncTargets.Count > 0 && TableExists(conn, trans, "daily_project_schedules"))
            {
                try
                {
                    conn.Execute("SAVEPOINT sp_pm_crew_schema;", transaction: trans);
                    conn.Execute("ALTER TABLE daily_project_schedules ADD COLUMN IF NOT EXISTS team_leader_staff_id BIGINT;", transaction: trans);
                    conn.Execute("RELEASE SAVEPOINT sp_pm_crew_schema;", transaction: trans);
                }
                catch (Exception ex)
                {
                    try
                    {
                        conn.Execute("ROLLBACK TO SAVEPOINT sp_pm_crew_schema;", transaction: trans);
                        conn.Execute("RELEASE SAVEPOINT sp_pm_crew_schema;", transaction: trans);
                    }
                    catch { }
                    AppLogger.Warn($"[ServerDispatcher] team_leader_staff_id schema check skipped: {ex.Message}");
                }

                foreach (var p in crewSyncTargets)
                {
                    if (p.Category == ProjectCategory.Internal || p.ProjectDetails?.Status == ProjectStatus.Cancelled) continue;
                    try
                    {
                        conn.Execute("SAVEPOINT sp_pm_crew_sync;", transaction: trans);
                        SyncProjectCrewToSchedule(conn, trans, p);
                        conn.Execute("RELEASE SAVEPOINT sp_pm_crew_sync;", transaction: trans);
                    }
                    catch (Exception ex)
                    {
                        try
                        {
                            conn.Execute("ROLLBACK TO SAVEPOINT sp_pm_crew_sync;", transaction: trans);
                            conn.Execute("RELEASE SAVEPOINT sp_pm_crew_sync;", transaction: trans);
                        }
                        catch { }
                        AppLogger.Warn($"[ServerDispatcher] Non-fatal crew-to-schedule sync skipped for {p.ProjectCode}: {ex.Message}");
                    }
                }
            }

            // c. Any conflict rolls back the whole batch (ExecuteInTransaction catches, rolls back, rethrows).
            if (conflicts.Count > 0) throw new ConcurrencyConflictException(conflicts);
        });

        AppLogger.Info($"[ServerDispatcher] Project delta saved (force={forceOverwrite}): " +
            $"companies +{delta.Companies.Added.Count}/~{delta.Companies.Modified.Count}/fallback {delta.Companies.FallbackUpsert.Count}/={delta.Companies.UnchangedCount}; " +
            $"projects +{delta.Projects.Added.Count}/~{delta.Projects.Modified.Count}/fallback {delta.Projects.FallbackUpsert.Count}/={delta.Projects.UnchangedCount}; " +
            $"renames {renamedCount}/{delta.ProjectCodeRenames.Count}.");
    }

    /// <summary>
    /// Writes a single-day project's PM Workers / Vehicles into its daily_project_schedules slot (or creates the
    /// Morning slot on Start Date). Never touches multi-day projects (date span or &gt;1 distinct scheduled dates).
    /// A new iJob with blank crew clones the latest same-company iJob crew scheduled on the same date.
    /// </summary>
    private static void SyncProjectCrewToSchedule(System.Data.IDbConnection conn, System.Data.IDbTransaction trans, ProjectRecord project)
    {
        var d = project.ProjectDetails;
        if (d == null) return;
        string code = NormalizeProjectCode(project.ProjectCode);
        if (code.Length == 0) return;
        if (!TableExists(conn, trans, "daily_project_schedules")) return;

        DateOnly startDate = d.StartDate;
        DateOnly endDate = d.ActualEndDate ?? d.TargetEndDate;
        bool isSingleDay = endDate == startDate || project.Category == ProjectCategory.iJob;
        if (!isSingleDay) return;

        long scheduledDates = conn.ExecuteScalar<long>(
            "SELECT COUNT(DISTINCT schedule_date) FROM daily_project_schedules WHERE UPPER(project_id) = @Code;",
            new { Code = code }, trans);
        if (scheduledDates > 1) return; // multi-day / reopened rework project: never clobber.

        string[] workers = (d.Workers ?? new List<string>())
            .Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        string[] vehicles = (d.Vehicles ?? new List<string>())
            .Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim().ToUpperInvariant())
            .Distinct(StringComparer.Ordinal).ToArray();
        DateTime date = startDate.ToDateTime(TimeOnly.MinValue);
        int premix = Math.Max(0, d.PremixHoles ?? 0);

        int NextSlot(string shift) => conn.ExecuteScalar<int>(
            "SELECT COALESCE(MAX(slot_index), -1) + 1 FROM daily_project_schedules WHERE schedule_date = @Date AND shift = @Shift;",
            new { Date = date, Shift = shift }, trans);

        const string sqlInsert = @"
            INSERT INTO daily_project_schedules (schedule_date, shift, slot_index, project_id, premix_holes, workers, vehicles, team_leader_staff_id, remarks, updated_at)
            VALUES (@Date, @Shift, @SlotIndex, @Code, @PremixHoles, @Workers, @Vehicles, @TeamLeaderStaffId, '', clock_timestamp());";

        // Case A: PM supplied crew / vehicles.
        if (workers.Length > 0 || vehicles.Length > 0)
        {
            long? teamLeaderStaffId = null;
            if (workers.Length > 0)
                teamLeaderStaffId = conn.ExecuteScalar<long?>(
                    @"SELECT staff_id FROM staff_master
                      WHERE LOWER(TRIM(COALESCE(staff_name,''))) = LOWER(@Name)
                         OR LOWER(TRIM(COALESCE(short_name,''))) = LOWER(@Name)
                      ORDER BY CASE WHEN LOWER(TRIM(COALESCE(staff_name,''))) = LOWER(@Name) THEN 0 ELSE 1 END, staff_id
                      LIMIT 1;",
                    new { Name = workers[0] }, trans);

            bool exists = conn.ExecuteScalar<long>(
                "SELECT COUNT(1) FROM daily_project_schedules WHERE UPPER(project_id) = @Code AND schedule_date = @Date;",
                new { Code = code, Date = date }, trans) > 0;

            if (exists)
            {
                // Only bump updated_at when something actually changes (avoids false ScheduleManager conflicts).
                conn.Execute(@"
                    UPDATE daily_project_schedules SET
                        workers              = @Workers,
                        vehicles             = @Vehicles,
                        team_leader_staff_id = @TeamLeaderStaffId,
                        premix_holes         = GREATEST(premix_holes, @PremixHoles),
                        updated_at           = GREATEST(clock_timestamp(), updated_at + INTERVAL '1 millisecond')
                    WHERE UPPER(project_id) = @Code AND schedule_date = @Date
                      AND (workers IS DISTINCT FROM @Workers
                        OR vehicles IS DISTINCT FROM @Vehicles
                        OR team_leader_staff_id IS DISTINCT FROM @TeamLeaderStaffId
                        OR premix_holes < @PremixHoles);",
                    new { Code = code, Date = date, Workers = workers, Vehicles = vehicles, TeamLeaderStaffId = teamLeaderStaffId, PremixHoles = premix }, trans);
            }
            else
            {
                conn.Execute(sqlInsert, new
                {
                    Date = date, Shift = "Morning", SlotIndex = NextSlot("Morning"), Code = code, PremixHoles = premix,
                    Workers = workers, Vehicles = vehicles, TeamLeaderStaffId = teamLeaderStaffId
                }, trans);
            }
            AppLogger.Info($"[ServerDispatcher] Crew synced to schedule: {code} on {startDate:yyyy-MM-dd} ({workers.Length} worker(s), {vehicles.Length} vehicle(s)).");
            return;
        }

        // Case B: new / blank-crew iJob with no schedule rows -> clone the company's same-day iJob crew.
        if (project.Category != ProjectCategory.iJob || scheduledDates > 0) return;

        var cloned = conn.QueryFirstOrDefault<dynamic>(@"
            SELECT dps.shift, dps.workers, dps.vehicles, dps.team_leader_staff_id
              FROM daily_project_schedules dps
              JOIN project_master pm ON UPPER(pm.project_id) = UPPER(dps.project_id)
             WHERE dps.schedule_date = @Date
               AND UPPER(pm.project_id) <> @Code
               AND pm.category = 'iJob'
               AND ((@CompanyId > 0 AND pm.company_id = @CompanyId)
                 OR (COALESCE(TRIM(@CompanyName), '') <> '' AND UPPER(TRIM(COALESCE(pm.company_name, ''))) = UPPER(TRIM(@CompanyName))))
               AND COALESCE(array_length(dps.workers, 1), 0) > 0
             ORDER BY dps.slot_index DESC
             LIMIT 1;",
            new { Date = date, Code = code, CompanyId = d.CompanyID, CompanyName = d.CompanyName ?? string.Empty }, trans);
        if (cloned == null) return;

        string shift = (cloned.shift as object)?.ToString() ?? "Morning";
        string[] clonedWorkers = ((object?)cloned.workers as IEnumerable<string>)?.ToArray() ?? Array.Empty<string>();
        string[] clonedVehicles = ((object?)cloned.vehicles as IEnumerable<string>)?.ToArray() ?? Array.Empty<string>();
        long? clonedLeader = (object?)cloned.team_leader_staff_id is object tl && tl is not DBNull
            ? Convert.ToInt64(tl, CultureInfo.InvariantCulture) : null;

        conn.Execute(sqlInsert, new
        {
            Date = date, Shift = shift, SlotIndex = NextSlot(shift), Code = code, PremixHoles = premix,
            Workers = clonedWorkers, Vehicles = clonedVehicles, TeamLeaderStaffId = clonedLeader
        }, trans);
        AppLogger.Info($"[ServerDispatcher] iJob {code}: cloned same-company crew ({clonedWorkers.Length} worker(s)) into {shift} slot on {startDate:yyyy-MM-dd}.");
    }

    // -------------------------------------------------------------------------
    // 4e. IDEMPOTENT SCHEMA MIGRATIONS
    // -------------------------------------------------------------------------
    private static volatile bool _projectSchemaEnsured;
    private static readonly object _projectSchemaLock = new();
    private static readonly object _vehicleSchemaLock = new();

    /// <summary>
    /// Runs the project_master migration once per process (General / Internal Projects layout: project_name,
    /// nullable company_id). Called before the first project fetch; saves also run it in-transaction.
    /// </summary>
    public static void EnsureProjectSchema()
    {
        if (_projectSchemaEnsured) return;
        lock (_projectSchemaLock)
        {
            if (_projectSchemaEnsured) return;
            Db.ExecuteInTransaction((conn, trans) => EnsureProjectSchema(conn, trans));
            _projectSchemaEnsured = true;
        }
    }

    /// <summary>Runs the vehicle migrations + sequence sync in their own transaction; flags success only after commit.</summary>
    public static void EnsureVehicleSchema()
    {
        if (_vehicleSchemaEnsured) return;
        lock (_vehicleSchemaLock)
        {
            if (_vehicleSchemaEnsured) return;
            Db.ExecuteInTransaction((conn, trans) => EnsureVehicleSchemaAndSequences(conn, trans));
            _vehicleSchemaEnsured = true;
        }
    }

    public static void EnsureCompanySchema()
    {
        Db.ExecuteInTransaction((conn, trans) => EnsureCompanySchema(conn, trans));
    }

    /// <summary>Clears every per-process schema-ensured flag so the next ensure re-runs the idempotent migrations.</summary>
    public static void ResetAllSchemaCaches()
    {
        _scheduleSchemaEnsured = false;
        _claimSchemaEnsured = false;
        _vehicleSchemaEnsured = false;
        _projectSchemaEnsured = false;
        SKSB_App.Core.Integration.Comments.CommentsRepository.ResetSchemaCache();
        SKSB_App.Core.Integration.Notifications.NotificationsRepository.ResetSchemaCache();
        SKSB_App.Core.WorkbookSave.Provenance.ProvenanceRepository.ResetSchemaCache();
    }

    /// <summary>Runs every idempotent schema ensurer; a failing step is logged and never blocks the rest.</summary>
    public static void EnsureAllSchemas()
    {
        void Step(string name, Action a)
        {
            try { a(); }
            catch (Exception ex) { AppLogger.Warn($"[ServerDispatcher] EnsureAllSchemas step '{name}' failed: {ex.Message}"); }
        }

        Step("Company", EnsureCompanySchema);
        Step("Project", EnsureProjectSchema);
        Step("Vehicle", EnsureVehicleSchema);
        Step("Schedule", EnsureScheduleSchema);
        Step("Claim", EnsureClaimSchema);
#if DEBUG
        Step("Comments", SKSB_App.Core.Integration.Comments.CommentsRepository.EnsureSchema);
        Step("Notifications", SKSB_App.Core.Integration.Notifications.NotificationsRepository.EnsureSchema);
#endif
    }

    /// <summary>Safe on a fresh database and on the legacy project_master layout.</summary>
    private static void EnsureProjectSchema(System.Data.IDbConnection conn, System.Data.IDbTransaction trans)
    {
        conn.Execute(@"
CREATE TABLE IF NOT EXISTS project_master (
    project_id      VARCHAR(64) PRIMARY KEY,
    project_type    VARCHAR(64) DEFAULT 'None',
    company_name    VARCHAR(256) DEFAULT '',
    start_date      DATE NOT NULL DEFAULT CURRENT_DATE,
    target_end_date DATE NOT NULL DEFAULT (CURRENT_DATE + INTERVAL '365 days'),
    updated_at      TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_project_master_project_id ON project_master (project_id);
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS category            VARCHAR(16)   DEFAULT 'iJob';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS reference_no        VARCHAR(128)  DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS reference_no_source TEXT NOT NULL DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS vehicle_plate VARCHAR(32) NOT NULL DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS project_specification VARCHAR(128) NOT NULL DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS priority            VARCHAR(32)   DEFAULT 'Standard';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS status              VARCHAR(32)   DEFAULT 'Active';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS company_id          BIGINT;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS staff_id            BIGINT;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS pic                 VARCHAR(128)  DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS district            VARCHAR(128)  DEFAULT 'None';
ALTER TABLE project_master ALTER COLUMN project_type TYPE VARCHAR(512);
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS address             TEXT          DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS geo_lat             DOUBLE PRECISION;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS geo_lng             DOUBLE PRECISION;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS geo_address_hash    TEXT;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS geo_geocoded_at     TIMESTAMPTZ;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS actual_end_date     DATE;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS estimated_cost      NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS promised_return     NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS actual_return       NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS remarks             TEXT          DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS days_worked         INT           DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS total_hours          NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS total_overtime_hours NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS total_odometer      NUMERIC(14,1) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS fuel_cost           NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS labour_cost         NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS claim_cost          NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS actual_project_cost NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS profit_margin       NUMERIC(14,2) DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS sql_account_project_code VARCHAR(80);
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS updated_at          TIMESTAMPTZ   DEFAULT CURRENT_TIMESTAMP;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS project_name        TEXT          NOT NULL DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS premix_holes        INT           DEFAULT 0;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS status_manual_override BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS status_reason       TEXT          NOT NULL DEFAULT '';
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS status_updated_at   TIMESTAMPTZ;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS created_by TEXT;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS approved_by TEXT;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS approved_at TIMESTAMPTZ;
ALTER TABLE project_master ADD COLUMN IF NOT EXISTS schedule_mode      VARCHAR(16)    NOT NULL DEFAULT 'Off';
CREATE OR REPLACE FUNCTION reset_project_schedule_mode_on_post_work() RETURNS trigger AS $fn$
BEGIN
    IF NEW.status IN ('Claimed', 'Completed', 'Cancelled') THEN
        NEW.schedule_mode = 'Off';
    ELSIF NEW.status IN ('Work_Done', 'Pending_Claim') THEN
        IF TG_OP = 'UPDATE' AND OLD.schedule_mode = 'Off' AND NEW.schedule_mode <> 'Off' THEN
            NEW.status = 'Active';
            NEW.status_reason = 'Reopened for scheduling.';
            NEW.status_updated_at = clock_timestamp();
        ELSIF NEW.schedule_mode <> 'Off' THEN
            NEW.schedule_mode = 'Off';
        END IF;
    END IF;
    RETURN NEW;
END;
$fn$ LANGUAGE plpgsql;
DROP TRIGGER IF EXISTS trg_project_master_reset_schedule_mode ON project_master;
CREATE TRIGGER trg_project_master_reset_schedule_mode
    BEFORE INSERT OR UPDATE OF status, schedule_mode ON project_master
    FOR EACH ROW EXECUTE FUNCTION reset_project_schedule_mode_on_post_work();
ALTER TABLE project_master ALTER COLUMN company_id DROP NOT NULL;", transaction: trans);
    }

    private static void EnsureCompanySchema(System.Data.IDbConnection conn, System.Data.IDbTransaction trans)
    {
        conn.Execute(@"
CREATE TABLE IF NOT EXISTS company_master (
    company_id         BIGINT PRIMARY KEY,
    legal_company_name VARCHAR(256) NOT NULL DEFAULT '',
    short_company_name VARCHAR(128) NOT NULL DEFAULT '',
    created_at         TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP,
    updated_at         TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP
);
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS updated_at TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS default_sql_account_project VARCHAR(80);
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS ar_code         VARCHAR(40);
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS ap_code         VARCHAR(40);
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS is_internal     BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS is_customer     BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS is_supplier     BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS is_workshop     BOOLEAN NOT NULL DEFAULT FALSE;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS is_active       BOOLEAN NOT NULL DEFAULT TRUE;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS category        VARCHAR(120)  NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS brn             VARCHAR(60)   NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS tin             VARCHAR(60)   NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS contact_person  VARCHAR(160)  NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS phone_primary   VARCHAR(80)   NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS phone_secondary VARCHAR(80)   NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS email           VARCHAR(160)  NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS address         TEXT          NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS postcode        VARCHAR(20)   NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS city            VARCHAR(80)   NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS state           VARCHAR(80)   NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS credit_term     VARCHAR(40)   NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS credit_limit    NUMERIC(15,2) NOT NULL DEFAULT 0;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS ar_outstanding  NUMERIC(15,2) NOT NULL DEFAULT 0;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS ap_outstanding  NUMERIC(15,2) NOT NULL DEFAULT 0;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS last_txn_date   DATE;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS erp_synced_at   TIMESTAMPTZ;
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS notes           TEXT          NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS document_path   TEXT          NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS review_status   VARCHAR(30)   NOT NULL DEFAULT 'Pending_Review';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS reviewed_by     VARCHAR(100)  NOT NULL DEFAULT '';
ALTER TABLE company_master ADD COLUMN IF NOT EXISTS reviewed_at     TIMESTAMPTZ   NULL;
UPDATE company_master SET is_internal = TRUE, is_active = TRUE
 WHERE company_id BETWEEN 1 AND 14 AND (is_internal IS DISTINCT FROM TRUE OR is_active IS DISTINCT FROM TRUE);
CREATE UNIQUE INDEX IF NOT EXISTS ux_company_master_ar_code ON company_master (ar_code) WHERE COALESCE(ar_code, '') <> '';
CREATE UNIQUE INDEX IF NOT EXISTS ux_company_master_ap_code ON company_master (ap_code) WHERE COALESCE(ap_code, '') <> '';
CREATE INDEX IF NOT EXISTS ix_company_master_internal_active ON company_master (is_internal, is_active);
CREATE INDEX IF NOT EXISTS ix_company_master_workshop_active ON company_master (is_workshop, is_active);
CREATE TABLE IF NOT EXISTS company_bank_accounts (
    id           BIGSERIAL PRIMARY KEY,
    company_id   BIGINT       NOT NULL REFERENCES company_master(company_id) ON DELETE CASCADE,
    source_role  VARCHAR(16)  NOT NULL,
    erp_code     VARCHAR(40)  NOT NULL,
    bank_name    VARCHAR(120) NOT NULL DEFAULT '',
    account_no   VARCHAR(80)  NOT NULL,
    account_name VARCHAR(160) NOT NULL DEFAULT '',
    is_active    BOOLEAN      NOT NULL DEFAULT TRUE,
    updated_at   TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE UNIQUE INDEX IF NOT EXISTS ux_company_bank_accounts_key ON company_bank_accounts (company_id, source_role, account_no);
ALTER TABLE company_bank_accounts ADD COLUMN IF NOT EXISTS is_primary      BOOLEAN      NOT NULL DEFAULT FALSE;
ALTER TABLE company_bank_accounts ADD COLUMN IF NOT EXISTS proof_file_path TEXT         NOT NULL DEFAULT '';
ALTER TABLE company_bank_accounts ADD COLUMN IF NOT EXISTS review_status   VARCHAR(30)  NOT NULL DEFAULT 'Pending_Review';
ALTER TABLE company_bank_accounts ADD COLUMN IF NOT EXISTS reviewed_by     VARCHAR(100) NOT NULL DEFAULT '';
ALTER TABLE company_bank_accounts ADD COLUMN IF NOT EXISTS reviewed_at     TIMESTAMPTZ  NULL;
CREATE UNIQUE INDEX IF NOT EXISTS ux_company_bank_accounts_one_primary ON company_bank_accounts (company_id) WHERE is_primary = TRUE AND is_active = TRUE;", transaction: trans);
    }

    // =========================================================================
    // 5. SQL ACCOUNTING PROJECT LOOKUP (lookup_sql_account_projects)
    // =========================================================================
    private const string SqlEnsureSqlAccountProjects = @"
CREATE TABLE IF NOT EXISTS lookup_sql_account_projects (
    code        VARCHAR(80)  PRIMARY KEY,
    description VARCHAR(320),
    is_active   BOOLEAN      NOT NULL DEFAULT TRUE,
    updated_at  TIMESTAMPTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP
);";

    private const string SqlSqlAccountProjectUpsert = @"
INSERT INTO lookup_sql_account_projects (code, description, is_active, updated_at)
VALUES (@Code, @Description, @IsActive, CURRENT_TIMESTAMP)
ON CONFLICT (code) DO UPDATE SET
    description = EXCLUDED.description,
    is_active   = EXCLUDED.is_active,
    updated_at  = CURRENT_TIMESTAMP;";

    /// <summary>
    /// Mirrors the SQL Accounting PROJECT list into PostgreSQL: upserts every row, then marks codes no longer
    /// returned by SQL Accounting as inactive (never hard-deleted).
    /// </summary>
    public static void SyncSqlAccountProjects(IReadOnlyList<SKSB_App.Core.Integration.Erp.AccountingProjectRow> rows)
    {
        var clean = (rows ?? Array.Empty<SKSB_App.Core.Integration.Erp.AccountingProjectRow>())
            .Where(r => !string.IsNullOrWhiteSpace(r.Code))
            .GroupBy(r => r.Code.Trim(), StringComparer.OrdinalIgnoreCase)
            .Select(g => g.First())
            .Select(r => new
            {
                Code = r.Code.Trim(),
                Description = (r.Description ?? string.Empty).Trim(),
                r.IsActive
            })
            .ToList();
        string[] codes = clean.Select(r => r.Code).ToArray();

        Db.ExecuteInTransaction((conn, trans) =>
        {
            conn.Execute(SqlEnsureSqlAccountProjects, transaction: trans);
            if (clean.Count > 0) conn.Execute(SqlSqlAccountProjectUpsert, clean, trans);
            if (codes.Length > 0)
            {
                conn.Execute(
                    "UPDATE lookup_sql_account_projects SET is_active = FALSE, updated_at = CURRENT_TIMESTAMP WHERE NOT (code = ANY(@Codes));",
                    new { Codes = codes }, trans);
            }
        });

        AppLogger.Info($"[ServerDispatcher] lookup_sql_account_projects synced ({clean.Count} row(s)).");
    }

    /// <summary>Active SQL Accounting project codes cached in PostgreSQL (used when SQL Accounting itself is unreachable).</summary>
    public static List<string> FetchActiveSqlAccountProjectCodes()
    {
        var codes = new List<string>();
        Db.ExecuteInTransaction((conn, trans) =>
        {
            conn.Execute(SqlEnsureSqlAccountProjects, transaction: trans);
            codes = conn.Query<string>(
                "SELECT code FROM lookup_sql_account_projects WHERE is_active = TRUE ORDER BY code;",
                transaction: trans).ToList();
        });
        return codes;
    }
}
