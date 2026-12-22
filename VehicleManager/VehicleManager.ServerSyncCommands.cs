namespace SKSB_App.VehicleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;
using System.Globalization;

internal static class ServerSyncCommands
{
    private static (List<Workshop> Workshops, List<InsuranceCompanyRecord> Insurers, List<FuelCardRecord> FuelCards, List<string> FuelCompanies) ExtractAuxiliaryTables()
    {
        var workshops = new List<Workshop>();
        var insuranceCompanies = new List<InsuranceCompanyRecord>();
        var fuelCards = new List<FuelCardRecord>();
        var fuelCompanies = new List<string>();

        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return (workshops, insuranceCompanies, fuelCards, fuelCompanies);

        dynamic? wsWorkshops = SheetMapperHelper.ResolveSheetSafely((object)wb, new[] { "Workshops", "Workshop" }, "Workshops");
        if (wsWorkshops != null)
            workshops = TableMapper.ExtractFromTable<Workshop>((object)wsWorkshops, "WorkshopsTable");

        dynamic? wsInsurances = SheetMapperHelper.ResolveSheetSafely((object)wb, new[] { "Insurances", "Insurance" }, "Insurances");
        if (wsInsurances != null)
            insuranceCompanies = TableMapper.ExtractFromTable<InsuranceCompanyRecord>((object)wsInsurances, "InsuranceCompaniesTable");

        dynamic? wsOdometers = SheetMapperHelper.ResolveSheetSafely((object)wb, new[] { "Odometers", "Odometer" }, "Odometers");
        if (wsOdometers != null)
        {
            fuelCards = TableMapper.ExtractFromTable<FuelCardRecord>((object)wsOdometers, "FuelCardsTable");

            // Extract ONLY valid rows inside the ListObject boundary so deleted rows are excluded
            var companyRecords = TableMapper.ExtractFromTable<FuelCompanyNameRecord>((object)wsOdometers, "FuelCompanyNamesTable", "FuelCompaniesTable");
            fuelCompanies = companyRecords.Select(c => c.FuelCompanyName).Where(n => !string.IsNullOrWhiteSpace(n)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }

        return (workshops, insuranceCompanies, fuelCards, fuelCompanies);
    }

    private static void SaveAuxiliarySnapshots(List<Workshop> workshops, List<InsuranceCompanyRecord> insuranceCompanies, List<FuelCardRecord> fuelCards, List<string> fuelCompanies)
    {
        OfflineSnapshot.Save(workshops, writeToDatabase: false);
        OfflineSnapshot.Save(insuranceCompanies, writeToDatabase: false);
        OfflineSnapshot.Save(fuelCards, writeToDatabase: false);
        OfflineSnapshot.Save(fuelCompanies.Select(n => new FuelCompanyNameRecord { FuelCompanyName = n }).ToList(), writeToDatabase: false);
    }

    /// <summary>Offline save: snapshots the master list AND every auxiliary table, and queues the pending upload.</summary>
    internal static void SaveVehiclesOffline(List<VehicleRecord> vehicleList)
    {
        var (workshops, insuranceCompanies, fuelCards, fuelCompanies) = ExtractAuxiliaryTables();
        SaveAuxiliarySnapshots(workshops, insuranceCompanies, fuelCards, fuelCompanies);
        var (localDrafts, serverVehicles) = PartitionPersonalDrafts(vehicleList ?? new List<VehicleRecord>());
        PersonalDraftStore.Save(localDrafts);
        InheritChildPlates(serverVehicles);
        SheetMapper.PartitionAndPersistChildDrafts(serverVehicles, allowClearDrafts: true);
        OfflineSnapshot.SaveOfflineSnapshot(serverVehicles);
    }

    /// <summary>
    /// Splits sheet rows into personal local Drafts (never uploaded) and server rows. A Draft that already exists on
    /// the server baseline is a server row; a Draft with a queued VOC upload is promoted to Pending_Document.
    /// </summary>
    private static (List<VehicleRecord> LocalDrafts, List<VehicleRecord> ServerVehicles) PartitionPersonalDrafts(List<VehicleRecord> vehicles)
    {
        var local = new List<VehicleRecord>();
        var server = new List<VehicleRecord>();
        foreach (var v in vehicles)
        {
            string key = RowDelta.NormUpperKey(v.VehiclePlate);
            bool isDraft = v.VehicleStatus == VehicleStatus.Draft && key.Length > 0;
            bool pending = isDraft && ComplianceFilesCoordinator.HasPendingMaster(v.VehiclePlate);
            if (pending) v.VehicleStatus = VehicleStatus.Pending_Document;

            if (isDraft && !pending && !VehicleBaseline.TryGetUpdatedAt(key, out _))
                local.Add(v);
            else
                server.Add(v);
        }
        return (local, server);
    }

    // =========================================================================
    // 1. DELTA BASELINES & FINGERPRINTS
    // =========================================================================
    // Rows as last loaded from the server; diffing the sheet against them yields the delta to save. Fingerprints
    // cover the persisted user-editable fields only (rollups / calculated / UI-only lookup columns are excluded).
    private static readonly TableBaseline<string> VehicleBaseline = new();
    private static readonly TableBaseline<long> MaintenanceBaseline = new();
    private static readonly TableBaseline<long> ServiceBaseline = new();
    private static readonly TableBaseline<long> RoadTaxBaseline = new();
    private static readonly TableBaseline<long> InspectionBaseline = new();
    private static readonly TableBaseline<long> PermitBaseline = new();
    private static readonly TableBaseline<long> InsuranceBaseline = new();
    private static readonly TableBaseline<long> InsuranceClaimBaseline = new();
    private static readonly TableBaseline<long> OdometerBaseline = new();
    private static readonly TableBaseline<long> WorkshopBaseline = new();
    private static readonly TableBaseline<string> InsuranceCompanyBaseline = new();
    private static readonly TableBaseline<string> FuelCardBaseline = new();

    // Precision: money 2 dp (RowDelta.Norm default), odometers 1 dp, fuel price / litres 4 dp.
    private const int OdoDecimals = 1;
    private const int FuelDecimals = 4;

    private static string VehicleFingerprint(VehicleRecord v)
    {
        var d = v.VehicleDetail ?? new VehicleDetail();
        return RowDelta.JoinFields(
            RowDelta.NormUpperKey(v.VehiclePlate), d.Type.ToString(), RowDelta.Norm(d.Brand), RowDelta.Norm(d.Model), RowDelta.Norm(d.VIN),
            RowDelta.Norm(d.BoughtDate), ClaimIdLinkHelper.NormalizeIds(d.BoughtClaimIds), RowDelta.Norm(d.SoldDate), ClaimIdLinkHelper.NormalizeIds(d.SoldClaimIds),
            RowDelta.Norm(d.CurrentOdometer, OdoDecimals), v.VehicleStatus.ToString());
    }

    // Claim-sourced prices (Bought / Sold Price, Repair Total Cost, Cost, Claim Amount) are read-only: their Claim ID
    // links are fingerprinted instead, so resolved prices never look like edits.
    private static string MaintenanceFingerprint(Maintenance m) => RowDelta.JoinFields(
        RowDelta.Norm(m.MaintenanceID), RowDelta.NormUpperKey(m.VehiclePlate), m.ServiceType.ToString(),
        RowDelta.Norm(m.DateIn), RowDelta.Norm(m.EstimatedReturn), RowDelta.Norm(m.DateCompleted),
        RowDelta.Norm(m.OdometerIn, OdoDecimals), RowDelta.Norm(m.OdometerOut, OdoDecimals),
        RowDelta.Norm(m.WorkshopName), RowDelta.Norm(m.WorkshopAddress), m.MaintenanceStatus.ToString(),
        ClaimIdLinkHelper.NormalizeIds(m.ClaimIds),
        RowDelta.Norm(m.TyreCost), RowDelta.Norm(m.BrakeCost), RowDelta.Norm(m.ClutchCost), RowDelta.Norm(m.FuelPumpCost),
        RowDelta.Norm(m.AircondCost), RowDelta.Norm(m.WiringCost), RowDelta.Norm(m.BatteryCost), RowDelta.Norm(m.TowingCost), RowDelta.Norm(m.CushionCost),
        RowDelta.Norm(m.PartsCost), RowDelta.Norm(m.Remarks));

    private static string ServiceFingerprint(VehicleService s) => RowDelta.JoinFields(
        RowDelta.Norm(s.ServiceID), RowDelta.NormUpperKey(s.VehiclePlate), s.ServiceCategory.ToString(), RowDelta.Norm(s.ServiceDate),
        RowDelta.Norm(s.OdometerAtService, OdoDecimals), RowDelta.Norm(s.NextServiceOdometer, OdoDecimals), RowDelta.Norm(s.NextServiceDate),
        RowDelta.Norm(s.WorkshopName), RowDelta.Norm(s.WorkshopAddress), s.Status.ToString(), ClaimIdLinkHelper.NormalizeIds(s.ClaimIds), RowDelta.Norm(s.Remarks));

    private static string RenewalFingerprint(VehicleRenewalRecord r) => RowDelta.JoinFields(
        RowDelta.NormUpperKey(r.VehiclePlate), RowDelta.Norm(r.RenewDate), RowDelta.Norm(r.ExpiryDate), ClaimIdLinkHelper.NormalizeIds(r.ClaimIds), RowDelta.Norm(r.Remarks));

    private static string RoadTaxFingerprint(RoadTax r) => RowDelta.JoinFields(
        RowDelta.Norm(r.RoadTaxID), RenewalFingerprint(r), r.Status.ToString());

    private static string PermitFingerprint(VehiclePermit p) => RowDelta.JoinFields(
        RowDelta.Norm(p.PermitID), RenewalFingerprint(p), p.PermitType.ToString(), p.Status.ToString());

    private static string InsuranceFingerprint(VehicleInsurance i) => RowDelta.JoinFields(
        RowDelta.Norm(i.InsuranceID), RenewalFingerprint(i), RowDelta.Norm(i.InsuranceNumber), RowDelta.Norm(i.InsuranceCompany),
        i.InsuranceType.ToString(), i.Status.ToString());

    private static string InspectionFingerprint(Inspection i) => RowDelta.JoinFields(
        RowDelta.Norm(i.InspectionID), RowDelta.NormUpperKey(i.VehiclePlate), RowDelta.Norm(i.ScheduleDateIn), RowDelta.Norm(i.DateOut), RowDelta.Norm(i.ExpiryDate),
        ClaimIdLinkHelper.NormalizeIds(i.ClaimIds), i.Status.ToString(), RowDelta.Norm(i.Address), RowDelta.Norm(i.Remarks));

    private static string InsuranceClaimFingerprint(InsuranceClaim c) => RowDelta.JoinFields(
        RowDelta.Norm(c.ClaimID), RowDelta.NormUpperKey(c.VehiclePlate), RowDelta.Norm(c.ClaimDate), RowDelta.Norm(c.SettlementDate), RowDelta.Norm(c.StaffID),
        RowDelta.Norm(c.MaintenanceID), RowDelta.Norm(c.WorkshopName), c.Status.ToString(), ClaimIdLinkHelper.NormalizeIds(c.ClaimIds), RowDelta.Norm(c.Remarks));

    /// <summary>Odometer Before is a rollup of earlier rows (recomputed on every load), so it is not fingerprinted.</summary>
    private static string OdometerFingerprint(OdometerLog o) => RowDelta.JoinFields(
        RowDelta.Norm(o.OdometerID), RowDelta.NormUpperKey(o.VehiclePlate), RowDelta.Norm(o.Date), RowDelta.Norm(o.StaffID), RowDelta.Norm(o.Project),
        RowDelta.Norm(o.CurrentOdometer, OdoDecimals), RowDelta.Norm(o.FuelCardNumber), RowDelta.Norm(o.FuelCompany), RowDelta.Norm(o.StationName),
        RowDelta.Norm(o.ReceiptNumber), RowDelta.Norm(o.FuelType), RowDelta.Norm(o.PriceAtFueling, FuelDecimals), RowDelta.Norm(o.FuelAmount, FuelDecimals),
        RowDelta.Norm(o.Amount), RowDelta.Norm(o.Time), RowDelta.Norm(o.Remarks));

    // Core fingerprints (Remarks / note-only fields excluded): a saved row without proof may still take Remarks-only
    // edits, while any core edit requires a Source File (SourceFilePolicy).
    private static string RenewalCoreFingerprint(VehicleRenewalRecord r) => RowDelta.JoinFields(
        RowDelta.NormUpperKey(r.VehiclePlate), RowDelta.Norm(r.RenewDate), RowDelta.Norm(r.ExpiryDate), ClaimIdLinkHelper.NormalizeIds(r.ClaimIds));

    private static string RoadTaxCoreFingerprint(RoadTax r) => RowDelta.JoinFields(
        RowDelta.Norm(r.RoadTaxID), RenewalCoreFingerprint(r), r.Status.ToString());

    private static string PermitCoreFingerprint(VehiclePermit p) => RowDelta.JoinFields(
        RowDelta.Norm(p.PermitID), RenewalCoreFingerprint(p), p.PermitType.ToString(), p.Status.ToString());

    private static string InsuranceCoreFingerprint(VehicleInsurance i) => RowDelta.JoinFields(
        RowDelta.Norm(i.InsuranceID), RenewalCoreFingerprint(i), RowDelta.Norm(i.InsuranceNumber), RowDelta.Norm(i.InsuranceCompany),
        i.InsuranceType.ToString(), i.Status.ToString());

    private static string InspectionCoreFingerprint(Inspection i) => RowDelta.JoinFields(
        RowDelta.Norm(i.InspectionID), RowDelta.NormUpperKey(i.VehiclePlate), RowDelta.Norm(i.ScheduleDateIn), RowDelta.Norm(i.DateOut), RowDelta.Norm(i.ExpiryDate),
        ClaimIdLinkHelper.NormalizeIds(i.ClaimIds), i.Status.ToString(), RowDelta.Norm(i.Address));

    private static string OdometerCoreFingerprint(OdometerLog o) => RowDelta.JoinFields(
        RowDelta.Norm(o.OdometerID), RowDelta.NormUpperKey(o.VehiclePlate), RowDelta.Norm(o.Date), RowDelta.Norm(o.StaffID), RowDelta.Norm(o.Project),
        RowDelta.Norm(o.CurrentOdometer, OdoDecimals), RowDelta.Norm(o.FuelCardNumber), RowDelta.Norm(o.FuelCompany), RowDelta.Norm(o.StationName),
        RowDelta.Norm(o.ReceiptNumber), RowDelta.Norm(o.FuelType), RowDelta.Norm(o.PriceAtFueling, FuelDecimals), RowDelta.Norm(o.FuelAmount, FuelDecimals),
        RowDelta.Norm(o.Amount), RowDelta.Norm(o.Time));

    // Saved-row / core-modified probes used by SheetMapper's ChildSourceFileRule definitions.
    internal static bool IsSavedRoadTax(long id) => id > 0 && RoadTaxBaseline.ContainsKey(id);
    internal static bool IsSavedPermit(long id) => id > 0 && PermitBaseline.ContainsKey(id);
    internal static bool IsSavedInsurance(long id) => id > 0 && InsuranceBaseline.ContainsKey(id);
    internal static bool IsSavedInspection(long id) => id > 0 && InspectionBaseline.ContainsKey(id);
    internal static bool IsSavedOdometerRow(long id) => id > 0 && OdometerBaseline.ContainsKey(id);

    internal static bool IsRoadTaxCoreModified(RoadTax r) => RoadTaxBaseline.IsCoreModified(r.RoadTaxID, r, RoadTaxCoreFingerprint);
    internal static bool IsPermitCoreModified(VehiclePermit p) => PermitBaseline.IsCoreModified(p.PermitID, p, PermitCoreFingerprint);
    internal static bool IsInsuranceCoreModified(VehicleInsurance i) => InsuranceBaseline.IsCoreModified(i.InsuranceID, i, InsuranceCoreFingerprint);
    internal static bool IsInspectionCoreModified(Inspection i) => InspectionBaseline.IsCoreModified(i.InspectionID, i, InspectionCoreFingerprint);
    internal static bool IsOdometerCoreModified(OdometerLog o) => OdometerBaseline.IsCoreModified(o.OdometerID, o, OdometerCoreFingerprint);

    private static string WorkshopFingerprint(Workshop w) => RowDelta.JoinFields(
        RowDelta.Norm(w.WorkshopID), RowDelta.Norm(w.WorkshopName), RowDelta.Norm(w.WorkshopAddress), RowDelta.Norm(w.WorkshopOwner),
        RowDelta.Norm(w.PrimaryContact), RowDelta.Norm(w.SecondaryContact));

    private static string InsuranceCompanyFingerprint(InsuranceCompanyRecord c) => RowDelta.JoinFields(
        RowDelta.Norm(c.InsuranceCompany), RowDelta.Norm(c.CompanyContactNumber), RowDelta.Norm(c.CompanyAddress),
        RowDelta.Norm(c.InsuranceAgent), RowDelta.Norm(c.AgentContactNumber));

    /// <summary>Card Owner Name is derived from Card Owner ID (two-way sync), so it is not fingerprinted.</summary>
    private static string FuelCardFingerprint(FuelCardRecord c) => RowDelta.JoinFields(
        RowDelta.Norm(c.FuelCardNumber), RowDelta.Norm(c.FuelCompanyName), RowDelta.Norm(c.CardOwnerID),
        RowDelta.NormUpperKey(c.VehiclePlate), RowDelta.Norm(c.Password));

    private static void CaptureVehicleBaselines(List<VehicleRecord> serverList, ISet<string> failedChildTables)
    {
        VehicleBaseline.Capture(serverList, v => RowDelta.NormUpperKey(v.VehiclePlate), VehicleFingerprint, v => v.ServerUpdatedAt);

        // A child query that failed must not become an (incomplete) baseline: its rows would look "Added" and be
        // re-inserted with new IDs. Without a baseline the next save upserts them by their existing IDs instead.
        void CaptureChild<T>(TableBaseline<long> baseline, string table, Func<VehicleRecord, IEnumerable<T>?> selector,
            Func<T, long> key, Func<T, string> fingerprint, Func<T, string>? coreFingerprint = null) where T : VehicleChildRecord
        {
            if (failedChildTables.Contains(table)) { baseline.Clear(); return; }
            baseline.Capture(serverList.SelectMany(v => selector(v) ?? Enumerable.Empty<T>()), key, fingerprint, r => r.ServerUpdatedAt, coreFingerprint);
        }

        CaptureChild(MaintenanceBaseline, "vehicle_maintenance", v => v.Maintenances, m => m.MaintenanceID, MaintenanceFingerprint);
        CaptureChild(ServiceBaseline, "vehicle_services", v => v.Services, s => s.ServiceID, ServiceFingerprint);
        CaptureChild(RoadTaxBaseline, "vehicle_road_taxes", v => v.RoadTaxes, r => r.RoadTaxID, RoadTaxFingerprint, RoadTaxCoreFingerprint);
        CaptureChild(InspectionBaseline, "vehicle_inspections", v => v.Inspections, i => i.InspectionID, InspectionFingerprint, InspectionCoreFingerprint);
        CaptureChild(PermitBaseline, "vehicle_permits", v => v.Permits, p => p.PermitID, PermitFingerprint, PermitCoreFingerprint);
        CaptureChild(InsuranceBaseline, "vehicle_insurances", v => v.Insurances, i => i.InsuranceID, InsuranceFingerprint, InsuranceCoreFingerprint);
        CaptureChild(InsuranceClaimBaseline, "vehicle_insurance_claims", v => v.InsuranceClaims, c => c.ClaimID, InsuranceClaimFingerprint);
        CaptureChild(OdometerBaseline, "vehicle_odometers", v => v.OdometerLogs, o => o.OdometerID, OdometerFingerprint, OdometerCoreFingerprint);

        CaptureReviewBaselines(serverList, failedChildTables);
        CaptureApprovalBaselines(serverList, failedChildTables);
    }

    // -------------------------------------------------------------------------
    // can_approve enforcement (EditNoApprove / ApproveOnly)
    // -------------------------------------------------------------------------
    private static readonly ApprovalBaseline<string> VehicleApprovalBaseline = new();
    private static readonly ApprovalBaseline<long> PermitApprovalBaseline = new(), RoadTaxApprovalBaseline = new(),
        InspectionApprovalBaseline = new(), InsuranceApprovalBaseline = new(), OdometerApprovalBaseline = new(),
        MaintenanceApprovalBaseline = new(), ServiceApprovalBaseline = new(), InsuranceClaimApprovalBaseline = new();

    private static void CaptureApprovalBaselines(List<VehicleRecord> serverList, ISet<string> failedChildTables)
    {
        static RowApproval Pending<T>(T _) => RowApproval.Pending;
        var vs = serverList.Where(v => v != null).ToList();
        VehicleApprovalBaseline.Capture(vs, v => RowDelta.NormUpperKey(v.VehiclePlate), v => ApprovalGuard.ReviewState(v), VehicleFingerprint,
            v => !string.IsNullOrWhiteSpace(v.VehiclePlate));
        void Child<T>(ApprovalBaseline<long> bl, string table, Func<VehicleRecord, IEnumerable<T>?> sel, Func<T, long> key,
            Func<T, RowApproval> state, Func<T, string> fp) =>
            bl.Capture(failedChildTables.Contains(table) ? null : vs.SelectMany(v => sel(v) ?? Enumerable.Empty<T>()), key, state, fp, r => key(r) > 0);
        Child(PermitApprovalBaseline, "vehicle_permits", v => v.Permits, p => p.PermitID, p => ApprovalGuard.ReviewState(p), PermitFingerprint);
        Child(RoadTaxApprovalBaseline, "vehicle_road_taxes", v => v.RoadTaxes, r => r.RoadTaxID, r => ApprovalGuard.ReviewState(r), RoadTaxFingerprint);
        Child(InspectionApprovalBaseline, "vehicle_inspections", v => v.Inspections, i => i.InspectionID, i => ApprovalGuard.ReviewState(i), InspectionFingerprint);
        Child(InsuranceApprovalBaseline, "vehicle_insurances", v => v.Insurances, i => i.InsuranceID, i => ApprovalGuard.ReviewState(i), InsuranceFingerprint);
        Child(OdometerApprovalBaseline, "vehicle_odometers", v => v.OdometerLogs, o => o.OdometerID, o => ApprovalGuard.ReviewState(o), OdometerFingerprint);
        Child(MaintenanceApprovalBaseline, "vehicle_maintenance", v => v.Maintenances, m => m.MaintenanceID, Pending, MaintenanceFingerprint);
        Child(ServiceApprovalBaseline, "vehicle_services", v => v.Services, s => s.ServiceID, Pending, ServiceFingerprint);
        Child(InsuranceClaimApprovalBaseline, "vehicle_insurance_claims", v => v.InsuranceClaims, c => c.ClaimID, Pending, InsuranceClaimFingerprint);
    }

    /// <summary>
    /// Applies the user's can_approve rules to the vehicle master and the review-bearing child tables (permit, road_tax, inspection,
    /// insurance, odometer). ApproveOnly additionally locks maintenance / services / insurance claims. <paramref name="addIssue"/> receives (table label, message).
    /// </summary>
    internal static void EnforceApprovalPermission(IReadOnlyList<VehicleRecord> vehicles, Action<string, string> addIssue)
    {
        var mode = ApprovalGuard.GetMode(ManagerKeys.Vehicle);
        if (mode == ApprovalMode.Full) return;
        var all = vehicles.Where(v => v != null && !string.IsNullOrWhiteSpace(v.VehiclePlate)).ToList();
        static string Plate(string? p) => (p ?? string.Empty).Trim().ToUpperInvariant();

        void Review<T>(string label, IEnumerable<T> rows, ApprovalBaseline<long> bl, Func<T, long> id, Func<T, string> fp) where T : IReviewableRow =>
            ApprovalGuard.Enforce(mode, "Vehicle Manager", rows.Where(r => r != null).ToList(), bl, id, r => id(r) <= 0,
                r => ApprovalGuard.ReviewState(r), fp, r => ApprovalGuard.ResetReview(r),
                r => id(r) > 0 ? $"{label} #{id(r)}" : $"{label} (new row)", msg => addIssue(label, msg), k => $"{label} #{k}");
        void Locked<T>(string label, IEnumerable<T> rows, ApprovalBaseline<long> bl, Func<T, long> id, Func<T, string> fp)
        {
            if (mode != ApprovalMode.ApproveOnly) return;
            ApprovalGuard.Enforce(mode, "Vehicle Manager", rows.Where(r => r != null).ToList(), bl, id, r => id(r) <= 0,
                _ => RowApproval.Pending, fp, _ => { }, r => id(r) > 0 ? $"{label} #{id(r)}" : $"{label} (new row)",
                msg => addIssue(label, msg), k => $"{label} #{k}");
        }

        ApprovalGuard.Enforce(mode, "Vehicle Manager", all, VehicleApprovalBaseline, v => Plate(v.VehiclePlate),
            v => VehicleApprovalBaseline.HasBaseline && !VehicleApprovalBaseline.TryGet(Plate(v.VehiclePlate), out _),
            v => ApprovalGuard.ReviewState(v), VehicleFingerprint, v => ApprovalGuard.ResetReview(v),
            v => $"All Vehicles: {Plate(v.VehiclePlate)}", msg => addIssue("All Vehicles", msg), k => $"All Vehicles: {k}");
        Review("Permits", all.SelectMany(v => v.Permits ?? new()), PermitApprovalBaseline, p => p.PermitID, PermitFingerprint);
        Review("Road Taxes", all.SelectMany(v => v.RoadTaxes ?? new()), RoadTaxApprovalBaseline, r => r.RoadTaxID, RoadTaxFingerprint);
        Review("Inspections", all.SelectMany(v => v.Inspections ?? new()), InspectionApprovalBaseline, i => i.InspectionID, InspectionFingerprint);
        Review("Insurances", all.SelectMany(v => v.Insurances ?? new()), InsuranceApprovalBaseline, i => i.InsuranceID, InsuranceFingerprint);
        Review("Odometer Logs", all.SelectMany(v => v.OdometerLogs ?? new()), OdometerApprovalBaseline, o => o.OdometerID, OdometerFingerprint);
        Locked("Maintenance", all.SelectMany(v => v.Maintenances ?? new()), MaintenanceApprovalBaseline, m => m.MaintenanceID, MaintenanceFingerprint);
        Locked("Services", all.SelectMany(v => v.Services ?? new()), ServiceApprovalBaseline, s => s.ServiceID, ServiceFingerprint);
        Locked("Insurance Claims", all.SelectMany(v => v.InsuranceClaims ?? new()), InsuranceClaimApprovalBaseline, c => c.ClaimID, InsuranceClaimFingerprint);
    }

    // -------------------------------------------------------------------------
    // Baseline review status (lets SheetMapper stamp ReviewedBy / ReviewedAt only when the status actually changed)
    // -------------------------------------------------------------------------
    private static readonly Dictionary<(string Table, long Id), ReviewStatus> _baselineReviews = new();
    private static readonly Dictionary<string, ReviewStatus> _baselineVehicleReviews = new();
    private static readonly object _reviewSync = new();

    internal static bool TryGetBaselineVehicleReview(string plate, out ReviewStatus status)
    {
        lock (_reviewSync)
        {
            if (!string.IsNullOrWhiteSpace(plate) && _baselineVehicleReviews.TryGetValue(plate.Trim().ToUpperInvariant(), out status)) return true;
        }
        status = default;
        return false;
    }

    private static void CaptureReviewBaselines(List<VehicleRecord> serverList, ISet<string> failedChildTables)
    {
        lock (_reviewSync)
        {
            _baselineReviews.Clear();
            _baselineVehicleReviews.Clear();
            foreach (var v in serverList)
            {
                if (v == null) continue;
                if (!string.IsNullOrWhiteSpace(v.VehiclePlate)) _baselineVehicleReviews[v.VehiclePlate.Trim().ToUpperInvariant()] = v.ReviewStatus;
                if (!failedChildTables.Contains("vehicle_permits"))
                    foreach (var p in v.Permits ?? new()) if (p.PermitID > 0) _baselineReviews[("permit", p.PermitID)] = p.ReviewStatus;
                if (!failedChildTables.Contains("vehicle_road_taxes"))
                    foreach (var r in v.RoadTaxes ?? new()) if (r.RoadTaxID > 0) _baselineReviews[("road_tax", r.RoadTaxID)] = r.ReviewStatus;
                if (!failedChildTables.Contains("vehicle_inspections"))
                    foreach (var i in v.Inspections ?? new()) if (i.InspectionID > 0) _baselineReviews[("inspection", i.InspectionID)] = i.ReviewStatus;
                if (!failedChildTables.Contains("vehicle_insurances"))
                    foreach (var i in v.Insurances ?? new()) if (i.InsuranceID > 0) _baselineReviews[("insurance", i.InsuranceID)] = i.ReviewStatus;
                if (!failedChildTables.Contains("vehicle_odometers"))
                    foreach (var o in v.OdometerLogs ?? new()) if (o.OdometerID > 0) _baselineReviews[("odometer", o.OdometerID)] = o.ReviewStatus;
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

    // =========================================================================
    // 2. SAVE COMMANDS
    // =========================================================================
    /// <summary>
    /// Non-interactive save (startup pending upload / contracts without conflict checks). Upsert-only: with no
    /// baseline every row is upserted; with a baseline only changed rows are written, overwriting the server.
    /// </summary>
    internal static bool SaveVehiclesSilent(List<VehicleRecord> vehicleList, out string errorMessage) =>
        SaveVehiclesWithDelta(vehicleList, forceOverwrite: true, out errorMessage, out _, allowClearDrafts: false);

    /// <summary>
    /// Delta save: only rows that differ from the last server load are written (no hard deletes) across
    /// vehicle_master, the 7 child tables and the auxiliary directories, in one transaction. Modified rows are
    /// checked against their server <c>updated_at</c>; on conflict nothing is saved and <paramref name="conflicts"/>
    /// lists the affected rows.
    /// </summary>
    internal static bool SaveVehiclesWithDelta(List<VehicleRecord> vehicleList, bool forceOverwrite, out string errorMessage, out IReadOnlyList<ConcurrencyConflict>? conflicts, bool allowClearDrafts = true)
    {
        vehicleList ??= new List<VehicleRecord>();
        return ServerSyncHelper.ExecuteDeltaSave(Module, "SaveVehiclesWithDelta", out errorMessage, out conflicts, setError =>
        {
            // 0. Personal local Drafts never reach PostgreSQL / OfflineSnapshot; only server rows continue below.
            var (localDrafts, serverVehicles) = PartitionPersonalDrafts(vehicleList);
            if (localDrafts.Count > 0 || allowClearDrafts) PersonalDraftStore.Save(localDrafts);
            vehicleList = serverVehicles;

            // 0b. File-less new compliance / odometer child rows stay as personal local child Drafts.
            InheritChildPlates(vehicleList);
            SheetMapper.PartitionAndPersistChildDrafts(vehicleList, allowClearDrafts);

            // 1. Auxiliary tables from the active workbook. Startup pending-upload commit runs before
            //    PopulateWorksheet: empty sheets must not hide the auxiliary rows saved offline.
            var (workshops, insuranceCompanies, fuelCards, fuelCompanies) = ExtractAuxiliaryTables();
            if (OfflineSnapshot.HasPendingSnapshot<List<VehicleRecord>>())
            {
                if (workshops.Count == 0) workshops = OfflineSnapshot.Load<List<Workshop>>() ?? workshops;
                if (insuranceCompanies.Count == 0) insuranceCompanies = OfflineSnapshot.Load<List<InsuranceCompanyRecord>>() ?? insuranceCompanies;
                if (fuelCards.Count == 0) fuelCards = OfflineSnapshot.Load<List<FuelCardRecord>>() ?? fuelCards;
                if (fuelCompanies.Count == 0)
                {
                    fuelCompanies = (OfflineSnapshot.Load<List<FuelCompanyNameRecord>>() ?? new())
                        .Select(c => c.FuelCompanyName).Where(n => !string.IsNullOrWhiteSpace(n)).ToList();
                }
            }

            // 2. Child rows inherit the owning plate when the sheet left it blank.
            foreach (var v in vehicleList)
            {
                void Inherit(IEnumerable<VehicleChildRecord>? rows)
                {
                    foreach (var c in rows ?? Enumerable.Empty<VehicleChildRecord>())
                        if (string.IsNullOrWhiteSpace(c.VehiclePlate)) c.VehiclePlate = v.VehiclePlate;
                }
                Inherit(v.Maintenances); Inherit(v.Services); Inherit(v.RoadTaxes); Inherit(v.Inspections); Inherit(v.Permits);
                Inherit(v.Insurances); Inherit(v.InsuranceClaims); Inherit(v.OdometerLogs);
            }

            var vehicles = vehicleList.Where(v => !string.IsNullOrWhiteSpace(v.VehiclePlate)).ToList();
            IEnumerable<T> Children<T>(Func<VehicleRecord, IEnumerable<T>?> selector) where T : VehicleChildRecord =>
                vehicles.SelectMany(v => selector(v) ?? Enumerable.Empty<T>()).Where(c => !string.IsNullOrWhiteSpace(c.VehiclePlate));

            // 3. Diff every table against its server baseline.
            var payload = new VehicleDeltaPayload
            {
                Vehicles = VehicleBaseline.Diff(vehicles, v => RowDelta.NormUpperKey(v.VehiclePlate), VehicleFingerprint),
                Maintenances = MaintenanceBaseline.Diff(Children(v => v.Maintenances), m => m.MaintenanceID, MaintenanceFingerprint),
                Services = ServiceBaseline.Diff(Children(v => v.Services), s => s.ServiceID, ServiceFingerprint),
                RoadTaxes = RoadTaxBaseline.Diff(Children(v => v.RoadTaxes), r => r.RoadTaxID, RoadTaxFingerprint),
                Inspections = InspectionBaseline.Diff(Children(v => v.Inspections), i => i.InspectionID, InspectionFingerprint),
                Permits = PermitBaseline.Diff(Children(v => v.Permits), p => p.PermitID, PermitFingerprint),
                Insurances = InsuranceBaseline.Diff(Children(v => v.Insurances), i => i.InsuranceID, InsuranceFingerprint),
                InsuranceClaims = InsuranceClaimBaseline.Diff(Children(v => v.InsuranceClaims), c => c.ClaimID, InsuranceClaimFingerprint),
                OdometerLogs = OdometerBaseline.Diff(Children(v => v.OdometerLogs), o => o.OdometerID, OdometerFingerprint),
                Workshops = WorkshopBaseline.Diff(workshops.Where(w => !string.IsNullOrWhiteSpace(w.WorkshopName)), w => w.WorkshopID, WorkshopFingerprint),
                InsuranceCompanies = InsuranceCompanyBaseline.Diff(
                    insuranceCompanies.Where(c => !string.IsNullOrWhiteSpace(c.InsuranceCompany)), c => RowDelta.Norm(c.InsuranceCompany), InsuranceCompanyFingerprint),
                FuelCards = FuelCardBaseline.Diff(
                    fuelCards.Where(c => !string.IsNullOrWhiteSpace(c.FuelCardNumber)), c => RowDelta.Norm(c.FuelCardNumber), FuelCardFingerprint),
                FuelCompanies = fuelCompanies
            };

            AppLogger.Info(
                $"[{Module}] Delta save (force={forceOverwrite}): Vehicles={vehicles.Count}, Maintenances={vehicles.Sum(v => v.Maintenances.Count)}, " +
                $"Services={vehicles.Sum(v => v.Services?.Count ?? 0)}, RoadTaxes={vehicles.Sum(v => v.RoadTaxes.Count)}, Inspections={vehicles.Sum(v => v.Inspections.Count)}, " +
                $"Permits={vehicles.Sum(v => v.Permits.Count)}, Insurances={vehicles.Sum(v => v.Insurances.Count)}, " +
                $"InsuranceClaims={vehicles.Sum(v => v.InsuranceClaims?.Count ?? 0)}, Odometers={vehicles.Sum(v => v.OdometerLogs.Count)}");

            // 4. Single transaction (rolled back on any conflict); local snapshots only after the server accepted it.
            ServerDispatcher.PersistVehicleDelta(payload, forceOverwrite);

            SaveAuxiliarySnapshots(workshops, insuranceCompanies, fuelCards, fuelCompanies);
            OfflineSnapshot.Save(vehicleList, writeToDatabase: false);
            return true;
        });
    }

    // =========================================================================
    // 3. CONCURRENCY CONFLICT RESOLUTION ("Keep Server Values")
    // =========================================================================
    /// <summary>
    /// After the pane wrote the server's values into the conflicting cells, re-reads ONLY those rows and moves their
    /// delta baselines to the server's latest fingerprint + <c>updated_at</c>. The next save then treats them as
    /// unchanged, while every other edited row keeps its local edits and its original baseline.
    /// </summary>
    internal static void AcceptServerConflictBaselines(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        ServerSyncHelper.RefreshConflictBaselines(Module, conflicts, db =>
        {
            int refreshed = 0;

            void RefreshChild<T>(string table, string idColumn, TableBaseline<long> baseline,
                Func<object, string, T> map, Func<T, long> key, Func<T, string> fingerprint, Func<T, string>? coreFingerprint = null) where T : VehicleChildRecord =>
                refreshed += RowDelta.RefreshByIds(db, conflicts, table, idColumn, baseline,
                    r => map((object)r, ServerSyncHelper.ColumnText((object)r, "vehicle_plate")), key, fingerprint, rec => rec.ServerUpdatedAt, coreFingerprint);

            refreshed += RowDelta.RefreshByStringKeys(db, conflicts, "vehicle_master",
                "SELECT * FROM vehicle_master WHERE vehicle_plate = ANY(@Keys);", upperCaseKeys: true, VehicleBaseline,
                r => MapVehicleRow((object)r), v => RowDelta.NormUpperKey(v.VehiclePlate), VehicleFingerprint, v => v.ServerUpdatedAt);

            RefreshChild("vehicle_maintenance", "maintenance_id", MaintenanceBaseline, MapMaintenanceRow, m => m.MaintenanceID, MaintenanceFingerprint);
            RefreshChild("vehicle_services", "service_id", ServiceBaseline, MapServiceRow, s => s.ServiceID, ServiceFingerprint);
            RefreshChild("vehicle_road_taxes", "road_tax_id", RoadTaxBaseline, MapRoadTaxRow, r => r.RoadTaxID, RoadTaxFingerprint, RoadTaxCoreFingerprint);
            RefreshChild("vehicle_inspections", "inspection_id", InspectionBaseline, MapInspectionRow, i => i.InspectionID, InspectionFingerprint, InspectionCoreFingerprint);
            RefreshChild("vehicle_permits", "permit_id", PermitBaseline, MapPermitRow, p => p.PermitID, PermitFingerprint, PermitCoreFingerprint);
            RefreshChild("vehicle_insurances", "insurance_id", InsuranceBaseline, MapInsuranceRow, i => i.InsuranceID, InsuranceFingerprint, InsuranceCoreFingerprint);
            RefreshChild("vehicle_insurance_claims", "claim_id", InsuranceClaimBaseline, MapInsuranceClaimRow, c => c.ClaimID, InsuranceClaimFingerprint);
            RefreshChild("vehicle_odometers", "odometer_id", OdometerBaseline, MapOdometerRow, o => o.OdometerID, OdometerFingerprint, OdometerCoreFingerprint);

            long[] workshopIds = RowDelta.ConflictIdsFor(conflicts, "vehicle_workshops");
            if (workshopIds.Length > 0)
            {
                foreach (var w in db.Query<Workshop>(SqlSelectWorkshops + " WHERE workshop_id = ANY(@Ids);", new { Ids = workshopIds }))
                {
                    WorkshopBaseline.UpsertEntry(w.WorkshopID, WorkshopFingerprint(w), w.ServerUpdatedAt);
                    refreshed++;
                }
            }

            string[] insurers = RowDelta.ConflictKeysFor(conflicts, "vehicle_insurance_companies");
            if (insurers.Length > 0)
            {
                foreach (var c in db.Query<InsuranceCompanyRecord>(SqlSelectInsuranceCompanies + " WHERE insurance_company = ANY(@Keys);", new { Keys = insurers }))
                {
                    InsuranceCompanyBaseline.UpsertEntry(RowDelta.Norm(c.InsuranceCompany), InsuranceCompanyFingerprint(c), c.ServerUpdatedAt);
                    refreshed++;
                }
            }

            string[] cards = RowDelta.ConflictKeysFor(conflicts, "vehicle_fuel_cards");
            if (cards.Length > 0)
            {
                foreach (var c in db.Query<FuelCardRecord>(SqlSelectFuelCards + " WHERE fuel_card_number = ANY(@Keys);", new { Keys = cards }))
                {
                    FuelCardBaseline.UpsertEntry(RowDelta.Norm(c.FuelCardNumber), FuelCardFingerprint(c), c.ServerUpdatedAt);
                    refreshed++;
                }
            }

            AppLogger.Info($"[{Module}] Keep Server Values: refreshed {refreshed} conflict baseline(s) for {conflicts.Count} conflict(s).");
        });
    }

    /// <summary>Child rows inherit the owning plate when the sheet left it blank.</summary>
    private static void InheritChildPlates(List<VehicleRecord> vehicles)
    {
        foreach (var v in vehicles)
        {
            if (v == null) continue;
            void Inherit(IEnumerable<VehicleChildRecord>? rows)
            {
                foreach (var c in rows ?? Enumerable.Empty<VehicleChildRecord>())
                    if (c != null && string.IsNullOrWhiteSpace(c.VehiclePlate)) c.VehiclePlate = v.VehiclePlate;
            }
            Inherit(v.RoadTaxes); Inherit(v.Inspections); Inherit(v.Permits); Inherit(v.Insurances); Inherit(v.OdometerLogs);
        }
    }

    internal static List<VehicleRecord> FetchVehicleRecords()
    {
        var list = ServerSyncHelper.FetchAuthoritativeList(Module, "VehicleRecord (all vehicle tables)", QueryVehicleRecords);
        // Personal local child Drafts (file-less new compliance / odometer rows) merge back after baselines and
        // server file caches were captured, under temporary IDs that never match a server row.
        if (list != null) SheetMapper.MergePersistedChildDrafts(list);
        // Offline fallback (server query never ran): claim cache comes from its snapshot.
        VehicleClaimLink.EnsureCacheLoaded();
        return list;
    }

    /// <summary>Qualifying Claim Manager claims (Approved / Paid / Settled with a vehicle) into the claim-link cache.</summary>
    private static void RefreshVehicleClaimCache()
    {
        try { VehicleClaimLink.RefreshCache(ServerDispatcher.FetchVehicleQualifyingClaims()); }
        catch (Exception ex) { AppLogger.Warn($"[{Module}] Qualifying vehicle claim fetch failed: {ex.Message}"); }
    }

    /// <summary>Assembles every vehicle (master + all child tables) from PostgreSQL. An empty server returns an empty list.</summary>
    private static List<VehicleRecord> QueryVehicleRecords(PostgreSqlService db)
    {
        // 1. Fetch Vehicle Master
        const string sqlMaster = "SELECT * FROM vehicle_master ORDER BY vehicle_plate;";
        var rawVehicles = db.Query<dynamic>(sqlMaster).ToList();
        AppLogger.Info($"[PostgreSQL Query] vehicle_master returned {rawVehicles.Count} record(s).");

        // Child tables whose query failed: their baselines are cleared instead of captured from partial data.
        var failedChildTables = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        if (rawVehicles.Any())
        {
            var serverVehicles = new List<VehicleRecord>();
            foreach (var v in rawVehicles) serverVehicles.Add(MapVehicleRow((object)v));

            var maintMap = new Dictionary<string, VehicleRecord>(StringComparer.OrdinalIgnoreCase);
            foreach (var v in serverVehicles) maintMap[v.VehiclePlate] = v;

            // 2-8. Child tables (one query each; rows attach to their vehicle by plate)
            void LoadChildren<T>(string table, string idColumn, Func<VehicleRecord, List<T>> list, Func<object, string, T> map)
            {
                try
                {
                    var rows = db.Query<dynamic>($"SELECT * FROM {table} ORDER BY {idColumn};").ToList();
                    AppLogger.Info($"[PostgreSQL Query] {table} returned {rows.Count} record(s).");
                    foreach (var row in rows)
                    {
                        object r = row;
                        string plate = ServerSyncHelper.ColumnText(r, "vehicle_plate");
                        if (maintMap.TryGetValue(plate.Trim(), out var parent))
                            list(parent).Add(map(r, plate));
                    }
                }
                catch (Exception ex)
                {
                    failedChildTables.Add(table);
                    AppLogger.Error($"[PostgreSQL Query] {table} failed", ex);
                }
            }

            LoadChildren("vehicle_maintenance", "maintenance_id", v => v.Maintenances, MapMaintenanceRow);
            LoadChildren("vehicle_services", "service_id", v => v.Services, MapServiceRow);
            LoadChildren("vehicle_road_taxes", "road_tax_id", v => v.RoadTaxes, MapRoadTaxRow);
            LoadChildren("vehicle_inspections", "inspection_id", v => v.Inspections, MapInspectionRow);
            LoadChildren("vehicle_permits", "permit_id", v => v.Permits, MapPermitRow);
            LoadChildren("vehicle_insurances", "insurance_id", v => v.Insurances, MapInsuranceRow);
            LoadChildren("vehicle_odometers", "odometer_id", v => v.OdometerLogs, MapOdometerRow);
            LoadChildren("vehicle_insurance_claims", "claim_id", v => v.InsuranceClaims, MapInsuranceClaimRow);

            // Summary of child records
            int totalInsuranceClaims = serverVehicles.Sum(v => v.InsuranceClaims.Count);
            int totalRoadTaxes = serverVehicles.Sum(v => v.RoadTaxes.Count);
            int totalInspections = serverVehicles.Sum(v => v.Inspections.Count);
            int totalPermits = serverVehicles.Sum(v => v.Permits.Count);
            int totalInsurances = serverVehicles.Sum(v => v.Insurances.Count);
            int totalOdometers = serverVehicles.Sum(v => v.OdometerLogs.Count);

            SKSB_App.Core.Diagnostics.AppLogger.Info(
                $"[Server Assembly Summary] Vehicles={serverVehicles.Count}, Maintenances={serverVehicles.Sum(v => v.Maintenances.Count)}, " +
                $"Services={serverVehicles.Sum(v => v.Services.Count)}, RoadTaxes={totalRoadTaxes}, Inspections={totalInspections}, Permits={totalPermits}, Insurances={totalInsurances}, InsuranceClaims={totalInsuranceClaims}, Odometers={totalOdometers}");

            // Only reached when the server answered (offline-cache rows must never become a baseline).
            CaptureVehicleBaselines(serverVehicles, failedChildTables);
            OdometerFilesCoordinator.RememberServerRows(serverVehicles);
            ComplianceFilesCoordinator.RememberServerRows(serverVehicles);
            VehicleClaimLink.CaptureLegacyCosts(serverVehicles);
            RefreshVehicleClaimCache();
            return serverVehicles;
        }

        // The server answered successfully but holds no vehicles: the (empty) result is an authoritative baseline.
        RefreshVehicleClaimCache();
        var empty = new List<VehicleRecord>();
        CaptureVehicleBaselines(empty, failedChildTables);
        OdometerFilesCoordinator.RememberServerRows(empty);
        ComplianceFilesCoordinator.RememberServerRows(empty);
        return empty;
    }

    // -------------------------------------------------------------------------
    // Row mapping (shared by the full load and conflict-baseline refresh so fingerprints always agree)
    // -------------------------------------------------------------------------
    private static string Txt(object row, string col) => ServerSyncHelper.ColumnText(row, col);
    private static DateOnly DateOr(object row, string col, DateOnly fallback) => ServerSyncHelper.DateOrDefault(ServerSyncHelper.Col(row, col), fallback);
    private static DateOnly? DateN(object row, string col) => ServerSyncHelper.DateN(row, col);
    private static decimal? DecN(object row, string col) => ServerSyncHelper.DecN(row, col);
    private static decimal Dec(object row, string col) => ServerSyncHelper.Dec(row, col);
    private static decimal? OdoN(object row, string col) => DecN(row, col) is decimal d ? Math.Round(d, 1) : null;
    private static long Lng(object row, string col) => ServerSyncHelper.Long(row, col);
    private static TEnum ParseEnum<TEnum>(object row, string col, TEnum fallback) where TEnum : struct, Enum =>
        ServerSyncHelper.ParseEnum(row, col, fallback);
    private static DateOnly Today => DateOnly.FromDateTime(DateTime.Today);

    private static VehicleRecord MapVehicleRow(object v) => ServerSyncHelper.ApplyReview(new VehicleRecord
    {
        VehiclePlate = Txt(v, "vehicle_plate"),
        VehicleStatus = ParseEnum(v, "status", VehicleStatus.Active),
        VehicleDetail = new VehicleDetail
        {
            VIN = Txt(v, "vin"),
            Type = ParseEnum(v, "vehicle_type", VehicleType.None),
            Brand = Txt(v, "brand"),
            Model = Txt(v, "model"),
            RoadTaxExpiry = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(v, "road_tax_expiry")),
            InspectionExpiry = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(v, "inspection_expiry")),
            CurrentOdometer = OdoN(v, "current_odometer"),
            BoughtDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(v, "bought_date")),
            SoldDate = ServerSyncHelper.ValidDate(ServerSyncHelper.Col(v, "sold_date")),
            BoughtPrice = DecN(v, "bought_price"),
            SoldPrice = DecN(v, "sold_price"),
            BoughtClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(v, "bought_claim_ids")),
            SoldClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(v, "sold_claim_ids")),
            SourceFileId = ServerSyncHelper.Col(v, "source_file_id") != null && Lng(v, "source_file_id") is > 0 and var sfid ? sfid : null,
            SourceFileName = Txt(v, "source_file_name")
        },
        Maintenances = new List<Maintenance>(),
        Services = new List<VehicleService>(),
        RoadTaxes = new List<RoadTax>(),
        Inspections = new List<Inspection>(),
        Permits = new List<VehiclePermit>(),
        Insurances = new List<VehicleInsurance>(),
        InsuranceClaims = new List<InsuranceClaim>(),
        OdometerLogs = new List<OdometerLog>(),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt(v)
    }, v);

    private static Maintenance MapMaintenanceRow(object m, string plate) => new()
    {
        MaintenanceID = Lng(m, "maintenance_id"),
        VehiclePlate = plate,
        ProjectCode = Txt(m, "project_code"),
        ServiceType = ParseEnum(m, "service_type", ServiceType.None),
        DateIn = DateOr(m, "date_in", Today),
        EstimatedReturn = DateOr(m, "estimated_return", Today),
        DateCompleted = DateN(m, "date_completed"),
        OdometerIn = OdoN(m, "odometer_in") ?? 0m,
        OdometerOut = OdoN(m, "odometer_out") ?? 0m,
        RepairCost = DecN(m, "repair_cost"),
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(m, "claim_ids")),
        WorkshopName = Txt(m, "workshop_name"),
        WorkshopAddress = Txt(m, "workshop_address"),
        MaintenanceStatus = ParseEnum(m, "status", MaintenanceStatus.In_Progress),
        Remarks = Txt(m, "remarks"),
        TyreCost = DecN(m, "tyre_cost"),
        BrakeCost = DecN(m, "brake_cost"),
        ClutchCost = DecN(m, "clutch_cost"),
        FuelPumpCost = DecN(m, "fuel_pump_cost"),
        AircondCost = DecN(m, "aircond_cost"),
        WiringCost = DecN(m, "wiring_cost"),
        BatteryCost = DecN(m, "battery_cost"),
        TowingCost = DecN(m, "towing_cost"),
        CushionCost = DecN(m, "cushion_cost"),
        PartsCost = DecN(m, "parts_cost"),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt(m)
    };

    private static VehicleService MapServiceRow(object s, string plate) => new()
    {
        ServiceID = Lng(s, "service_id"),
        VehiclePlate = plate,
        ProjectCode = Txt(s, "project_code"),
        ServiceCategory = ParseEnum(s, "service_category", ServiceCategory.General_Service),
        ServiceDate = DateOr(s, "service_date", Today),
        OdometerAtService = OdoN(s, "odometer_at_service"),
        NextServiceOdometer = OdoN(s, "next_service_odometer"),
        NextServiceDate = DateN(s, "next_service_date"),
        WorkshopName = Txt(s, "workshop_name"),
        WorkshopAddress = Txt(s, "workshop_address"),
        Status = ParseEnum(s, "status", VehicleServiceStatus.Completed),
        Cost = DecN(s, "cost"),
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(s, "claim_ids")),
        Remarks = Txt(s, "remarks"),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt(s)
    };

    private static RoadTax MapRoadTaxRow(object r, string plate) => ServerSyncHelper.ApplyReview(new RoadTax
    {
        RoadTaxID = Lng(r, "road_tax_id"),
        VehiclePlate = plate,
        ProjectCode = Txt(r, "project_code"),
        RenewDate = DateOr(r, "renew_date", Today),
        ExpiryDate = DateOr(r, "expiry_date", Today.AddYears(1)),
        Amount = DecN(r, "amount"),
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(r, "claim_ids")),
        Status = ParseEnum(r, "status", default(RoadTaxStatus)),
        Remarks = Txt(r, "remarks"),
        SourceFileId = ServerSyncHelper.Col(r, "source_file_id") != null && Lng(r, "source_file_id") is > 0 and var sfid ? sfid : null,
        SourceFileName = Txt(r, "source_file_name"),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt(r)
    }, r);

    private static Inspection MapInspectionRow(object i, string plate) => ServerSyncHelper.ApplyReview(new Inspection
    {
        InspectionID = Lng(i, "inspection_id"),
        VehiclePlate = plate,
        ProjectCode = Txt(i, "project_code"),
        ScheduleDateIn = DateOr(i, "schedule_date_in", Today),
        DateOut = DateOr(i, "date_out", Today),
        ExpiryDate = DateOr(i, "expiry_date", Today.AddMonths(6)),
        Amount = DecN(i, "amount"),
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(i, "claim_ids")),
        Status = ParseEnum(i, "status", default(InspectionStatus)),
        Address = Txt(i, "address"),
        Remarks = Txt(i, "remarks"),
        SourceFileId = ServerSyncHelper.Col(i, "source_file_id") != null && Lng(i, "source_file_id") is > 0 and var sfid ? sfid : null,
        SourceFileName = Txt(i, "source_file_name"),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt(i)
    }, i);

    private static VehiclePermit MapPermitRow(object p, string plate) => ServerSyncHelper.ApplyReview(new VehiclePermit
    {
        PermitID = Lng(p, "permit_id"),
        VehiclePlate = plate,
        ProjectCode = Txt(p, "project_code"),
        PermitType = ParseEnum(p, "permit_type", VehiclePermitType.APAD_Carrier_A),
        RenewDate = DateOr(p, "renew_date", Today),
        ExpiryDate = DateOr(p, "expiry_date", Today.AddYears(1)),
        Amount = DecN(p, "amount"),
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(p, "claim_ids")),
        Status = ParseEnum(p, "status", default(VehiclePermitStatus)),
        Remarks = Txt(p, "remarks"),
        SourceFileId = ServerSyncHelper.Col(p, "source_file_id") != null && Lng(p, "source_file_id") is > 0 and var sfid ? sfid : null,
        SourceFileName = Txt(p, "source_file_name"),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt(p)
    }, p);

    private static VehicleInsurance MapInsuranceRow(object ins, string plate) => ServerSyncHelper.ApplyReview(new VehicleInsurance
    {
        InsuranceID = Lng(ins, "insurance_id"),
        VehiclePlate = plate,
        ProjectCode = Txt(ins, "project_code"),
        InsuranceCompany = Txt(ins, "insurance_company"),
        InsuranceType = ParseEnum(ins, "insurance_type", default(InsuranceType)),
        RenewDate = DateOr(ins, "renew_date", Today),
        ExpiryDate = DateOr(ins, "expiry_date", Today.AddYears(1)),
        Amount = DecN(ins, "amount"),
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(ins, "claim_ids")),
        Status = ParseEnum(ins, "status", default(InsuranceStatus)),
        Remarks = Txt(ins, "remarks"),
        InsuranceNumber = Txt(ins, "insurance_number"),
        SourceFileId = ServerSyncHelper.Col(ins, "source_file_id") != null && Lng(ins, "source_file_id") is > 0 and var sfid ? sfid : null,
        SourceFileName = Txt(ins, "source_file_name"),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt(ins)
    }, ins);

    private static OdometerLog MapOdometerRow(object o, string plate)
    {
        // staff_id, with the legacy driven_by column as fallback
        long staffId = ServerSyncHelper.Col(o, "staff_id") != null ? Lng(o, "staff_id") : Lng(o, "driven_by");
        return ServerSyncHelper.ApplyReview(new OdometerLog
        {
            OdometerID = Lng(o, "odometer_id"),
            Date = DateOr(o, "date", Today),
            VehiclePlate = plate,
            StaffID = staffId,
            Project = Txt(o, "project"),
            OdometerBefore = OdoN(o, "odometer_before"),
            CurrentOdometer = OdoN(o, "current_odometer") ?? 0m,
            FuelCardNumber = Txt(o, "fuel_card_number"),
            FuelCompany = Txt(o, "fuel_company"),
            StationName = Txt(o, "station_name"),
            ReceiptNumber = Txt(o, "receipt_number"),
            Time = Txt(o, "time"),
            FuelType = Txt(o, "fuel_type"),
            PriceAtFueling = Dec(o, "price_at_fueling"),
            FuelAmount = Dec(o, "fuel_amount"),
            Amount = Dec(o, "amount"),
            Remarks = Txt(o, "remarks"),
            SourceFileId = ServerSyncHelper.Col(o, "source_file_id") != null && Lng(o, "source_file_id") is > 0 and var sfid ? sfid : null,
            SourceFileName = Txt(o, "source_file_name"),
            ServerUpdatedAt = RowDelta.ReadUpdatedAt(o)
        }, o);
    }

    /// <summary>Links an uploaded source file to a saved odometer row and re-baselines it. False when the row no longer exists.</summary>
    internal static bool AttachSourceFileToSavedOdometer(long odometerId, long fileId, string fileName)
    {
        var raw = ServerDispatcher.UpdateOdometerSourceFile(odometerId, fileId, fileName);
        if (raw == null) return false;
        var mapped = MapOdometerRow(raw, ServerSyncHelper.ColumnText(raw, "vehicle_plate"));
        OdometerFilesCoordinator.RememberSingleRow(mapped.OdometerID, mapped.SourceFileId, mapped.SourceFileName);
        OdometerBaseline.UpsertEntry(mapped.OdometerID, OdometerFingerprint(mapped), mapped.ServerUpdatedAt, OdometerCoreFingerprint(mapped));
        return true;
    }

    /// <summary>Links an uploaded VOC / Geran to a saved vehicle_master row and re-baselines it. False when the vehicle no longer exists.</summary>
    internal static bool AttachSourceFileToSavedVehicle(string vehiclePlate, long fileId, string fileName)
    {
        var raw = ServerDispatcher.UpdateVehicleMasterSourceFile(vehiclePlate, fileId, fileName);
        if (raw == null) return false;
        var mapped = MapVehicleRow(raw);
        ComplianceFilesCoordinator.RememberMasterRow(mapped.VehiclePlate, mapped.VehicleDetail.SourceFileId, mapped.VehicleDetail.SourceFileName);
        VehicleBaseline.UpsertEntry(RowDelta.NormUpperKey(mapped.VehiclePlate), VehicleFingerprint(mapped), mapped.ServerUpdatedAt);
        return true;
    }

    /// <summary>Links an uploaded source file to a saved compliance row and re-baselines it. False when the row no longer exists.</summary>
    internal static bool AttachSourceFileToSavedCompliance(string dbTable, long rowId, long fileId, string fileName)
    {
        var raw = ServerDispatcher.UpdateVehicleComplianceSourceFile(dbTable, rowId, fileId, fileName);
        if (raw == null) return false;
        string plate = ServerSyncHelper.ColumnText(raw, "vehicle_plate");
        long? sfId; string sfName;
        switch (dbTable)
        {
            case "vehicle_road_taxes":
                var rt = MapRoadTaxRow(raw, plate); sfId = rt.SourceFileId; sfName = rt.SourceFileName;
                RoadTaxBaseline.UpsertEntry(rt.RoadTaxID, RoadTaxFingerprint(rt), rt.ServerUpdatedAt, RoadTaxCoreFingerprint(rt)); break;
            case "vehicle_inspections":
                var ins = MapInspectionRow(raw, plate); sfId = ins.SourceFileId; sfName = ins.SourceFileName;
                InspectionBaseline.UpsertEntry(ins.InspectionID, InspectionFingerprint(ins), ins.ServerUpdatedAt, InspectionCoreFingerprint(ins)); break;
            case "vehicle_permits":
                var pm = MapPermitRow(raw, plate); sfId = pm.SourceFileId; sfName = pm.SourceFileName;
                PermitBaseline.UpsertEntry(pm.PermitID, PermitFingerprint(pm), pm.ServerUpdatedAt, PermitCoreFingerprint(pm)); break;
            case "vehicle_insurances":
                var iu = MapInsuranceRow(raw, plate); sfId = iu.SourceFileId; sfName = iu.SourceFileName;
                InsuranceBaseline.UpsertEntry(iu.InsuranceID, InsuranceFingerprint(iu), iu.ServerUpdatedAt, InsuranceCoreFingerprint(iu)); break;
            default: return false;
        }
        ComplianceFilesCoordinator.RememberSingleRow(dbTable, rowId, sfId, sfName);
        return true;
    }

    private static InsuranceClaim MapInsuranceClaimRow(object c, string plate) => new()
    {
        ClaimID = Lng(c, "claim_id"),
        ClaimDate = DateOr(c, "claim_date", Today),
        SettlementDate = DateN(c, "settlement_date"),
        VehiclePlate = plate,
        ProjectCode = Txt(c, "project_code"),
        VehicleType = ParseEnum(c, "vehicle_type", VehicleType.None),
        StaffID = Lng(c, "staff_id"),
        MaintenanceID = Lng(c, "maintenance_id"),
        WorkshopName = Txt(c, "workshop_name"),
        Status = ParseEnum(c, "status", default(InsuranceClaimStatus)),
        ClaimAmount = DecN(c, "claim_amount"),
        ClaimIds = ClaimIdLinkHelper.NormalizeIds(Txt(c, "claim_ids")),
        Remarks = Txt(c, "remarks"),
        ServerUpdatedAt = RowDelta.ReadUpdatedAt(c)
    };

    // =========================================================================
    // VEHICLE SUMMARY (READ-ONLY BUILD & SCHEDULE FETCH)
    // =========================================================================
    private static DateOnly ToDateOnly(object? v) => v switch
    {
        DateOnly d => d,
        DateTime dt => DateOnly.FromDateTime(dt),
        _ => default
    };

    private static string JoinDistinct(IEnumerable<string> items) =>
        string.Join(", ", items.Where(i => !string.IsNullOrWhiteSpace(i)).Select(i => i.Trim()).Distinct(StringComparer.OrdinalIgnoreCase));

    private static List<string> ReadStringList(object? value)
    {
        var list = new List<string>();
        if (value is null || value is string || value is DBNull) return list;
        if (value is System.Collections.IEnumerable en)
            foreach (var o in en)
                if (o is string s && !string.IsNullOrWhiteSpace(s)) list.Add(s.Trim());
        return list;
    }

    /// <summary>Schedule Manager slots for the plate keyed by date, plus the plate's dedicated drivers (worker_preferences).</summary>
    private static (Dictionary<DateOnly, List<(string ProjectId, List<string> Workers)>> Slots, HashSet<long> DedicatedStaffIds, HashSet<string> DedicatedNames)
        FetchScheduleForPlate(string plateUpper)
    {
        var slots = new Dictionary<DateOnly, List<(string ProjectId, List<string> Workers)>>();
        var ids = new HashSet<long>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void AddSlot(DateOnly d, string project, List<string> workers)
        {
            if (d.Year <= 1900) return;
            if (!slots.TryGetValue(d, out var list)) slots[d] = list = new List<(string ProjectId, List<string> Workers)>();
            list.Add(((project ?? string.Empty).Trim(), workers));
        }

        if (ServerEnvironment.IsOnline)
        {
            try
            {
                var db = new PostgreSqlService();
                var rows = db.Query<dynamic>(
                    "SELECT schedule_date, COALESCE(project_id, '') AS project_id, workers FROM daily_project_schedules WHERE EXISTS (SELECT 1 FROM unnest(vehicles) v WHERE upper(trim(v)) = @PlateUpper) ORDER BY schedule_date ASC, shift ASC, slot_index ASC;",
                    new { PlateUpper = plateUpper });
                foreach (var r in rows) AddSlot(ToDateOnly((object?)r.schedule_date), (string)(r.project_id ?? string.Empty), ReadStringList((object?)r.workers));

                var prefs = db.Query<dynamic>(
                    "SELECT wp.staff_id, COALESCE(sm.short_name, '') AS short_name, COALESCE(sm.staff_name, '') AS staff_name FROM worker_preferences wp LEFT JOIN staff_master sm ON sm.staff_id = wp.staff_id WHERE upper(trim(COALESCE(wp.dedicated_vehicle_plate, ''))) = @PlateUpper;",
                    new { PlateUpper = plateUpper });
                foreach (var r in prefs)
                {
                    ids.Add(Convert.ToInt64((object?)r.staff_id ?? 0L));
                    string sn = StaffLookupHelper.NormalizeName((string?)(r.short_name ?? string.Empty));
                    string fn = StaffLookupHelper.NormalizeName((string?)(r.staff_name ?? string.Empty));
                    if (sn.Length > 0) names.Add(sn);
                    if (fn.Length > 0) names.Add(fn);
                }
                return (slots, ids, names);
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[VehicleManager] Vehicle summary schedule query failed: {ex.Message}");
                if (!ServerEnvironment.IsOffline) return (slots, ids, names);
                slots.Clear(); ids.Clear(); names.Clear();
            }
        }

        try
        {
            var snap = OfflineSnapshot.Load<ScheduleRecord>();
            if (snap == null) return (slots, ids, names);
            foreach (var p in snap.Projects)
                if ((p.Vehicles ?? new List<string>()).Any(v => string.Equals(v?.Trim(), plateUpper, StringComparison.OrdinalIgnoreCase)))
                    AddSlot(snap.DailyScheduleDate, p.ProjectID, (p.Workers ?? new List<string>()).Where(w => !string.IsNullOrWhiteSpace(w)).Select(w => w.Trim()).ToList());
            foreach (var pref in snap.Preferences ?? new List<WorkerPreference>())
            {
                if (!string.Equals((pref.DedicatedVehiclePlate ?? string.Empty).Trim(), plateUpper, StringComparison.OrdinalIgnoreCase)) continue;
                if (pref.StaffID > 0) ids.Add(pref.StaffID);
                string n = StaffLookupHelper.NormalizeName(pref.StaffName);
                if (n.Length > 0) names.Add(n);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[VehicleManager] Vehicle summary offline schedule load failed: {ex.Message}");
        }
        return (slots, ids, names);
    }

    internal static VehicleStatus GetVehicleStatusOn(VehicleRecord vehicle, DateOnly date)
    {
        DateOnly today = DateOnly.FromDateTime(DateTime.Today);

        if (vehicle.VehicleDetail.SoldDate.HasValue && date >= vehicle.VehicleDetail.SoldDate.Value)
            return VehicleStatus.Decommissioned;

        if (vehicle.Maintenances.Any(m => m.MaintenanceStatus != MaintenanceStatus.Cancelled && m.DateIn <= date
            && (m.DateCompleted.HasValue
                ? date <= m.DateCompleted.Value
                : m.MaintenanceStatus == MaintenanceStatus.In_Progress && date <= today)))
            return VehicleStatus.In_Shop;

        static bool Lapsed(IEnumerable<(DateOnly Start, DateOnly Expiry)> items, DateOnly on)
        {
            var started = items.Where(i => i.Start <= on).ToList();
            return started.Count > 0 && started.Max(i => i.Expiry) < on;
        }

        if (Lapsed(vehicle.Insurances.Select(i => (i.RenewDate, i.ExpiryDate)), date)
            || Lapsed(vehicle.Permits.Select(p => (p.RenewDate, p.ExpiryDate)), date)
            || Lapsed(vehicle.RoadTaxes.Select(r => (r.RenewDate, r.ExpiryDate)), date)
            || Lapsed(vehicle.Inspections.Select(i => (i.ScheduleDateIn, i.ExpiryDate)), date))
            return VehicleStatus.Expired;

        if (vehicle.VehicleStatus == VehicleStatus.Pending_Document && date >= today)
            return VehicleStatus.Pending_Document;

        if (vehicle.VehicleStatus == VehicleStatus.Suspended && date >= today)
            return VehicleStatus.Suspended;

        // Service due (lowest priority): latest non-cancelled service per category as of 'date'.
        var latestServices = (vehicle.Services ?? new List<VehicleService>())
            .Where(s => s.Status != VehicleServiceStatus.Cancelled && s.ServiceDate <= date)
            .GroupBy(s => s.ServiceCategory)
            .Select(g => g.OrderByDescending(s => s.ServiceDate).ThenByDescending(s => s.ServiceID).First())
            .ToList();

        if (latestServices.Any(s => s.NextServiceDate.HasValue && s.NextServiceDate.Value.Year > 1900 && s.NextServiceDate.Value < date))
            return VehicleStatus.Service_Needed;

        if (date >= today)
        {
            decimal curOdo = vehicle.VehicleDetail.CurrentOdometer ?? 0m;
            if (latestServices.Any(s => s.NextServiceOdometer.HasValue && s.NextServiceOdometer.Value > 0m && curOdo >= s.NextServiceOdometer.Value)
                || vehicle.VehicleStatus == VehicleStatus.Service_Needed)
                return VehicleStatus.Service_Needed;
        }

        return VehicleStatus.Active;
    }

    private static decimal? SumOrNull(IEnumerable<decimal?> values)
    {
        var list = values.Where(v => v.HasValue).Select(v => v!.Value).ToList();
        return list.Count == 0 ? null : list.Sum();
    }

    internal static List<VehicleSummaryRow> BuildVehicleSummaryRows(VehicleRecord vehicle)
    {
        var rows = new List<VehicleSummaryRow>();
        string plateUpper = (vehicle.VehiclePlate ?? string.Empty).Trim().ToUpperInvariant();
        if (plateUpper.Length == 0) return rows;

        var (scheduled, dedicatedIds, dedicatedNames) = FetchScheduleForPlate(plateUpper);

        var staffExactMap = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        try
        {
            var staffList = StaffLookupHelper.LoadCachedStaff() ?? new List<StaffRecord>();
            staffExactMap = StaffLookupHelper.BuildExactNameMap(staffList);
            foreach (var s in staffList.Where(s => dedicatedIds.Contains(s.StaffID)))
            {
                string sn = StaffLookupHelper.NormalizeName(s.StaffDetails?.StaffShortName);
                string fn = StaffLookupHelper.NormalizeName(s.StaffDetails?.StaffName);
                if (sn.Length > 0) dedicatedNames.Add(sn);
                if (fn.Length > 0) dedicatedNames.Add(fn);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[VehicleManager] Vehicle summary staff lookup failed: {ex.Message}");
        }

        bool IsDedicated(string worker)
        {
            string n = StaffLookupHelper.NormalizeName(worker);
            if (n.Length == 0) return false;
            return dedicatedNames.Contains(n) || (staffExactMap.TryGetValue(n, out var id) && dedicatedIds.Contains(id));
        }

        // Claim-sourced costs: resolve linked rows, then bucket the plate's unlinked "Out" claims per Receipt Date.
        var linkClaims = VehicleClaimLink.EnsureCacheLoaded();
        VehicleClaimLink.ResolveAllVehicleCosts(new List<VehicleRecord> { vehicle }, linkClaims);
        var unlinkedByDate = VehicleClaimLink.ComputeUnlinkedByDate(vehicle.VehiclePlate ?? string.Empty,
            VehicleClaimLink.LinkedIdsWithGlobal(vehicle), linkClaims);

        var dates = new HashSet<DateOnly>();
        dates.UnionWith(unlinkedByDate.Keys);
        dates.UnionWith(vehicle.OdometerLogs.Select(o => o.Date));
        dates.UnionWith(vehicle.Maintenances.Select(m => m.DateIn));
        dates.UnionWith(vehicle.Services.Select(s => s.ServiceDate));
        dates.UnionWith(vehicle.Insurances.Select(i => i.RenewDate));
        dates.UnionWith(vehicle.Permits.Select(p => p.RenewDate));
        dates.UnionWith(vehicle.RoadTaxes.Select(r => r.RenewDate));
        dates.UnionWith(vehicle.Inspections.Select(i => i.ScheduleDateIn));
        dates.UnionWith(vehicle.InsuranceClaims.Select(c => c.ClaimDate));
        dates.UnionWith(scheduled.Keys);

        foreach (var date in dates.Where(d => d.Year > 1900).OrderByDescending(d => d))
        {
            var odos = vehicle.OdometerLogs.Where(o => o.Date == date).ToList();
            var claims = vehicle.InsuranceClaims.Where(c => c.ClaimDate == date).ToList();

            var drivers = new List<string>();
            var projects = new List<string>();
            if (scheduled.TryGetValue(date, out var slotList))
            {
                foreach (var (projectId, workers) in slotList)
                {
                    projects.Add(projectId);
                    var matched = workers.Where(IsDedicated).ToList();
                    drivers.AddRange(matched.Count > 0 ? matched : workers);
                }
            }

            var deltas = new List<decimal>();
            foreach (var o in odos)
            {
                if (o.OdometerDifference.HasValue) deltas.Add(o.OdometerDifference.Value);
                else if (o.OdometerBefore.HasValue && o.OdometerBefore.Value > 0m)
                    deltas.Add(o.CurrentOdometer > o.OdometerBefore.Value ? o.CurrentOdometer - o.OdometerBefore.Value : 0m);
            }

            decimal? fuel = odos.Count > 0 ? odos.Sum(o => o.Amount) : null;
            decimal? service = SumOrNull(vehicle.Services.Where(s => s.ServiceDate == date && s.Status != VehicleServiceStatus.Cancelled).Select(s => s.Cost));
            decimal? maint = SumOrNull(vehicle.Maintenances.Where(m => m.DateIn == date).Select(m => m.RepairCost));
            decimal? ins = SumOrNull(vehicle.Insurances.Where(i => i.RenewDate == date).Select(i => i.Amount));
            decimal? permit = SumOrNull(vehicle.Permits.Where(p => p.RenewDate == date).Select(p => p.Amount));
            decimal? roadInspect = SumOrNull(vehicle.RoadTaxes.Where(r => r.RenewDate == date).Select(r => r.Amount)
                .Concat(vehicle.Inspections.Where(i => i.ScheduleDateIn == date).Select(i => i.Amount)));
            decimal? claim = SumOrNull(claims.Select(c => c.ClaimAmount));
            decimal? otherClaim = null;

            if (unlinkedByDate.TryGetValue(date, out var unlinked))
            {
                if (unlinked.Maintenance != 0m) maint = (maint ?? 0m) + unlinked.Maintenance;
                if (unlinked.RoadTaxAndInspection != 0m) roadInspect = (roadInspect ?? 0m) + unlinked.RoadTaxAndInspection;
                if (unlinked.OtherClaim != 0m) otherClaim = unlinked.OtherClaim;
            }

            decimal? total = null;
            if (fuel.HasValue || service.HasValue || maint.HasValue || ins.HasValue || permit.HasValue || roadInspect.HasValue || otherClaim.HasValue || claim.HasValue)
                total = (fuel ?? 0m) + (service ?? 0m) + (maint ?? 0m) + (ins ?? 0m) + (permit ?? 0m) + (roadInspect ?? 0m) + (otherClaim ?? 0m)
                        - ((claim ?? 0m) > 0m ? claim!.Value : 0m);

            rows.Add(new VehicleSummaryRow
            {
                Date = date,
                Status = GetVehicleStatusOn(vehicle, date),
                DrivenBy = JoinDistinct(drivers),
                UsedAt = JoinDistinct(projects),
                OdometerUsed = deltas.Count > 0 ? Math.Round(deltas.Sum(), 1) : null,
                FuelCost = fuel,
                ServiceCost = service,
                MaintenanceCost = maint,
                InsuranceCost = ins,
                PermitCost = permit,
                RoadTaxAndInspectionCost = roadInspect,
                InsuranceClaimAmount = claim,
                OtherClaimCost = otherClaim,
                TotalCost = total
            });
        }
        return rows;
    }

    private const string Module = "VehicleManager";

    // Auxiliary directories. Baselines are captured inside the server fetcher, i.e. only when PostgreSQL answered
    // (never from the offline cache that FetchAuthoritativeList falls back to).
    private const string SqlSelectWorkshops = @"
        SELECT
            workshop_id AS WorkshopID,
            workshop_name AS WorkshopName,
            workshop_address AS WorkshopAddress,
            workshop_owner AS WorkshopOwner,
            primary_contact AS PrimaryContact,
            secondary_contact AS SecondaryContact,
            updated_at AS ServerUpdatedAt
        FROM vehicle_workshops";

    private const string SqlSelectInsuranceCompanies = @"
        SELECT
            insurance_company AS InsuranceCompany,
            company_contact_number AS CompanyContactNumber,
            company_address AS CompanyAddress,
            insurance_agent AS InsuranceAgent,
            agent_contact_number AS AgentContactNumber,
            updated_at AS ServerUpdatedAt
        FROM vehicle_insurance_companies";

    private const string SqlSelectFuelCards = @"
        SELECT
            fuel_card_number AS FuelCardNumber,
            fuel_company_name AS FuelCompanyName,
            card_owner_id AS CardOwnerID,
            card_owner_name AS CardOwnerName,
            vehicle_plate AS VehiclePlate,
            password AS Password,
            updated_at AS ServerUpdatedAt
        FROM vehicle_fuel_cards";

    internal static List<Workshop> FetchWorkshops() =>
        ServerSyncHelper.FetchAuthoritativeList(Module, "WorkshopsTable", db =>
        {
            var list = db.Query<Workshop>(SqlSelectWorkshops + " ORDER BY workshop_id;").ToList();
            WorkshopBaseline.Capture(list, w => w.WorkshopID, WorkshopFingerprint, w => w.ServerUpdatedAt);
            return list;
        });

    internal static List<InsuranceCompanyRecord> FetchInsuranceCompanies() =>
        ServerSyncHelper.FetchAuthoritativeList(Module, "InsuranceCompaniesTable", db =>
        {
            var list = db.Query<InsuranceCompanyRecord>(SqlSelectInsuranceCompanies + " ORDER BY insurance_company;").ToList();
            InsuranceCompanyBaseline.Capture(list, c => RowDelta.Norm(c.InsuranceCompany), InsuranceCompanyFingerprint, c => c.ServerUpdatedAt);
            return list;
        });

    internal static List<FuelCardRecord> FetchFuelCards() =>
        ServerSyncHelper.FetchAuthoritativeList(Module, "FuelCardsTable", db =>
        {
            var list = db.Query<FuelCardRecord>(SqlSelectFuelCards + " ORDER BY fuel_card_number;").ToList();
            FuelCardBaseline.Capture(list, c => RowDelta.Norm(c.FuelCardNumber), FuelCardFingerprint, c => c.ServerUpdatedAt);
            return list;
        });

    internal static List<string> FetchFuelCompanies() =>
        ServerSyncHelper.FetchAuthoritativeList<FuelCompanyNameRecord>(Module, "FuelCompanyNamesTable", db =>
                db.Query<FuelCompanyNameRecord>("SELECT fuel_company_name AS FuelCompanyName FROM lookup_fuel_companies ORDER BY fuel_company_name;").ToList())
            .Select(c => c.FuelCompanyName)
            .Where(n => !string.IsNullOrWhiteSpace(n))
            .Distinct()
            .ToList();
}
