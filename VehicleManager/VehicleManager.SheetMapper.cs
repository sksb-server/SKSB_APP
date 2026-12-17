namespace SKSB_App.VehicleManager;

using ExcelDna.Integration;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;

internal static partial class SheetMapper
{
    public const string MasterSheetName = "All Vehicles";
    public const string MasterTableName = "AllVehiclesTable";

    internal static readonly string[] AllVehicleAliases = { "All Vehicles", "AllVehicles", "Vehicle_Master", "Vehicles" };
    internal static readonly string[] MaintenanceAliases = { "Maintenances", "Maintenance", "Vehicle_Maintenance" };
    internal static readonly string[] ServiceAliases = { "Services", "Service", "Vehicle_Services" };
    internal static readonly string[] WorkshopAliases = { "Workshops", "Workshop" };
    internal static readonly string[] RoadTaxAliases = { "Road Taxes", "RoadTaxes", "Road Tax" };
    internal static readonly string[] InspectionAliases = { "Inspections", "Inspection" };
    internal static readonly string[] PermitAliases = { "Permits", "Permit" };
    internal static readonly string[] InsuranceAliases = { "Insurances", "Insurance" };
    internal static readonly string[] InsuranceClaimAliases = { "Insurance Claims", "InsuranceClaims", "Insurance Claim", "Claims" };
    internal static readonly string[] OdometerAliases = { "Odometers", "Odometer", "Fuel Logs", "Fuel" };

    // =========================================================================
    // 1. DECLARATIVE WORKBOOK MAPPING (MASTER + CHILD TABLES)
    // =========================================================================
    private static readonly WorkbookMapping<VehicleRecord, string> Mapping = new()
    {
        MasterSheetAliases = AllVehicleAliases,
        MasterSheetName = MasterSheetName,
        MasterTableName = MasterTableName,
        EntityLabel = "vehicle",
        MasterKeyLabel = "Vehicle Plate",
        MasterKeySelector = v => v.VehiclePlate,
        KeyComparer = StringComparer.OrdinalIgnoreCase,
        IsValidKey = plate => !string.IsNullOrWhiteSpace(plate),

        Children = new List<IChildTableBinding<VehicleRecord, string>>
        {
            // Date-based child tables are populated newest-date-on-top (not grouped by master plate order).
            Child<Maintenance>(MaintenanceAliases, "Maintenances", "MaintenancesTable", v => v.Maintenances, m => m.VehiclePlate, (m, plate) => m.VehiclePlate = plate,
                list => list.OrderByDescending(m => m.DateIn).ThenByDescending(m => m.MaintenanceID).ToList()),
            Child<VehicleService>(ServiceAliases, "Services", "ServicesTable", v => v.Services, s => s.VehiclePlate, (s, plate) => s.VehiclePlate = plate,
                list => list.OrderByDescending(s => s.ServiceDate).ThenByDescending(s => s.ServiceID).ToList()),
            Child<RoadTax>(RoadTaxAliases, "Road Taxes", "RoadTaxesTable", v => v.RoadTaxes, r => r.VehiclePlate, (r, plate) => r.VehiclePlate = plate,
                list => list.OrderByDescending(r => r.RenewDate).ThenByDescending(r => r.RoadTaxID).ToList()),
            Child<Inspection>(InspectionAliases, "Inspections", "InspectionsTable", v => v.Inspections, i => i.VehiclePlate, (i, plate) => i.VehiclePlate = plate,
                list => list.OrderByDescending(i => i.ScheduleDateIn).ThenByDescending(i => i.InspectionID).ToList()),
            Child<VehiclePermit>(PermitAliases, "Permits", "PermitsTable", v => v.Permits, p => p.VehiclePlate, (p, plate) => p.VehiclePlate = plate,
                list => list.OrderByDescending(p => p.RenewDate).ThenByDescending(p => p.PermitID).ToList()),
            Child<VehicleInsurance>(InsuranceAliases, "Insurances", "InsurancesTable", v => v.Insurances, i => i.VehiclePlate, (i, plate) => i.VehiclePlate = plate,
                list => list.OrderByDescending(i => i.RenewDate).ThenByDescending(i => i.InsuranceID).ToList()),
            new ChildTableBinding<VehicleRecord, InsuranceClaim, string>
            {
                SheetAliases = InsuranceClaimAliases,
                DefaultSheetName = "Insurance Claims",
                TableName = "InsuranceClaimsTable",
                ForeignKeySelector = c => c.VehiclePlate,
                ParentCollectionSelector = v => v.InsuranceClaims,
                BackfillFromParent = (v, c) =>
                {
                    if (string.IsNullOrWhiteSpace(c.VehiclePlate)) c.VehiclePlate = v.VehiclePlate;
                },
                ChildPrimaryKeySelector = c => c.ClaimID,
                ChildPrimaryKeyLabel = "Claim ID",
                ValidateForeignKeyExists = true,
                OrderChildRecords = list => list.OrderByDescending(c => c.ClaimDate).ThenByDescending(c => c.ClaimID).ToList()
            },
            Child<OdometerLog>(OdometerAliases, "Odometers", "OdometersTable", v => v.OdometerLogs, o => o.VehiclePlate, (o, plate) => o.VehiclePlate = plate,
                list => list.OrderByDescending(o => o.Date).ThenByDescending(o => o.Time ?? string.Empty).ThenByDescending(o => o.OdometerID).ToList())
        },

        // Fuel companies still referenced by a fuel card are restored onto the sheet before rule validation runs.
        PreValidationHook = (wb, masters, errors, warnings) =>
        {
            var (auxErrors, auxWarnings) = RestoreReferencedAuxiliaryRows((object)wb);
            errors.AddRange(auxErrors);
            warnings.AddRange(auxWarnings);
        },

        OnPopulateAuxiliaryTables = (wb, masters) =>
        {
            PopulateAuxiliaryTables((object)wb);
            InitializeVehicleSummaryContext((object)wb, masters);
            try
            {
                dynamic? wsOdo = SheetMapperHelper.ResolveSheetSafely((object)wb, OdometerAliases, "Odometers");
                if (wsOdo != null) OdometerFilesCoordinator.StyleSourceFileColumn(wsOdo, "OdometersTable");
            }
            catch (Exception ex) { SKSB_App.Core.Diagnostics.AppLogger.Warn($"[OdometerFiles] Source File styling skipped: {ex.Message}"); }

            try
            {
                dynamic? wsMaster = SheetMapperHelper.ResolveSheetSafely((object)wb, AllVehicleAliases, MasterSheetName);
                if (wsMaster != null) ComplianceFilesCoordinator.StyleSourceFileColumn(wsMaster, MasterTableName);
            }
            catch (Exception ex) { SKSB_App.Core.Diagnostics.AppLogger.Warn($"[ComplianceFiles] {MasterTableName} Source File styling skipped: {ex.Message}"); }

            foreach (var info in ComplianceFilesCoordinator.Tables)
            {
                try
                {
                    var aliases = AliasesForTable(info.ExcelTable);
                    dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, aliases, aliases[0]);
                    if (ws != null) ComplianceFilesCoordinator.StyleSourceFileColumn(ws, info.ExcelTable);
                }
                catch (Exception ex) { SKSB_App.Core.Diagnostics.AppLogger.Warn($"[ComplianceFiles] {info.ExcelTable} Source File styling skipped: {ex.Message}"); }
            }
        },

        ApplyMasterCalculations = ApplyVehicleCalculations,

        RecalculateAfterPopulate = true,

        // Claims heal after Maintenances / Workshops (Maintenance ID -> Workshop sync) and Insurances.
        HealTableOrder = new[]
        {
            "AllVehiclesTable",
            "WorkshopsTable",
            "InsuranceCompaniesTable",
            "FuelCardsTable",
            "MaintenancesTable",
            "ServicesTable",
            "RoadTaxesTable",
            "InspectionsTable",
            "PermitsTable",
            "InsurancesTable",
            "InsuranceClaimsTable",
            "OdometersTable",
            // Re-heal parents so cross-table rollups see fully synced child tables.
            "WorkshopsTable",
            "InsuranceCompaniesTable",
            "AllVehiclesTable"
        },

        AuditTitle = "Vehicle Manager Populate Audit",
        MasterLabel = "Vehicle Profiles",
        InspectTables = new[]
        {
            "AllVehiclesTable", "MaintenancesTable", "ServicesTable", "WorkshopsTable", "RoadTaxesTable",
            "InspectionsTable", "PermitsTable", "InsurancesTable", "InsuranceCompaniesTable",
            "InsuranceClaimsTable", "OdometersTable", "FuelCardsTable", "FuelCompanyNamesTable"
        }
    };

    /// <summary>Builds a plate-keyed child binding that backfills a blank Vehicle Plate from its parent.</summary>
    private static IChildTableBinding<VehicleRecord, string> Child<TChild>(
        string[] aliases,
        string defaultSheetName,
        string tableName,
        Func<VehicleRecord, IList<TChild>> collection,
        Func<TChild, string> plateSelector,
        Action<TChild, string> plateSetter,
        Func<List<TChild>, List<TChild>>? orderRecords = null) where TChild : new()
    {
        return new ChildTableBinding<VehicleRecord, TChild, string>
        {
            OrderChildRecords = orderRecords,
            SheetAliases = aliases,
            DefaultSheetName = defaultSheetName,
            TableName = tableName,
            ForeignKeySelector = plateSelector,
            ParentCollectionSelector = collection,
            BackfillFromParent = (v, c) =>
            {
                if (string.IsNullOrWhiteSpace(plateSelector(c))) plateSetter(c, v.VehiclePlate);
            },
            ValidateForeignKeyExists = true
        };
    }

    // =========================================================================
    // 2. MASTER EXTRACTION & POPULATE PIPELINES
    // =========================================================================
    internal static (List<VehicleRecord>? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings) ExtractVehicleRecordsWithDiagnostics()
    {
        var result = WorkbookMapper.ExtractMasterAndChildrenWithDiagnostics(Mapping);
        if (result.Data != null)
        {
            try { EnforceVehiclePendingDocumentUntilFile(result.Data, result.Warnings); }
            catch (Exception ex) { SKSB_App.Core.Diagnostics.AppLogger.Warn($"[VehicleManager] Draft gate skipped: {ex.Message}"); }
            try { AppendProofWarnings(result.Data, result.Warnings); }
            catch (Exception ex) { SKSB_App.Core.Diagnostics.AppLogger.Warn($"[VehicleManager] Proof warnings skipped: {ex.Message}"); }
        }
        return result;
    }

    /// <summary>
    /// Pending_Document gate: online, a vehicle without a VOC / Geran (server link, pending upload or linked id) is forced to Pending_Document
    /// (Decommissioned / None / personal Draft / already Pending_Document are left alone) with a non-blocking warning on the Status cell.
    /// </summary>
    private static void EnforceVehiclePendingDocumentUntilFile(List<VehicleRecord> data, List<ValidationIssue> warnings)
    {
        if (ServerEnvironment.IsOffline) return;

        TableIndex? idx = null;
        Dictionary<string, int>? rowByPlate = null;
        bool located = false;

        void LocateOnce()
        {
            if (located) return;
            located = true;
            try
            {
                dynamic? wb = ((dynamic)ExcelDnaUtil.Application).ActiveWorkbook;
                if (wb == null) return;
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, AllVehicleAliases, MasterSheetName);
                dynamic? lo = null;
                if (ws != null) { try { lo = ws.ListObjects[MasterTableName]; } catch { } }
                dynamic? body = lo?.DataBodyRange;
                if (ws == null || lo == null || body == null) return;
                int rows = (int)body.Rows.Count, colCount = (int)lo.Range.Columns.Count;
                object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, colCount);
                var cols = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int c = 1; c <= colCount; c++) cols.TryAdd(TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty), c);
                rowByPlate = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                if (cols.TryGetValue(TableMapper.NormalizeHeader("Vehicle Plate"), out int plateCol))
                {
                    object[,] grid = TableMapper.GetRange2DValues((object)body, rows, colCount);
                    for (int r = 1; r <= rows; r++)
                        rowByPlate.TryAdd(VehiclePlateHelper.NormalizePlate(grid[r, plateCol]?.ToString()), r);
                }
                idx = new TableIndex((string)ws.Name, (int)body.Row, (int)lo.Range.Column, cols, new Dictionary<long, int>());
            }
            catch (Exception ex) { SKSB_App.Core.Diagnostics.AppLogger.Warn($"[VehicleManager] Draft gate locator skipped: {ex.Message}"); }
        }

        foreach (var v in data)
        {
            if (string.IsNullOrWhiteSpace(v.VehiclePlate)) continue;
            if (v.VehicleStatus is VehicleStatus.Draft or VehicleStatus.Pending_Document or VehicleStatus.Decommissioned or VehicleStatus.None) continue;

            bool hasVoc = v.VehicleDetail.SourceFileId is > 0
                || ComplianceFilesCoordinator.GetMasterServerFile(v.VehiclePlate).FileId is > 0
                || ComplianceFilesCoordinator.HasPendingMaster(v.VehiclePlate);
            if (hasVoc) continue;

            v.VehicleStatus = VehicleStatus.Pending_Document;
            string plate = VehiclePlateHelper.NormalizePlate(v.VehiclePlate);
            LocateOnce();
            string sheet = idx?.Sheet ?? MasterSheetName;
            int row = 0, col = 0;
            if (idx != null && rowByPlate != null && rowByPlate.TryGetValue(plate, out int r)
                && idx.Cols.TryGetValue(TableMapper.NormalizeHeader("Status"), out int c))
            {
                row = idx.BodyTop + r - 1;
                col = idx.FirstCol + c - 1;
            }
            warnings.Add(new ValidationIssue(ValidationSeverity.Warning, sheet, MasterTableName, row, col, "Status",
                $"Vehicle '{plate}' has no VOC / Geran uploaded — Status was automatically set to Pending_Document until a Source File is attached."));
        }
    }

    internal static void PopulateWorksheet(List<VehicleRecord> serverRecords)
    {
        // Merge personal local Drafts for display only; the caller's list (server / snapshot) stays untouched.
        var records = new List<VehicleRecord>(serverRecords ?? new List<VehicleRecord>());
        var seen = new HashSet<string>(records.Select(r => VehiclePlateHelper.NormalizePlate(r.VehiclePlate)), StringComparer.OrdinalIgnoreCase);
        foreach (var d in PersonalDraftStore.Load<VehicleRecord>())
        {
            string plate = VehiclePlateHelper.NormalizePlate(d.VehiclePlate);
            if (plate.Length == 0 || !seen.Add(plate)) continue;
            records.Add(d);
        }

        foreach (var v in records)
        {
            ComplianceFilesCoordinator.RestoreMasterServerFields(v);
            v.VehicleDetail.SourceFileDisplay = ComplianceFilesCoordinator.DisplayForMaster(v);
            foreach (var o in v.OdometerLogs ?? new List<OdometerLog>())
            {
                OdometerFilesCoordinator.RestoreServerFields(o);
                o.SourceFileDisplay = OdometerFilesCoordinator.DisplayFor(o);
            }
            foreach (var r in v.Insurances ?? new List<VehicleInsurance>()) RestoreCompliance(r, x => r.SourceFileDisplay = x);
            foreach (var r in v.Permits ?? new List<VehiclePermit>()) RestoreCompliance(r, x => r.SourceFileDisplay = x);
            foreach (var r in v.RoadTaxes ?? new List<RoadTax>()) RestoreCompliance(r, x => r.SourceFileDisplay = x);
            foreach (var r in v.Inspections ?? new List<Inspection>()) RestoreCompliance(r, x => r.SourceFileDisplay = x);
        }
        WorkbookMapper.PopulateMasterAndChildren(Mapping, records);
    }

    private static void RestoreCompliance(object row, Action<string> setDisplay)
    {
        ComplianceFilesCoordinator.RestoreServerFields(row);
        setDisplay(ComplianceFilesCoordinator.DisplayFor(row));
    }

    private static string[] AliasesForTable(string excelTable) => excelTable switch
    {
        "InsurancesTable" => InsuranceAliases,
        "PermitsTable" => PermitAliases,
        "RoadTaxesTable" => RoadTaxAliases,
        _ => InspectionAliases
    };

    // =========================================================================
    // 3. PROOF WARNINGS (non-blocking; all rows including existing DB rows)
    // =========================================================================
    private sealed record TableIndex(string Sheet, int BodyTop, int FirstCol, Dictionary<string, int> Cols, Dictionary<long, int> RowById);

    /// <summary>Resolves sheet / row / column of a row's cell; falls back to (default sheet, 0, 0) when not locatable.</summary>
    private sealed class ProofLocator
    {
        private readonly object? _wb;
        private readonly Dictionary<string, TableIndex?> _cache = new();
        public ProofLocator(object? wb) { _wb = wb; }

        public (string Sheet, int Row, int Col) Locate(string table, string[] aliases, string idHeader, long id, string header)
        {
            var idx = Get(table, aliases, idHeader);
            if (idx == null) return (aliases[0], 0, 0);
            if (id <= 0 || !idx.Cols.TryGetValue(TableMapper.NormalizeHeader(header), out int c) || !idx.RowById.TryGetValue(id, out int r))
                return (idx.Sheet, 0, 0);
            return (idx.Sheet, idx.BodyTop + r - 1, idx.FirstCol + c - 1);
        }

        private TableIndex? Get(string table, string[] aliases, string idHeader)
        {
            if (_cache.TryGetValue(table, out var cached)) return cached;
            TableIndex? built = null;
            try
            {
                if (_wb != null)
                {
                    dynamic? ws = SheetMapperHelper.ResolveSheetSafely(_wb, aliases, aliases[0]);
                    dynamic? lo = null;
                    if (ws != null) { try { lo = ws.ListObjects[table]; } catch { } }
                    dynamic? body = lo?.DataBodyRange;
                    if (ws != null && lo != null && body != null)
                    {
                        int rows = (int)body.Rows.Count, colCount = (int)lo.Range.Columns.Count;
                        object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, colCount);
                        var cols = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                        for (int c = 1; c <= colCount; c++)
                            cols.TryAdd(TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty), c);
                        var byId = new Dictionary<long, int>();
                        if (cols.TryGetValue(TableMapper.NormalizeHeader(idHeader), out int idCol))
                        {
                            object[,] grid = TableMapper.GetRange2DValues((object)body, rows, colCount);
                            for (int r = 1; r <= rows; r++)
                                if (TableMapper.ConvertValue(grid[r, idCol], typeof(long)) is long l && l > 0) byId.TryAdd(l, r);
                        }
                        built = new TableIndex((string)ws.Name, (int)body.Row, (int)lo.Range.Column, cols, byId);
                    }
                }
            }
            catch (Exception ex) { SKSB_App.Core.Diagnostics.AppLogger.Warn($"[VehicleManager] Proof locator skipped for {table}: {ex.Message}"); }
            _cache[table] = built;
            return built;
        }
    }

    /// <summary>
    /// Adds non-blocking warnings for closed / settled rows that lack proof: a Source File (fuel, insurance, permit,
    /// road tax, inspection) or a linked Claim ID (maintenance, service, insurance claim). Forecast / open states are exempt.
    /// </summary>
    private static void AppendProofWarnings(List<VehicleRecord> data, List<ValidationIssue> warnings)
    {
        object? wb = null;
        try { wb = ((dynamic)ExcelDnaUtil.Application).ActiveWorkbook; } catch { }
        var loc = new ProofLocator(wb);
        const string SrcHeader = "Source File";
        const string ClaimHeader = "Claim ID";
        const string ProjectHeader = "Project Code";

        void Warn(string table, string[] aliases, string idHeader, long id, string header, string message)
        {
            var (sheet, row, col) = loc.Locate(table, aliases, idHeader, id, header);
            warnings.Add(new ValidationIssue(ValidationSeverity.Warning, sheet, table, row, col, header, message));
        }

        void CheckFile(object rowObj, string table, string[] aliases, string idHeader, long id, string label)
        {
            if (!ComplianceFilesCoordinator.TryDescribeForProof(rowObj, out long? fileId, out var db)) return;
            bool hasFile = fileId is > 0 || ComplianceFilesCoordinator.GetServerFile(db, id).FileId is > 0;
            if (hasFile || ComplianceFilesCoordinator.HasPendingFor(rowObj)) return;
            Warn(table, aliases, idHeader, id, SrcHeader, $"{label} has no proof — attach a Source File.");
        }

        void CheckClaim(string? projectCode, string? claimIds, string direction, string table, string[] aliases, string idHeader, long id, string label)
        {
            if (VehicleClaimLink.GetClaimsForRow(projectCode, claimIds, direction).Count > 0) return;
            var (_, _, col) = loc.Locate(table, aliases, idHeader, id, ProjectHeader);
            Warn(table, aliases, idHeader, id, col > 0 ? ProjectHeader : ClaimHeader,
                $"{label} has no linked claim — submit a Claim Manager claim against Project Code '{(string.IsNullOrWhiteSpace(projectCode) ? "(assigned on save)" : projectCode)}'.");
        }

        // Non-blocking: every claim sourcing a row should be dated within [from - graceBefore, to + graceAfter].
        void CheckDates(string? projectCode, string? claimIds, string direction, string table, string[] aliases, string idHeader,
            long id, string label, string header, DateOnly from, DateOnly to, int graceBefore, int graceAfter)
        {
            DateOnly lo = from.AddDays(-graceBefore), hi = to.AddDays(graceAfter);
            foreach (var c in VehicleClaimLink.GetClaimsForRow(projectCode, claimIds, direction))
            {
                if (c.ReceiptDate >= lo && c.ReceiptDate <= hi) continue;
                Warn(table, aliases, idHeader, id, header,
                    $"{label}: claim #{c.ClaimId} Receipt Date {c.ReceiptDate:dd/MM/yyyy} is outside the expected window {lo:dd/MM/yyyy} – {hi:dd/MM/yyyy}.");
            }
        }

        foreach (var v in data)
        {
            string plate = VehiclePlateHelper.NormalizePlate(v.VehiclePlate);

            foreach (var r in v.Insurances ?? new List<VehicleInsurance>())
                if (r.Status is InsuranceStatus.Active or InsuranceStatus.Expired)
                    CheckFile(r, "InsurancesTable", InsuranceAliases, "Insurance Renewal ID", r.InsuranceID, $"Insurance {plate} ({r.RenewDate:dd/MM/yyyy})");
            foreach (var r in v.Permits ?? new List<VehiclePermit>())
                if (r.Status is VehiclePermitStatus.Active or VehiclePermitStatus.Expired)
                    CheckFile(r, "PermitsTable", PermitAliases, "Permit ID", r.PermitID, $"Permit {plate} ({r.RenewDate:dd/MM/yyyy})");
            foreach (var r in v.RoadTaxes ?? new List<RoadTax>())
                if (r.Status is RoadTaxStatus.Active or RoadTaxStatus.Expired)
                    CheckFile(r, "RoadTaxesTable", RoadTaxAliases, "Road Tax ID", r.RoadTaxID, $"Road tax {plate} ({r.RenewDate:dd/MM/yyyy})");
            foreach (var r in v.Inspections ?? new List<Inspection>())
                if (r.Status is InspectionStatus.Completed or InspectionStatus.Expired)
                    CheckFile(r, "InspectionsTable", InspectionAliases, "Inspection ID", r.InspectionID, $"Inspection {plate} ({r.ScheduleDateIn:dd/MM/yyyy})");

            foreach (var o in v.OdometerLogs ?? new List<OdometerLog>())
            {
                if (o.Amount <= 0m) continue;
                bool hasFile = o.SourceFileId is > 0 || OdometerFilesCoordinator.GetServerFile(o.OdometerID).FileId is > 0;
                if (hasFile || OdometerFilesCoordinator.HasPendingFor(o.OdometerID, OdometerFilesCoordinator.SignatureOf(o))) continue;
                Warn("OdometersTable", OdometerAliases, "Fuel Transaction ID", o.OdometerID, SrcHeader,
                    $"Fuel transaction {plate} ({o.Date:dd/MM/yyyy}) has no proof — attach the fuel statement as Source File.");
            }

            const string Out = ClaimDirections.Out, In = ClaimDirections.In;

            foreach (var m in v.Maintenances ?? new List<Maintenance>())
            {
                if (m.MaintenanceStatus == MaintenanceStatus.Completed)
                    CheckClaim(m.ProjectCode, m.ClaimIds, Out, "MaintenancesTable", MaintenanceAliases, "Maintenance ID", m.MaintenanceID, $"Completed maintenance {plate} #{m.MaintenanceID}");
                CheckDates(m.ProjectCode, m.ClaimIds, Out, "MaintenancesTable", MaintenanceAliases, "Maintenance ID", m.MaintenanceID,
                    $"Maintenance {plate} #{m.MaintenanceID}", "Date In", m.DateIn, m.DateCompleted ?? m.EstimatedReturn, 30, 45);
            }
            foreach (var s in v.Services ?? new List<VehicleService>())
            {
                if (s.Status == VehicleServiceStatus.Completed)
                    CheckClaim(s.ProjectCode, s.ClaimIds, Out, "ServicesTable", ServiceAliases, "Service ID", s.ServiceID, $"Completed service {plate} #{s.ServiceID}");
                CheckDates(s.ProjectCode, s.ClaimIds, Out, "ServicesTable", ServiceAliases, "Service ID", s.ServiceID,
                    $"Service {plate} #{s.ServiceID}", "Service Date", s.ServiceDate, s.ServiceDate, 30, 45);
            }
            foreach (var r in v.Insurances ?? new List<VehicleInsurance>())
                CheckDates(r.ProjectCode, r.ClaimIds, Out, "InsurancesTable", InsuranceAliases, "Insurance Renewal ID", r.InsuranceID,
                    $"Insurance {plate} #{r.InsuranceID}", "Renewal Date", r.RenewDate, r.RenewDate, 30, 45);
            foreach (var r in v.Permits ?? new List<VehiclePermit>())
                CheckDates(r.ProjectCode, r.ClaimIds, Out, "PermitsTable", PermitAliases, "Permit ID", r.PermitID,
                    $"Permit {plate} #{r.PermitID}", "Renewal Date", r.RenewDate, r.RenewDate, 30, 45);
            foreach (var r in v.RoadTaxes ?? new List<RoadTax>())
                CheckDates(r.ProjectCode, r.ClaimIds, Out, "RoadTaxesTable", RoadTaxAliases, "Road Tax ID", r.RoadTaxID,
                    $"Road tax {plate} #{r.RoadTaxID}", "Renewal Date", r.RenewDate, r.RenewDate, 30, 45);
            foreach (var i in v.Inspections ?? new List<Inspection>())
                CheckDates(i.ProjectCode, i.ClaimIds, Out, "InspectionsTable", InspectionAliases, "Inspection ID", i.InspectionID,
                    $"Inspection {plate} #{i.InspectionID}", "Schedule Date In", i.ScheduleDateIn, i.DateOut, 30, 45);
            foreach (var c in v.InsuranceClaims ?? new List<InsuranceClaim>())
            {
                if (c.Status == InsuranceClaimStatus.Settled)
                    CheckClaim(c.ProjectCode, c.ClaimIds, In, "InsuranceClaimsTable", InsuranceClaimAliases, "Insurance Claim ID", c.ClaimID, $"Settled insurance claim {plate} #{c.ClaimID}");
                CheckDates(c.ProjectCode, c.ClaimIds, In, "InsuranceClaimsTable", InsuranceClaimAliases, "Insurance Claim ID", c.ClaimID,
                    $"Insurance claim {plate} #{c.ClaimID}", "Claim Date", c.ClaimDate, c.SettlementDate ?? c.ClaimDate, 7, 14);
            }
        }
    }
}
