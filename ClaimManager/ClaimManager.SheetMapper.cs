namespace SKSB_App.ClaimManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Validation;

internal static partial class SheetMapper
{
    // =========================================================================
    // 1. SHEET / TABLE IDENTITY
    // =========================================================================
    // Declared before Mapping: static initialisers run in textual order within this file.
    public const string MasterSheetName = "Claims";
    public const string MasterTableName = "ClaimsTable";
    public const string ClaimTypesTableName = "ClaimTypesTable";
    public const string SummaryTableName = "ClaimSummaryTable";

    internal static readonly string[] MasterSheetAliases = { "Claims", "Claim" };
    internal static readonly string[] ClaimTypesSheetAliases = { "Claim Types", "ClaimTypes" };

    // Column headers used by the sheet-change auto-fill.
    private const string HdrProjectId = "Project ID";
    private const string HdrSqlProject = "SQL Account Project";
    private const string HdrClaimType = "Claim Type";
    private const string HdrVehiclePlate = "Vehicle Plate";
    private const string HdrResolvedGl = "Resolved GL Code";
    private const string HdrAmount = "Amount (Ex-Tax)";
    private const string HdrTaxCode = "Tax Code";
    private const string HdrTaxAmount = "Tax Amount";
    private const string HdrStatus = "Status";
    private const string HdrApprovedBy = "Approved By";
    private const string HdrApprovedDate = "Approved Date";

    internal const string Sst8TaxCode = "PSV 8%";
    internal const decimal Sst8Rate = 0.08m;

    // =========================================================================
    // 2. DECLARATIVE WORKBOOK MAPPING (1 MASTER TABLE + READ-ONLY / DERIVED AUXILIARY TABLES)
    // =========================================================================
    private static readonly WorkbookMapping<ClaimRecord, long> Mapping = new()
    {
        MasterSheetAliases = MasterSheetAliases,
        MasterSheetName = MasterSheetName,
        MasterTableName = MasterTableName,
        EntityLabel = "claim",
        MasterKeyLabel = "Claim ID",
        MasterKeySelector = c => c.ClaimId,
        // New rows (Claim ID blank / 0) take a server id on save and are never duplicate-checked.
        IsValidKey = id => id > 0,

        NormalizeMasterRecord = NormalizeClaim,
        CustomValidator = (wb, masters, errors, warnings) => ValidateClaims(masters, errors, warnings),

        OnPopulateAuxiliaryTables = (wb, masters) =>
        {
            PopulateClaimTypesTable((object)wb);
            InitializeClaimSummaryContext((object)wb, masters);
            try
            {
                dynamic? masterWs = SheetMapperHelper.ResolveSheetSafely(wb, MasterSheetAliases, MasterSheetName);
                if (masterWs != null) ClaimFilesCoordinator.StyleReceiptColumn(masterWs, MasterTableName);
            }
            catch (Exception ex) { AppLogger.Warn($"[ClaimManager] Receipt button styling failed: {ex.Message}"); }
        },

        RecalculateAfterPopulate = true,
        ExcludeValidationTables = new[] { ClaimTypesTableName, SummaryTableName },
        HealTableOrder = new[] { MasterTableName },

        AuditTitle = "Claim Manager Populate Audit",
        MasterLabel = "Claims",
        InspectTables = new[] { MasterTableName, ClaimTypesTableName, SummaryTableName }
    };

    // =========================================================================
    // 3. EXTRACT / POPULATE ENTRY POINTS
    // =========================================================================
    internal static (List<ClaimRecord>? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings) ExtractClaimRecordsWithDiagnostics()
    {
        ServerSyncCommands.EnsureLookupCaches();
        return WorkbookMapper.ExtractMasterAndChildrenWithDiagnostics(Mapping);
    }

    /// <summary>
    /// Writes ClaimsTable, the read-only ClaimTypesTable and the ClaimSummaryTable inside one frozen Excel state
    /// (TableMapper.PopulateTableSafe), then heals ClaimsTable rules. Must run on the Excel macro thread.
    /// </summary>
    internal static void PopulateWorksheet(List<ClaimRecord> claims)
    {
        ServerSyncCommands.EnsureLookupCaches();
        claims ??= new List<ClaimRecord>();
        ServerSyncCommands.EnrichClaims(claims);
        WorkbookMapper.PopulateMasterAndChildren(Mapping, claims);
    }

    /// <summary>Reads + normalizes ClaimsTable without the workbook-wide validation pass (macro thread).</summary>
    internal static List<ClaimRecord> ReadClaimsForExport()
    {
        ServerSyncCommands.EnsureLookupCaches();
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return new List<ClaimRecord>();
        dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, MasterSheetAliases, MasterSheetName);
        if (ws == null) return new List<ClaimRecord>();

        List<ClaimRecord> claims;
        using (SheetOperations.Freeze((object)xlApp))
        {
            claims = TableMapper.ExtractFromTable<ClaimRecord>((object)ws, MasterTableName);
        }
        foreach (var c in claims) NormalizeClaim(c);
        return claims.Where(c => ClaimTypeRecord.ExtractGlCode(c.ClaimType).Length > 0 || c.Amount != 0m).ToList();
    }

    private static void NormalizeClaim(ClaimRecord c)
    {
        c.ProjectId = RowDelta.NormUpperKey(c.ProjectId);
        c.VehiclePlate = RowDelta.NormUpperKey(c.VehiclePlate);
        c.ClaimType = (c.ClaimType ?? string.Empty).Trim();
        c.TaxCode = (c.TaxCode ?? string.Empty).Trim();
        c.Amount = decimal.Round(c.Amount, 2);
        c.TaxAmount = decimal.Round(c.TaxAmount, 2);
        c.TotalAmount = c.Amount + c.TaxAmount;
        c.SqlAccountProject = ServerSyncCommands.SqlProjectOf(c.ProjectId);
        c.ResolvedGlCode = ServerDispatcher.ResolveVehicleGlCode(c.ClaimType, c.VehiclePlate, ServerSyncCommands.CurrentVehicleGlAccounts).ResolvedCode;
        if (string.IsNullOrWhiteSpace(c.StaffName)) c.StaffName = ServerSyncCommands.StaffNameOf(c.StaffId);

        c.ApprovedBy = (c.ApprovedBy ?? string.Empty).Trim();
        if (c.Status is ClaimStatus.Draft or ClaimStatus.Rejected)
        {
            c.ApprovedBy = string.Empty;
            c.ApprovedDate = null;
        }
        // Receipt link ([JsonIgnore], not a sheet value) and creation-only Source come from the server cache.
        ClaimFilesCoordinator.RestoreServerFields(c);
        c.ReceiptFileDisplay = (c.ReceiptFileDisplay ?? string.Empty).Trim();
    }

    // =========================================================================
    // 4. DOMAIN VALIDATION
    // =========================================================================
    private static void ValidateClaims(List<ClaimRecord> claims, List<string> errors, List<string> warnings)
    {
        bool hasClaimTypes = ServerSyncCommands.CurrentClaimTypes.Count > 0;
        var vehicleGl = ServerSyncCommands.CurrentVehicleGlAccounts;

        for (int i = 0; i < claims.Count; i++)
        {
            var c = claims[i];
            string label = c.ClaimId > 0
                ? $"Claim {c.ClaimId.ToString(CultureInfo.InvariantCulture)}"
                : $"New claim (row {(i + 1).ToString(CultureInfo.InvariantCulture)})";
            void Error(string msg) => errors.Add($"  [{MasterSheetName}]: {label}: {msg}");
            void Warn(string msg) => warnings.Add($"  [{MasterSheetName}]: {label}: {msg}");

            if (c.ReceiptDate == default || c.ReceiptDate.Year <= 1900) Error("'Receipt Date' is required.");
            if (string.IsNullOrWhiteSpace(c.ProjectId)) Error("'Project ID' is required.");
            if (c.StaffId <= 0) Error("'Staff ID' is required.");
            if (string.IsNullOrWhiteSpace(c.Description)) Error("'Description' is required.");
            if (c.Amount == 0m) Error("'Amount (Ex-Tax)' must not be zero.");

            string code = ClaimTypeRecord.ExtractGlCode(c.ClaimType);
            if (code.Length == 0)
            {
                Error("'Claim Type' is required.");
                continue;
            }
            if (hasClaimTypes && ServerSyncCommands.FindClaimType(code) == null)
                Warn($"Claim Type '{code}' is not an active SQL Accounting claim account (click 'Sync SQL Claim Types').");

            if (ServerSyncCommands.RequiresVehiclePlate(code))
            {
                if (string.IsNullOrWhiteSpace(c.VehiclePlate))
                {
                    Error($"'Vehicle Plate' is required for Claim Type '{code}' (vehicle-linked GL account).");
                }
                else
                {
                    var (resolved, fallback) = ServerDispatcher.ResolveVehicleGlCode(code, c.VehiclePlate, vehicleGl);
                    if (fallback)
                        Warn($"Vehicle '{c.VehiclePlate}' has no SQL Accounting 906-xxx / 926-xxx sub-account under '{code}'; " +
                             $"the claim will post to the parent account '{resolved}'.");
                }
            }

            if (c.Status == ClaimStatus.Paid && (string.IsNullOrWhiteSpace(c.PvNo) || c.PayoutDate == null))
                Warn("Status is 'Paid' but 'PV No' / 'Payout Date' is empty.");
        }
    }

    // =========================================================================
    // 5. READ-ONLY CLAIM TYPES TABLE (mirrored from SQL Accounting)
    // =========================================================================
    /// <summary>Re-writes ClaimTypesTable from the cache (macro thread). Used by 'Sync SQL Claim Types'.</summary>
    internal static void PopulateClaimTypesTable()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            object? wbObj = xlApp.ActiveWorkbook;
            if (wbObj is not { } wb || !SheetOperations.IsModuleWorkbook(wb, Events.ClaimSyncDescriptor)) return;
            SheetOperations.RunFrozen(() => PopulateClaimTypesTable(wb));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] ClaimTypesTable refresh failed: {ex.Message}");
        }
    }

    private static void PopulateClaimTypesTable(object wbObj)
    {
        dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, ClaimTypesSheetAliases, "Claim Types");
        if (ws == null) return;
        try
        {
            var types = ServerSyncCommands.CurrentClaimTypes.ToList();
            TableMapper.PopulateTableSafe<ClaimTypeRecord>((object)ws, ClaimTypesTableName, types);
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[ClaimManager] Failed populating '{ClaimTypesTableName}'", ex);
        }
    }

    // =========================================================================
    // 6. SHEET-CHANGE AUTO-FILL (SQL Account Project / Resolved GL Code / SST 8%)
    // =========================================================================
    private static bool _isAutoFilling;

    private readonly record struct ChangedArea(int FirstRow, int RowCount, int FirstCol, int ColCount);

    /// <summary>
    /// Registered with <c>ParameterCells</c>; runs on the Excel event thread. Only reads COM here: the changed areas
    /// are captured as plain coordinates and every write is deferred to <see cref="ExcelAsyncUtil.QueueAsMacro"/>.
    /// </summary>
    internal static void OnSheetChanged(dynamic sh, dynamic target)
    {
        if (_isAutoFilling || SheetOperations.IsTemplateEditMode) return;

        try
        {
            object ws = sh;
            dynamic? table = null;
            try { table = ((dynamic)ws).ListObjects[MasterTableName]; } catch { }
            if (table == null) return;

            dynamic wb = ((dynamic)ws).Parent;
            if (SheetOperations.IsMasterTemplateFile((object)wb)) return;
            if (!SheetOperations.IsModuleWorkbook((object)wb, Events.ClaimSyncDescriptor)) return;

            var areas = new List<ChangedArea>();
            dynamic targetAreas = target.Areas;
            int areaCount = Convert.ToInt32(targetAreas.Count);
            for (int i = 1; i <= areaCount; i++)
            {
                dynamic a = targetAreas[i];
                areas.Add(new ChangedArea(
                    Convert.ToInt32(a.Row), Convert.ToInt32(a.Rows.Count),
                    Convert.ToInt32(a.Column), Convert.ToInt32(a.Columns.Count)));
            }
            if (areas.Count == 0) return;

            ExcelAsyncUtil.QueueAsMacro(() => AutoFillClaimRows(ws, areas));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] OnSheetChanged skipped: {ex.Message}");
        }
    }

    private static void AutoFillClaimRows(object wsObj, List<ChangedArea> areas)
    {
        if (_isAutoFilling) return;

        _isAutoFilling = true;
        List<ClaimRecord>? summarySource = null;
        object? wbObj = null;
        try
        {
            using var _ = SheetOperations.Freeze();

            dynamic ws = wsObj;
            wbObj = (object)ws.Parent;
            object table = ws.ListObjects[MasterTableName];
            ClaimGrid? grid = ClaimGrid.Read(table);
            if (grid == null) return;

            var changedRows = new SortedSet<int>();
            var changedHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var a in areas)
            {
                int r0 = Math.Max(a.FirstRow, grid.FirstRow);
                int r1 = Math.Min(a.FirstRow + a.RowCount - 1, grid.FirstRow + grid.RowCount - 1);
                int c0 = Math.Max(a.FirstCol, grid.FirstCol);
                int c1 = Math.Min(a.FirstCol + a.ColCount - 1, grid.FirstCol + grid.ColCount - 1);
                if (r0 > r1 || c0 > c1) continue;
                for (int r = r0; r <= r1; r++) changedRows.Add(r - grid.FirstRow + 1);
                for (int c = c0; c <= c1; c++) changedHeaders.Add(grid.Headers[c - grid.FirstCol]);
            }
            if (changedRows.Count == 0) return;

            ServerSyncCommands.EnsureLookupCaches();
            var vehicleGl = ServerSyncCommands.CurrentVehicleGlAccounts;

            int projCol = grid.Col(HdrProjectId), sqlCol = grid.Col(HdrSqlProject);
            int typeCol = grid.Col(HdrClaimType), plateCol = grid.Col(HdrVehiclePlate), glCol = grid.Col(HdrResolvedGl);
            int amtCol = grid.Col(HdrAmount), taxCodeCol = grid.Col(HdrTaxCode), taxAmtCol = grid.Col(HdrTaxAmount);
            int statusCol = grid.Col(HdrStatus), apprByCol = grid.Col(HdrApprovedBy), apprDateCol = grid.Col(HdrApprovedDate);

            bool statusChanged = changedHeaders.Contains(HdrStatus);
            bool projectChanged = changedHeaders.Contains(HdrProjectId);
            bool glChanged = changedHeaders.Contains(HdrClaimType) || changedHeaders.Contains(HdrVehiclePlate);
            bool taxChanged = changedHeaders.Contains(HdrTaxCode) || changedHeaders.Contains(HdrAmount);

            foreach (int r in changedRows)
            {
                if (projectChanged && projCol > 0 && sqlCol > 0)
                    grid.Set(r, sqlCol, ServerSyncCommands.SqlProjectOf(grid.Text(r, projCol)));

                if (glChanged && typeCol > 0 && glCol > 0)
                {
                    string type = grid.Text(r, typeCol);
                    string plate = plateCol > 0 ? grid.Text(r, plateCol) : string.Empty;
                    grid.Set(r, glCol, type.Length == 0 ? string.Empty : ServerDispatcher.ResolveVehicleGlCode(type, plate, vehicleGl).ResolvedCode);
                }

                if (taxChanged && taxCodeCol > 0 && taxAmtCol > 0)
                {
                    string taxCode = grid.Text(r, taxCodeCol);
                    if (taxCode.Length == 0)
                        grid.Set(r, taxAmtCol, 0d);
                    else if (string.Equals(taxCode, Sst8TaxCode, StringComparison.OrdinalIgnoreCase) && amtCol > 0)
                        grid.Set(r, taxAmtCol, (double)Math.Round(grid.Decimal(r, amtCol) * Sst8Rate, 2, MidpointRounding.AwayFromZero));
                }

                // Approval stamp: Approved fills empty Approved By / Date; Draft / Rejected clear them; Paid keeps them.
                if (statusChanged && statusCol > 0 && Enum.TryParse<ClaimStatus>(grid.Text(r, statusCol), ignoreCase: true, out var status))
                {
                    if (status == ClaimStatus.Approved)
                    {
                        if (apprByCol > 0 && grid.Text(r, apprByCol).Length == 0) grid.Set(r, apprByCol, AuthContext.ResolvedUsername);
                        if (apprDateCol > 0 && grid.Text(r, apprDateCol).Length == 0) grid.Set(r, apprDateCol, DateTime.Today.ToOADate());
                    }
                    else if (status is ClaimStatus.Draft or ClaimStatus.Rejected)
                    {
                        if (apprByCol > 0) grid.Set(r, apprByCol, null);
                        if (apprDateCol > 0) grid.Set(r, apprDateCol, null);
                    }
                }
            }

            grid.WriteDirtyColumns(wsObj);
            summarySource = grid.ToClaims();
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Claim auto-fill failed", ex);
        }
        finally
        {
            _isAutoFilling = false;
        }

        // ClaimsTable edits refresh the Claim Summary sheet (own frozen scope).
        if (summarySource != null && wbObj != null) RefreshClaimSummary(wbObj, summarySource);
    }

    // =========================================================================
    // 6b. RECEIPT IMPORT INSERT (macro thread)
    // =========================================================================
    /// <summary>
    /// Appends <paramref name="newClaims"/> to ClaimsTable (one bulk write, blank rows dropped), heals the table and
    /// refreshes the Claim Summary. Must run on the Excel macro thread.
    /// </summary>
    internal static int InsertImportedClaims(IReadOnlyList<ClaimRecord> newClaims)
    {
        if (newClaims.Count == 0) return 0;

        dynamic xlApp = ExcelDnaUtil.Application;
        object wb = xlApp.ActiveWorkbook ?? throw new InvalidOperationException("No active workbook is open.");
        dynamic ws = SheetMapperHelper.ResolveSheetSafely(wb, MasterSheetAliases, MasterSheetName)
            ?? throw new InvalidOperationException($"Worksheet '{MasterSheetName}' was not found in this workbook.");

        ServerSyncCommands.EnsureLookupCaches();
        List<ClaimRecord> rows;
        _isAutoFilling = true;
        try
        {
            using (SheetOperations.Freeze())
            {
                rows = TableMapper.ExtractFromTable<ClaimRecord>((object)ws, MasterTableName)
                    .Where(c => c.ClaimId > 0 || c.StaffId > 0 || c.Amount != 0m
                                || !string.IsNullOrWhiteSpace(c.ProjectId) || !string.IsNullOrWhiteSpace(c.ClaimType)
                                || !string.IsNullOrWhiteSpace(c.Description))
                    .ToList();
                foreach (var c in rows) NormalizeClaim(c);

                foreach (var c in newClaims)
                {
                    c.TotalAmount = c.Amount + c.TaxAmount;
                    rows.Add(c);
                }

                TableMapper.PopulateTableSafe<ClaimRecord>((object)ws, MasterTableName, rows);
                try
                {
                    dynamic table = ws.ListObjects[MasterTableName];
                    SKSB_App.Core.RuntimeUI.RuleEngine.RuleEvaluator.EvaluateAndHealTable(ws, table);
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"[ClaimManager] Heal after receipt import failed: {ex.Message}");
                }
                ClaimFilesCoordinator.StyleReceiptColumn(ws, MasterTableName);
            }
        }
        finally
        {
            _isAutoFilling = false;
        }

        RefreshClaimSummary(wb, rows);
        AppLogger.Info($"[ClaimManager] Inserted {newClaims.Count} imported claim(s) into '{MasterTableName}'.");
        return newClaims.Count;
    }

    /// <summary>Receipt / Inv numbers already present in ClaimsTable (duplicate warnings for the receipt import).</summary>
    internal static HashSet<string> ReadExistingReceiptNos()
    {
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var c in ReadClaimsForExport())
        {
            string no = (c.ReceiptNo ?? string.Empty).Trim();
            if (no.Length > 0) set.Add(no);
        }
        return set;
    }

    // =========================================================================
    // 7. BULK 2D GRID OVER CLAIMSTABLE (one read, one write per dirty column span)
    // =========================================================================
    private sealed class ClaimGrid
    {
        private readonly dynamic _body;
        private readonly object?[,] _data;
        private readonly Dictionary<int, (int Min, int Max)> _dirty = new();

        public string[] Headers { get; }
        public int FirstRow { get; }
        public int FirstCol { get; }
        public int RowCount { get; }
        public int ColCount { get; }

        private ClaimGrid(object body, object?[,] data, string[] headers, int firstRow, int firstCol, int rows, int cols)
        {
            _body = body; _data = data; Headers = headers;
            FirstRow = firstRow; FirstCol = firstCol; RowCount = rows; ColCount = cols;
        }

        public static ClaimGrid? Read(object tableObj)
        {
            dynamic table = tableObj;
            object? bodyObj = table.DataBodyRange;
            if (bodyObj == null) return null;
            dynamic body = bodyObj;
            int cols = Convert.ToInt32((object)table.ListColumns.Count);
            int rows = Convert.ToInt32((object)body.Rows.Count);
            if (rows == 0 || cols == 0) return null;
            int firstRow = Convert.ToInt32((object)body.Row);
            int firstCol = Convert.ToInt32((object)body.Column);

            object headerRange = table.HeaderRowRange;
            object[,] hdr = TableMapper.GetRange2DValues(headerRange, 1, cols);
            var headers = new string[cols];
            for (int c = 1; c <= cols; c++) headers[c - 1] = TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty);
            object[,] data = TableMapper.GetRange2DValues(bodyObj, rows, cols);
            return new ClaimGrid(bodyObj, data, headers, firstRow, firstCol, rows, cols);
        }

        /// <summary>1-based column index of <paramref name="header"/>; 0 when absent.</summary>
        public int Col(string header)
        {
            string key = TableMapper.NormalizeHeader(header);
            for (int i = 0; i < Headers.Length; i++)
                if (string.Equals(Headers[i], key, StringComparison.OrdinalIgnoreCase)) return i + 1;
            return 0;
        }

        public object? Raw(int r, int c) => c > 0 ? _data[r, c] : null;

        public string Text(int r, int c) => SheetMapperHelper.CleanString(Raw(r, c));

        public decimal Decimal(int r, int c) =>
            TableMapper.ConvertValue(Raw(r, c), typeof(decimal)) is decimal d ? d : 0m;

        public void Set(int r, int c, object? value)
        {
            if (c <= 0) return;
            object? current = _data[r, c];
            bool same = value is double dv
                ? current is double cv && Math.Abs(cv - dv) < 0.0000001
                : string.Equals(current?.ToString() ?? string.Empty, value?.ToString() ?? string.Empty, StringComparison.Ordinal);
            if (same) return;

            _data[r, c] = value;
            _dirty[c] = _dirty.TryGetValue(c, out var span) ? (Math.Min(span.Min, r), Math.Max(span.Max, r)) : (r, r);
        }

        public void WriteDirtyColumns(object wsObj)
        {
            dynamic ws = wsObj;
            foreach (var (c, (min, max)) in _dirty)
            {
                var block = new object?[max - min + 1, 1];
                for (int r = min; r <= max; r++) block[r - min, 0] = _data[r, c];
                dynamic range = ws.Range[_body.Cells[min, c], _body.Cells[max, c]];
                range.Value2 = block;
            }
            _dirty.Clear();
        }

        /// <summary>Lightweight records for the summary (no rule healing / validation).</summary>
        public List<ClaimRecord> ToClaims()
        {
            int date = Col("Receipt Date"), proj = Col(HdrProjectId), type = Col(HdrClaimType), amt = Col(HdrAmount),
                tax = Col(HdrTaxAmount), status = Col("Status"), staff = Col("Staff ID"), id = Col("Claim ID");
            var list = new List<ClaimRecord>();
            for (int r = 1; r <= RowCount; r++)
            {
                string claimType = Text(r, type);
                decimal amount = Decimal(r, amt);
                if (claimType.Length == 0 && amount == 0m) continue;

                var c = new ClaimRecord
                {
                    ClaimId = TableMapper.ConvertValue(Raw(r, id), typeof(long)) is long l ? l : 0,
                    ReceiptDate = TableMapper.ConvertValue(Raw(r, date), typeof(DateOnly)) is DateOnly d ? d : default,
                    ProjectId = RowDelta.NormUpperKey(Text(r, proj)),
                    StaffId = TableMapper.ConvertValue(Raw(r, staff), typeof(long)) is long s ? s : 0,
                    ClaimType = claimType,
                    Amount = amount,
                    TaxAmount = Decimal(r, tax),
                    Status = Enum.TryParse<ClaimStatus>(Text(r, status), ignoreCase: true, out var st) ? st : ClaimStatus.Draft
                };
                c.TotalAmount = c.Amount + c.TaxAmount;
                list.Add(c);
            }
            return list;
        }
    }
}
