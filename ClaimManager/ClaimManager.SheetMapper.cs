namespace SKSB_App.ClaimManager;

using System.Globalization;
using SKSB_App.Core.Localization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;

internal static partial class SheetMapper
{
    // =========================================================================
    // 1. SHEET / TABLE IDENTITY
    // =========================================================================
    // Declared before Mapping: static initialisers run in textual order within this file.
    public const string OutSheetName = "Cash Out";
    public const string OutTableName = "ClaimsOutTable";
    public const string InSheetName = "Cash In";
    public const string InTableName = "ClaimsInTable";
    public const string StaffClaimsSheetName = "Staff Claims";
    public const string StaffClaimsTableName = "StaffClaimsTable";
    public const string PayrollRunsSheetName = "Payroll Runs";
    public const string PayrollRunsTableName = "PayrollRunsTable";

    // The "Cash Out" sheet is the module's primary (workbook-detection) master; the other claim sheets are its siblings.
    public const string MasterSheetName = OutSheetName;
    public const string MasterTableName = OutTableName;
    public const string ClaimTypesTableName = "ClaimTypesTable";
    public const string SummaryTableName = "ClaimSummaryTable";

    /// <summary>One claims sheet / table per cashflow bucket (all map to claims_master). Staff Claims shares Direction "Out" with Cash Out.</summary>
    internal sealed record ClaimSheet(string Direction, string[] Aliases, string DefaultSheetName, string TableName);

    internal static readonly ClaimSheet OutSheet = new(ClaimDirections.Out, new[] { "Cash Out", "CashOut", "Claims Out", "ClaimsOut" }, OutSheetName, OutTableName);
    internal static readonly ClaimSheet InSheet = new(ClaimDirections.In, new[] { "Cash In", "CashIn", "Claims In", "ClaimsIn" }, InSheetName, InTableName);
    internal static readonly ClaimSheet StaffClaimsSheet = new(ClaimDirections.Out, new[] { "Staff Claims", "StaffClaims", "Payroll Claims" }, StaffClaimsSheetName, StaffClaimsTableName);
    internal static readonly ClaimSheet[] ClaimSheets = { OutSheet, InSheet, StaffClaimsSheet };

    internal static readonly string[] MasterSheetAliases = OutSheet.Aliases;
    internal static readonly string[] ClaimTypesSheetAliases = { "Claim Types", "ClaimTypes" };
    internal static readonly string[] PayrollRunsSheetAliases = { "Payroll Runs", "PayrollRuns" };

    /// <summary>True for "ClaimsOutTable" / "ClaimsInTable" / "StaffClaimsTable".</summary>
    internal static bool IsClaimTable(string? tableName) =>
        string.Equals(tableName, OutTableName, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(tableName, InTableName, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(tableName, StaffClaimsTableName, StringComparison.OrdinalIgnoreCase);

    private static ClaimSheet? SheetForTable(string? tableName) =>
        string.Equals(tableName, InTableName, StringComparison.OrdinalIgnoreCase) ? InSheet
        : string.Equals(tableName, OutTableName, StringComparison.OrdinalIgnoreCase) ? OutSheet
        : string.Equals(tableName, StaffClaimsTableName, StringComparison.OrdinalIgnoreCase) ? StaffClaimsSheet
        : null;

    private static bool IsInDirection(string? direction) =>
        string.Equals(direction, ClaimDirections.In, StringComparison.OrdinalIgnoreCase);

    private static ClaimSheet SheetForDirection(string? direction) => IsInDirection(direction) ? InSheet : OutSheet;

    /// <summary>Sheet a claim lives on: In -> Cash In; deferred staff claims -> Staff Claims; everything else Out -> Cash Out.</summary>
    private static ClaimSheet SheetForClaim(ClaimRecord c)
    {
        if (IsInDirection(c.Direction)) return InSheet;
        if (!c.IsFromSqlAccounting && !c.IsPayrollObligation
            && (string.Equals(c.FlowType, ClaimFlowTypes.StaffClaim, StringComparison.OrdinalIgnoreCase) || !string.IsNullOrWhiteSpace(c.PayrollPayCode)))
            return StaffClaimsSheet;
        return OutSheet;
    }

    // Column headers used by the sheet-change auto-fill.
    private const string HdrProjectId = "Project Code";
    private const string HdrProjectName = "Project Name";
    private const string HdrDescription = "Description";
    private const string HdrPaymentAccount = "Payment Account";
    private const string HdrClaimType = "Claim Type";
    private const string HdrGlCode = "GL Code";
    private const string HdrAmount = "Amount (Ex-Tax)";
    private const string HdrTaxCode = "Tax Code";
    private const string HdrTaxAmount = "Tax Amount";
    private const string HdrStatus = "Status";
    private const string HdrReviewStatus = "Review Status";
    private const string HdrReviewReason = "Review Reason";
    private const string HdrReviewedBy = "Reviewed By";
    private const string HdrReviewedAt = "Reviewed At";
    // Legacy fallback headers for workbooks whose .xltx has not been updated yet.
    private const string HdrApproved = "Approved";
    private const string HdrApprovedBy = "Approved By";
    private const string HdrApprovedDate = "Approved Date";
    private const string HdrClaimId = "Claim ID";
    private const string HdrPvNo = "PV No";
    private const string HdrSource = "Submitted Via";
    private const string HdrRemarks = "Remarks";
    private const string HdrReceiptDate = "Receipt Date";
    private const string HdrStaffId = "Staff ID";
    private const string HdrVendor = "Vendor / Merchant";
    private const string HdrPayoutDate = "Payout Date";
    private const string HdrFlowType = "Flow Type";
    private const string HdrDueDate = "Due Date";
    private const string HdrCompany = "Company";
    private const string HdrItemCode = "Item Code";

    internal const string Sst8TaxCode = "PSV 8%";
    internal const decimal Sst8Rate = 0.08m;

    // =========================================================================
    // 2. DECLARATIVE WORKBOOK MAPPING (2 MASTER TABLES: Claims Out / Claims In + READ-ONLY / DERIVED AUXILIARY TABLES)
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

        // One claims_master, two sheets: Direction is implied by the sheet a row lives on.
        CustomMasterExtractor = ExtractAllMasterTables,
        CustomMasterPopulator = PopulateAllMasterTables,

        OnPopulateAuxiliaryTables = (wb, masters) =>
        {
            PopulateClaimTypesTable((object)wb);
            InitializeClaimSummaryContext((object)wb, masters);
            foreach (var sheet in ClaimSheets)
            {
                try
                {
                    dynamic? claimWs = SheetMapperHelper.ResolveSheetSafely(wb, sheet.Aliases, sheet.DefaultSheetName);
                    if (claimWs != null) ClaimFilesCoordinator.StyleReceiptColumn(claimWs, sheet.TableName);
                }
                catch (Exception ex) { AppLogger.Warn($"[ClaimManager] Receipt button styling failed on '{sheet.DefaultSheetName}': {ex.Message}"); }
            }
            PopulatePayrollRunsTable((object)wb);
        },

        RecalculateAfterPopulate = true,
        ExcludeValidationTables = new[] { ClaimTypesTableName, SummaryTableName },
        // Historical SQL Accounting rows legitimately break the app's dropdown rules (Staff ID 0, retired tax codes).
        SkipValidationRow = IsSqlAccountingValidationRow,
        HealTableOrder = new[] { OutTableName, InTableName, StaffClaimsTableName },

        AuditTitle = "Claim Manager Populate Audit",
        MasterLabel = "Claims",
        InspectTables = new[] { OutTableName, InTableName, StaffClaimsTableName, PayrollRunsTableName, ClaimTypesTableName, SummaryTableName }
    };

    // =========================================================================
    // 3. EXTRACT / POPULATE ENTRY POINTS
    // =========================================================================
    internal static (List<ClaimRecord>? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings) ExtractClaimRecordsWithDiagnostics()
    {
        ServerSyncCommands.EnsureLookupCaches();
        var (data, errors, warnings) = WorkbookMapper.ExtractMasterAndChildrenWithDiagnostics(Mapping);
        if (data != null)
        {
            // SQL Accounting rows were already skipped by RulesExtractor (Mapping.SkipValidationRow).
            var grids = ReadSheetTableGrids();
            // Surface blocked synced-claim edits in the Validation Task Pane (not the "Server Database Offline" dialog).
            var blockedSynced = ServerSyncCommands.FindBlockedSyncedEdits(data);
            if (blockedSynced.Count > 0)
            {
                var idRowMaps = new Dictionary<string, Dictionary<long, int>>(StringComparer.OrdinalIgnoreCase);
                foreach (var sheet in ClaimSheets)
                {
                    var idRowMap = new Dictionary<long, int>();
                    grids.TryGetValue(sheet.TableName, out var g);
                    int idCol = g?.Col(HdrClaimId) ?? 0;
                    if (g != null && idCol > 0)
                        for (int r = 1; r <= g.RowCount; r++)
                            if (long.TryParse(g.Text(r, idCol), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) && id > 0)
                                idRowMap.TryAdd(id, g.FirstRow + r - 1);
                    idRowMaps[sheet.TableName] = idRowMap;
                }
                foreach (var b in blockedSynced)
                {
                    var c = b.Record;
                    var sheet = SheetForClaim(c);
                    grids.TryGetValue(sheet.TableName, out var grid);
                    idRowMaps[sheet.TableName].TryGetValue(c.ClaimId, out int excelRow);
                    int pvIdx = grid?.Col(HdrPvNo) ?? 0;
                    int pvCol = grid != null && pvIdx > 0 ? grid.FirstCol + pvIdx - 1 : 0;
                    string pv = ServerSyncCommands.FormatPvSuffix(c.PvNo);
                    string targetHeader = b.Diffs.Count > 0 ? b.Diffs[0].ColumnHeader : HdrPvNo;
                    int targetIdx = grid?.Col(targetHeader) ?? 0;
                    int targetCol = grid != null && targetIdx > 0 ? grid.FirstCol + targetIdx - 1 : 0;
                    if (targetCol == 0) { targetCol = pvCol; targetHeader = HdrPvNo; }
                    string changedSummary = string.Join("; ", b.Diffs.Take(3).Select(x => $"{x.ColumnHeader} ('{x.ServerValue}' -> '{x.SheetValue}')"));
                    if (b.Diffs.Count > 3) changedSummary += $" (+{b.Diffs.Count - 3} more)";
                    var origBl = ServerSyncCommands.TryGetBaselineClaim(c.ClaimId);
                    string blockedMsg = ServerSyncCommands.IsClaimLockedByPayroll(origBl)
                        ? $"Already settled in Finalized Payroll Run #{origBl!.SettledPayrollRunId}{(string.IsNullOrWhiteSpace(origBl.PvNo) ? "" : $" ({origBl.PvNo})")}. Changed: {changedSummary}. Void the run on 'Payroll Runs' first, or click 'Load from System' to revert."
                        : $"Already synced to SQL Accounting{pv}. Changed: {changedSummary}. Edit directly in SQL Accounting or click 'Load from System' to revert.";
                    errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet.DefaultSheetName, sheet.TableName, excelRow, targetCol, targetHeader, blockedMsg));
                }
            }
            // can_approve rules (EditNoApprove / ApproveOnly); may reset edited Approved rows to Pending before validation.
            ServerSyncCommands.EnforceApprovalPermission(data, msg =>
                errors.Add(new ValidationIssue(ValidationSeverity.Error, OutSheetName, OutTableName, 0, 0, HdrReviewStatus, msg)));
            ValidateClaims(data, grids, errors, warnings);
            // Surface invalid Payroll Runs status transitions before Save runs.
            ExtractAndValidatePayrollRunChanges(errors, warnings);
        }
        return (data, errors, warnings);
    }

    // Source column index cached per header array (RulesExtractor builds one array per table per validation pass).
    private static string[]? _skipRowHeadersRef;
    private static int _skipRowSourceCol;

    /// <summary>RulesExtractor row filter: true for ClaimsOutTable / ClaimsInTable rows whose Source is "SQL Accounting".</summary>
    private static bool IsSqlAccountingValidationRow(string tableName, string[] headersOneBased, object?[] rowOneBased)
    {
        if (!IsClaimTable(tableName)) return false;
        if (!ReferenceEquals(headersOneBased, _skipRowHeadersRef))
        {
            string key = TableMapper.NormalizeHeader(HdrSource);
            int found = 0;
            for (int c = 1; c < headersOneBased.Length; c++)
            {
                if (string.Equals(TableMapper.NormalizeHeader(headersOneBased[c] ?? string.Empty), key, StringComparison.OrdinalIgnoreCase))
                {
                    found = c;
                    break;
                }
            }
            _skipRowSourceCol = found;
            _skipRowHeadersRef = headersOneBased;
        }
        int col = _skipRowSourceCol;
        if (col <= 0 || col >= rowOneBased.Length) return false;
        return SheetMapperHelper.CleanString(rowOneBased[col]).Equals(ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Writes ClaimsTable, the read-only ClaimTypesTable and the ClaimSummaryTable inside one frozen Excel state
    /// (TableMapper.PopulateTableSafe), then heals ClaimsTable rules. Must run on the Excel macro thread.
    /// </summary>
    internal static void PopulateWorksheet(List<ClaimRecord> claims)
    {
        ServerSyncCommands.EnsureLookupCaches();
        // Display list = server rows + personal local drafts. A new list is built so the caller's server/snapshot
        // list and the server baseline are never mutated.
        var display = new List<ClaimRecord>(claims ?? new List<ClaimRecord>());
        var drafts = PersonalDraftStore.Load<ClaimRecord>()
            .Where(d => d.ClaimId <= 0 && d.Status == ClaimStatus.Draft).ToList();
        display.AddRange(drafts);
        ServerSyncCommands.EnrichClaims(display);
        WorkbookMapper.PopulateMasterAndChildren(Mapping, display);
    }

    // =========================================================================
    // 3a. MULTI-SHEET MASTER EXTRACTION / POPULATION (Claims Out + Claims In -> claims_master)
    // =========================================================================
    private static string DefaultFlowTypeFor(ClaimSheet sheet) =>
        IsInDirection(sheet.Direction) ? ClaimFlowTypes.CustomerInvoice
        : ReferenceEquals(sheet, StaffClaimsSheet) ? ClaimFlowTypes.StaffClaim
        : ClaimFlowTypes.PettyCash;

    /// <summary>Stamps the sheet's Direction and defaults a blank Flow Type (Cash Out: Petty Cash, Cash In: Customer Invoice, Staff Claims: Staff Claim).</summary>
    private static void StampSheetDirection(ClaimRecord c, ClaimSheet sheet)
    {
        c.Direction = sheet.Direction;
        if (ReferenceEquals(sheet, StaffClaimsSheet))
        {
            c.FlowType = ClaimFlowTypes.StaffClaim;
            if (string.IsNullOrWhiteSpace(c.PayrollPayCode)) c.PayrollPayCode = "CLAIM";
            return;
        }
        if (string.IsNullOrWhiteSpace(c.FlowType)) c.FlowType = DefaultFlowTypeFor(sheet);
    }

    private static List<ClaimRecord> ExtractAllMasterTables(object wbObj, List<string> errors)
    {
        var all = new List<ClaimRecord>();
        foreach (var sheet in ClaimSheets)
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
            if (ws == null)
            {
                errors.Add($"  Worksheet '{sheet.DefaultSheetName}' was not found in workbook.");
                continue;
            }

            try
            {
                var rows = TableMapper.ExtractFromTable<ClaimRecord>((object)ws, sheet.TableName);
                foreach (var c in rows)
                {
                    StampSheetDirection(c, sheet);
                    NormalizeClaim(c);
                    all.Add(c);
                }
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[ClaimManager] Failed extracting '{sheet.TableName}'", ex);
                errors.Add($"  [{sheet.DefaultSheetName}]: Failed reading '{sheet.TableName}': {ex.Message}");
            }
        }
        return all;
    }

    private static void PopulateAllMasterTables(object wbObj, List<ClaimRecord> claims)
    {
        foreach (var sheet in ClaimSheets)
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
            if (ws == null)
            {
                AppLogger.Warn($"[ClaimManager] Worksheet '{sheet.DefaultSheetName}' was not found; its claims were not written.");
                continue;
            }

            var forSheet = claims.Where(c => ReferenceEquals(SheetForClaim(c), sheet)).ToList();
            try
            {
                TableMapper.PopulateTableSafe<ClaimRecord>((object)ws, sheet.TableName, forSheet);
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[ClaimManager] Failed populating '{sheet.TableName}'", ex);
            }
        }
    }

    /// <summary>Reads + normalizes ClaimsOutTable and ClaimsInTable without the workbook-wide validation pass (macro thread).</summary>
    internal static List<ClaimRecord> ReadClaimsForExport()
    {
        ServerSyncCommands.EnsureLookupCaches();
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? wb = xlApp.ActiveWorkbook;
        if (wb == null) return new List<ClaimRecord>();

        var claims = new List<ClaimRecord>();
        using (SheetOperations.Freeze((object)xlApp))
        {
            foreach (var sheet in ClaimSheets)
            {
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, sheet.Aliases, sheet.DefaultSheetName);
                if (ws == null) continue;
                foreach (var c in TableMapper.ExtractFromTable<ClaimRecord>((object)ws, sheet.TableName))
                {
                    StampSheetDirection(c, sheet);
                    claims.Add(c);
                }
            }
        }
        foreach (var c in claims) NormalizeClaim(c);
        return claims.Where(c => ServerSyncCommands.ResolveParentGlCode(c).Length > 0 || c.Amount != 0m).ToList();
    }

    private static string ReadRowText(dynamic table, int rowIdx, string header)
    {
        try { return (Convert.ToString(table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Text) ?? string.Empty).Trim(); }
        catch { return string.Empty; }
    }

    /// <summary>Workflow hint for the active ClaimsOutTable / ClaimsInTable row (what to do here vs. in SQL Accounting). Never throws.</summary>
    internal static (string Title, string Body)? BuildRowWorkflowGuide(dynamic sheet, dynamic cell, dynamic table, SKSB_App.Core.RuntimeUI.Guide.CellGuideSnapshot snapshot)
    {
        try
        {
            int rowIdx = Convert.ToInt32(cell.Row) - Convert.ToInt32(table.DataBodyRange.Row) + 1;
            if (rowIdx < 1) return null;

            string flow = ReadRowText(table, rowIdx, HdrFlowType);
            string status = ReadRowText(table, rowIdx, HdrStatus);
            string source = ReadRowText(table, rowIdx, HdrSource);
            string id = ReadRowText(table, rowIdx, HdrClaimId);
            bool fromErp = string.Equals(source, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase);
            string tableName = string.Empty;
            try { tableName = Convert.ToString((object)table.Name) ?? string.Empty; } catch { }
            bool inSheet = string.Equals(tableName, InTableName, StringComparison.OrdinalIgnoreCase);
            bool staffSheet = string.Equals(tableName, StaffClaimsTableName, StringComparison.OrdinalIgnoreCase);

            if (flow.Length == 0 && status.Length == 0 && id.Length == 0)
                return staffSheet
                    ? ("New staff claim (Staff Claims) — Upload First",
                        "Staff Claims are deferred: upload the receipt in the 'New Entry & Files' pane. Project Code, Staff ID and Payroll Pay Code are required. Approved claims are picked up by the next payroll run (no cash leaves the company until then).")
                    : inSheet
                    ? ("New claim (Claims In) — Upload First",
                        "Upload the customer invoice or receipt in the 'New Entry & Files' pane on the left so AI creates the entry. Rows typed manually without a file stay Draft (uncommitted). Customer invoices and receipts posted in SQL Accounting sync here automatically.")
                    : ("New claim (Claims Out) — Upload First",
                        "Upload the receipt or supplier invoice in the 'New Entry & Files' pane on the left (or drop onto a project folder) so AI creates the claim. Rows typed manually without a file stay Draft (uncommitted). Direct expenses and salaries sync from SQL Accounting.");

            bool Is(string s, string v) => string.Equals(s, v, StringComparison.OrdinalIgnoreCase);

            if (Is(flow, ClaimFlowTypes.PayrollPayout) || Is(flow, ClaimFlowTypes.StatutoryPayout))
                return (flow + (Is(status, nameof(ClaimStatus.Paid)) ? " — Paid" : " — Still Owed"),
                    "Generated automatically when a Payroll Run was finalized. Set Status to 'Paid' with Payout Date and Payment Account once the money has left the company. Reverse it by voiding the run on the Payroll Runs sheet.");
            if (staffSheet && !Is(status, nameof(ClaimStatus.Rejected)))
            {
                if (Is(status, nameof(ClaimStatus.Paid)))
                    return ("Staff Claim — Settled in Payroll",
                        "Included in a Finalized Payroll Run. Amounts and dates are locked (Remarks and files can still be added). Void the payroll run on 'Payroll Runs' if you need to adjust or recalculate.");
                if (Is(status, nameof(ClaimStatus.In_Payroll)))
                    return ("Staff Claim — In Payroll (Pending Finalize)",
                        "Picked up by an active Payroll Run (see Remarks for the Run #). Finalizing that run on 'Payroll Runs' will lock this claim and mark it Paid; if you edit this claim now, run 'Calculate Payroll' again so the payroll totals refresh.");
                return ("Staff Claim (Deferred to Payroll)",
                    "Approved staff claims are added to the staff's next payroll run (Payroll Pay Code). Late-approved claims automatically carry forward into the next open payroll run.");
            }

            if (Is(status, nameof(ClaimStatus.Rejected)))
                return ("Rejected", "Excluded from totals and Project Cost (kept for audit history; never deleted).");
            if (Is(status, nameof(ClaimStatus.Draft)))
                return ("Draft (Uncommitted) — Upload Receipt to Commit",
                    "No upload, no committed entry. This Draft stays uncommitted until a receipt/invoice is attached — drop the file into the 'New Entry & Files' pane on the left (or double-click the Files column) to commit it.");
            if (Is(status, nameof(ClaimStatus.Paid)) || Is(status, nameof(ClaimStatus.Settled)))
                return ("Settled in SQL Accounting",
                    "Amounts and dates are read-only. Edit financial figures directly in SQL Accounting; you may still add Remarks or attach files here.");
            if (Is(status, nameof(ClaimStatus.Receivable)) || (Is(flow, ClaimFlowTypes.CustomerInvoice) && fromErp))
                return ("Customer Invoice (Receivable)",
                    "Open AR invoice from SQL Accounting; financial figures are read-only. Auto-approved by SQL Accounting; assign Project / GL Code, add Remarks and attach files here. Settle via Customer Payment in SQL Accounting (auto-marks Paid on next sync).");

            if (Is(flow, ClaimFlowTypes.SupplierPayment) && Is(status, nameof(ClaimStatus.Unpaid)))
                return ("Supplier Payment — Unpaid",
                    "Open supplier invoice from SQL Accounting awaiting payment. Auto-approved by SQL Accounting; attach documents here. Accounts settles via bank + Supplier Payment in SQL Accounting (auto-marks Paid on next sync).");

            if (Is(flow, ClaimFlowTypes.SupplierPayment))
                return Is(status, nameof(ClaimStatus.Approved))
                    ? ("Supplier Payment — Approved",
                        "Approved for payment — settle via bank transfer and post Supplier Payment (knock off invoice) in SQL Accounting. Do not type 'Paid' here; Status auto-updates to 'Paid' on next sync.")
                    : ("Supplier Payment — Pending Approval",
                        "Review the invoice (pulled from SQL Accounting or drafted here), attach documents, and set Status to 'Approved'. Accounts settles via bank + Supplier Payment in SQL Accounting (auto-marks Paid on next sync).");

            if (Is(flow, ClaimFlowTypes.PettyCash) || (flow.Length == 0 && !inSheet))
                return Is(status, nameof(ClaimStatus.Approved))
                    ? ("Petty Cash — Approved",
                        "Ready for SQL Accounting — press 'Save to System' (Ctrl+S) to auto-post the PV to SQL Accounting (auto-marks Paid).")
                    : ("Petty Cash — Pending Approval",
                        "Fill in the receipt details, attach the receipt, and set Status to 'Approved'; then press 'Save to System' (Ctrl+S) to auto-post the PV to SQL Accounting (auto-marks Paid).");

            if (inSheet && !fromErp)
                return (flow.Length == 0 ? "Money In" : flow,
                    "Manual inflow record. Keep Receipt Date, Vendor / Merchant, Amount and Receipt / Inv No or Description filled; Project and Claim Type are optional here.");

            return fromErp
                ? (flow, "Synced from SQL Accounting. Edit financial figures directly in SQL Accounting; Remarks and files can still be added here.")
                : null;
        }
        catch { return null; }
    }

    private static void NormalizeClaim(ClaimRecord c)
    {
        c.FlowType = ServerDispatcher.NormalizeClaimFlowType(c.FlowType);
        c.Direction = string.IsNullOrWhiteSpace(c.Direction)
            ? DefaultDirectionFor(c.FlowType)
            : ServerDispatcher.NormalizeClaimDirection(c.Direction);
        if (string.IsNullOrWhiteSpace(c.FlowType))
            c.FlowType = IsInDirection(c.Direction) ? ClaimFlowTypes.CustomerInvoice : ClaimFlowTypes.PettyCash;

        // Restore non-sheet / ClaimsInTable-omitted fields from baseline before derived lookups (GL Code uses VehiclePlate).
        if (c.ClaimId > 0 && ServerSyncCommands.TryGetBaselineClaim(c.ClaimId) is { } bl)
        {
            c.ErpSourceTable = bl.ErpSourceTable;
            c.CompanyCode = bl.CompanyCode;
            // Payroll link fields are not sheet columns: always carried from the server baseline.
            c.PayrollRunId ??= bl.PayrollRunId;
            c.PayrollPayoutKey ??= bl.PayrollPayoutKey;
            c.SettledPayrollRunId ??= bl.SettledPayrollRunId;
            if (!c.IsSettledInFinalizedPayroll) c.IsSettledInFinalizedPayroll = bl.IsSettledInFinalizedPayroll;
            if (c.IsStaffClaim)
            {
                if (string.IsNullOrWhiteSpace(c.PayingCompany)) c.PayingCompany = bl.PayingCompany;
                if (string.IsNullOrWhiteSpace(c.PvNo)) c.PvNo = bl.PvNo;
                c.PayoutDate ??= bl.PayoutDate;
                if (string.IsNullOrWhiteSpace(c.PaymentAccount)) c.PaymentAccount = bl.PaymentAccount;
                if (string.IsNullOrWhiteSpace(c.PaymentMethodGl)) c.PaymentMethodGl = bl.PaymentMethodGl;
                c.DueDate ??= bl.DueDate;
            }
            if (IsInDirection(c.Direction))
            {
                if (c.StaffId <= 0) c.StaffId = bl.StaffId;
                if (string.IsNullOrWhiteSpace(c.StaffName)) c.StaffName = bl.StaffName;
                if (string.IsNullOrWhiteSpace(c.OtherStaffs)) c.OtherStaffs = bl.OtherStaffs;
                if (string.IsNullOrWhiteSpace(c.PvNo)) c.PvNo = bl.PvNo;
            }
        }

        c.ProjectId = RowDelta.NormUpperKey(c.ProjectId);
        if (c.ProjectId.Length == 0 && !c.IsFromSqlAccounting && !c.IsPayrollObligation)
            c.ProjectId = ServerSyncCommands.TryMatchClaimProject(c.Description, c.ReceiptNo, c.ErpProjectCode, c.VehiclePlate,
                ServerSyncCommands.ResolveParentGlCode(c), c.ReceiptDate);
        c.ProjectName = ServerSyncCommands.ProjectNameOf(c.ProjectId);
        c.PayingCompany = (c.PayingCompany ?? string.Empty).Trim();
        if (c.PayingCompany.Length == 0 && c.ProjectId.Length > 0)
            c.PayingCompany = ServerSyncCommands.CompanyOfProject(c.ProjectId);
        // Vehicle Plate is derived from project_master via Project ID; ERP-imported (GL sub-account) plates are preserved.
        string derivedPlate = ServerSyncCommands.VehiclePlateOf(c.ProjectId);
        if (c.ClaimId > 0 && ServerSyncCommands.TryGetBaselineClaim(c.ClaimId) is { } plateBl
            && (ServerSyncCommands.IsClaimSyncedToErp(plateBl) || plateBl.IsFromSqlAccounting)
            && string.Equals(c.ProjectId, RowDelta.NormUpperKey(plateBl.ProjectId), StringComparison.OrdinalIgnoreCase))
            c.VehiclePlate = plateBl.VehiclePlate;
        else if (derivedPlate.Length > 0) c.VehiclePlate = derivedPlate;
        else if (c.ClaimId > 0 && ServerSyncCommands.TryGetBaselineClaim(c.ClaimId) is { } plateBl2
                 && (plateBl2.IsFromSqlAccounting
                     || string.Equals(c.ProjectId, RowDelta.NormUpperKey(plateBl2.ProjectId), StringComparison.OrdinalIgnoreCase)))
            c.VehiclePlate = plateBl2.VehiclePlate;
        c.VehiclePlate = RowDelta.NormUpperKey(c.VehiclePlate);
        c.ClaimType = (c.ClaimType ?? string.Empty).Trim();
        c.ResolvedGlCode = (c.ResolvedGlCode ?? string.Empty).Trim();
        c.TaxCode = (c.TaxCode ?? string.Empty).Trim();
        c.Amount = decimal.Round(c.Amount, 2);
        c.TaxAmount = decimal.Round(c.TaxAmount, 2);
        c.TotalAmount = c.Amount + c.TaxAmount;
        c.SqlAccountProject = ServerSyncCommands.SqlProjectOf(c.ProjectId);
        c.PaymentAccount = (c.PaymentAccount ?? string.Empty).Trim();
        if (c.IsPettyCash || c.PaymentAccount.Length > 0)
        {
            if (c.PaymentAccount.Length == 0 && c.Status == ClaimStatus.Paid)
                c.PaymentMethodGl = (c.ClaimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(c.ClaimId)?.PaymentMethodGl : null) ?? string.Empty;
            else
                c.PaymentMethodGl = ServerSyncCommands.ResolvePaymentMethodGl(c.PaymentAccount, c.PaymentMethodGl);
            c.PaymentAccount = ServerSyncCommands.PaymentAccountNameOf(c.PaymentMethodGl);
        }
        string parentCode = ServerSyncCommands.ResolveParentGlCode(c);
        if (parentCode.Length > 0)
        {
            var claimTypeRec = ServerSyncCommands.FindClaimType(parentCode);
            if (claimTypeRec != null && !string.IsNullOrWhiteSpace(claimTypeRec.Description)) c.ClaimType = claimTypeRec.Description;
        }
        c.ResolvedGlCode = ServerDispatcher.ResolveVehicleGlCode(parentCode, c.VehiclePlate, ServerSyncCommands.CurrentVehicleGlAccounts).ResolvedCode;
        if (string.IsNullOrWhiteSpace(c.StaffName)) c.StaffName = ServerSyncCommands.StaffNameOf(c.StaffId);

        // ---- Review workflow (decoupled from Status). Legacy 'Approved' / 'Rejected' statuses fold into ReviewStatus.
        if (c.Status == ClaimStatus.Approved)
        {
            c.ReviewStatus = ReviewStatus.Approved;
            c.Status = ServerSyncCommands.IsOpenApInvoice(c) ? ClaimStatus.Unpaid : ClaimStatus.Pending_Approval;
        }
        else if (c.Status == ClaimStatus.Rejected)
        {
            c.ReviewStatus = ReviewStatus.Rejected;
        }
        c.ReviewedBy = (c.ReviewedBy ?? string.Empty).Trim();
        c.ReviewReason = (c.ReviewReason ?? string.Empty).Trim();
        var syncedBl = c.ClaimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(c.ClaimId) : null;
        if (syncedBl != null && (ServerSyncCommands.IsClaimSyncedToErp(syncedBl) || syncedBl.IsFromSqlAccounting))
        {
            // Synced rows are read-only: the review trail is whatever the server holds.
            c.ReviewStatus = syncedBl.ReviewStatus;
            c.ReviewReason = syncedBl.ReviewReason;
            c.ReviewedBy = syncedBl.ReviewedBy;
            c.ReviewedAt = syncedBl.ReviewedAt;
        }
        else
        {
            NormalizeApprovalTrail(c);
        }
        // Receipt link ([JsonIgnore], not a sheet value) and creation-only Source come from the server cache.
        ClaimFilesCoordinator.RestoreServerFields(c);
        c.ReceiptFileDisplay = (c.ReceiptFileDisplay ?? string.Empty).Trim();
    }

    private static string NormalizeReviewText(string? s) =>
        (s ?? string.Empty).Trim().Replace(' ', '_');

    private static bool IsApprovedReviewText(string? s) =>
        string.Equals(NormalizeReviewText(s), nameof(ReviewStatus.Approved), StringComparison.OrdinalIgnoreCase);

    private static bool IsRejectedReviewText(string? s) =>
        string.Equals(NormalizeReviewText(s), nameof(ReviewStatus.Rejected), StringComparison.OrdinalIgnoreCase);

    private static void NormalizeApprovalTrail(ClaimRecord c)
    {
        if (c.ReviewStatus is ReviewStatus.Approved or ReviewStatus.Rejected)
        {
            if (string.IsNullOrWhiteSpace(c.ReviewedBy)) c.ReviewedBy = AuthContext.ResolvedUsername;
            c.ReviewedAt ??= DateTime.Now;
        }
        else
        {
            c.ReviewedBy = string.Empty;
            c.ReviewedAt = null;
        }
    }

    private static string DefaultDirectionFor(string? flowType) =>
        flowType is ClaimFlowTypes.CustomerInvoice or ClaimFlowTypes.CustomerReceipt or ClaimFlowTypes.OtherInflow
            ? ClaimDirections.In
            : ClaimDirections.Out;

    // =========================================================================
    // 4. DOMAIN VALIDATION
    // =========================================================================
    /// <summary>Reads one claims sheet's table as a 2D grid (no freeze: callers own the frozen scope). Null when absent / empty.</summary>
    private static SheetTableGrid? ReadSheetTableGrid(object wbObj, ClaimSheet sheet)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
            if (ws == null) return null;
            object? table = null;
            try { table = ws.ListObjects[sheet.TableName]; } catch { }
            return table == null ? null : SheetTableGrid.Read(table);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim grid read failed for '{sheet.TableName}': {ex.Message}");
            return null;
        }
    }

    /// <summary>All claims grids keyed by table name; a missing sheet maps to null.</summary>
    private static Dictionary<string, SheetTableGrid?> ReadSheetTableGrids()
    {
        var grids = new Dictionary<string, SheetTableGrid?>(StringComparer.OrdinalIgnoreCase);
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return grids;
            using var _ = SheetOperations.Freeze((object)xlApp);
            foreach (var sheet in ClaimSheets) grids[sheet.TableName] = ReadSheetTableGrid((object)wb, sheet);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim grid read failed: {ex.Message}");
        }
        return grids;
    }

    private static void ValidateClaims(List<ClaimRecord> claims, IReadOnlyDictionary<string, SheetTableGrid?> grids, List<ValidationIssue> errors, List<ValidationIssue> warnings)
    {
        foreach (var sheet in ClaimSheets)
        {
            grids.TryGetValue(sheet.TableName, out var grid);
            var sheetClaims = claims.Where(c => ReferenceEquals(SheetForClaim(c), sheet)).ToList();
            if (sheetClaims.Count > 0) ValidateSheetClaims(sheet, sheetClaims, grid, errors, warnings);
        }
    }

    /// <summary>Activates the sheet holding the claim and selects its Claim ID cell (marshaled to the macro thread).</summary>
    internal static void SelectClaimRow(string entityId)
    {
        if (!long.TryParse(entityId?.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out long claimId) || claimId <= 0) return;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                object? wb = xlApp.ActiveWorkbook;
                if (wb == null) return;
                foreach (var sheet in ClaimSheets)
                {
                    dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wb, sheet.Aliases, sheet.DefaultSheetName);
                    if (ws == null) continue;
                    dynamic table;
                    try { table = ws.ListObjects[sheet.TableName]; } catch { continue; }
                    dynamic? body = table.DataBodyRange;
                    if (body == null) continue;
                    if (table.HeaderRowRange.Value2 is not object[,] headers) continue;
                    int lo = headers.GetLowerBound(1), hi = headers.GetUpperBound(1), hr = headers.GetLowerBound(0);
                    int idIdx = -1;
                    for (int c = lo; c <= hi; c++)
                        if (string.Equals(Convert.ToString(headers[hr, c])?.Trim(), HdrClaimId, StringComparison.OrdinalIgnoreCase)) { idIdx = c - lo + 1; break; }
                    if (idIdx < 0) continue;
                    object? raw = body.Columns[idIdx].Value2;
                    int rowIdx = -1;
                    if (raw is object[,] ids)
                    {
                        int rl = ids.GetLowerBound(0), ru = ids.GetUpperBound(0), cl = ids.GetLowerBound(1);
                        for (int r = rl; r <= ru; r++)
                            if (long.TryParse(Convert.ToString(ids[r, cl], CultureInfo.InvariantCulture)?.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out long v) && v == claimId) { rowIdx = r - rl + 1; break; }
                    }
                    else if (long.TryParse(Convert.ToString(raw, CultureInfo.InvariantCulture)?.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out long single) && single == claimId) rowIdx = 1;
                    if (rowIdx < 0) continue;
                    dynamic cell = body.Cells[rowIdx, idIdx];
                    ws.Activate();
                    cell.Select();
                    return;
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ClaimManager] SelectClaimRow failed: {ex.Message}"); }
        });
    }

    private static void ValidateSheetClaims(ClaimSheet sheet, List<ClaimRecord> claims, SheetTableGrid? grid, List<ValidationIssue> errors, List<ValidationIssue> warnings)
    {
        bool hasClaimTypes = ServerSyncCommands.CurrentClaimTypes.Count > 0;
        var vehicleGl = ServerSyncCommands.CurrentVehicleGlAccounts;

        int ExcelCol(string header)
        {
            if (grid == null) return 0;
            int c = grid.Col(header);
            return c > 0 ? grid.FirstCol + c - 1 : 0;
        }

        // Map claims to exact Excel rows (ClaimId queue for saved rows, order queue for new rows).
        var idRows = new Dictionary<long, Queue<int>>();
        var newRows = new Queue<int>();
        if (grid != null)
        {
            int idCol = grid.Col(HdrClaimId);
            for (int r = 1; r <= grid.RowCount; r++)
            {
                long id = 0;
                if (idCol > 0) long.TryParse(grid.Text(r, idCol), NumberStyles.Integer, CultureInfo.InvariantCulture, out id);
                int excelRow = grid.FirstRow + r - 1;
                if (id > 0)
                {
                    if (!idRows.TryGetValue(id, out var q)) idRows[id] = q = new Queue<int>();
                    q.Enqueue(excelRow);
                    continue;
                }
                bool any = false;
                for (int c = 1; c <= grid.ColCount && !any; c++)
                {
                    string t = grid.Text(r, c);
                    if (t.Length > 0 && t is not ("-" or "—" or "0" or "0.00")) any = true;
                }
                if (any) newRows.Enqueue(excelRow);
            }
        }

        var existingErrorCells = new HashSet<(int Row, int Col)>(
            errors.Where(e => string.Equals(e.TableName, sheet.TableName, StringComparison.OrdinalIgnoreCase) && e.ExcelRow > 0 && e.ExcelCol > 0)
                  .Select(e => (e.ExcelRow, e.ExcelCol)));

        for (int i = 0; i < claims.Count; i++)
        {
            var c = claims[i];
            int row = 0;
            if (c.ClaimId > 0)
            {
                if (idRows.TryGetValue(c.ClaimId, out var q) && q.Count > 0) row = q.Dequeue();
            }
            else if (newRows.Count > 0) row = newRows.Dequeue();

            string label = c.ClaimId > 0
                ? $"Claim {c.ClaimId.ToString(CultureInfo.InvariantCulture)}"
                : $"New claim (row {(i + 1).ToString(CultureInfo.InvariantCulture)})";

            void AddIssue(ValidationSeverity sev, string header, string msg)
            {
                var issue = new ValidationIssue(sev, sheet.DefaultSheetName, sheet.TableName, row, ExcelCol(header), header,
                    row > 0 ? msg : $"{label}: {msg}");
                (sev == ValidationSeverity.Error ? errors : warnings).Add(issue);
            }
            bool Flagged(string header) => existingErrorCells.Contains((row, ExcelCol(header)));

            if ((!c.ReceiptDate.HasValue || c.ReceiptDate.Value.Year <= 1900) && !Flagged(HdrReceiptDate))
            {
                if (c.Status is ClaimStatus.Draft or ClaimStatus.Pending_Approval && c.ReviewStatus != ReviewStatus.Approved)
                    AddIssue(ValidationSeverity.Warning, HdrReceiptDate, "'Receipt Date' is missing — fill it in before approving or posting to SQL Accounting.");
                else
                    AddIssue(ValidationSeverity.Error, HdrReceiptDate, "'Receipt Date' is required.");
            }
            // 'Paid' is managed from SQL Accounting for supplier invoices / ERP rows; payroll payouts, direct expenses and
            // immediate petty cash may be marked Paid manually (track where the money left from and when).
            // Staff Claims are marked Paid by payroll Finalize; they are validated in the Staff Claims block below.
            if (c.Status == ClaimStatus.Paid && !c.IsStaffClaim)
            {
                var paidBaseline = c.ClaimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(c.ClaimId) : null;
                bool alreadyPaid = paidBaseline?.Status == ClaimStatus.Paid || ServerSyncCommands.IsClaimSyncedToErp(c);
                bool erpManagedPaid = c.IsSupplierPayment || ServerSyncCommands.IsOpenApInvoice(c);
                bool manualPaidOk = !erpManagedPaid
                    && (c.IsPayrollObligation
                        || string.Equals(c.FlowType, ClaimFlowTypes.DirectExpense, StringComparison.OrdinalIgnoreCase)
                        || (c.IsPettyCash && !ServerSyncCommands.IsClaimSyncedToErp(c)));
                if (!alreadyPaid && !manualPaidOk)
                    AddIssue(ValidationSeverity.Error, HdrStatus,
                        "Status 'Paid' is managed automatically from SQL Accounting once settled. Tick 'Approved' here and sync / settle in SQL Accounting.");
                else if (!alreadyPaid && (c.IsPayrollObligation || string.Equals(c.FlowType, ClaimFlowTypes.DirectExpense, StringComparison.OrdinalIgnoreCase))
                         && (c.PayoutDate == null || string.IsNullOrWhiteSpace(c.PaymentAccount)))
                    AddIssue(ValidationSeverity.Warning, c.PayoutDate == null ? HdrPayoutDate : HdrPaymentAccount,
                        "Status is 'Paid': fill in 'Payout Date' and 'Payment Account' so the cash trail shows when and where the money left.");
            }
            if (c.IsApproved && c.IsPettyCash && !c.IsPayrollObligation && !ServerSyncCommands.IsClaimSyncedToErp(c)
                && !string.IsNullOrWhiteSpace(c.ProjectId)
                && ServerSyncCommands.SqlProjectOf(c.ProjectId).Length == 0 && !Flagged(HdrProjectId))
                AddIssue(ValidationSeverity.Error, HdrProjectId,
                    $"Project '{c.ProjectId}' has no SQL Account Project mapped in Project Manager (required before approving for SQL Accounting sync).");
            if (ServerSyncCommands.IsOpenApInvoice(c) && c.Status is not (ClaimStatus.Unpaid or ClaimStatus.Draft or ClaimStatus.Pending_Approval or ClaimStatus.Approved or ClaimStatus.Rejected))
                AddIssue(ValidationSeverity.Error, HdrStatus, "Open supplier invoices can only be Unpaid, Pending Approval or Rejected.");

            bool syncedRow = ServerSyncCommands.IsClaimSyncedToErp(c);
            // The row's own (already saved) PV No is never a "duplicate".
            bool pvUnchanged = c.ClaimId > 0 && ServerSyncCommands.TryGetBaselineClaim(c.ClaimId) is { } pvBl
                && string.Equals((pvBl.PvNo ?? string.Empty).Trim(), (c.PvNo ?? string.Empty).Trim(), StringComparison.OrdinalIgnoreCase);

            // Approval gate: a PV can only be synced to SQL Accounting for approved claims.
            if (!c.IsFromSqlAccounting && !syncedRow && c.IsPettyCash && !string.IsNullOrWhiteSpace(c.PvNo) && c.ReviewStatus != ReviewStatus.Approved && !Flagged(HdrReviewStatus))
                AddIssue(ValidationSeverity.Error, HdrReviewStatus,
                    "Claim must be Approved before it can be synced to SQL Accounting (set 'Review Status' to 'Approved' first).");

            // A PV No that already exists in SQL Accounting cannot be reused for a new / unsynced claim.
            if (!c.IsFromSqlAccounting && !string.IsNullOrWhiteSpace(c.PvNo) && ServerSyncCommands.IsPvSyncedInErp(c.PvNo)
                && !pvUnchanged && !Flagged(HdrPvNo))
                AddIssue(ValidationSeverity.Error, HdrPvNo,
                    $"PV No '{c.PvNo.Trim()}' already exists in SQL Accounting. Choose from the dropdown instead.");

            // Strict Approved-until-file: unsynced non-ERP claims need an uploaded or pending file before approval.
            if (!ServerEnvironment.IsOffline && !c.IsFromSqlAccounting && !c.IsPayrollObligation && !syncedRow && c.IsApproved)
            {
                bool hasFile = c.ReceiptFileId is > 0 || (c.AttachedFiles is { Count: > 0 })
                    || (c.ClaimId > 0 && ClaimFilesCoordinator.GetServerFiles(c.ClaimId).Count > 0)
                    || (c.ClaimId <= 0 && ClaimFilesCoordinator.HasPendingExistingLinks(c))
                    || ClaimFilesCoordinator.GetPendingFor(c.ClaimId, c.ClaimId <= 0 ? ClaimFilesCoordinator.SignatureOf(c) : null).Count > 0;
                if (!hasFile && (c.ClaimId <= 0 || ServerSyncCommands.IsClaimNewOrModified(c)))
                {
                    c.ReviewStatus = ReviewStatus.Pending_Review;
                    c.ReviewedBy = string.Empty;
                    c.ReviewedAt = null;
                    AddIssue(ValidationSeverity.Warning, HdrReviewStatus,
                        $"Claim {(c.ClaimId > 0 ? $"#{c.ClaimId}" : "(new)")} has no uploaded file — Review Status was reset to Pending Review until a file is attached.");
                }
            }

            // Historical SQL Accounting rows (GL_CBDTL / AP_PI / AR_IV) may legitimately lack Project / Staff / Amount.
            if (c.IsFromSqlAccounting) continue;

            // Manual Claims In rows (money in): no Project / Staff / Claim Type needed.
            if (IsInDirection(c.Direction))
            {
                if (string.IsNullOrWhiteSpace(c.VendorName) && !Flagged(HdrVendor))
                    AddIssue(ValidationSeverity.Error, HdrVendor, "'Vendor / Merchant' is required.");
                if (c.Amount == 0m && !Flagged(HdrAmount))
                    AddIssue(ValidationSeverity.Error, HdrAmount, "'Amount (Ex-Tax)' must not be zero.");
                if (string.IsNullOrWhiteSpace(c.ReceiptNo) && string.IsNullOrWhiteSpace(c.Description))
                    AddIssue(ValidationSeverity.Error, "Receipt / Inv No", "'Receipt / Inv No' or 'Description' is required.");
                continue;
            }

            // Manual Supplier Payment drafts: no Staff / Project / Claim Type needed.
            if (c.IsSupplierPayment)
            {
                if (string.IsNullOrWhiteSpace(c.VendorName) && !Flagged(HdrVendor))
                    AddIssue(ValidationSeverity.Error, HdrVendor, "'Vendor / Merchant' is required.");
                if (c.Amount == 0m && !Flagged(HdrAmount))
                    AddIssue(ValidationSeverity.Error, HdrAmount, "'Amount (Ex-Tax)' must not be zero.");
                if (string.IsNullOrWhiteSpace(c.ReceiptNo) && string.IsNullOrWhiteSpace(c.Description))
                    AddIssue(ValidationSeverity.Error, "Receipt / Inv No", "'Receipt / Inv No' or 'Description' is required.");
                continue;
            }

            // Generated payroll / statutory payouts: GL code may be empty (PCB / HRDF); nothing else to validate here.
            if (c.IsPayrollObligation) continue;

            bool isStaffSheet = ReferenceEquals(sheet, StaffClaimsSheet);
            if (isStaffSheet)
            {
                if (string.IsNullOrWhiteSpace(c.ProjectId) && !Flagged(HdrProjectId))
                    AddIssue(ValidationSeverity.Error, HdrProjectId, "'Project Code' is required on Staff Claims so every claim has a recorded project/purpose.");
                if (c.StaffId <= 0 && !Flagged(HdrStaffId))
                    AddIssue(ValidationSeverity.Error, HdrStaffId, "'Staff ID' is required.");
                if (string.IsNullOrWhiteSpace(c.PayrollPayCode) && !Flagged("Payroll Pay Code"))
                    AddIssue(ValidationSeverity.Error, "Payroll Pay Code", "'Payroll Pay Code' is required on Staff Claims.");
                var staffBl = c.ClaimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(c.ClaimId) : null;
                if (c.Status == ClaimStatus.Paid && staffBl?.Status != ClaimStatus.Paid && !c.IsSettledInFinalizedPayroll)
                    AddIssue(ValidationSeverity.Error, HdrStatus,
                        "Staff Claims are marked 'Paid' automatically when their Payroll Run is Finalized (for immediate payout, enter on 'Cash Out' instead).");
                else if (c.Status == ClaimStatus.In_Payroll && staffBl?.Status != ClaimStatus.In_Payroll && c.SettledPayrollRunId is not > 0)
                    AddIssue(ValidationSeverity.Error, HdrStatus,
                        "Status 'In_Payroll' is set automatically when 'Calculate Payroll' picks up this claim.");
            }
            if (!string.IsNullOrWhiteSpace(c.ProjectId)
                && string.Equals(ServerSyncCommands.ProjectStatusOf(c.ProjectId), "Pending_Approval", StringComparison.OrdinalIgnoreCase))
                AddIssue(ValidationSeverity.Warning, HdrProjectId,
                    $"Project '{c.ProjectId}' is still Pending Approval. Saving will notify admins to approve it.");
            if (string.IsNullOrWhiteSpace(c.VendorName) && !Flagged(HdrVendor))
                AddIssue(ValidationSeverity.Error, HdrVendor, "'Vendor / Merchant' is required.");
            if (c.Amount == 0m && !Flagged(HdrAmount))
                AddIssue(ValidationSeverity.Error, HdrAmount, "'Amount (Ex-Tax)' must not be zero.");

            string code = ServerSyncCommands.ResolveParentGlCode(c);
            if (code.Length == 0)
            {
                if (!Flagged(HdrClaimType))
                    AddIssue(ValidationSeverity.Error, HdrClaimType, "'Claim Type' / 'GL Code' is required.");
                continue;
            }
            if (hasClaimTypes && ServerSyncCommands.FindClaimType(code) == null)
                AddIssue(ValidationSeverity.Warning, HdrGlCode,
                    $"GL Code '{code}' is not an active SQL Accounting claim account (click 'Load from System' to refresh claim types).");

            if (ServerSyncCommands.RequiresVehiclePlate(code))
            {
                if (string.IsNullOrWhiteSpace(c.VehiclePlate))
                {
                    AddIssue(isStaffSheet ? ValidationSeverity.Error : ValidationSeverity.Warning, HdrProjectId,
                        $"Claim type '{code}' requires a vehicle-linked Project Code (a Project with a Vehicle Plate in Project Manager).");
                }
                else
                {
                    var (resolved, fallback) = ServerDispatcher.ResolveVehicleGlCode(code, c.VehiclePlate, vehicleGl);
                    if (fallback)
                        AddIssue(ValidationSeverity.Warning, HdrProjectId,
                            $"Vehicle '{c.VehiclePlate}' has no SQL Accounting 906-xxx / 926-xxx sub-account under '{code}'; " +
                            $"the claim will post to the parent account '{resolved}'.");
                }
            }

            if (!isStaffSheet && c.Status == ClaimStatus.Paid && (string.IsNullOrWhiteSpace(c.PvNo) || c.PayoutDate == null))
                AddIssue(ValidationSeverity.Warning, string.IsNullOrWhiteSpace(c.PvNo) ? HdrPvNo : HdrPayoutDate,
                    "Status is 'Paid' but 'PV No' / 'Payout Date' is empty.");
        }
    }

    // =========================================================================
    // 5. READ-ONLY CLAIM TYPES TABLE (mirrored from SQL Accounting)
    // =========================================================================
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
            foreach (var sheet in ClaimSheets)
            {
                try { table = ((dynamic)ws).ListObjects[sheet.TableName]; } catch { table = null; }
                if (table != null) break;
            }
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
        var syncedEdits = new List<string>();
        var payrollLockedEdits = new List<string>();
        var syncedRows = new HashSet<int>();
        bool approvedSupplier = false, approvedPetty = false;
        try
        {
            using var _ = SheetOperations.Freeze();

            dynamic ws = wsObj;
            wbObj = (object)ws.Parent;
            ClaimSheet? editedSheet = null;
            object? table = null;
            foreach (var sheet in ClaimSheets)
            {
                try { table = ws.ListObjects[sheet.TableName]; } catch { table = null; }
                if (table != null) { editedSheet = sheet; break; }
            }
            if (table == null || editedSheet == null) return;
            SheetTableGrid? grid = SheetTableGrid.Read(table);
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

            int typeCol = grid.Col(HdrClaimType), projectCol = grid.Col(HdrProjectId), glCol = grid.Col(HdrGlCode);
            int amtCol = grid.Col(HdrAmount), taxCodeCol = grid.Col(HdrTaxCode), taxAmtCol = grid.Col(HdrTaxAmount);
            int statusCol = grid.Col(HdrStatus);
            int revCol = grid.Col(HdrReviewStatus);
            int apprCol = grid.Col(HdrApproved);                       // legacy tick-box fallback
            int apprByCol = grid.Col(HdrReviewedBy) > 0 ? grid.Col(HdrReviewedBy) : grid.Col(HdrApprovedBy);
            int apprDateCol = grid.Col(HdrReviewedAt) > 0 ? grid.Col(HdrReviewedAt) : grid.Col(HdrApprovedDate);
            int srcCol = grid.Col(HdrSource);

            bool statusChanged = changedHeaders.Contains(HdrStatus);
            bool approvedChanged = changedHeaders.Contains(HdrReviewStatus) || changedHeaders.Contains(HdrApproved);
            int flowCol = grid.Col(HdrFlowType);
            int pmCol = grid.Col(HdrPaymentAccount);
            bool pmChanged = changedHeaders.Contains(HdrPaymentAccount);
            bool glCodeChanged = changedHeaders.Contains(HdrGlCode);
            bool typeChanged = changedHeaders.Contains(HdrClaimType);
            bool plateChanged = changedHeaders.Contains(HdrProjectId);
            int projectNameCol = grid.Col(HdrProjectName), descCol = grid.Col(HdrDescription);
            bool descChanged = changedHeaders.Contains(HdrDescription);
            bool projectNameChanged = changedHeaders.Contains(HdrProjectName);
            bool taxChanged = changedHeaders.Contains(HdrTaxCode) || changedHeaders.Contains(HdrAmount);

            if (changedHeaders.Any(h => !string.Equals(h, HdrRemarks, StringComparison.OrdinalIgnoreCase) && !string.Equals(h, HdrCompany, StringComparison.OrdinalIgnoreCase)))
            {
                int pvCol = grid.Col(HdrPvNo), idCol = grid.Col(HdrClaimId);
                static object? DateVal(DateOnly? d) => d.HasValue && d.Value.Year > 1900 ? (object)d.Value.ToDateTime(TimeOnly.MinValue).ToOADate() : null;
                static object? TextVal(string? s) => string.IsNullOrWhiteSpace(s) ? null : s;

                // Duplicate Claim IDs must never receive a baseline clone from the original synced claim.
                var idCounts = new Dictionary<long, int>();
                if (idCol > 0)
                {
                    for (int r = 1; r <= grid.RowCount; r++)
                    {
                        long gid = TableMapper.ConvertValue(grid.Raw(r, idCol), typeof(long)) is long g ? g : 0L;
                        if (gid > 0) idCounts[gid] = idCounts.TryGetValue(gid, out int n) ? n + 1 : 1;
                    }
                }

                foreach (int r in changedRows)
                {
                    string pvNo = grid.Text(r, pvCol), source = grid.Text(r, srcCol);
                    long claimId = TableMapper.ConvertValue(grid.Raw(r, idCol), typeof(long)) is long id ? id : 0L;
                    bool isDuplicateId = claimId > 0 && idCounts.TryGetValue(claimId, out int dupCount) && dupCount > 1;
                    ClaimRecord? baseline = ServerSyncCommands.TryGetBaselineClaim(claimId);
                    bool isSynced = (baseline != null && ServerSyncCommands.IsClaimSyncedToErp(baseline))
                        || string.Equals(source, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase)
                        || ServerSyncCommands.IsPvSyncedInErp(pvNo);
                    bool isPayLocked = baseline != null && ServerSyncCommands.IsClaimLockedByPayroll(baseline);
                    if (!isSynced && !isPayLocked) continue;

                    // Open AP_PI invoices: only ERP-owned columns are reverted; Status / Project / Remarks / Claim Type / GL Code stay editable; Approval is auto-set by SQL Accounting and locked.
                    bool openAp = !isPayLocked && baseline != null && baseline.IsOpenErpInvoice && !ServerSyncCommands.IsPvSyncedInErp(baseline.PvNo);
                    if (openAp)
                    {
                        var editable = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                            { HdrStatus, HdrProjectId, HdrProjectName, HdrCompany, HdrRemarks, HdrClaimType, HdrGlCode };
                        if (!changedHeaders.Any(h => !editable.Contains(h))) continue;
                    }

                    if (!openAp) syncedRows.Add(r);
                    string pv = !string.IsNullOrWhiteSpace(baseline?.PvNo) ? baseline!.PvNo.Trim() : pvNo;
                    string pvSuffix = pv.Length == 0 ? string.Empty
                        : pv.StartsWith("PV", StringComparison.OrdinalIgnoreCase) ? $" ({pv})" : $" (PV {pv})";
                    if (isPayLocked)
                        payrollLockedEdits.Add((claimId > 0 ? $"Claim {claimId}" : $"Row {grid.FirstRow + r - 1}") + $" (Payroll Run #{baseline!.SettledPayrollRunId})");
                    else
                        syncedEdits.Add((claimId > 0 ? $"Claim {claimId}" : $"Row {grid.FirstRow + r - 1}") + pvSuffix);

                    if (baseline == null || isDuplicateId) continue;
                    void Put(string header, object? value)
                    {
                        int c = grid.Col(header);
                        if (c > 0) grid.Set(r, c, value);
                    }
                    Put("Receipt Date", DateVal(baseline.ReceiptDate));
                    if (!openAp)
                    {
                        Put(HdrProjectId, TextVal(baseline.ProjectId));
                        Put(HdrProjectName, TextVal(baseline.ProjectName));
                        Put(HdrPaymentAccount, TextVal(baseline.PaymentAccount));
                    }
                    Put("Staff ID", (double)baseline.StaffId);
                    Put("Staff Name", TextVal(baseline.StaffName));
                    Put("Other Staffs", TextVal(baseline.OtherStaffs));
                    if (!openAp)
                    {
                        Put(HdrClaimType, TextVal(baseline.ClaimType));
                        Put(HdrGlCode, TextVal(baseline.ResolvedGlCode));
                    }
                    Put("Description", TextVal(baseline.Description));
                    Put("Vendor / Merchant", TextVal(baseline.VendorName));
                    Put("Receipt / Inv No", TextVal(baseline.ReceiptNo));
                    Put(HdrAmount, (double)baseline.Amount);
                    Put(HdrTaxCode, TextVal(baseline.TaxCode));
                    Put(HdrTaxAmount, (double)baseline.TaxAmount);
                    if (!openAp) Put(HdrStatus, baseline.Status.ToString());
                    Put(HdrPvNo, TextVal(baseline.PvNo));
                    Put("Payout Date", DateVal(baseline.PayoutDate));
                    Put(HdrReviewStatus, baseline.ReviewStatus.ToString());
                    Put(HdrReviewReason, TextVal(baseline.ReviewReason));
                    Put(HdrReviewedBy, TextVal(baseline.ReviewedBy));
                    Put(HdrReviewedAt, baseline.ReviewedAt.HasValue ? baseline.ReviewedAt.Value.ToOADate() : null);
                    Put(HdrApproved, baseline.IsApproved);
                    Put(HdrApprovedBy, TextVal(baseline.ApprovedBy));
                    Put(HdrApprovedDate, DateVal(baseline.ApprovedDate));
                    Put(HdrSource, TextVal(baseline.SubmittedVia));
                    Put(HdrFlowType, TextVal(baseline.FlowType));
                    Put(HdrDueDate, DateVal(baseline.DueDate));
                    Put("Payroll Pay Code", TextVal(baseline.PayrollPayCode));
                }
            }

            var autoCells = new List<(int Row, int Col)>();
            foreach (int r in changedRows)
            {
                if (syncedRows.Contains(r)) continue;

                if (ReferenceEquals(editedSheet, OutSheet) && pmCol > 0 && !pmChanged && grid.Text(r, pmCol).Length == 0)
                {
                    string flowText0 = flowCol > 0 ? grid.Text(r, flowCol).Trim() : string.Empty;
                    string statusText0 = statusCol > 0 ? grid.Text(r, statusCol).Trim() : string.Empty;
                    bool flowOk = flowText0.Length == 0 || string.Equals(flowText0, ClaimFlowTypes.PettyCash, StringComparison.OrdinalIgnoreCase);
                    bool statusOk = statusText0.Length == 0
                        || string.Equals(statusText0, "Draft", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(statusText0, "Pending_Approval", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(statusText0, "Approved", StringComparison.OrdinalIgnoreCase);
                    if (flowOk && statusOk)
                    {
                        grid.Set(r, pmCol, ServerSyncCommands.DefaultPaymentAccountName);
                        autoCells.Add((r, pmCol));
                    }
                }

                bool rowProjectChanged = plateChanged || projectNameChanged;
                if (descChanged && descCol > 0 && projectCol > 0 && grid.Text(r, projectCol).Length == 0)
                {
                    string matched = ServerSyncCommands.TryMatchProjectFromDescription(grid.Text(r, descCol));
                    if (matched.Length > 0)
                    {
                        grid.Set(r, projectCol, matched);
                        autoCells.Add((r, projectCol));
                        if (projectNameCol > 0) grid.Set(r, projectNameCol, ServerSyncCommands.ProjectNameOf(matched) is { Length: > 0 } pn ? pn : null);
                        rowProjectChanged = true;
                    }
                }
                else if (plateChanged && projectCol > 0 && projectNameCol > 0)
                {
                    string code = RowDelta.NormUpperKey(grid.Text(r, projectCol));
                    grid.Set(r, projectNameCol, ServerSyncCommands.ProjectNameOf(code) is { Length: > 0 } pn2 ? pn2 : null);
                }

                // Project Code changed and Company still blank: default Company from the project's internal company.
                int companyCol = grid.Col(HdrCompany);
                if (plateChanged && companyCol > 0 && projectCol > 0 && grid.Text(r, companyCol).Length == 0)
                {
                    string co = ServerSyncCommands.CompanyOfProject(grid.Text(r, projectCol));
                    if (co.Length > 0)
                    {
                        grid.Set(r, companyCol, co);
                        autoCells.Add((r, companyCol));
                    }
                }

                if ((glCodeChanged || typeChanged || rowProjectChanged) && typeCol > 0 && glCol > 0)
                {
                    string curGl = grid.Text(r, glCol);
                    string curType = grid.Text(r, typeCol);
                    string plate = projectCol > 0 ? ServerSyncCommands.VehiclePlateOf(grid.Text(r, projectCol)) : string.Empty;
                    if (plate.Length == 0)
                    {
                        long rowClaimId = TableMapper.ConvertValue(grid.Raw(r, grid.Col(HdrClaimId)), typeof(long)) is long rid ? rid : 0L;
                        if (rowClaimId > 0 && ServerSyncCommands.TryGetBaselineClaim(rowClaimId) is { IsFromSqlAccounting: true } erpBl)
                            plate = erpBl.VehiclePlate ?? string.Empty;
                    }
                    string? newGl = null, newType = null;
                    bool typeAutoInferred = false;

                    if (typeChanged && curType.Length == 0 && !(glCodeChanged && curGl.Length > 0))
                    {
                        newGl = string.Empty;
                    }
                    else if (glCodeChanged && curGl.Length == 0 && !(typeChanged && curType.Length > 0))
                    {
                        newType = string.Empty;
                    }
                    else if (typeChanged && curType.Length > 0)
                    {
                        // Clean description (keep the current GL Code when it is one of the duplicates), legacy "code - desc", or bare code.
                        var t = ServerSyncCommands.FindClaimTypeByDescription(curType, curGl) ?? ServerSyncCommands.FindClaimType(curType);
                        if (t != null)
                        {
                            newType = t.Description;
                            // Explicit vehicle sub-account pick stays as-is unless a plate/parent re-resolve applies.
                            newGl = plate.Length > 0 || t.RequiresVehiclePlate
                                ? ServerDispatcher.ResolveVehicleGlCode(t.GlCode, plate, vehicleGl).ResolvedCode
                                : t.GlCode;
                        }
                    }
                    else if (glCodeChanged)
                    {
                        var t = ServerSyncCommands.FindClaimType(curGl);
                        if (t != null)
                        {
                            newType = t.Description;
                            newGl = plate.Length > 0 || t.RequiresVehiclePlate
                                ? ServerDispatcher.ResolveVehicleGlCode(t.GlCode, plate, vehicleGl).ResolvedCode
                                : t.GlCode;
                        }
                    }
                    else if (rowProjectChanged)
                    {
                        string parent = curGl.Length > 0
                            ? ServerDispatcher.ResolveParentGlCode(curGl, vehicleGl)
                            : (ServerSyncCommands.FindClaimTypeByDescription(curType)?.GlCode ?? string.Empty);

                        // Vehicle internal project with no GL/type yet: auto-target the matching parent account.
                        if (plate.Length > 0 && curGl.Length == 0 && curType.Length == 0)
                        {
                            string autoParent = ServerSyncCommands.ProjectTypeOf(grid.Text(r, projectCol)) switch
                            {
                                "Vehicle_Maintenance" or "Vehicle_Service" => FirebirdAccountingService.VehicleRepairGlCode,
                                "Vehicle_Renewal" or "Vehicle_Inspection" => FirebirdAccountingService.VehicleUpkeepGlCode,
                                _ => string.Empty
                            };
                            if (autoParent.Length > 0 && ServerSyncCommands.FindClaimType(autoParent) is { } autoType)
                            {
                                newType = autoType.Description;
                                typeAutoInferred = true;
                                newGl = ServerDispatcher.ResolveVehicleGlCode(autoParent, plate, vehicleGl).ResolvedCode;
                                parent = string.Empty;
                            }
                        }
                        if (parent.Length > 0 && plate.Length > 0)
                            newGl = ServerDispatcher.ResolveVehicleGlCode(parent, plate, vehicleGl).ResolvedCode;
                        else if (parent.Length > 0 && ServerSyncCommands.FindClaimType(parent) is { RequiresVehiclePlate: true })
                            newGl = ServerDispatcher.ResolveVehicleGlCode(parent, plate, vehicleGl).ResolvedCode;
                    }

                    if (newType != null && !string.Equals(newType, curType, StringComparison.Ordinal))
                    {
                        grid.Set(r, typeCol, newType);
                        if (typeAutoInferred) autoCells.Add((r, typeCol));
                    }
                    if (newGl != null && !string.Equals(newGl, curGl, StringComparison.Ordinal)) grid.Set(r, glCol, newGl);
                }

                if (taxChanged && taxCodeCol > 0 && taxAmtCol > 0)
                {
                    string taxCode = grid.Text(r, taxCodeCol);
                    if (taxCode.Length == 0)
                        grid.Set(r, taxAmtCol, 0d);
                    else if (string.Equals(taxCode, Sst8TaxCode, StringComparison.OrdinalIgnoreCase) && amtCol > 0)
                        grid.Set(r, taxAmtCol, (double)Math.Round(grid.Decimal(r, amtCol) * Sst8Rate, 2, MidpointRounding.AwayFromZero));
                }

                // Approval stamp (tick-box): ticked fills empty Approved By / Date; unticked clears them.
                bool fromSqlAcc = srcCol > 0 && string.Equals(grid.Text(r, srcCol), ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase);
                if (approvedChanged && (revCol > 0 || apprCol > 0) && !fromSqlAcc)
                {
                    bool ticked = revCol > 0
                        ? IsApprovedReviewText(grid.Text(r, revCol))
                        : TableMapper.ConvertValue(grid.Raw(r, apprCol), typeof(bool)) is true;
                    bool rejectedByReview = revCol > 0 && IsRejectedReviewText(grid.Text(r, revCol));
                    if (rejectedByReview)
                    {
                        if (apprByCol > 0 && grid.Text(r, apprByCol).Length == 0) grid.Set(r, apprByCol, AuthContext.ResolvedUsername);
                        if (apprDateCol > 0 && grid.Text(r, apprDateCol).Length == 0)
                            grid.Set(r, apprDateCol, revCol > 0 && grid.Col(HdrReviewedAt) > 0 ? DateTime.Now.ToOADate() : DateTime.Today.ToOADate());
                    }
                    else if (ticked)
                    {
                        string flowText = flowCol > 0 ? grid.Text(r, flowCol).Trim() : string.Empty;
                        if (string.Equals(flowText, ClaimFlowTypes.SupplierPayment, StringComparison.OrdinalIgnoreCase)) approvedSupplier = true;
                        else if (flowText.Length == 0 || string.Equals(flowText, ClaimFlowTypes.PettyCash, StringComparison.OrdinalIgnoreCase)) approvedPetty = true;
                        if (apprByCol > 0 && grid.Text(r, apprByCol).Length == 0) grid.Set(r, apprByCol, AuthContext.ResolvedUsername);
                        if (apprDateCol > 0 && grid.Text(r, apprDateCol).Length == 0)
                            grid.Set(r, apprDateCol, revCol > 0 && grid.Col(HdrReviewedAt) > 0 ? DateTime.Now.ToOADate() : DateTime.Today.ToOADate());
                    }
                    else
                    {
                        if (apprByCol > 0) grid.Set(r, apprByCol, null);
                        if (apprDateCol > 0) grid.Set(r, apprDateCol, null);
                    }
                }

                // Legacy Status 'Rejected' folds into Review Status 'Rejected'.
                if (!fromSqlAcc && statusChanged && statusCol > 0 && Enum.TryParse<ClaimStatus>(grid.Text(r, statusCol), ignoreCase: true, out var status)
                    && status == ClaimStatus.Rejected)
                {
                    if (revCol > 0) grid.Set(r, revCol, nameof(ReviewStatus.Rejected));
                    else if (apprCol > 0) grid.Set(r, apprCol, false);
                    if (apprByCol > 0 && grid.Text(r, apprByCol).Length == 0) grid.Set(r, apprByCol, revCol > 0 ? AuthContext.ResolvedUsername : null);
                    if (revCol <= 0 && apprDateCol > 0) grid.Set(r, apprDateCol, null);
                }
            }

            grid.WriteDirtyColumns(wsObj);
            foreach (var (ar, ac) in autoCells)
            {
                try { RuleEvaluator.MarkAutoDefaulted(grid.Cell(ar, ac)); } catch { }
            }
            summarySource = grid.ToClaims(editedSheet);
            // The summary always covers every claims sheet: add the sibling sheets' rows.
            foreach (var sibling in ClaimSheets)
            {
                if (ReferenceEquals(sibling, editedSheet)) continue;
                SheetTableGrid? siblingGrid = ReadSheetTableGrid(wbObj, sibling);
                if (siblingGrid != null) summarySource.AddRange(siblingGrid.ToClaims(sibling));
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Claim auto-fill failed", ex);
        }
        finally
        {
            _isAutoFilling = false;
        }

        if (approvedSupplier)
            SheetOperations.ShowStatusConfirmation("Approved — settle via Supplier Payment in SQL Accounting (Status will auto-update to Paid on next sync).");
        else if (approvedPetty)
            SheetOperations.ShowStatusConfirmation("Approved — pick a 'PV No' and press 'Save to System' (Ctrl+S); you will be asked to confirm the SQL Accounting sync.");

        if (syncedEdits.Count > 0)
        {
            string list = string.Join("\n", syncedEdits.Take(15)) + (syncedEdits.Count > 15 ? Loc.T("claim.sync.alreadyMore", syncedEdits.Count - 15) : string.Empty);
            string msg = Loc.T("claim.sync.alreadyBody", list);
            IWin32Window? owner = ExcelOwnerWindow.TryCreate();
            if (owner != null) MessageBox.Show(owner, msg, Loc.T("claim.sync.alreadyTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else MessageBox.Show(msg, Loc.T("claim.sync.alreadyTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        if (payrollLockedEdits.Count > 0)
        {
            string plist = string.Join("\n", payrollLockedEdits.Take(15)) + (payrollLockedEdits.Count > 15 ? $"\n... and {payrollLockedEdits.Count - 15} more" : string.Empty);
            string pmsg = $"These staff claims are already settled in a Finalized Payroll Run and cannot be edited (except Remarks and files):\n\n{plist}\n\nVoid the payroll run on 'Payroll Runs' first if changes are required.";
            IWin32Window? powner = ExcelOwnerWindow.TryCreate();
            if (powner != null) MessageBox.Show(powner, pmsg, "Settled in Payroll", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else MessageBox.Show(pmsg, "Settled in Payroll", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        // ClaimsOutTable / ClaimsInTable edits refresh the Claim Summary sheet (own frozen scope).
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

        // Route each imported claim to its direction's sheet (Out -> Claims Out, In -> Claims In).
        var bySheet = ClaimSheets.ToDictionary(s => s, s => newClaims.Where(c => ReferenceEquals(SheetForClaim(c), s)).ToList());
        var sheetWs = new Dictionary<ClaimSheet, object>();
        foreach (var (sheet, list) in bySheet)
        {
            if (list.Count == 0) continue;
            object ws = SheetMapperHelper.ResolveSheetSafely(wb, sheet.Aliases, sheet.DefaultSheetName)
                ?? throw new InvalidOperationException($"Worksheet '{sheet.DefaultSheetName}' was not found in this workbook.");
            sheetWs[sheet] = ws;
        }

        ServerSyncCommands.EnsureLookupCaches();
        var summaryRows = new List<ClaimRecord>();
        _isAutoFilling = true;
        try
        {
            using (SheetOperations.Freeze())
            {
                foreach (var sheet in ClaimSheets)
                {
                    if (!sheetWs.TryGetValue(sheet, out object? wsObj))
                    {
                        // Untouched sibling sheet: only read it for the Claim Summary.
                        SheetTableGrid? siblingGrid = ReadSheetTableGrid(wb, sheet);
                        if (siblingGrid != null) summaryRows.AddRange(siblingGrid.ToClaims(sheet));
                        continue;
                    }

                    dynamic ws = wsObj;
                    var rows = TableMapper.ExtractFromTable<ClaimRecord>(wsObj, sheet.TableName)
                        .Where(c => c.ClaimId > 0 || c.StaffId > 0 || c.Amount != 0m
                                    || !string.IsNullOrWhiteSpace(c.ProjectId) || !string.IsNullOrWhiteSpace(c.ClaimType)
                                    || !string.IsNullOrWhiteSpace(c.Description))
                        .ToList();
                    foreach (var c in rows)
                    {
                        StampSheetDirection(c, sheet);
                        NormalizeClaim(c);
                    }

                    foreach (var c in bySheet[sheet])
                    {
                        StampSheetDirection(c, sheet);
                        c.TotalAmount = c.Amount + c.TaxAmount;
                    }
                    rows.InsertRange(0, bySheet[sheet]);

                    TableMapper.PopulateTableSafe<ClaimRecord>(wsObj, sheet.TableName, rows);
                    try
                    {
                        dynamic table = ws.ListObjects[sheet.TableName];
                        SKSB_App.Core.RuntimeUI.RuleEngine.RuleEvaluator.EvaluateAndHealTable(ws, table);
                    }
                    catch (Exception ex)
                    {
                        AppLogger.Warn($"[ClaimManager] Heal after receipt import failed on '{sheet.TableName}': {ex.Message}");
                    }
                    ClaimFilesCoordinator.StyleReceiptColumn(ws, sheet.TableName);
                    summaryRows.AddRange(rows);
                    AppLogger.Info($"[ClaimManager] Inserted {bySheet[sheet].Count} imported claim(s) into '{sheet.TableName}'.");
                }
            }
        }
        finally
        {
            _isAutoFilling = false;
        }

        RefreshClaimSummary(wb, summaryRows);
        return newClaims.Count;
    }

    // =========================================================================
    // 6b'. SPLIT ACTIVE CLAIM (macro thread)
    // =========================================================================
    /// <summary>Splits the active unsynced claim row into 2..N lines that share its file(s). Must run on the macro thread.</summary>
    internal static void RunSplitActiveClaim()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            dynamic? cell = xlApp.ActiveCell;
            dynamic? table = null;
            try { table = cell?.ListObject; } catch { }
            ClaimSheet? sheet = table == null ? null : SheetForTable(Convert.ToString((object)table.Name));
            if (wb == null || cell == null || table == null || sheet == null)
            {
                SheetOperations.ShowStatusConfirmation("Select a claim row in Claims Out / Claims In first.");
                return;
            }

            SheetTableGrid? grid = SheetTableGrid.Read((object)table);
            int r = grid == null ? 0 : Convert.ToInt32((object)cell.Row) - grid.FirstRow + 1;
            if (grid == null || r < 1 || r > grid.RowCount)
            {
                SheetOperations.ShowStatusConfirmation("Select a claim row in Claims Out / Claims In first.");
                return;
            }

            ServerSyncCommands.EnsureLookupCaches();
            long claimId = TableMapper.ConvertValue(grid.Raw(r, grid.Col(HdrClaimId)), typeof(long)) is long l ? l : 0;
            ClaimRecord? baseline = claimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(claimId) : null;
            DateOnly? Date(string h) => TableMapper.ConvertValue(grid.Raw(r, grid.Col(h)), typeof(DateOnly)) is DateOnly d && d.Year > 1900 ? d : null;

            var orig = baseline != null ? baseline with { } : new ClaimRecord();
            orig.ClaimId = claimId;
            orig.Direction = sheet.Direction;
            string flow = grid.Text(r, grid.Col(HdrFlowType));
            if (flow.Length > 0) orig.FlowType = flow;
            orig.ReceiptDate = Date(HdrReceiptDate);
            orig.DueDate = Date(HdrDueDate);
            orig.ProjectId = RowDelta.NormUpperKey(grid.Text(r, grid.Col(HdrProjectId)));
            orig.ProjectName = grid.Text(r, grid.Col(HdrProjectName));
            orig.StaffId = TableMapper.ConvertValue(grid.Raw(r, grid.Col(HdrStaffId)), typeof(long)) is long sid ? sid : 0;
            orig.StaffName = grid.Text(r, grid.Col("Staff Name"));
            orig.OtherStaffs = grid.Text(r, grid.Col("Other Staffs"));
            orig.ResolvedGlCode = grid.Text(r, grid.Col(HdrGlCode));
            orig.ClaimType = grid.Text(r, grid.Col(HdrClaimType));
            orig.Description = grid.Text(r, grid.Col(HdrDescription));
            orig.VendorName = grid.Text(r, grid.Col(HdrVendor));
            orig.ReceiptNo = grid.Text(r, grid.Col("Receipt / Inv No"));
            orig.Amount = grid.Decimal(r, grid.Col(HdrAmount));
            orig.TaxCode = grid.Text(r, grid.Col(HdrTaxCode));
            orig.TaxAmount = grid.Decimal(r, grid.Col(HdrTaxAmount));
            orig.TotalAmount = orig.Amount + orig.TaxAmount;
            orig.Status = Enum.TryParse<ClaimStatus>(grid.Text(r, grid.Col(HdrStatus)), ignoreCase: true, out var st) ? st : ClaimStatus.Pending_Approval;
            orig.PvNo = grid.Text(r, grid.Col(HdrPvNo));
            orig.PaymentAccount = grid.Text(r, grid.Col(HdrPaymentAccount));
            orig.ReceiptFileDisplay = grid.Text(r, grid.Col(ClaimFilesCoordinator.ReceiptHeader));
            string source = grid.Text(r, grid.Col(HdrSource));
            if (source.Length > 0 && baseline == null) orig.SubmittedVia = source;
            ClaimFilesCoordinator.RestoreServerFields(orig);

            bool synced = (baseline != null && ServerSyncCommands.IsClaimSyncedToErp(baseline))
                || string.Equals(source, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase)
                || (orig.PvNo.Length > 0 && ServerSyncCommands.IsPvSyncedInErp(orig.PvNo));
            if (synced)
            {
                SheetOperations.ShowStatusConfirmation("This record is already synced to SQL Accounting; it cannot be split here.");
                return;
            }
            if (orig.Amount == 0m)
            {
                SheetOperations.ShowStatusConfirmation("Enter an Amount on this row before splitting it.");
                return;
            }

            string oldSig = ClaimFilesCoordinator.SignatureOf(orig);
            SheetOperations.UnfreezeForModal();
            using var dlg = new ClaimSplitDialog(orig);
            if (dlg.ShowDialog() != DialogResult.OK || dlg.SplitRecords.Count < 2) return;
            var lines = dlg.SplitRecords;

            var accounts = ServerSyncCommands.CurrentVehicleGlAccounts;
            foreach (var c in lines)
            {
                c.ProjectName = ServerSyncCommands.ProjectNameOf(c.ProjectId);
                var t = ServerSyncCommands.FindClaimType(c.ResolvedGlCode);
                if (t == null) continue;
                c.ResolvedGlCode = ServerDispatcher.ResolveVehicleGlCode(t.GlCode, ServerSyncCommands.VehiclePlateOf(c.ProjectId), accounts).ResolvedCode;
                c.ClaimType = t.Description;
            }

            // Files to share with the new lines (captured before the original's signature changes).
            var serverFiles = claimId > 0 ? ClaimFilesCoordinator.GetServerFiles(claimId).ToList() : new List<ClaimFileLink>();
            var existingQueued = claimId > 0 ? new List<ClaimFileLink>() : ClaimFilesCoordinator.GetPendingExistingFor(oldSig).ToList();
            var localPending = ClaimFilesCoordinator.GetPendingFor(claimId, claimId <= 0 ? oldSig : null).ToList();

            var first = lines[0];
            using (SheetOperations.Freeze((object)xlApp))
            {
                _isAutoFilling = true;
                try
                {
                    grid.Set(r, grid.Col(HdrProjectId), first.ProjectId);
                    grid.Set(r, grid.Col(HdrProjectName), first.ProjectName);
                    grid.Set(r, grid.Col(HdrGlCode), first.ResolvedGlCode);
                    grid.Set(r, grid.Col(HdrClaimType), first.ClaimType);
                    grid.Set(r, grid.Col(HdrDescription), first.Description);
                    grid.Set(r, grid.Col(HdrAmount), (double)first.Amount);
                    grid.Set(r, grid.Col(HdrTaxCode), first.TaxCode);
                    grid.Set(r, grid.Col(HdrTaxAmount), (double)first.TaxAmount);
                    grid.WriteDirtyColumns((object)sheetWorksheetOf(table));
                }
                finally { _isAutoFilling = false; }
            }

            if (claimId <= 0) ClaimFilesCoordinator.RekeyPendingForNewClaim(oldSig, first);

            var newLines = lines.Skip(1).ToList();
            foreach (var line in newLines)
            {
                var shared = serverFiles.Concat(existingQueued).ToList();
                if (shared.Count > 0) ClaimFilesCoordinator.QueueExistingFilesForNewClaim(line, shared);
                foreach (var p in localPending)
                    ClaimFilesCoordinator.QueueForNewClaim(line, p.LocalPath, p.Source, p.DocType);
                line.ReceiptFileDisplay = ClaimFilesCoordinator.DisplayFor(line);
            }

            InsertImportedClaims(newLines);
            SheetOperations.ShowStatusConfirmation($"Claim split into {lines.Count} lines. Review and press 'Save to System' (Ctrl+S) to commit.");
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Split claim failed", ex);
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(Loc.T("claim.sheet.splitFailed", ex.Message), Loc.T("claim.sheet.splitTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static object sheetWorksheetOf(dynamic table) => table.Parent;

    // =========================================================================
    // 6c. SURGICAL POST-SAVE PATCH (macro thread)
    // =========================================================================
    /// <summary>
    /// Writes the server-assigned / server-derived fields of just-saved claims back into their existing ClaimsOutTable /
    /// ClaimsInTable rows (Claim ID, Resolved GL Code, Approved By / Date, Source, Claim Files) without repopulating.
    /// Returns false when any claim cannot be matched unambiguously to a row on its sheet (caller falls back to a full populate).
    /// </summary>
    internal static bool PatchSavedClaimsInSheet(IReadOnlyList<ClaimRecord> touchedClaims)
    {
        if (touchedClaims == null || touchedClaims.Count == 0) return true;

        object? wbObj = null;
        _isAutoFilling = true;
        try
        {
            using var _ = SheetOperations.Freeze();

            dynamic xlApp = ExcelDnaUtil.Application;
            wbObj = xlApp.ActiveWorkbook;
            if (wbObj == null) return false;

            foreach (var sheet in ClaimSheets)
            {
                var forSheet = touchedClaims.Where(c => ReferenceEquals(SheetForClaim(c), sheet)).ToList();
                if (forSheet.Count == 0) continue;
                if (!PatchSavedClaimsInTable(wbObj, sheet, forSheet)) return false;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Surgical post-save patch failed, falling back to full populate: {ex.Message}");
            return false;
        }
        finally
        {
            _isAutoFilling = false;
        }

        UpsertSummaryCacheAndRefresh(wbObj!, touchedClaims);
        return true;
    }

    /// <summary>Patches one claims sheet's table (caller owns the frozen scope and the auto-fill guard).</summary>
    private static bool PatchSavedClaimsInTable(object wbObj, ClaimSheet sheet, IReadOnlyList<ClaimRecord> touchedClaims)
    {
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
            if (ws == null) return false;
            object? table = null;
            try { table = ws.ListObjects[sheet.TableName]; } catch { }
            if (table == null) return false;
            SheetTableGrid? grid = SheetTableGrid.Read(table);
            if (grid == null) return false;

            int idCol = grid.Col(HdrClaimId);
            if (idCol <= 0) return false;
            int glCol = grid.Col(HdrGlCode), apprByCol = grid.Col(HdrApprovedBy), apprDateCol = grid.Col(HdrApprovedDate);
            int srcCol = grid.Col(HdrSource);
            int revCol = grid.Col(HdrReviewStatus), revReasonCol = grid.Col(HdrReviewReason), revByCol = grid.Col(HdrReviewedBy), revAtCol = grid.Col(HdrReviewedAt);
            int apprCol = grid.Col(HdrApproved), statusCol = grid.Col(HdrStatus), pvCol = grid.Col(HdrPvNo), payoutCol = grid.Col(HdrPayoutDate);
            int fileCol = grid.Col(ClaimFilesCoordinator.ReceiptHeader);
            if (fileCol <= 0) fileCol = grid.Col(ClaimFilesCoordinator.LegacyReceiptHeader);
            int dateCol = grid.Col(HdrReceiptDate), projCol = grid.Col(HdrProjectId), staffCol = grid.Col(HdrStaffId);
            int projNameCol = grid.Col(HdrProjectName);
            int companyCol = grid.Col(HdrCompany);
            int remarksCol = grid.Col(HdrRemarks);
            int typeCol = grid.Col(HdrClaimType), amtCol = grid.Col(HdrAmount), recNoCol = grid.Col("Receipt / Inv No");

            // Existing Claim ID -> grid row; blank-ID data rows (in sheet order) with their signatures.
            var existingRowById = new Dictionary<long, int>();
            var duplicateIds = new HashSet<long>();
            var blankRows = new List<(int Row, string Signature)>();
            for (int r = 1; r <= grid.RowCount; r++)
            {
                long id = TableMapper.ConvertValue(grid.Raw(r, idCol), typeof(long)) is long l ? l : 0L;
                if (id > 0)
                {
                    if (!existingRowById.TryAdd(id, r)) duplicateIds.Add(id);
                    continue;
                }
                bool any = false;
                for (int c = 1; c <= grid.ColCount && !any; c++)
                {
                    string t = grid.Text(r, c);
                    if (t.Length > 0 && t is not ("-" or "—" or "0" or "0.00")) any = true;
                }
                if (!any) continue;
                var probe = new ClaimRecord
                {
                    ReceiptDate = TableMapper.ConvertValue(grid.Raw(r, dateCol), typeof(DateOnly)) is DateOnly d && d.Year > 1900 ? d : null,
                    ProjectId = RowDelta.NormUpperKey(grid.Text(r, projCol)),
                    StaffId = TableMapper.ConvertValue(grid.Raw(r, staffCol), typeof(long)) is long s ? s : 0L,
                    ClaimType = grid.Text(r, typeCol),
                    ResolvedGlCode = glCol > 0 ? grid.Text(r, glCol) : string.Empty,
                    Amount = grid.Decimal(r, amtCol),
                    ReceiptNo = grid.Text(r, recNoCol)
                };
                blankRows.Add((r, ClaimFilesCoordinator.SignatureOf(probe)));
            }

            // Match touched claims to rows: by Claim ID, then signature (order among equal signatures), then order.
            var matches = new List<(int Row, ClaimRecord Claim)>();
            var pending = new List<ClaimRecord>();
            foreach (var c in touchedClaims.Where(c => c.ClaimId > 0).GroupBy(c => c.ClaimId).Select(g => g.Last()))
            {
                if (duplicateIds.Contains(c.ClaimId)) return false;
                if (existingRowById.TryGetValue(c.ClaimId, out int row)) matches.Add((row, c));
                else pending.Add(c);
            }

            var usedBlank = new HashSet<int>();
            var unmatched = new List<ClaimRecord>();
            foreach (var g in pending.OrderBy(c => c.ClaimId).GroupBy(c => ClaimFilesCoordinator.SignatureOf(c)))
            {
                var claimsForSig = g.ToList();
                var rowsForSig = blankRows.Where(b => b.Signature == g.Key).Select(b => b.Row).ToList();
                if (rowsForSig.Count == claimsForSig.Count)
                {
                    for (int i = 0; i < claimsForSig.Count; i++)
                    {
                        matches.Add((rowsForSig[i], claimsForSig[i]));
                        usedBlank.Add(rowsForSig[i]);
                    }
                }
                else unmatched.AddRange(claimsForSig);
            }
            if (unmatched.Count > 0)
            {
                var leftovers = blankRows.Where(b => !usedBlank.Contains(b.Row)).Select(b => b.Row).ToList();
                if (leftovers.Count != unmatched.Count) return false;
                var ordered = unmatched.OrderBy(c => c.ClaimId).ToList();
                for (int i = 0; i < ordered.Count; i++) matches.Add((leftovers[i], ordered[i]));
            }

            static object? DateVal(DateOnly? d) => d.HasValue && d.Value.Year > 1900 ? (object)d.Value.ToDateTime(TimeOnly.MinValue).ToOADate() : null;
            static object? TextVal(string? s) => string.IsNullOrWhiteSpace(s) ? null : s;

            var restyle = new List<(int Row, string Display)>();
            foreach (var (r, claim) in matches)
            {
                grid.Set(r, idCol, (double)claim.ClaimId);
                if (glCol > 0) grid.Set(r, glCol, TextVal(claim.ResolvedGlCode));
                if (projCol > 0 && grid.Text(r, projCol).Length == 0 && !string.IsNullOrWhiteSpace(claim.ProjectId))
                    grid.Set(r, projCol, claim.ProjectId);
                if (projNameCol > 0) grid.Set(r, projNameCol, TextVal(ServerSyncCommands.ProjectNameOf(claim.ProjectId)));
                if (companyCol > 0 && grid.Text(r, companyCol).Length == 0 && !string.IsNullOrWhiteSpace(claim.PayingCompany))
                    grid.Set(r, companyCol, claim.PayingCompany);
                if (typeCol > 0) grid.Set(r, typeCol, TextVal(claim.ClaimType));
                if (revCol > 0) grid.Set(r, revCol, claim.ReviewStatus.ToString());
                else if (apprCol > 0) grid.Set(r, apprCol, claim.IsApproved);
                if (revReasonCol > 0) grid.Set(r, revReasonCol, TextVal(claim.ReviewReason));
                if (revByCol > 0) grid.Set(r, revByCol, TextVal(claim.ReviewedBy));
                if (revAtCol > 0) grid.Set(r, revAtCol, claim.ReviewedAt.HasValue ? claim.ReviewedAt.Value.ToOADate() : null);
                if (statusCol > 0) grid.Set(r, statusCol, claim.Status.ToString());
                if (pvCol > 0) grid.Set(r, pvCol, TextVal(claim.PvNo));
                if (payoutCol > 0) grid.Set(r, payoutCol, DateVal(claim.PayoutDate));
                if (remarksCol > 0 && grid.Text(r, remarksCol) != (claim.Remarks ?? string.Empty)) grid.Set(r, remarksCol, TextVal(claim.Remarks));
                if (revByCol <= 0 && apprByCol > 0) grid.Set(r, apprByCol, TextVal(claim.ApprovedBy));
                if (revAtCol <= 0 && apprDateCol > 0) grid.Set(r, apprDateCol, DateVal(claim.ApprovedDate));
                if (srcCol > 0) grid.Set(r, srcCol, TextVal(claim.SubmittedVia));
                if (fileCol > 0)
                {
                    string display = ClaimFilesCoordinator.DisplayFor(claim);
                    if (!string.Equals(grid.Text(r, fileCol), display, StringComparison.Ordinal))
                    {
                        grid.Set(r, fileCol, TextVal(display));
                        restyle.Add((r, display));
                    }
                }
            }

            grid.WriteDirtyColumns((object)ws);

            foreach (var (r, display) in restyle)
            {
                try { FileButtonCellStyler.StyleSingleCell(grid.Cell(r, fileCol), ClaimFilesCoordinator.ClassifyCellLabel(display)); }
                catch (Exception ex) { AppLogger.Warn($"[ClaimManager] Claim Files cell restyle failed: {ex.Message}"); }
            }
            AppLogger.Info($"[ClaimManager] Surgical post-save patch on '{sheet.TableName}': {matches.Count} row(s) updated, {restyle.Count} file cell(s) restyled.");
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Surgical post-save patch on '{sheet.TableName}' failed: {ex.Message}");
            return false;
        }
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
    /// <summary>Lightweight records for the summary (no rule healing / validation); Direction comes from the sheet.</summary>
    internal static List<ClaimRecord> ToClaims(this SheetTableGrid grid, ClaimSheet sheet)
    {
        string direction = sheet.Direction;
        bool staffSheet = ReferenceEquals(sheet, StaffClaimsSheet);
        int date = grid.Col("Receipt Date"), proj = grid.Col(HdrProjectId), type = grid.Col(HdrClaimType), glc = grid.Col(HdrGlCode), amt = grid.Col(HdrAmount),
            tax = grid.Col(HdrTaxAmount), status = grid.Col("Status"), staff = grid.Col("Staff ID"), id = grid.Col("Claim ID"), flowCol = grid.Col(HdrFlowType),
            companyCol = grid.Col(HdrCompany);
        var list = new List<ClaimRecord>();
        for (int r = 1; r <= grid.RowCount; r++)
        {
            string claimType = grid.Text(r, type);
            string glCode = glc > 0 ? grid.Text(r, glc) : string.Empty;
            decimal amount = grid.Decimal(r, amt);
            if (claimType.Length == 0 && glCode.Length == 0 && amount == 0m) continue;
            string flowText = flowCol > 0 ? grid.Text(r, flowCol) : string.Empty;
            if (staffSheet && flowText.Length == 0) flowText = ClaimFlowTypes.StaffClaim;

            var c = new ClaimRecord
            {
                ClaimId = TableMapper.ConvertValue(grid.Raw(r, id), typeof(long)) is long l ? l : 0,
                ReceiptDate = TableMapper.ConvertValue(grid.Raw(r, date), typeof(DateOnly)) is DateOnly d && d.Year > 1900 ? d : null,
                ProjectId = RowDelta.NormUpperKey(grid.Text(r, proj)),
                StaffId = TableMapper.ConvertValue(grid.Raw(r, staff), typeof(long)) is long s ? s : 0,
                ClaimType = claimType,
                ResolvedGlCode = glCode,
                Amount = amount,
                TaxAmount = grid.Decimal(r, tax),
                Direction = direction,
                FlowType = flowText,
                PayingCompany = companyCol > 0 ? grid.Text(r, companyCol) : string.Empty,
                Status = Enum.TryParse<ClaimStatus>(grid.Text(r, status), ignoreCase: true, out var st) ? st : ClaimStatus.Pending_Approval
            };
            c.TotalAmount = c.Amount + c.TaxAmount;
            list.Add(c);
        }
        return list;
    }
}
