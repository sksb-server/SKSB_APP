namespace SKSB_App.ProjectManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.RuntimeUI.TableSort;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;
using System.Globalization;
using System.Text.RegularExpressions;

internal static partial class SheetMapper
{
    // =========================================================================
    // 1. SHEET / TABLE IDENTITY
    // =========================================================================
    public const string MasterSheetName = "General Projects";
    public const string MasterTableName = "GeneralProjectsTable";

    public const string GeneralTableName = "GeneralProjectsTable";
    public const string InternalTableName = "InternalProjectsTable";

    internal sealed record ProjectSheet(bool IsInternal, string[] Aliases, string DefaultSheetName, string TableName);

    /// <summary>
    /// General Projects carries every operational category (iJob / MWO / PVT / Other) in its 'Category' column;
    /// Internal Projects is the lightweight non-operational sheet (no Category / company / revenue columns).
    /// </summary>
    internal static readonly ProjectSheet GeneralSheet =
        new(false, new[] { "General Projects", "GeneralProjects", "General" }, "General Projects", GeneralTableName);

    internal static readonly ProjectSheet InternalSheet =
        new(true, new[] { "Internal Projects", "InternalProjects", "Internal" }, "Internal Projects", InternalTableName);

    internal static readonly ProjectSheet[] ProjectSheets = { GeneralSheet, InternalSheet };

    internal static readonly string[] MasterSheetAliases = GeneralSheet.Aliases;

    // =========================================================================
    // 2. DECLARATIVE WORKBOOK MAPPING (2 MASTER TABLES, NO CHILD TABLES)
    // =========================================================================
    private static readonly WorkbookMapping<ProjectRecord, string> Mapping = new()
    {
        MasterSheetAliases = MasterSheetAliases,
        MasterSheetName = MasterSheetName,
        MasterTableName = MasterTableName,
        EntityLabel = "project",
        MasterKeyLabel = "Project Code",
        MasterKeySelector = p => p.ProjectCode,
        KeyComparer = StringComparer.OrdinalIgnoreCase,
        IsValidKey = code => !string.IsNullOrWhiteSpace(code),

        // Both project tables are read / written by the module; primary-key uniqueness is then checked across them.
        CustomMasterExtractor = ExtractAllMasterTables,
        CustomMasterPopulator = PopulateAllMasterTables,

        OnPopulateAuxiliaryTables = (wb, masters) => { InitializeProjectSummaryContext((object)wb, masters); },

        RecalculateAfterPopulate = true,

        ExcludeValidationTables = new[] { "ProjectSummaryTable" },

        HealTableOrder = new[]
        {
            GeneralTableName,
            InternalTableName
        },

        AuditTitle = "Project Manager Populate Audit",
        MasterLabel = "Projects",
        InspectTables = new[]
        {
            GeneralTableName, InternalTableName
        }
    };

    // =========================================================================
    // 3. EXTRACT / POPULATE ENTRY POINTS
    // =========================================================================
    internal static (List<ProjectRecord>? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings) ExtractProjectRecordsWithDiagnostics()
    {
        var result = WorkbookMapper.ExtractMasterAndChildrenWithDiagnostics(Mapping);
        var (data, _, warnings) = result;
        if (data != null) StampReviewChanges(data);
        if (data != null)
            // can_approve rules (EditNoApprove / ApproveOnly); resets edited Approved projects to Pending.
            ServerSyncCommands.EnforceApprovalPermission(data, (_, msg) =>
                result.Errors.Add(new ValidationIssue(ValidationSeverity.Error, MasterSheetName, MasterTableName, 0, 0, "Review Status", msg)));
        if (data != null && !ServerEnvironment.IsOffline)
        {
            try { EnforceDraftUntilFile(data!, warnings); }
            catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Draft-until-file check skipped: {ex.Message}"); }
        }
        if (data != null)
        {
            try { WarnResetScheduleMode(data, warnings); }
            catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Schedule Mode check skipped: {ex.Message}"); }
        }
        if (data != null)
        {
            try { WarnMissingTypeOrSqlAccount(data, warnings); }
            catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Missing Type / SQL Account Project check skipped: {ex.Message}"); }
        }
        return result;
    }

    /// <summary>Stamps ReviewedBy / ReviewedAt on projects whose ReviewStatus differs from the saved baseline (or new rows entered non-Approved).</summary>
    private static void StampReviewChanges(List<ProjectRecord> data)
    {
        foreach (var p in data)
        {
            if (p == null || string.IsNullOrWhiteSpace(p.ProjectCode)) continue;
            bool changed = ServerSyncCommands.TryGetBaselineReview(p.ProjectCode, out var baseline)
                ? baseline != p.ReviewStatus
                : p.ReviewStatus != ReviewStatus.Approved;
            if (!changed) continue;
            p.ReviewedBy = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
            p.ReviewedAt = DateTime.UtcNow;
        }
    }

    private static void EnforceDraftUntilFile(List<ProjectRecord> data, List<ValidationIssue> warnings)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        object? wb = xlApp.ActiveWorkbook;
        foreach (var p in data)
        {
            if (string.IsNullOrWhiteSpace(p.ProjectCode)) continue;
            if (p.Category == ProjectCategory.Internal) continue;
            var st = p.ProjectDetails.Status;
            if (!ProjectStatusRules.RequiresUploadedFile(st)) continue;
            if (ProjectFilesCoordinator.GetTotalCount(p.ProjectCode) != 0
                || ProjectFilesCoordinator.HasAnyPendingUpload(p.ProjectCode)) continue;

            p.ProjectDetails.Status = ProjectStatus.Draft;

            var sheet = p.Category == ProjectCategory.Internal ? InternalSheet : GeneralSheet;
            int row = 0, col = 0;
            string sheetName = sheet.DefaultSheetName;
            if (wb != null && FindProjectCell(wb, sheet, p.ProjectCode, "Status", out string foundSheet, out row, out col))
                sheetName = foundSheet;

            warnings.Add(new ValidationIssue(ValidationSeverity.Warning, sheetName, sheet.TableName, row, col, "Status",
                $"Project '{p.ProjectCode}' has no uploaded file — Status was set to Draft and it will be saved locally on this PC as a personal Draft until a file is attached (or delete the row with Ctrl+Shift+D)."));
        }
    }

    private static void WarnResetScheduleMode(List<ProjectRecord> data, List<ValidationIssue> warnings)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        object? wb = xlApp.ActiveWorkbook;
        foreach (var p in data)
        {
            if (string.IsNullOrWhiteSpace(p.ProjectCode)) continue;
            if (p.ProjectDetails.ScheduleMode == ProjectScheduleMode.Off) continue;
            if (ProjectStatusRules.CanReopenFromScheduleMode(p.ProjectDetails.Status))
            {
                p.ProjectDetails.Status = ProjectStatus.Active;
                continue;
            }
            if (!ProjectStatusRules.ShouldResetScheduleMode(p.ProjectDetails.Status)) continue;

            var sheet = p.Category == ProjectCategory.Internal ? InternalSheet : GeneralSheet;
            int row = 0, col = 0;
            string sheetName = sheet.DefaultSheetName;
            if (wb != null && FindProjectCell(wb, sheet, p.ProjectCode, "Schedule Mode", out string foundSheet, out row, out col))
                sheetName = foundSheet;

            warnings.Add(new ValidationIssue(ValidationSeverity.Warning, sheetName, sheet.TableName, row, col, "Schedule Mode",
                $"Project '{p.ProjectCode}' has Status '{p.ProjectDetails.Status.ToString().Replace('_', ' ')}' — Schedule Mode '{p.ProjectDetails.ScheduleMode}' will be reset to Off on save. Change Status first (e.g. Active or Pending Schedule) if it needs scheduling."));
        }
    }

    private static void WarnMissingTypeOrSqlAccount(List<ProjectRecord> data, List<ValidationIssue> warnings)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        object? wb = xlApp.ActiveWorkbook;
        foreach (var p in data)
        {
            if (string.IsNullOrWhiteSpace(p.ProjectCode)) continue;
            var sheet = p.Category == ProjectCategory.Internal ? InternalSheet : GeneralSheet;

            if (p.ProjectDetails.ProjectType == null || p.ProjectDetails.ProjectType.Count == 0
                || p.ProjectDetails.ProjectType.All(t => t == ProjectType.None))
            {
                int row = 0, col = 0;
                string sheetName = sheet.DefaultSheetName;
                if (wb != null && FindProjectCell(wb, sheet, p.ProjectCode, "Type", out string foundSheet, out row, out col))
                    sheetName = foundSheet;
                warnings.Add(new ValidationIssue(ValidationSeverity.Warning, sheetName, sheet.TableName, row, col, "Type",
                    $"Project '{p.ProjectCode}' has no Type selected."));
            }

            if (p.Category != ProjectCategory.Internal && string.IsNullOrWhiteSpace(p.ProjectDetails.SqlAccountProjectCode))
            {
                int row = 0, col = 0;
                string sheetName = sheet.DefaultSheetName;
                if (wb != null && FindProjectCell(wb, sheet, p.ProjectCode, HdrSqlAccount, out string foundSheet, out row, out col))
                    sheetName = foundSheet;
                warnings.Add(new ValidationIssue(ValidationSeverity.Warning, sheetName, sheet.TableName, row, col, HdrSqlAccount,
                    $"Project '{p.ProjectCode}' has no SQL Account Project code."));
            }
        }
    }

    private static bool FindProjectCell(object wbObj, ProjectSheet sheet, string projectCode, string header,
        out string sheetName, out int excelRow, out int excelCol, bool activate = false)
    {
        sheetName = string.Empty; excelRow = 0; excelCol = 0;
        dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
        if (ws == null) return false;
        sheetName = (string)ws.Name;
        dynamic table = ws.ListObjects[sheet.TableName];
        dynamic? body = table.DataBodyRange;
        if (body == null) return false;
        if (table.HeaderRowRange.Value2 is not object[,] headers) return false;
        int lo = headers.GetLowerBound(1), hi = headers.GetUpperBound(1), hr = headers.GetLowerBound(0);
        int codeIdx = -1, colIdx = -1;
        for (int c = lo; c <= hi; c++)
        {
            string h = Convert.ToString(headers[hr, c])?.Trim() ?? string.Empty;
            if (codeIdx < 0 && h.Equals("Project Code", StringComparison.OrdinalIgnoreCase)) codeIdx = c - lo + 1;
            if (colIdx < 0 && h.Equals(header, StringComparison.OrdinalIgnoreCase)) colIdx = c - lo + 1;
        }
        if (codeIdx < 0 || colIdx < 0) return false;

        object? raw = body.Columns[codeIdx].Value2;
        int rowIdx = -1;
        string target = projectCode.Trim();
        if (raw is object[,] codes)
        {
            int rl = codes.GetLowerBound(0), ru = codes.GetUpperBound(0), cl = codes.GetLowerBound(1);
            for (int r = rl; r <= ru; r++)
                if (string.Equals(Convert.ToString(codes[r, cl])?.Trim(), target, StringComparison.OrdinalIgnoreCase)) { rowIdx = r - rl + 1; break; }
        }
        else if (string.Equals(Convert.ToString(raw)?.Trim(), target, StringComparison.OrdinalIgnoreCase)) rowIdx = 1;
        if (rowIdx < 0) return false;

        dynamic cell = body.Cells[rowIdx, colIdx];
        excelRow = (int)cell.Row;
        excelCol = (int)cell.Column;
        if (activate)
        {
            try
            {
                if (TableSortEngine.IsTableFiltered(table) && Convert.ToBoolean(cell.EntireRow.Hidden))
                    TableSortEngine.ClearFilter(table, persist: false);
            }
            catch { }
            ws.Activate();
            cell.Select();
        }
        return true;
    }

    // =========================================================================
    // 3b. PER-USER PROJECT FOCUS (default TableSort filter provider)
    // =========================================================================
    internal static void RegisterFocusFilterHooks()
    {
        TableSortEngine.RegisterDefaultFilter(GeneralTableName, () => AuthContext.EffectiveProjectFocus?.ToTableFilterSpec(false));
        TableSortEngine.RegisterDefaultFilter(InternalTableName, () => AuthContext.EffectiveProjectFocus?.ToTableFilterSpec(true));
        TableSortEngine.RegisterFilterPresets(GeneralTableName, BuildGeneralFocusPresets);
        TableSortEngine.RegisterFilterPresets(InternalTableName, BuildInternalFocusPresets);
    }

    private static IReadOnlyList<TableFilterPreset> BuildGeneralFocusPresets()
    {
        var list = new List<TableFilterPreset>();
        var mine = AuthContext.EffectiveProjectFocus?.ToTableFilterSpec(false);
        if (mine != null) list.Add(new TableFilterPreset(SKSB_App.Core.Localization.Loc.T("sortDialog.myFocus"), mine));
        foreach (var cat in new[] { "iJob", "MWO", "PVT", "Other" })
        {
            var spec = new ProjectFocusConfig { General = new() { $"{cat}:*" } }.ToTableFilterSpec(false);
            if (spec != null) list.Add(new TableFilterPreset(cat, spec));
        }
        return list;
    }

    private static IReadOnlyList<TableFilterPreset> BuildInternalFocusPresets()
    {
        var list = new List<TableFilterPreset>();
        var mine = AuthContext.EffectiveProjectFocus?.ToTableFilterSpec(true);
        if (mine != null) list.Add(new TableFilterPreset(SKSB_App.Core.Localization.Loc.T("sortDialog.myFocus"), mine));
        foreach (var grp in new[] { "Vehicle", "Office", "Other" })
        {
            var spec = new ProjectFocusConfig { Internal = new() { grp } }.ToTableFilterSpec(true);
            if (spec != null) list.Add(new TableFilterPreset(grp, spec));
        }
        return list;
    }

    internal static void UnregisterFocusFilterHooks()
    {
        TableSortEngine.UnregisterDefaultFilter(GeneralTableName);
        TableSortEngine.UnregisterDefaultFilter(InternalTableName);
        TableSortEngine.UnregisterFilterPresets(GeneralTableName);
        TableSortEngine.UnregisterFilterPresets(InternalTableName);
    }

    /// <summary>Activates the sheet holding <paramref name="projectCode"/> and selects its Project Code cell (Excel macro thread).</summary>
    internal static void SelectProjectRow(string projectCode)
    {
        if (string.IsNullOrWhiteSpace(projectCode)) return;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                object? wb = xlApp.ActiveWorkbook;
                if (wb == null) return;
                foreach (var sheet in ProjectSheets)
                {
                    if (FindProjectCell(wb, sheet, projectCode, "Project Code", out _, out _, out _, activate: true)) return;
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ProjectManager] SelectProjectRow failed: {ex.Message}"); }
        });
    }

    internal static void PopulateWorksheet(List<ProjectRecord> records)
    {
        // Merge personal local Drafts for display only; the caller's list (server / snapshot) stays untouched.
        var display = new List<ProjectRecord>(records ?? new List<ProjectRecord>());
        var seen = new HashSet<string>(display.Select(r => (r.ProjectCode ?? string.Empty).Trim()), StringComparer.OrdinalIgnoreCase);
        foreach (var d in PersonalDraftStore.Load<ProjectRecord>())
        {
            string code = (d.ProjectCode ?? string.Empty).Trim();
            if (code.Length == 0 || !seen.Add(code)) continue;
            display.Add(d);
        }
        WorkbookMapper.PopulateMasterAndChildren(Mapping, display);
    }

    // =========================================================================
    // 4. MULTI-SHEET MASTER EXTRACTION
    // =========================================================================
    private static List<ProjectRecord> ExtractAllMasterTables(object wbObj, List<string> errors)
    {
        var all = new List<ProjectRecord>();

        foreach (var sheet in ProjectSheets)
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
            if (ws == null)
            {
                errors.Add($"  Worksheet '{sheet.DefaultSheetName}' was not found in workbook.");
                continue;
            }

            try
            {
                var rows = TableMapper.ExtractFromTable<ProjectRecord>((object)ws, sheet.TableName);
                foreach (var record in rows)
                {
                    record.ProjectCode = (record.ProjectCode ?? string.Empty).Trim().ToUpperInvariant();
                    if (string.IsNullOrWhiteSpace(record.ProjectCode)) continue; // reported by the required-field rule

                    if (sheet.IsInternal)
                    {
                        // Non-operational: never billed to a client SQL Account project.
                        record.Category = ProjectCategory.Internal;
                        record.ProjectDetails.SqlAccountProjectCode = "----";
                    }

                    RuleCalculator.ApplyRecordCalculations(record); // Actual Project Cost, Profit / Margin
                    all.Add(record);
                }
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[ProjectManager] Failed extracting '{sheet.TableName}'", ex);
                errors.Add($"  [{sheet.DefaultSheetName}]: Failed reading '{sheet.TableName}': {ex.Message}");
            }
        }

        return all;
    }

    // =========================================================================
    // 5. MULTI-SHEET MASTER POPULATION
    // =========================================================================
    private static void PopulateAllMasterTables(object wbObj, List<ProjectRecord> records)
    {
        ProjectFilesCoordinator.RefreshCountsFromServer();

        lock (_statusSync)
        {
            _knownStatuses.Clear();
            _knownStatusReasons.Clear();
            _knownReferenceTooltips.Clear();
            foreach (var r in records)
            {
                string key = RowDelta.NormUpperKey(r.ProjectCode);
                if (key.Length == 0) continue;
                _knownStatuses[key] = r.ProjectDetails.Status;
                _knownStatusReasons[key] = r.ProjectDetails.StatusReason ?? string.Empty;
                _knownReferenceTooltips[key] = r.ProjectDetails.ReferenceNoTooltip ?? string.Empty;
            }
        }

        lock (_renameSync)
        {
            _pendingCodeRenames.Clear();
            _tableRowOriginalCodes.Clear();
        }

        foreach (var sheet in ProjectSheets)
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, sheet.Aliases, sheet.DefaultSheetName);
            if (ws == null) continue;

            var forSheet = sheet.IsInternal
                ? records.Where(r => r.Category == ProjectCategory.Internal)
                         .OrderByDescending(r => r.ProjectDetails.StartDate)
                         .ThenByDescending(r => r.ProjectCode, StringComparer.OrdinalIgnoreCase)
                         .ToList()
                : records.Where(r => r.Category != ProjectCategory.Internal)
                         .OrderByDescending(r => r.ProjectDetails.StartDate)
                         .ThenBy(r => CategoryOrder(r.Category))
                         .ThenByDescending(r => r.ProjectCode, StringComparer.OrdinalIgnoreCase)
                         .ToList();

            foreach (var record in forSheet) RuleCalculator.ApplyRecordCalculations(record);

            try
            {
                // Actual Project Cost / Profit / Margin are written from the C# calculation above.
                ProjectFilesCoordinator.ApplyFileLabels(forSheet);
                TableMapper.PopulateTableSafe<ProjectRecord>((object)ws, sheet.TableName, forSheet);
                // Filtered tables expose only visible cells; temporarily show all so cell-wide steps find their targets.
                dynamic table = ws.ListObjects[sheet.TableName];
                bool unfiltered = false;
                try
                {
                    if (TableSortEngine.IsTableFiltered(table))
                    {
                        try { table.AutoFilter.ShowAllData(); unfiltered = true; } catch { }
                    }
                    using (AppLogger.Scope($"StyleProjectFileColumns({sheet.TableName})"))
                        ProjectFilesCoordinator.StyleProjectFileColumns(ws, sheet.TableName);
                    using (AppLogger.Scope($"ApplyReferenceNoNotes({sheet.TableName})"))
                        ApplyReferenceNoNotes(ws, sheet.TableName);
                }
                finally
                {
                    if (unfiltered) TableSortEngine.ReapplySavedSort(table, skipIfMatching: false);
                }
                if (sheet.IsInternal) MarkAutoDefaultedVehiclePic(ws, sheet.TableName);
                // Sort + filter (saved view or Project Focus default) are reapplied by PopulateTableSafe via TableSortEngine.

                var originals = forSheet.Select(r =>
                {
                    string code = RowDelta.NormUpperKey(r.ProjectCode);
                    return code.Length > 0 && ServerSyncCommands.IsSavedProjectCode(code) ? code : (string?)null;
                }).ToList();
                lock (_renameSync) _tableRowOriginalCodes[sheet.TableName] = originals;
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[ProjectManager] Failed populating '{sheet.TableName}'", ex);
            }
        }
    }

    private const string VehicleDefaultPic = "SITI NURFARHANA HADI";

    /// <summary>Re-marks the auto-defaulted PIC (blue) on vehicle internal projects after a reload; manual PICs stay untouched.</summary>
    private static void MarkAutoDefaultedVehiclePic(dynamic ws, string tableName)
    {
        try
        {
            dynamic? table = TableMapper.ResolveTable(ws, tableName);
            if (table == null) return;
            dynamic? body = table.DataBodyRange;
            if (body == null) return;
            int rows = (int)body.Rows.Count;
            int codeCol = (int)table.ListColumns["Project Code"].Index;
            int picCol = (int)table.ListColumns["PIC"].Index;
            object[,] codes = TableMapper.GetRange2DValues(table.ListColumns[codeCol].DataBodyRange, rows, 1);
            object[,] pics = TableMapper.GetRange2DValues(table.ListColumns[picCol].DataBodyRange, rows, 1);
            for (int i = 1; i <= rows; i++)
            {
                string pic = Convert.ToString(pics[i, 1], CultureInfo.InvariantCulture)?.Trim() ?? string.Empty;
                if (!pic.Equals(VehicleDefaultPic, StringComparison.OrdinalIgnoreCase)) continue;
                string code = Convert.ToString(codes[i, 1], CultureInfo.InvariantCulture) ?? string.Empty;
                if (!ProjectStatusRules.IsVehicleInternalProject(code, (string?)null)) continue;
                RuleEvaluator.MarkAutoDefaulted(body.Cells[i, picCol]);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] PIC auto-default styling skipped: {ex.Message}");
        }
    }

    private static int CategoryOrder(ProjectCategory c) => c switch
    {
        ProjectCategory.iJob => 0,
        ProjectCategory.MWO => 1,
        ProjectCategory.PVT => 2,
        ProjectCategory.Other => 3,
        _ => 4
    };

    // =========================================================================
    // 6. SHEET-CHANGE OBSERVER (auto Project Code + category-aware SQL Account Project)
    // =========================================================================
    private const string HdrProjectCode = "Project Code";

    private static string ReadGuideCellText(dynamic table, int rowIdx, string header)
    {
        try { return (Convert.ToString(table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Text) ?? string.Empty).Trim(); }
        catch { return string.Empty; }
    }

    /// <summary>Workflow hint for the active General/Internal project row (how to add projects and confirm Draft). Never throws.</summary>
    internal static (string Title, string Body)? BuildRowWorkflowGuide(dynamic sheet, dynamic cell, dynamic table, SKSB_App.Core.RuntimeUI.Guide.CellGuideSnapshot snapshot)
    {
        try
        {
            int rowIdx = Convert.ToInt32(cell.Row) - Convert.ToInt32(table.DataBodyRange.Row) + 1;
            if (rowIdx < 1) return null;

            string code = ReadGuideCellText(table, rowIdx, HdrProjectCode);
            string status = ReadGuideCellText(table, rowIdx, "Status");

            if (code.Length == 0)
                return ("New project — Upload First",
                    "To create a new project, upload its PO/LOA PDF, folder, or .zip in the 'New Entry & Files' pane on the left — AI creates the row automatically. Typing directly in Excel without a file only saves a local Draft (uncommitted) until a file is attached.");

            if (string.Equals(snapshot.ColumnHeader, HdrReferenceNo, StringComparison.OrdinalIgnoreCase))
            {
                string? tip;
                lock (_statusSync) _knownReferenceTooltips.TryGetValue(code.Trim().ToUpperInvariant(), out tip);
                if (!string.IsNullOrWhiteSpace(tip))
                {
                    int nl = tip.IndexOf('\n');
                    string tipBody = nl >= 0 ? tip[(nl + 1)..].Trim() : tip.Trim();
                    if (tipBody.Length > 0) return ("Reference No Source", tipBody);
                }
            }

            string reason;
            lock (_statusSync) _knownStatusReasons.TryGetValue(code.Trim().ToUpperInvariant(), out reason!);
            string statusNote = string.IsNullOrWhiteSpace(reason) ? string.Empty : $"\nStatus reason: {reason}";
            const string statusReminder = "\nStatus is auto-evaluated; only 'Cancelled' can be set manually. Clear the Status cell to re-evaluate.";

            string tableName = Convert.ToString(table.Name) ?? string.Empty;
            bool internalTable = string.Equals(tableName, InternalTableName, StringComparison.OrdinalIgnoreCase);
            bool blankStatusNoFiles = string.IsNullOrWhiteSpace(status)
                && !internalTable
                && ProjectFilesCoordinator.GetTotalCount(code) == 0;

            if (string.Equals(status.Trim(), nameof(ProjectStatus.Draft), StringComparison.OrdinalIgnoreCase)
                || blankStatusNoFiles)
                return ("Draft (Uncommitted) — Upload File to Commit",
                    "No upload, no committed entry. This Draft is saved locally on this PC only (not on the server). Upload the PO/LOA in the 'New Entry & Files' pane (or double-click the Source File cell) to commit it — or delete the row with Ctrl+Shift+D."
                    + statusNote + statusReminder);

            (string Title, string Body)? guide = status.Trim().ToLowerInvariant() switch
            {
                "planned" => ("Planned — scheduled future start",
                    "The award/PO is confirmed (or this is an Internal project) and the Start Date is in the future. It switches to Active automatically on the Start Date, or once work is logged."),
                "active" => ("Active — project in progress",
                    "The project is confirmed and underway. Upload site photos, reports or claims anytime via the New Entry & Files pane."),
                "pending" or "on_hold" => ("Paused — waiting to resume",
                    "Work is temporarily paused or waiting on an external action."),
                "pending_proof" => ("Pending Proof — site photos/report needed",
                    "Site work was logged in the schedule without site photos or a completion report. Upload proof files in the New Entry & Files pane to unblock iJob payroll bonuses and move to Work Done / Pending Claim."),
                "pending_schedule" => ("Pending Schedule — link to Schedule Manager",
                    "This iJob was synced from the Air Selangor portal without a linked Schedule Manager slot. Assign a team in Schedule Manager (or link an existing schedule slot) to unlock status progression and labour tracking."),
                "work_done" => ("Work Done — awaiting completion report",
                    "Site photos are uploaded and work is logged. Upload the signed completion report (Penyata Kerja Siap / CPC) to move to Pending_Claim."),
                "pending_claim" => ("Pending Claim — ready to bill",
                    "The completion report is uploaded and site work is proven. Upload the claim/invoice file to move to Claimed."),
                "claimed" => ("Claimed — awaiting payment",
                    "The claim/invoice has been uploaded. The project moves to Completed once payment (Actual Return) or a payment receipt is recorded."),
                "completed" => ("Completed — project closed",
                    "Payment/completion is confirmed (or Actual End Date is filled for Internal projects)."),
                "cancelled" => ("Cancelled — project stopped",
                    "This project is marked Cancelled. Clear the Status cell to re-evaluate automatically."),
                _ => null
            };

            if (guide != null)
                return (guide.Value.Title, guide.Value.Body + statusNote + statusReminder);

            return ("Project confirmed",
                "Extra reports, claims or site photos can be added: right-click this project's folder in the New Entry & Files pane on the left → Upload File(s) Here."
                + statusNote + statusReminder);
        }
        catch { return null; }
    }
    private const string HdrCategory = "Category";
    private const string HdrSqlAccount = "SQL Account Project";
    private const string HdrCompanyId = "Company ID";
    private const string HdrCompanyName = "Company Name";
    private const string HdrProjectName = "Project Name";
    private const string HdrStartDate = "Start Date";
    private const string InternalPrefix = "INT-";

    /// <summary>Category-generated SQL Account Project values; a cell holding one of these may be re-defaulted.</summary>
    private static readonly HashSet<string> GeneratedSqlAccountDefaults =
        new(StringComparer.OrdinalIgnoreCase) { "2016 - C6-MWO", "2016 - PRIV - SHORT", "----" };

    private static bool _isAutoFilling;

    private readonly record struct ChangedArea(int FirstRow, int RowCount, int FirstCol, int ColCount);

    /// <summary>
    /// Registered with <c>ParameterCells</c>; runs on the Excel event thread. Only reads COM here: the changed areas
    /// are captured as plain coordinates and every write is deferred to <see cref="ExcelAsyncUtil.QueueAsMacro"/>.
    /// </summary>
    internal static void OnSheetChanged(dynamic sheet, dynamic target)
    {
        if (_isAutoFilling || SheetOperations.IsTemplateEditMode) return;

        try
        {
            object ws = sheet;
            string? tableName = FindProjectTableOnSheet(ws);
            if (tableName == null) return;

            dynamic wb = ((dynamic)ws).Parent;
            if (SheetOperations.IsMasterTemplateFile((object)wb)) return;
            if (!SheetOperations.IsModuleWorkbook((object)wb, Events.ProjectSyncDescriptor)) return;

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

            ExcelAsyncUtil.QueueAsMacro(() => AutoFillProjectRows(ws, tableName, areas));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] OnSheetChanged skipped: {ex.Message}");
        }
    }

    private static string? FindProjectTableOnSheet(object ws)
    {
        foreach (string name in new[] { GeneralTableName, InternalTableName })
        {
            try
            {
                dynamic? lo = ((dynamic)ws).ListObjects[name];
                if (lo != null) return name;
            }
            catch { }
        }
        return null;
    }

    // -------------------------------------------------------------------------
    // 7a. MACRO-CONTEXT AUTO-FILL (frozen Excel state, bulk 2D reads / column writes)
    // -------------------------------------------------------------------------
    private static void AutoFillProjectRows(object wsObj, string tableName, List<ChangedArea> areas)
    {
        if (_isAutoFilling) return;

        _isAutoFilling = true;
        try
        {
            using var _ = SheetOperations.Freeze();

            dynamic ws = wsObj;
            dynamic table = ws.ListObjects[tableName];
            dynamic? body = table.DataBodyRange;
            if (body == null) return;

            var grid = TableGrid.Read(table, body);
            if (grid == null || grid.RowCount == 0) return;

            int codeCol = grid.Col(HdrProjectCode);
            if (codeCol < 1) return;

            // Changed data rows (1-based within the body) and the set of changed column headers.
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

            TrackInlineProjectCodeRenames(tableName, grid, codeCol, changedRows, changedHeaders);

            if (changedHeaders.Contains(HdrStatus))
                HandleStatusColumnEdits(tableName, grid, changedRows);

            if (changedHeaders.Contains(HdrReferenceNo))
            {
                try { HandleReferenceNoEdits(table, grid, changedRows); }
                catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Reference No note update failed: {ex.Message}"); }
            }

            var codes = CollectKnownProjectCodes((object)ws.Parent, tableName, grid, codeCol);

            if (tableName == GeneralTableName)
                AutoFillGeneralRows((object)ws.Parent, grid, changedRows, changedHeaders, codes);
            else
                AutoFillInternalRows(grid, changedRows, codes, changedHeaders);
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[ProjectManager] Auto-fill on '{tableName}' failed", ex);
        }
        finally
        {
            _isAutoFilling = false;
        }
    }

    private static void AutoFillGeneralRows(object wbObj, TableGrid grid, SortedSet<int> rows, HashSet<string> changedHeaders, HashSet<string> codes)
    {
        int codeCol = grid.Col(HdrProjectCode);
        int catCol = grid.Col(HdrCategory);
        int sqlCol = grid.Col(HdrSqlAccount);
        int idCol = grid.Col(HdrCompanyId);
        int nameCol = grid.Col(HdrCompanyName);
        if (catCol < 1) return;

        int projNameCol = grid.Col(HdrProjectName);
        int startCol = grid.Col(HdrStartDate);
        bool categoryChanged = changedHeaders.Contains(HdrCategory);
        bool companyChanged = changedHeaders.Contains(HdrCompanyId) || changedHeaders.Contains(HdrCompanyName);
        bool nameChanged = changedHeaders.Contains(HdrProjectName) || changedHeaders.Contains(HdrStartDate);
        if (!categoryChanged && !companyChanged && !nameChanged) return;

        CompanySqlLookup? companies = null;
        CompanySqlLookup Companies() => companies ??= CompanySqlLookup.Load(wbObj);
        string CompanyDefault(int r) => sqlCol < 1 ? string.Empty
            : Companies().Find(idCol > 0 ? grid.Text(r, idCol) : string.Empty, nameCol > 0 ? grid.Text(r, nameCol) : string.Empty);

        bool codeDirty = false, sqlDirty = false;
        var autoCells = new List<(int Row, int Col)>();

        foreach (int r in rows)
        {
            if (!Enum.TryParse<GeneralProjectCategory>(grid.Text(r, catCol), ignoreCase: true, out var category)
                || category == GeneralProjectCategory.None)
                continue;

            string sqlCurrent = sqlCol > 0 ? grid.Text(r, sqlCol) : string.Empty;

            // a. Project Code: saved codes are permanent; unsaved rows follow their category / project name.
            {
                string prefix = CategoryPrefix(category);
                string current = grid.Text(r, codeCol).Trim();
                string projName = projNameCol > 0 ? grid.Text(r, projNameCol) : string.Empty;
                DateOnly? start = startCol > 0 ? ParseStartDate(grid.Text(r, startCol)) : null;
                bool saved = current.Length > 0
                    && (ServerSyncCommands.IsSavedProjectCode(current) || IsPendingRenameTarget(current));
                bool regenerate = false;
                string? compForCode = null;
                if (UsesCompanyInCode(category))
                {
                    string compName = nameCol > 0 ? grid.Text(r, nameCol).Trim() : string.Empty;
                    if (compName.Length > 0) compForCode = compName;
                    else if (idCol > 0 && grid.Text(r, idCol).Trim().Length > 0)
                        compForCode = Companies().FindShortName(grid.Text(r, idCol), compName);
                }
                string compTag = category == GeneralProjectCategory.iJob ? FormatIJobCompanyTag(compForCode) : ExtractCompanyTag(compForCode);
                string expectedPrefix = compTag.Length > 0 ? $"{prefix}{compTag}-" : prefix;
                if (!saved)
                {
                    if (categoryChanged && !current.StartsWith(expectedPrefix, StringComparison.OrdinalIgnoreCase)) regenerate = true;
                    else if (companyChanged && UsesCompanyInCode(category) && IsAutoGeneratedCode(current, prefix)
                        && !current.StartsWith(expectedPrefix, StringComparison.OrdinalIgnoreCase)) regenerate = true;
                    else if (nameChanged && IsUpgradableCode(current, prefix) && ExtractProjectTag(projName).Length > 0) regenerate = true;
                }
                if (regenerate)
                {
                    codes.Remove(current);
                    string next = NextCode(prefix, codes, projName, start, compForCode);
                    codes.Add(next);
                    grid.Set(r, codeCol, next);
                    autoCells.Add((r, codeCol));
                    codeDirty = true;
                }
            }

            if (categoryChanged)
            {
                // b. SQL Account Project: only replace blanks / values a category or company produced earlier.
                if (sqlCol > 0)
                {
                    string companyDefault = CompanyDefault(r);
                    bool replaceable = sqlCurrent.Length == 0
                        || GeneratedSqlAccountDefaults.Contains(sqlCurrent)
                        || (companyDefault.Length > 0 && string.Equals(sqlCurrent, companyDefault, StringComparison.OrdinalIgnoreCase));
                    if (replaceable)
                    {
                        string target = category switch
                        {
                            GeneralProjectCategory.MWO => "2016 - C6-MWO",
                            GeneralProjectCategory.PVT => "2016 - PRIV - SHORT",
                            GeneralProjectCategory.Other => "----",
                            _ => companyDefault
                        };
                        if (!string.Equals(target, sqlCurrent, StringComparison.Ordinal))
                        {
                            grid.Set(r, sqlCol, target);
                            autoCells.Add((r, sqlCol));
                            sqlCurrent = target;
                            sqlDirty = true;
                        }
                    }
                }
            }

            // c. iJob company picked after the category: fill a blank SQL Account Project from the company.
            if (companyChanged && category == GeneralProjectCategory.iJob && sqlCol > 0 && sqlCurrent.Length == 0)
            {
                string companyDefault = CompanyDefault(r);
                if (companyDefault.Length > 0)
                {
                    grid.Set(r, sqlCol, companyDefault);
                    autoCells.Add((r, sqlCol));
                    sqlDirty = true;
                }
            }
        }

        if (codeDirty) grid.WriteColumn(codeCol);
        if (sqlDirty) grid.WriteColumn(sqlCol);
        grid.MarkAutoDefaulted(autoCells);
    }

    private static void AutoFillInternalRows(TableGrid grid, SortedSet<int> rows, HashSet<string> codes, HashSet<string> changedHeaders)
    {
        int codeCol = grid.Col(HdrProjectCode);
        int nameCol = grid.Col(HdrProjectName);
        int startCol = grid.Col(HdrStartDate);
        bool dirty = false;
        var autoCells = new List<(int Row, int Col)>();

        foreach (int r in rows)
        {
            // Preserve already-typed/saved codes; only fill blanks.
            string current = grid.Text(r, codeCol).Trim();
            if (current.Length > 0 || !grid.RowHasAnyValue(r)) continue;

            DateOnly? start = startCol > 0 ? ParseStartDate(grid.Text(r, startCol)) : null;
            string next = NextInternalCode(codes, start);
            codes.Add(next);
            grid.Set(r, codeCol, next);
            autoCells.Add((r, codeCol));
            dirty = true;
        }

        if (dirty) grid.WriteColumn(codeCol);
        grid.MarkAutoDefaulted(autoCells);
    }

    // -------------------------------------------------------------------------
    // 7a-1. STATUS COLUMN (server-evaluated; only "Cancelled" may be set manually)
    // -------------------------------------------------------------------------
    private const string HdrStatus = "Status";
    private const string ManualCancelReason = "Manually marked as Cancelled.";
    private static readonly object _statusSync = new();
    private static readonly Dictionary<string, ProjectStatus> _knownStatuses = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, string> _knownStatusReasons = new(StringComparer.OrdinalIgnoreCase);

    // -------------------------------------------------------------------------
    // 7a-2. REFERENCE NO PROVENANCE NOTES (hover-only Excel cell notes)
    // -------------------------------------------------------------------------
    private const string HdrReferenceNo = "Reference No";
    private static readonly Dictionary<string, string> _knownReferenceTooltips = new(StringComparer.OrdinalIgnoreCase);

    private static void ApplyReferenceNoNotes(dynamic ws, string tableName)
    {
        using var _freeze = SheetOperations.Freeze();
        try
        {
            dynamic table = ws.ListObjects[tableName];
            dynamic? body = table.DataBodyRange;
            if (body == null) return;
            dynamic? codeBody = null, refBody = null;
            try { codeBody = table.ListColumns[HdrProjectCode].DataBodyRange; } catch { }
            try { refBody = table.ListColumns[HdrReferenceNo].DataBodyRange; } catch { }
            if (codeBody == null || refBody == null) return;

            try { refBody.ClearComments(); } catch { }

            int rows = Convert.ToInt32(codeBody.Rows.Count);
            if (rows <= 0) return;
            object[,] codes = TableMapper.GetRange2DValues(codeBody, rows, 1);
            int lb = codes.GetLowerBound(0);

            for (int r = 1; r <= rows; r++)
            {
                string code = (Convert.ToString(codes[lb + r - 1, codes.GetLowerBound(1)], CultureInfo.InvariantCulture) ?? string.Empty).Trim().ToUpperInvariant();
                if (code.Length == 0) continue;
                string? tip;
                lock (_statusSync) _knownReferenceTooltips.TryGetValue(code, out tip);
                if (string.IsNullOrWhiteSpace(tip)) continue;
                // Column comments were already cleared above; skip the redundant per-cell ClearComments.
                SetReferenceNoCellNote(refBody.Cells[r, 1], tip, alreadyCleared: true);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Reference No notes skipped on '{tableName}': {ex.Message}");
        }
    }

    private static void SetReferenceNoCellNote(dynamic cell, string noteText, bool alreadyCleared = false)
    {
        if (!alreadyCleared) { try { cell.ClearComments(); } catch { } }
        if (string.IsNullOrWhiteSpace(noteText)) return;
        try
        {
            cell.AddComment(noteText);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Reference No note failed: {ex.Message}");
        }
    }

    private static void HandleReferenceNoEdits(dynamic table, TableGrid grid, SortedSet<int> changedRows)
    {
        int refCol = grid.Col(HdrReferenceNo);
        int codeCol = grid.Col(HdrProjectCode);
        if (refCol < 1 || codeCol < 1) return;
        dynamic refBody = table.ListColumns[HdrReferenceNo].DataBodyRange;
        foreach (int r in changedRows)
        {
            string code = RowDelta.NormUpperKey(grid.Text(r, codeCol));
            if (code.Length == 0) continue;
            string tip = grid.Text(r, refCol).Length == 0
                ? string.Empty
                : "Reference No Source\nSource: Manual entry (edited in Excel)";
            lock (_statusSync) _knownReferenceTooltips[code] = tip;
            SetReferenceNoCellNote(refBody.Cells[r, 1], tip);
        }
    }

    internal static void RegisterStatusDropdown()
        => CustomDropdowns.Register(IsStatusCell, BuildStatusDropdown);

    private static bool IsStatusCell(dynamic singleCell)
    {
        if (SheetOperations.IsTemplateEditMode) return false;
        try
        {
            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }
            if (table == null) return false;

            string tableName = table.Name?.ToString() ?? string.Empty;
            if (!string.Equals(tableName, GeneralTableName, StringComparison.OrdinalIgnoreCase)
                && !string.Equals(tableName, InternalTableName, StringComparison.OrdinalIgnoreCase)) return false;
            if (!Commands.IsInsideTableDataBody(singleCell, table)) return false;

            dynamic ws = singleCell.Worksheet;
            int headerRow = (int)table.HeaderRowRange.Row;
            string header = ws.Cells[headerRow, (int)singleCell.Column].Value2?.ToString()?.Trim() ?? string.Empty;
            if (!string.Equals(header, HdrStatus, StringComparison.OrdinalIgnoreCase)) return false;

            dynamic wb = ws.Parent;
            if (SheetOperations.IsMasterTemplateFile(wb)) return false;
            return SheetOperations.IsModuleWorkbook(wb, Events.ProjectSyncDescriptor);
        }
        catch { return false; }
    }

    private static CustomDropdownResult? BuildStatusDropdown(dynamic singleCell)
    {
        var options = new List<DropdownOption>
        {
            new() { Display = "Cancelled", Raw = "Cancelled", Section = 0, IsValid = true }
        };
        return new CustomDropdownResult(options, (cell, _) => CommitCancelled(cell));
    }

    private static void CommitCancelled(dynamic cell)
    {
        try
        {
            string code = string.Empty;
            try
            {
                dynamic table = cell.ListObject;
                int rowIdx = Convert.ToInt32(cell.Row) - Convert.ToInt32(table.DataBodyRange.Row) + 1;
                code = RowDelta.NormUpperKey(ReadGuideCellText(table, rowIdx, HdrProjectCode));
                try
                {
                    dynamic modeCol = table.ListColumns["Schedule Mode"];
                    modeCol.DataBodyRange.Cells[rowIdx, 1].Value2 = "Off";
                }
                catch { /* table has no Schedule Mode column */ }
            }
            catch { }

            cell.Value2 = "Cancelled";
            if (code.Length > 0)
                lock (_statusSync)
                {
                    _knownStatuses[code] = ProjectStatus.Cancelled;
                    _knownStatusReasons[code] = ManualCancelReason;
                }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Status dropdown commit failed: {ex.Message}");
        }
    }

    /// <summary>Local date/file based status used when the server cannot evaluate (unsaved row or offline).</summary>
    private static ProjectStatus ComputeLocalStatus(string tableName, TableGrid grid, int r, string code)
    {
        var today = DateOnly.FromDateTime(DateTime.Today);
        DateOnly? start = ParseStartDate(grid.Text(r, grid.Col(HdrStartDate)));
        DateOnly? actual = ParseStartDate(grid.Text(r, grid.Col("Actual End Date")));

        bool internalTable = string.Equals(tableName, InternalTableName, StringComparison.OrdinalIgnoreCase);
        if (!internalTable
            && code.Length > 0
            && ProjectFilesCoordinator.GetTotalCount(code) == 0
            && !ProjectFilesCoordinator.HasAnyPendingUpload(code))
            return ProjectStatus.Draft;
        if (internalTable && !actual.HasValue && code.Length > 0
            && !ProjectStatusRules.IsVehicleInternalProject(code, grid.Text(r, grid.Col("Type")))
            && !code.StartsWith("DUTY-", StringComparison.OrdinalIgnoreCase))
        {
            bool found;
            ProjectStatus known;
            lock (_statusSync) found = _knownStatuses.TryGetValue(code, out known);
            if (found && known == ProjectStatus.Pending_Approval) return ProjectStatus.Pending_Approval;
            if (!ServerSyncCommands.IsSavedProjectCode(code) && AuthContext.CurrentSession?.IsAdmin != true)
                return ProjectStatus.Pending_Approval;
        }
        if (internalTable && actual.HasValue) return ProjectStatus.Completed;
        if (start.HasValue && start.Value > today) return ProjectStatus.Planned;
        return ProjectStatus.Active;
    }

    private static void HandleStatusColumnEdits(string tableName, TableGrid grid, SortedSet<int> changedRows)
    {
        int statusCol = grid.Col(HdrStatus);
        int codeCol = grid.Col(HdrProjectCode);
        if (statusCol < 1 || codeCol < 1) return;

        bool dirty = false;
        foreach (int r in changedRows)
        {
            string code = RowDelta.NormUpperKey(grid.Text(r, codeCol));
            string statusText = grid.Text(r, statusCol);

            if (string.Equals(statusText, "Cancelled", StringComparison.OrdinalIgnoreCase))
            {
                if (!string.Equals(statusText, "Cancelled", StringComparison.Ordinal))
                {
                    grid.Set(r, statusCol, "Cancelled");
                    dirty = true;
                }
                int modeCol = grid.Col("Schedule Mode");
                if (modeCol >= 1 && !string.Equals(grid.Text(r, modeCol), "Off", StringComparison.OrdinalIgnoreCase))
                {
                    grid.Set(r, modeCol, "Off");
                    dirty = true;
                }
                if (code.Length > 0)
                    lock (_statusSync)
                    {
                        _knownStatuses[code] = ProjectStatus.Cancelled;
                        _knownStatusReasons[code] = ManualCancelReason;
                    }
            }
            else if (string.IsNullOrWhiteSpace(statusText))
            {
                ProjectStatusEvalResult? result = null;
                if (!ServerEnvironment.IsOffline && code.Length > 0 && ServerSyncCommands.IsSavedProjectCode(code))
                {
                    try { result = Task.Run(() => ProjectFileClient.ReEvaluateProjectStatusAsync(code, clearManualCancel: true)).GetAwaiter().GetResult(); }
                    catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Status re-evaluation failed for '{code}': {ex.Message}"); }
                }

                ProjectStatus st;
                string reason;
                if (result != null && Enum.TryParse<ProjectStatus>(result.NewStatus, true, out var evalSt))
                {
                    st = evalSt;
                    reason = result.Reason ?? string.Empty;
                    if (code.Length > 0 &&
                        !SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.TryGetField("AllProjectsTable", code, "Status", out _))
                    {
                        SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.RecordFile(
                            "AllProjectsTable", code, "Status", null,
                            string.IsNullOrWhiteSpace(reason) ? "Status re-evaluation" : reason,
                            "AI (re-evaluate)", "StatusReEval");
                    }
                }
                else
                {
                    st = ComputeLocalStatus(tableName, grid, r, code);
                    reason = "Evaluated locally from dates/files; the server re-evaluates on save.";
                }

                grid.Set(r, statusCol, st.ToString());
                dirty = true;
                if (code.Length > 0)
                    lock (_statusSync)
                    {
                        _knownStatuses[code] = st;
                        _knownStatusReasons[code] = reason;
                    }
            }
            else
            {
                // Any other manual value is rejected: restore the last auto-evaluated status.
                ProjectStatus prev;
                bool found;
                lock (_statusSync) found = _knownStatuses.TryGetValue(code, out prev);
                if (!found) prev = ComputeLocalStatus(tableName, grid, r, code);

                string prevText = prev.ToString();
                if (!string.Equals(statusText, prevText, StringComparison.Ordinal))
                {
                    grid.Set(r, statusCol, prevText);
                    dirty = true;
                }
            }
        }

        if (dirty) grid.WriteColumn(statusCol);
    }

    // -------------------------------------------------------------------------
    // 7a-2. INLINE PROJECT CODE RENAME TRACKING (original saved code per row until Save)
    // -------------------------------------------------------------------------
    private static readonly object _renameSync = new();

    /// <summary>Per table: each body row's original saved Project Code (null for unsaved rows).</summary>
    private static readonly Dictionary<string, List<string?>> _tableRowOriginalCodes = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Pending inline renames: original saved code -> new (unsaved) code.</summary>
    private static readonly Dictionary<string, string> _pendingCodeRenames = new(StringComparer.OrdinalIgnoreCase);

    private static void TrackInlineProjectCodeRenames(string tableName, TableGrid grid, int codeCol,
        SortedSet<int> changedRows, HashSet<string> changedHeaders)
    {
        lock (_renameSync)
        {
            bool codeChanged = changedHeaders.Contains(HdrProjectCode);
            if (codeChanged
                && _tableRowOriginalCodes.TryGetValue(tableName, out var prevOriginals)
                && prevOriginals.Count == grid.RowCount)
            {
                bool isReorder = false;
                if (changedRows.Count > 1)
                {
                    var known = new HashSet<string>(prevOriginals.OfType<string>().Where(c => c.Length > 0), StringComparer.OrdinalIgnoreCase);
                    isReorder = changedRows
                        .Select(r => RowDelta.NormUpperKey(grid.Text(r, codeCol)))
                        .Where(c => c.Length > 0)
                        .All(c => known.Contains(c) || ServerSyncCommands.IsSavedProjectCode(c) || IsPendingRenameTargetUnlocked(c));
                }

                if (!isReorder)
                {
                    foreach (int r in changedRows)
                    {
                        string? orig = prevOriginals[r - 1];
                        if (string.IsNullOrEmpty(orig)) continue;

                        string cur = RowDelta.NormUpperKey(grid.Text(r, codeCol));
                        if (cur.Length == 0 || cur.Equals(orig, StringComparison.OrdinalIgnoreCase))
                            _pendingCodeRenames.Remove(orig);
                        else if (!ServerSyncCommands.IsSavedProjectCode(cur))
                            _pendingCodeRenames[orig] = cur;
                    }
                    return;
                }
            }

            RebuildRowOriginalsUnlocked(tableName, grid, codeCol);
        }
    }

    /// <summary>Maps each current row code back to its original saved code (pending rename reverse lookup first).</summary>
    private static void RebuildRowOriginalsUnlocked(string tableName, TableGrid grid, int codeCol)
    {
        var reverse = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var kv in _pendingCodeRenames) reverse[kv.Value] = kv.Key;

        var originals = new List<string?>(grid.RowCount);
        for (int r = 1; r <= grid.RowCount; r++)
        {
            string cur = RowDelta.NormUpperKey(grid.Text(r, codeCol));
            if (cur.Length == 0) originals.Add(null);
            else if (reverse.TryGetValue(cur, out var orig)) originals.Add(orig);
            else originals.Add(ServerSyncCommands.IsSavedProjectCode(cur) ? cur : null);
        }
        _tableRowOriginalCodes[tableName] = originals;
    }

    private static bool IsPendingRenameTargetUnlocked(string code) =>
        _pendingCodeRenames.Values.Any(v => v.Equals(code, StringComparison.OrdinalIgnoreCase));

    internal static Dictionary<string, string> GetPendingCodeRenamesSnapshot()
    {
        lock (_renameSync) return new Dictionary<string, string>(_pendingCodeRenames, StringComparer.OrdinalIgnoreCase);
    }

    internal static void ClearPendingCodeRenames()
    {
        lock (_renameSync)
        {
            _pendingCodeRenames.Clear();
            _tableRowOriginalCodes.Clear();
        }
    }

    internal static bool IsPendingRenameTarget(string? code)
    {
        string norm = RowDelta.NormUpperKey(code);
        if (norm.Length == 0) return false;
        lock (_renameSync) return IsPendingRenameTargetUnlocked(norm);
    }

    // -------------------------------------------------------------------------
    // 7b. CODE GENERATION
    // -------------------------------------------------------------------------
    private static string CategoryPrefix(GeneralProjectCategory c) => c switch
    {
        GeneralProjectCategory.iJob => "iJob-",
        GeneralProjectCategory.MWO => "MWO-",
        GeneralProjectCategory.PVT => "PVT-",
        _ => "OTH-"
    };

    private static readonly HashSet<string> TagStopWords = new(StringComparer.OrdinalIgnoreCase)
    {
        "CADANGAN", "KERJA", "KERJAKERJA", "PACKAGE", "PART", "FOR", "OF", "THE", "DI", "DAN", "BAGI", "YANG", "PADA",
        "DARI", "UNTUK", "MENJALANKAN", "PEMBAIKAN", "PENGGANTIAN", "PENGANTIAN", "PEMASANGAN", "INSTALLATION", "WORKS",
        "WORK", "PROGRAM", "PROGRAMME", "PROJECT", "PROJEK", "ESTABLISHMENT", "REPLACEMENT", "YEAR", "NO", "NOS", "NEW",
        "SKSB", "SELEKSI", "KEKAL", "SDN", "BHD", "ACE", "AND", "RELATED", "ACCESSORIES", "AT", "IN", "TO", "A", "AN"
    };

    /// <summary>Clean keyword tag (max 10 chars, A-Z/0-9) from a project name; empty when none can be extracted.</summary>
    internal static string ExtractProjectTag(string? projectName)
    {
        if (string.IsNullOrWhiteSpace(projectName)) return string.Empty;

        var tokens = new List<string>();
        foreach (string raw in Regex.Split(projectName.ToUpperInvariant(), "[^A-Z0-9]+"))
        {
            if (raw.Length < 2 || TagStopWords.Contains(raw)) continue;
            if (raw.Length == 4 && int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int y) && y is >= 2020 and <= 2035) continue;
            tokens.Add(raw);
        }
        if (tokens.Count == 0) return string.Empty;

        string first = tokens[0];
        if (char.IsDigit(first[0]) && tokens.Count > 1)
        {
            string? alpha = tokens.Skip(1).FirstOrDefault(t => !char.IsDigit(t[0]) && t.Any(char.IsLetter));
            if (alpha != null)
            {
                string digits = new string(first.TakeWhile(char.IsDigit).ToArray());
                string combined = alpha + digits;
                first = alpha.Length <= 4 && digits.Length > 0 && combined.Length <= 10 ? combined : alpha;
            }
        }
        return first.Length > 10 ? first[..10] : first;
    }

    internal static bool UsesCompanyInCode(GeneralProjectCategory c)
        => c is GeneralProjectCategory.iJob or GeneralProjectCategory.MWO or GeneralProjectCategory.PVT;

    internal static bool UsesCompanyInCode(ProjectCategory c)
        => c is ProjectCategory.iJob or ProjectCategory.MWO or ProjectCategory.PVT;

    /// <summary>Company segment for project codes (e.g. "SKSB A" -> "SKSBA"); legal suffixes dropped, max 10 chars.</summary>
    internal static string ExtractCompanyTag(string? companyName)
    {
        if (string.IsNullOrWhiteSpace(companyName)) return string.Empty;
        var tokens = Regex.Split(companyName.ToUpperInvariant(), "[^A-Z0-9]+")
            .Where(t => t.Length > 0).ToList();
        if (tokens.Count > 1) tokens = tokens.Where(t => t != "SDN" && t != "BHD").ToList();
        string tag = string.Concat(tokens);
        return tag.Length > 10 ? tag[..10] : tag;
    }

    /// <summary>iJob company segment: "SKSB B" -> "SKSB(B)", "CHK SDN BHD" -> "CHK", "CHK SA" -> "CHK(SA)" only when last token is 1 char.</summary>
    internal static string FormatIJobCompanyTag(string? companyName)
    {
        if (string.IsNullOrWhiteSpace(companyName)) return string.Empty;
        var tokens = Regex.Split(companyName.Trim().ToUpperInvariant(), "[^A-Z0-9]+")
            .Where(t => t.Length > 0).ToList();
        if (tokens.Count > 1) tokens = tokens.Where(t => t != "SDN" && t != "BHD").ToList();
        if (tokens.Count == 0) return string.Empty;
        if (tokens.Count >= 2 && tokens[^1].Length == 1)
            return $"{string.Concat(tokens.Take(tokens.Count - 1))}({tokens[^1]})";
        return string.Concat(tokens);
    }

    private static string NextCode(string prefix, IEnumerable<string> existing, string? projectName = null, DateOnly? startDate = null, string? companyName = null)
    {
        string yymm = (startDate?.ToDateTime(TimeOnly.MinValue) ?? DateTime.Today).ToString("yyMM", CultureInfo.InvariantCulture);
        string compTag = prefix.StartsWith("iJob-", StringComparison.OrdinalIgnoreCase) ? FormatIJobCompanyTag(companyName) : ExtractCompanyTag(companyName);
        string head = compTag.Length > 0 ? $"{prefix}{compTag}-{yymm}-" : $"{prefix}{yymm}-";
        var known = existing as ICollection<string> ?? existing.ToList();

        string tag = ExtractProjectTag(projectName);
        if (tag.Length > 0)
        {
            string baseCode = head + tag;
            string candidate = baseCode;
            for (int i = 2; known.Any(c => string.Equals(c?.Trim(), candidate, StringComparison.OrdinalIgnoreCase)); i++)
                candidate = $"{baseCode}-{i}";
            return candidate;
        }

        int max = 0;
        foreach (string code in known)
        {
            if (code == null || !code.StartsWith(head, StringComparison.OrdinalIgnoreCase)) continue;
            if (int.TryParse(code.AsSpan(head.Length), NumberStyles.None, CultureInfo.InvariantCulture, out int n) && n > max)
                max = n;
        }
        return head + (max + 1).ToString("D2", CultureInfo.InvariantCulture);
    }

    /// <summary>Next internal project code <c>INT-{yy}-{seq:000}</c> (max existing sequence for the year + 1).</summary>
    private static string NextInternalCode(IEnumerable<string> existing, DateOnly? startDate = null)
    {
        string yy = (startDate?.ToDateTime(TimeOnly.MinValue) ?? DateTime.Today).ToString("yy", CultureInfo.InvariantCulture);
        var rx = new Regex($"^INT-{yy}-(\\d+)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        int max = 0;
        foreach (string code in existing)
        {
            var m = rx.Match(code?.Trim() ?? string.Empty);
            if (m.Success && int.TryParse(m.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int n) && n > max)
                max = n;
        }
        return $"INT-{yy}-{(max + 1).ToString("000", CultureInfo.InvariantCulture)}";
    }

    private static DateOnly? ParseStartDate(string text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double oa) && oa > 1 && oa < 100000)
            return DateOnly.FromDateTime(DateTime.FromOADate(oa));
        return DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.None, out var dt) ? DateOnly.FromDateTime(dt) : null;
    }

    /// <summary>True when an unsaved code is still empty or an auto-generated numeric fallback (e.g. MWO-2612-01).</summary>
    private static bool IsUpgradableCode(string current, string prefix)
        => current.Length == 0 || Regex.IsMatch(current, "^" + Regex.Escape(prefix) + @"(?:[A-Z0-9]+-)?\d{4}-\d{2}$", RegexOptions.IgnoreCase);

    /// <summary>True when a code looks auto-generated (optional company segment, tag or numeric, optional collision suffix).</summary>
    private static bool IsAutoGeneratedCode(string current, string prefix)
        => current.Length == 0 || Regex.IsMatch(current, "^" + Regex.Escape(prefix) + @"(?:[A-Z0-9]+-)?\d{4}-[A-Z0-9]+(?:-\d+)?$", RegexOptions.IgnoreCase);

    /// <summary>Project codes in both project tables plus every code in the server baseline (normalized).</summary>
    private static HashSet<string> CollectKnownProjectCodes(object wbObj, string currentTable, TableGrid currentGrid, int currentCodeCol)
    {
        var codes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Add(string? c)
        {
            string n = (c ?? string.Empty).Trim().ToUpperInvariant();
            if (n.Length > 0) codes.Add(n);
        }

        for (int r = 1; r <= currentGrid.RowCount; r++) Add(currentGrid.Text(r, currentCodeCol));

        var other = currentTable == GeneralTableName ? InternalSheet : GeneralSheet;
        try
        {
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, other.Aliases, other.DefaultSheetName);
            if (ws != null)
            {
                dynamic table = ws.ListObjects[other.TableName];
                dynamic? body = table.DataBodyRange;
                if (body != null)
                {
                    var grid = TableGrid.Read(table, body);
                    int col = grid?.Col(HdrProjectCode) ?? 0;
                    if (grid != null && col > 0)
                        for (int r = 1; r <= grid.RowCount; r++) Add(grid.Text(r, col));
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectManager] Could not read '{other.TableName}' codes: {ex.Message}");
        }

        foreach (string c in ServerSyncCommands.GetBaselineProjectCodes()) Add(c);
        return codes;
    }

    // -------------------------------------------------------------------------
    // 7c. BULK TABLE SNAPSHOT (one Value2 read; dirty columns written back as single 2D arrays)
    // -------------------------------------------------------------------------
    private sealed class TableGrid
    {
        private readonly dynamic _body;
        private readonly object[,] _values;
        private readonly int _rowBase, _colBase;

        public int FirstRow { get; }
        public int FirstCol { get; }
        public int RowCount { get; }
        public int ColCount { get; }
        public string[] Headers { get; }

        private TableGrid(dynamic body, object[,] values, string[] headers, int firstRow, int firstCol, int rows, int cols)
        {
            _body = body;
            _values = values;
            _rowBase = values.GetLowerBound(0);
            _colBase = values.GetLowerBound(1);
            Headers = headers;
            FirstRow = firstRow;
            FirstCol = firstCol;
            RowCount = rows;
            ColCount = cols;
        }

        public static TableGrid? Read(dynamic table, dynamic body)
        {
            int rows = Convert.ToInt32(body.Rows.Count);
            int cols = Convert.ToInt32(body.Columns.Count);
            if (rows <= 0 || cols <= 0) return null;

            object[,] header = TableMapper.GetRange2DValues(table.HeaderRowRange, 1, cols);
            var headers = new string[cols];
            int hr = header.GetLowerBound(0), hc = header.GetLowerBound(1);
            for (int c = 0; c < cols; c++)
                headers[c] = c + hc <= header.GetUpperBound(1) ? (header[hr, c + hc]?.ToString() ?? string.Empty).Trim() : string.Empty;

            object[,] values = TableMapper.GetRange2DValues(body, rows, cols);
            return new TableGrid(body, values, headers, Convert.ToInt32(body.Row), Convert.ToInt32(body.Column), rows, cols);
        }

        /// <summary>1-based column index of <paramref name="header"/>, or 0 when absent.</summary>
        public int Col(string header)
        {
            for (int c = 0; c < Headers.Length; c++)
                if (string.Equals(Headers[c], header, StringComparison.OrdinalIgnoreCase)) return c + 1;
            return 0;
        }

        public object? Get(int r, int c) => _values[r - 1 + _rowBase, c - 1 + _colBase];

        public string Text(int r, int c) => c < 1 ? string.Empty : Convert.ToString(Get(r, c), CultureInfo.InvariantCulture)?.Trim() ?? string.Empty;

        public void Set(int r, int c, object? value) => _values[r - 1 + _rowBase, c - 1 + _colBase] = value;

        /// <summary>Marks the given 1-based body cells as auto-defaulted (blue font).</summary>
        public void MarkAutoDefaulted(IEnumerable<(int Row, int Col)> cells)
        {
            foreach (var (r, c) in cells)
            {
                try { RuleEvaluator.MarkAutoDefaulted(_body.Cells[r, c]); } catch { }
            }
        }

        public bool RowHasAnyValue(int r)
        {
            for (int c = 1; c <= ColCount; c++)
                if (Text(r, c).Length > 0) return true;
            return false;
        }

        /// <summary>Writes one whole column back in a single 2D assignment (never cell-by-cell).</summary>
        public void WriteColumn(int c)
        {
            var column = new object?[RowCount, 1];
            for (int r = 1; r <= RowCount; r++) column[r - 1, 0] = Get(r, c);
            dynamic target = _body.Columns[c];
            target.Value2 = column;
        }
    }

    // -------------------------------------------------------------------------
    // 7d. COMPANIES TABLE LOOKUP (iJob SQL Account Project by Company ID / Short Company Name)
    // -------------------------------------------------------------------------
    private sealed class CompanySqlLookup
    {
        private readonly Dictionary<string, string> _byId = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _byName = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _shortNameById = new(StringComparer.OrdinalIgnoreCase);

        public static CompanySqlLookup Load(object wbObj)
        {
            var lookup = new CompanySqlLookup();
            try
            {
                foreach (var c in ServerSyncCommands.FetchCompanies().Where(c => c.CompanyID > 0))
                {
                    string id = c.CompanyID.ToString(CultureInfo.InvariantCulture);
                    string name = c.ShortCompanyName?.Trim() ?? string.Empty;
                    lookup._byId.TryAdd(id, c.DefaultSqlAccountProject ?? string.Empty);
                    if (name.Length > 0)
                    {
                        lookup._shortNameById.TryAdd(id, name);
                        lookup._byName.TryAdd(name, c.DefaultSqlAccountProject ?? string.Empty);
                    }
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ProjectManager] Could not load companies for SQL Account defaults: {ex.Message}");
            }
            return lookup;
        }

        /// <summary>Company ID wins; Company Name covers the moment before the ID column has been synced.</summary>
        public string Find(string companyId, string companyName)
        {
            string id = NormalizeId(companyId);
            if (id.Length > 0 && _byId.TryGetValue(id, out var byId) && !string.IsNullOrWhiteSpace(byId)) return byId;
            if (companyName.Length > 0 && _byName.TryGetValue(companyName.Trim(), out var byName)) return byName;
            return string.Empty;
        }

        public string FindShortName(string companyId, string companyName)
        {
            if (!string.IsNullOrWhiteSpace(companyName)) return companyName.Trim();
            return _shortNameById.TryGetValue(NormalizeId(companyId), out var n) ? n : string.Empty;
        }

        // Value2 returns numeric IDs as doubles ("12" vs "12.0"): compare as integers when possible.
        private static string NormalizeId(string raw) =>
            double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double d) && d > 0
                ? ((long)d).ToString(CultureInfo.InvariantCulture)
                : raw.Trim();
    }
}
