namespace SKSB_App.StaffManager;

using ExcelDna.Integration;
using SKSB_App.Core.Localization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Validation;

public static partial class SheetMapper
{
    public const string MasterSheetName = "All Staffs";
    public const string MasterTableName = "AllStaffsTable";

    internal static readonly string[] MasterSheetAliases = { "All Staffs", "AllStaffs", "Staff_Master", "Staffs", "All Staff", "All Workers" };
    private static readonly string[] VehicleLicenseAliases = { "Vehicle Licenses", "VehicleLicenses", "Vehicle License", "Staff_Licenses" };
    private static readonly string[] SkillLicenseAliases = { "Skill Licenses", "SkillLicenses", "Skill License", "Staff_Skills" };
    private static readonly string[] WorkPermitAliases = { "Work Permits", "WorkPermits", "Work Permit", "Permits" };
    private const string WorkPermitsSheetName = "Work Permits";
    private const string WorkPermitsTableName = "WorkPermitsTable";
    private static readonly string[] StaffSalaryAliases = { "Staff Salaries", "StaffSalaries", "Salaries" };
    private const string StaffSalariesSheetName = "Staff Salaries";
    private const string StaffSalaryTableName = "StaffSalaryTable";
    private static readonly string[] StaffLeaveAliases = { "Staff Leaves", "StaffLeaves", "Leaves" };
    private const string StaffLeavesSheetName = "Staff Leaves";
    private const string StaffLeavesTableName = "StaffLeavesTable";

    // =========================================================================
    // 1. DECLARATIVE WORKBOOK MAPPING (MASTER + CHILD TABLES)
    // =========================================================================
    private static readonly WorkbookMapping<StaffRecord, long> Mapping = new()
    {
        MasterSheetAliases = MasterSheetAliases,
        MasterSheetName = MasterSheetName,
        MasterTableName = MasterTableName,
        EntityLabel = "staff",
        MasterKeyLabel = "Staff ID",
        MasterKeySelector = s => s.StaffID,
        IsValidKey = id => id > 0,

        Children = new List<IChildTableBinding<StaffRecord, long>>
        {
            new ChildTableBinding<StaffRecord, VehicleLicense, long>
            {
                SheetAliases = VehicleLicenseAliases,
                DefaultSheetName = "Vehicle Licenses",
                TableName = "VehicleLicensesTable",
                ForeignKeySelector = l => l.StaffID,
                ParentCollectionSelector = s => s.VehicleLicenses,
                BackfillFromParent = (s, l) =>
                {
                    if (l.StaffID <= 0) l.StaffID = s.StaffID;
                    if (string.IsNullOrWhiteSpace(l.StaffName)) l.StaffName = s.StaffDetails.StaffName;
                },
                ChildPrimaryKeySelector = l => l.VehicleLicenseID,
                ChildPrimaryKeyLabel = "Vehicle License ID",
                ValidateForeignKeyExists = true,
                OrderChildRecords = list => list.OrderByDescending(l => l.RenewDate).ThenByDescending(l => l.VehicleLicenseID).ToList()
            },
            new ChildTableBinding<StaffRecord, SkillLicense, long>
            {
                SheetAliases = SkillLicenseAliases,
                DefaultSheetName = "Skill Licenses",
                TableName = "SkillLicensesTable",
                ForeignKeySelector = l => l.StaffID,
                ParentCollectionSelector = s => s.SkillLicenses,
                BackfillFromParent = (s, l) =>
                {
                    if (l.StaffID <= 0) l.StaffID = s.StaffID;
                    if (string.IsNullOrWhiteSpace(l.StaffName)) l.StaffName = s.StaffDetails.StaffName;
                },
                ChildPrimaryKeySelector = l => l.SkillLicenseID,
                ChildPrimaryKeyLabel = "Skill License ID",
                ValidateForeignKeyExists = true,
                OrderChildRecords = list => list.OrderByDescending(l => l.RenewDate).ThenByDescending(l => l.SkillLicenseID).ToList()
            },
            new ChildTableBinding<StaffRecord, WorkPermit, long>
            {
                SheetAliases = WorkPermitAliases,
                DefaultSheetName = WorkPermitsSheetName,
                TableName = WorkPermitsTableName,
                ForeignKeySelector = p => p.StaffID,
                ParentCollectionSelector = s => s.WorkPermits,
                BackfillFromParent = (s, p) =>
                {
                    if (p.StaffID <= 0) p.StaffID = s.StaffID;
                    if (string.IsNullOrWhiteSpace(p.StaffName)) p.StaffName = s.StaffDetails.StaffName;
                },
                ChildPrimaryKeySelector = p => p.PermitID,
                ChildPrimaryKeyLabel = "Permit ID",
                ValidateForeignKeyExists = true,
                OrderChildRecords = list => list.OrderByDescending(p => p.RenewDate).ThenByDescending(p => p.PermitID).ToList()
            },
            new ChildTableBinding<StaffRecord, StaffSalary, long>
            {
                SheetAliases = StaffSalaryAliases,
                DefaultSheetName = StaffSalariesSheetName,
                TableName = StaffSalaryTableName,
                ForeignKeySelector = w => w.StaffID,
                ParentCollectionSelector = s => s.Salaries,
                BackfillFromParent = (s, w) =>
                {
                    if (w.StaffID <= 0) w.StaffID = s.StaffID;
                    if (string.IsNullOrWhiteSpace(w.StaffName)) w.StaffName = s.StaffDetails.StaffName;
                },
                ChildPrimaryKeySelector = w => w.SalaryID,
                ChildPrimaryKeyLabel = "Salary ID",
                ValidateForeignKeyExists = true,
                OrderChildRecords = list => list.OrderByDescending(w => w.EffectiveDate).ThenBy(w => w.StaffID).ToList()
            },
            new ChildTableBinding<StaffRecord, StaffLeave, long>
            {
                SheetAliases = StaffLeaveAliases,
                DefaultSheetName = StaffLeavesSheetName,
                TableName = StaffLeavesTableName,
                ForeignKeySelector = l => l.StaffID,
                ParentCollectionSelector = s => s.Leaves,
                BackfillFromParent = (s, l) =>
                {
                    if (l.StaffID <= 0) l.StaffID = s.StaffID;
                    if (string.IsNullOrWhiteSpace(l.StaffName)) l.StaffName = s.StaffDetails.StaffName;
                },
                ChildPrimaryKeySelector = l => l.LeaveID,
                ChildPrimaryKeyLabel = "Leave ID",
                ValidateForeignKeyExists = true,
                OrderChildRecords = list => list.OrderByDescending(l => l.LeaveDate).ThenByDescending(l => l.LeaveID).ToList()
            }
        },

        OrderMasterRecords = records => records
            .OrderBy(s => s.StaffDetails.ContractStatus == ContractStatus.Resigned ? 1 : 0)
            .ThenBy(s => s.StaffID)
            .ToList(),

        OnPopulateAuxiliaryTables = (wb, masters) =>
        {
            PopulateSkillLicenseTypesFromCache((object)wb);
            PopulateAllowanceTypesFromCache((object)wb);
            ApplySalaryRowFormats((object)wb, masters);
            InitializeStaffSummaryContext((object)wb, masters);
            StyleSourceFileColumns((object)wb);
        },

        ExcludeValidationTables = new[] { "StaffSummaryTable" },

        AuditTitle = "Staff Manager Populate Audit",
        MasterLabel = "Staff Profiles",
        InspectTables = new[] { "AllStaffsTable", "VehicleLicensesTable", "SkillLicensesTable", WorkPermitsTableName, "SkillLicenseTypesTable", StaffSalaryTableName, StaffLeavesTableName }
    };

    private static string[] AliasesForTable(string excelTable) => excelTable switch
    {
        "VehicleLicensesTable" => VehicleLicenseAliases,
        "SkillLicensesTable" => SkillLicenseAliases,
        WorkPermitsTableName => WorkPermitAliases,
        StaffSalaryTableName => StaffSalaryAliases,
        _ => StaffLeaveAliases
    };

    /// <summary>Post-populate: tints every child table's 'Source File' column as Attach / Preview / Pending buttons.</summary>
    private static void StyleSourceFileColumns(object wbObj)
    {
        foreach (var info in StaffFilesCoordinator.Tables)
        {
            try
            {
                var aliases = AliasesForTable(info.ExcelTable);
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, aliases, aliases[0]);
                if (ws != null) StaffFilesCoordinator.StyleSourceFileColumn(ws, info.ExcelTable);
            }
            catch (Exception ex) { AppLogger.Warn($"[StaffFiles] {info.ExcelTable} Source File styling skipped: {ex.Message}"); }
        }
    }

    // =========================================================================
    // 2. MASTER EXTRACTION & POPULATE PIPELINES
    // =========================================================================
    public static (List<StaffRecord>? Data, List<ValidationIssue> Errors, List<ValidationIssue> Warnings) ExtractStaffRecordsWithDiagnostics()
    {
        var result = WorkbookMapper.ExtractMasterAndChildrenWithDiagnostics(Mapping);
        if (result.Data == null) return result;

        var staffHeaders = GetTableHeaders(MasterTableName, MasterSheetAliases);
        if (staffHeaders != null && staffHeaders.Count > 0)
            foreach (var s in result.Data)
                if (s != null && s.StaffID > 0 && ServerSyncCommands.TryGetBaselineStaffDetails(s.StaffID, out var bl))
                    RestoreMissingStaffHeaders(s, staffHeaders, bl);

        ServerSyncCommands.DeriveShortNames(result.Data); // blank Short Name -> first 2 + last word of Staff Name

        bool hasLeaveStatusColumn = TableHasHeader(StaffLeavesTableName, StaffLeaveAliases, "Status");
        // Legacy .xltx workbooks only have 'Status' (+ the retired 'Is Approved' tick, no longer mapped): 'Status' drives them.
        bool hasIsApprovedColumn = TableHasHeader(StaffLeavesTableName, StaffLeaveAliases, "Review Status");
        var reviewTables = new HashSet<string>();
        if (TableHasHeader(MasterTableName, MasterSheetAliases, "Review Status")) reviewTables.Add("staff");
        if (TableHasHeader("VehicleLicensesTable", VehicleLicenseAliases, "Review Status")) reviewTables.Add("vehicle");
        if (TableHasHeader("SkillLicensesTable", SkillLicenseAliases, "Review Status")) reviewTables.Add("skill");
        if (TableHasHeader(WorkPermitsTableName, WorkPermitAliases, "Review Status")) reviewTables.Add("permit");
        if (TableHasHeader(StaffSalaryTableName, StaffSalaryAliases, "Review Status")) reviewTables.Add("salary");
        foreach (var s in result.Data)
        {
            if (s == null) continue;
            BackfillChildren(s);
            StampReviewChanges(s, reviewTables);
            foreach (var l in s.Leaves ?? new List<StaffLeave>())
            {
                NormalizeLeaveApproval(l, hasLeaveStatusColumn, hasIsApprovedColumn);
                if (l != null && !l.LeaveEndDate.HasValue) l.LeaveEndDate = l.LeaveDate; // blank "Date To" = single day
            }
            ServerSyncCommands.ApplySalaryEmploymentIds(s);
            s.RecomputeSalaryChain();
        }

        // can_approve rules (EditNoApprove / ApproveOnly); resets edited Approved leaves to Pending before the Source File checks below.
        ServerSyncCommands.EnforceApprovalPermission(result.Data, (table, msg) =>
            result.Errors.Add(new ValidationIssue(ValidationSeverity.Error,
                table == "StaffLeavesTable" ? StaffLeavesSheetName : MasterSheetName,
                table == "StaffLeavesTable" ? StaffLeavesTableName : table, 0, 0, "Review Status", msg)));

        var locator = ProofLocator.CreateForActiveWorkbook();
        bool offline = ServerEnvironment.IsOffline;

        // a. One salary revision per (Staff ID, Employment ID, Date).
        foreach (var s in result.Data)
        {
            if (s?.Salaries == null) continue;
            foreach (var g in s.Salaries.Where(w => w != null && w.StaffID > 0 && w.SalaryRate > 0m).GroupBy(w => (w.EmploymentID ?? 0L, w.EffectiveDate)).Where(g => g.Count() > 1))
            {
                foreach (var w in g)
                {
                    var (sheet, row, col) = locator.Locate(StaffSalaryTableName, StaffSalaryAliases, "Salary ID", w.SalaryID, "Date");
                    result.Errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, StaffSalaryTableName, row, col, "Date",
                        $"Staff #{s.StaffID} ({s.StaffDetails.StaffName}) has multiple salary entries on {g.Key.EffectiveDate:dd/MM/yyyy} — keep only one salary revision per date."));
                }
            }
        }

        // a2. "Date To" must not precede "Date From".
        foreach (var s in result.Data)
        {
            foreach (var l in s?.Leaves ?? new List<StaffLeave>())
            {
                if (l == null || !l.LeaveEndDate.HasValue || l.LeaveEndDate.Value >= l.LeaveDate) continue;
                var (sheet, row, col) = locator.Locate(StaffLeavesTableName, StaffLeaveAliases, "Leave ID", l.LeaveID, "Date To");
                result.Errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, StaffLeavesTableName, row, col, "Date To",
                    $"Leave #{l.LeaveID}: Date To ({l.LeaveEndDate.Value:dd/MM/yyyy}) cannot be earlier than Date From ({l.LeaveDate:dd/MM/yyyy})."));
            }
        }

        // b. Approved non-exempt leaves need a Leave / MC Source File (new or core-edited rows only).
        if (!offline)
        {
            foreach (var s in result.Data)
            {
                foreach (var l in s?.Leaves ?? new List<StaffLeave>())
                {
                    if (l == null || l.Status != StaffLeaveStatus.Approved || StaffLeave.IsFileExemptLeaveType(l.LeaveType)) continue;
                    if (StaffFilesCoordinator.HasProofFor(l)) continue;
                    if (ServerSyncCommands.IsSavedLeave(l.LeaveID) && !ServerSyncCommands.IsLeaveCoreModified(l)) continue;

                    var (sheet, row, col) = locator.Locate(StaffLeavesTableName, StaffLeaveAliases, "Leave ID", l.LeaveID,
                        hasIsApprovedColumn ? "Review Status" : hasLeaveStatusColumn ? "Status" : "Source");
                    result.Errors.Add(new ValidationIssue(ValidationSeverity.Error, sheet, StaffLeavesTableName, row, col,
                        hasIsApprovedColumn ? "Review Status" : hasLeaveStatusColumn ? "Status" : "Source",
                        $"Leave #{l.LeaveID} ({l.LeaveType} on {LeaveRangeText(l)}) cannot be Approved without attaching a Leave / MC Source File."));
                }
            }
        }

        // c. Unified Source File policy across the 5 child tables.
        SourceFilePolicy.ValidateTable(result.Data, VehicleLicenseFileRule, locator, result.Errors, result.Warnings, offline);
        SourceFilePolicy.ValidateTable(result.Data, SkillLicenseFileRule, locator, result.Errors, result.Warnings, offline);
        SourceFilePolicy.ValidateTable(result.Data, WorkPermitFileRule, locator, result.Errors, result.Warnings, offline);
        SourceFilePolicy.ValidateTable(result.Data, SalaryFileRule, locator, result.Errors, result.Warnings, offline);
        SourceFilePolicy.ValidateTable(result.Data, LeaveFileRule, locator, result.Errors, result.Warnings, offline);
        return result;
    }

    /// <summary>Single date, or <c>dd/MM/yyyy–dd/MM/yyyy</c> when the leave spans a range.</summary>
    private static string LeaveRangeText(StaffLeave l) => l.EffectiveEndDate > l.LeaveDate
        ? $"{l.LeaveDate:dd/MM/yyyy}–{l.EffectiveEndDate:dd/MM/yyyy}"
        : $"{l.LeaveDate:dd/MM/yyyy}";

    private static void BackfillChildren(StaffRecord s)
    {
        string name = s.StaffDetails?.StaffName ?? string.Empty;
        foreach (var l in s.VehicleLicenses ?? new()) { if (l.StaffID <= 0) l.StaffID = s.StaffID; if (string.IsNullOrWhiteSpace(l.StaffName)) l.StaffName = name; }
        foreach (var l in s.SkillLicenses ?? new()) { if (l.StaffID <= 0) l.StaffID = s.StaffID; if (string.IsNullOrWhiteSpace(l.StaffName)) l.StaffName = name; }
        foreach (var p in s.WorkPermits ?? new()) { if (p.StaffID <= 0) p.StaffID = s.StaffID; if (string.IsNullOrWhiteSpace(p.StaffName)) p.StaffName = name; }
        foreach (var w in s.Salaries ?? new()) { if (w.StaffID <= 0) w.StaffID = s.StaffID; if (string.IsNullOrWhiteSpace(w.StaffName)) w.StaffName = name; }
        foreach (var l in s.Leaves ?? new()) { if (l.StaffID <= 0) l.StaffID = s.StaffID; if (string.IsNullOrWhiteSpace(l.StaffName)) l.StaffName = name; }
    }

    /// <summary>
    /// Keeps the server approval trail: sheets without a 'Status' column restore it from the baseline; an already
    /// Approved row keeps its original approver; newly Approved rows are stamped with the current user / today;
    /// Unapproved / Pending_Claims / Rejected rows clear the trail. 'Review Status' (when present) and 'Status' are kept
    /// consistent: if they disagree, the one the user edited (differs from the server baseline) wins, else 'Review Status'.
    /// </summary>
    private static void NormalizeLeaveApproval(StaffLeave l, bool hasLeaveStatusColumn, bool hasReviewStatusColumn)
    {
        if (l == null) return;
        bool hasBaseline = ServerSyncCommands.TryGetBaselineLeaveApproval(l.LeaveID, out var bl);
        if (!hasLeaveStatusColumn && !hasReviewStatusColumn)
        {
            if (hasBaseline)
            {
                l.Status = bl.Status;
                l.ApprovedBy = bl.ApprovedBy;
                l.ApprovedDate = bl.ApprovedDate;
            }
        }
        else if (hasReviewStatusColumn && (!hasLeaveStatusColumn || l.ReviewStatus != ReviewPolicy.MapLeaveStatus(l.Status)))
        {
            bool statusEdited = hasLeaveStatusColumn && hasBaseline && ReviewPolicy.MapLeaveStatus(bl.Status) == l.ReviewStatus;
            if (!statusEdited)
            {
                if (l.ReviewStatus == ReviewStatus.Approved) l.Status = StaffLeaveStatus.Approved;
                else if (l.ReviewStatus == ReviewStatus.Rejected) l.Status = StaffLeaveStatus.Rejected;
                else if (l.Status is StaffLeaveStatus.Approved or StaffLeaveStatus.Rejected) l.Status = StaffLeaveStatus.Unapproved;
            }
        }

        if (!hasLeaveStatusColumn && !hasReviewStatusColumn)
        {
            // baseline restored above
        }
        else if (l.Status == StaffLeaveStatus.Rejected)
        {
            l.ApprovedBy = string.Empty;
            l.ApprovedDate = null;
        }
        else if (l.Status == StaffLeaveStatus.Approved)
        {
            if (ServerSyncCommands.TryGetBaselineLeaveApproval(l.LeaveID, out var prev)
                && prev.Status == StaffLeaveStatus.Approved && !string.IsNullOrWhiteSpace(prev.ApprovedBy))
            {
                l.ApprovedBy = prev.ApprovedBy;
                l.ApprovedDate = prev.ApprovedDate ?? DateOnly.FromDateTime(DateTime.Today);
            }
            else
            {
                if (string.IsNullOrWhiteSpace(l.ApprovedBy)) l.ApprovedBy = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
                l.ApprovedDate ??= DateOnly.FromDateTime(DateTime.Today);
            }
        }
        else
        {
            l.ApprovedBy = string.Empty;
            l.ApprovedDate = null;
            l.Status = !StaffLeave.IsFileExemptLeaveType(l.LeaveType) && !StaffFilesCoordinator.HasProofFor(l)
                ? StaffLeaveStatus.Pending_Claims
                : StaffLeaveStatus.Unapproved;
        }

        // Keep ReviewStatus (and the IsApproved compat flag) consistent with Status; stamp the reviewer on a decision change.
        var mapped = ReviewPolicy.MapLeaveStatus(l.Status);
        if (mapped != ReviewStatus.Pending_Review && (!hasBaseline || ReviewPolicy.MapLeaveStatus(bl.Status) != mapped))
        {
            l.ReviewedBy = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
            l.ReviewedAt = DateTime.Now;
        }
        l.ReviewStatus = mapped;
    }

    /// <summary>Stamps ReviewedBy / ReviewedAt on child rows whose ReviewStatus differs from the saved baseline (or new rows entered non-Approved).</summary>
    private static void StampReviewChanges(StaffRecord s, ISet<string> tablesWithReviewColumn)
    {
        // Stamps only on a real Review Status change vs. baseline. Tables lacking the column keep the baseline status
        // (the property default 'Approved' is not a user edit). Strict re-review / EditNoApprove resets run afterwards and clear the trail.
        void Stamp(string table, long id, IReviewableRow r)
        {
            if (r == null) return;
            bool hasBaseline = ServerSyncCommands.TryGetBaselineReview(table, id, out var baseline);
            if (!tablesWithReviewColumn.Contains(table))
            {
                if (hasBaseline) r.ReviewStatus = baseline;
                return;
            }
            bool changed = hasBaseline ? baseline != r.ReviewStatus : id <= 0 && r.ReviewStatus != ReviewStatus.Approved;
            if (!changed) return;
            r.ReviewedBy = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
            r.ReviewedAt = DateTime.UtcNow;
        }
        Stamp("staff", s.StaffID, s);
        foreach (var l in s.VehicleLicenses ?? new()) Stamp("vehicle", l.VehicleLicenseID, l);
        foreach (var l in s.SkillLicenses ?? new()) Stamp("skill", l.SkillLicenseID, l);
        foreach (var p in s.WorkPermits ?? new()) Stamp("permit", p.PermitID, p);
        foreach (var w in s.Salaries ?? new()) Stamp("salary", w.SalaryID, w);
    }

    /// <summary>Normalized header set of a table, or null when the sheet/table could not be read.</summary>
    private static HashSet<string>? GetTableHeaders(string tableName, string[] aliases)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return null;
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, aliases, aliases[0]);
            if (ws == null) return null;
            dynamic lo = ws.ListObjects[tableName];
            int cols = (int)lo.Range.Columns.Count;
            object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, cols);
            int r0 = hdr.GetLowerBound(0), c0 = hdr.GetLowerBound(1);
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int c = 0; c < cols; c++)
                set.Add(TableMapper.NormalizeHeader(hdr[r0, c0 + c]?.ToString() ?? string.Empty));
            return set;
        }
        catch { return null; }
    }

    /// <summary>Copies baseline (server) values for optional AllStaffsTable columns absent from the workbook.</summary>
    private static void RestoreMissingStaffHeaders(StaffRecord s, HashSet<string> headers, StaffDetails bl)
    {
        s.StaffDetails ??= new StaffDetails();
        var d = s.StaffDetails;
        bool Missing(string h) => !headers.Contains(TableMapper.NormalizeHeader(h));
        if (Missing("Short Name")) d.StaffShortName = bl.StaffShortName;
        if (Missing("Nickname")) d.Nickname = bl.Nickname;
        if (Missing("Company")) d.Company = bl.Company;
        if (Missing("IC Number")) d.NRIC = bl.NRIC;
        if (Missing("Passport Number")) d.Passport = bl.Passport;
        if (Missing("Phone Number")) d.Phone = bl.Phone;
        if (Missing("Email")) d.Email = bl.Email;
        if (Missing("Join Date")) d.JoinDate = bl.JoinDate;
        if (Missing("Resign Date")) d.ResignDate = bl.ResignDate;
        if (Missing("Contract Status")) d.ContractStatus = bl.ContractStatus;
        if (Missing("Job Title")) d.JobTitle = bl.JobTitle;
        if (Missing("Nationality")) d.Nationality = bl.Nationality;
        if (Missing("Passport Expiry Date")) d.PassportExpiryDate = bl.PassportExpiryDate;
        if (Missing("Bank Name")) d.BankName = bl.BankName;
        if (Missing("Bank Account")) d.BankAccount = bl.BankAccount;
        if (Missing("EPF No")) d.EpfNo = bl.EpfNo;
        if (Missing("SOCSO No")) d.SocsoNo = bl.SocsoNo;
        if (Missing("Tax No")) d.TaxNo = bl.TaxNo;
        if (Missing("AL Entitlement")) d.AnnualLeaveEntitlement = bl.AnnualLeaveEntitlement;
        if (Missing("MC Entitlement")) d.MedicalLeaveEntitlement = bl.MedicalLeaveEntitlement;
    }

    /// <summary>Bulk header read: true when <paramref name="tableName"/> has a column named <paramref name="header"/>.</summary>
    private static bool TableHasHeader(string tableName, string[] aliases, string header)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return false;
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, aliases, aliases[0]);
            if (ws == null) return false;
            dynamic lo = ws.ListObjects[tableName];
            int cols = (int)lo.Range.Columns.Count;
            object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, cols);
            string want = TableMapper.NormalizeHeader(header);
            int r0 = hdr.GetLowerBound(0), c0 = hdr.GetLowerBound(1);
            for (int c = 0; c < cols; c++)
                if (string.Equals(TableMapper.NormalizeHeader(hdr[r0, c0 + c]?.ToString() ?? string.Empty), want, StringComparison.OrdinalIgnoreCase))
                    return true;
        }
        catch { }
        return false;
    }

    // =========================================================================
    // 2a. SOURCE FILE POLICY + PERSONAL LOCAL CHILD DRAFTS
    // =========================================================================
    private static void BackfillLicense(StaffRecord s, StaffLicenseBase l)
    {
        if (l.StaffID <= 0) l.StaffID = s.StaffID;
        if (string.IsNullOrWhiteSpace(l.StaffName)) l.StaffName = s.StaffDetails.StaffName;
    }

    private static string StaffKey(long id) => id.ToString(System.Globalization.CultureInfo.InvariantCulture);

    private static readonly ChildSourceFileRule<StaffRecord, VehicleLicense> VehicleLicenseFileRule = new()
    {
        ScopeKey = "staff_vehicle_licenses",
        ExcelTable = "VehicleLicensesTable",
        SheetAliases = VehicleLicenseAliases,
        IdHeader = "Vehicle License ID",
        GetCollection = s => s.VehicleLicenses,
        SetCollection = (s, list) => s.VehicleLicenses = list,
        GetId = l => l.VehicleLicenseID,
        SetId = (l, id) => l.VehicleLicenseID = id,
        GetParentKey = s => StaffKey(s.StaffID),
        GetChildParentKey = l => StaffKey(l.StaffID),
        BackfillFromParent = BackfillLicense,
        OrderChildren = list => list.OrderByDescending(l => l.RenewDate).ThenByDescending(l => l.VehicleLicenseID).ToList(),
        IsValidRow = l => l.StaffID > 0 && l.VehicleLicenseClass != VehicleLicenseClass.None,
        IsSavedServerRow = l => ServerSyncCommands.IsSavedVehicleLicense(l.VehicleLicenseID),
        IsCoreModified = ServerSyncCommands.IsVehicleLicenseCoreModified,
        HasProof = l => StaffFilesCoordinator.HasProofFor(l),
        DescribeRow = (s, l) => $"Vehicle License #{l.VehicleLicenseID} ({l.VehicleLicenseClass}) of Staff #{s.StaffID} ({s.StaffDetails.StaffName})",
        OnMarkAsLocalDraft = l => l.SourceFileDisplay = FileButtonCellStyler.DraftAttachLabel
    };

    private static readonly ChildSourceFileRule<StaffRecord, SkillLicense> SkillLicenseFileRule = new()
    {
        ScopeKey = "staff_skill_licenses",
        ExcelTable = "SkillLicensesTable",
        SheetAliases = SkillLicenseAliases,
        IdHeader = "Skill License ID",
        GetCollection = s => s.SkillLicenses,
        SetCollection = (s, list) => s.SkillLicenses = list,
        GetId = l => l.SkillLicenseID,
        SetId = (l, id) => l.SkillLicenseID = id,
        GetParentKey = s => StaffKey(s.StaffID),
        GetChildParentKey = l => StaffKey(l.StaffID),
        BackfillFromParent = BackfillLicense,
        OrderChildren = list => list.OrderByDescending(l => l.RenewDate).ThenByDescending(l => l.SkillLicenseID).ToList(),
        IsValidRow = l => l.StaffID > 0 && !string.IsNullOrWhiteSpace(l.SkillLicenseType),
        IsSavedServerRow = l => ServerSyncCommands.IsSavedSkillLicense(l.SkillLicenseID),
        IsCoreModified = ServerSyncCommands.IsSkillLicenseCoreModified,
        HasProof = l => StaffFilesCoordinator.HasProofFor(l),
        DescribeRow = (s, l) => $"Skill License #{l.SkillLicenseID} ({l.SkillLicenseType}) of Staff #{s.StaffID} ({s.StaffDetails.StaffName})",
        OnMarkAsLocalDraft = l => l.SourceFileDisplay = FileButtonCellStyler.DraftAttachLabel
    };

    private static readonly ChildSourceFileRule<StaffRecord, WorkPermit> WorkPermitFileRule = new()
    {
        ScopeKey = "staff_work_permits",
        ExcelTable = WorkPermitsTableName,
        SheetAliases = WorkPermitAliases,
        IdHeader = "Permit ID",
        GetCollection = s => s.WorkPermits,
        SetCollection = (s, list) => s.WorkPermits = list,
        GetId = p => p.PermitID,
        SetId = (p, id) => p.PermitID = id,
        GetParentKey = s => StaffKey(s.StaffID),
        GetChildParentKey = p => StaffKey(p.StaffID),
        BackfillFromParent = BackfillLicense,
        OrderChildren = list => list.OrderByDescending(p => p.RenewDate).ThenByDescending(p => p.PermitID).ToList(),
        IsValidRow = p => p.StaffID > 0,
        IsSavedServerRow = p => ServerSyncCommands.IsSavedWorkPermit(p.PermitID),
        IsCoreModified = ServerSyncCommands.IsWorkPermitCoreModified,
        HasProof = p => StaffFilesCoordinator.HasProofFor(p),
        DescribeRow = (s, p) => $"Work Permit #{p.PermitID} ({(string.IsNullOrWhiteSpace(p.PermitNumber) ? "no number" : p.PermitNumber)}) of Staff #{s.StaffID} ({s.StaffDetails.StaffName})",
        OnMarkAsLocalDraft = p => p.SourceFileDisplay = FileButtonCellStyler.DraftAttachLabel
    };

    private static readonly ChildSourceFileRule<StaffRecord, StaffSalary> SalaryFileRule = new()
    {
        ScopeKey = "staff_salaries",
        ExcelTable = StaffSalaryTableName,
        SheetAliases = StaffSalaryAliases,
        IdHeader = "Salary ID",
        GetCollection = s => s.Salaries,
        SetCollection = (s, list) => s.Salaries = list,
        GetId = w => w.SalaryID,
        SetId = (w, id) => w.SalaryID = id,
        GetParentKey = s => StaffKey(s.StaffID),
        GetChildParentKey = w => StaffKey(w.StaffID),
        BackfillFromParent = (s, w) =>
        {
            if (w.StaffID <= 0) w.StaffID = s.StaffID;
            if (string.IsNullOrWhiteSpace(w.StaffName)) w.StaffName = s.StaffDetails.StaffName;
        },
        OrderChildren = list => list.OrderByDescending(w => w.EffectiveDate).ThenBy(w => w.StaffID).ToList(),
        IsValidRow = w => w.StaffID > 0 && w.SalaryRate > 0m && w.SalaryBasis != SalaryBasis.None,
        IsSavedServerRow = w => ServerSyncCommands.IsSavedSalary(w.SalaryID),
        IsCoreModified = ServerSyncCommands.IsSalaryCoreModified,
        HasProof = w => StaffFilesCoordinator.HasProofFor(w),
        DescribeRow = (s, w) => $"Salary #{w.SalaryID} ({w.EffectiveDate:dd/MM/yyyy}, {w.SalaryRate:N2} {w.SalaryBasis}) of Staff #{s.StaffID} ({s.StaffDetails.StaffName})",
        OnMarkAsLocalDraft = w => w.SourceFileDisplay = FileButtonCellStyler.DraftAttachLabel,
        DraftIdentity = w => $"{w.StaffID}|{w.EffectiveDate:yyyyMMdd}|{w.SalaryBasis}|{w.SalaryRate:F2}"
    };

    private static readonly ChildSourceFileRule<StaffRecord, StaffLeave> LeaveFileRule = new()
    {
        ScopeKey = "staff_leaves",
        ExcelTable = StaffLeavesTableName,
        SheetAliases = StaffLeaveAliases,
        IdHeader = "Leave ID",
        GetCollection = s => s.Leaves,
        SetCollection = (s, list) => s.Leaves = list,
        GetId = l => l.LeaveID,
        SetId = (l, id) => l.LeaveID = id,
        GetParentKey = s => StaffKey(s.StaffID),
        GetChildParentKey = l => StaffKey(l.StaffID),
        BackfillFromParent = (s, l) =>
        {
            if (l.StaffID <= 0) l.StaffID = s.StaffID;
            if (string.IsNullOrWhiteSpace(l.StaffName)) l.StaffName = s.StaffDetails.StaffName;
        },
        OrderChildren = list => list.OrderByDescending(l => l.LeaveDate).ThenByDescending(l => l.LeaveID).ToList(),
        IsValidRow = l => l.StaffID > 0 && l.LeaveDay > 0m,
        IsSavedServerRow = l => ServerSyncCommands.IsSavedLeave(l.LeaveID),
        IsCoreModified = ServerSyncCommands.IsLeaveCoreModified,
        IsExempt = l => StaffLeave.IsFileExemptLeaveType(l.LeaveType),
        HasProof = l => StaffFilesCoordinator.HasProofFor(l),
        DescribeRow = (s, l) => $"Leave #{l.LeaveID} ({l.LeaveType} on {LeaveRangeText(l)}) of Staff #{s.StaffID} ({s.StaffDetails.StaffName})",
        OnMarkAsLocalDraft = l => l.SourceFileDisplay = FileButtonCellStyler.DraftAttachLabel,
        MinDraftTempId = StaffLeave.ManualLeaveIdFloor
    };

    /// <summary>
    /// Save path: strips new, non-exempt, file-less child rows into personal local Drafts (per table scope). Skipped
    /// until a server load captured baselines, so saved rows are never mistaken for new ones (e.g. offline startup).
    /// </summary>
    internal static void PartitionAndPersistChildDrafts(List<StaffRecord> staffList, bool allowClearDrafts)
    {
        if (staffList == null) return;
        if (!ServerSyncCommands.HasServerBaseline)
        {
            AppLogger.Info("[StaffManager] Child Draft partition skipped: no server baseline captured yet.");
            return;
        }
        SourceFilePolicy.PartitionAndPersistDrafts(staffList, VehicleLicenseFileRule, allowClearDrafts);
        SourceFilePolicy.PartitionAndPersistDrafts(staffList, SkillLicenseFileRule, allowClearDrafts);
        SourceFilePolicy.PartitionAndPersistDrafts(staffList, WorkPermitFileRule, allowClearDrafts);
        SourceFilePolicy.PartitionAndPersistDrafts(staffList, SalaryFileRule, allowClearDrafts);
        SourceFilePolicy.PartitionAndPersistDrafts(staffList, LeaveFileRule, allowClearDrafts);
    }

    /// <summary>Load path: re-attaches persisted personal Drafts to their staff under temporary IDs.</summary>
    internal static void MergePersistedChildDrafts(List<StaffRecord> staffList)
    {
        if (staffList == null || staffList.Count == 0) return;
        SourceFilePolicy.MergePersistedDrafts(staffList, VehicleLicenseFileRule);
        SourceFilePolicy.MergePersistedDrafts(staffList, SkillLicenseFileRule);
        SourceFilePolicy.MergePersistedDrafts(staffList, WorkPermitFileRule);
        SourceFilePolicy.MergePersistedDrafts(staffList, SalaryFileRule);
        SourceFilePolicy.MergePersistedDrafts(staffList, LeaveFileRule);
    }

    public static void PopulateWorksheet(List<StaffRecord> records)
    {
        StaffFilesCoordinator.PrepareForPopulate(records);
        WorkbookMapper.PopulateMasterAndChildren(Mapping, records);
    }

    // =========================================================================
    // 2b. PER-ROW SALARY NUMBER FORMATS ("/mth" vs "/day")
    // =========================================================================
    /// <summary>
    /// Post-populate: applies the monthly / daily salary number format per row to AllStaffsTable[Current Salary],
    /// StaffSalaryTable[Salary Rate] and StaffSalaryTable[Salary Before]. Key columns are read in one bulk call;
    /// contiguous rows sharing a format are written as one range. Blank / em-dash cells are left untouched. Never
    /// selects or activates.
    /// </summary>
    private static void ApplySalaryRowFormats(object wbObj, List<StaffRecord> masters)
    {
        try
        {
            var basisById = masters
                .Where(s => s.StaffID > 0)
                .GroupBy(s => s.StaffID)
                .ToDictionary(g => g.Key, g => g.First().StaffDetails.CurrentSalaryBasis);

            // Salary Before basis keyed by (Staff ID, Date): unique per staff after SQL Payroll reconstruction.
            var beforeBasisByKey = new Dictionary<(long, DateOnly), SalaryBasis>();
            foreach (var s in masters.Where(s => s.StaffID > 0))
            {
                s.ResolveSalaryBeforeBases();
                foreach (var row in s.Salaries.Where(r => r.SalaryBefore.HasValue))
                    beforeBasisByKey[(s.StaffID, row.EffectiveDate)] = row.SalaryBeforeBasis;
            }

            SheetOperations.RunFrozen(() =>
            {
                // a. AllStaffsTable[Current Salary]: basis looked up by Staff ID.
                dynamic? masterWs = SheetMapperHelper.ResolveSheetSafely(wbObj, MasterSheetAliases, MasterSheetName);
                if (masterWs != null)
                {
                    ApplyPerRowFormat((object)masterWs, MasterTableName, "Staff ID", "Current Salary", key =>
                    {
                        long id = TableMapper.ParseLong(key);
                        return id > 0 && basisById.TryGetValue(id, out var b) ? b : SalaryBasis.Monthly;
                    });
                }

                dynamic? salaryWs = SheetMapperHelper.ResolveSheetSafely(wbObj, StaffSalaryAliases, StaffSalariesSheetName);
                if (salaryWs != null)
                {
                    // b. StaffSalaryTable[Salary Rate]: basis read from the row's own New Salary Basis cell.
                    ApplyPerRowFormat((object)salaryWs, StaffSalaryTableName, "New Salary Basis", "Salary Rate", key =>
                        Enum.TryParse<SalaryBasis>(Convert.ToString(key)?.Trim(), ignoreCase: true, out var b) ? b : SalaryBasis.Monthly);

                    // c. StaffSalaryTable[Salary Before]: basis of the preceding revision (SalaryBeforeBasis).
                    ApplySalaryBeforeFormats((object)salaryWs, beforeBasisByKey);
                }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] Applying salary row formats failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Formats StaffSalaryTable[Salary Before] per row with <see cref="StaffSalary.SalaryBeforeBasis"/>, matched by the
    /// row's (Staff ID, Date). Staff ID / Date are bulk-read once; formats are written in contiguous runs.
    /// </summary>
    private static void ApplySalaryBeforeFormats(object wsObj, IReadOnlyDictionary<(long, DateOnly), SalaryBasis> beforeBasisByKey)
    {
        dynamic ws = wsObj;
        dynamic? table = null;
        try { table = ws.ListObjects[StaffSalaryTableName]; } catch { }
        if (table == null) return;

        dynamic? idBody = null, dateBody = null;
        try { idBody = table.ListColumns["Staff ID"].DataBodyRange; } catch { }
        try { dateBody = table.ListColumns["Date"].DataBodyRange; } catch { }
        if (idBody == null || dateBody == null) return;

        int rows = (int)idBody.Rows.Count;
        if (rows <= 0) return;

        object[,] ids = TableMapper.GetRange2DValues(idBody, rows, 1);
        object[,] dates = TableMapper.GetRange2DValues(dateBody, rows, 1);
        int i0 = ids.GetLowerBound(0), ic = ids.GetLowerBound(1);
        int d0 = dates.GetLowerBound(0), dc = dates.GetLowerBound(1);

        var basisAt = new SalaryBasis[rows];
        for (int i = 0; i < rows; i++)
        {
            long id = TableMapper.ParseLong(ids[i0 + i, ic]);
            DateOnly? date = TableMapper.ParseDateOnly(dates[d0 + i, dc]);
            basisAt[i] = id > 0 && date.HasValue && beforeBasisByKey.TryGetValue((id, date.Value), out var b) && b != SalaryBasis.None
                ? b
                : SalaryBasis.Monthly;
        }

        ApplyPerRowFormat(wsObj, StaffSalaryTableName, "Staff ID", "Salary Before", _ => SalaryBasis.Monthly, rowIndex => basisAt[rowIndex]);
    }

    private static void ApplyPerRowFormat(object wsObj, string tableName, string keyHeader, string valueHeader,
        Func<object?, SalaryBasis> basisFor, Func<int, SalaryBasis>? basisAtRow = null)
    {
        dynamic ws = wsObj;
        dynamic? table = null;
        try { table = ws.ListObjects[tableName]; } catch { }
        if (table == null) return;

        dynamic? keyBody = null, valueBody = null;
        try { keyBody = table.ListColumns[keyHeader].DataBodyRange; } catch { }
        try { valueBody = table.ListColumns[valueHeader].DataBodyRange; } catch { }
        if (keyBody == null || valueBody == null) return;

        int rows = (int)valueBody.Rows.Count;
        if (rows <= 0) return;

        object[,] keys = TableMapper.GetRange2DValues(keyBody, rows, 1);
        object[,] values = TableMapper.GetRange2DValues(valueBody, rows, 1);
        int k0 = keys.GetLowerBound(0), kc = keys.GetLowerBound(1);
        int v0 = values.GetLowerBound(0), vc = values.GetLowerBound(1);

        string? FormatAt(int i)
        {
            object? raw = values[v0 + i, vc];
            if (raw == null) return null;
            if (raw is string s && (s.Trim().Length == 0 || s.Trim() == "—" || s.Trim() == "-")) return null;
            SalaryBasis basis = basisAtRow != null ? basisAtRow(i) : basisFor(keys[k0 + i, kc]);
            return basis == SalaryBasis.Daily ? RuleRegistry.WageDailyFormat : RuleRegistry.WageMonthlyFormat;
        }

        // Contiguous runs of the same format -> one NumberFormat write per run.
        SheetMapperHelper.ApplyColumnNumberFormats((object)ws, (object)valueBody, rows, FormatAt);
    }

    // =========================================================================
    // 3. SKILL LICENSE TYPES (AUXILIARY REFERENCE TABLE)
    // =========================================================================
    /// <summary>Populate-time path: server in Online Mode, local snapshot in Offline Mode (decided inside the fetch).</summary>
    /// <summary>Leave types users may enter on the editable Staff Leaves sheet (<see cref="AttendanceStatus"/> names).</summary>
    private static readonly string[] LeaveTypeValues = { "Annual_Leave", "Medical_Leave", "Unpaid_Leave" };

    private static void PopulateSkillLicenseTypesFromCache(object wbObj)
    {
        try
        {
            // Online: PostgreSQL only. Offline: FetchSkillLicenseTypesFromDb reads the local snapshot.
            WriteSkillLicenseTypes(wbObj, ServerSyncCommands.FetchSkillLicenseTypesFromDb());
        }
        catch { }
    }

    public static void PopulateSkillLicenseTypesTable(bool showDialogIfFailed = false)
    {
        dynamic xlApp = ExcelDnaUtil.Application;

        try
        {
            // Events are restored before the catch block can show a MessageBox.
            using (SheetOperations.FreezeEventsOnly((object?)xlApp))
            {
                dynamic? wb = xlApp.ActiveWorkbook;
                if (wb == null) return;

                // FetchSkillLicenseTypesFromDb already falls back to the offline cache only when the server is unreachable.
                WriteSkillLicenseTypes((object)wb, ServerSyncCommands.FetchSkillLicenseTypesFromDb());
            }
        }
        catch (Exception ex)
        {
            if (showDialogIfFailed)
                System.Windows.Forms.MessageBox.Show(Loc.T("staff.sheet.skillTypesFailed", ex.Message));
        }
    }

    private static void WriteSkillLicenseTypes(object wbObj, List<SkillLicenseType>? types)
    {
        // Always populate the emoji palette so the 'Display Icon' dropdown works even on an empty table.
        DataList.SyncValues("DisplayIconList", SkillCatalog.DisplayIcons);
        DataList.SyncValues("LeaveTypeList", LeaveTypeValues);

        dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SkillLicenseAliases, "Skill Licenses");
        if (types == null || types.Count == 0)
        {
            if (ws != null) _skillTypeNameByRow = SnapshotSkillLicenseTypeRows(ws);
            return;
        }
        if (ws == null) return;

        TableMapper.PopulateTableSafe<SkillLicenseType>((object)ws, "SkillLicenseTypesTable", types);
        var names = types.Select(t => t.SkillLicenseName).Where(n => !string.IsNullOrWhiteSpace(n)).ToList();
        DataList.SyncValues("SkillLicenseTypeList", names);
        _skillTypeNameByRow = SnapshotSkillLicenseTypeRows(ws);
    }

    // =========================================================================
    // 4. SKILL LICENSE TYPE RENAME CASCADE (Excel-side)
    // =========================================================================
    private const string SkillTypeTableName = "SkillLicenseTypesTable";
    private const string SkillLicensesTableName = "SkillLicensesTable";
    private const string SkillTypeHeader = "Skill License Type";

    private static Dictionary<int, string> _skillTypeNameByRow = new();
    private static readonly Action<dynamic, dynamic> _skillTypeObserver = OnSkillLicenseTypesChanged;
    private static bool _skillTypeCascadeHooked;
    private static bool _isCascadingSkillTypeRename;

    internal static void RegisterSkillTypeCascadeHooks()
    {
        if (_skillTypeCascadeHooked) return;
        _skillTypeCascadeHooked = true;
        ParameterCells.RegisterChangeObserver(_skillTypeObserver);
    }

    internal static void UnregisterSkillTypeCascadeHooks()
    {
        ParameterCells.UnregisterChangeObserver(_skillTypeObserver);
        _skillTypeCascadeHooked = false;
    }

    private static dynamic? GetTypeColumnBody(dynamic ws, string tableName)
    {
        try
        {
            dynamic table = ws.ListObjects[tableName];
            return table.ListColumns[SkillTypeHeader].DataBodyRange;
        }
        catch { return null; }
    }

    private static Dictionary<int, string> SnapshotSkillLicenseTypeRows(dynamic ws)
    {
        var result = new Dictionary<int, string>();
        try
        {
            dynamic? body = GetTypeColumnBody(ws, SkillTypeTableName);
            if (body == null) return result;

            int rows = (int)body.Rows.Count;
            int firstRow = (int)body.Row;
            object[,] grid = TableMapper.GetRange2DValues(body, rows, 1);
            int lower = grid.GetLowerBound(0);
            for (int i = 0; i < rows; i++)
            {
                string text = Convert.ToString(grid[lower + i, grid.GetLowerBound(1)])?.Trim() ?? string.Empty;
                result[firstRow + i] = text;
            }
        }
        catch { }
        return result;
    }

    private static void OnSkillLicenseTypesChanged(dynamic sh, dynamic target)
    {
        try
        {
            if (_isCascadingSkillTypeRename) return;
            if (SheetOperations.IsMasterTemplateFile() || SheetOperations.IsTemplateEditMode) return;
            if (!SheetOperations.IsModuleWorkbook(null, Events.StaffSyncDescriptor)) return;

            string sheetName = (string)sh.Name;
            if (!SkillLicenseAliases.Any(a => a.Equals(sheetName, StringComparison.OrdinalIgnoreCase))) return;

            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? typeColBody = GetTypeColumnBody(sh, SkillTypeTableName);
            if (!SheetOperations.Hits(xlApp, target, typeColBody)) return;

            int editedRow = (int)target.Row;
            bool isSingleCell = (int)target.Rows.Count == 1 && (int)target.Columns.Count == 1;

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    dynamic app = ExcelDnaUtil.Application;
                    dynamic? wb = app.ActiveWorkbook;
                    if (wb == null) return;
                    dynamic? ws = SheetMapperHelper.ResolveSheetSafely((object)wb, SkillLicenseAliases, "Skill Licenses");
                    if (ws == null) return;

                    Dictionary<int, string> currentByRow = SnapshotSkillLicenseTypeRows(ws);

                    if (isSingleCell
                        && _skillTypeNameByRow.Count == currentByRow.Count
                        && _skillTypeNameByRow.TryGetValue(editedRow, out string? oldName)
                        && !string.IsNullOrWhiteSpace(oldName)
                        && currentByRow.TryGetValue(editedRow, out string? newName)
                        && !string.IsNullOrWhiteSpace(newName)
                        && !oldName.Equals(newName, StringComparison.OrdinalIgnoreCase))
                    {
                        bool oldStillExists = currentByRow
                            .Any(kv => kv.Key != editedRow && kv.Value.Equals(oldName, StringComparison.OrdinalIgnoreCase));
                        if (!oldStillExists)
                        {
                            int updatedCount = 0;
                            _isCascadingSkillTypeRename = true;
                            try
                            {
                                SheetOperations.RunFrozen(() =>
                                {
                                    dynamic? bodyCol = GetTypeColumnBody(ws, SkillLicensesTableName);
                                    if (bodyCol != null)
                                    {
                                        int rowCount = (int)bodyCol.Rows.Count;
                                        object[,] grid = TableMapper.GetRange2DValues(bodyCol, rowCount, 1);
                                        int r0 = grid.GetLowerBound(0), c0 = grid.GetLowerBound(1);
                                        for (int i = 0; i < rowCount; i++)
                                        {
                                            string cell = Convert.ToString(grid[r0 + i, c0])?.Trim() ?? string.Empty;
                                            if (cell.Equals(oldName, StringComparison.OrdinalIgnoreCase))
                                            {
                                                grid[r0 + i, c0] = newName;
                                                updatedCount++;
                                            }
                                        }
                                        if (updatedCount > 0) bodyCol.Value2 = grid;
                                    }

                                    DataList.SyncValues("SkillLicenseTypeList",
                                        currentByRow.Values.Where(v => v.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).ToList());
                                });
                            }
                            finally { _isCascadingSkillTypeRename = false; }

                            if (updatedCount > 0)
                                SheetOperations.ShowStatusConfirmation($"Renamed skill license type '{oldName}' -> '{newName}' ({updatedCount} license row(s) updated).");
                        }
                    }

                    _skillTypeNameByRow = currentByRow;
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"[StaffManager] Skill type rename cascade warning: {ex.Message}");
                }
            });
        }
        catch { }
    }

    // =========================================================================
    // 3b. ALLOWANCE TYPES (AllowanceTypesTable; optional - quietly absent in older templates)
    // =========================================================================
    private const string AllowanceTypesTableName = "AllowanceTypesTable";

    /// <summary>Finds the worksheet hosting <see cref="AllowanceTypesTableName"/>, or null when the template has none.</summary>
    private static dynamic? FindAllowanceTypesSheet(object wbObj)
    {
        try
        {
            dynamic wb = wbObj;
            foreach (dynamic ws in wb.Worksheets)
            {
                foreach (dynamic lo in ws.ListObjects)
                {
                    if (string.Equals(Convert.ToString((object)lo.Name), AllowanceTypesTableName, StringComparison.OrdinalIgnoreCase))
                        return ws;
                }
            }
        }
        catch { }
        return null;
    }

    private static void PopulateAllowanceTypesFromCache(object wbObj)
    {
        try { WriteAllowanceTypes(wbObj, ServerSyncCommands.FetchAllowanceTypesFromDb()); }
        catch { }
    }

    public static void PopulateAllowanceTypesTable(bool showDialogIfFailed = false)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            using (SheetOperations.FreezeEventsOnly((object?)xlApp))
            {
                dynamic? wb = xlApp.ActiveWorkbook;
                if (wb == null) return;
                WriteAllowanceTypes((object)wb, ServerSyncCommands.FetchAllowanceTypesFromDb());
            }
        }
        catch (Exception ex)
        {
            if (showDialogIfFailed)
                System.Windows.Forms.MessageBox.Show(Loc.T("staff.sheet.allowanceTypesFailed", ex.Message));
        }
    }

    private static void WriteAllowanceTypes(object wbObj, List<AllowanceType>? types)
    {
        if (types == null || types.Count == 0) return; // keep user-typed rows when the catalog is empty/offline
        dynamic? ws = FindAllowanceTypesSheet(wbObj);
        if (ws == null) return;
        TableMapper.PopulateTableSafe<AllowanceType>((object)ws, AllowanceTypesTableName, types);
        DataList.SyncValues("AllowanceTypeList", types.Where(t => t.IsActive && !string.IsNullOrWhiteSpace(t.AllowanceName)).Select(t => t.AllowanceName));
    }

    /// <summary>Returns the sheet's allowance catalog, or null when the workbook has no <c>AllowanceTypesTable</c>.</summary>
    public static List<AllowanceType>? ExtractAllowanceTypes()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return null;
            dynamic? ws = FindAllowanceTypesSheet((object)wb);
            if (ws == null) return null;

            var distinct = TableMapper.ExtractFromTable<AllowanceType>((object)ws, AllowanceTypesTableName)
                .Where(t => !string.IsNullOrWhiteSpace(t.AllowanceName))
                .GroupBy(t => t.AllowanceName.Trim(), StringComparer.OrdinalIgnoreCase)
                .Select(g => { var t = g.First(); t.AllowanceName = g.Key; return t; })
                .ToList();
            DataList.SyncValues("AllowanceTypeList", distinct.Where(t => t.IsActive).Select(t => t.AllowanceName));
            return distinct;
        }
        catch { return null; }
    }

    public static List<SkillLicenseType> ExtractSkillLicenseTypes()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return new List<SkillLicenseType>();

            dynamic? sWs = SheetMapperHelper.ResolveSheetSafely((object)wb, SkillLicenseAliases, "Skill Licenses");
            if (sWs == null) return new List<SkillLicenseType>();

            var extracted = TableMapper.ExtractFromTable<SkillLicenseType>((object)sWs, "SkillLicenseTypesTable");
            var distinct = extracted
                .Where(t => !string.IsNullOrWhiteSpace(t.SkillLicenseName))
                .GroupBy(t => t.SkillLicenseName.Trim(), StringComparer.OrdinalIgnoreCase)
                .Select(g => new
                {
                    Name = g.Key,
                    Icon = g.Select(t => (t.DisplayIcon ?? string.Empty).Trim()).FirstOrDefault(i => i.Length > 0) ?? string.Empty
                })
                .OrderBy(x => x.Name)
                .Select((x, idx) => new SkillLicenseType
                {
                    SkillLicenseTypeID = idx + 1,
                    SkillLicenseName = x.Name,
                    DisplayIcon = x.Icon
                })
                .ToList();

            if (distinct.Count > 0)
            {
                DataList.SyncValues("SkillLicenseTypeList", distinct.Select(d => d.SkillLicenseName));
            }

            return distinct;
        }
        catch
        {
            return new List<SkillLicenseType>();
        }
    }
}
