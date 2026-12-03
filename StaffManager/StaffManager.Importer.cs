namespace SKSB_App.StaffManager;

using System.Globalization;
using System.Text.RegularExpressions;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.ThumbprintSync;
using SKSB_App.Core.Types;
using SKSB_App.Core.Types.Attributes;

// =========================================================================
// 1. SQL PAYROLL MAPPING RULES
// =========================================================================
public static class StaffImportConfig
{
    public const string DefaultDepartment = "Worker";

    /// <summary>Daily-rated salaries never exceed this; larger amounts are monthly salaries keyed with the wrong type.</summary>
    public const decimal DailySalaryAnomalyThreshold = 500m;

    /// <summary>Thumbprint controller name field length.</summary>
    public const int TerminalNameMaxLength = 23;

    public const string HrGroupOfficeStaff = "OFFICE STAFF";
    public const string HrGroupSiteWorker = "SITE WORKER";

    private static readonly string[] AllowedDepartments = { "Worker", "Admin", "Office" };

    /// <summary>Exact 1:1 mapping (case-insensitive) of SQL Payroll Department to Worker / Admin / Office; null otherwise.</summary>
    public static string? MapDepartment(string? rawDepartment)
    {
        if (string.IsNullOrWhiteSpace(rawDepartment)) return null;
        string clean = rawDepartment.Trim();
        return AllowedDepartments.FirstOrDefault(d => d.Equals(clean, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Parses SQL Payroll WAGESTYPE into a <see cref="SalaryBasis"/>. Returns null when the type is not recognised.</summary>
    public static SalaryBasis? ParseSalaryType(string? rawType)
    {
        string t = (rawType ?? string.Empty).Trim().ToUpperInvariant();
        return t switch
        {
            "DW-X" or "DAILY" => SalaryBasis.Daily,
            "MONTHLY" or "B.WAGES" or "DR" => SalaryBasis.Monthly,
            _ => null
        };
    }

    /// <summary>Basis for an amount: Daily amounts above the anomaly threshold are treated as Monthly.</summary>
    public static SalaryBasis ResolveBasis(string? rawType, decimal amount, out bool recognised, out bool anomaly)
    {
        SalaryBasis? parsed = ParseSalaryType(rawType);
        recognised = parsed.HasValue;
        SalaryBasis basis = parsed ?? SalaryBasis.Monthly;
        anomaly = basis == SalaryBasis.Daily && amount > DailySalaryAnomalyThreshold;
        return anomaly ? SalaryBasis.Monthly : basis;
    }
}

// =========================================================================
// 2. SYNC RESULT
// =========================================================================
public class StaffImportResult
{
    public List<StaffRecord> ImportedStaffs { get; set; } = new();
    public List<ImportSkippedRecord> AdvisoryItems { get; set; } = new();
    public bool ThumbprintChecked { get; set; }

    public const string AdvisoryBannerText =
        "Please fix the issues below directly in SQL Payroll (or on the thumbprint controller). " +
        "SKSB_App mirrors SQL Payroll read-only: until they are corrected there, the staff data viewed here " +
        "and committed to the system will be untrue or incomplete.";

    public ImportSummaryReport ToGenericReport() => new()
    {
        SourceSystemName = "SQL Payroll",
        EntityLabel = Loc.T("staff.import.entityLabel"),
        SuccessfullyImportedCount = ImportedStaffs.Count,
        FilteredExclusionCount = 0,
        FilterRuleDescription = Loc.T("staff.import.filterRule"),
        SkippedErrors = AdvisoryItems,
        AdvisoryBanner = Loc.T("staff.import.advisoryBanner"),
        SkippedSectionTitle = Loc.T("staff.import.skippedSectionTitle"),
        Title = AdvisoryItems.Count > 0 ? Loc.T("staff.import.titleAdvisories") : Loc.T("staff.import.titleSuccess"),
        FooterHint = Loc.T("staff.import.footerHint")
    };
}

// =========================================================================
// 3. SQL PAYROLL -> STAFF RECORDS (read-only direct Firebird sync)
// =========================================================================
public static class Importer
{
    private static readonly Regex RxReviseWages = new(@"Revise Wages from\s+([\d,\.]+)\s+to\s+([\d,\.]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex RxReviseWagesType = new(@"Revise Wages Type from\s+(\S+)\s+to\s+(\S+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex RxEmail = new(@"[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static string ParsePayrollEmail(string? rawEmail, out string? advisoryReason)
    {
        advisoryReason = null;
        string trimmed = (rawEmail ?? string.Empty).Trim();
        if (trimmed.Length == 0) return string.Empty;

        var matches = RxEmail.Matches(trimmed);
        if (matches.Count == 0)
        {
            advisoryReason = $"Email '{trimmed}' is not a valid email address (ignored).";
            return string.Empty;
        }

        string first = matches[0].Value;
        if (matches.Count > 1)
            advisoryReason = $"Multiple emails found in '{trimmed}'; using '{first}'.";
        else if (!string.Equals(trimmed, first, StringComparison.Ordinal))
            advisoryReason = $"Email '{trimmed}' contains extra text/notes; using '{first}'.";
        return first;
    }

    private const string CatStatus = "Status";
    private const string CatJoinDate = "Join Date";
    private const string CatDepartment = "Department";
    private const string CatSalaries = "Salaries";
    private const string CatProfile = "Profile";
    private const string CatLeaves = "Leaves";
    private const string CatThumbprint = "Thumbprint";

    /// <summary>
    /// Reads SQL Payroll directly (read-only) and rebuilds every staff profile + salary history, keeping licenses and
    /// server IDs / concurrency tokens from <paramref name="existingPgStaffs"/>. Throws when SQL Payroll is unreachable.
    /// </summary>
    public static StaffImportResult SyncFromSqlPayroll(List<StaffRecord>? existingPgStaffs)
    {
        var result = new StaffImportResult();
        var today = DateOnly.FromDateTime(DateTime.Today);

        var snapshot = new FirebirdPayrollService().FetchPayrollSnapshot();

        var pgById = (existingPgStaffs ?? new List<StaffRecord>())
            .Where(s => s.StaffID > 0)
            .GroupBy(s => s.StaffID)
            .ToDictionary(g => g.Key, g => g.First());

        var historyByCode = snapshot.WageHistory
            .GroupBy(h => (h.Code ?? string.Empty).Trim(), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.OrderBy(h => h.PostDate).ThenBy(h => h.AutoKey).ToList(), StringComparer.OrdinalIgnoreCase);

        var leavesByCode = snapshot.Leaves
            .GroupBy(l => NormalizeEnroll(l.Code), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);

        var seen = new HashSet<long>();

        foreach (var emp in snapshot.Employees)
        {
            string code = (emp.Code ?? string.Empty).Trim();
            string name = (emp.Name ?? string.Empty).Trim();

            // 3a. Identity
            if (!long.TryParse(code, NumberStyles.Integer, CultureInfo.InvariantCulture, out long staffId) || staffId <= 0)
            {
                Advise(result, CatProfile, "profile.invalidCode", "Non-numeric Employee Code",
                    "These employees were skipped because their Employee Code is not a positive number. Change the Code in SQL Payroll to a numeric Staff ID.",
                    code.Length == 0 ? "[Empty]" : code, name,
                    $"Code '{code}' is not a positive number. Skipped.");
                continue;
            }
            if (!seen.Add(staffId))
            {
                Advise(result, CatProfile, "profile.duplicateId", "Duplicate Staff ID",
                    "The same Staff ID appears more than once in SQL Payroll (codes with leading zeros?). Only the first row was used; make each Employee Code unique.",
                    code, name, $"Duplicate Staff ID {staffId}.");
                continue;
            }
            if (name.Length == 0)
            {
                Advise(result, CatProfile, "profile.missingName", "Employee missing Name",
                    "These employees were skipped because they have no Name in SQL Payroll. Enter the Name in SQL Payroll.",
                    code, "[Empty]", $"Staff ID {staffId} has no Name. Skipped.");
                continue;
            }

            pgById.TryGetValue(staffId, out var pg);

            // 3b. Employment status (strictly driven by Resign Date)
            //     Inactive with no Resign Date is auto-evaluated as Suspended.
            ContractStatus status = emp.ResignDate.HasValue && emp.ResignDate.Value <= today
                ? ContractStatus.Resigned
                : (!emp.IsActive && !emp.ResignDate.HasValue ? ContractStatus.Suspended : ContractStatus.Active);

            if (emp.IsActive && emp.ResignDate.HasValue)
            {
                Advise(result, CatStatus, "status.activeWithResignDate", "Active staff with a Resign Date",
                    "Untick 'Active' in SQL Payroll for these resigned staff. SKSB_App follows the Resign Date.",
                    code, name,
                    $"Resign Date {emp.ResignDate.Value:dd/MM/yyyy} (treated as {(status == ContractStatus.Resigned ? "Resigned" : "Active until that date")}).");
            }
            else if (!emp.IsActive && !emp.ResignDate.HasValue)
            {
                Advise(result, CatStatus, "status.inactiveNoResignDate", "Inactive staff with no Resign Date",
                    "Auto-evaluated as Suspended. In SQL Payroll, enter a Resign Date if they have left, or tick 'Active' if still working.",
                    code, name, "Inactive, no Resign Date (Suspended).");
            }

            DateOnly joinDate;
            if (emp.JoinDate.HasValue)
            {
                joinDate = emp.JoinDate.Value;
            }
            else
            {
                joinDate = pg?.StaffDetails?.JoinDate ?? today;
                if (emp.ResignDate.HasValue && emp.ResignDate.Value < joinDate) joinDate = emp.ResignDate.Value;
                if (status == ContractStatus.Active)
                {
                    Advise(result, CatJoinDate, "joindate.missing", "Active staff missing Join Date",
                        "Set the Join Date in SQL Payroll so salary history and attendance resolve correctly.",
                        code, name, $"No Join Date (using {joinDate:dd/MM/yyyy}).");
                }
            }
            if (emp.ResignDate.HasValue && emp.ResignDate.Value < joinDate)
            {
                Advise(result, CatJoinDate, "joindate.afterResign", "Resign Date earlier than Join Date",
                    "Correct the Join Date / Resign Date in SQL Payroll. Join Date was set to the Resign Date for now.",
                    code, name, $"Resign {emp.ResignDate.Value:dd/MM/yyyy} < Join {joinDate:dd/MM/yyyy}.");
                joinDate = emp.ResignDate.Value;
            }

            // 3c. Department (exact Worker / Admin / Office)
            string? mappedDept = StaffImportConfig.MapDepartment(emp.Department);
            string department = mappedDept ?? StaffImportConfig.DefaultDepartment;
            string rawDept = string.IsNullOrWhiteSpace(emp.Department) ? "(blank)" : emp.Department.Trim();
            string hrGroup = (emp.HrGroup ?? string.Empty).Trim();

            if (mappedDept == null)
            {
                Advise(result, CatDepartment, "dept.unrecognised", "Unrecognised Department in SQL Payroll",
                    "SKSB_App expects Department to be Worker, Admin, or Office (unrecognised values default to Worker). Update the Department in SQL Payroll.",
                    code, name, $"Department '{rawDept}'.");
            }

            bool deptIsWorkerLike = string.Equals(mappedDept, "Worker", StringComparison.OrdinalIgnoreCase) ||
                                    rawDept.Equals("PROJECT", StringComparison.OrdinalIgnoreCase);
            bool deptIsOfficeLike = string.Equals(mappedDept, "Office", StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(mappedDept, "Admin", StringComparison.OrdinalIgnoreCase);
            if (deptIsWorkerLike && hrGroup.Equals(StaffImportConfig.HrGroupOfficeStaff, StringComparison.OrdinalIgnoreCase))
            {
                Advise(result, CatDepartment, "dept.conflictOfficeGroup", "Department conflicts with HR Group 'OFFICE STAFF'",
                    "Set Department to Office/Admin, or correct the HR Group in SQL Payroll.",
                    code, name, $"Department '{rawDept}' vs HR Group '{hrGroup}'.");
            }
            else if (deptIsOfficeLike && hrGroup.Equals(StaffImportConfig.HrGroupSiteWorker, StringComparison.OrdinalIgnoreCase))
            {
                Advise(result, CatDepartment, "dept.conflictWorkerGroup", "Department conflicts with HR Group 'SITE WORKER'",
                    "Set Department to Worker, or correct the HR Group in SQL Payroll.",
                    code, name, $"Department '{rawDept}' vs HR Group '{hrGroup}'.");
            }

            // 3d. Contact & identity
            long nric = 0;
            if (!string.IsNullOrWhiteSpace(emp.NewIc))
            {
                string cleanIc = Regex.Replace(emp.NewIc, @"[^\d]", string.Empty);
                long.TryParse(cleanIc, NumberStyles.Integer, CultureInfo.InvariantCulture, out nric);
            }
            string phone = !string.IsNullOrWhiteSpace(emp.Mobile) ? emp.Mobile.Trim() : (emp.Phone1 ?? string.Empty).Trim();
            string email = ParsePayrollEmail(emp.Email, out string? emailAdvisory);
            if (emailAdvisory != null)
                Advise(result, CatProfile, "profile.invalidEmail", "Invalid or messy Email in SQL Payroll",
                    "Enter a single clean email address in SQL Payroll (remove extra notes, passwords, or extra addresses).",
                    code, name, emailAdvisory);

            var staff = new StaffRecord
            {
                StaffID = staffId,
                StaffDetails = new StaffDetails
                {
                    StaffName = name,
                    StaffShortName = !string.IsNullOrWhiteSpace(pg?.StaffDetails?.StaffShortName)
                        ? pg!.StaffDetails.StaffShortName
                        : RuleEvaluator.ApplyTextTransform(name, TransformKind.ShortNameFirstLast),
                    Department = department,
                    NRIC = nric,
                    Passport = (emp.Passport ?? string.Empty).Trim(),
                    Phone = phone,
                    JoinDate = joinDate,
                    ResignDate = emp.ResignDate,
                    ContractStatus = status,
                    Email = email,
                    AppUsername = pg?.StaffDetails?.AppUsername ?? string.Empty,
                    FallbackAccess = pg?.StaffDetails?.FallbackAccess ?? string.Empty
                },
                VehicleLicenses = pg?.VehicleLicenses ?? new List<VehicleLicense>(),
                SkillLicenses = pg?.SkillLicenses ?? new List<SkillLicense>(),
                ServerUpdatedAt = pg?.ServerUpdatedAt
            };

            // 3e. Salaries + reconstructed history
            historyByCode.TryGetValue(code, out var history);
            staff.Salaries = BuildSalaryHistory(result, emp, staff, history ?? new List<PayrollWageHistoryRow>(), pg, today);
            staff.RefreshCurrentSalary();

            // 3f. Leaves (LV_APP), keeping server updated_at tokens by payroll_dockey.
            leavesByCode.TryGetValue(staffId.ToString(CultureInfo.InvariantCulture), out var empLeaves);
            staff.Leaves = BuildLeaves(empLeaves, staff, pg);
            foreach (var lv in staff.Leaves.Where(l => l.LeaveDay <= 0))
            {
                Advise(result, CatLeaves, "leaves.negativeDays", "Legacy leave entries with negative/zero days",
                    "Historical SQL Payroll leave adjustments with negative or zero days. Imported as-is; safe to leave unless HR wants to clean up old years.",
                    staffId.ToString(CultureInfo.InvariantCulture), staff.StaffDetails.StaffName,
                    $"Leave {lv.LeaveDate:yyyy-MM-dd} (DOCKEY {lv.LeaveID}) has {lv.LeaveDay} day(s).");
            }

            result.ImportedStaffs.Add(staff);
        }

        // 3g. Keep SKSB_App-only staff (no hard deletes) but flag them.
        foreach (var pg in pgById.Values.Where(p => !seen.Contains(p.StaffID)).OrderBy(p => p.StaffID))
        {
            pg.RefreshCurrentSalary();
            result.ImportedStaffs.Add(pg);
            if (pg.StaffDetails.ContractStatus != ContractStatus.Resigned)
            {
                Advise(result, CatProfile, "profile.missingInPayroll", "Staff exists in SKSB_App but not in SQL Payroll",
                    "These staff were kept as-is. Add each employee in SQL Payroll, or set a Resign Date.",
                    pg.StaffID.ToString(CultureInfo.InvariantCulture), pg.StaffDetails.StaffName,
                    "Not found in SQL Payroll.");
            }
        }

        CheckThumbprintTerminal(result);
        result.ImportedStaffs = result.ImportedStaffs.OrderBy(s => s.StaffID).ToList();

        AppLogger.Info($"[StaffManager] SQL Payroll sync: {result.ImportedStaffs.Count} staff, " +
            $"{result.ImportedStaffs.Sum(s => s.Salaries.Count)} salary row(s), {result.ImportedStaffs.Sum(s => s.Leaves.Count)} leave row(s), {result.AdvisoryItems.Count} advisory item(s), thumbprint checked={result.ThumbprintChecked}.");
        return result;
    }

    // =========================================================================
    // 4. SALARY HISTORY RECONSTRUCTION (HR_EMP + HR_EMP_HISTORY)
    // =========================================================================
    private sealed record SalaryEvent(DateOnly Date, long AutoKey, decimal Amount, SalaryBasis Basis, string Remarks);

    private static List<StaffSalary> BuildSalaryHistory(
        StaffImportResult result, PayrollEmployeeRow emp, StaffRecord staff, List<PayrollWageHistoryRow> history, StaffRecord? pg, DateOnly today)
    {
        string code = emp.Code.Trim();
        string name = staff.StaffDetails.StaffName;
        DateOnly joinDate = staff.StaffDetails.JoinDate;

        // Current salary (HR_EMP.WAGES / WAGESTYPE)
        SalaryBasis currentBasis = StaffImportConfig.ResolveBasis(emp.WagesType, emp.Wages, out bool recognised, out bool anomaly);
        if (!recognised)
        {
            Advise(result, CatSalaries, "salary.unrecognisedType", "Unrecognised Wages Type",
                "Set a valid Wages Type (DAILY, DW-X, MONTHLY, B.WAGES, DR) in SQL Payroll. Unrecognised types are treated as Monthly.",
                code, name, $"Wages Type '{(string.IsNullOrWhiteSpace(emp.WagesType) ? "(blank)" : emp.WagesType)}'.");
        }
        if (anomaly)
        {
            Advise(result, CatSalaries, "salary.dailyAnomaly", "Daily Wages Type with monthly-sized salary",
                "Wages Type is set to a daily code, but the salary looks like a monthly amount (treated as Monthly). Change Wages Type to MONTHLY in SQL Payroll.",
                code, name, $"Wages Type '{emp.WagesType}', salary RM {emp.Wages:#,##0.00}.");
        }
        if (staff.StaffDetails.ContractStatus == ContractStatus.Active && emp.Wages <= 0m)
        {
            Advise(result, CatSalaries, "salary.zeroWages", "Active staff with RM 0.00 salary",
                "Set the Wages in SQL Payroll so salary can be calculated.",
                code, name, "Salary is RM 0.00.");
        }

        // Walk history chronologically, tracking the salary type in force at each revision.
        var typeRevisions = history
            .Select(h => (Row: h, Match: RxReviseWagesType.Match(h.Description ?? string.Empty)))
            .Where(x => x.Match.Success)
            .ToList();
        string typeInForce = typeRevisions.Count > 0 ? typeRevisions[0].Match.Groups[1].Value : emp.WagesType;
        string initialType = typeInForce;

        var revisions = new List<SalaryEvent>();
        decimal? firstFromAmount = null;
        foreach (var h in history)
        {
            string desc = h.Description ?? string.Empty;
            var mType = RxReviseWagesType.Match(desc);
            if (mType.Success) typeInForce = mType.Groups[2].Value;

            var mSalary = RxReviseWages.Match(desc);
            if (!mSalary.Success) continue;
            if (!TryParseAmount(mSalary.Groups[1].Value, out decimal fromAmt) || !TryParseAmount(mSalary.Groups[2].Value, out decimal toAmt)) continue;

            firstFromAmount ??= fromAmt;
            var basis = StaffImportConfig.ResolveBasis(typeInForce, toAmt, out _, out _);
            revisions.Add(new SalaryEvent(h.PostDate, h.AutoKey, toAmt, basis, "Revised in SQL Payroll"));
        }

        // Same-date revisions: keep the latest AutoKey.
        revisions = revisions
            .GroupBy(r => r.Date)
            .Select(g => g.OrderByDescending(r => r.AutoKey).First())
            .OrderBy(r => r.Date)
            .ToList();

        var events = new List<SalaryEvent>();
        if (revisions.Count > 0)
        {
            if (firstFromAmount.HasValue && firstFromAmount.Value > 0m && joinDate < revisions[0].Date)
            {
                var basis = StaffImportConfig.ResolveBasis(initialType, firstFromAmount.Value, out _, out _);
                events.Add(new SalaryEvent(joinDate, 0, firstFromAmount.Value, basis, "Initial (SQL Payroll history)"));
            }
            events.AddRange(revisions);

            var last = events[^1];
            if (emp.Wages > 0m && (last.Amount != emp.Wages || last.Basis != currentBasis))
            {
                if (last.Date >= today) events.RemoveAt(events.Count - 1);
                events.Add(new SalaryEvent(today, long.MaxValue, emp.Wages, currentBasis, "Current (SQL Payroll)"));
            }
        }
        else if (emp.Wages > 0m)
        {
            events.Add(new SalaryEvent(joinDate, 0, emp.Wages, currentBasis, "SQL Payroll"));
        }

        // Map to StaffSalary rows, preserving the PostgreSQL salary_id / updated_at of identical rows.
        var pgSalaries = (pg?.Salaries ?? new List<StaffSalary>())
            .GroupBy(s => SalaryKey(s.EffectiveDate, s.SalaryBasis, s.SalaryRate))
            .ToDictionary(g => g.Key, g => g.First());

        // Chronological walk: each row's "Salary Before" is the immediately preceding row (null for the initial row).
        var rows = new List<StaffSalary>();
        StaffSalary? previous = null;
        foreach (var e in events.Where(e => e.Amount > 0m))
        {
            decimal rate = decimal.Round(e.Amount, 2, MidpointRounding.AwayFromZero);
            pgSalaries.TryGetValue(SalaryKey(e.Date, e.Basis, rate), out var existing);
            var row = new StaffSalary
            {
                SalaryID = existing?.SalaryID ?? 0,
                StaffID = staff.StaffID,
                StaffName = name,
                EffectiveDate = e.Date,
                SalaryBefore = previous?.SalaryRate,
                SalaryBeforeBasis = previous?.SalaryBasis ?? SalaryBasis.None,
                SalaryBasis = e.Basis,
                SalaryRate = rate,
                Remarks = e.Remarks,
                ServerUpdatedAt = existing?.ServerUpdatedAt
            };
            rows.Add(row);
            previous = row;
        }
        return rows;
    }

    /// <summary>Maps LV_APP rows to <see cref="StaffLeave"/> (newest first), preserving server <c>updated_at</c> by Leave ID.</summary>
    private static List<StaffLeave> BuildLeaves(List<PayrollLeaveRow>? rows, StaffRecord staff, StaffRecord? pg)
    {
        if (rows == null || rows.Count == 0) return new List<StaffLeave>();

        var pgLeaves = (pg?.Leaves ?? new List<StaffLeave>())
            .Where(l => l.LeaveID > 0)
            .GroupBy(l => l.LeaveID)
            .ToDictionary(g => g.Key, g => g.First());

        return rows
            .Where(r => r.DocKey > 0)
            .GroupBy(r => r.DocKey)
            .Select(g => g.First())
            .Select(r => new StaffLeave
            {
                LeaveID = r.DocKey,
                StaffID = staff.StaffID,
                StaffName = staff.StaffDetails.StaffName,
                LeaveDate = r.LeaveDate,
                LeaveType = PayrollLeaveMapper.MapStatus(r.LeaveType).ToString(),
                LeaveDay = r.LeaveDay,
                Description = (r.Description ?? string.Empty).Trim(),
                ServerUpdatedAt = pgLeaves.TryGetValue(r.DocKey, out var existing) ? existing.ServerUpdatedAt : null
            })
            .OrderByDescending(l => l.LeaveDate)
            .ThenByDescending(l => l.LeaveID)
            .ToList();
    }

    private static string SalaryKey(DateOnly date, SalaryBasis basis, decimal rate) =>
        $"{date:yyyy-MM-dd}|{basis}|{decimal.Round(rate, 2, MidpointRounding.AwayFromZero).ToString("F2", CultureInfo.InvariantCulture)}";

    private static bool TryParseAmount(string raw, out decimal amount) =>
        decimal.TryParse((raw ?? string.Empty).Replace(",", string.Empty).TrimEnd('.'),
            NumberStyles.Number, CultureInfo.InvariantCulture, out amount);

    // =========================================================================
    // 5. THUMBPRINT CONTROLLER MISMATCH CHECK
    // =========================================================================
    private static void CheckThumbprintTerminal(StaffImportResult result)
    {
        List<TerminalUser> terminalUsers;
        try
        {
            terminalUsers = DeviceSyncManager.FetchTerminalUsersAsync().GetAwaiter().GetResult();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[StaffManager] Thumbprint controller check skipped: {ex.Message}");
            Advise(result, CatThumbprint, "thumbprint.unreachable", "Thumbprint controller unreachable",
                "The controller could not be reached, so staff IDs/names on it were not checked. Check its power and network, then resync.",
                DeviceSyncManager.DefaultIp, "Thumbprint Controller",
                $"Could not reach {DeviceSyncManager.DefaultIp}. ({ex.Message})");
            return;
        }

        result.ThumbprintChecked = true;
        var staffById = result.ImportedStaffs
            .GroupBy(s => s.StaffID.ToString(CultureInfo.InvariantCulture))
            .ToDictionary(g => g.Key, g => g.First());
        var terminalIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int nameMismatches = 0;

        foreach (var u in terminalUsers)
        {
            string enroll = NormalizeEnroll(u.EnrollNumber);
            if (enroll.Length == 0) continue;
            terminalIds.Add(enroll);
            string terminalName = (u.Name ?? string.Empty).Trim();

            if (!staffById.TryGetValue(enroll, out var staff))
            {
                Advise(result, CatThumbprint, "thumbprint.unknownId", "Thumbprint ID not found in SQL Payroll",
                    "These IDs exist on the thumbprint controller but do not match any Staff ID in SQL Payroll. Verify ID alignment before editing or deleting.",
                    enroll, terminalName, $"Controller ID {enroll} ('{terminalName}') has no matching Staff ID.");
                continue;
            }

            var contractStatus = staff.StaffDetails.ContractStatus;
            if (contractStatus != ContractStatus.Active)
            {
                string label = contractStatus == ContractStatus.Suspended ? "Suspended" : "Resigned";
                Advise(result, CatThumbprint, "thumbprint.stillEnrolled", "Resigned or Suspended staff still on thumbprint controller",
                    "Remove these users from the thumbprint controller once you confirm their controller IDs match SQL Payroll.",
                    enroll, staff.StaffDetails.StaffName, $"{label}, still enrolled.");
                continue;
            }

            string expected = ExpectedTerminalName(staff);
            if (expected.Length > 0 && !string.Equals(terminalName, expected, StringComparison.Ordinal))
            {
                nameMismatches++;
                Advise(result, CatThumbprint, "thumbprint.nameMismatch", "Thumbprint controller name differs from Short Name",
                    "Controller name does not match Staff Short Name. Verify that the controller ID belongs to the right person before using 'Push ID & Name to Controller'.",
                    enroll, staff.StaffDetails.StaffName, $"Controller '{terminalName}' vs Short Name '{expected}'.");
            }
        }

        foreach (var s in result.ImportedStaffs.Where(s =>
                     s.StaffDetails.ContractStatus == ContractStatus.Active &&
                     string.Equals(s.StaffDetails.Department, "Worker", StringComparison.OrdinalIgnoreCase)))
        {
            string id = s.StaffID.ToString(CultureInfo.InvariantCulture);
            if (!terminalIds.Contains(id))
            {
                Advise(result, CatThumbprint, "thumbprint.notEnrolled", "Active worker not enrolled on thumbprint controller",
                    "Attendance cannot be recorded for these workers. Enrol each worker on the controller.",
                    id, s.StaffDetails.StaffName, "Not enrolled on the controller.");
            }
        }

        AppLogger.Info($"[StaffManager] Thumbprint check: {terminalUsers.Count} controller user(s), {nameMismatches} name mismatch(es).");
    }

    private static string NormalizeEnroll(string? enroll)
    {
        string e = (enroll ?? string.Empty).Trim();
        return long.TryParse(e, NumberStyles.Integer, CultureInfo.InvariantCulture, out long n)
            ? n.ToString(CultureInfo.InvariantCulture)
            : e;
    }

    private static string ExpectedTerminalName(StaffRecord s)
    {
        string name = !string.IsNullOrWhiteSpace(s.StaffDetails.StaffShortName)
            ? s.StaffDetails.StaffShortName.Trim()
            : (s.StaffDetails.StaffName ?? string.Empty).Trim();
        return name.Length > StaffImportConfig.TerminalNameMaxLength ? name.Substring(0, StaffImportConfig.TerminalNameMaxLength) : name;
    }

    // =========================================================================
    // 6. ADVISORY HELPER
    // =========================================================================
    private static void Advise(StaffImportResult result, string category, string groupKey, string summaryTitle, string fixGuidance,
        string identifier, string name, string reason) =>
        result.AdvisoryItems.Add(new ImportSkippedRecord
        {
            ExcelRowNumber = 0,
            Category = category,
            GroupKey = groupKey,
            SummaryTitle = summaryTitle,
            FixGuidance = fixGuidance,
            Identifier = identifier,
            NameOrTitle = name,
            Reason = reason
        });
}
