namespace SKSB_App.ProjectManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;
using System.Globalization;

internal static class ServerSyncCommands
{
    private const string Module = "ProjectManager";

    // =========================================================================
    // 1. SAVE
    // =========================================================================
    private static List<CompanyRecord> ExtractCompaniesFromWorkbook()
    {
        var companies = new List<CompanyRecord>();
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb != null) companies = SheetMapper.ExtractCompanies((object)wb);
        }
        catch (Exception exCompanies)
        {
            AppLogger.Warn($"[{Module}] Could not read CompaniesTable: {exCompanies.Message}");
        }
        return companies;
    }

    /// <summary>Offline save: snapshots the projects AND the companies table, and queues the pending upload.</summary>
    internal static void SaveProjectsOffline(List<ProjectRecord> projects)
    {
        OfflineSnapshot.Save(ExtractCompaniesFromWorkbook(), writeToDatabase: false);
        OfflineSnapshot.SaveOfflineSnapshot(projects);
    }

    /// <summary>
    /// Non-interactive save (startup pending upload / contracts without conflict checks). Upsert-only: with no
    /// baseline every row is upserted; with a baseline only changed rows are written, overwriting the server.
    /// </summary>
    internal static bool SaveProjectsSilent(List<ProjectRecord> projects, out string errorMessage) =>
        SaveProjectsWithDelta(projects, forceOverwrite: true, out errorMessage, out _);

    /// <summary>
    /// Delta save: only companies / projects that differ from the last server load are written (no hard deletes).
    /// Modified rows are checked against their server <c>updated_at</c>; on conflict nothing is saved and
    /// <paramref name="conflicts"/> lists the affected rows.
    /// </summary>
    internal static bool SaveProjectsWithDelta(List<ProjectRecord> projects, bool forceOverwrite, out string errorMessage, out IReadOnlyList<ConcurrencyConflict>? conflicts)
    {
        errorMessage = string.Empty;
        conflicts = null;
        try
        {
            projects ??= new List<ProjectRecord>();

            // 1. Companies live on their own sheet; persist them with the projects.
            var companies = ExtractCompaniesFromWorkbook();

            // Startup pending-upload commit runs before PopulateWorksheet: an unpopulated CompaniesTable must not
            // drop the companies saved offline.
            if (companies.Count == 0 && OfflineSnapshot.HasPendingSnapshot<List<ProjectRecord>>())
                companies = OfflineSnapshot.Load<List<CompanyRecord>>() ?? companies;

            foreach (var p in projects) p.ProjectCode = RowDelta.NormUpperKey(p.ProjectCode);

            var payload = new ProjectDeltaPayload
            {
                Companies = CompanyBaseline.Diff(companies.Where(c => c.CompanyID > 0), c => c.CompanyID, CompanyFingerprint),
                Projects = ProjectBaseline.Diff(projects.Where(p => p.ProjectCode.Length > 0), p => p.ProjectCode, ProjectFingerprint)
            };

            AppLogger.Info(
                $"[ProjectManager.SaveProjectsWithDelta] force={forceOverwrite}, Projects={projects.Count}, Companies={companies.Count}");

            // 1b. Historical category edits require migrating stored files: confirm before saving.
            var categoryChanges = DetectSavedCategoryChanges(projects);
            if (!forceOverwrite && categoryChanges.Count > 0)
            {
                var lines = categoryChanges.Select(c =>
                {
                    int n = ProjectFilesCoordinator.GetTotalCount(c.ProjectCode);
                    string files = n > 0 ? $"({n} stored file(s))" : "(no files yet)";
                    return $"• {c.ProjectCode}: {c.OldCategory} → {c.NewCategory} {files}";
                });
                string msg =
                    "This is a historical record — editing a project's category will require migrating its stored files to the new folder." +
                    "\n\nAre you sure the category is wrong and needs editing?\n\n" +
                    string.Join("\n", lines) +
                    "\n\nClick Yes to save and migrate files, or No to cancel saving.";
                if (!SheetOperations.ConfirmWarningYesNo(msg, "Confirm Historical Category Change"))
                {
                    errorMessage = "Save cancelled: historical project category change was not confirmed.";
                    return false;
                }
            }

            // 2. PostgreSQL: single transaction, companies first so project rows can resolve them (rolled back on any conflict).
            ServerDispatcher.PersistProjectDelta(payload, forceOverwrite);

            // 2a. Self-learning from genuinely new / edited projects (best-effort; never breaks Save).
            try
            {
                foreach (var p in payload.Projects.Added.Concat(payload.Projects.Modified.Select(m => m.Record)))
                {
                    bool found = ProjectPdfImporter.TryGetImportedMeta(p.ProjectCode, out string docType, out var initialCat);
                    bool isCorrection = found && initialCat != p.Category;
                    AiLearningRepository.RecordProjectPattern(p.ProjectDetails.CompanyID, docType, p.ProjectDetails.ReferenceNo,
                        p.Category, p.ProjectDetails.ProjectType, isCorrection);
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Project learning skipped: {ex.Message}"); }

            // 2b. Migrate stored files to the new category folder (best-effort; the DB save is already committed).
            foreach (var change in categoryChanges)
            {
                var reloc = Task.Run(() => ProjectFileClient.RelocateProjectFilesAsync(change.ProjectCode)).GetAwaiter().GetResult();
                if (reloc != null && reloc.MovedCount > 0)
                    AppLogger.Info($"[ProjectFiles] Relocated {reloc.MovedCount} file(s) for '{reloc.ProjectId}' -> {reloc.NewCloudPath}");
            }

            // 3. Local offline snapshots (only after the server commit succeeded)
            OfflineSnapshot.Save(projects, writeToDatabase: false);
            OfflineSnapshot.Save(companies, writeToDatabase: false);
            return true;
        }
        catch (ConcurrencyConflictException cex)
        {
            conflicts = cex.Conflicts;
            errorMessage = cex.Message;
            AppLogger.Warn($"[{Module}] Delta save rolled back: {cex.Conflicts.Count} concurrency conflict(s).");
            return false;
        }
        catch (Exception ex)
        {
            errorMessage = ex.Message;
            AppLogger.Error($"[{Module}] SaveProjectsWithDelta failed", ex);
            return false;
        }
    }

    // =========================================================================
    // 1b. DELTA BASELINES & FINGERPRINTS
    // =========================================================================
    // Rows as last loaded from the server; diffing the sheet against them yields the delta to save.
    private static readonly TableBaseline<string> ProjectBaseline = new();
    private static readonly TableBaseline<long> CompanyBaseline = new();

    // TableBaseline<T> does not expose its keys: mirror the project codes captured into ProjectBaseline so the
    // sheet-change observer can tell saved (permanent) codes from unsaved ones.
    private static readonly object _savedCodesSync = new();
    private static HashSet<string> _savedProjectCodes = new(StringComparer.OrdinalIgnoreCase);

    private static Dictionary<string, ProjectCategory> _savedProjectCategories = new(StringComparer.OrdinalIgnoreCase);

    private static void CaptureProjectBaseline(List<ProjectRecord> projects)
    {
        ProjectBaseline.Capture(projects, p => p.ProjectCode, ProjectFingerprint, p => p.ServerUpdatedAt);
        var codes = new HashSet<string>(projects.Select(p => RowDelta.NormUpperKey(p.ProjectCode)).Where(c => c.Length > 0), StringComparer.OrdinalIgnoreCase);
        var categories = new Dictionary<string, ProjectCategory>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in projects)
        {
            string code = RowDelta.NormUpperKey(p.ProjectCode);
            if (code.Length > 0) categories[code] = p.Category;
        }
        lock (_savedCodesSync)
        {
            _savedProjectCodes = codes;
            _savedProjectCategories = categories;
        }
    }

    private static void UpsertProjectBaseline(ProjectRecord p)
    {
        ProjectBaseline.UpsertEntry(p.ProjectCode, ProjectFingerprint(p), p.ServerUpdatedAt);
        string code = RowDelta.NormUpperKey(p.ProjectCode);
        if (code.Length > 0)
            lock (_savedCodesSync)
            {
                _savedProjectCodes.Add(code);
                _savedProjectCategories[code] = p.Category;
            }
    }

    private static List<(string ProjectCode, ProjectCategory OldCategory, ProjectCategory NewCategory)> DetectSavedCategoryChanges(IEnumerable<ProjectRecord> projects)
    {
        var result = new List<(string, ProjectCategory, ProjectCategory)>();
        lock (_savedCodesSync)
        {
            foreach (var p in projects)
            {
                string code = RowDelta.NormUpperKey(p.ProjectCode);
                if (code.Length == 0) continue;
                if (_savedProjectCategories.TryGetValue(code, out var oldCat) && oldCat != p.Category)
                    result.Add((code, oldCat, p.Category));
            }
        }
        return result;
    }

    /// <summary>True when <paramref name="code"/> exists in the last server-loaded project baseline.</summary>
    internal static bool IsSavedProjectCode(string? code)
    {
        string normalized = RowDelta.NormUpperKey(code);
        if (normalized.Length == 0) return false;
        lock (_savedCodesSync) return _savedProjectCodes.Contains(normalized);
    }

    /// <summary>Snapshot of the project codes currently in the server baseline.</summary>
    internal static IEnumerable<string> GetBaselineProjectCodes()
    {
        lock (_savedCodesSync) return _savedProjectCodes.ToArray();
    }

    // Field order and formatting are a fingerprint invariant: a null
    // StaffID stays "0", so baselines captured before the shared RowDelta helpers keep matching.
    private static string ProjectFingerprint(ProjectRecord p)
    {
        var d = p.ProjectDetails ?? new ProjectDetails();
        return RowDelta.JoinFields(
            RowDelta.NormUpperKey(p.ProjectCode),
            p.Category.ToString(),
            RowDelta.Norm(d.ProjectName),
            RowDelta.Norm(d.ReferenceNo),
            string.Join(",", (d.ProjectType ?? new List<ProjectType>()).Where(t => t != ProjectType.None).Distinct().Select(t => t.ToString())),
            d.Priority.ToString(),
            d.Status.ToString(),
            RowDelta.Norm(d.CompanyID),
            RowDelta.Norm(d.CompanyName),
            RowDelta.Norm(d.SqlAccountProjectCode),
            RowDelta.Norm(d.StaffID ?? 0),
            RowDelta.Norm(d.PIC),
            d.District.ToString(),
            RowDelta.Norm(d.Address),
            RowDelta.Norm(d.StartDate),
            RowDelta.Norm(d.TargetEndDate),
            RowDelta.Norm(d.ActualEndDate),
            RowDelta.Norm(d.EstimatedCost),
            RowDelta.Norm(d.PromisedReturn),
            RowDelta.Norm(d.ActualReturn),
            RowDelta.Norm(d.Remarks));
    }

    private static string CompanyFingerprint(CompanyRecord c) => RowDelta.JoinFields(
        RowDelta.Norm(c.CompanyID),
        RowDelta.Norm(c.LegalCompanyName),
        RowDelta.Norm(c.ShortCompanyName),
        RowDelta.Norm(c.DefaultSqlAccountProject));

    // =========================================================================
    // 1c. CONCURRENCY CONFLICT RESOLUTION ("Keep Server Values")
    // =========================================================================
    /// <summary>
    /// After the pane wrote the server's values into the conflicting cells, re-reads ONLY those rows and moves their
    /// delta baselines to the server's latest fingerprint + <c>updated_at</c>. The next save then treats them as
    /// unchanged, while every other edited row keeps its local edits and its original baseline.
    /// </summary>
    internal static void AcceptServerConflictBaselines(IReadOnlyList<ConcurrencyConflict> conflicts)
    {
        if (conflicts == null || conflicts.Count == 0) return;
        if (!ServerEnvironment.IsOnline)
        {
            AppLogger.Warn($"[{Module}] Keep Server Values: server offline, conflict baselines not refreshed.");
            return;
        }

        try
        {
            var db = new PostgreSqlService();

            int companyRefreshed = RowDelta.RefreshByIds(db, conflicts, "company_master", "company_id", CompanyBaseline,
                r => MapCompanyRow((object)r), c => c.CompanyID, CompanyFingerprint, c => c.ServerUpdatedAt);

            // Projects refresh through UpsertProjectBaseline so _savedProjectCodes stays in step with the baseline.
            string[] projectIds = RowDelta.ConflictKeysFor(conflicts, "project_master", upperCase: true);
            int projectRefreshed = 0;
            if (projectIds.Length > 0)
            {
                foreach (var r in db.Query<dynamic>("SELECT * FROM project_master WHERE project_id = ANY(@Ids);", new { Ids = projectIds }))
                {
                    UpsertProjectBaseline(BuildProject(r));
                    projectRefreshed++;
                }
            }

            AppLogger.Info($"[{Module}] Keep Server Values: refreshed {companyRefreshed + projectRefreshed} conflict baseline(s) " +
                $"(companies {companyRefreshed}, projects {projectRefreshed}).");
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{Module}] AcceptServerConflictBaselines failed", ex);
        }
    }

    // =========================================================================
    // 2. FETCH PROJECTS WITH OFFLINE FALLBACK
    // =========================================================================
    internal static List<ProjectRecord> FetchProjectRecords() =>
        ServerSyncHelper.FetchAuthoritativeList(Module, "ProjectRecord (project_master)", db =>
        {
            // project_name / nullable company_id (General + Internal Projects layout).
            ServerDispatcher.EnsureProjectSchema();

            var rawProjects = db.Query<dynamic>("SELECT * FROM project_master ORDER BY project_id;").ToList();
            AppLogger.Info($"[PostgreSQL Query] project_master returned {rawProjects.Count} record(s).");
            var projects = new List<ProjectRecord>();
            foreach (var p in rawProjects) projects.Add(BuildProject(p));

            ApplyDerivedLabourCosts(db, projects);

            ApplyDerivedClaimCosts(projects);

            // Only reached when the server answered: an empty result is an authoritative (empty) baseline.
            CaptureProjectBaseline(projects);
            return projects;
        });

    // =========================================================================
    // 2a. DERIVED LABOUR COST (effective-dated salaries x Schedule Manager attendance)
    // =========================================================================
    private static List<string> SplitProjectCodes(string? raw) =>
        (raw ?? string.Empty)
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(RowDelta.NormUpperKey)
            .Where(c => c.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

    private static List<string> NormalizeDistinct(IEnumerable<string>? codes) =>
        (codes ?? Enumerable.Empty<string>())
            .Select(RowDelta.NormUpperKey)
            .Where(c => c.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

    /// <summary>Check-Ins first, then projects_done, then on-board Planned Projects fallback (matches StaffManager).</summary>
    private static List<string> ResolveWorkerDayProjects(dynamic a, DateOnly date, long staffId,
        Dictionary<(DateOnly Date, long StaffId), List<string>> onBoardByDateStaff)
    {
        List<string> codes = SplitProjectCodes((a.project_check_ins as object)?.ToString());
        if (codes.Count > 0) return codes;

        codes = NormalizeDistinct((object?)a.projects_done as IEnumerable<string>);
        if (codes.Count > 0) return codes;

        Enum.TryParse<AttendanceStatus>((a.attendance_status as object)?.ToString() ?? string.Empty, true, out var status);
        if (!onBoardByDateStaff.TryGetValue((date, staffId), out var onBoard)) return new List<string>();
        return ServerSyncHelper.ResolveOnBoardProjects(status, (a.planned_projects as object)?.ToString(), onBoard)
            .Select(RowDelta.NormUpperKey)
            .ToList();
    }

    private static void ApplyDerivedLabourCosts(PostgreSqlService db, List<ProjectRecord> projects)
    {
        if (projects.Count == 0) return;
        try
        {
            try { ServerDispatcher.EnsureScheduleSchema(); }
            catch (Exception ex) { AppLogger.Warn($"[{Module}] Schedule schema bootstrap skipped: {ex.Message}"); }

            var staffById = new Dictionary<long, StaffRecord>();
            var staffIdsByName = new Dictionary<string, List<long>>(StringComparer.OrdinalIgnoreCase);
            foreach (var r in db.Query<dynamic>("SELECT staff_id, staff_name, short_name FROM staff_master;"))
            {
                long id = Convert.ToInt64((object)r.staff_id, CultureInfo.InvariantCulture);
                staffById[id] = new StaffRecord { StaffID = id };
                foreach (string? n in new[] { (r.short_name as object)?.ToString(), (r.staff_name as object)?.ToString() })
                {
                    string key = (n ?? string.Empty).Trim();
                    if (key.Length == 0) continue;
                    if (!staffIdsByName.TryGetValue(key, out var ids)) staffIdsByName[key] = ids = new List<long>();
                    if (!ids.Contains(id)) ids.Add(id);
                }
            }

            try
            {
                foreach (var r in db.Query<dynamic>(
                    "SELECT salary_id, staff_id, effective_date, salary_basis, salary_rate FROM staff_salaries ORDER BY staff_id, effective_date, salary_id;"))
                {
                    long staffId = Convert.ToInt64((object)r.staff_id, CultureInfo.InvariantCulture);
                    if (!staffById.TryGetValue(staffId, out var staff))
                        staffById[staffId] = staff = new StaffRecord { StaffID = staffId };
                    if (!Enum.TryParse<SalaryBasis>((r.salary_basis as object)?.ToString() ?? string.Empty, true, out var basis))
                        basis = SalaryBasis.Monthly;
                    staff.Salaries.Add(new StaffSalary
                    {
                        SalaryID = Convert.ToInt64((object)r.salary_id, CultureInfo.InvariantCulture),
                        StaffID = staffId,
                        EffectiveDate = ServerSyncHelper.DateOrDefault((object?)r.effective_date, DateOnly.FromDateTime(DateTime.Today)),
                        SalaryBasis = basis,
                        SalaryRate = ServerSyncHelper.Dec((object?)r.salary_rate)
                    });
                }
            }
            catch (Exception exSal)
            {
                if (ServerEnvironment.IsConnectionException(exSal)) throw;
                AppLogger.Warn($"[{Module}] staff_salaries unavailable; labour cost left as stored: {exSal.Message}");
                return;
            }

            var onBoardByDateStaff = new Dictionary<(DateOnly Date, long StaffId), List<string>>();
            foreach (var r in db.Query<dynamic>(
                @"SELECT schedule_date, project_id, workers
                  FROM daily_project_schedules
                  WHERE COALESCE(trim(project_id), '') <> ''
                    AND COALESCE(array_length(workers, 1), 0) > 0
                  ORDER BY schedule_date ASC, shift, slot_index;"))
            {
                DateOnly date = ServerSyncHelper.DateOrDefault((object?)r.schedule_date, DateOnly.MinValue);
                string projectId = RowDelta.NormUpperKey((r.project_id as object)?.ToString());
                if (date == DateOnly.MinValue || projectId.Length == 0) continue;
                if ((object?)r.workers is not IEnumerable<string> workers) continue;
                foreach (string w in workers)
                {
                    if (!staffIdsByName.TryGetValue((w ?? string.Empty).Trim(), out var ids)) continue;
                    foreach (long sid in ids)
                    {
                        if (!onBoardByDateStaff.TryGetValue((date, sid), out var list))
                            onBoardByDateStaff[(date, sid)] = list = new List<string>();
                        list.Add(projectId);
                    }
                }
            }

            var labourByProject = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
            int workerDays = 0;
            foreach (var a in db.Query<dynamic>(
                @"SELECT schedule_date, staff_id, attendance_status,
                         COALESCE(project_check_ins, '') AS project_check_ins,
                         COALESCE(planned_projects, '') AS planned_projects,
                         projects_done,
                         total_flattened_hours
                  FROM daily_attendances
                  WHERE total_flattened_hours > 0;"))
            {
                long staffId = a.staff_id != null ? Convert.ToInt64((object)a.staff_id, CultureInfo.InvariantCulture) : 0;
                decimal flattenHours = ServerSyncHelper.Dec((object?)a.total_flattened_hours);
                DateOnly date = ServerSyncHelper.DateOrDefault((object?)a.schedule_date, DateOnly.MinValue);
                if (staffId <= 0 || flattenHours <= 0m || date == DateOnly.MinValue) continue;

                List<string> dayProjects = ResolveWorkerDayProjects(a, date, staffId, onBoardByDateStaff);
                if (dayProjects.Count == 0) continue;
                if (!staffById.TryGetValue(staffId, out var staff)) continue;

                decimal hourly = staff.GetEffectiveSalary(date)?.GetHourlyRateExact() ?? 0m;
                if (hourly <= 0m) continue;

                decimal share = flattenHours * hourly / dayProjects.Count;
                foreach (string code in dayProjects)
                    labourByProject[code] = labourByProject.TryGetValue(code, out decimal cur) ? cur + share : share;
                workerDays++;
            }

            foreach (var p in projects)
            {
                string code = RowDelta.NormUpperKey(p.ProjectCode);
                p.ProjectDetails.LabourCost = labourByProject.TryGetValue(code, out decimal total)
                    ? decimal.Round(total, 2, MidpointRounding.AwayFromZero)
                    : null;
            }
            AppLogger.Info($"[{Module}] Derived labour cost: {workerDays} worker-day(s) across {labourByProject.Count} project(s).");
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[{Module}] Derived labour cost calculation skipped: {ex.Message}");
        }
    }

    // =========================================================================
    // 2b. DERIVED CLAIM COST (Claim Manager claims_master totals)
    // =========================================================================
    private static void ApplyDerivedClaimCosts(List<ProjectRecord> projects)
    {
        try
        {
            var claimTotals = ServerDispatcher.FetchProjectClaimTotals();
            foreach (var project in projects)
            {
                string code = RowDelta.NormUpperKey(project.ProjectCode);
                project.ProjectDetails.ClaimCost = claimTotals.TryGetValue(code, out var total) && total != 0m
                    ? decimal.Round(total, 2, MidpointRounding.AwayFromZero)
                    : null;
            }
            AppLogger.Info($"[{Module}] Derived claim cost across {claimTotals.Count} project(s).");
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[{Module}] Derived claim cost calculation skipped: {ex.Message}");
        }
    }

    private static ProjectRecord BuildProject(dynamic p)
    {
        static DateOnly Date(object? v, DateOnly fallback) => ServerSyncHelper.DateOrDefault(v, fallback);
        static decimal Dec(object? v) => ServerSyncHelper.Dec(v);
        static decimal? DecN(object? v) => ServerSyncHelper.DecN(v);
        static object? Col(object row, string name) => ServerSyncHelper.Col(row, name);
        static string Str(object? v) => v?.ToString() ?? string.Empty;

        Enum.TryParse<ProjectCategory>(Str(p.category), true, out var category);
        Enum.TryParse<ProjectDistrict>(Str(p.district), true, out var district);
        var types = Str(p.project_type)
            .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(t => Enum.TryParse<ProjectType>(t, true, out var pt) ? (ProjectType?)pt : null)
            .Where(t => t.HasValue && t.Value != ProjectType.None)
            .Select(t => t!.Value)
            .Distinct()
            .ToList();
        Enum.TryParse<ProjectPriority>(Str(p.priority), true, out var priority);
        Enum.TryParse<ProjectStatus>(Str(p.status), true, out var status);

        object? staffId = p.staff_id;
        object? companyId = p.company_id;
        object? actualEnd = p.actual_end_date;

        return new ProjectRecord
        {
            ProjectCode = Str(p.project_id).Trim().ToUpperInvariant(),
            Category = category,
            ProjectDetails = new ProjectDetails
            {
                ProjectName = Str(Col((object)p, "project_name")),
                ReferenceNo = Str(p.reference_no),
                ProjectType = types,
                Priority = priority,
                Status = status,
                CompanyID = companyId != null ? Convert.ToInt64(companyId) : 0,
                CompanyName = Str(p.company_name),
                SqlAccountProjectCode = Str(Col((object)p, "sql_account_project_code")),
                StaffID = staffId != null ? Convert.ToInt64(staffId) : null,
                PIC = Str(p.pic),
                District = district,
                Address = Str(p.address),
                StartDate = Date(p.start_date, DateOnly.FromDateTime(DateTime.Today)),
                TargetEndDate = Date(p.target_end_date, DateOnly.FromDateTime(DateTime.Today.AddDays(365))),
                ActualEndDate = actualEnd != null ? DateOnly.FromDateTime(Convert.ToDateTime(actualEnd)) : null,
                EstimatedCost = Dec(p.estimated_cost),
                PromisedReturn = Dec(p.promised_return),
                ActualReturn = Dec(p.actual_return),
                Remarks = Str(p.remarks),
                DaysWorked = p.days_worked != null ? Convert.ToInt32(p.days_worked) : 0,
                TotalOvertimeHours = DecN(Col((object)p, "total_overtime_hours")),
                TotalOdometer = DecN(p.total_odometer),
                FuelCost = DecN(p.fuel_cost),
                LabourCost = DecN(p.labour_cost),
                ClaimCost = DecN(p.claim_cost),
                ActualProjectCost = DecN(p.actual_project_cost),
                ProfitMargin = DecN(p.profit_margin)
            },
            ServerUpdatedAt = RowDelta.ReadUpdatedAt((object)p)
        };
    }

    // =========================================================================
    // 2a2. PROJECT SUMMARY ROWS (derived view, one row per working day)
    // =========================================================================
    private static TimeOnly? SummaryTime(object? v) => v switch
    {
        TimeOnly t => t,
        TimeSpan ts => TimeOnly.FromTimeSpan(ts),
        DateTime dt => TimeOnly.FromDateTime(dt),
        _ => null
    };

    private static List<string> SummaryStrings(object? v) =>
        v is IEnumerable<string> list
            ? list.Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim()).ToList()
            : new List<string>();

    private static string FormatClaimTypeCounts(Dictionary<string, int>? counts) =>
        counts == null || counts.Count == 0
            ? string.Empty
            : string.Join(", ", counts.OrderBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase).Select(kv => $"{kv.Value} x {kv.Key}"));

    internal static List<ProjectSummaryRow> FetchProjectSummaryRows(ProjectRecord project)
    {
        var rows = new List<ProjectSummaryRow>();
        if (project == null || string.IsNullOrWhiteSpace(project.ProjectCode)) return rows;
        if (!ServerEnvironment.IsOnline) return rows;

        string codeUpper = project.ProjectCode.Trim().ToUpperInvariant();
        try
        {
            try { ServerDispatcher.EnsureScheduleSchema(); } catch { }
            var db = new PostgreSqlService();

            // 1. The project's schedule slots.
            var slotsByDate = new Dictionary<DateOnly, List<(List<string> Workers, List<string> Vehicles, TimeOnly? Start, TimeOnly? End)>>();
            foreach (var r in db.Query<dynamic>(
                "SELECT schedule_date, workers, vehicles, actual_start_time, actual_end_time FROM daily_project_schedules WHERE upper(trim(project_id)) = @Code ORDER BY schedule_date DESC, shift, slot_index;",
                new { Code = codeUpper }))
            {
                DateOnly date = ServerSyncHelper.DateOrDefault((object?)r.schedule_date, DateOnly.MinValue);
                if (date == DateOnly.MinValue) continue;
                if (!slotsByDate.TryGetValue(date, out var list))
                    slotsByDate[date] = list = new();
                list.Add((SummaryStrings((object?)r.workers), SummaryStrings((object?)r.vehicles),
                          SummaryTime((object?)r.actual_start_time), SummaryTime((object?)r.actual_end_time)));
            }

            // 2. Dates where the project is only tagged on a vehicle odometer entry.
            var dates = new HashSet<DateOnly>(slotsByDate.Keys);
            try
            {
                foreach (var r in db.Query<dynamic>(
                    "SELECT DISTINCT date FROM vehicle_odometers WHERE upper(trim(COALESCE(project, ''))) = @Code;",
                    new { Code = codeUpper }))
                {
                    DateOnly d = ServerSyncHelper.DateOrDefault((object?)r.date, DateOnly.MinValue);
                    if (d != DateOnly.MinValue) dates.Add(d);
                }
            }
            catch (Exception ex)
            {
                if (ServerEnvironment.IsConnectionException(ex)) throw;
                AppLogger.Warn($"[{Module}] Project summary: vehicle_odometers project dates skipped: {ex.Message}");
            }

            // 2b. Claims per receipt date (Approved/Paid = made, Draft = pending); claim-only dates get their own row.
            var claimsByDate = new Dictionary<DateOnly, (decimal Made, decimal Pending, Dictionary<string, int> MadeTypes, Dictionary<string, int> RejectedTypes)>();
            try
            {
                foreach (var r in db.Query<dynamic>(
                    @"SELECT c.receipt_date,
                             c.status,
                             COALESCE(NULLIF(TRIM(t.description), ''), TRIM(c.claim_type_code)) AS claim_type_label,
                             COUNT(*)::int AS claim_count,
                             COALESCE(SUM(c.amount + c.tax_amount), 0) AS total_amount
                      FROM claims_master c
                      LEFT JOIN lookup_sql_claim_types t ON t.gl_code = c.claim_type_code
                      WHERE UPPER(TRIM(c.project_id)) = @Code
                      GROUP BY c.receipt_date, c.status, COALESCE(NULLIF(TRIM(t.description), ''), TRIM(c.claim_type_code));",
                    new { Code = codeUpper }))
                {
                    DateOnly d = ServerSyncHelper.DateOrDefault((object?)r.receipt_date, DateOnly.MinValue);
                    if (d == DateOnly.MinValue) continue;
                    if (!claimsByDate.TryGetValue(d, out var agg))
                        claimsByDate[d] = agg = (0m, 0m,
                            new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase),
                            new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase));
                    string status = ((string?)(r.status ?? string.Empty)).Trim();
                    string label = ((string?)(r.claim_type_label ?? string.Empty)).Trim();
                    int count = Convert.ToInt32((object)r.claim_count, CultureInfo.InvariantCulture);
                    decimal total = ServerSyncHelper.Dec((object?)r.total_amount);
                    bool made = status.Equals("Approved", StringComparison.OrdinalIgnoreCase) || status.Equals("Paid", StringComparison.OrdinalIgnoreCase);
                    if (made)
                    {
                        agg.Made += total;
                        if (label.Length > 0) agg.MadeTypes[label] = agg.MadeTypes.GetValueOrDefault(label) + count;
                    }
                    else if (status.Equals("Draft", StringComparison.OrdinalIgnoreCase))
                        agg.Pending += total;
                    else if (status.Equals("Rejected", StringComparison.OrdinalIgnoreCase) && label.Length > 0)
                        agg.RejectedTypes[label] = agg.RejectedTypes.GetValueOrDefault(label) + count;
                    claimsByDate[d] = agg;
                    dates.Add(d);
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{Module}] Project summary: claims lookup skipped: {ex.Message}");
            }
            if (dates.Count == 0) return rows;

            DateTime[] dateArr = dates.Select(d => d.ToDateTime(TimeOnly.MinValue)).ToArray();

            // 3. Holidays.
            var holidays = new HashSet<DateOnly>();
            try
            {
                foreach (var r in db.Query<dynamic>(
                    "SELECT schedule_date, is_holiday FROM daily_schedule_settings WHERE schedule_date = ANY(@Dates);", new { Dates = dateArr }))
                {
                    if (r.is_holiday != null && Convert.ToBoolean((object)r.is_holiday))
                        holidays.Add(ServerSyncHelper.DateOrDefault((object?)r.schedule_date, DateOnly.MinValue));
                }
                foreach (var r in db.Query<dynamic>(
                    "SELECT holiday_date FROM public_holidays WHERE holiday_date = ANY(@Dates);", new { Dates = dateArr }))
                    holidays.Add(ServerSyncHelper.DateOrDefault((object?)r.holiday_date, DateOnly.MinValue));
            }
            catch (Exception ex)
            {
                if (ServerEnvironment.IsConnectionException(ex)) throw;
                AppLogger.Warn($"[{Module}] Project summary: holiday lookup skipped: {ex.Message}");
            }

            // 4. Attendance, keyed by (date, staff_id).
            var attendance = new Dictionary<(DateOnly Date, long StaffId), dynamic>();
            try
            {
                foreach (var a in db.Query<dynamic>(
                    @"SELECT schedule_date, staff_id, clock_in_time, clock_out_time, regular_shift, additional_shifts, ot_hours, additional_ot_hours,
                             COALESCE(project_check_ins, '') AS project_check_ins, COALESCE(planned_projects, '') AS planned_projects, projects_done
                      FROM daily_attendances WHERE schedule_date = ANY(@Dates);", new { Dates = dateArr }))
                {
                    if (a.staff_id == null) continue;
                    DateOnly d = ServerSyncHelper.DateOrDefault((object?)a.schedule_date, DateOnly.MinValue);
                    attendance[(d, Convert.ToInt64((object)a.staff_id, CultureInfo.InvariantCulture))] = a;
                }
            }
            catch (Exception ex)
            {
                if (ServerEnvironment.IsConnectionException(ex)) throw;
                AppLogger.Warn($"[{Module}] Project summary: attendance lookup skipped: {ex.Message}");
            }

            var staffList = StaffLookupHelper.LoadCachedStaff();
            var nameMap = StaffLookupHelper.BuildExactNameMap(staffList);
            long? StaffIdOf(string worker) =>
                nameMap.TryGetValue(StaffLookupHelper.NormalizeName(worker), out long id) ? id : null;

            // 5. Odometer rows for every date / plate / project tag at once.
            var plateTypes = ServerSyncHelper.LoadVehiclePlateDirectory(Module)
                .ToDictionary(v => v.Plate, v => v.Type, StringComparer.OrdinalIgnoreCase);
            var allPlates = slotsByDate.Values.SelectMany(l => l).SelectMany(s => s.Vehicles)
                .Select(p => p.Trim().ToUpperInvariant()).Distinct().ToArray();
            var odoRows = new List<(DateOnly Date, string Plate, string Project, decimal Delta, decimal Amount)>();
            try
            {
                foreach (var o in db.Query<dynamic>(
                    @"SELECT date, vehicle_plate, odometer_before, current_odometer, amount, COALESCE(project, '') AS project
                      FROM vehicle_odometers
                      WHERE date = ANY(@Dates) AND (upper(trim(vehicle_plate)) = ANY(@Plates) OR upper(trim(COALESCE(project, ''))) = @Code);",
                    new { Dates = dateArr, Plates = allPlates, Code = codeUpper }))
                {
                    decimal before = ServerSyncHelper.Dec((object?)o.odometer_before);
                    decimal current = ServerSyncHelper.Dec((object?)o.current_odometer);
                    odoRows.Add((ServerSyncHelper.DateOrDefault((object?)o.date, DateOnly.MinValue),
                                 ((string?)(o.vehicle_plate ?? string.Empty)).Trim().ToUpperInvariant(),
                                 ((string?)(o.project ?? string.Empty)).Trim().ToUpperInvariant(),
                                 before > 0 && current > before ? current - before : 0m,
                                 ServerSyncHelper.Dec((object?)o.amount)));
                }
            }
            catch (Exception ex)
            {
                if (ServerEnvironment.IsConnectionException(ex)) throw;
                AppLogger.Warn($"[{Module}] Project summary: odometer lookup skipped: {ex.Message}");
            }

            // 6. Assemble one row per date.
            foreach (DateOnly date in dates)
            {
                slotsByDate.TryGetValue(date, out var slots);
                slots ??= new();

                var workerNames = slots.SelectMany(s => s.Workers).Select(w => w.Trim()).Where(w => w.Length > 0).ToList();
                string teamLead = workerNames.FirstOrDefault() ?? string.Empty;
                var distinctWorkers = workerNames.Select(StaffLookupHelper.NormalizeName).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                var staffIds = distinctWorkers.Select(StaffIdOf).Where(i => i.HasValue).Select(i => i!.Value).Distinct().ToList();
                var att = staffIds.Where(id => attendance.ContainsKey((date, id))).Select(id => attendance[(date, id)]).ToList();

                TimeOnly? start = slots.Select(s => s.Start).Where(t => t.HasValue).Min();
                TimeOnly? end = slots.Select(s => s.End).Where(t => t.HasValue).Max();
                if (start == null && end == null)
                {
                    start = att.Select(a => SummaryTime((object?)a.clock_in_time)).Where(t => t.HasValue).Min();
                    end = att.Select(a => SummaryTime((object?)a.clock_out_time)).Where(t => t.HasValue).Max();
                }

                decimal regular = 0m, otShifts = 0m, otHours = 0m, addOt = 0m;
                foreach (var a in att)
                {
                    var projects = SplitProjectCodes((a.project_check_ins as object)?.ToString());
                    if (projects.Count == 0) projects = NormalizeDistinct((object?)a.projects_done as IEnumerable<string>);
                    int count = Math.Max(1, projects.Count);
                    decimal Half(object? v) => count == 1 ? ServerSyncHelper.Dec(v)
                        : Math.Round(ServerSyncHelper.Dec(v) / count * 2m, MidpointRounding.AwayFromZero) / 2m;
                    decimal Hours(object? v) => count == 1 ? ServerSyncHelper.Dec(v)
                        : Math.Round(ServerSyncHelper.Dec(v) / count, 2, MidpointRounding.AwayFromZero);
                    regular += Half((object?)a.regular_shift);
                    otShifts += Half((object?)a.additional_shifts);
                    otHours += Hours((object?)a.ot_hours);
                    addOt += Hours((object?)a.additional_ot_hours);
                }

                var plates = slots.SelectMany(s => s.Vehicles).Select(p => p.Trim().ToUpperInvariant()).Where(p => p.Length > 0).ToHashSet();
                foreach (var o in odoRows.Where(o => o.Date == date && o.Project == codeUpper && o.Plate.Length > 0)) plates.Add(o.Plate);
                var vehiclesUsed = plates.OrderBy(p => p, StringComparer.OrdinalIgnoreCase).ToList();

                var vehicleTypes = vehiclesUsed
                    .Select(p => plateTypes.TryGetValue(p, out var t) ? t : string.Empty)
                    .Select(t => Enum.TryParse<VehicleType>(t, true, out var vt) ? vt : VehicleType.None)
                    .Where(vt => vt != VehicleType.None).Distinct().ToList();

                var matched = odoRows.Where(o => o.Date == date &&
                    (o.Project == codeUpper || (o.Project.Length == 0 && plates.Contains(o.Plate)))).ToList();

                bool hasClaims = claimsByDate.TryGetValue(date, out var cl);
                rows.Add(new ProjectSummaryRow
                {
                    Date = date,
                    TeamLead = teamLead,
                    TimeStart = start ?? TimeOnly.MinValue,
                    TimeEnd = end ?? TimeOnly.MinValue,
                    Workers = distinctWorkers.Count > 0 ? distinctWorkers.Count : att.Count,
                    RegularShifts = regular,
                    OvertimeShifts = otShifts,
                    OvertimeHours = otHours,
                    AdditionalOTHours = addOt,
                    IsHoliday = holidays.Contains(date),
                    VehiclesUsed = vehiclesUsed,
                    VehicleTypes = vehicleTypes,
                    OdometerUsed = matched.Count > 0 ? matched.Sum(o => o.Delta) : null,
                    FuelCost = matched.Count > 0 ? matched.Sum(o => o.Amount) : null,
                    LabourCost = null,
                    ClaimsMade = hasClaims && cl.Made != 0m ? cl.Made : null,
                    PendingClaims = hasClaims && cl.Pending != 0m ? cl.Pending : null,
                    ClaimType = hasClaims ? FormatClaimTypeCounts(cl.MadeTypes) : string.Empty,
                    RejectedClaims = hasClaims ? FormatClaimTypeCounts(cl.RejectedTypes) : string.Empty
                });
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] FetchProjectSummaryRows failed for {codeUpper}: {ex.Message}");
        }
        return rows.OrderByDescending(r => r.Date).ToList();
    }

    /// <summary>Claim totals per claim type for one project (Rejected excluded). Empty on error/offline.</summary>
    internal static List<ProjectClaimBreakdownRow> FetchProjectClaimBreakdown(string projectCode)
    {
        string code = (projectCode ?? string.Empty).Trim();
        if (code.Length == 0) return new List<ProjectClaimBreakdownRow>();
        try
        {
            return ServerDispatcher.FetchProjectClaimBreakdown()
                .Where(r => string.Equals(r.ProjectId?.Trim(), code, StringComparison.OrdinalIgnoreCase))
                .ToList();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] FetchProjectClaimBreakdown failed for {code}: {ex.Message}");
            return new List<ProjectClaimBreakdownRow>();
        }
    }

    // =========================================================================
    // 2b. LOOKUP LISTS FOR THE 'Data' SHEET (server first, offline cache second)
    // =========================================================================

    /// <summary>
    /// Writes StaffIDList / StaffNameList / StaffShortNameList / VehiclePlateList / CompanyIDList /
    /// CompanyNameList / ProjectIDList straight from PostgreSQL, so the Data sheet is populated even when
    /// Staff Manager / Vehicle Manager have never been opened on this machine. Falls back to the local
    /// snapshots when the server is unreachable.
    /// </summary>
    internal static void SyncLookupLists()
    {
        SyncStaffLists();
        SyncVehicleList();
        SyncCompanyLists();
        SyncProjectList();
        SyncSqlAccountProjectList();
    }

    private static void SyncStaffLists()
    {
        var staff = StaffLookupHelper.LoadCachedStaff();

        // StaffIDList and StaffShortNameList are index-aligned (Staff ID <-> PIC sync), so both skip the same rows.
        var valid = staff
            .Where(s => s.StaffID > 0)
            .Select(s => (Id: s.StaffID,
                          Short: !string.IsNullOrWhiteSpace(s.StaffDetails.StaffShortName) ? s.StaffDetails.StaffShortName.Trim() : s.StaffDetails.StaffName?.Trim() ?? string.Empty))
            .Where(s => s.Short.Length > 0)
            .OrderBy(s => s.Id)
            .ToList();

        if (valid.Count == 0) return;
        DataList.SyncValues("StaffIDList", valid.Select(s => s.Id.ToString()).ToList());
        DataList.SyncValues("StaffNameList", valid.Select(s => s.Short).ToList());
        DataList.SyncValues("StaffShortNameList", valid.Select(s => s.Short).ToList());
    }

    // VehiclePlateList and VehiclePlateTypeList stay index-aligned ("PLATE — Type" dropdown labels).
    private static void SyncVehicleList() =>
        DataList.SyncVehiclePlateLists(ServerSyncHelper.LoadVehiclePlateDirectory(Module));

    private static void SyncCompanyLists()
    {
        var companies = FetchCompanies().Where(c => c.CompanyID > 0).OrderBy(c => c.CompanyID).ToList();
        if (companies.Count == 0) return;
        DataList.SyncValues("CompanyIDList", companies.Select(c => c.CompanyID.ToString()).ToList());
        DataList.SyncValues("CompanyNameList", companies
            .Select(c => !string.IsNullOrWhiteSpace(c.ShortCompanyName) ? c.ShortCompanyName : c.LegalCompanyName)
            .ToList());
    }

    private static void SyncProjectList()
    {
        var codes = ServerSyncHelper.LookupFromServerOrSnapshot(Module, "project_master",
            db => db.Query<string>("SELECT project_id FROM project_master ORDER BY project_id;").ToList(),
            () => (OfflineSnapshot.Load<List<ProjectRecord>>() ?? new List<ProjectRecord>()).Select(p => p.ProjectCode).ToList());

        var clean = codes.Where(c => !string.IsNullOrWhiteSpace(c)).Select(c => c.Trim().ToUpperInvariant()).Distinct().ToList();
        if (clean.Count > 0) DataList.SyncValues("ProjectIDList", clean);
    }

    /// <summary>
    /// SqlAccountProjectList: SQL Accounting (Firebird) first, mirrored into PostgreSQL; when Firebird is unreachable,
    /// the PostgreSQL <c>lookup_sql_account_projects</c> cache; when offline, the local snapshot. Never throws.
    /// </summary>
    private static void SyncSqlAccountProjectList()
    {
        try
        {
            List<string> codes;
            if (ServerEnvironment.IsOnline)
            {
                codes = FetchOnlineSqlAccountProjectCodes();
                if (codes.Count > 0)
                    OfflineSnapshot.Save(codes.Select(c => new SqlAccountProjectCache(c)).ToList(), writeToDatabase: false);
            }
            else
            {
                codes = (OfflineSnapshot.Load<List<SqlAccountProjectCache>>() ?? new List<SqlAccountProjectCache>())
                    .Select(c => c.Code)
                    .ToList();
            }

            var clean = codes
                .Where(c => !string.IsNullOrWhiteSpace(c))
                .Select(c => c.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (clean.Count > 0)
            {
                CurrentSqlAccountProjects = clean;
                DataList.SyncValues("SqlAccountProjectList", clean);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] SqlAccountProjectList sync failed: {ex.Message}");
        }
    }

    /// <summary>Cleaned SQL Account Project codes from the last <c>SqlAccountProjectList</c> sync.</summary>
    internal static List<string> CurrentSqlAccountProjects { get; private set; } = new();

    /// <summary>Synced codes, else the offline snapshot (distinct, non-empty, sorted).</summary>
    internal static List<string> GetSqlAccountProjectCodes()
    {
        IEnumerable<string> source = CurrentSqlAccountProjects.Count > 0
            ? CurrentSqlAccountProjects
            : (OfflineSnapshot.Load<List<SqlAccountProjectCache>>() ?? new List<SqlAccountProjectCache>()).Select(c => c.Code);
        return source
            .Where(c => !string.IsNullOrWhiteSpace(c))
            .Select(c => c.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(c => c, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    private static List<string> FetchOnlineSqlAccountProjectCodes()
    {
        List<AccountingProjectRow> fbRows;
        try
        {
            fbRows = new FirebirdAccountingService().FetchProjects();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] Firebird SQL Accounting unreachable ({ex.Message}); falling back to cached PostgreSQL lookup_sql_account_projects.");
            try
            {
                return ServerDispatcher.FetchActiveSqlAccountProjectCodes();
            }
            catch (Exception dbEx)
            {
                AppLogger.Warn($"[{Module}] lookup_sql_account_projects query failed: {dbEx.Message}");
                return new List<string>();
            }
        }

        try
        {
            ServerDispatcher.SyncSqlAccountProjects(fbRows);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] lookup_sql_account_projects sync failed: {ex.Message}");
        }

        return fbRows.Where(r => r.IsActive).Select(r => r.Code).ToList();
    }

    // =========================================================================
    // 3. COMPANIES
    // =========================================================================
    internal static List<CompanyRecord> FetchCompanies() =>
        ServerSyncHelper.FetchAuthoritativeList(Module, "CompaniesTable", db =>
        {
            var companies = new List<CompanyRecord>();
            foreach (var r in db.Query<dynamic>("SELECT * FROM company_master ORDER BY company_id;"))
                companies.Add(MapCompanyRow((object)r));

            // Only reached when the server answered (offline-cache rows must never become a baseline).
            CompanyBaseline.Capture(companies, c => c.CompanyID, CompanyFingerprint, c => c.ServerUpdatedAt);
            return companies;
        });

    /// <summary>Shared by the full load and the conflict-baseline refresh so fingerprints always agree.</summary>
    private static CompanyRecord MapCompanyRow(object row)
    {
        object? id = ServerSyncHelper.Col(row, "company_id");
        return new CompanyRecord
        {
            CompanyID = id != null ? Convert.ToInt64(id, CultureInfo.InvariantCulture) : 0,
            LegalCompanyName = ServerSyncHelper.ColumnText(row, "legal_company_name"),
            ShortCompanyName = ServerSyncHelper.ColumnText(row, "short_company_name"),
            DefaultSqlAccountProject = ServerSyncHelper.ColumnText(row, "default_sql_account_project"),
            ServerUpdatedAt = RowDelta.ReadUpdatedAt(row)
        };
    }
}
