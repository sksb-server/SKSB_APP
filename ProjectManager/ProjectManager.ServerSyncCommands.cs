namespace SKSB_App.ProjectManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.WorkbookSave.Validation;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.Types.Attributes;
using SKSB_App.Core.WorkbookSave.Provenance;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using SKSB_App.Core.WorkbookSave.Storage;
using System.Globalization;

internal static class ServerSyncCommands
{
    private const string Module = "ProjectManager";

    // =========================================================================
    // 1. SAVE
    // =========================================================================
    // company_master is owned by CompanyManager: ProjectManager only reads it (never writes company deltas).

    /// <summary>Offline save: snapshots the projects and queues the pending upload.</summary>
    internal static void SaveProjectsOffline(List<ProjectRecord> projects)
    {
        projects ??= new List<ProjectRecord>();
        foreach (var p in projects) p.ProjectCode = RowDelta.NormUpperKey(p.ProjectCode);
        var (localDrafts, serverProjects) = PartitionPersonalDrafts(projects, null);
        PersonalDraftStore.Save(localDrafts);
        OfflineSnapshot.SaveOfflineSnapshot(serverProjects);
    }

    /// <summary>
    /// Splits sheet rows into personal local Drafts (never uploaded) and server rows. A Draft that has a queued
    /// upload is promoted to Pending_Proof so the server evaluates its real status.
    /// </summary>
    private static (List<ProjectRecord> LocalDrafts, List<ProjectRecord> ServerProjects) PartitionPersonalDrafts(
        List<ProjectRecord> projects, ISet<string>? excludeCodes)
    {
        var local = new List<ProjectRecord>();
        var server = new List<ProjectRecord>();
        foreach (var p in projects)
        {
            bool isDraft = p.ProjectDetails.Status == ProjectStatus.Draft;
            bool pending = p.ProjectCode.Length > 0 && ProjectFilesCoordinator.HasAnyPendingUpload(p.ProjectCode);
            if (isDraft && pending) p.ProjectDetails.Status = ProjectStatus.Pending_Proof;

            if (isDraft && !pending && p.ProjectCode.Length > 0
                && !IsSavedProjectCode(p.ProjectCode)
                && (excludeCodes == null || !excludeCodes.Contains(p.ProjectCode)))
                local.Add(p);
            else
                server.Add(p);
        }
        return (local, server);
    }

    /// <summary>
    /// Non-interactive save (startup pending upload / contracts without conflict checks). Upsert-only: with no
    /// baseline every row is upserted; with a baseline only changed rows are written, overwriting the server.
    /// </summary>
    internal static bool SaveProjectsSilent(List<ProjectRecord> projects, out string errorMessage) =>
        SaveProjectsWithDelta(projects, forceOverwrite: true, out errorMessage, out _, allowClearDrafts: false);

    /// <summary>
    /// Delta save: only companies / projects that differ from the last server load are written (no hard deletes).
    /// Modified rows are checked against their server <c>updated_at</c>; on conflict nothing is saved and
    /// <paramref name="conflicts"/> lists the affected rows.
    /// </summary>
    internal static bool SaveProjectsWithDelta(List<ProjectRecord> projects, bool forceOverwrite, out string errorMessage, out IReadOnlyList<ConcurrencyConflict>? conflicts, bool allowClearDrafts = true)
    {
        return ServerSyncHelper.ExecuteDeltaSave(Module, "SaveProjectsWithDelta", out errorMessage, out conflicts, setError =>
        {
            projects ??= new List<ProjectRecord>();

            // 1. Companies are read-only here (owned by CompanyManager): an empty delta is persisted.
            foreach (var p in projects)
            {
                p.ProjectCode = RowDelta.NormUpperKey(p.ProjectCode);
                InheritSavedCrew(p);
            }

            // 1a. Inline Project Code renames (old saved code -> new code); renamed rows bypass the Added diff.
            var codeRenames = ResolveCodeRenames(projects);
            foreach (var r in codeRenames)
                ProvenanceTracker.RemapKey("AllProjectsTable", r.OldProjectCode, r.NewProjectCode);
            var renamedNewCodes = codeRenames.ToDictionary(r => r.NewProjectCode, r => r.OldProjectCode, StringComparer.OrdinalIgnoreCase);

            // 1a-2. Personal local Drafts never reach PostgreSQL / OfflineSnapshot; only server rows continue below.
            var (localDrafts, serverProjects) = PartitionPersonalDrafts(projects, renamedNewCodes.Keys.ToHashSet(StringComparer.OrdinalIgnoreCase));
            if (localDrafts.Count > 0 || allowClearDrafts) PersonalDraftStore.Save(localDrafts);
            projects = serverProjects;
            var projectsForDiff = projects.Where(p => p.ProjectCode.Length > 0 && !renamedNewCodes.ContainsKey(p.ProjectCode));

            var payload = new ProjectDeltaPayload
            {
                Companies = new TableDelta<CompanyRecord>(),
                Projects = ProjectBaseline.Diff(projectsForDiff, p => p.ProjectCode, ProjectFingerprint),
                ProjectCodeRenames = codeRenames
            };

            AppLogger.Info(
                $"[ProjectManager.SaveProjectsWithDelta] force={forceOverwrite}, Projects={projects.Count}, Renames={codeRenames.Count}");
            LogProjectDeltaFieldDiffs(payload.Projects.Modified);

            // 1b. Folder-path changes (rename / category / start date / project name) relocate stored files after commit.
            var categoryChanges = new List<(string ProjectCode, ProjectCategory OldCategory, ProjectCategory NewCategory)>();
            var relocateTargets = new List<RelocateTarget>();
            lock (_savedCodesSync)
            {
                foreach (var p in projects)
                {
                    if (p.ProjectCode.Length == 0) continue;
                    bool isRenamed = renamedNewCodes.TryGetValue(p.ProjectCode, out var oldCode);
                    string baselineCode = isRenamed ? oldCode! : p.ProjectCode;
                    if (!_savedProjectPathMeta.TryGetValue(baselineCode, out var oldMeta)) continue;

                    if (oldMeta.Category != p.Category)
                        categoryChanges.Add((p.ProjectCode, oldMeta.Category, p.Category));

                    if (isRenamed
                        || oldMeta.Category != p.Category
                        || oldMeta.StartDate != p.ProjectDetails.StartDate
                        || !string.Equals(oldMeta.ProjectName, p.ProjectDetails.ProjectName ?? string.Empty, StringComparison.Ordinal))
                        relocateTargets.Add(new RelocateTarget(p.ProjectCode, baselineCode, oldMeta.Category, oldMeta.StartDate, oldMeta.ProjectName));
                }
            }

            // 1c. Project Code renames cascade into linked records and the server folder: confirm before saving.
            if (!forceOverwrite && codeRenames.Count > 0)
            {
                var lines = codeRenames.Select(r =>
                    $"• {r.OldProjectCode} → {r.NewProjectCode} ({ProjectFilesCoordinator.GetTotalCount(r.OldProjectCode)} stored file(s))");
                string msg =
                    "You are renaming the Project Code of saved project(s):\n\n" +
                    string.Join("\n", lines) +
                    "\n\nThis will update all linked records (files, claims, schedules, attendance, odometer logs) " +
                    "and rename the project's server folder." +
                    "\n\nClick Yes to save and rename, or No to cancel saving.";
                if (!SheetOperations.ConfirmWarningYesNo(msg, "Confirm Project Code Rename"))
                {
                    setError("Save cancelled: project code rename was not confirmed.");
                    return false;
                }
            }

            // 1d. Historical category edits require migrating stored files: confirm before saving.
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
                    setError("Save cancelled: historical project category change was not confirmed.");
                    return false;
                }
            }

            // 2. PostgreSQL: single transaction, companies first so project rows can resolve them (rolled back on any conflict).
            LoadingOverlay.Report(
                $"Saving {payload.Projects.Added.Count + payload.Projects.Modified.Count} project(s) and {payload.Companies.Added.Count + payload.Companies.Modified.Count} company(s)...",
                "Writing changes to database...");
            using (PostgreSqlService.UseAuditSource("Project Manager"))
                ServerDispatcher.PersistProjectDelta(payload, forceOverwrite);
            SheetMapper.ClearPendingCodeRenames();

            // 2b. Relocate stored files / folders whose path changed (best-effort; the DB save is already committed).
            if (relocateTargets.Count > 0)
                LoadingOverlay.Report($"Relocating files for {relocateTargets.Count} project(s)...", "Updating server folders...");
            foreach (var t in relocateTargets)
            {
                try
                {
                    var reloc = Task.Run(() => ProjectFileClient.RelocateProjectFilesAsync(
                        t.NewCode, t.OldCode, t.OldCategory.ToString(), t.OldStartDate, t.OldProjectName)).GetAwaiter().GetResult();
                    if (reloc != null && (reloc.MovedCount > 0 || reloc.FolderMoved))
                        AppLogger.Info($"[ProjectFiles] Relocated '{t.OldCode}' -> '{reloc.ProjectId}': {reloc.MovedCount} file(s), folderMoved={reloc.FolderMoved} -> {reloc.NewCloudPath}");
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"[ProjectFiles] Relocation failed for '{t.OldCode}' (DB save already committed): {ex.Message}");
                }
            }

            // 2-eval. Server-side status evaluation (best-effort; never breaks Save). RefreshAfterSave fetches the result.
            if (!ServerEnvironment.IsOffline)
            {
                var evalCodes = payload.Projects.Added.Concat(payload.Projects.Modified.Select(m => m.Record))
                    .Where(p => p.ProjectDetails.Status != ProjectStatus.Cancelled && !string.IsNullOrWhiteSpace(p.ProjectCode))
                    .Select(p => p.ProjectCode)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

                if (evalCodes.Count > 10)
                {
                    // Bulk edits: never block Excel's UI thread; the next refresh picks the results up.
                    AppLogger.Info($"[ProjectManager] Queuing background status re-evaluation for {evalCodes.Count} project(s).");
                    _ = Task.Run(async () =>
                    {
                        using var gate = new SemaphoreSlim(4);
                        await Task.WhenAll(evalCodes.Select(async code =>
                        {
                            await gate.WaitAsync().ConfigureAwait(false);
                            try { await ProjectFileClient.ReEvaluateProjectStatusAsync(code, clearManualCancel: false).ConfigureAwait(false); }
                            catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Status re-evaluation skipped for '{code}': {ex.Message}"); }
                            finally { gate.Release(); }
                        })).ConfigureAwait(false);
                    });
                }
                else if (evalCodes.Count > 0)
                {
                    LoadingOverlay.Report($"Re-evaluating status for {evalCodes.Count} project(s)...", "Checking server file status...");
                    foreach (string evalCode in evalCodes)
                    {
                        try { Task.Run(() => ProjectFileClient.ReEvaluateProjectStatusAsync(evalCode, clearManualCancel: false)).GetAwaiter().GetResult(); }
                        catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Status re-evaluation skipped for '{evalCode}': {ex.Message}"); }
                    }
                }
            }

            // 2a. Self-learning from genuinely new / edited projects (best-effort; never breaks Save).
            try
            {
                foreach (var p in payload.Projects.Added.Concat(payload.Projects.Modified.Select(m => m.Record)))
                {
                    AiLearningRepository.RecordProjectPattern(p.ProjectDetails.CompanyID, string.Empty, p.ProjectDetails.ReferenceNo,
                        p.Category, p.ProjectDetails.ProjectType, isCorrection: false);
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Project learning skipped: {ex.Message}"); }

            // 3. Local offline snapshots (only after the server commit succeeded)
            OfflineSnapshot.Save(projects, writeToDatabase: false);
            return true;
        });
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

    /// <summary>Baseline values that determine a project's server folder path (category / start date / name).</summary>
    private readonly record struct SavedProjectPathMeta(ProjectCategory Category, DateOnly StartDate, string ProjectName);

    private static Dictionary<string, SavedProjectPathMeta> _savedProjectPathMeta = new(StringComparer.OrdinalIgnoreCase);

    // Baseline ReviewStatus per project code (lets SheetMapper stamp ReviewedBy / ReviewedAt only when the status changed).
    private static Dictionary<string, ReviewStatus> _baselineReviews = new(StringComparer.OrdinalIgnoreCase);

    // Baseline ProjectFingerprint per project code (diagnostics only: shows which fields made a row "Modified").
    private static Dictionary<string, string> _baselineFingerprints = new(StringComparer.OrdinalIgnoreCase);

    // Must stay in the same order as the fields joined by ProjectFingerprint.
    private static readonly string[] ProjectFingerprintFieldNames =
    {
        "ProjectCode", "Category", "ProjectName", "ReferenceNo", "ProjectType", "Priority", "Status", "ScheduleMode",
        "CompanyID", "CompanyName", "SqlAccountProjectCode", "StaffID", "PIC", "District", "Address", "StartDate",
        "TargetEndDate", "ActualEndDate", "EstimatedCost", "PromisedReturn", "ActualReturn", "Remarks",
        "ProjectSpecification", "PremixHoles"
    };

    private static void LogProjectDeltaFieldDiffs(IReadOnlyList<ModifiedRow<ProjectRecord>> modified)
    {
        if (modified.Count == 0) return;
        try
        {
            static string Cut(string s) => s.Length <= 40 ? s : s[..40] + "…";
            var lines = new List<string>();
            foreach (var m in modified.Take(5))
            {
                string key = RowDelta.NormUpperKey(m.Record.ProjectCode);
                string? oldFp;
                lock (_savedCodesSync) _baselineFingerprints.TryGetValue(key, out oldFp);
                if (oldFp == null) { lines.Add($"{key}: (no baseline)"); continue; }
                var o = oldFp.Split(RowDelta.FieldSeparator);
                var n = ProjectFingerprint(m.Record).Split(RowDelta.FieldSeparator);
                var diffs = new List<string>();
                for (int i = 0; i < Math.Min(o.Length, n.Length); i++)
                {
                    if (o[i] == n[i]) continue;
                    string name = i < ProjectFingerprintFieldNames.Length ? ProjectFingerprintFieldNames[i] : $"#{i}";
                    diffs.Add($"{name}[{i}]: '{Cut(o[i])}' -> '{Cut(n[i])}'");
                }
                lines.Add($"{key}: {(diffs.Count == 0 ? "(fingerprint equal; timestamp/other)" : string.Join("; ", diffs))}");
            }
            AppLogger.Info($"[ProjectManager] Modified delta sample ({Math.Min(5, modified.Count)} of {modified.Count}): " + string.Join(" | ", lines));
        }
        catch (Exception ex) { AppLogger.Warn($"[ProjectManager] Delta diff logging skipped: {ex.Message}"); }
    }

    internal static bool TryGetBaselineReview(string? code, out ReviewStatus status)
    {
        string key = RowDelta.NormUpperKey(code);
        lock (_savedCodesSync)
        {
            if (key.Length > 0 && _baselineReviews.TryGetValue(key, out status)) return true;
        }
        status = default;
        return false;
    }

    private static SavedProjectPathMeta ToPathMeta(ProjectRecord p) =>
        new(p.Category, p.ProjectDetails.StartDate, p.ProjectDetails.ProjectName ?? string.Empty);

    // -------------------------------------------------------------------------
    // can_approve enforcement (EditNoApprove / ApproveOnly)
    // -------------------------------------------------------------------------
    private static readonly ApprovalBaseline<string> ProjectApprovalBaseline = new();

    /// <summary>Applies the user's can_approve rules to the sheet projects. <paramref name="addIssue"/> receives (project category table name, message).</summary>
    internal static void EnforceApprovalPermission(IReadOnlyList<ProjectRecord> projects, Action<ProjectRecord?, string> addIssue)
    {
        var mode = ApprovalGuard.GetMode(ManagerKeys.Project);
        if (mode == ApprovalMode.Full) return;
        var rows = projects.Where(p => p != null && !string.IsNullOrWhiteSpace(p.ProjectCode)).ToList();
        var byKey = rows.GroupBy(p => RowDelta.NormUpperKey(p.ProjectCode)).ToDictionary(g => g.Key, g => g.First());
        ApprovalGuard.Enforce(mode, "Project Manager", rows, ProjectApprovalBaseline, p => RowDelta.NormUpperKey(p.ProjectCode),
            p => ProjectApprovalBaseline.HasBaseline && !ProjectApprovalBaseline.TryGet(RowDelta.NormUpperKey(p.ProjectCode), out _),
            p => ApprovalGuard.ReviewState(p), ApprovalDataFingerprint, p => ApprovalGuard.ResetReview(p),
            p => $"Project {RowDelta.NormUpperKey(p.ProjectCode)}", msg => addIssue(null, msg), k => $"Project {k}");
    }

    private static string ApprovalDataFingerprint(ProjectRecord p)
    {
        InheritSavedCrew(p); // same crew alignment the delta save applies, so blank-crew sheets never look edited
        return ProjectFingerprint(p);
    }

    private static void CaptureProjectBaseline(List<ProjectRecord> projects)
    {
        ProjectApprovalBaseline.Capture(projects, p => RowDelta.NormUpperKey(p.ProjectCode), p => ApprovalGuard.ReviewState(p),
            ProjectFingerprint, p => !string.IsNullOrWhiteSpace(p.ProjectCode));
        ProjectBaseline.Capture(projects, p => p.ProjectCode, ProjectFingerprint, p => p.ServerUpdatedAt);
        var codes = new HashSet<string>(projects.Select(p => RowDelta.NormUpperKey(p.ProjectCode)).Where(c => c.Length > 0), StringComparer.OrdinalIgnoreCase);
        var meta = new Dictionary<string, SavedProjectPathMeta>(StringComparer.OrdinalIgnoreCase);
        var crew = new Dictionary<string, (List<string> Workers, List<string> Vehicles)>(StringComparer.OrdinalIgnoreCase);
        var reviews = new Dictionary<string, ReviewStatus>(StringComparer.OrdinalIgnoreCase);
        var fingerprints = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in projects)
        {
            string code = RowDelta.NormUpperKey(p.ProjectCode);
            if (code.Length > 0) { meta[code] = ToPathMeta(p); reviews[code] = p.ReviewStatus; fingerprints[code] = ProjectFingerprint(p); }
            RememberCrew(crew, p);
        }
        lock (_savedCodesSync)
        {
            _savedProjectCodes = codes;
            _savedProjectPathMeta = meta;
            _savedCrew = crew;
            _baselineReviews = reviews;
            _baselineFingerprints = fingerprints;
        }
    }

    private static void UpsertProjectBaseline(ProjectRecord p)
    {
        // Server re-reads (BuildProject) carry no crew: keep the last known crew so the fingerprint stays aligned.
        InheritSavedCrew(p);
        ProjectBaseline.UpsertEntry(p.ProjectCode, ProjectFingerprint(p), p.ServerUpdatedAt);
        if (!string.IsNullOrWhiteSpace(p.ProjectCode))
            ProjectApprovalBaseline.Set(RowDelta.NormUpperKey(p.ProjectCode), ApprovalGuard.ReviewState(p), ProjectFingerprint(p));
        string code = RowDelta.NormUpperKey(p.ProjectCode);
        if (code.Length > 0)
            lock (_savedCodesSync)
            {
                _savedProjectCodes.Add(code);
                _savedProjectPathMeta[code] = ToPathMeta(p);
                _baselineReviews[code] = p.ReviewStatus;
                _baselineFingerprints[code] = ProjectFingerprint(p);
                RememberCrew(_savedCrew, p);
            }
    }

    private readonly record struct RelocateTarget(string NewCode, string OldCode, ProjectCategory OldCategory, DateOnly OldStartDate, string OldProjectName);

    /// <summary>
    /// Resolves pending inline code renames that are valid against the sheet rows: the old code is saved and gone
    /// from the sheet, the new code is on the sheet, unsaved, and targeted by exactly one rename.
    /// </summary>
    private static List<ProjectCodeRename> ResolveCodeRenames(List<ProjectRecord> projects)
    {
        var result = new List<ProjectCodeRename>();
        var pending = SheetMapper.GetPendingCodeRenamesSnapshot();
        if (pending.Count == 0) return result;

        var byCode = new Dictionary<string, ProjectRecord>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in projects)
            if (p.ProjectCode.Length > 0) byCode.TryAdd(p.ProjectCode, p);

        var duplicateTargets = pending.Values
            .Select(RowDelta.NormUpperKey)
            .GroupBy(v => v, StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Count() > 1)
            .Select(g => g.Key)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        foreach (var kv in pending)
        {
            string oldCode = RowDelta.NormUpperKey(kv.Key);
            string newCode = RowDelta.NormUpperKey(kv.Value);
            if (oldCode.Length == 0 || newCode.Length == 0 || oldCode == newCode) continue;
            if (!IsSavedProjectCode(oldCode) || byCode.ContainsKey(oldCode)) continue;
            if (IsSavedProjectCode(newCode) || duplicateTargets.Contains(newCode)) continue;
            if (!byCode.TryGetValue(newCode, out var record)) continue;

            ProjectBaseline.TryGetUpdatedAt(oldCode, out var expectedTs);
            result.Add(new ProjectCodeRename(oldCode, newCode, record, expectedTs));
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

    /// <summary>True when the project is absent from the server baseline or its fingerprint differs from it.</summary>
    internal static bool IsProjectNewOrModified(ProjectRecord p)
    {
        if (p == null || string.IsNullOrWhiteSpace(p.ProjectCode)) return false;
        var delta = ProjectBaseline.Diff(new[] { p }, x => RowDelta.NormUpperKey(x.ProjectCode), ProjectFingerprint);
        if (!delta.HasBaseline) return true;
        return delta.Added.Count > 0 || delta.Modified.Count > 0;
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
            d.ScheduleMode.ToString(),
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
            RowDelta.Norm(d.Remarks),
            RowDelta.Norm(d.ProjectSpecification),
            RowDelta.Norm(d.PremixHoles ?? 0));
    }

    // Crew/vehicles last loaded from daily_project_schedules. A sheet row with blank Workers AND Vehicles (column
    // absent on InternalProjectsTable / older templates) inherits these so it never shows up as a spurious delta.
    private static Dictionary<string, (List<string> Workers, List<string> Vehicles)> _savedCrew = new(StringComparer.OrdinalIgnoreCase);

    private static void InheritSavedCrew(ProjectRecord p)
    {
        var d = p.ProjectDetails;
        if (d == null) return;
        d.Workers ??= new List<string>();
        d.Vehicles ??= new List<string>();
        if (d.Workers.Any(s => !string.IsNullOrWhiteSpace(s)) || d.Vehicles.Any(s => !string.IsNullOrWhiteSpace(s))) return;
        lock (_savedCodesSync)
        {
            if (!_savedCrew.TryGetValue(RowDelta.NormUpperKey(p.ProjectCode), out var crew)) return;
            d.Workers = new List<string>(crew.Workers);
            d.Vehicles = new List<string>(crew.Vehicles);
        }
    }

    private static void RememberCrew(Dictionary<string, (List<string> Workers, List<string> Vehicles)> target, ProjectRecord p)
    {
        string code = RowDelta.NormUpperKey(p.ProjectCode);
        var d = p.ProjectDetails;
        if (code.Length == 0 || d == null) return;
        var w = (d.Workers ?? new List<string>()).Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim()).ToList();
        var v = (d.Vehicles ?? new List<string>()).Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim().ToUpperInvariant()).ToList();
        if (w.Count > 0 || v.Count > 0) target[code] = (w, v);
        else target.Remove(code);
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
        ServerSyncHelper.RefreshConflictBaselines(Module, conflicts, db =>
        {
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
        });
    }

    // =========================================================================
    // 2. FETCH PROJECTS WITH OFFLINE FALLBACK
    // =========================================================================
    internal static List<ProjectRecord> FetchProjectRecords() =>
        ServerSyncHelper.FetchAuthoritativeList(Module, "ProjectRecord (project_master)", db =>
        {
            // project_name / nullable company_id (General + Internal Projects layout).
            ServerDispatcher.EnsureProjectSchema();

            var rawProjects = db.Query<dynamic>("SELECT * FROM project_master ORDER BY start_date DESC, project_id DESC;").ToList();
            AppLogger.Info($"[PostgreSQL Query] project_master returned {rawProjects.Count} record(s).");
            var projects = new List<ProjectRecord>();
            foreach (var p in rawProjects) projects.Add(BuildProject(p));

            ApplyDerivedLabourCosts(db, projects);

            ApplyDerivedClaimCosts(projects);
            ApplyDerivedRequestCounts(projects);

            ApplyDerivedInventoryCosts(projects);

            ApplyDerivedReferenceNoSources(db, projects);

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

            bool salariesOk = true;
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
                salariesOk = false;
            }

            var onBoardByDateStaff = new Dictionary<(DateOnly Date, long StaffId), List<string>>();
            var scheduledProjectsByDatePlate = new Dictionary<(DateOnly Date, string Plate), HashSet<string>>();
            var scheduleDays = new Dictionary<(string Code, DateOnly Date), (TimeOnly? Start, TimeOnly? End)>();
            var maxScheduleDate = new Dictionary<string, DateOnly>(StringComparer.OrdinalIgnoreCase);
            var daysByProject = new Dictionary<string, HashSet<DateOnly>>(StringComparer.OrdinalIgnoreCase);
            // Ordered distinct crew / vehicles per project (first scheduled row first => Row 1 Team Leader leads).
            var crewWorkers = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            var crewVehicles = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            static void AddDistinct(Dictionary<string, List<string>> map, string code, string value)
            {
                if (!map.TryGetValue(code, out var list)) map[code] = list = new List<string>();
                if (!list.Contains(value, StringComparer.OrdinalIgnoreCase)) list.Add(value);
            }
            foreach (var r in db.Query<dynamic>(
                @"SELECT schedule_date, project_id, workers, vehicles, actual_start_time, actual_end_time
                  FROM daily_project_schedules
                  WHERE COALESCE(trim(project_id), '') <> ''
                  ORDER BY schedule_date ASC, shift, slot_index;"))
            {
                DateOnly date = ServerSyncHelper.DateOrDefault((object?)r.schedule_date, DateOnly.MinValue);
                string projectId = RowDelta.NormUpperKey((r.project_id as object)?.ToString());
                if (date == DateOnly.MinValue || projectId.Length == 0) continue;

                if (!maxScheduleDate.TryGetValue(projectId, out var maxD) || date > maxD) maxScheduleDate[projectId] = date;
                if (!daysByProject.TryGetValue(projectId, out var dset)) daysByProject[projectId] = dset = new HashSet<DateOnly>();
                dset.Add(date);

                TimeOnly? s = SummaryTime((object?)r.actual_start_time), e = SummaryTime((object?)r.actual_end_time);
                scheduleDays.TryGetValue((projectId, date), out var cur0);
                scheduleDays[(projectId, date)] = (
                    s.HasValue && (!cur0.Start.HasValue || s < cur0.Start) ? s : cur0.Start,
                    e.HasValue && (!cur0.End.HasValue || e > cur0.End) ? e : cur0.End);

                foreach (string v in SummaryStrings((object?)r.vehicles))
                {
                    if (!string.IsNullOrWhiteSpace(v)) AddDistinct(crewVehicles, projectId, v.Trim().ToUpperInvariant());
                    var key = (date, v.ToUpperInvariant());
                    if (!scheduledProjectsByDatePlate.TryGetValue(key, out var pset))
                        scheduledProjectsByDatePlate[key] = pset = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    pset.Add(projectId);
                }

                if ((object?)r.workers is not IEnumerable<string> workers) continue;
                foreach (string w in workers)
                {
                    if (!string.IsNullOrWhiteSpace(w)) AddDistinct(crewWorkers, projectId, w.Trim());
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
            var otByProject = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
            var clockByProjectDate = new Dictionary<(string Code, DateOnly Date), (TimeOnly? In, TimeOnly? Out)>();
            int workerDays = 0;
            foreach (var a in db.Query<dynamic>(
                @"SELECT schedule_date, staff_id, attendance_status,
                         COALESCE(project_check_ins, '') AS project_check_ins,
                         COALESCE(planned_projects, '') AS planned_projects,
                         projects_done,
                         total_flattened_hours, ot_hours, additional_ot_hours, clock_in_time, clock_out_time
                  FROM daily_attendances;"))
            {
                long staffId = a.staff_id != null ? Convert.ToInt64((object)a.staff_id, CultureInfo.InvariantCulture) : 0;
                decimal flattenHours = ServerSyncHelper.Dec((object?)a.total_flattened_hours);
                DateOnly date = ServerSyncHelper.DateOrDefault((object?)a.schedule_date, DateOnly.MinValue);
                if (staffId <= 0 || date == DateOnly.MinValue) continue;

                List<string> dayProjects = ResolveWorkerDayProjects(a, date, staffId, onBoardByDateStaff);
                if (dayProjects.Count == 0) continue;

                TimeOnly? cin = SummaryTime((object?)a.clock_in_time), cout = SummaryTime((object?)a.clock_out_time);
                decimal ot = ServerSyncHelper.Dec((object?)a.ot_hours) + ServerSyncHelper.Dec((object?)a.additional_ot_hours);
                var weights = ComputeDayProjectWeights(dayProjects, date, scheduleDays);
                foreach (string code in dayProjects)
                {
                    if (!daysByProject.TryGetValue(code, out var dset)) daysByProject[code] = dset = new HashSet<DateOnly>();
                    dset.Add(date);
                    clockByProjectDate.TryGetValue((code, date), out var cc);
                    clockByProjectDate[(code, date)] = (
                        cin.HasValue && (!cc.In.HasValue || cin < cc.In) ? cin : cc.In,
                        cout.HasValue && (!cc.Out.HasValue || cout > cc.Out) ? cout : cc.Out);
                    if (ot > 0m)
                    {
                        decimal otShare = ot * weights[code];
                        otByProject[code] = otByProject.TryGetValue(code, out decimal o0) ? o0 + otShare : otShare;
                    }
                }

                if (!salariesOk || flattenHours <= 0m) continue;
                if (!staffById.TryGetValue(staffId, out var staff)) continue;

                decimal hourly = staff.GetEffectiveSalary(date)?.GetHourlyRateExact() ?? 0m;
                if (hourly <= 0m) continue;

                decimal dayLabour = flattenHours * hourly;
                foreach (string code in dayProjects)
                {
                    decimal share = dayLabour * weights[code];
                    labourByProject[code] = labourByProject.TryGetValue(code, out decimal cur) ? cur + share : share;
                }
                workerDays++;
            }

            // Site/project clock duration per (project, date), floored to 0.5h (matches ProjectSummaryTable).
            var hoursByProject = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
            var allKeys = new HashSet<(string Code, DateOnly Date)>(scheduleDays.Keys);
            allKeys.UnionWith(clockByProjectDate.Keys);
            foreach (var key in allKeys)
            {
                scheduleDays.TryGetValue(key, out var sd);
                TimeOnly? start = sd.Start, end = sd.End;
                if (start == null && end == null && clockByProjectDate.TryGetValue(key, out var cc))
                {
                    start = cc.In;
                    end = cc.Out;
                }
                if (!start.HasValue || !end.HasValue) continue;
                decimal hrs = (decimal)(end.Value.ToTimeSpan() - start.Value.ToTimeSpan()).TotalHours;
                if (end.Value < start.Value) hrs += 24m;
                hrs = Math.Floor(hrs * 2m) / 2m;
                if (hrs > 0m) hoursByProject[key.Code] = hoursByProject.TryGetValue(key.Code, out decimal h0) ? h0 + hrs : hrs;
            }

            foreach (var p in projects)
            {
                string code = RowDelta.NormUpperKey(p.ProjectCode);
                var d = p.ProjectDetails;
                if (salariesOk)
                    d.LabourCost = labourByProject.TryGetValue(code, out decimal total) && total > 0m
                        ? decimal.Round(total, 2, MidpointRounding.AwayFromZero)
                        : null;
                if (ProjectStatusRules.IsPostWork(d.Status) && maxScheduleDate.TryGetValue(code, out var maxDate))
                {
                    // StartDate is non-nullable DateOnly; clamp so ActualEndDate is never before a valid StartDate.
                    bool hasStart = d.StartDate != default;
                    d.ActualEndDate = hasStart && maxDate < d.StartDate ? d.StartDate : maxDate;
                }
                int days = daysByProject.TryGetValue(code, out var ds) ? ds.Count : 0;
                d.DaysWorked = days > 0 ? days : null;
                d.TotalHours = hoursByProject.TryGetValue(code, out decimal th) && th > 0m ? th : null;
                decimal otTotal = otByProject.TryGetValue(code, out decimal ot2) ? decimal.Round(ot2, 2, MidpointRounding.AwayFromZero) : 0m;
                d.TotalOvertimeHours = otTotal > 0m ? otTotal : null;
                d.Workers = crewWorkers.TryGetValue(code, out var cw) ? cw : new List<string>();
                d.Vehicles = crewVehicles.TryGetValue(code, out var cv) ? cv : new List<string>();
            }
            AppLogger.Info($"[{Module}] Derived schedule/attendance metrics: {workerDays} costed worker-day(s) across {daysByProject.Count} project(s).");

            ApplyDerivedVehicleMetrics(db, projects, scheduledProjectsByDatePlate, scheduleDays);
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[{Module}] Derived labour cost calculation skipped: {ex.Message}");
        }
    }

    /// <summary>
    /// Same-day cost split weights: proportional to each project's confirmed (ActualStart, ActualEnd) duration
    /// (midnight crossing => +24h) when EVERY project has a valid positive duration; otherwise equal 1/N.
    /// </summary>
    private static Dictionary<string, decimal> ComputeDayProjectWeights(IReadOnlyCollection<string> codes, DateOnly date,
        Dictionary<(string Code, DateOnly Date), (TimeOnly? Start, TimeOnly? End)> scheduleDays)
    {
        var weights = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
        if (codes.Count == 0) return weights;

        var durations = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
        bool allValid = true;
        foreach (string code in codes)
        {
            if (!scheduleDays.TryGetValue((code, date), out var sd) || !sd.Start.HasValue || !sd.End.HasValue)
            {
                allValid = false;
                break;
            }
            decimal hrs = (decimal)(sd.End.Value.ToTimeSpan() - sd.Start.Value.ToTimeSpan()).TotalHours;
            if (sd.End.Value < sd.Start.Value) hrs += 24m;
            if (hrs <= 0m) { allValid = false; break; }
            durations[code] = hrs;
        }

        decimal sum = allValid ? durations.Values.Sum() : 0m;
        foreach (string code in codes)
            weights[code] = allValid && sum > 0m ? durations[code] / sum : 1m / codes.Count;
        return weights;
    }

    // =========================================================================
    // 2a2. DERIVED VEHICLE METRICS (direct tag + same-day split across scheduled projects)
    // =========================================================================
    private static void ApplyDerivedVehicleMetrics(PostgreSqlService db, List<ProjectRecord> projects,
        Dictionary<(DateOnly Date, string Plate), HashSet<string>> scheduledProjectsByDatePlate,
        Dictionary<(string Code, DateOnly Date), (TimeOnly? Start, TimeOnly? End)> scheduleDays)
    {
        try
        {
            var hourMeterPlates = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var v in ServerSyncHelper.LoadVehiclePlateDirectory(Module))
                if (Enum.TryParse<VehicleType>(v.Type, true, out var vt) && VehicleRecord.IsHourMeterType(vt))
                    hourMeterPlates.Add(v.Plate);

            var odo = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
            var fuel = new Dictionary<string, decimal>(StringComparer.OrdinalIgnoreCase);
            void Add(Dictionary<string, decimal> d, string code, decimal v) =>
                d[code] = d.TryGetValue(code, out decimal c) ? c + v : v;

            foreach (var o in db.Query<dynamic>(
                "SELECT date, vehicle_plate, odometer_before, current_odometer, amount, COALESCE(project, '') AS project FROM vehicle_odometers;"))
            {
                DateOnly date = ServerSyncHelper.DateOrDefault((object?)o.date, DateOnly.MinValue);
                string plate = ((string?)(o.vehicle_plate ?? string.Empty)).Trim().ToUpperInvariant();
                string project = RowDelta.NormUpperKey((o.project as object)?.ToString());
                decimal before = ServerSyncHelper.Dec((object?)o.odometer_before);
                decimal current = ServerSyncHelper.Dec((object?)o.current_odometer);
                decimal delta = (before > 0m && current > before)
                    ? Math.Min(current - before, hourMeterPlates.Contains(plate) ? 50m : 1000m) : 0m;
                decimal amount = ServerSyncHelper.Dec((object?)o.amount);

                if (project.Length > 0)
                {
                    Add(odo, project, delta);
                    Add(fuel, project, amount);
                }
                else if (date != DateOnly.MinValue
                    && scheduledProjectsByDatePlate.TryGetValue((date, plate), out var projs) && projs.Count > 0)
                {
                    var weights = ComputeDayProjectWeights(projs, date, scheduleDays);
                    foreach (string code in projs)
                    {
                        Add(odo, code, delta * weights[code]);
                        Add(fuel, code, amount * weights[code]);
                    }
                }
            }

            foreach (var p in projects)
            {
                string code = RowDelta.NormUpperKey(p.ProjectCode);
                decimal od = odo.TryGetValue(code, out decimal o1) ? decimal.Round(o1, 1, MidpointRounding.AwayFromZero) : 0m;
                decimal fu = fuel.TryGetValue(code, out decimal f1) ? decimal.Round(f1, 2, MidpointRounding.AwayFromZero) : 0m;
                p.ProjectDetails.TotalOdometer = od > 0m ? od : null;
                p.ProjectDetails.FuelCost = fu > 0m ? fu : null;
            }
            AppLogger.Info($"[{Module}] Derived vehicle metrics across {odo.Count} project(s).");
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[{Module}] Derived vehicle metrics skipped: {ex.Message}");
        }
    }

    // =========================================================================
    // 2b. DERIVED CLAIM COST / ACTUAL RETURN (Claim Manager claims_master totals)
    // =========================================================================
    private static void ApplyDerivedClaimCosts(List<ProjectRecord> projects)
    {
        try
        {
            var claimTotals = ServerDispatcher.FetchProjectClaimTotals();
            var returnTotals = ServerDispatcher.FetchProjectActualReturnTotals();
            foreach (var project in projects)
            {
                string code = RowDelta.NormUpperKey(project.ProjectCode);
                project.ProjectDetails.ClaimCost = claimTotals.TryGetValue(code, out var total) && total != 0m
                    ? decimal.Round(total, 2, MidpointRounding.AwayFromZero)
                    : null;
                project.ProjectDetails.ActualReturn = returnTotals.TryGetValue(code, out var ret)
                    ? decimal.Round(ret, 2, MidpointRounding.AwayFromZero)
                    : 0m;
            }
            AppLogger.Info($"[{Module}] Derived claim cost across {claimTotals.Count} project(s).");
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[{Module}] Derived claim cost calculation skipped: {ex.Message}");
        }
    }

    // Derived "Request Made" (Telegram public.worker_requests); never persisted to project_master.
    private static void ApplyDerivedRequestCounts(List<ProjectRecord> projects)
    {
        try
        {
            var db = new PostgreSqlService();
            var counts = new Dictionary<string, (int Pending, int Total)>(StringComparer.OrdinalIgnoreCase);
            foreach (var r in db.Query<dynamic>(
                @"SELECT UPPER(TRIM(COALESCE(project_id, ''))) AS project_code,
                         COUNT(*) FILTER (WHERE status = 'pending')::int AS pending_cnt,
                         COUNT(*)::int AS total_cnt
                  FROM public.worker_requests
                  WHERE status <> 'cancelled' AND TRIM(COALESCE(project_id, '')) <> ''
                  GROUP BY UPPER(TRIM(COALESCE(project_id, '')));"))
            {
                string code = ((string?)(r.project_code ?? string.Empty) ?? string.Empty).Trim();
                if (code.Length == 0) continue;
                counts[code] = (Convert.ToInt32((object)r.pending_cnt, CultureInfo.InvariantCulture),
                                Convert.ToInt32((object)r.total_cnt, CultureInfo.InvariantCulture));
            }
            foreach (var project in projects)
            {
                string code = RowDelta.NormUpperKey(project.ProjectCode);
                if (!counts.TryGetValue(code, out var c)) { project.ProjectDetails.RequestMade = string.Empty; continue; }
                project.ProjectDetails.RequestMade = c.Pending > 0 ? $"{c.Pending} pending / {c.Total}"
                    : c.Total > 0 ? c.Total.ToString(CultureInfo.InvariantCulture) : string.Empty;
            }
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[{Module}] Derived request counts skipped: {ex.Message}");
        }
    }

    private static void ApplyDerivedInventoryCosts(List<ProjectRecord> projects)
    {
        try
        {
            var totals = ServerDispatcher.FetchProjectInventoryCosts();
            foreach (var project in projects)
            {
                string code = RowDelta.NormUpperKey(project.ProjectCode);
                totals.TryGetValue(code, out var t);
                project.ProjectDetails.PartsCost = t.PartsCost != 0m ? decimal.Round(t.PartsCost, 2, MidpointRounding.AwayFromZero) : null;
                project.ProjectDetails.ToolCost = t.ToolCost != 0m ? decimal.Round(t.ToolCost, 2, MidpointRounding.AwayFromZero) : null;
                project.ProjectDetails.PartsUsed = string.IsNullOrWhiteSpace(t.PartsUsed) ? null : t.PartsUsed;
                project.ProjectDetails.MaterialsCost = t.MaterialsCost != 0m ? decimal.Round(t.MaterialsCost, 2, MidpointRounding.AwayFromZero) : null;
                project.ProjectDetails.MaterialsUsed = string.IsNullOrWhiteSpace(t.MaterialsUsed) ? null : t.MaterialsUsed;
            }
            AppLogger.Info($"[{Module}] Derived inventory cost across {totals.Count} project(s).");
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[{Module}] Derived inventory cost calculation skipped: {ex.Message}");
        }
    }

    // =========================================================================
    // 2b. DERIVED REFERENCE NO PROVENANCE (hover tooltip)
    // =========================================================================
    /// <summary>Seeds a non-dirty letter/iJob file provenance entry for "Reference No" when none is stored yet.</summary>
    private static void SeedReferenceNoFileProvenance(string projectCode, string referenceNoSource, string? fileName = null)
    {
        try
        {
            if (referenceNoSource.Length == 0 || referenceNoSource.StartsWith("Manual", StringComparison.OrdinalIgnoreCase)) return;
            string? rowKey = ProvenanceTracker.NormalizeRowKey(projectCode);
            if (rowKey == null) return;

            // Non-dirty; preserves any existing RowSource.
            ProvenanceTracker.SeedRowSource("AllProjectsTable", rowKey, referenceNoSource);
            if (ProvenanceTracker.TryGetField("AllProjectsTable", rowKey, "Reference No", out _)) return;

            ProvenanceTracker.TryGetRow("AllProjectsTable", rowKey, out var row);
            row ??= new RowProvenanceRecord { TableKey = ProvenanceTracker.ResolveTableKey("AllProjectsTable"), RowKey = rowKey };
            if (string.IsNullOrWhiteSpace(row.RowSource)) row.RowSource = referenceNoSource;
            row.Fields["Reference No"] = new FieldProvenanceEntry
            {
                Origin = FieldProvenanceEntry.File,
                FileName = !string.IsNullOrWhiteSpace(fileName) ? fileName : referenceNoSource,
                ExternalSystem = FileExtractors.LetterIJob
            };
            ProvenanceTracker.LoadBatch(new[] { row });
        }
        catch { }
    }

    private static void ApplyDerivedReferenceNoSources(PostgreSqlService db, List<ProjectRecord> projects)
    {
        try
        {
            var ids = projects
                .Where(p => !string.IsNullOrWhiteSpace(p.ProjectDetails.ReferenceNo))
                .Select(p => p.ProjectCode)
                .Where(c => !string.IsNullOrWhiteSpace(c))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            if (ids.Length == 0) return;

            static string S(object? v) => v?.ToString()?.Trim() ?? string.Empty;
            var ijobs = new Dictionary<string, (string Wo, string Case, string Sa)>(StringComparer.OrdinalIgnoreCase);
            var orders = new Dictionary<string, (string No, DateTime? Date)>(StringComparer.OrdinalIgnoreCase);
            var files = new Dictionary<string, (string Category, string Name, string Source)>(StringComparer.OrdinalIgnoreCase);

            foreach (var r in db.Query<dynamic>(
                "SELECT linked_project_id, work_order_no, case_id, sa_number FROM airselangor_ijobs WHERE linked_project_id = ANY(@Ids);", new { Ids = ids }))
            {
                string key = S((object?)r.linked_project_id);
                if (key.Length > 0 && !ijobs.ContainsKey(key))
                    ijobs[key] = (S((object?)r.work_order_no), S((object?)r.case_id), S((object?)r.sa_number));
            }
            foreach (var r in db.Query<dynamic>(
                "SELECT matched_project_id, order_number, order_date, supplier_name FROM oracle_orders WHERE matched_project_id = ANY(@Ids);", new { Ids = ids }))
            {
                string key = S((object?)r.matched_project_id);
                if (key.Length == 0 || orders.ContainsKey(key)) continue;
                object? od = (object?)r.order_date;
                DateTime? date = od is DateTime dt ? dt : null;
                orders[key] = (S((object?)r.order_number), date);
            }
            foreach (var r in db.Query<dynamic>(
                "SELECT DISTINCT ON (project_id) project_id, category, display_name, source FROM project_files " +
                "WHERE NOT is_deleted AND project_id = ANY(@Ids) " +
                "ORDER BY project_id, CASE category WHEN 'Letter' THEN 0 WHEN 'Other' THEN 1 ELSE 2 END, uploaded_at ASC;", new { Ids = ids }))
            {
                files[S((object?)r.project_id)] = (S((object?)r.category), S((object?)r.display_name), S((object?)r.source));
            }

            foreach (var project in projects)
            {
                var d = project.ProjectDetails;
                string refNo = (d.ReferenceNo ?? string.Empty).Trim();
                if (refNo.Length == 0) continue;
                string code = project.ProjectCode;
                string src = (d.ReferenceNoSource ?? string.Empty).Trim();
                string seedSource = string.Empty;
                string? seedFile = null;
                bool hasIjob = ijobs.TryGetValue(code, out var ij);
                var sb = new System.Text.StringBuilder("Reference No Source");

                string PortalIds()
                {
                    var parts = new List<string>();
                    if (ij.Case.Length > 0) parts.Add($"Case {ij.Case}");
                    if (ij.Wo.Length > 0) parts.Add($"WO {ij.Wo}");
                    if (ij.Sa.Length > 0) parts.Add($"SA {ij.Sa}");
                    return parts.Count > 0 ? "\nPortal IDs: " + string.Join(" | ", parts) : string.Empty;
                }

                if (src.StartsWith("Manual", StringComparison.OrdinalIgnoreCase))
                {
                    sb.Append("\nSource: ").Append(string.Equals(src, "Manual", StringComparison.OrdinalIgnoreCase) ? "Manual entry" : src);
                    if (hasIjob) sb.Append(PortalIds());
                }
                else if (hasIjob)
                {
                    if (ij.Sa.Length > 0 && string.Equals(ij.Sa, refNo, StringComparison.OrdinalIgnoreCase))
                        sb.Append("\nSource: Air Selangor Portal — Service Appointment (SA Number)");
                    else if (ij.Wo.Length > 0 && string.Equals(ij.Wo, refNo, StringComparison.OrdinalIgnoreCase))
                        sb.Append("\nSource: Air Selangor Portal — Work Order No");
                    else if (ij.Case.Length > 0 && string.Equals(ij.Case, refNo, StringComparison.OrdinalIgnoreCase))
                        sb.Append("\nSource: Air Selangor Portal — Case ID");
                    else if (src.Length > 0) sb.Append("\nSource: ").Append(src);
                    else sb.Append("\nSource: Air Selangor iJob (imported)");
                    sb.Append(PortalIds());
                    seedSource = "Air Selangor iJob";
                }
                else if (orders.TryGetValue(code, out var ord) && ord.No.Length > 0
                         && (string.Equals(ord.No, refNo, StringComparison.OrdinalIgnoreCase)
                             || ord.No.StartsWith(refNo, StringComparison.OrdinalIgnoreCase)
                             || refNo.StartsWith(ord.No, StringComparison.OrdinalIgnoreCase)))
                {
                    sb.Append("\nSource: Oracle Supplier Portal — Purchase Order");
                    sb.Append("\nOrder: ").Append(ord.No);
                    if (ord.Date.HasValue) sb.Append($" ({ord.Date.Value:yyyy-MM-dd})");
                    seedSource = "Oracle Portal";
                }
                else if (src.Length > 0)
                {
                    sb.Append("\nSource: ").Append(src);
                    seedSource = src;
                }
                else if (files.TryGetValue(code, out var f))
                {
                    string friendly = f.Source switch
                    {
                        "OraclePortal" => "Oracle Portal file",
                        "ProjectImport" => "AI PDF Import",
                        "OneDriveImport" => "OneDrive Import",
                        "OneDriveShortcut" => "OneDrive Shortcut",
                        "TelegramBot" => "Telegram Bot",
                        "" => "Project File",
                        _ => f.Source
                    };
                    sb.Append("\nSource: ").Append(friendly);
                    sb.Append($"\nFile: {f.Name} ({f.Category})");
                    seedSource = friendly;
                    seedFile = f.Name;
                }
                else sb.Append("\nSource: Manual entry");

                if (seedSource.Length > 0) SeedReferenceNoFileProvenance(code, seedSource, seedFile);
                d.ReferenceNoTooltip = sb.ToString();
            }
        }
        catch (Exception ex)
        {
            if (ServerEnvironment.IsConnectionException(ex)) throw;
            AppLogger.Warn($"[{Module}] Reference No provenance lookup skipped: {ex.Message}");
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
        var scheduleMode = Enum.TryParse<ProjectScheduleMode>(Str(Col((object)p, "schedule_mode")), true, out var sm) ? sm : ProjectScheduleMode.Off;

        object? staffId = p.staff_id;
        object? companyId = p.company_id;
        object? actualEnd = p.actual_end_date;
        object? premixRaw = Col((object)p, "premix_holes");
        int premixHoles = premixRaw is null or DBNull ? 0 : Convert.ToInt32(premixRaw);

        var record = new ProjectRecord
        {
            ProjectCode = Str(p.project_id).Trim().ToUpperInvariant(),
            Category = category,
            ProjectDetails = new ProjectDetails
            {
                ProjectName = Str(Col((object)p, "project_name")),
                ReferenceNo = Str(p.reference_no),
                ReferenceNoSource = Str(Col((object)p, "reference_no_source")),
                ProjectSpecification = !string.IsNullOrWhiteSpace(Str(Col((object)p, "project_specification")))
                    ? Str(Col((object)p, "project_specification"))
                    : Str(Col((object)p, "vehicle_plate")),
                VehiclePlate = Str(Col((object)p, "vehicle_plate")).Trim().ToUpperInvariant(),
                ProjectType = types,
                Priority = priority,
                Status = status,
                ScheduleMode = ProjectStatusRules.ShouldResetScheduleMode(status) ? ProjectScheduleMode.Off : scheduleMode,
                StatusManualOverride = Col((object)p, "status_manual_override") is bool smo && smo,
                StatusReason = Str(Col((object)p, "status_reason")),
                CreatedBy = Str(Col((object)p, "created_by")),
                ApprovedBy = Str(Col((object)p, "approved_by")),
                ApprovedAt = Col((object)p, "approved_at") is DateTime approvedAt ? approvedAt : null,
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
                DaysWorked = p.days_worked != null ? Convert.ToInt32(p.days_worked) : (int?)null,
                TotalHours = DecN(Col((object)p, "total_hours")),
                TotalOvertimeHours = DecN(Col((object)p, "total_overtime_hours")),
                TotalOdometer = DecN(p.total_odometer),
                FuelCost = DecN(p.fuel_cost),
                LabourCost = DecN(p.labour_cost),
                ClaimCost = DecN(p.claim_cost),
                ActualProjectCost = DecN(p.actual_project_cost),
                ProfitMargin = DecN(p.profit_margin),
                PremixHoles = premixHoles > 0 ? premixHoles : null
            },
            ServerUpdatedAt = RowDelta.ReadUpdatedAt((object)p)
        };
        return ServerSyncHelper.ApplyReview(record, (object)p);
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

            // 2c. Telegram requests per creation date (Asia/Singapore); request-only dates get their own row.
            var requestsByDate = new Dictionary<DateOnly, (int Pending, List<string> Items)>();
            try
            {
                foreach (var r in db.Query<dynamic>(
                    @"SELECT (r.created_at AT TIME ZONE 'Asia/Singapore')::date AS req_date,
                             COALESCE(r.request_type, '') AS request_type, COALESCE(r.title, '') AS title,
                             r.quantity AS qty, COALESCE(r.uom, '') AS uom, COALESCE(r.status, '') AS status,
                             COALESCE(NULLIF(TRIM(m.short_name), ''), TRIM(m.staff_name), '') AS requester
                      FROM public.worker_requests r
                      LEFT JOIN staff_master m ON m.staff_id = r.staff_id
                      WHERE UPPER(TRIM(COALESCE(r.project_id, ''))) = @Code AND r.status <> 'cancelled'
                      ORDER BY r.created_at DESC;",
                    new { Code = codeUpper }))
                {
                    DateOnly d = ServerSyncHelper.DateOrDefault((object?)r.req_date, DateOnly.MinValue);
                    if (d == DateOnly.MinValue) continue;
                    if (!requestsByDate.TryGetValue(d, out var agg)) agg = (0, new List<string>());
                    string type = ((string?)r.request_type ?? string.Empty).Trim();
                    string title = ((string?)r.title ?? string.Empty).Trim();
                    string status = ((string?)r.status ?? string.Empty).Trim();
                    string who = ((string?)r.requester ?? string.Empty).Trim();
                    string uom = ((string?)r.uom ?? string.Empty).Trim();
                    string text = type.Length > 0 && title.Length > 0 ? $"{type}: {title}" : type + title;
                    if ((object?)r.qty != null)
                    {
                        string qty = Convert.ToDecimal((object)r.qty, CultureInfo.InvariantCulture).ToString("0.##", CultureInfo.InvariantCulture);
                        text += $" x {qty}{(uom.Length > 0 ? " " + uom : string.Empty)}";
                    }
                    if (status.Length > 0) text += $" [{status}]";
                    if (who.Length > 0) text += $" — {who}";
                    agg.Items.Add(text);
                    if (status.Equals("pending", StringComparison.OrdinalIgnoreCase)) agg.Pending++;
                    requestsByDate[d] = agg;
                    dates.Add(d);
                }
            }
            catch (Exception ex)
            {
                if (ServerEnvironment.IsConnectionException(ex)) throw;
                AppLogger.Warn($"[{Module}] Project summary: requests lookup skipped: {ex.Message}");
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

            // 5b. Untagged odometer rows are split evenly across every project the plate was scheduled on that day.
            if (odoRows.Any(o => o.Project.Length == 0))
            {
                try
                {
                    var projectsByDatePlate = new Dictionary<(DateOnly, string), HashSet<string>>();
                    foreach (var r in db.Query<dynamic>(
                        @"SELECT schedule_date, project_id, vehicles FROM daily_project_schedules
                          WHERE schedule_date = ANY(@Dates) AND COALESCE(trim(project_id), '') <> '';",
                        new { Dates = dateArr }))
                    {
                        DateOnly d = ServerSyncHelper.DateOrDefault((object?)r.schedule_date, DateOnly.MinValue);
                        string pid = RowDelta.NormUpperKey((r.project_id as object)?.ToString());
                        if (d == DateOnly.MinValue || pid.Length == 0) continue;
                        foreach (string v in SummaryStrings((object?)r.vehicles))
                        {
                            var key = (d, v.Trim().ToUpperInvariant());
                            if (!projectsByDatePlate.TryGetValue(key, out var set))
                                projectsByDatePlate[key] = set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                            set.Add(pid);
                        }
                    }
                    for (int i = 0; i < odoRows.Count; i++)
                    {
                        var o = odoRows[i];
                        if (o.Project.Length == 0 && projectsByDatePlate.TryGetValue((o.Date, o.Plate), out var set) && set.Count > 1)
                            odoRows[i] = (o.Date, o.Plate, o.Project, o.Delta / set.Count, o.Amount / set.Count);
                    }
                }
                catch (Exception ex)
                {
                    if (ServerEnvironment.IsConnectionException(ex)) throw;
                    AppLogger.Warn($"[{Module}] Project summary: odometer split skipped: {ex.Message}");
                }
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
                bool hasRequests = requestsByDate.TryGetValue(date, out var rq);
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
                    RejectedClaims = hasClaims ? FormatClaimTypeCounts(cl.RejectedTypes) : string.Empty,
                    RequestsMade = hasRequests ? string.Join("; ", rq.Items) : string.Empty,
                    PendingRequests = hasRequests && rq.Pending > 0 ? rq.Pending : null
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
                          Short: s.StaffDetails.PreferredShortName?.Trim() ?? string.Empty))
            .Where(s => s.Short.Length > 0)
            .OrderBy(s => s.Id)
            .ToList();

        if (valid.Count == 0) return;
        DataList.SyncAlignedLists(new Dictionary<string, IEnumerable<string>>
        {
            ["StaffIDList"] = valid.Select(s => s.Id.ToString()).ToList(),
            ["StaffNameList"] = valid.Select(s => s.Short).ToList(),
            ["StaffShortNameList"] = valid.Select(s => s.Short).ToList(),
        });
    }

    // VehiclePlateList and VehiclePlateTypeList stay index-aligned ("PLATE — Type" dropdown labels).
    private static void SyncVehicleList() =>
        DataList.SyncVehiclePlateLists(ServerSyncHelper.LoadVehiclePlateDirectory(Module));

    private static void SyncCompanyLists()
    {
        var companies = FetchCompanies().Where(c => c.CompanyID > 0).OrderBy(c => c.CompanyID).ToList();
        if (companies.Count == 0) return;
        DataList.SyncAlignedLists(new Dictionary<string, IEnumerable<string>>
        {
            ["CompanyIDList"] = companies.Select(c => c.CompanyID.ToString()).ToList(),
            ["CompanyNameList"] = companies
                .Select(c => !string.IsNullOrWhiteSpace(c.ShortCompanyName) ? c.ShortCompanyName : c.LegalCompanyName)
                .ToList(),
            ["LegalCompanyNameList"] = companies
                .Select(c => !string.IsNullOrWhiteSpace(c.LegalCompanyName) ? c.LegalCompanyName : c.ShortCompanyName)
                .ToList(),
        });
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
            foreach (var r in db.Query<dynamic>("SELECT * FROM company_master WHERE is_internal = TRUE AND is_active = TRUE ORDER BY company_id;"))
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
