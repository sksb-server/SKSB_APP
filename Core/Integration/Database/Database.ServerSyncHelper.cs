namespace SKSB_App.Core.Integration.Database;

using System.Collections;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookSave.Storage;

/// <summary>
/// Shared fetch / save plumbing for every module's ServerSyncCommands: offline simulation guard,
/// local JSON snapshot caching, DEBUG download audit, error logging and offline fallback.
/// </summary>
public static class ServerSyncHelper
{
    // =========================================================================
    // 1. FETCH (ONLINE = SERVER ONLY, OFFLINE = LOCAL SNAPSHOT ONLY)
    // =========================================================================

    /// <summary>
    /// Online Mode: runs <paramref name="dbFetcher"/> against PostgreSQL and returns the result; a null result or a
    /// non-connection failure yields null (never snapshot data). Offline Mode (or a connection failure, which flips
    /// the app into Offline Mode): returns <see cref="OfflineSnapshot.Load{T}"/>. Fetching never writes the snapshot.
    /// </summary>
    public static T? FetchWithOfflineFallback<T>(
        string scopeName,
        Func<PostgreSqlService, T?> dbFetcher,
        Func<T, string>? debugFormatter = null)
    {
        using var _ = AppLogger.Scope(scopeName);

        if (ServerEnvironment.IsOnline)
        {
            try
            {
                T? result = dbFetcher(new PostgreSqlService());
#if DEBUG
                if (result != null && debugFormatter != null)
                {
                    AppLogger.Info($"[PostgreSQL Download - {scopeName}]\n{debugFormatter(result)}");
                }
#endif
                return result;
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[{scopeName}] Server fetch failed", ex);
                if (ServerEnvironment.IsConnectionException(ex)) ServerEnvironment.EnterOfflineMode(ex.Message);
                else return default; // Online + SQL error: never mix in offline data.
            }
        }

        T? fallback = OfflineSnapshot.Load<T>();
        AppLogger.Warn($"[{scopeName}] OFFLINE MODE: {(fallback == null ? "no local snapshot found" : "loaded local snapshot")}.");
        return fallback;
    }

    // =========================================================================
    // 1b. SERVER-AUTHORITATIVE LIST FETCH
    // =========================================================================

    /// <summary>
    /// Online Mode: the server result is authoritative even when empty (never mixed with the snapshot).
    /// Offline Mode (or a connection failure that flips the app offline): the local snapshot is used.
    /// A non-connection error while online is logged and yields an empty list. Never writes the snapshot.
    /// </summary>
    public static List<T> FetchAuthoritativeList<T>(
        string module,
        string tableLabel,
        Func<PostgreSqlService, List<T>> dbFetcher,
        Func<List<T>, string>? debugFormatter = null)
    {
        using var _ = AppLogger.Scope($"{module}.Fetch {tableLabel}");

        if (ServerEnvironment.IsOnline)
        {
            try
            {
                var list = dbFetcher(new PostgreSqlService());
                OfflineSnapshot.LogDataSource(module, tableLabel, "SERVER", list.Count == 0 ? "server reachable but empty" : $"{list.Count} row(s)");
#if DEBUG
                if (debugFormatter != null)
                {
                    AppLogger.Info($"[PostgreSQL Download - {tableLabel}]\n{debugFormatter(list)}");
                }
#endif
                return list;
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[{module}] {tableLabel} server query failed", ex);
                if (ServerEnvironment.IsConnectionException(ex)) ServerEnvironment.EnterOfflineMode(ex.Message);
                else return new List<T>(); // Online + SQL error: never mix in offline data.
            }
        }

        OfflineSnapshot.LogDataSource(module, tableLabel, "OFFLINE CACHE", ServerEnvironment.LastOfflineReason);
        var fallback = OfflineSnapshot.Load<List<T>>() ?? new List<T>();
        AppLogger.Warn($"[{module}] OFFLINE MODE: loaded {fallback.Count} {tableLabel} row(s) from the local snapshot.");
        return fallback;
    }

    // =========================================================================
    // 1c. DYNAMIC DAPPER ROW HELPERS
    // =========================================================================

    /// <summary>Reads a column that may not exist yet on an un-migrated database (DapperRow is an IDictionary); missing => null.</summary>
    public static object? Col(object row, string column) =>
        row is IDictionary<string, object?> d && d.TryGetValue(column, out var value) ? value : null;

    /// <summary>Text form of <see cref="Col"/>; missing / NULL => empty string.</summary>
    public static string ColumnText(object row, string column) => Col(row, column)?.ToString() ?? string.Empty;

    /// <summary>
    /// Copies the optional <c>review_status</c> / <c>review_reason</c> / <c>reviewed_by</c> / <c>reviewed_at</c> columns onto
    /// <paramref name="row"/>; pre-migration server rows (column absent) keep the record defaults. Returns the row for chaining.
    /// </summary>
    public static T ApplyReview<T>(T row, object raw) where T : IReviewableRow
    {
        string rs = ColumnText(raw, "review_status").Trim();
        if (rs.Length == 0) return row;
        if (Enum.TryParse<ReviewStatus>(rs, true, out var parsed)) row.ReviewStatus = parsed;
        row.ReviewReason = ColumnText(raw, "review_reason").Trim();
        row.ReviewedBy = ColumnText(raw, "reviewed_by").Trim();
        row.ReviewedAt = Col(raw, "reviewed_at") switch
        {
            DateTime dt => dt,
            DateTimeOffset dto => dto.LocalDateTime,
            _ => null
        };
        return row;
    }

    /// <summary>Nullable DB date; NULL and sentinel dates (Year &lt;= 1900) become null instead of DateOnly.MinValue.</summary>
    public static DateOnly? ValidDate(object? raw)
    {
        if (raw == null) return null;
        try
        {
            var d = DateOnly.FromDateTime(Convert.ToDateTime(raw));
            return d.Year <= 1900 ? null : d;
        }
        catch { return null; }
    }

    /// <summary>DB date or <paramref name="fallback"/> when NULL.</summary>
    public static DateOnly DateOrDefault(object? raw, DateOnly fallback) =>
        raw != null ? DateOnly.FromDateTime(Convert.ToDateTime(raw)) : fallback;

    public static decimal Dec(object? raw) => raw != null ? Convert.ToDecimal(raw) : 0m;

    public static decimal? DecN(object? raw) => raw != null ? Convert.ToDecimal(raw) : null;

    /// <summary>Row + column overloads of the readers above (missing / NULL column => default).</summary>
    public static decimal Dec(object row, string column) => Dec(Col(row, column));
    public static decimal? DecN(object row, string column) => DecN(Col(row, column));
    public static DateOnly? DateN(object row, string column) =>
        Col(row, column) is { } raw ? DateOnly.FromDateTime(Convert.ToDateTime(raw)) : null;

    /// <summary>Text-parsed bigint (missing / non-numeric => 0).</summary>
    public static long Long(object row, string column) =>
        long.TryParse(ColumnText(row, column), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out long v) ? v : 0;

    /// <summary>Enum stored as text (case-insensitive); unparsable / missing => <paramref name="fallback"/>.</summary>
    public static TEnum ParseEnum<TEnum>(object row, string column, TEnum fallback) where TEnum : struct, Enum =>
        Enum.TryParse<TEnum>(ColumnText(row, column), ignoreCase: true, out var e) ? e : fallback;

    /// <summary>Splits a comma-separated cell into trimmed, non-empty entries.</summary>
    public static List<string> SplitCsvList(string? csv) =>
        (csv ?? string.Empty).Split(',').Select(t => t.Trim()).Where(t => t.Length > 0).ToList();

    /// <summary>Joins entries as a trimmed, case-insensitively distinct CSV.</summary>
    public static string JoinDistinctCsv(IEnumerable<string?>? values) =>
        string.Join(",", (values ?? Enumerable.Empty<string?>())
            .Select(v => (v ?? string.Empty).Trim()).Where(v => v.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase));

    // =========================================================================
    // 1d. CROSS-MANAGER LOOKUP & SCHEDULE FALLBACK HELPERS
    // =========================================================================

    /// <summary>
    /// Lightweight cross-manager lookup: Online Mode runs <paramref name="query"/>; a failure is logged and, unless it
    /// flipped the app offline, yields an empty list (never mixing snapshot data on an online SQL error).
    /// Offline Mode (or after a connection failure) returns <paramref name="snapshot"/>.
    /// </summary>
    public static List<T> LookupFromServerOrSnapshot<T>(
        string module,
        string label,
        Func<PostgreSqlService, List<T>> query,
        Func<List<T>> snapshot)
    {
        if (ServerEnvironment.IsOnline)
        {
            try
            {
                return query(new PostgreSqlService());
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{module}] {label} query failed: {ex.Message}");
                if (!ServerEnvironment.IsOffline) return new List<T>();
            }
        }
        return snapshot();
    }

    /// <summary>
    /// Vehicle plate directory (plate + vehicle type text, <c>None</c> => empty) from <c>vehicle_master</c> or the
    /// offline vehicle snapshot. Plates are trimmed, upper-cased, de-duplicated and ordered.
    /// </summary>
    public static List<(string Plate, string Type)> LoadVehiclePlateDirectory(string module)
    {
        var raw = LookupFromServerOrSnapshot<(string Plate, string Type)>(module, "vehicle_master",
            db => db.Query<dynamic>("SELECT vehicle_plate, COALESCE(vehicle_type, '') AS vehicle_type FROM vehicle_master ORDER BY vehicle_plate;")
                .Select(r =>
                {
                    string plate = (string?)r.vehicle_plate ?? string.Empty;
                    string typeText = (string?)r.vehicle_type ?? string.Empty;
                    string type = Enum.TryParse<VehicleType>(typeText, true, out var vt)
                        ? (vt == VehicleType.None ? string.Empty : vt.ToString())
                        : typeText.Trim();
                    return (Plate: plate, Type: type);
                })
                .ToList(),
            () => (OfflineSnapshot.Load<List<VehicleRecord>>() ?? new List<VehicleRecord>())
                .Select(v => (Plate: v.VehiclePlate ?? string.Empty,
                              Type: v.VehicleDetail.Type == VehicleType.None ? string.Empty : v.VehicleDetail.Type.ToString()))
                .ToList());

        return raw
            .Where(v => !string.IsNullOrWhiteSpace(v.Plate))
            .Select(v => (Plate: v.Plate.Trim().ToUpperInvariant(), v.Type))
            .GroupBy(v => v.Plate, StringComparer.OrdinalIgnoreCase)
            .Select(g => g.First())
            .OrderBy(v => v.Plate, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    /// <summary>
    /// Reads <c>lookup_skill_license_types</c>, tolerating databases not yet migrated to the newer column names.
    /// Exceptions propagate so <see cref="FetchAuthoritativeList{T}"/> can detect connection failures.
    /// </summary>
    public static List<SkillLicenseType> QuerySkillLicenseTypes(PostgreSqlService db)
    {
        const string colSql = @"
            SELECT column_name
            FROM information_schema.columns
            WHERE table_name = 'lookup_skill_license_types';";
        var existingCols = db.Query<string>(colSql).ToList();

        string nameCol = existingCols.Any(c => c.Equals("skill_license_type", StringComparison.OrdinalIgnoreCase))
            ? "skill_license_type"
            : "license_type";

        string idCol = existingCols.Any(c => c.Equals("skill_license_type_id", StringComparison.OrdinalIgnoreCase))
            ? "skill_license_type_id"
            : "type_id";

        string iconExpr = existingCols.Any(c => c.Equals("display_icon", StringComparison.OrdinalIgnoreCase))
            ? "COALESCE(display_icon, '')"
            : "''";

        string querySql = $@"
            SELECT
                {idCol}   AS SkillLicenseTypeID,
                {nameCol} AS SkillLicenseName,
                COALESCE(description, '') AS Description,
                {iconExpr} AS DisplayIcon
            FROM lookup_skill_license_types
            ORDER BY {nameCol};";

        return db.Query<SkillLicenseType>(querySql)?.ToList() ?? new List<SkillLicenseType>();
    }

    /// <summary>
    /// Project fallback for present workers with no check-ins: planned projects that are still on the board
    /// (greyed-out removed-slot projects never leak), else the worker's on-board projects for that date.
    /// </summary>
    public static List<string> ResolveOnBoardProjects(AttendanceStatus status, string? plannedProjectsCsv, IEnumerable<string>? onBoardProjects)
    {
        if (status is not (AttendanceStatus.Presence or AttendanceStatus.Late or AttendanceStatus.NightShift)) return new List<string>();
        if (onBoardProjects == null) return new List<string>();

        var onBoard = onBoardProjects
            .Select(p => (p ?? string.Empty).Trim())
            .Where(p => p.Length > 0)
            .ToList();
        if (onBoard.Count == 0) return new List<string>();

        var boardSet = new HashSet<string>(onBoard, StringComparer.OrdinalIgnoreCase);
        var planned = (plannedProjectsCsv ?? string.Empty)
            .Split(',')
            .Select(t => t.Trim())
            .Where(t => t.Length > 0 && boardSet.Contains(t))
            .ToList();

        return (planned.Count > 0 ? planned : onBoard).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
    }

    // =========================================================================
    // 1e. SHARED DELTA SAVE / CONFLICT BASELINE WRAPPERS
    // =========================================================================

    /// <summary>
    /// Shared error wrapper of every <c>Save*WithDelta</c>. Runs <paramref name="body"/> (pre-save, delta dispatch,
    /// post-save hooks and the <c>OfflineSnapshot.Save(..., writeToDatabase: false)</c> calls, in the caller's order;
    /// it returns <c>true</c> on success). A <see cref="ConcurrencyConflictException"/> is captured into
    /// <paramref name="conflicts"/>, any other failure into <paramref name="errorMessage"/>; both return
    /// <c>false</c> and, because the snapshot call sits after the dispatch inside the body, never overwrite the snapshot.
    /// </summary>
    public static bool ExecuteDeltaSave(string module, string operation, out string errorMessage,
        out IReadOnlyList<ConcurrencyConflict>? conflicts, Func<Action<string>, bool> body)
    {
        // out params cannot be captured by the body lambda: it reports non-exception failures via setError.
        string error = string.Empty;
        errorMessage = string.Empty;
        conflicts = null;
        try
        {
            bool ok = body(msg => error = msg);
            errorMessage = error;
            return ok;
        }
        catch (ConcurrencyConflictException cex)
        {
            conflicts = cex.Conflicts;
            errorMessage = cex.Message;
            AppLogger.Warn($"[{module}] Delta save rolled back: {cex.Conflicts.Count} concurrency conflict(s).");
            return false;
        }
        catch (Exception ex)
        {
            errorMessage = ex.Message;
            AppLogger.Error($"[{module}] {operation} failed", ex);
            return false;
        }
    }

    /// <summary>
    /// Shared "Keep Server Values" wrapper: no-op without conflicts, warns when offline, otherwise runs
    /// <paramref name="refreshAction"/> against a fresh <see cref="PostgreSqlService"/> and logs (never throws) failures.
    /// </summary>
    public static void RefreshConflictBaselines(string module, IReadOnlyList<ConcurrencyConflict>? conflicts, Action<PostgreSqlService> refreshAction)
    {
        if (conflicts == null || conflicts.Count == 0) return;
        if (!ServerEnvironment.IsOnline)
        {
            AppLogger.Warn($"[{module}] Keep Server Values: server offline, conflict baselines not refreshed.");
            return;
        }

        using var _ = AppLogger.Scope($"{module}.AcceptServerConflictBaselines");
        try
        {
            refreshAction(new PostgreSqlService());
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{module}] AcceptServerConflictBaselines failed", ex);
        }
    }

    // =========================================================================
    // 2. SILENT SAVE (LOCAL SNAPSHOT + SERVER DISPATCH)
    // =========================================================================

    /// <summary>
    /// Runs <paramref name="preSaveAuxiliary"/> (reference / lookup tables), then persists <paramref name="data"/>
    /// to PostgreSQL via <see cref="ServerDispatcher.Dispatch{T}"/> and only then refreshes the local snapshot. Any failure is captured into
    /// <paramref name="errorMessage"/> instead of being thrown. An empty collection is treated as
    /// "nothing to persist" and succeeds without touching the snapshot or the server.
    /// </summary>
    public static bool SaveSilent<T>(T data, out string errorMessage, Action? preSaveAuxiliary = null)
    {
        errorMessage = string.Empty;
        try
        {
            preSaveAuxiliary?.Invoke();

            if (data == null) return true;
            if (data is ICollection { Count: 0 }) return true;

            // Database first: a failed save must never overwrite the local snapshot.
            ServerDispatcher.Dispatch(data);
            OfflineSnapshot.Save(data, writeToDatabase: false);
            return true;
        }
        catch (Exception ex)
        {
            errorMessage = ex.Message;
            AppLogger.Error($"[ServerSyncHelper] SaveSilent<{typeof(T).Name}> failed", ex);
            return false;
        }
    }
}
