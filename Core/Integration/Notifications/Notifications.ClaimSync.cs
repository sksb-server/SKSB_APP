namespace SKSB_App.Core.Integration.Notifications;

using System.Globalization;
using Dapper;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;

/// <summary>Start-of-day and end-of-office-hours reminder: approved Claim Manager claims not yet synced to SQL Accounting (<c>GL_CB</c>).</summary>
public static partial class NotificationsRepository
{
    // =========================================================================
    // 1. CONSTANTS
    // =========================================================================
    public const string ClaimErpSyncSourceType = "claim_erp_sync";
    public const string ClaimErpSyncSourceId = "unsynced";
    /// <summary>Morning reminder window (local time, Mon–Sat): 8:30 AM – 10:30 AM.</summary>
    public static readonly TimeSpan MorningWindowStart = new(8, 30, 0);
    public static readonly TimeSpan MorningWindowEnd = new(10, 30, 0);
    /// <summary>Evening reminder window (local time, Mon–Sat): 4:30 PM onward.</summary>
    public static readonly TimeSpan EveningWindowStart = new(16, 30, 0);

    private const string ClaimSyncScope = "claim_erp_sync";
    private static DateTime _lastClaimSyncEvalUtc = DateTime.MinValue;

    private sealed record ApprovedClaimRow(int ClaimId, string PvNo, decimal Total);

    // =========================================================================
    // 2. EVALUATION
    // =========================================================================
    /// <summary>Raises (or auto-resolves) the daily unsynced-claims notification. Throttled locally and server-wide (15 min) unless <paramref name="force"/>.</summary>
    public static void EvaluateClaimErpSyncNotification(bool force = false)
    {
        if (!ServerEnvironment.IsOnline) return;
        if (!force && (DateTime.UtcNow - _lastClaimSyncEvalUtc).TotalMinutes < 15) return;
        _lastClaimSyncEvalUtc = DateTime.UtcNow;

        using var conn = OpenEnsured();

        // Atomic server-wide throttle: the upsert only updates (and returns a row) when the interval has elapsed.
        int? claimed = conn.ExecuteScalar<int?>($@"
INSERT INTO {Schema}.notification_eval_state (scope_key, last_evaluated_at, last_eval_date)
VALUES (@scope, CURRENT_TIMESTAMP, CURRENT_DATE)
ON CONFLICT (scope_key) DO UPDATE
    SET last_evaluated_at = CURRENT_TIMESTAMP, last_eval_date = CURRENT_DATE
    WHERE @force
       OR {Schema}.notification_eval_state.last_eval_date <> CURRENT_DATE
       OR {Schema}.notification_eval_state.last_evaluated_at <= CURRENT_TIMESTAMP - make_interval(secs => 900)
RETURNING 1;", new { scope = ClaimSyncScope, force });
        if (claimed == null) return;

        List<ApprovedClaimRow> approved;
        try
        {
            approved = conn.Query<ApprovedClaimRow>(@"
SELECT claim_id AS ClaimId, COALESCE(TRIM(pv_no), '') AS PvNo, (amount + tax_amount) AS Total
FROM claims_master WHERE status = 'Approved';").ToList();
        }
        catch (PostgresException ex) when (ex.SqlState == PostgresErrorCodes.UndefinedTable)
        {
            return;
        }

        if (approved.Count == 0)
        {
            ResolveClaimErpSyncNotification(conn);
            return;
        }

        AccountingPettyCashSyncSnapshot snapshot;
        try
        {
            snapshot = new FirebirdAccountingService().FetchPettyCashSyncSnapshot();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimSync] SQL Accounting unreachable; skipping unsynced-claim check: {ex.Message}");
            return;
        }

        var synced = approved.Where(r => r.PvNo.Length > 0 && snapshot.ActivePvNos.Contains(r.PvNo)).ToList();
        if (synced.Count > 0)
        {
            conn.Execute(@"
UPDATE claims_master
SET status = 'Paid', updated_at = GREATEST(CURRENT_TIMESTAMP, updated_at + INTERVAL '1 millisecond')
WHERE claim_id = ANY(@Ids) AND status = 'Approved'", new { Ids = synced.Select(r => r.ClaimId).ToArray() });
        }

        var syncedIds = synced.Select(r => r.ClaimId).ToHashSet();
        var unsynced = approved.Where(r => !syncedIds.Contains(r.ClaimId)).ToList();
        if (unsynced.Count == 0)
        {
            ResolveClaimErpSyncNotification(conn);
            return;
        }

        DateTime now = DateTime.Now;
        string? windowTag = null;
        if (now.DayOfWeek != DayOfWeek.Sunday)
        {
            if (now.TimeOfDay >= MorningWindowStart && now.TimeOfDay < MorningWindowEnd) windowTag = "am";
            else if (now.TimeOfDay >= EveningWindowStart) windowTag = "pm";
        }
        if (windowTag == null) return;

        int[] recipients = conn.Query<int>($@"
SELECT DISTINCT u.user_id
FROM {UsersTable} u
WHERE u.is_active = TRUE
  AND (
    u.is_admin = TRUE
    OR EXISTS (SELECT 1 FROM app.user_permissions p
               WHERE p.user_id = u.user_id AND p.manager_key = 'claim' AND p.access_level = 'edit')
    OR EXISTS (SELECT 1 FROM app.access_delegations d
               WHERE d.to_user_id = u.user_id AND (d.manager_key = 'claim' OR d.manager_key IS NULL)
                 AND d.granted_level = 'edit'
                 AND d.revoked_at IS NULL
                 AND CURRENT_DATE BETWEEN d.starts_on AND d.ends_on)
  );").ToArray();
        if (recipients.Length == 0) return;

        decimal total = unsynced.Sum(r => r.Total);
        int[] affected = conn.ExecuteScalar<int[]>(
            $"SELECT {Schema}.apply_condition_notification(@p_recipients, @p_category, @p_source_type, @p_source_id, @p_manager_key, @p_priority, @p_cadence, @p_title, @p_body, @p_action_type, @p_action_payload, @p_fingerprint, @p_today)",
            new
            {
                p_recipients = recipients,
                p_category = NotificationCategories.General,
                p_source_type = ClaimErpSyncSourceType,
                p_source_id = ClaimErpSyncSourceId,
                p_manager_key = ManagerKeys.Claim,
                p_priority = NotificationPriority.Normal,
                p_cadence = NotificationCadence.Event,
                p_title = "Claim Manager — Unsynced Claims",
                p_body = $"{unsynced.Count} approved claim(s) (RM {total.ToString("N2", CultureInfo.InvariantCulture)}) are not yet synced to SQL Accounting. Open Claim Manager and press 'Save to System' (Ctrl+S) to post them.",
                p_action_type = NotificationActions.OpenManager,
                p_action_payload = ManagerKeys.Claim,
                p_fingerprint = $"{now:yyyy-MM-dd}:{windowTag}:{unsynced.Count}:{total.ToString("F2", CultureInfo.InvariantCulture)}",
                p_today = now.Date
            }) ?? Array.Empty<int>();
        if (affected.Length > 0) EmitNotify(conn, affected);
    }

    private static void ResolveClaimErpSyncNotification(NpgsqlConnection conn)
    {
        int[] resolved = conn.ExecuteScalar<int[]>($"SELECT {Schema}.resolve_condition_notification(@st, @sid)",
            new { st = ClaimErpSyncSourceType, sid = ClaimErpSyncSourceId }) ?? Array.Empty<int>();
        if (resolved.Length > 0) EmitNotify(conn, resolved);
    }

    private const string UsersTable = "app.users";
}
