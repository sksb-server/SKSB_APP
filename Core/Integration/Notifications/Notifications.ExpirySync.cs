namespace SKSB_App.Core.Integration.Notifications;

using Dapper;
using Npgsql;
using SKSB_App.Core.Integration.Auth;

/// <summary>Grouped per-manager expiry summary notifications (Staff, Vehicle, Project) with idempotent sync.</summary>
public static partial class NotificationsRepository
{
    // =========================================================================
    // 1. CONSTANTS & TYPES
    // =========================================================================
    public const int ExpiryWarningDays = 30;
    public const int ExpiryUrgentDays = 7;
    public const string ExpirySourceType = "expiry_summary";

    private sealed record ExpiryAlertItem(string Label, DateOnly ExpiryDate, int DaysLeft);

    private sealed class ExistingExpiryRow
    {
        public long NotificationId { get; set; }
        public string Priority { get; set; } = "";
        public string Title { get; set; } = "";
        public string Body { get; set; } = "";
        public bool IsResolved { get; set; }
        public DateTime? ResolvedAt { get; set; }
    }

    // =========================================================================
    // 2. PUBLIC ENTRY POINTS
    // =========================================================================
    public static void SyncAllExpiryNotifications()
    {
        using var conn = OpenEnsured();
        foreach (string mk in new[] { ManagerKeys.Staff, ManagerKeys.Vehicle, ManagerKeys.Project })
        {
            try { SyncExpiry(conn, mk); }
            catch { }
        }
    }

    public static void SyncManagerExpiryNotifications(string managerKey)
    {
        string mk = (managerKey ?? string.Empty).Trim().ToLowerInvariant();
        if (mk != ManagerKeys.Staff && mk != ManagerKeys.Vehicle && mk != ManagerKeys.Project) return;
        using var conn = OpenEnsured();
        SyncExpiry(conn, mk);
    }

    // =========================================================================
    // 3. EXPIRY QUERIES
    // =========================================================================
    private static void AddRows(NpgsqlConnection conn, List<ExpiryAlertItem> items, DateOnly today, string sql,
        Func<dynamic, string> label)
    {
        try
        {
            foreach (var row in conn.Query(sql))
            {
                var expiry = DateOnly.FromDateTime((DateTime)row.expiry_date);
                items.Add(new ExpiryAlertItem(label(row), expiry, expiry.DayNumber - today.DayNumber));
            }
        }
        catch
        {
            // Missing table / column in a fresh schema must not break the other sources.
        }
    }

    private static List<ExpiryAlertItem> CollectExpiryItems(NpgsqlConnection conn, string mk)
    {
        var items = new List<ExpiryAlertItem>();
        DateOnly today = DateOnly.FromDateTime(DateTime.Today);

        switch (mk)
        {
            case ManagerKeys.Staff:
                AddRows(conn, items, today, @"
SELECT * FROM (
  SELECT DISTINCT ON (l.staff_id, l.vehicle_license_class)
         COALESCE(NULLIF(TRIM(s.short_name), ''), NULLIF(TRIM(s.staff_name), ''), 'Staff #' || s.staff_id) AS staff_label,
         l.vehicle_license_class AS item_type, l.expiry_date
  FROM staff_vehicle_licenses l
  INNER JOIN staff_master s ON s.staff_id = l.staff_id
  WHERE s.contract_status = 'Active' AND (s.resign_date IS NULL OR s.resign_date >= CURRENT_DATE)
    AND COALESCE(l.status, '') <> 'Suspended' AND l.expiry_date > DATE '1900-01-01'
  ORDER BY l.staff_id, l.vehicle_license_class, l.expiry_date DESC, l.vehicle_license_id DESC
) x WHERE x.expiry_date <= CURRENT_DATE + 30",
                    r => $"{r.staff_label} — License {r.item_type}");
                AddRows(conn, items, today, @"
SELECT * FROM (
  SELECT DISTINCT ON (l.staff_id, l.skill_license_type)
         COALESCE(NULLIF(TRIM(s.short_name), ''), NULLIF(TRIM(s.staff_name), ''), 'Staff #' || s.staff_id) AS staff_label,
         l.skill_license_type AS item_type, l.expiry_date
  FROM staff_skill_licenses l
  INNER JOIN staff_master s ON s.staff_id = l.staff_id
  WHERE s.contract_status = 'Active' AND (s.resign_date IS NULL OR s.resign_date >= CURRENT_DATE)
    AND COALESCE(l.status, '') <> 'Suspended' AND l.expiry_date > DATE '1900-01-01'
  ORDER BY l.staff_id, l.skill_license_type, l.expiry_date DESC, l.skill_license_id DESC
) x WHERE x.expiry_date <= CURRENT_DATE + 30",
                    r => $"{r.staff_label} — {r.item_type}");
                break;

            case ManagerKeys.Vehicle:
                const string vehFilter = "COALESCE(v.status, '') NOT IN ('Decommissioned', 'None') AND v.sold_date IS NULL";
                AddRows(conn, items, today, $@"
SELECT * FROM (
  SELECT DISTINCT ON (t.vehicle_plate) t.vehicle_plate, t.expiry_date
  FROM vehicle_road_taxes t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
  WHERE {vehFilter} AND t.expiry_date > DATE '1900-01-01'
  ORDER BY t.vehicle_plate, t.expiry_date DESC, t.road_tax_id DESC
) x WHERE x.expiry_date <= CURRENT_DATE + 30",
                    r => $"{r.vehicle_plate} — Road Tax");
                AddRows(conn, items, today, $@"
SELECT * FROM (
  SELECT DISTINCT ON (t.vehicle_plate) t.vehicle_plate, t.expiry_date
  FROM vehicle_inspections t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
  WHERE {vehFilter} AND COALESCE(t.status, '') <> 'Failed' AND t.expiry_date > DATE '1900-01-01'
  ORDER BY t.vehicle_plate, t.expiry_date DESC, t.inspection_id DESC
) x WHERE x.expiry_date <= CURRENT_DATE + 30",
                    r => $"{r.vehicle_plate} — Inspection");
                AddRows(conn, items, today, $@"
SELECT * FROM (
  SELECT DISTINCT ON (t.vehicle_plate) t.vehicle_plate, t.expiry_date
  FROM vehicle_insurances t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
  WHERE {vehFilter} AND COALESCE(t.status, '') <> 'Cancelled' AND t.expiry_date > DATE '1900-01-01'
  ORDER BY t.vehicle_plate, t.expiry_date DESC, t.insurance_id DESC
) x WHERE x.expiry_date <= CURRENT_DATE + 30",
                    r => $"{r.vehicle_plate} — Insurance");
                AddRows(conn, items, today, $@"
SELECT * FROM (
  SELECT DISTINCT ON (t.vehicle_plate, t.permit_type) t.vehicle_plate, t.permit_type, t.expiry_date
  FROM vehicle_permits t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
  WHERE {vehFilter} AND COALESCE(t.status, '') <> 'Cancelled' AND t.expiry_date > DATE '1900-01-01'
  ORDER BY t.vehicle_plate, t.permit_type, t.expiry_date DESC, t.permit_id DESC
) x WHERE x.expiry_date <= CURRENT_DATE + 30",
                    r => $"{r.vehicle_plate} — {((string?)r.permit_type ?? "").Replace('_', ' ')}");
                AddRows(conn, items, today, $@"
SELECT * FROM (
  SELECT DISTINCT ON (t.vehicle_plate, t.service_category)
         t.vehicle_plate, t.service_category, t.next_service_date AS expiry_date, t.next_service_date
  FROM vehicle_services t INNER JOIN vehicle_master v ON v.vehicle_plate = t.vehicle_plate
  WHERE {vehFilter} AND COALESCE(t.status, '') <> 'Cancelled'
  ORDER BY t.vehicle_plate, t.service_category, t.service_date DESC, t.service_id DESC
) x WHERE x.next_service_date IS NOT NULL AND x.next_service_date > DATE '1900-01-01'
      AND x.next_service_date <= CURRENT_DATE + 30",
                    r => $"{r.vehicle_plate} — {((string?)r.service_category ?? "").Replace('_', ' ')}");
                break;

            case ManagerKeys.Project:
                AddRows(conn, items, today, @"
SELECT project_id, project_name, target_end_date AS expiry_date
FROM project_master
WHERE COALESCE(status, '') NOT IN ('Completed', 'Cancelled', 'None')
  AND actual_end_date IS NULL AND target_end_date IS NOT NULL
  AND target_end_date > DATE '1900-01-01' AND target_end_date <= CURRENT_DATE + 30",
                    r =>
                    {
                        string id = (string?)r.project_id ?? "";
                        string name = (string?)r.project_name ?? "";
                        return string.IsNullOrWhiteSpace(name) ? id : $"{id} ({Truncate(name, 28)})";
                    });
                break;
        }

        return items.OrderBy(i => i.ExpiryDate).ThenBy(i => i.Label, StringComparer.Ordinal).ToList();
    }

    private static string FormatDaysLeft(int d) => d switch
    {
        < 0 => $"expired {-d}d ago",
        0 => "expires today",
        1 => "tomorrow",
        _ => $"in {d}d"
    };

    // =========================================================================
    // 4. IDEMPOTENT SYNC
    // =========================================================================
    private static void SyncExpiry(NpgsqlConnection conn, string mk)
    {
        var items = CollectExpiryItems(conn, mk);
        string display = ManagerKeys.DisplayName(mk);

        using var trans = conn.BeginTransaction();
        bool locked = conn.ExecuteScalar<bool>("SELECT pg_try_advisory_xact_lock(hashtext(@lockKey))",
            new { lockKey = $"sksb_expiry_{Schema}_{mk}" }, trans);
        if (!locked) return;

        var notifyIds = new List<int>();

        if (items.Count == 0)
        {
            notifyIds.AddRange(conn.Query<int>($@"
UPDATE {Table}
SET is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
WHERE source_type = @st AND source_id = @mk AND NOT is_resolved
RETURNING user_id", new { st = ExpirySourceType, mk }, trans));
            trans.Commit();
            if (notifyIds.Count > 0) EmitNotify(conn, notifyIds);
            return;
        }

        int expiredCount = items.Count(i => i.DaysLeft <= 0);
        int urgentCount = items.Count(i => i.DaysLeft <= ExpiryUrgentDays);
        int soonCount = items.Count(i => i.DaysLeft > 0);
        bool isUrgent = urgentCount > 0;
        string priority = isUrgent ? NotificationPriority.Urgent : NotificationPriority.Normal;

        string title = expiredCount > 0 && soonCount > 0 ? $"{display}: {expiredCount} expired, {soonCount} expiring soon"
            : expiredCount > 0 ? $"{display}: {expiredCount} expired"
            : $"{display}: {soonCount} expiring soon";
        string body = string.Join("\n", items.Take(4).Select(i => $"• {i.Label} ({FormatDaysLeft(i.DaysLeft)})"));
        if (items.Count > 4) body += $"\n+{items.Count - 4} more";

        var recipients = GetManagerRecipients(conn, mk, excludeUserId: 0, includeReadOnly: isUrgent, trans).Distinct().ToArray();

        notifyIds.AddRange(conn.Query<int>($@"
UPDATE {Table}
SET is_resolved = TRUE, resolved_at = CURRENT_TIMESTAMP, updated_at = CURRENT_TIMESTAMP
WHERE source_type = @st AND source_id = @mk AND NOT is_resolved AND NOT (user_id = ANY(@recipients))
RETURNING user_id", new { st = ExpirySourceType, mk, recipients }, trans));

        foreach (int uid in recipients)
        {
            var existing = conn.QueryFirstOrDefault<ExistingExpiryRow>($@"
SELECT notification_id, priority, title, body, is_resolved, resolved_at
FROM {Table}
WHERE user_id = @uid AND source_type = @st AND source_id = @mk
ORDER BY notification_id DESC LIMIT 1", new { uid, st = ExpirySourceType, mk }, trans);

            if (existing == null)
            {
                InsertExpiry(conn, trans, uid, priority, title, body, mk);
                notifyIds.Add(uid);
            }
            else if (!existing.IsResolved)
            {
                if (existing.Priority != priority || existing.Title != title || existing.Body != body)
                {
                    conn.Execute($@"
UPDATE {Table}
SET priority = @priority, title = @title, body = @body, is_read = FALSE, read_at = NULL, updated_at = CURRENT_TIMESTAMP
WHERE notification_id = @id", new { priority, title, body, id = existing.NotificationId }, trans);
                    notifyIds.Add(uid);
                }
            }
            else
            {
                bool wasUrgent = string.Equals(existing.Priority, NotificationPriority.Urgent, StringComparison.OrdinalIgnoreCase);
                bool dismissedBeforeToday = existing.ResolvedAt.HasValue && existing.ResolvedAt.Value.ToLocalTime().Date < DateTime.Today;
                bool escalated = !wasUrgent && isUrgent;
                bool changedUrgent = isUrgent && (existing.Title != title || existing.Body != body);
                if (escalated || changedUrgent || (isUrgent && dismissedBeforeToday))
                {
                    InsertExpiry(conn, trans, uid, priority, title, body, mk);
                    notifyIds.Add(uid);
                }
            }
        }

        trans.Commit();
        if (notifyIds.Count > 0) EmitNotify(conn, notifyIds);
    }

    private static void InsertExpiry(NpgsqlConnection conn, NpgsqlTransaction trans, int uid, string priority, string title, string body, string mk)
        => Insert(conn, uid, NotificationCategories.ExpirySummary, priority, title, body, mk, ExpirySourceType, mk,
            null, null, NotificationActions.OpenManager, mk, trans);
}
