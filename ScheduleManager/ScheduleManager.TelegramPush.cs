namespace SKSB_App.ScheduleManager;

using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Dapper;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;

/// <summary>
/// Immediately pushes the selected date's saved schedule to linked workers via the Telegram bot queue
/// (<c>bot_notifications</c>), using the same dedup_key as DMZ_Bots so auto-push will not duplicate it.
/// </summary>
internal static class TelegramPush
{
    private sealed class SlotRow
    {
        public string Shift { get; set; } = "";
        public string Project_Id { get; set; } = "";
        public long? Team_Leader_Staff_Id { get; set; }
        public string[]? Workers { get; set; }
        public string[]? Vehicles { get; set; }
        public string? Remarks { get; set; }
    }

    private sealed class LinkRow
    {
        public long Staff_Id { get; set; }
        public string Short_Name { get; set; } = "";
        public string Staff_Name { get; set; } = "";
    }

    private sealed record Item(string Shift, string ProjectId, bool IsLeader, string[] Vehicles, string Remarks);

    public static void Run()
    {
        const string Title = "Push Schedule";
        try
        {
            if (ServerEnvironment.SimulateOffline)
            {
                MessageBox.Show("Offline mode is active. Connect online to push Telegram schedules.", Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DateOnly targetDate = Events.CurrentDate();
            DateOnly today = DateOnly.FromDateTime(DateTime.Today);
            string dateStr = targetDate.ToString("yyyy-MM-dd");

            if (targetDate > today && DateTime.Now.TimeOfDay < new TimeSpan(19, 0, 0))
            {
                var r = MessageBox.Show(
                    "It's still before 7:00 PM — schedules for " + dateStr + " may still change.\n\n" +
                    "It's usually better to just Save and let the system auto-push at 7:00 PM (or 30 minutes after your last save).\n\n" +
                    "Push to Telegram now anyway?",
                    "Push Schedule Early?", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (r != DialogResult.Yes) return;
            }

            var db = new PostgreSqlService();
            var d = targetDate.ToDateTime(TimeOnly.MinValue);

            var slots = db.Query<SlotRow>(
                @"SELECT shift, project_id, team_leader_staff_id, workers, vehicles, remarks
                  FROM public.daily_project_schedules
                  WHERE schedule_date = @d AND TRIM(project_id) <> ''
                  ORDER BY shift ASC, slot_index ASC", new { d }).ToList();

            if (slots.Count == 0)
            {
                MessageBox.Show($"No saved schedule found for {dateStr}.\n\nSave the schedule first before pushing to Telegram.",
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var links = db.Query<LinkRow>(
                @"SELECT l.staff_id, COALESCE(NULLIF(TRIM(m.nickname), ''), NULLIF(TRIM(m.short_name), ''), m.staff_name, '') AS short_name, COALESCE(m.staff_name, '') AS staff_name
                  FROM public.staff_telegram_links l
                  JOIN staff_master m ON m.staff_id = l.staff_id
                  WHERE l.is_active AND l.telegram_user_id IS NOT NULL").ToList();

            int queued = 0, alreadyPushed = 0;

            db.ExecuteInTransaction((conn, trans) =>
            {
                foreach (var link in links)
                {
                    string sn = link.Short_Name.Trim(), nm = link.Staff_Name.Trim();
                    var items = new List<Item>();
                    foreach (var s in slots)
                    {
                        bool leader = s.Team_Leader_Staff_Id.HasValue && s.Team_Leader_Staff_Id.Value == link.Staff_Id;
                        bool member = (s.Workers ?? Array.Empty<string>()).Any(w =>
                        {
                            var t = (w ?? "").Trim();
                            return t.Length > 0 &&
                                   ((sn.Length > 0 && t.Equals(sn, StringComparison.OrdinalIgnoreCase)) ||
                                    (nm.Length > 0 && t.Equals(nm, StringComparison.OrdinalIgnoreCase)));
                        });
                        if (!leader && !member) continue;
                        items.Add(new Item(s.Shift ?? "", (s.Project_Id ?? "").Trim(), leader,
                            s.Vehicles ?? Array.Empty<string>(), s.Remarks ?? ""));
                    }
                    if (items.Count == 0) continue;

                    var ord = StringComparer.Ordinal;
                    var sorted = items
                        .OrderBy(i => i.Shift, ord).ThenBy(i => i.ProjectId, ord)
                        .ThenBy(i => i.IsLeader).ThenBy(i => string.Join(",", i.Vehicles), ord)
                        .ThenBy(i => i.Remarks, ord).ToList();

                    var canon = sorted.Select(i => new object[] { i.Shift, i.ProjectId, i.IsLeader, i.Vehicles, i.Remarks }).ToArray();
                    string json = JsonSerializer.Serialize(canon, new JsonSerializerOptions
                    {
                        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                    });
                    string fp = Convert.ToHexString(SHA1.HashData(Encoding.UTF8.GetBytes(json))).ToLowerInvariant()[..12];
                    string dedupKey = $"sched:{dateStr}:{link.Staff_Id}:{fp}";

                    bool prior = conn.ExecuteScalar<bool>(
                        "SELECT EXISTS (SELECT 1 FROM public.bot_notifications WHERE dedup_key LIKE @p)",
                        new { p = $"sched:{dateStr}:{link.Staff_Id}:%" }, trans);

                    string title;
                    if (prior) title = $"📅 Updated Schedule ({dateStr})";
                    else if (targetDate == today) title = $"📅 Today's Schedule ({dateStr})";
                    else if (targetDate == today.AddDays(1)) title = $"📅 Tomorrow's Schedule ({dateStr})";
                    else title = $"📅 Schedule ({dateStr})";

                    var lines = new List<string>();
                    foreach (var i in sorted)
                    {
                        var sb = new StringBuilder($"• [{i.Shift}] {i.ProjectId}");
                        if (i.IsLeader) sb.Append(" (★ Team Leader)");
                        if (i.Vehicles.Length > 0) sb.Append(" — Vehicles: ").Append(string.Join(", ", i.Vehicles));
                        if (!string.IsNullOrWhiteSpace(i.Remarks)) sb.Append(" — Remarks: ").Append(i.Remarks);
                        lines.Add(sb.ToString());
                    }

                    int n = conn.Execute(
                        @"INSERT INTO public.bot_notifications (staff_id, category, title, body, dedup_key)
                          VALUES (@staffId, 'schedule', @title, @body, @dedupKey)
                          ON CONFLICT (dedup_key) WHERE dedup_key IS NOT NULL DO NOTHING",
                        new { staffId = link.Staff_Id, title, body = string.Join("\n", lines), dedupKey }, trans);
                    if (n > 0) queued++; else alreadyPushed++;
                }
            });

            try { BoardPrinter.ArchiveCurrentBoardsToServerFiles(targetDate); }
            catch (Exception ex) { AppLogger.Warn($"[TelegramPush] Schedule PDF archive skipped: {ex.Message}"); }

            MessageBox.Show(
                $"Schedule push for {dateStr} complete:\n\n" +
                $"• Queued for Telegram: {queued} worker(s)\n" +
                $"• Already pushed (unchanged): {alreadyPushed} worker(s)\n\n" +
                "Linked workers will receive their message within ~1 minute. Auto-push will not re-send unless the schedule is edited.",
                Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Failed to push the schedule to Telegram.\n\n" + ex.Message +
                "\n\n(If this mentions bot_notifications or staff_telegram_links, make sure the Telegram bot migration 004 has been applied.)",
                Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
