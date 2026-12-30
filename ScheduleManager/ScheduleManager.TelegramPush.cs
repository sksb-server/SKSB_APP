namespace SKSB_App.ScheduleManager;

using System.Net;
using SKSB_App.Core.Localization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Dapper;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.WorkbookOpen.Sheet;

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
        public string? Project_Name { get; set; }
        public string? Project_Address { get; set; }
        public string? Ref_Project_Id { get; set; }
    }

    private sealed class LinkRow
    {
        public long Staff_Id { get; set; }
        public string Short_Name { get; set; } = "";
        public string Staff_Name { get; set; } = "";
    }

    private sealed record Item(string Shift, string ProjectId, bool IsLeader, string[] Vehicles, string Remarks,
        string ProjectName, string ProjectAddress, string[] Workers, string RefProjectId = "");

    private sealed record PendingMsg(long StaffId, string Name, string Title, string Body, string DedupKey, bool AlreadyPushed);

    private static string ShiftHeader(string shift)
    {
        string s = (shift ?? "").Trim();
        string emoji = s.Contains("night", StringComparison.OrdinalIgnoreCase) ? "🌙"
            : s.Contains("afternoon", StringComparison.OrdinalIgnoreCase) || s.Contains("evening", StringComparison.OrdinalIgnoreCase) ? "🌇"
            : s.Contains("morning", StringComparison.OrdinalIgnoreCase) || s.Contains("day", StringComparison.OrdinalIgnoreCase) ? "🌅"
            : "🕒";
        string label = s.Length == 0 ? "Shift" : s.EndsWith("shift", StringComparison.OrdinalIgnoreCase) ? s : s + " Shift";
        return $"<b>{emoji} {WebUtility.HtmlEncode(label)}</b>";
    }

    private static string BuildHtmlBody(List<Item> sorted)
    {
        var sb = new StringBuilder();
        bool firstGroup = true;
        foreach (var g in sorted.GroupBy(i => i.Shift, StringComparer.Ordinal))
        {
            if (!firstGroup) sb.Append('\n');
            firstGroup = false;
            sb.Append(ShiftHeader(g.Key)).Append('\n');
            sb.Append("────────────────────\n");
            bool firstItem = true;
            foreach (var i in g)
            {
                if (!firstItem) sb.Append('\n');
                firstItem = false;
                sb.Append("▪ <b>").Append(WebUtility.HtmlEncode(i.ProjectId));
                if (!string.IsNullOrWhiteSpace(i.RefProjectId))
                    sb.Append(" [").Append(WebUtility.HtmlEncode(i.RefProjectId.Trim())).Append(']');
                sb.Append("</b>");
                if (!string.IsNullOrWhiteSpace(i.ProjectName) &&
                    !i.ProjectName.Trim().Equals(i.ProjectId, StringComparison.OrdinalIgnoreCase))
                    sb.Append(" — ").Append(WebUtility.HtmlEncode(i.ProjectName.Trim()));
                if (i.IsLeader) sb.Append(" <i>(★ Team Leader)</i>");
                sb.Append('\n');
                if (!string.IsNullOrWhiteSpace(i.ProjectAddress))
                    sb.Append("   📍 ").Append(WebUtility.HtmlEncode(i.ProjectAddress.Trim())).Append('\n');
                if (i.Workers.Length > 0)
                    sb.Append("   👥 ").Append(WebUtility.HtmlEncode(string.Join(", ", i.Workers))).Append('\n');
                if (i.Vehicles.Length > 0)
                    sb.Append("   🚚 ").Append(WebUtility.HtmlEncode(string.Join(", ", i.Vehicles))).Append('\n');
                if (!string.IsNullOrWhiteSpace(i.Remarks))
                    sb.Append("   📝 ").Append(WebUtility.HtmlEncode(i.Remarks.Trim())).Append('\n');
            }
        }
        return sb.ToString().TrimEnd();
    }

    public static void Run()
    {
        string Title = Loc.T("schedule.telegramPush.title");
        try
        {
            if (ServerEnvironment.SimulateOffline)
            {
                MessageBox.Show(Loc.T("schedule.telegramPush.offline"), Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DateOnly targetDate = Events.CurrentDate();
            DateOnly today = DateOnly.FromDateTime(DateTime.Today);
            string dateStr = targetDate.ToString("yyyy-MM-dd");
            bool isEarlyFuturePush = targetDate > today && DateTime.Now.TimeOfDay < new TimeSpan(19, 0, 0);

            var db = new PostgreSqlService();
            var d = targetDate.ToDateTime(TimeOnly.MinValue);

            var slots = db.Query<SlotRow>(
                @"SELECT d.shift, d.project_id, d.team_leader_staff_id, d.ref_project_id, d.workers, d.vehicles, d.remarks,
                         COALESCE(pm.project_name, '') AS project_name,
                         COALESCE(pm.address, '') AS project_address
                  FROM public.daily_project_schedules d
                  LEFT JOIN public.project_master pm
                    ON UPPER(TRIM(pm.project_id)) = UPPER(TRIM(d.project_id))
                  WHERE d.schedule_date = @d AND TRIM(d.project_id) <> ''
                  ORDER BY d.shift ASC, d.slot_index ASC", new { d }).ToList();

            if (slots.Count == 0)
            {
                MessageBox.Show(Loc.T("schedule.telegramPush.noSaved", dateStr),
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var links = db.Query<LinkRow>(
                @"SELECT l.staff_id, COALESCE(NULLIF(TRIM(m.nickname), ''), NULLIF(TRIM(m.short_name), ''), m.staff_name, '') AS short_name, COALESCE(m.staff_name, '') AS staff_name
                  FROM public.staff_telegram_links l
                  JOIN staff_master m ON m.staff_id = l.staff_id
                  WHERE l.is_active AND l.telegram_user_id IS NOT NULL").ToList();

            var messages = new List<PendingMsg>();
            var ord = StringComparer.Ordinal;

            foreach (var link in links)
            {
                string sn = link.Short_Name.Trim(), nm = link.Staff_Name.Trim();
                bool IsSelf(string t) => t.Length > 0 &&
                    ((sn.Length > 0 && t.Equals(sn, StringComparison.OrdinalIgnoreCase)) ||
                     (nm.Length > 0 && t.Equals(nm, StringComparison.OrdinalIgnoreCase)));

                var items = new List<Item>();
                foreach (var s in slots)
                {
                    bool leader = s.Team_Leader_Staff_Id.HasValue && s.Team_Leader_Staff_Id.Value == link.Staff_Id;
                    var ws = (s.Workers ?? Array.Empty<string>()).Select(w => (w ?? "").Trim()).Where(w => w.Length > 0).ToArray();
                    bool member = ws.Any(IsSelf);
                    if (!leader && !member) continue;
                    items.Add(new Item(s.Shift ?? "", (s.Project_Id ?? "").Trim(), leader,
                        s.Vehicles ?? Array.Empty<string>(), s.Remarks ?? "",
                        s.Project_Name ?? "", s.Project_Address ?? "",
                        ws.Where(w => !IsSelf(w)).ToArray(), (s.Ref_Project_Id ?? "").Trim().ToUpperInvariant()));
                }
                if (items.Count == 0) continue;

                var sorted = items
                    .OrderBy(i => i.Shift, ord).ThenBy(i => i.ProjectId, ord)
                    .ThenBy(i => i.IsLeader).ThenBy(i => string.Join(",", i.Vehicles), ord)
                    .ThenBy(i => i.Remarks, ord)
                    .ThenBy(i => i.RefProjectId, ord).ToList();

                // Canonical tuple shape must stay unchanged for DMZ_Bots dedup compatibility.
                // RefProjectId is appended only when non-empty so untagged slots keep their legacy fingerprint.
                var canon = sorted.Select(i => i.RefProjectId.Length == 0
                    ? new object[] { i.Shift, i.ProjectId, i.IsLeader, i.Vehicles, i.Remarks }
                    : new object[] { i.Shift, i.ProjectId, i.IsLeader, i.Vehicles, i.Remarks, i.RefProjectId }).ToArray();
                string json = JsonSerializer.Serialize(canon, new JsonSerializerOptions
                {
                    Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                });
                string fp = Convert.ToHexString(SHA1.HashData(Encoding.UTF8.GetBytes(json))).ToLowerInvariant()[..12];
                string dedupKey = $"sched:{dateStr}:{link.Staff_Id}:{fp}";

                bool exact = db.ExecuteScalar<bool>(
                    "SELECT EXISTS (SELECT 1 FROM public.bot_notifications WHERE dedup_key = @k)", new { k = dedupKey });
                bool prior = exact || db.ExecuteScalar<bool>(
                    "SELECT EXISTS (SELECT 1 FROM public.bot_notifications WHERE dedup_key LIKE @p)",
                    new { p = $"sched:{dateStr}:{link.Staff_Id}:%" });

                string title;
                if (prior) title = $"📅 Updated Schedule ({dateStr})";
                else if (targetDate == today) title = $"📅 Today's Schedule ({dateStr})";
                else if (targetDate == today.AddDays(1)) title = $"📅 Tomorrow's Schedule ({dateStr})";
                else title = $"📅 Schedule ({dateStr})";

                string display = sn.Length > 0 ? sn : nm;
                messages.Add(new PendingMsg(link.Staff_Id, display, title, BuildHtmlBody(sorted), dedupKey, exact));
            }

            var unlinked = slots.SelectMany(s => s.Workers ?? Array.Empty<string>())
                .Select(w => (w ?? "").Trim()).Where(w => w.Length > 0)
                .Where(w => !links.Any(l =>
                    (l.Short_Name.Trim().Length > 0 && w.Equals(l.Short_Name.Trim(), StringComparison.OrdinalIgnoreCase)) ||
                    (l.Staff_Name.Trim().Length > 0 && w.Equals(l.Staff_Name.Trim(), StringComparison.OrdinalIgnoreCase))))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(w => w, StringComparer.OrdinalIgnoreCase).ToList();

            var toSend = messages.Where(p => !p.AlreadyPushed).ToList();
            var already = messages.Where(p => p.AlreadyPushed).ToList();

            List<int> selectedSend, selectedResend;
            using (var dlg = new TelegramPushPreviewDialog(
                targetDate,
                toSend.Select(p => (p.Name, p.Title, p.Body)).ToList(),
                already.Select(p => (p.Name, p.Title, p.Body)).ToList(),
                unlinked,
                isEarlyFuturePush))
            {
                AppLogger.Info($"[TelegramPush] Opening preview dialog for {dateStr} (toSend={toSend.Count}, already={already.Count}, unlinked={unlinked.Count}, xll={typeof(TelegramPush).Assembly.Location})");
                var owner = ExcelOwnerWindow.TryCreate();
                var result = owner != null ? dlg.ShowDialog(owner) : dlg.ShowDialog();
                if (result != DialogResult.OK) return;
                selectedSend = dlg.SelectedSendIndices.ToList();
                selectedResend = dlg.SelectedResendIndices.ToList();
            }

            int queued = 0, skipped = 0, resent = 0;
            db.ExecuteInTransaction((conn, trans) =>
            {
                foreach (var p in selectedResend.Select(i => already[i]))
                {
                    int n = conn.Execute(
                        @"INSERT INTO public.bot_notifications (staff_id, category, title, body, dedup_key)
                          VALUES (@staffId, 'schedule', @title, @body, @dedupKey)
                          ON CONFLICT (dedup_key) WHERE dedup_key IS NOT NULL DO NOTHING",
                        new { staffId = p.StaffId, title = p.Title, body = p.Body,
                              dedupKey = $"sched:{dateStr}:{p.StaffId}:resend:{DateTimeOffset.UtcNow.ToUnixTimeSeconds()}" }, trans);
                    if (n > 0) resent++;
                }
                foreach (var p in selectedSend.Select(i => toSend[i]))
                {
                    int n = conn.Execute(
                        @"INSERT INTO public.bot_notifications (staff_id, category, title, body, dedup_key)
                          VALUES (@staffId, 'schedule', @title, @body, @dedupKey)
                          ON CONFLICT (dedup_key) WHERE dedup_key IS NOT NULL DO NOTHING",
                        new { staffId = p.StaffId, title = p.Title, body = p.Body, dedupKey = p.DedupKey }, trans);
                    if (n > 0) queued++; else skipped++;
                }
            });

            try { BoardPrinter.ArchiveCurrentBoardsToServerFiles(targetDate); }
            catch (Exception ex) { AppLogger.Warn($"[TelegramPush] Schedule PDF archive skipped: {ex.Message}"); }

            string summary =
                Loc.T("schedule.telegramPush.sumHeader", dateStr) +
                Loc.T("schedule.telegramPush.sumQueued", queued) +
                Loc.T("schedule.telegramPush.sumAlready", already.Count - resent + skipped);
            if (resent > 0) summary += Loc.T("schedule.telegramPush.sumResent", resent);
            if (unlinked.Count > 0) summary += Loc.T("schedule.telegramPush.sumUnlinked", unlinked.Count);
            summary += Loc.T("schedule.telegramPush.sumFooter");
            MessageBox.Show(summary, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                Loc.T("schedule.telegramPush.failed", ex.Message),
                Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
