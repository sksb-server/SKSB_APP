namespace SKSB_App.Core.Integration.Ai;

using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;

// =========================================================================
// DTOs (snake_case wire contracts of db_gatekeeper :5001)
// =========================================================================
public sealed class GatekeeperProjectItem
{
    [JsonPropertyName("project_id")] public string ProjectId { get; set; } = "";
    [JsonPropertyName("project_name")] public string? ProjectName { get; set; }
    [JsonPropertyName("status")] public string? Status { get; set; }
    [JsonPropertyName("start_date")] public string? StartDate { get; set; }
    [JsonPropertyName("target_end_date")] public string? TargetEndDate { get; set; }
    [JsonPropertyName("actual_end_date")] public string? ActualEndDate { get; set; }
    [JsonPropertyName("company_name")] public string? CompanyName { get; set; }
    [JsonPropertyName("district")] public string? District { get; set; }
    [JsonPropertyName("pic")] public string? Pic { get; set; }
    [JsonPropertyName("days_worked")] public int? DaysWorked { get; set; }
    [JsonPropertyName("status_reason")] public string? StatusReason { get; set; }
}

public sealed class GatekeeperProjectQueryResponse
{
    [JsonPropertyName("items")] public List<GatekeeperProjectItem> Items { get; set; } = new();
    [JsonPropertyName("total_matched")] public int TotalMatched { get; set; }
}

public sealed class GatekeeperProjectStatusResponse
{
    [JsonPropertyName("project")] public GatekeeperProjectItem? Project { get; set; }
    [JsonPropertyName("is_completed")] public bool IsCompleted { get; set; }
    [JsonPropertyName("scheduled_dates_in_range")] public List<string> ScheduledDatesInRange { get; set; } = new();
    [JsonPropertyName("schedule_slot_count")] public int ScheduleSlotCount { get; set; }
}

public sealed class GatekeeperScheduleItem
{
    [JsonPropertyName("schedule_date")] public string? ScheduleDate { get; set; }
    [JsonPropertyName("shift")] public string? Shift { get; set; }
    [JsonPropertyName("project_id")] public string? ProjectId { get; set; }
    [JsonPropertyName("is_team_leader")] public bool IsTeamLeader { get; set; }
    [JsonPropertyName("vehicles")] public string? Vehicles { get; set; }
    [JsonPropertyName("remarks")] public string? Remarks { get; set; }
    [JsonPropertyName("actual_start_time")] public string? ActualStartTime { get; set; }
    [JsonPropertyName("actual_end_time")] public string? ActualEndTime { get; set; }
}

public sealed class GatekeeperScheduleQueryResponse
{
    [JsonPropertyName("scope_mode")] public string? ScopeMode { get; set; }
    [JsonPropertyName("items")] public List<GatekeeperScheduleItem> Items { get; set; } = new();
}

public sealed class GatekeeperQuickSearchHit
{
    [JsonPropertyName("kind")] public string Kind { get; set; } = "";
    [JsonPropertyName("id")] public string Id { get; set; } = "";
    [JsonPropertyName("title")] public string Title { get; set; } = "";
    [JsonPropertyName("subtitle")] public string? Subtitle { get; set; }
    [JsonPropertyName("manager_key")] public string? ManagerKey { get; set; }
    [JsonPropertyName("target_date")] public string? TargetDate { get; set; }
}

public sealed class GatekeeperQuickSearchResponse
{
    [JsonPropertyName("query")] public string? Query { get; set; }
    [JsonPropertyName("hits")] public List<GatekeeperQuickSearchHit> Hits { get; set; } = new();
}

// =========================================================================
// CLIENT (fixed read-only GET endpoints only)
// =========================================================================
/// <summary>Read-only client for the db_gatekeeper <c>/internal/query/*</c> endpoints. Never throws; returns null on failure/offline.</summary>
public static class AiGatekeeperClient
{
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(15) };

    private static async Task<T?> GetAsync<T>(int userId, string path, IEnumerable<(string Key, string? Value)> query, CancellationToken ct) where T : class
    {
        try
        {
            if (ServerEnvironment.IsOffline) return null;
            var (baseUrl, token) = AiSettingsRepository.GetGatekeeperConfig();
            if (string.IsNullOrWhiteSpace(token) || string.IsNullOrWhiteSpace(baseUrl)) return null;

            var sb = new StringBuilder();
            foreach (var (k, v) in query)
            {
                if (string.IsNullOrWhiteSpace(v)) continue;
                sb.Append(sb.Length == 0 ? '?' : '&').Append(Uri.EscapeDataString(k)).Append('=').Append(Uri.EscapeDataString(v.Trim()));
            }

            using var req = new HttpRequestMessage(HttpMethod.Get, baseUrl.TrimEnd('/') + path + sb);
            req.Headers.TryAddWithoutValidation("X-Service-Token", token);
            req.Headers.TryAddWithoutValidation("X-App-User-Id", userId.ToString());

            using var res = await _http.SendAsync(req, ct).ConfigureAwait(false);
            if (!res.IsSuccessStatusCode)
            {
                AppLogger.Warn($"[AiGatekeeper] {path} -> HTTP {(int)res.StatusCode}");
                return null;
            }
            string body = await res.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            return JsonSerializer.Deserialize<T>(body);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiGatekeeper] {path} failed ({ex.GetType().Name}: {ex.Message})");
            return null;
        }
    }

    public static async Task<GatekeeperQuickSearchResponse> QuickSearchAsync(int userId, string query, int limit = 10, CancellationToken ct = default)
    {
        var r = await GetAsync<GatekeeperQuickSearchResponse>(userId, "/internal/query/search",
            new[] { ("q", (string?)query), ("limit", Math.Clamp(limit, 1, 50).ToString()) }, ct).ConfigureAwait(false);
        return r ?? new GatekeeperQuickSearchResponse { Query = query };
    }

    public static Task<GatekeeperProjectQueryResponse?> QueryProjectsAsync(int userId, string? search, string? status, string? dateFrom,
        string? dateTo, string? district, int limit = 30, CancellationToken ct = default)
        => GetAsync<GatekeeperProjectQueryResponse>(userId, "/internal/query/projects", new (string, string?)[]
        {
            ("search", search), ("status", status), ("date_from", dateFrom), ("date_to", dateTo),
            ("district", district), ("limit", Math.Clamp(limit, 1, 100).ToString())
        }, ct);

    public static Task<GatekeeperProjectStatusResponse?> GetProjectStatusAsync(int userId, string projectId, string? dateFrom,
        string? dateTo, CancellationToken ct = default)
        => GetAsync<GatekeeperProjectStatusResponse>(userId,
            $"/internal/query/projects/{Uri.EscapeDataString(projectId ?? string.Empty)}/status",
            new (string, string?)[] { ("date_from", dateFrom), ("date_to", dateTo) }, ct);

    public static Task<GatekeeperScheduleQueryResponse?> QueryScheduleAsync(int userId, string? projectId, string? dateFrom,
        string? dateTo, int limit = 30, CancellationToken ct = default)
        => GetAsync<GatekeeperScheduleQueryResponse>(userId, "/internal/query/schedule", new (string, string?)[]
        {
            ("project_id", projectId), ("date_from", dateFrom), ("date_to", dateTo),
            ("limit", Math.Clamp(limit, 1, 100).ToString())
        }, ct);
}
