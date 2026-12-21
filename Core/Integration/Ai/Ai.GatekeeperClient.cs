namespace SKSB_App.Core.Integration.Ai;

using System.Collections.Concurrent;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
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
    [JsonPropertyName("in_focus")] public bool InFocus { get; set; } = true;
}

public sealed class GatekeeperProjectQueryResponse
{
    [JsonPropertyName("items")] public List<GatekeeperProjectItem> Items { get; set; } = new();
    [JsonPropertyName("total_matched")] public int TotalMatched { get; set; }
    [JsonPropertyName("focus_applied")] public bool FocusApplied { get; set; }
}

public sealed class GatekeeperCallerProfileDto
{
    [JsonPropertyName("signature_token")] public string? SignatureToken { get; set; }
    [JsonPropertyName("user_id")] public int UserId { get; set; }
}

public sealed class GatekeeperStaffItem
{
    [JsonPropertyName("staff_id")] public long StaffId { get; set; }
    [JsonPropertyName("staff_name")] public string? StaffName { get; set; }
    [JsonPropertyName("short_name")] public string? ShortName { get; set; }
    [JsonPropertyName("department")] public string? Department { get; set; }
    [JsonPropertyName("company")] public string? Company { get; set; }
    [JsonPropertyName("contract_status")] public string? ContractStatus { get; set; }
    [JsonPropertyName("phone")] public string? Phone { get; set; }
    [JsonPropertyName("email")] public string? Email { get; set; }
    [JsonPropertyName("join_date")] public string? JoinDate { get; set; }
    [JsonPropertyName("resign_date")] public string? ResignDate { get; set; }
    [JsonPropertyName("is_active")] public bool IsActive { get; set; }
}

public sealed class GatekeeperStaffQueryResponse
{
    [JsonPropertyName("items")] public List<GatekeeperStaffItem> Items { get; set; } = new();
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

public sealed class GatekeeperVehicleItem
{
    [JsonPropertyName("vehicle_plate")] public string VehiclePlate { get; set; } = "";
    [JsonPropertyName("vehicle_type")] public string? VehicleType { get; set; }
    [JsonPropertyName("brand")] public string? Brand { get; set; }
    [JsonPropertyName("model")] public string? Model { get; set; }
    [JsonPropertyName("status")] public string? Status { get; set; }
    [JsonPropertyName("driven_by")] public string? DrivenBy { get; set; }
    [JsonPropertyName("used_at")] public string? UsedAt { get; set; }
    [JsonPropertyName("road_tax_expiry")] public string? RoadTaxExpiry { get; set; }
    [JsonPropertyName("inspection_expiry")] public string? InspectionExpiry { get; set; }
    [JsonPropertyName("current_odometer")] public double? CurrentOdometer { get; set; }
}

public sealed class GatekeeperVehicleQueryResponse
{
    [JsonPropertyName("items")] public List<GatekeeperVehicleItem> Items { get; set; } = new();
    [JsonPropertyName("total_matched")] public int TotalMatched { get; set; }
}

public sealed class GatekeeperClaimItem
{
    [JsonPropertyName("claim_id")] public long ClaimId { get; set; }
    [JsonPropertyName("receipt_date")] public string? ReceiptDate { get; set; }
    [JsonPropertyName("project_id")] public string? ProjectId { get; set; }
    [JsonPropertyName("staff_id")] public long StaffId { get; set; }
    [JsonPropertyName("staff_name")] public string? StaffName { get; set; }
    [JsonPropertyName("claim_type_code")] public string? ClaimTypeCode { get; set; }
    [JsonPropertyName("vehicle_plate")] public string? VehiclePlate { get; set; }
    [JsonPropertyName("vendor_name")] public string? VendorName { get; set; }
    [JsonPropertyName("description")] public string? Description { get; set; }
    [JsonPropertyName("amount")] public double Amount { get; set; }
    [JsonPropertyName("status")] public string? Status { get; set; }
    [JsonPropertyName("is_approved")] public bool IsApproved { get; set; }
    [JsonPropertyName("pv_no")] public string? PvNo { get; set; }
    [JsonPropertyName("direction")] public string? Direction { get; set; }
    [JsonPropertyName("flow_type")] public string? FlowType { get; set; }
}

public sealed class GatekeeperClaimQueryResponse
{
    [JsonPropertyName("items")] public List<GatekeeperClaimItem> Items { get; set; } = new();
    [JsonPropertyName("total_matched")] public int TotalMatched { get; set; }
}

public sealed class GatekeeperSchemaTableInfo
{
    [JsonPropertyName("table_name")] public string TableName { get; set; } = "";
    [JsonPropertyName("manager")] public string? Manager { get; set; }
    [JsonPropertyName("columns")] public List<string> Columns { get; set; } = new();
}

public sealed class GatekeeperSchemaCatalogResponse
{
    [JsonPropertyName("tables")] public List<GatekeeperSchemaTableInfo> Tables { get; set; } = new();
}

public sealed class GatekeeperAdhocSqlResponse
{
    [JsonPropertyName("columns")] public List<string> Columns { get; set; } = new();
    [JsonPropertyName("rows")] public List<List<JsonElement>> Rows { get; set; } = new();
    [JsonPropertyName("row_count")] public int RowCount { get; set; }
    [JsonPropertyName("truncated")] public bool Truncated { get; set; }
    /// <summary>Set client-side when the gatekeeper rejects the query (HTTP 400/403) so the LLM sees the exact reason.</summary>
    [JsonPropertyName("error")] public string? Error { get; set; }
}

// =========================================================================
// CLIENT (fixed read-only endpoints only)
// =========================================================================
/// <summary>Read-only client for the db_gatekeeper <c>/internal/query/*</c> endpoints. Never throws; returns null on failure/offline.</summary>
public static class AiGatekeeperClient
{
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(15) };

    private static readonly TimeSpan _tokenTtl = TimeSpan.FromMinutes(4);
    private static readonly ConcurrentDictionary<int, (string Token, DateTime ExpiresUtc)> _tokenCache = new();

    /// <summary>Gatekeeper-signed <c>X-User-Signature</c> for <paramref name="userId"/> (cached ~4 min); null when unavailable.</summary>
    private static async Task<string?> GetSignedTokenAsync(int userId, string baseUrl, string token, CancellationToken ct)
    {
        if (userId <= 0) return null;
        if (_tokenCache.TryGetValue(userId, out var c) && c.ExpiresUtc > DateTime.UtcNow) return c.Token;

        using var req = new HttpRequestMessage(HttpMethod.Get, baseUrl.TrimEnd('/') + "/internal/ai-data/caller-profile");
        req.Headers.TryAddWithoutValidation("X-Service-Token", token);
        req.Headers.TryAddWithoutValidation("X-App-User-Id", userId.ToString());
        using var res = await _http.SendAsync(req, ct).ConfigureAwait(false);
        if (!res.IsSuccessStatusCode)
        {
            AppLogger.Warn($"[AiGatekeeper] caller-profile -> HTTP {(int)res.StatusCode}");
            return null;
        }
        var dto = JsonSerializer.Deserialize<GatekeeperCallerProfileDto>(await res.Content.ReadAsStringAsync(ct).ConfigureAwait(false));
        if (string.IsNullOrWhiteSpace(dto?.SignatureToken))
        {
            AppLogger.Warn("[AiGatekeeper] caller-profile returned empty signature_token (db_gatekeeper may be outdated or misconfigured).");
            return null;
        }
        _tokenCache[userId] = (dto.SignatureToken, DateTime.UtcNow + _tokenTtl);
        return dto.SignatureToken;
    }

    /// <summary>Signed <c>X-User-Signature</c> for the current session user; null when offline, signed out, unconfigured, or on failure.</summary>
    public static async Task<string?> TryGetCurrentSignedTokenAsync(CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return null;
            int userId = AuthContext.CurrentSession?.UserId ?? 0;
            if (userId <= 0) return null;
            var (baseUrl, token) = AiSettingsRepository.GetGatekeeperConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return null;
            return await GetSignedTokenAsync(userId, baseUrl, token, ct).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiGatekeeper] signed token unavailable: {ex.Message}");
            return null;
        }
    }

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
            string url = baseUrl.TrimEnd('/') + path + sb;

            for (int attempt = 0; attempt < 2; attempt++)
            {
                // No signature, no query: never send unsigned /internal/query/* calls.
                string? sigToken = await GetSignedTokenAsync(userId, baseUrl, token, ct).ConfigureAwait(false);
                if (string.IsNullOrWhiteSpace(sigToken)) return null;

                using var req = new HttpRequestMessage(HttpMethod.Get, url);
                req.Headers.TryAddWithoutValidation("X-Service-Token", token);
                req.Headers.TryAddWithoutValidation("X-User-Signature", sigToken);

                using var res = await _http.SendAsync(req, ct).ConfigureAwait(false);
                if (res.StatusCode == System.Net.HttpStatusCode.Unauthorized && attempt == 0)
                {
                    _tokenCache.TryRemove(userId, out _);
                    continue;
                }
                if (!res.IsSuccessStatusCode)
                {
                    AppLogger.Warn($"[AiGatekeeper] {path} -> HTTP {(int)res.StatusCode}");
                    return null;
                }
                string body = await res.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
                return JsonSerializer.Deserialize<T>(body);
            }
            return null;
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiGatekeeper] {path} failed ({ex.GetType().Name}: {ex.Message})");
            return null;
        }
    }

    public static Task<GatekeeperVehicleQueryResponse?> QueryVehiclesAsync(int userId, string? search = null, string? status = null,
        string? vehicleType = null, int limit = 30, CancellationToken ct = default)
        => GetAsync<GatekeeperVehicleQueryResponse>(userId, "/internal/query/vehicles", new (string, string?)[]
        {
            ("search", search), ("status", status), ("vehicle_type", vehicleType),
            ("limit", Math.Clamp(limit, 1, 100).ToString())
        }, ct);

    public static Task<GatekeeperClaimQueryResponse?> QueryClaimsAsync(int userId, string? search = null, string? projectId = null,
        string? status = null, string? dateFrom = null, string? dateTo = null, int limit = 30, CancellationToken ct = default)
        => GetAsync<GatekeeperClaimQueryResponse>(userId, "/internal/query/claims", new (string, string?)[]
        {
            ("search", search), ("project_id", projectId), ("status", status), ("date_from", dateFrom), ("date_to", dateTo),
            ("limit", Math.Clamp(limit, 1, 100).ToString())
        }, ct);

    public static Task<GatekeeperSchemaCatalogResponse?> GetAllowedSchemaAsync(int userId, string? tables = null, CancellationToken ct = default)
        => GetAsync<GatekeeperSchemaCatalogResponse>(userId, "/internal/query/schema", new (string, string?)[] { ("tables", tables) }, ct);

    public static async Task<GatekeeperQuickSearchResponse> QuickSearchAsync(int userId, string query, int limit = 10, CancellationToken ct = default)
    {
        var r = await GetAsync<GatekeeperQuickSearchResponse>(userId, "/internal/query/search",
            new[] { ("q", (string?)query), ("limit", Math.Clamp(limit, 1, 50).ToString()) }, ct).ConfigureAwait(false);
        return r ?? new GatekeeperQuickSearchResponse { Query = query };
    }

    public static Task<GatekeeperProjectQueryResponse?> QueryProjectsAsync(int userId, string? search, string? status, string? dateFrom,
        string? dateTo, string? district, int limit = 30, CancellationToken ct = default, bool includeAllProjects = false)
        => GetAsync<GatekeeperProjectQueryResponse>(userId, "/internal/query/projects", new (string, string?)[]
        {
            ("search", search), ("status", status), ("date_from", dateFrom), ("date_to", dateTo),
            ("district", district), ("limit", Math.Clamp(limit, 1, 100).ToString()),
            ("include_all_projects", includeAllProjects ? "true" : null)
        }, ct);

    public static Task<GatekeeperStaffQueryResponse?> QueryStaffAsync(int userId, string? search = null, string? department = null,
        bool activeOnly = true, int limit = 30, CancellationToken ct = default)
        => GetAsync<GatekeeperStaffQueryResponse>(userId, "/internal/query/staff", new (string, string?)[]
        {
            ("search", search), ("department", department), ("active_only", activeOnly ? "true" : "false"),
            ("limit", Math.Clamp(limit, 1, 100).ToString())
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

    /// <summary>Permission-scoped read-only SQL. On HTTP 400/403 returns a response whose <c>Error</c> carries the gatekeeper's detail; null on other failures/offline.</summary>
    public static async Task<GatekeeperAdhocSqlResponse?> RunAdhocSqlAsync(int userId, string sql, int limit = 30, CancellationToken ct = default)
    {
        const string path = "/internal/query/sql";
        try
        {
            if (ServerEnvironment.IsOffline) return null;
            var (baseUrl, token) = AiSettingsRepository.GetGatekeeperConfig();
            if (string.IsNullOrWhiteSpace(token) || string.IsNullOrWhiteSpace(baseUrl)) return null;
            string url = baseUrl.TrimEnd('/') + path;
            string payload = JsonSerializer.Serialize(new { sql, limit = Math.Clamp(limit, 1, 50) });

            for (int attempt = 0; attempt < 2; attempt++)
            {
                string? sigToken = await GetSignedTokenAsync(userId, baseUrl, token, ct).ConfigureAwait(false);
                if (string.IsNullOrWhiteSpace(sigToken)) return null;

                using var req = new HttpRequestMessage(HttpMethod.Post, url)
                {
                    Content = new StringContent(payload, Encoding.UTF8, "application/json")
                };
                req.Headers.TryAddWithoutValidation("X-Service-Token", token);
                req.Headers.TryAddWithoutValidation("X-App-User-Id", userId.ToString());
                req.Headers.TryAddWithoutValidation("X-User-Signature", sigToken);

                using var res = await _http.SendAsync(req, ct).ConfigureAwait(false);
                if (res.StatusCode == System.Net.HttpStatusCode.Unauthorized && attempt == 0)
                {
                    _tokenCache.TryRemove(userId, out _);
                    continue;
                }
                string body = await res.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
                if (res.StatusCode is System.Net.HttpStatusCode.BadRequest or System.Net.HttpStatusCode.Forbidden)
                {
                    string detail = body;
                    try
                    {
                        using var doc = JsonDocument.Parse(body);
                        if (doc.RootElement.ValueKind == JsonValueKind.Object && doc.RootElement.TryGetProperty("detail", out var d))
                            detail = d.ValueKind == JsonValueKind.String ? d.GetString() ?? body : d.GetRawText();
                    }
                    catch (JsonException) { }
                    AppLogger.Warn($"[AiGatekeeper] {path} -> HTTP {(int)res.StatusCode}");
                    return new GatekeeperAdhocSqlResponse { Error = detail.Length > 500 ? detail[..500] : detail };
                }
                if (!res.IsSuccessStatusCode)
                {
                    AppLogger.Warn($"[AiGatekeeper] {path} -> HTTP {(int)res.StatusCode}");
                    return null;
                }
                return JsonSerializer.Deserialize<GatekeeperAdhocSqlResponse>(body);
            }
            return null;
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiGatekeeper] {path} failed ({ex.GetType().Name}: {ex.Message})");
            return null;
        }
    }
}
