namespace SKSB_App.Core.Integration.Files;

using System.Net.Http;
using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

public sealed class PortalSyncItemDto
{
    public string Id { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public string State { get; set; } = string.Empty;
    [JsonPropertyName("lastSyncAtMyt")]
    public string? LastRunAtMyt { get; set; }
    [JsonPropertyName("nextSyncAtMyt")]
    public string? NextRunAtMyt { get; set; }
    [JsonPropertyName("result")]
    public string? LastResult { get; set; }
    [JsonPropertyName("timerActive")]
    public bool TimerEnabled { get; set; }
}

public sealed class PortalSyncStatusResponse
{
    public bool AnySyncing { get; set; }
    public string? LatestSyncAtMyt { get; set; }
    public List<PortalSyncItemDto> Portals { get; set; } = new();
}

public sealed class PortalSyncTriggerResponse
{
    public List<string> Triggered { get; set; } = new();
    public List<string> AlreadyRunning { get; set; } = new();
    public List<string> Errors { get; set; } = new();
    public string? Message { get; set; }
}

public static class PortalSyncClient
{
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(15) };
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

    private static string BaseUrl => $"http://{PostgreSqlService.ActiveHost}:5000/api/portal-sync";

    private static HttpRequestMessage NewRequest(HttpMethod method, string url)
    {
        var req = new HttpRequestMessage(method, url);
#if DEBUG
        req.Headers.Add("X-SKSB-Env", "debug");
#endif
        return req;
    }

    private static async Task<T> ReadAsync<T>(HttpResponseMessage resp, string action) where T : new()
    {
        var body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
        if (!resp.IsSuccessStatusCode)
            throw new InvalidOperationException($"Portal sync {action} failed ({(int)resp.StatusCode} {resp.ReasonPhrase}): {body}");
        return JsonSerializer.Deserialize<T>(body, _json) ?? new T();
    }

    public static async Task<PortalSyncStatusResponse> GetStatusAsync(string? group = null, CancellationToken ct = default)
    {
        string url = !string.IsNullOrWhiteSpace(group)
            ? $"{BaseUrl}/status?group={Uri.EscapeDataString(group.Trim())}"
            : $"{BaseUrl}/status";
        using var req = NewRequest(HttpMethod.Get, url);
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadAsync<PortalSyncStatusResponse>(resp, "status").ConfigureAwait(false);
    }

    public static async Task<PortalSyncTriggerResponse> TriggerAsync(string target = "all", CancellationToken ct = default)
    {
        using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/trigger");
        string by = string.IsNullOrWhiteSpace(AuthContext.ResolvedUsername) ? Environment.UserName : AuthContext.ResolvedUsername;
        req.Content = new StringContent(
            JsonSerializer.Serialize(new { target, requestedBy = by }),
            System.Text.Encoding.UTF8, "application/json");
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadAsync<PortalSyncTriggerResponse>(resp, "trigger").ConfigureAwait(false);
    }
}
