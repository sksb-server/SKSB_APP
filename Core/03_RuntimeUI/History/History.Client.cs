namespace SKSB_App.Core.RuntimeUI.History;

using System.Net.Http;
using System.Text.Json;

/// <summary>
/// Read-only HTTP client for SKSB_Server <c>/api/history/*</c>. Never touches Excel/COM; safe on any thread.
/// </summary>
public static class HistoryClient
{
    // NOTE: No "X-SKSB-Env" header is sent on purpose (server defaults to the "app" schema). The history index is
    // only populated for the "app" (public.*) tables; the "debug" manifest has no snapshots, so forcing
    // "X-SKSB-Env: debug" in DEBUG builds would show an empty history.
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(10) };

    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

    /// <summary>History of a single cell (table + row key + field), newest first.</summary>
    public static async Task<CellHistoryResponse> GetCellHistoryAsync(
        string tableKey, string rowKey, string field, int limit, int offset, CancellationToken ct)
    {
        string url = $"{SKSB_App.Core.Integration.Database.InternalEndpoints.SksbServerBaseUrl("192.168.30.20")}/api/history/cell?tableKey={Uri.EscapeDataString(tableKey)}&rowKey={Uri.EscapeDataString(rowKey)}"
                   + $"&field={Uri.EscapeDataString(field)}&limit={limit}&offset={offset}";
        using var req = new HttpRequestMessage(HttpMethod.Get, url);
        // Older servers ignore unknown headers, so attaching the signature is backward-compatible.
        string? sigToken = await SKSB_App.Core.Integration.Ai.AiGatekeeperClient.TryGetCurrentSignedTokenAsync(ct).ConfigureAwait(false);
        if (!string.IsNullOrWhiteSpace(sigToken))
            req.Headers.TryAddWithoutValidation("X-User-Signature", sigToken);
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        resp.EnsureSuccessStatusCode();
        await using var stream = await resp.Content.ReadAsStreamAsync(ct).ConfigureAwait(false);
        return await JsonSerializer.DeserializeAsync<CellHistoryResponse>(stream, _json, ct).ConfigureAwait(false) ?? new CellHistoryResponse();
    }
}
