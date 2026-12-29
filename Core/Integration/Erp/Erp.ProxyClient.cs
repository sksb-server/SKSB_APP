namespace SKSB_App.Core.Integration.Erp;

using System.Net.Http;
using System.Text.Json;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Database;

/// <summary>Authenticated GET helper for the SKSB_Server ERP proxy (<c>/api/erp/...</c>); replaces direct Firebird access.</summary>
internal static class ErpProxyClient
{
    // 75s accommodates the server-side 60s full payroll leave scan.
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(75) };
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

#if DEBUG
    public static bool IsDebugBuild => true;
#else
    public static bool IsDebugBuild => false;
#endif

    public static T GetJson<T>(string relativePathAndQuery, string serviceTag)
    {
        string baseUrl = InternalEndpoints.SksbServerBaseUrl();
        string? token = AiGatekeeperClient.TryGetCurrentSignedTokenAsync().GetAwaiter().GetResult();
        if (string.IsNullOrWhiteSpace(token))
            throw new InvalidOperationException($"[{serviceTag}] Cannot reach ERP proxy: no verified user session signature is available. Please sign in and retry.");

        using var req = new HttpRequestMessage(HttpMethod.Get, $"{baseUrl}{relativePathAndQuery}");
        req.Headers.TryAddWithoutValidation("X-User-Signature", token);

        try
        {
            using var resp = _http.Send(req);
            using var stream = resp.Content.ReadAsStream();
            using var reader = new StreamReader(stream);
            string body = reader.ReadToEnd();

            if (!resp.IsSuccessStatusCode)
            {
                string detail = $"HTTP {(int)resp.StatusCode}";
                try
                {
                    using var doc = JsonDocument.Parse(body);
                    if (doc.RootElement.ValueKind == JsonValueKind.Object
                        && doc.RootElement.TryGetProperty("error", out var err)
                        && err.ValueKind == JsonValueKind.String
                        && !string.IsNullOrWhiteSpace(err.GetString()))
                        detail = err.GetString()!;
                }
                catch (JsonException) { }
                throw new InvalidOperationException($"[{serviceTag}] ERP proxy error ({(int)resp.StatusCode}): {detail}");
            }

            return JsonSerializer.Deserialize<T>(body, _json)
                ?? throw new InvalidOperationException($"[{serviceTag}] ERP proxy returned an empty response for {relativePathAndQuery}.");
        }
        catch (InvalidOperationException) { throw; }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or JsonException)
        {
            throw new InvalidOperationException($"[{serviceTag}] ERP proxy request failed: {ex.Message}", ex);
        }
    }
}
