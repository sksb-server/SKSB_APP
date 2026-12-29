namespace SKSB_App.Core.Integration.Database;

using System.Net.Http;

// =========================================================================
// INTERNAL HTTP(S) ENDPOINT RESOLUTION (Caddy internal TLS :5440/:5441/:5442)
// =========================================================================
/// <summary>
/// Chooses HTTPS (Caddy internal CA) when this PC trusts the root cert, else falls back to legacy HTTP ports.
/// Never bypasses certificate validation.
/// </summary>
public static class InternalEndpoints
{
    public const int SksbServerHttpPort = 5000;
    public const int SksbServerHttpsPort = 5440;
    public const int GatekeeperHttpPort = 5001;
    public const int GatekeeperHttpsPort = 5441;
    public const int AiServiceHttpPort = 5002;
    public const int AiServiceHttpsPort = 5442;

    private static readonly TimeSpan NegativeCacheTtl = TimeSpan.FromMinutes(5);
    private static readonly object _lock = new();
    private static bool _probed;
    private static bool _httpsTrusted;
    private static DateTime _probedAtUtc;

    /// <summary>True when HTTPS is trusted on this PC (system cert store) and not disabled via <c>SKSB_DISABLE_HTTPS=1</c>.</summary>
    public static bool PreferHttps
    {
        get
        {
            if (Environment.GetEnvironmentVariable("SKSB_DISABLE_HTTPS") == "1") return false;
            lock (_lock)
            {
                if (_probed && (_httpsTrusted || DateTime.UtcNow - _probedAtUtc < NegativeCacheTtl))
                    return _httpsTrusted;
                _httpsTrusted = ProbeTls();
                _probed = true;
                _probedAtUtc = DateTime.UtcNow;
                return _httpsTrusted;
            }
        }
    }

    /// <summary>Clears the cached HTTPS probe so the next <see cref="PreferHttps"/> read re-probes (e.g. after installing the root cert).</summary>
    public static void ResetHttpsProbeCache()
    {
        lock (_lock)
        {
            _probed = false;
            _httpsTrusted = false;
            _probedAtUtc = default;
        }
    }

    private static bool ProbeTls()
    {
        try
        {
            using var http = new HttpClient { Timeout = TimeSpan.FromSeconds(2) };
            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(2));
            using var resp = http.GetAsync($"https://{PostgreSqlService.ActiveHost}:{SksbServerHttpsPort}/api/update/version", cts.Token)
                .GetAwaiter().GetResult();
            return true; // handshake succeeded; any HTTP status is fine
        }
        catch (Exception) // HttpRequestException / AuthenticationException / timeout
        {
            return false;
        }
    }

    public static string SksbServerBaseUrl(string? host = null)
    {
        string h = string.IsNullOrWhiteSpace(host) ? PostgreSqlService.ActiveHost : host;
        return PreferHttps ? $"https://{h}:{SksbServerHttpsPort}" : $"http://{h}:{SksbServerHttpPort}";
    }

    public static string GatekeeperBaseUrl(string host = "192.168.30.20")
        => PreferHttps ? $"https://{host}:{GatekeeperHttpsPort}" : $"http://{host}:{GatekeeperHttpPort}";

    public static string AiServiceBaseUrl(string host = "192.168.30.20")
        => PreferHttps ? $"https://{host}:{AiServiceHttpsPort}" : $"http://{host}:{AiServiceHttpPort}";

    /// <summary>Rewrites <c>http://host:5000/5001/5002</c> to the HTTPS equivalents when trusted. Loopback/debug tunnels are untouched.</summary>
    public static string UpgradeUrlIfTrusted(string url)
    {
        if (string.IsNullOrWhiteSpace(url)) return url;
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttp) return url;
        if (uri.IsLoopback) return url;

        int httpsPort = uri.Port switch
        {
            SksbServerHttpPort => SksbServerHttpsPort,
            GatekeeperHttpPort => GatekeeperHttpsPort,
            AiServiceHttpPort => AiServiceHttpsPort,
            _ => 0
        };
        if (httpsPort == 0 || !PreferHttps) return url;

        var ub = new UriBuilder(uri) { Scheme = Uri.UriSchemeHttps, Port = httpsPort };
        string result = ub.Uri.ToString();
        // Preserve caller's trailing-slash style (UriBuilder adds "/" for empty paths).
        if (!url.EndsWith('/') && result.EndsWith('/') && uri.AbsolutePath == "/" && string.IsNullOrEmpty(uri.Query))
            result = result.TrimEnd('/');
        return result;
    }
}
