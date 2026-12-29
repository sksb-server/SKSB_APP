namespace SKSB_App.Core.Integration.Ai;

using System.Reflection;
using System.Text;
using Dapper;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;

/// <summary>
/// Reads central AI settings from PostgreSQL <c>app.settings</c> (always via
/// <see cref="PostgreSqlService.ReleaseConnectionString"/>), with an environment-variable fallback when offline.
/// </summary>
public static class AiSettingsRepository
{
    public const string DefaultGeminiModel = "gemini-4-helium";
    public const string DefaultGeminiFallbackModels = "gemini-3.8-flash,gemini-3.5-flash-lite";
    public const string DefaultGeminiLiteModel = "gemini-3.5-flash-lite";
    public const string DefaultGatekeeperUrl = "http://192.168.30.20:5001";
    public const string DefaultAiServiceUrl = "http://192.168.30.20:5002";
    public const string DebugLocalGatekeeperUrl = "http://127.0.0.1:5011";
    public const string DebugLocalAiServiceUrl = "http://127.0.0.1:5012";
    private const string KeyAiServiceUrl = "ai_service_url";
    private const string KeyAiServiceToken = "ai_service_token";
    private const string KeyGatekeeperUrl = "gatekeeper_url";
    private const string KeyGatekeeperToken = "gatekeeper_service_token";
    private const string KeyApiKey = "gemini_api_key";
    private const string KeyModel = "gemini_model";
    private const string KeyFallbackModels = "gemini_fallback_models";
    private const string KeyLiteModel = "gemini_lite_model";

    private static readonly object _schemaLock = new();
    private static readonly object _cacheLock = new();
    private static bool _schemaEnsured;
    private static (string ApiKey, string Model)? _cachedGemini;
    private static IReadOnlyList<string>? _cachedFallbackModels;
    private static string? _cachedLiteModel;
    private static (string BaseUrl, string ServiceToken)? _cachedGatekeeper;
    private static (string BaseUrl, string ServiceToken)? _cachedAiService;

    // =========================================================================
    // 1. CONNECTION & SCHEMA
    // =========================================================================
    private static NpgsqlConnection OpenConnection()
    {
#if DEBUG
        if (ServerEnvironment.SimulateOffline)
            throw new TimeoutException("[Simulated Offline Mode Active] Connection to PostgreSQL server blocked by user switch.");
#endif
        var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.ReleaseConnectionString)
        {
            Timeout = 5,
            CommandTimeout = 30
        };
        var conn = new NpgsqlConnection(csb.ConnectionString);
        try
        {
            conn.Open();
        }
        catch
        {
            conn.Dispose();
            throw;
        }
        return conn;
    }

    /// <summary>Runs the embedded <c>app_settings_schema.sql</c> once per process (idempotent DDL).</summary>
    public static void EnsureSchema()
    {
        if (_schemaEnsured) return;
        lock (_schemaLock)
        {
            if (_schemaEnsured) return;
            using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("app_settings_schema.sql");
            if (stream == null)
                throw new InvalidOperationException("Embedded resource 'app_settings_schema.sql' not found.");
            using var reader = new StreamReader(stream, Encoding.UTF8);
            string sql = reader.ReadToEnd();

            using var conn = OpenConnection();
            conn.Execute(sql);
            _schemaEnsured = true;
        }
    }

    // =========================================================================
    // 2. GEMINI CONFIG (session-cached)
    // =========================================================================
    /// <summary>Returns the Gemini API key and model; DB first, then <c>GEMINI_API_KEY</c> / <c>GEMINI_MODEL</c>.</summary>
    public static (string ApiKey, string Model) GetGeminiConfig()
    {
        lock (_cacheLock)
        {
            if (_cachedGemini.HasValue) return _cachedGemini.Value;
        }

        string apiKey = string.Empty;
        string model = string.Empty;
        bool fromDb = false;

        try
        {
            EnsureSchema();
            using var conn = OpenConnection();
            var rows = conn.Query<(string SettingKey, string SettingValue)>(
                "SELECT setting_key, setting_value FROM app.settings WHERE setting_key IN (@K1, @K2);",
                new { K1 = KeyApiKey, K2 = KeyModel });

            foreach (var (key, value) in rows)
            {
                if (string.Equals(key, KeyApiKey, StringComparison.OrdinalIgnoreCase)) apiKey = (value ?? string.Empty).Trim();
                else if (string.Equals(key, KeyModel, StringComparison.OrdinalIgnoreCase)) model = (value ?? string.Empty).Trim();
            }
            fromDb = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSettings] Could not read app.settings ({ex.GetType().Name}: {ex.Message}); falling back to environment variables.");
        }

        if (apiKey.Length == 0)
            apiKey = (Environment.GetEnvironmentVariable("GEMINI_API_KEY") ?? string.Empty).Trim();
        if (model.Length == 0)
            model = (Environment.GetEnvironmentVariable("GEMINI_MODEL") ?? string.Empty).Trim();
        if (model.Length == 0)
            model = DefaultGeminiModel;

        var result = (apiKey, model);

        // Only cache a successful DB read (or a usable key) so a transient outage retries next time.
        if (fromDb || apiKey.Length > 0)
        {
            lock (_cacheLock) _cachedGemini = result;
        }
        return result;
    }

    /// <summary>Ordered fallback Gemini models: <c>app.settings.gemini_fallback_models</c> (comma-separated), then <c>GEMINI_FALLBACK_MODELS</c>, then the default list.</summary>
    public static IReadOnlyList<string> GetGeminiFallbackModels()
    {
        lock (_cacheLock)
        {
            if (_cachedFallbackModels != null) return _cachedFallbackModels;
        }

        string raw = string.Empty;
        bool fromDb = false;
        try
        {
            EnsureSchema();
            using var conn = OpenConnection();
            raw = (conn.QueryFirstOrDefault<string>(
                "SELECT setting_value FROM app.settings WHERE setting_key = @K;", new { K = KeyFallbackModels }) ?? string.Empty).Trim();
            fromDb = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSettings] Could not read fallback models ({ex.GetType().Name}: {ex.Message}); using environment/default.");
        }

        if (raw.Length == 0)
            raw = (Environment.GetEnvironmentVariable("GEMINI_FALLBACK_MODELS") ?? string.Empty).Trim();
        if (raw.Length == 0)
            raw = DefaultGeminiFallbackModels;

        IReadOnlyList<string> result = raw.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Distinct(StringComparer.OrdinalIgnoreCase).ToList();

        if (fromDb)
        {
            lock (_cacheLock) _cachedFallbackModels = result;
        }
        return result;
    }

    /// <summary>Lightweight Gemini model for cheap classification: <c>app.settings.gemini_lite_model</c>, then <c>GEMINI_LITE_MODEL</c>, then the default.</summary>
    public static string GetGeminiLiteModel()
    {
        lock (_cacheLock)
        {
            if (_cachedLiteModel != null) return _cachedLiteModel;
        }

        string raw = string.Empty;
        bool fromDb = false;
        try
        {
            EnsureSchema();
            using var conn = OpenConnection();
            raw = (conn.QueryFirstOrDefault<string>(
                "SELECT setting_value FROM app.settings WHERE setting_key = @k;", new { k = KeyLiteModel }) ?? string.Empty).Trim();
            fromDb = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSettings] Could not read lite model ({ex.GetType().Name}: {ex.Message}); using environment/default.");
        }

        if (raw.Length == 0)
            raw = (Environment.GetEnvironmentVariable("GEMINI_LITE_MODEL") ?? string.Empty).Trim();
        if (raw.Length == 0)
            raw = DefaultGeminiLiteModel;

        if (fromDb)
        {
            lock (_cacheLock) _cachedLiteModel = raw;
        }
        return raw;
    }

    // =========================================================================
    // 3. GATEKEEPER CONFIG (session-cached)
    // =========================================================================
    /// <summary>Returns the db_gatekeeper base URL and service token. Release: DB, then <c>GATEKEEPER_URL</c> / <c>GATEKEEPER_SERVICE_TOKEN</c>. Debug: always local dev (<see cref="DebugLocalGatekeeperUrl"/> or env override), never prod.</summary>
    public static (string BaseUrl, string ServiceToken) GetGatekeeperConfig()
    {
        lock (_cacheLock)
        {
            if (_cachedGatekeeper.HasValue) return _cachedGatekeeper.Value;
        }

        string url = string.Empty;
        string token = string.Empty;
        bool fromDb = false;

        try
        {
            EnsureSchema();
            using var conn = OpenConnection();
            var rows = conn.Query<(string SettingKey, string SettingValue)>(
                "SELECT setting_key, setting_value FROM app.settings WHERE setting_key IN (@K1, @K2);",
                new { K1 = KeyGatekeeperUrl, K2 = KeyGatekeeperToken });

            foreach (var (key, value) in rows)
            {
                if (string.Equals(key, KeyGatekeeperUrl, StringComparison.OrdinalIgnoreCase)) url = (value ?? string.Empty).Trim();
                else if (string.Equals(key, KeyGatekeeperToken, StringComparison.OrdinalIgnoreCase)) token = (value ?? string.Empty).Trim();
            }
            fromDb = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSettings] Could not read gatekeeper settings ({ex.GetType().Name}: {ex.Message}); falling back to environment variables.");
        }

#if DEBUG
        string envUrl = (Environment.GetEnvironmentVariable("GATEKEEPER_URL") ?? string.Empty).Trim();
        url = envUrl.Length > 0 ? envUrl : DebugLocalGatekeeperUrl;
        string envToken = (Environment.GetEnvironmentVariable("GATEKEEPER_SERVICE_TOKEN") ?? string.Empty).Trim();
        if (envToken.Length > 0) token = envToken;
        AppLogger.Info($"[AiSettings] Debug mode routing db_gatekeeper to {url}");
#endif
        if (url.Length == 0)
            url = (Environment.GetEnvironmentVariable("GATEKEEPER_URL") ?? string.Empty).Trim();
        if (url.Length == 0)
            url = DefaultGatekeeperUrl;
        if (token.Length == 0)
            token = (Environment.GetEnvironmentVariable("GATEKEEPER_SERVICE_TOKEN") ?? string.Empty).Trim();

        var result = (InternalEndpoints.UpgradeUrlIfTrusted(url.TrimEnd('/')), token);
        if (fromDb || token.Length > 0)
        {
            lock (_cacheLock) _cachedGatekeeper = result;
        }
        return result;
    }

    // =========================================================================
    // 4. AI SERVICE CONFIG (session-cached)
    // =========================================================================
    /// <summary>Returns the ai_service base URL and token. Release: DB, then <c>AI_SERVICE_URL</c> / <c>AI_SERVICE_TOKEN</c>, then gatekeeper token. Debug: always local dev (<see cref="DebugLocalAiServiceUrl"/> or env override), never prod.</summary>
    public static (string BaseUrl, string ServiceToken) GetAiServiceConfig()
    {
        lock (_cacheLock)
        {
            if (_cachedAiService.HasValue) return _cachedAiService.Value;
        }

        string url = string.Empty;
        string token = string.Empty;
        bool fromDb = false;

        try
        {
            EnsureSchema();
            using var conn = OpenConnection();
            var rows = conn.Query<(string SettingKey, string SettingValue)>(
                "SELECT setting_key, setting_value FROM app.settings WHERE setting_key IN (@K1, @K2);",
                new { K1 = KeyAiServiceUrl, K2 = KeyAiServiceToken });

            foreach (var (key, value) in rows)
            {
                if (string.Equals(key, KeyAiServiceUrl, StringComparison.OrdinalIgnoreCase)) url = (value ?? string.Empty).Trim();
                else if (string.Equals(key, KeyAiServiceToken, StringComparison.OrdinalIgnoreCase)) token = (value ?? string.Empty).Trim();
            }
            fromDb = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSettings] Could not read ai_service settings ({ex.GetType().Name}: {ex.Message}); falling back to environment variables.");
        }

#if DEBUG
        string envUrl = (Environment.GetEnvironmentVariable("AI_SERVICE_URL") ?? string.Empty).Trim();
        url = envUrl.Length > 0 ? envUrl : DebugLocalAiServiceUrl;
        string envToken = (Environment.GetEnvironmentVariable("AI_SERVICE_TOKEN") ?? string.Empty).Trim();
        if (envToken.Length > 0) token = envToken;
        AppLogger.Info($"[AiSettings] Debug mode routing ai_service to {url}");
#endif
        if (url.Length == 0)
            url = (Environment.GetEnvironmentVariable("AI_SERVICE_URL") ?? string.Empty).Trim();
        if (url.Length == 0)
            url = DefaultAiServiceUrl;
        if (token.Length == 0)
            token = (Environment.GetEnvironmentVariable("AI_SERVICE_TOKEN") ?? string.Empty).Trim();
        if (token.Length == 0)
            token = GetGatekeeperConfig().ServiceToken;

        var result = (InternalEndpoints.UpgradeUrlIfTrusted(url.TrimEnd('/')), token);
        if (fromDb || token.Length > 0)
        {
            lock (_cacheLock) _cachedAiService = result;
        }
        return result;
    }

    public static void ClearCache()
    {
        lock (_cacheLock) { _cachedGemini = null; _cachedFallbackModels = null; _cachedLiteModel = null; _cachedGatekeeper = null; _cachedAiService = null; }
    }
}
