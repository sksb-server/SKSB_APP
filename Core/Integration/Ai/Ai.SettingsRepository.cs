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
    public const string DefaultGeminiModel = "gemini-4-hydrogen";
    private const string KeyApiKey = "gemini_api_key";
    private const string KeyModel = "gemini_model";

    private static readonly object _schemaLock = new();
    private static readonly object _cacheLock = new();
    private static bool _schemaEnsured;
    private static (string ApiKey, string Model)? _cachedGemini;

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

    public static void ClearCache()
    {
        lock (_cacheLock) _cachedGemini = null;
    }
}
