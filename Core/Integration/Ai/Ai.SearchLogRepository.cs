namespace SKSB_App.Core.Integration.Ai;

using System.Reflection;
using System.Text;
using Dapper;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;

/// <summary>Best-effort PostgreSQL audit log of AI search turns (<c>app.ai_search_logs</c>). Never throws to callers.</summary>
public static class AiSearchLogRepository
{
    private static readonly object _schemaLock = new();
    private static bool _schemaEnsured;

    private static NpgsqlConnection OpenConnection()
    {
#if DEBUG
        if (ServerEnvironment.SimulateOffline)
            throw new TimeoutException("[Simulated Offline Mode Active] Connection to PostgreSQL server blocked by user switch.");
#endif
        ServerEnvironment.GuardConnection();
        var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.ReleaseConnectionString)
        {
            Timeout = 5,
            CommandTimeout = 15
        };
        var conn = new NpgsqlConnection(csb.ConnectionString);
        try { conn.Open(); }
        catch { conn.Dispose(); throw; }
        return conn;
    }

    public static void EnsureSchema()
    {
        if (_schemaEnsured) return;
        lock (_schemaLock)
        {
            if (_schemaEnsured) return;
            using Stream? stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("ai_search_logs_schema.sql");
            if (stream == null)
                throw new InvalidOperationException("Embedded resource 'ai_search_logs_schema.sql' not found.");
            using var reader = new StreamReader(stream, Encoding.UTF8);
            string sql = reader.ReadToEnd();

            using var conn = OpenConnection();
            conn.Execute(sql);
            _schemaEnsured = true;
        }
    }

    public static async Task TryLogTurnAsync(Guid sessionId, int turnIndex, int? userId, string? username, string surface,
        string userQuery, string? aiAnswer, string? toolsUsed, string? displayManager, bool success, string? errorMessage, int? durationMs)
    {
        if (ServerEnvironment.IsOffline) return;
#if DEBUG
        if (ServerEnvironment.SimulateOffline) return;
#endif
        try
        {
            EnsureSchema();
            using var conn = OpenConnection();
            await conn.ExecuteAsync(
                @"INSERT INTO app.ai_search_logs
                    (session_id, turn_index, user_id, username, surface, user_query, ai_answer, tools_used, display_manager, success, error_message, duration_ms)
                  VALUES
                    (@SessionId, @TurnIndex, @UserId, @Username, @Surface, @UserQuery, @AiAnswer, @ToolsUsed, @DisplayManager, @Success, @ErrorMessage, @DurationMs);",
                new
                {
                    SessionId = sessionId,
                    TurnIndex = turnIndex,
                    UserId = userId,
                    Username = username,
                    Surface = string.IsNullOrWhiteSpace(surface) ? "portal" : surface,
                    UserQuery = userQuery,
                    AiAnswer = aiAnswer,
                    ToolsUsed = toolsUsed,
                    DisplayManager = displayManager,
                    Success = success,
                    ErrorMessage = errorMessage,
                    DurationMs = durationMs
                }).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSearchLog] Could not log turn ({ex.GetType().Name}: {ex.Message})");
        }
    }
}
