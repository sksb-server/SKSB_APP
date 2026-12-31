namespace SKSB_App.Core.Integration.Ai;

using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.TableSort;

/// <summary>
/// HTTP client for the shared <c>ai_service</c> (<c>POST /internal/ai/ask</c>, <c>/internal/ai/feedback</c>).
/// Never throws (except on caller cancellation); returns <c>null</c>/<c>false</c> on any failure so callers can fall back to the local path.
/// </summary>
public static class AiServiceClient
{
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(45) };

    private static readonly JsonSerializerOptions _json = new()
    {
        PropertyNameCaseInsensitive = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.Never
    };

    // =========================================================================
    // DTOs (snake_case, matches DMZ_Bots/shared/contracts.py)
    // =========================================================================
    private sealed class HistoryDto
    {
        [JsonPropertyName("role")] public string Role { get; set; } = "user";
        [JsonPropertyName("text")] public string Text { get; set; } = string.Empty;
    }

    private sealed class AskRequestDto
    {
        [JsonPropertyName("question")] public string Question { get; set; } = string.Empty;
        [JsonPropertyName("surface")] public string Surface { get; set; } = "portal";
        [JsonPropertyName("history")] public List<HistoryDto> History { get; set; } = new();
        [JsonPropertyName("active_workbook_context")] public string? ActiveWorkbookContext { get; set; }
        [JsonPropertyName("session_id")] public string? SessionId { get; set; }
        [JsonPropertyName("turn_index")] public int TurnIndex { get; set; }
        [JsonPropertyName("help_context")] public string? HelpContext { get; set; }
        [JsonPropertyName("recent_errors_context")] public string? RecentErrorsContext { get; set; }
        [JsonPropertyName("recent_activity_context")] public string? RecentActivityContext { get; set; }
        [JsonPropertyName("available_commands")] public List<CommandItemDto>? AvailableCommands { get; set; }
    }

    private sealed class CommandItemDto
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("label")] public string Label { get; set; } = string.Empty;
        [JsonPropertyName("manager")] public string Manager { get; set; } = string.Empty;
        [JsonPropertyName("tier")] public string Tier { get; set; } = "safe";
        [JsonPropertyName("description")] public string Description { get; set; } = string.Empty;
    }

    private sealed class CommandActionDto
    {
        [JsonPropertyName("command_id")] public string? CommandId { get; set; }
        [JsonPropertyName("label")] public string? Label { get; set; }
        [JsonPropertyName("manager_key")] public string? ManagerKey { get; set; }
        [JsonPropertyName("tier")] public string? Tier { get; set; }
        [JsonPropertyName("args")] public Dictionary<string, string>? Args { get; set; }
    }

    private sealed class SortByDto
    {
        [JsonPropertyName("column")] public string? Column { get; set; }
        [JsonPropertyName("dir")] public string? Dir { get; set; }
    }

    private sealed class SortDto
    {
        [JsonPropertyName("sheet")] public string? Sheet { get; set; }
        [JsonPropertyName("table")] public string? Table { get; set; }
        [JsonPropertyName("by")] public List<SortByDto>? By { get; set; }
    }

    private sealed class DisplayActionDto
    {
        [JsonPropertyName("manager")] public string? Manager { get; set; }
        [JsonPropertyName("project_ids")] public List<string>? ProjectIds { get; set; }
        [JsonPropertyName("target_date")] public string? TargetDate { get; set; }
        [JsonPropertyName("sort")] public SortDto? Sort { get; set; }
        [JsonPropertyName("hidden_columns")] public List<string>? HiddenColumns { get; set; }
        [JsonPropertyName("sheet")] public string? Sheet { get; set; }
        [JsonPropertyName("table")] public string? Table { get; set; }
    }

    private sealed class AskResponseDto
    {
        [JsonPropertyName("answer_text")] public string? AnswerText { get; set; }
        [JsonPropertyName("display_action")] public DisplayActionDto? DisplayAction { get; set; }
        [JsonPropertyName("tools_used")] public List<string>? ToolsUsed { get; set; }
        [JsonPropertyName("log_id")] public long? LogId { get; set; }
        [JsonPropertyName("used_ai")] public bool UsedAi { get; set; }
        [JsonPropertyName("error_message")] public string? ErrorMessage { get; set; }
        [JsonPropertyName("pending_action")] public PendingActionDto? PendingAction { get; set; }
        [JsonPropertyName("command_action")] public CommandActionDto? CommandAction { get; set; }
    }

    private sealed class PendingActionDto
    {
        [JsonPropertyName("action_type")] public string? ActionType { get; set; }
        [JsonPropertyName("manager_key")] public string? ManagerKey { get; set; }
        [JsonPropertyName("record_key")] public string? RecordKey { get; set; }
        [JsonPropertyName("mentioned_user_ids")] public List<int>? MentionedUserIds { get; set; }
        [JsonPropertyName("mentioned_names")] public List<string>? MentionedNames { get; set; }
        [JsonPropertyName("body")] public string? Body { get; set; }
        [JsonPropertyName("priority")] public string? Priority { get; set; }
        [JsonPropertyName("file_ids")] public List<long>? FileIds { get; set; }
        [JsonPropertyName("relative_paths")] public List<string>? RelativePaths { get; set; }
        [JsonPropertyName("watch_id")] public int? WatchId { get; set; }
        [JsonPropertyName("watch_sql")] public string? WatchSql { get; set; }
        [JsonPropertyName("watch_label")] public string? WatchLabel { get; set; }
        [JsonPropertyName("watch_channel")] public string? WatchChannel { get; set; }
        [JsonPropertyName("watch_mode")] public string? WatchMode { get; set; }
        [JsonPropertyName("watch_interval_minutes")] public int? WatchIntervalMinutes { get; set; }
        [JsonPropertyName("watch_expires_days")] public int? WatchExpiresDays { get; set; }
    }

    private sealed class CreateWatchRequestDto
    {
        [JsonPropertyName("label")] public string Label { get; set; } = string.Empty;
        [JsonPropertyName("query_sql")] public string QuerySql { get; set; } = string.Empty;
        [JsonPropertyName("channel")] public string Channel { get; set; } = string.Empty;
        [JsonPropertyName("mode")] public string Mode { get; set; } = string.Empty;
        [JsonPropertyName("interval_minutes")] public int? IntervalMinutes { get; set; }
        [JsonPropertyName("expires_days")] public int? ExpiresDays { get; set; }
    }

    private sealed class CreateWatchResponseDto
    {
        [JsonPropertyName("ok")] public bool Ok { get; set; }
        [JsonPropertyName("watch_id")] public int? WatchId { get; set; }
        [JsonPropertyName("baseline_count")] public int? BaselineCount { get; set; }
        [JsonPropertyName("message")] public string? Message { get; set; }
        [JsonPropertyName("error_message")] public string? ErrorMessage { get; set; }
        [JsonPropertyName("detail")] public string? Detail { get; set; }
    }

    private sealed class CancelWatchRequestDto
    {
        [JsonPropertyName("watch_id")] public int WatchId { get; set; }
    }

    private sealed class CancelWatchResponseDto
    {
        [JsonPropertyName("ok")] public bool Ok { get; set; }
        [JsonPropertyName("watch_id")] public int? WatchId { get; set; }
        [JsonPropertyName("message")] public string? Message { get; set; }
        [JsonPropertyName("error_message")] public string? ErrorMessage { get; set; }
        [JsonPropertyName("detail")] public string? Detail { get; set; }
    }

    private sealed class ReevaluateFilesRequestDto
    {
        [JsonPropertyName("manager_key")] public string ManagerKey { get; set; } = string.Empty;
        [JsonPropertyName("file_ids")] public List<long> FileIds { get; set; } = new();
        [JsonPropertyName("relative_paths")] public List<string> RelativePaths { get; set; } = new();
    }

    private sealed class ReevaluateFilesResponseDto
    {
        [JsonPropertyName("manager_key")] public string? ManagerKey { get; set; }
        [JsonPropertyName("queued_count")] public int QueuedCount { get; set; }
        [JsonPropertyName("message")] public string? Message { get; set; }
        [JsonPropertyName("detail")] public string? Detail { get; set; }
    }

    private sealed class PostCommentRequestDto
    {
        [JsonPropertyName("manager_key")] public string ManagerKey { get; set; } = string.Empty;
        [JsonPropertyName("body")] public string Body { get; set; } = string.Empty;
        [JsonPropertyName("record_key")] public string RecordKey { get; set; } = string.Empty;
        [JsonPropertyName("mentioned_user_ids")] public List<int> MentionedUserIds { get; set; } = new();
        [JsonPropertyName("priority")] public string Priority { get; set; } = "normal";
    }

    private sealed class PostCommentResponseDto
    {
        [JsonPropertyName("ok")] public bool Ok { get; set; } = true;
        [JsonPropertyName("notified_desktop_count")] public int NotifiedDesktop { get; set; }
        [JsonPropertyName("notified_telegram_count")] public int NotifiedTelegram { get; set; }
        [JsonPropertyName("error_message")] public string? ErrorMessage { get; set; }
        [JsonPropertyName("detail")] public string? Detail { get; set; }
    }

    private sealed class VpnIssueResponseDto
    {
        [JsonPropertyName("config_text")] public string ConfigText { get; set; } = string.Empty;
        [JsonPropertyName("filename")] public string Filename { get; set; } = string.Empty;
        [JsonPropertyName("peer_name")] public string PeerName { get; set; } = string.Empty;
        [JsonPropertyName("tunnel_ip")] public string TunnelIp { get; set; } = string.Empty;
        [JsonPropertyName("expires_at")] public string ExpiresAt { get; set; } = string.Empty;
        [JsonPropertyName("replaced_previous")] public bool ReplacedPrevious { get; set; }
        [JsonPropertyName("detail")] public string? Detail { get; set; }
    }

    private sealed class VpnRevokeResponseDto
    {
        [JsonPropertyName("revoked")] public bool Revoked { get; set; }
        [JsonPropertyName("peer_name")] public string? PeerName { get; set; }
        [JsonPropertyName("detail")] public string? Detail { get; set; }
    }

    private sealed class FeedbackDto
    {
        [JsonPropertyName("log_id")] public long LogId { get; set; }
        [JsonPropertyName("helpful")] public bool Helpful { get; set; }
    }

    // =========================================================================
    // Public API
    // =========================================================================
    public static async Task<AiSearchResult?> AskAsync(
        int userId, string question, string surface, IReadOnlyList<AiChatTurn>? history,
        string? activeWorkbookContext, Guid sessionId, int turnIndex, string? helpContext,
        CancellationToken ct = default, string? recentErrorsContext = null,
        IReadOnlyList<AiCommandItem>? availableCommands = null, string? recentActivityContext = null)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return null;
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return null;

            var dto = new AskRequestDto
            {
                Question = question,
                Surface = surface,
                ActiveWorkbookContext = activeWorkbookContext,
                SessionId = sessionId.ToString(),
                TurnIndex = turnIndex,
                HelpContext = helpContext,
                RecentErrorsContext = string.IsNullOrWhiteSpace(recentErrorsContext) ? null : recentErrorsContext,
                RecentActivityContext = string.IsNullOrWhiteSpace(recentActivityContext) ? null : recentActivityContext,
                AvailableCommands = availableCommands is { Count: > 0 }
                    ? availableCommands.Select(c => new CommandItemDto { Id = c.Id, Label = c.Label, Manager = c.Manager, Tier = c.Tier, Description = c.Description }).ToList()
                    : null
            };
            if (history != null)
                foreach (var t in history)
                    dto.History.Add(new HistoryDto
                    {
                        Role = string.Equals(t.Role, "assistant", StringComparison.OrdinalIgnoreCase) ? "assistant" : "user",
                        Text = t.Text ?? string.Empty
                    });

            using var req = BuildRequest(baseUrl + "/internal/ai/ask", token, userId, dto);
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                AppLogger.Warn($"[AiService] ask returned HTTP {(int)resp.StatusCode}; falling back to local AI.");
                return null;
            }

            string body = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            var r = JsonSerializer.Deserialize<AskResponseDto>(body, _json);
            return r == null ? null : Map(r);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] ask failed ({ex.GetType().Name}: {ex.Message}); falling back to local AI.");
            return null;
        }
    }

    public static async Task<bool> SendFeedbackAsync(int userId, long logId, bool helpful, CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return false;
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return false;

            using var req = BuildRequest(baseUrl + "/internal/ai/feedback", token, userId, new FeedbackDto { LogId = logId, Helpful = helpful });
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                AppLogger.Warn($"[AiService] feedback returned HTTP {(int)resp.StatusCode}.");
                return false;
            }
            return true;
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] feedback failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    public static async Task<(bool Ok, string Message)> PostCommentAsync(int userId, AiPendingAction action, CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return (false, "Offline.");
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return (false, "AI service is not configured.");

            var dto = new PostCommentRequestDto
            {
                ManagerKey = action.ManagerKey,
                Body = action.Body,
                RecordKey = action.RecordKey,
                MentionedUserIds = action.MentionedUserIds ?? new List<int>(),
                Priority = action.Priority
            };
            using var req = BuildRequest(baseUrl + "/internal/ai/post-comment", token, userId, dto);
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            string body = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            PostCommentResponseDto? r = null;
            try { r = JsonSerializer.Deserialize<PostCommentResponseDto>(body, _json); } catch { }
            if (!resp.IsSuccessStatusCode || r is { Ok: false })
            {
                string err = r?.ErrorMessage ?? r?.Detail ?? $"HTTP {(int)resp.StatusCode}";
                AppLogger.Warn($"[AiService] post-comment failed: {err}");
                return (false, err);
            }
            return (true, $"Comment posted ({r?.NotifiedDesktop ?? 0} desktop, {r?.NotifiedTelegram ?? 0} Telegram notified).");
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] post-comment failed ({ex.GetType().Name}: {ex.Message})");
            return (false, ex.Message);
        }
    }

    public static async Task<(bool Ok, string Message)> CreateWatchAsync(int userId, AiPendingAction action, CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return (false, "Offline.");
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return (false, "AI service is not configured.");

            var dto = new CreateWatchRequestDto
            {
                Label = action.WatchLabel ?? string.Empty,
                QuerySql = action.WatchSql ?? string.Empty,
                Channel = action.WatchChannel ?? string.Empty,
                Mode = action.WatchMode ?? string.Empty,
                IntervalMinutes = action.WatchIntervalMinutes,
                ExpiresDays = action.WatchExpiresDays
            };
            using var req = BuildRequest(baseUrl + "/internal/ai/create-watch", token, userId, dto);
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            string body = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            CreateWatchResponseDto? r = null;
            try { r = JsonSerializer.Deserialize<CreateWatchResponseDto>(body, _json); } catch { }
            if (!resp.IsSuccessStatusCode || r is { Ok: false })
            {
                string err = r?.ErrorMessage ?? r?.Detail ?? $"HTTP {(int)resp.StatusCode}";
                AppLogger.Warn($"[AiService] create-watch failed: {err}");
                return (false, err);
            }
            return (true, !string.IsNullOrWhiteSpace(r?.Message) ? r!.Message! : $"Alert #{r?.WatchId} enabled.");
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] create-watch failed ({ex.GetType().Name}: {ex.Message})");
            return (false, ex.Message);
        }
    }

    public static async Task<(bool Ok, string Message)> CancelWatchAsync(int userId, AiPendingAction action, CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return (false, "Offline.");
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return (false, "AI service is not configured.");
            if (action.WatchId is not int watchId) return (false, "Missing watch id.");

            var dto = new CancelWatchRequestDto { WatchId = watchId };
            using var req = BuildRequest(baseUrl + "/internal/ai/cancel-watch", token, userId, dto);
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            string body = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            CancelWatchResponseDto? r = null;
            try { r = JsonSerializer.Deserialize<CancelWatchResponseDto>(body, _json); } catch { }
            if (!resp.IsSuccessStatusCode || r is { Ok: false })
            {
                string err = r?.ErrorMessage ?? r?.Detail ?? $"HTTP {(int)resp.StatusCode}";
                AppLogger.Warn($"[AiService] cancel-watch failed: {err}");
                return (false, err);
            }
            return (true, !string.IsNullOrWhiteSpace(r?.Message) ? r!.Message! : $"Alert #{watchId} stopped.");
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] cancel-watch failed ({ex.GetType().Name}: {ex.Message})");
            return (false, ex.Message);
        }
    }

    public static async Task<(bool Ok, string Message, string? Filename, string? ConfigText)> IssueVpnAsync(int userId, CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return (false, "Offline.", null, null);
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return (false, "AI service is not configured.", null, null);

            using var req = BuildRequest(baseUrl + "/internal/ai/vpn/issue", token, userId, new { });
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            string body = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            VpnIssueResponseDto? r = null;
            try { r = JsonSerializer.Deserialize<VpnIssueResponseDto>(body, _json); } catch { }
            if (!resp.IsSuccessStatusCode || r == null || string.IsNullOrWhiteSpace(r.ConfigText))
            {
                string err = r?.Detail ?? $"HTTP {(int)resp.StatusCode}";
                AppLogger.Warn($"[AiService] vpn-issue failed: {err}");
                return (false, err, null, null);
            }
            return (true, $"VPN ready ({r.TunnelIp}, expires {r.ExpiresAt})" + (r.ReplacedPrevious ? " — previous lease replaced" : ""), r.Filename, r.ConfigText);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] vpn-issue failed ({ex.GetType().Name}: {ex.Message})");
            return (false, ex.Message, null, null);
        }
    }

    public static async Task<(bool Ok, string Message)> RevokeVpnAsync(int userId, CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return (false, "Offline.");
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return (false, "AI service is not configured.");

            using var req = BuildRequest(baseUrl + "/internal/ai/vpn/revoke", token, userId, new { });
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            string body = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            VpnRevokeResponseDto? r = null;
            try { r = JsonSerializer.Deserialize<VpnRevokeResponseDto>(body, _json); } catch { }
            if (!resp.IsSuccessStatusCode || r == null)
            {
                string err = r?.Detail ?? $"HTTP {(int)resp.StatusCode}";
                AppLogger.Warn($"[AiService] vpn-revoke failed: {err}");
                return (false, err);
            }
            return (true, r.Revoked ? "VPN lease revoked." : "No active VPN lease found.");
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] vpn-revoke failed ({ex.GetType().Name}: {ex.Message})");
            return (false, ex.Message);
        }
    }

    public static string? SaveVpnConfigToDownloads(string filename, string configText)
    {
        try
        {
            string name = Path.GetFileName(filename ?? string.Empty);
            if (string.IsNullOrWhiteSpace(name) || name == "." || name == ".." || name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) return null;
            if (!string.Equals(Path.GetExtension(name), ".conf", StringComparison.OrdinalIgnoreCase))
                name = Path.ChangeExtension(name, ".conf");
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
            if (!Directory.Exists(dir)) dir = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            if (string.IsNullOrWhiteSpace(dir)) return null;

            string stem = Path.GetFileNameWithoutExtension(name);
            string ext = Path.GetExtension(name);
            byte[] bytes = new UTF8Encoding(false).GetBytes(configText);
            for (int i = 0; i < 100; i++)
            {
                string candidate = i == 0 ? name : $"{stem} ({i}){ext}";
                string path = Path.Combine(dir, candidate);
                try
                {
                    using var fs = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                    fs.Write(bytes, 0, bytes.Length);
                    return path;
                }
                catch (IOException) when (File.Exists(path)) { }
            }
            return null;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] save vpn config failed ({ex.GetType().Name}: {ex.Message})");
            return null;
        }
    }

    public static async Task<(bool Ok, string Message)> ReevaluateFilesAsync(int userId, AiPendingAction action, CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return (false, "Offline.");
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return (false, "AI service is not configured.");

            var dto = new ReevaluateFilesRequestDto
            {
                ManagerKey = action.ManagerKey,
                FileIds = action.FileIds ?? new List<long>(),
                RelativePaths = action.RelativePaths ?? new List<string>()
            };
            using var req = BuildRequest(baseUrl + "/internal/ai-data/reevaluate-files", token, userId, dto);
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            string body = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            if (resp.StatusCode == System.Net.HttpStatusCode.Unauthorized || resp.StatusCode == System.Net.HttpStatusCode.Forbidden)
                return (false, "You do not have edit access to re-evaluate files in this manager.");
            ReevaluateFilesResponseDto? r = null;
            try { r = JsonSerializer.Deserialize<ReevaluateFilesResponseDto>(body, _json); } catch { }
            if (!resp.IsSuccessStatusCode)
            {
                string err = r?.Detail ?? r?.Message ?? $"HTTP {(int)resp.StatusCode}";
                AppLogger.Warn($"[AiService] reevaluate-files failed: {err}");
                return (false, err);
            }
            int queued = r?.QueuedCount ?? 0;
            return (true, string.IsNullOrWhiteSpace(r?.Message) ? $"Queued {queued} file(s) for AI re-evaluation." : r!.Message!);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] reevaluate-files failed ({ex.GetType().Name}: {ex.Message})");
            return (false, ex.Message);
        }
    }

    /// <summary>Posts via ai_service; if unavailable/failed and online, falls back to a direct <c>CommentsRepository.PostComment</c>.</summary>
    public static async Task<(bool Ok, string Message)> PostCommentWithFallbackAsync(int userId, AiPendingAction action)
    {
        var (ok, msg) = await PostCommentAsync(userId, action).ConfigureAwait(false);
        if (ok) return (true, msg);
        if (ServerEnvironment.IsOffline) return (false, msg);
        try
        {
            var anchor = new SKSB_App.Core.Integration.Comments.CommentAnchor();
            if (!string.IsNullOrWhiteSpace(action.RecordKey))
            {
                anchor.ScopeType = SKSB_App.Core.Integration.Comments.CommentScopes.Record;
                anchor.RecordKey = action.RecordKey;
                anchor.RecordLabel = action.RecordKey;
            }
            await Task.Run(() => SKSB_App.Core.Integration.Comments.CommentsRepository.PostComment(
                action.ManagerKey, anchor, userId, action.Body, null, action.MentionedUserIds)).ConfigureAwait(false);
            return (true, "Comment posted.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] fallback post-comment failed: {ex.Message}");
            return (false, ex.Message);
        }
    }

    private sealed class ClassifyResponseDto
    {
        [JsonPropertyName("manager_key")] public string? ManagerKey { get; set; }
        [JsonPropertyName("target_folder")] public string? TargetFolder { get; set; }
        [JsonPropertyName("entity_id")] public string? EntityId { get; set; }
        [JsonPropertyName("target_date")] public string? TargetDate { get; set; }
        [JsonPropertyName("summary")] public string? Summary { get; set; }
        [JsonPropertyName("used_ai")] public bool UsedAi { get; set; }
    }

    public static async Task<FileUploadClassification?> ClassifyFileAsync(int userId, string localFilePath, CancellationToken ct = default)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return null;
            if (string.IsNullOrWhiteSpace(localFilePath) || !File.Exists(localFilePath)) return null;
            if (new FileInfo(localFilePath).Length > 20L * 1024 * 1024) return null;
            var (baseUrl, token) = AiSettingsRepository.GetAiServiceConfig();
            if (string.IsNullOrWhiteSpace(baseUrl) || string.IsNullOrWhiteSpace(token)) return null;

            byte[] bytes = await File.ReadAllBytesAsync(localFilePath, ct).ConfigureAwait(false);
            using var form = new MultipartFormDataContent();
            var fileContent = new ByteArrayContent(bytes);
            fileContent.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue("application/octet-stream");
            form.Add(fileContent, "file", Path.GetFileName(localFilePath));

            using var req = new HttpRequestMessage(HttpMethod.Post, baseUrl + "/internal/ai/classify-file") { Content = form };
            req.Headers.TryAddWithoutValidation("X-Service-Token", token);
            req.Headers.TryAddWithoutValidation("X-App-User-Id", userId.ToString());

            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                AppLogger.Warn($"[AiService] classify-file returned HTTP {(int)resp.StatusCode}; falling back to local classification.");
                return null;
            }

            string body = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            var r = JsonSerializer.Deserialize<ClassifyResponseDto>(body, _json);
            if (r == null || string.IsNullOrWhiteSpace(r.ManagerKey)) return null;

            string? entityId = string.IsNullOrWhiteSpace(r.EntityId) ? null : r.EntityId.Trim();
            string? date = string.IsNullOrWhiteSpace(r.TargetDate) ? null : r.TargetDate.Trim();
            return new FileUploadClassification(r.ManagerKey.Trim().ToLowerInvariant(), r.TargetFolder?.Trim() ?? string.Empty,
                entityId, date, r.Summary ?? string.Empty, r.UsedAi);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiService] classify-file failed ({ex.GetType().Name}: {ex.Message}); falling back to local classification.");
            return null;
        }
    }

    // =========================================================================
    // Helpers
    // =========================================================================
    private static HttpRequestMessage BuildRequest(string url, string token, int userId, object payload)
    {
        var req = new HttpRequestMessage(HttpMethod.Post, url)
        {
            Content = new StringContent(JsonSerializer.Serialize(payload, payload.GetType(), _json), Encoding.UTF8, "application/json")
        };
        req.Headers.TryAddWithoutValidation("X-Service-Token", token);
        req.Headers.TryAddWithoutValidation("X-App-User-Id", userId.ToString());
        return req;
    }

    private static AiSearchResult Map(AskResponseDto r)
    {
        AiDisplayAction? action = null;
        var d = r.DisplayAction;
        if (d != null && !string.IsNullOrWhiteSpace(d.Manager))
        {
            AiSortSpec? sort = null;
            if (d.Sort?.By is { Count: > 0 } by)
            {
                var criteria = new List<TableSortCriterion>();
                foreach (var b in by)
                {
                    string col = (b.Column ?? string.Empty).Trim();
                    if (col.Length == 0) continue;
                    bool desc = string.Equals((b.Dir ?? "asc").Trim(), "desc", StringComparison.OrdinalIgnoreCase);
                    criteria.Add(new TableSortCriterion(col, desc ? SortDirection.Descending : SortDirection.Ascending));
                }
                if (criteria.Count > 0)
                {
                    string? sheet = d.Sort.Sheet?.Trim();
                    string? table = d.Sort.Table?.Trim();
                    sort = new AiSortSpec(string.IsNullOrEmpty(sheet) ? null : sheet, string.IsNullOrEmpty(table) ? null : table, criteria);
                }
            }
            string? date = string.IsNullOrWhiteSpace(d.TargetDate) ? null : d.TargetDate.Trim();
            var hidden = d.HiddenColumns?.Select(h => (h ?? string.Empty).Trim()).Where(h => h.Length > 0).ToList();
            string? targetSheet = string.IsNullOrWhiteSpace(d.Sheet) ? null : d.Sheet.Trim();
            string? targetTable = string.IsNullOrWhiteSpace(d.Table) ? null : d.Table.Trim();
            action = new AiDisplayAction(d.Manager.Trim().ToLowerInvariant(), d.ProjectIds ?? new List<string>(), date, null, sort,
                HiddenColumns: hidden is { Count: > 0 } ? hidden : null,
                TargetSheet: targetSheet, TargetTable: targetTable);
        }

        AiPendingAction? pending = null;
        var p = r.PendingAction;
        if (p != null && !string.IsNullOrWhiteSpace(p.ActionType))
            pending = new AiPendingAction(p.ActionType.Trim(), (p.ManagerKey ?? string.Empty).Trim().ToLowerInvariant(),
                p.RecordKey ?? string.Empty, p.MentionedUserIds ?? new List<int>(), p.MentionedNames ?? new List<string>(),
                p.Body ?? string.Empty, string.IsNullOrWhiteSpace(p.Priority) ? "normal" : p.Priority!,
                p.FileIds, p.RelativePaths, p.WatchId, p.WatchSql, p.WatchLabel, p.WatchChannel, p.WatchMode,
                p.WatchIntervalMinutes, p.WatchExpiresDays);

        AiCommandAction? command = null;
        var c = r.CommandAction;
        if (c != null && !string.IsNullOrWhiteSpace(c.CommandId))
            command = new AiCommandAction(c.CommandId.Trim(), c.Label ?? c.CommandId, (c.ManagerKey ?? string.Empty).Trim().ToLowerInvariant(),
                string.IsNullOrWhiteSpace(c.Tier) ? "confirm" : c.Tier.Trim().ToLowerInvariant(), c.Args);

        return new AiSearchResult(r.AnswerText ?? string.Empty, action, new List<GatekeeperQuickSearchHit>(),
            r.UsedAi, string.IsNullOrEmpty(r.ErrorMessage) ? null : r.ErrorMessage, r.LogId, pending, command);
    }
}
