namespace SKSB_App.Core.Integration.Files;

using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

public static class ProjectFileClient
{
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(120) };
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

    private static string BaseUrl => $"http://{PostgreSqlService.ActiveHost}:5000/api/project-files";

    private static HttpRequestMessage NewRequest(HttpMethod method, string url)
    {
        var req = new HttpRequestMessage(method, url);
#if DEBUG
        req.Headers.Add("X-SKSB-Env", "debug");
#endif
        return req;
    }

    private static async Task EnsureSuccessAsync(HttpResponseMessage resp, string action)
    {
        if (resp.IsSuccessStatusCode) return;
        string body = string.Empty;
        try { body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false); } catch { }
        throw new InvalidOperationException($"File server {action} failed ({(int)resp.StatusCode} {resp.ReasonPhrase}): {body}");
    }

    private static async Task<ProjectFileRecord> ReadRecordAsync(HttpResponseMessage resp, string action)
    {
        await EnsureSuccessAsync(resp, action).ConfigureAwait(false);
        var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
        return JsonSerializer.Deserialize<ProjectFileRecord>(json, _json)
            ?? throw new InvalidOperationException($"File server {action} returned an empty response.");
    }

    private static string GetContentType(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".pdf" => "application/pdf",
        ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xlsm" => "application/vnd.ms-excel.sheet.macroEnabled.12",
        ".xls" => "application/vnd.ms-excel",
        ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".doc" => "application/msword",
        ".jpg" or ".jpeg" => "image/jpeg",
        ".png" => "image/png",
        ".webp" => "image/webp",
        _ => "application/octet-stream"
    };

    public static async Task<Dictionary<string, Dictionary<string, int>>> GetFileCountsAsync(CancellationToken ct = default)
    {
        var result = new Dictionary<string, Dictionary<string, int>>(StringComparer.OrdinalIgnoreCase);
        if (ServerEnvironment.IsOffline) return result;

        try
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(5));
            using var req = NewRequest(HttpMethod.Get, $"{BaseUrl}/counts");
            using var resp = await _http.SendAsync(req, cts.Token).ConfigureAwait(false);
            await EnsureSuccessAsync(resp, "counts").ConfigureAwait(false);
            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var raw = JsonSerializer.Deserialize<Dictionary<string, Dictionary<string, int>>>(json, _json);
            if (raw != null)
                foreach (var (proj, cats) in raw)
                    result[proj] = new Dictionary<string, int>(cats ?? new(), StringComparer.OrdinalIgnoreCase);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"Project file counts unavailable: {ex.Message}");
            return new Dictionary<string, Dictionary<string, int>>(StringComparer.OrdinalIgnoreCase);
        }
        return result;
    }

    public static async Task<Dictionary<string, int>> GetFileCountsByDateAsync(string projectCode,
        string category = ProjectFileCategory.ClaimReceipt, CancellationToken ct = default)
    {
        var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        if (ServerEnvironment.IsOffline) return result;

        try
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(5));
            using var req = NewRequest(HttpMethod.Get,
                $"{BaseUrl}/counts-by-date?projectCode={Uri.EscapeDataString(projectCode)}&category={Uri.EscapeDataString(category)}");
            using var resp = await _http.SendAsync(req, cts.Token).ConfigureAwait(false);
            await EnsureSuccessAsync(resp, "counts-by-date").ConfigureAwait(false);
            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var raw = JsonSerializer.Deserialize<Dictionary<string, int>>(json, _json);
            if (raw != null)
                foreach (var (date, n) in raw) result[date] = n;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"Project file counts by date unavailable: {ex.Message}");
            return new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        }
        return result;
    }

    public static async Task<ProjectFolderLinkResult?> GetFolderLinkAsync(string projectCode, string? category = null, CancellationToken ct = default)
    {
        if (ServerEnvironment.IsOffline) return null;
        try
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(10));
            var url = $"{BaseUrl}/folder-link?projectCode={Uri.EscapeDataString(projectCode)}";
            if (!string.IsNullOrWhiteSpace(category)) url += $"&category={Uri.EscapeDataString(category)}";
            using var req = NewRequest(HttpMethod.Get, url);
            using var resp = await _http.SendAsync(req, cts.Token).ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                AppLogger.Warn($"Project folder link unavailable ({(int)resp.StatusCode} {resp.ReasonPhrase}).");
                return null;
            }
            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<ProjectFolderLinkResult>(json, _json);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"Project folder link unavailable: {ex.Message}");
            return null;
        }
    }

    public static async Task<ProjectStatusEvalResult?> ReEvaluateProjectStatusAsync(string projectCode, bool clearManualCancel = false, CancellationToken ct = default)
    {
        if (ServerEnvironment.IsOffline || string.IsNullOrWhiteSpace(projectCode)) return null;
        try
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(8));
            var url = $"http://{PostgreSqlService.ActiveHost}:5000/api/projects/{Uri.EscapeDataString(projectCode.Trim())}/re-evaluate-status";
            using var req = NewRequest(HttpMethod.Post, url);
            req.Content = new StringContent(JsonSerializer.Serialize(new { clearManualCancel }), System.Text.Encoding.UTF8, "application/json");
            using var resp = await _http.SendAsync(req, cts.Token).ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                AppLogger.Warn($"Project status re-evaluation failed for '{projectCode}' ({(int)resp.StatusCode} {resp.ReasonPhrase}).");
                return null;
            }
            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<ProjectStatusEvalResult>(json, _json);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"Project status re-evaluation failed for '{projectCode}': {ex.Message}");
            return null;
        }
    }

    public static async Task<ProjectFileRelocateResult?> RelocateProjectFilesAsync(string projectCode, string? oldProjectCode = null,
        string? oldCategory = null, DateOnly? oldStartDate = null, string? oldProjectName = null, CancellationToken ct = default)
    {
        if (ServerEnvironment.IsOffline) return null;
        try
        {
            using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/relocate");
            var body = new
            {
                projectCode,
                oldProjectCode,
                oldCategory,
                oldStartDate = oldStartDate?.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture),
                oldProjectName
            };
            req.Content = new StringContent(JsonSerializer.Serialize(body), System.Text.Encoding.UTF8, "application/json");
            using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
            await EnsureSuccessAsync(resp, "relocate").ConfigureAwait(false);
            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<ProjectFileRelocateResult>(json, _json);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"Project file relocate failed for '{projectCode}': {ex.Message}");
            return null;
        }
    }

    public static async Task<List<ProjectFileRecord>> ListFilesAsync(string projectCode, string? category = null,
        DateOnly? documentDate = null, CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        var url = $"{BaseUrl}?projectCode={Uri.EscapeDataString(projectCode)}";
        if (!string.IsNullOrWhiteSpace(category)) url += $"&category={Uri.EscapeDataString(category)}";
        if (documentDate.HasValue) url += $"&documentDate={documentDate.Value:yyyy-MM-dd}";

        using var req = NewRequest(HttpMethod.Get, url);
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        await EnsureSuccessAsync(resp, "list").ConfigureAwait(false);
        var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
        return JsonSerializer.Deserialize<List<ProjectFileRecord>>(json, _json) ?? new List<ProjectFileRecord>();
    }

    public static async Task<ProjectFileRecord> UploadFileAsync(string projectCode, string category, string localFilePath,
        string source = "Manual", string description = "", DateOnly? documentDate = null, CancellationToken ct = default)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("File upload is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();
        using var stream = new FileStream(localFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var form = new MultipartFormDataContent();
        var filePart = new StreamContent(stream);
        filePart.Headers.ContentType = new MediaTypeHeaderValue(GetContentType(localFilePath));
        form.Add(filePart, "file", Path.GetFileName(localFilePath));
        form.Add(new StringContent(projectCode), "projectCode");
        form.Add(new StringContent(category), "category");
        form.Add(new StringContent(source), "source");
        form.Add(new StringContent(AuthContext.ResolvedUsername), "uploadedBy");
        form.Add(new StringContent(Environment.MachineName), "uploadedMachine");
        form.Add(new StringContent(description ?? string.Empty), "description");
        if (documentDate.HasValue) form.Add(new StringContent(documentDate.Value.ToString("yyyy-MM-dd")), "documentDate");

        using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/upload");
        req.Content = form;
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadRecordAsync(resp, "upload").ConfigureAwait(false);
    }

    public static async Task<ProjectFileRecord> UpdateFileContentAsync(long fileId, string localFilePath, CancellationToken ct = default)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("File upload is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();
        using var stream = new FileStream(localFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var form = new MultipartFormDataContent();
        var filePart = new StreamContent(stream);
        filePart.Headers.ContentType = new MediaTypeHeaderValue(GetContentType(localFilePath));
        form.Add(filePart, "file", Path.GetFileName(localFilePath));
        form.Add(new StringContent(AuthContext.ResolvedUsername), "updatedBy");

        using var req = NewRequest(HttpMethod.Put, $"{BaseUrl}/{fileId}/content");
        req.Content = form;
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadRecordAsync(resp, "update").ConfigureAwait(false);
    }

    public static async Task DownloadFileToPathAsync(long fileId, string destinationPath, bool makeReadOnly = false, CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        var dir = Path.GetDirectoryName(destinationPath);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        if (File.Exists(destinationPath))
        {
            var attrs = File.GetAttributes(destinationPath);
            if ((attrs & FileAttributes.ReadOnly) != 0)
                File.SetAttributes(destinationPath, attrs & ~FileAttributes.ReadOnly);
        }

        var tmp = destinationPath + ".downloading";
        try
        {
            using var req = NewRequest(HttpMethod.Get, $"{BaseUrl}/{fileId}/download");
            using var resp = await _http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
            await EnsureSuccessAsync(resp, "download").ConfigureAwait(false);
            using (var src = await resp.Content.ReadAsStreamAsync(ct).ConfigureAwait(false))
            using (var dst = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None))
                await src.CopyToAsync(dst, ct).ConfigureAwait(false);

            File.Move(tmp, destinationPath, overwrite: true);
        }
        catch
        {
            try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            throw;
        }

        if (makeReadOnly)
            File.SetAttributes(destinationPath, File.GetAttributes(destinationPath) | FileAttributes.ReadOnly);
    }
}
