namespace SKSB_App.Core.Integration.Files;

using System.Globalization;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

/// <summary>HTTP client for the staff File Vault (<c>/api/staff-files</c>); mirrors <see cref="VehicleFileClient"/>.</summary>
public static class StaffFileClient
{
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(120) };
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

    private static string BaseUrl => $"http://{PostgreSqlService.ActiveHost}:5000/api/staff-files";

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

    private static async Task<StaffFileRecord> ReadRecordAsync(HttpResponseMessage resp, string action)
    {
        await EnsureSuccessAsync(resp, action).ConfigureAwait(false);
        var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
        return JsonSerializer.Deserialize<StaffFileRecord>(json, _json)
            ?? throw new InvalidOperationException($"File server {action} returned an empty response.");
    }

    private static string GetContentType(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".pdf" => "application/pdf",
        ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xlsm" => "application/vnd.ms-excel.sheet.macroEnabled.12",
        ".xls" => "application/vnd.ms-excel",
        ".csv" => "text/csv",
        ".doc" => "application/msword",
        ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".jpg" or ".jpeg" => "image/jpeg",
        ".png" => "image/png",
        ".webp" => "image/webp",
        _ => "application/octet-stream"
    };

    public static async Task<StaffFileRecord> UploadFileAsync(string category, string localFilePath, long? staffId = null,
        string source = "Manual", string description = "", DateOnly? documentDate = null, CancellationToken ct = default)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("File upload is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();
        using var stream = new FileStream(localFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var form = new MultipartFormDataContent();
        var filePart = new StreamContent(stream);
        filePart.Headers.ContentType = new MediaTypeHeaderValue(GetContentType(localFilePath));
        form.Add(filePart, "file", Path.GetFileName(localFilePath));
        form.Add(new StringContent(category), "category");
        form.Add(new StringContent(staffId is > 0 ? staffId.Value.ToString(CultureInfo.InvariantCulture) : string.Empty), "staffId");
        form.Add(new StringContent(source), "source");
        form.Add(new StringContent(AuthContext.ResolvedUsername), "uploadedBy");
        form.Add(new StringContent(Environment.MachineName), "uploadedMachine");
        form.Add(new StringContent(description ?? string.Empty), "description");
        if (documentDate.HasValue) form.Add(new StringContent(documentDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)), "documentDate");

        using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/upload");
        req.Content = form;
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadRecordAsync(resp, "upload").ConfigureAwait(false);
    }

    public static async Task<StaffFileRecord> UpdateFileContentAsync(long fileId, string localFilePath, CancellationToken ct = default)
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
