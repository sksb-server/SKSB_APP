namespace SKSB_App.Core.Integration.Files;

using System.Globalization;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

// =========================================================================
// SHARED HTTP PLUMBING FOR STAFF / VEHICLE / PROJECT FILE VAULT CLIENTS
// =========================================================================
internal static class EntityFileHttp
{
    internal static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(120) };
    internal static readonly JsonSerializerOptions Json = new() { PropertyNameCaseInsensitive = true };

    /// <summary>Base URL of a file-vault route, e.g. <c>staff-files</c> -> <c>http://host:5000/api/staff-files</c>.</summary>
    internal static string BaseUrl(string route) => $"http://{PostgreSqlService.ActiveHost}:5000/api/{route}";

    internal static HttpRequestMessage NewRequest(HttpMethod method, string url)
    {
        var req = new HttpRequestMessage(method, url);
#if DEBUG
        req.Headers.Add("X-SKSB-Env", "debug");
#endif
        return req;
    }

    internal static async Task EnsureSuccessAsync(HttpResponseMessage resp, string action)
    {
        if (resp.IsSuccessStatusCode) return;
        string body = string.Empty;
        try { body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false); } catch { }
        throw new InvalidOperationException($"File server {action} failed ({(int)resp.StatusCode} {resp.ReasonPhrase}): {body}");
    }

    internal static async Task<T> ReadRecordAsync<T>(HttpResponseMessage resp, string action)
    {
        await EnsureSuccessAsync(resp, action).ConfigureAwait(false);
        var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
        return JsonSerializer.Deserialize<T>(json, Json)
            ?? throw new InvalidOperationException($"File server {action} returned an empty response.");
    }

    internal static string GetContentType(string path) => Path.GetExtension(path).ToLowerInvariant() switch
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

    private static void GuardUpload()
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("File upload is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();
    }

    private static void AddFilePart(MultipartFormDataContent form, Stream stream, string localFilePath)
    {
        var filePart = new StreamContent(stream);
        filePart.Headers.ContentType = new MediaTypeHeaderValue(GetContentType(localFilePath));
        form.Add(filePart, "file", Path.GetFileName(localFilePath));
    }

    /// <summary>POST <c>{baseUrl}/upload</c>. <paramref name="leadingFields"/> are added after the file (category + entity key, in server order).</summary>
    internal static async Task<T> UploadAsync<T>(string baseUrl, string localFilePath, IEnumerable<(string Name, string Value)> leadingFields,
        string source, string? description, DateOnly? documentDate, CancellationToken ct)
    {
        GuardUpload();
        using var stream = new FileStream(localFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var form = new MultipartFormDataContent();
        AddFilePart(form, stream, localFilePath);
        foreach (var (name, value) in leadingFields) form.Add(new StringContent(value ?? string.Empty), name);
        form.Add(new StringContent(source), "source");
        form.Add(new StringContent(AuthContext.ResolvedUsername), "uploadedBy");
        form.Add(new StringContent(Environment.MachineName), "uploadedMachine");
        form.Add(new StringContent(description ?? string.Empty), "description");
        if (documentDate.HasValue) form.Add(new StringContent(documentDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)), "documentDate");

        using var req = NewRequest(HttpMethod.Post, $"{baseUrl}/upload");
        req.Content = form;
        using var resp = await Http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadRecordAsync<T>(resp, "upload").ConfigureAwait(false);
    }

    /// <summary>PUT <c>{baseUrl}/{fileId}/content</c> replacing the stored file.</summary>
    internal static async Task<T> UpdateContentAsync<T>(string baseUrl, long fileId, string localFilePath, CancellationToken ct)
    {
        GuardUpload();
        using var stream = new FileStream(localFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var form = new MultipartFormDataContent();
        AddFilePart(form, stream, localFilePath);
        form.Add(new StringContent(AuthContext.ResolvedUsername), "updatedBy");

        using var req = NewRequest(HttpMethod.Put, $"{baseUrl}/{fileId}/content");
        req.Content = form;
        using var resp = await Http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadRecordAsync<T>(resp, "update").ConfigureAwait(false);
    }

    /// <summary>GET <c>{baseUrl}/{fileId}/download</c> to <paramref name="destinationPath"/> (temp file + atomic move).</summary>
    internal static async Task DownloadToPathAsync(string baseUrl, long fileId, string destinationPath, bool makeReadOnly, CancellationToken ct)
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
            using var req = NewRequest(HttpMethod.Get, $"{baseUrl}/{fileId}/download");
            using var resp = await Http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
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
