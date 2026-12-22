namespace SKSB_App.Core.Integration.Files;

using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

public static class FileTreeClient
{
    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromMinutes(5) };
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

    private static string BaseUrl => $"http://{PostgreSqlService.ActiveHost}:5000/api/file-tree";

    private static HttpRequestMessage NewRequest(HttpMethod method, string url)
    {
        var req = new HttpRequestMessage(method, url);
#if DEBUG
        req.Headers.Add("X-SKSB-Env", "debug");
#endif
        return req;
    }

    private static async Task AttachUserSignatureAsync(HttpRequestMessage req, CancellationToken ct)
    {
        var sigToken = await Ai.AiGatekeeperClient.TryGetCurrentSignedTokenAsync(ct).ConfigureAwait(false);
        if (!string.IsNullOrWhiteSpace(sigToken))
            req.Headers.TryAddWithoutValidation("X-User-Signature", sigToken);
    }

    private static async Task EnsureSuccessAsync(HttpResponseMessage resp, string action)
    {
        if (resp.IsSuccessStatusCode) return;
        string body = string.Empty;
        try { body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false); } catch { }
        throw new InvalidOperationException($"File tree {action} failed ({(int)resp.StatusCode} {resp.ReasonPhrase}): {body}");
    }

    private static async Task<T> ReadAsync<T>(HttpResponseMessage resp, string action) where T : new()
    {
        await EnsureSuccessAsync(resp, action).ConfigureAwait(false);
        var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
        return JsonSerializer.Deserialize<T>(json, _json) ?? new T();
    }

    private static StringContent JsonBody(object payload) =>
        new(JsonSerializer.Serialize(payload), System.Text.Encoding.UTF8, "application/json");

    public static async Task<FileTreeResponse> GetTreeAsync(string manager, bool refresh = true, bool includeDuplicates = false, CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        using var req = NewRequest(HttpMethod.Get,
            $"{BaseUrl}?manager={Uri.EscapeDataString(manager)}&refresh={(refresh ? "true" : "false")}"
            + (includeDuplicates ? "&includeDuplicates=true" : string.Empty));
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadAsync<FileTreeResponse>(resp, "tree").ConfigureAwait(false);
    }

    public static async Task<RestoreDuplicateResponse> RestoreDuplicateAsync(string manager, long dupId, CancellationToken ct = default)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("Restore is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();
        using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/restore-duplicate");
        req.Content = JsonBody(new { manager, dupId, requestedBy = Environment.UserName });
        await AttachUserSignatureAsync(req, ct).ConfigureAwait(false);
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadAsync<RestoreDuplicateResponse>(resp, "restore-duplicate").ConfigureAwait(false);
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

    public static async Task<FileTreeUploadResponse> UploadFilesAsync(string manager,
        IReadOnlyList<(string LocalPath, string RelativePath)> files, string? targetFolder = null,
        bool autoEvaluate = true, CancellationToken ct = default, bool replaceExisting = false)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("File upload is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();

        const int MaxBatchFiles = 20;
        const long MaxBatchBytes = 80L * 1024 * 1024;
        const long MaxSingleFileBytes = 240L * 1024 * 1024;
        var unsupported = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".rar", ".7z", ".tar", ".gz", ".bz2", ".xz" };

        var merged = new FileTreeUploadResponse();
        int attempts = 0, networkFailures = 0;

        // Pre-check candidates
        var candidates = new List<(string Local, string Rel, long Len)>();
        foreach (var (localPath, relativePath) in files)
        {
            string name = relativePath ?? Path.GetFileName(localPath);
            try
            {
                if (!File.Exists(localPath)) { merged.Failures.Add(new() { FileName = name, Reason = "File not found." }); continue; }
                long len = new FileInfo(localPath).Length;
                if (len <= 0) { merged.Failures.Add(new() { FileName = name, Reason = "File is empty (0 bytes)." }); continue; }
                if (len > MaxSingleFileBytes) { merged.Failures.Add(new() { FileName = name, Reason = "File exceeds 240 MB upload limit." }); continue; }
                if (unsupported.Contains(Path.GetExtension(localPath)))
                {
                    merged.Failures.Add(new() { FileName = name, Reason = "Unsupported archive format (.rar/.7z). Extract first or use .zip." });
                    continue;
                }
                candidates.Add((localPath, name, len));
            }
            catch (Exception ex)
            {
                merged.Failures.Add(new() { FileName = name, Reason = ex.Message });
            }
        }

        // Group by top-level folder (loose files are singleton groups) so project folders stay together when possible.
        static string? TopFolder(string rel)
        {
            int i = rel.IndexOf('/');
            return i > 0 ? rel[..i] : null;
        }
        var groups = candidates
            .Select((c, idx) => (c, idx, key: TopFolder(c.Rel)))
            .GroupBy(x => x.key ?? ("#" + x.idx), StringComparer.OrdinalIgnoreCase)
            .OrderBy(g => g.Min(x => x.idx))
            .Select(g => g.OrderBy(x => x.idx).Select(x => x.c).ToList())
            .ToList();

        var chunks = new List<List<(string Local, string Rel, long Len)>>();
        var cur = new List<(string Local, string Rel, long Len)>();
        long curBytes = 0;
        void Flush() { if (cur.Count > 0) { chunks.Add(cur); cur = new(); curBytes = 0; } }
        foreach (var g in groups)
        {
            long gBytes = g.Sum(x => x.Len);
            if (cur.Count + g.Count > MaxBatchFiles || curBytes + gBytes > MaxBatchBytes) Flush();
            foreach (var f in g)
            {
                if (cur.Count > 0 && (cur.Count + 1 > MaxBatchFiles || curBytes + f.Len > MaxBatchBytes)) Flush();
                cur.Add(f);
                curBytes += f.Len;
                if (f.Len > MaxBatchBytes) Flush();
            }
        }
        Flush();

        async Task<FileTreeUploadResponse> SendChunkAsync(List<(string Local, string Rel, long Len)> chunk)
        {
            var streams = new List<FileStream>();
            try
            {
                using var form = new MultipartFormDataContent();
                int added = 0;
                foreach (var f in chunk)
                {
                    try
                    {
                        var stream = new FileStream(f.Local, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                        streams.Add(stream);
                        var part = new StreamContent(stream);
                        part.Headers.ContentType = new MediaTypeHeaderValue(GetContentType(f.Local));
                        form.Add(part, "files", Path.GetFileName(f.Local));
                        form.Add(new StringContent(f.Rel), "relativePaths");
                        added++;
                    }
                    catch (Exception ex)
                    {
                        AppLogger.Warn($"[FileTree] Cannot open '{f.Local}': {ex.Message}");
                        merged.Failures.Add(new() { FileName = f.Rel, Reason = ex.Message });
                    }
                }
                if (added == 0) return new FileTreeUploadResponse();
                form.Add(new StringContent(manager), "manager");
                form.Add(new StringContent(targetFolder ?? string.Empty), "targetFolder");
                form.Add(new StringContent(AuthContext.ResolvedUsername), "uploadedBy");
                form.Add(new StringContent(Environment.MachineName), "uploadedMachine");
                form.Add(new StringContent(autoEvaluate ? "true" : "false"), "autoEvaluate");
                if (replaceExisting) form.Add(new StringContent("true"), "replaceExisting");

                attempts++;
                using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/upload");
                req.Content = form;
                await AttachUserSignatureAsync(req, ct).ConfigureAwait(false);
                using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
                return await ReadAsync<FileTreeUploadResponse>(resp, "upload").ConfigureAwait(false);
            }
            finally
            {
                foreach (var s in streams) s.Dispose();
            }
        }

        async Task TrySendAsync(List<(string Local, string Rel, long Len)> chunk)
        {
            try
            {
                var r = await SendChunkAsync(chunk).ConfigureAwait(false);
                merged.UploadedCount += r.UploadedCount;
                merged.QueuedForEvalCount += r.QueuedForEvalCount;
                merged.Items.AddRange(r.Items);
                merged.Failures.AddRange(r.Failures);
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
            catch (Exception ex)
            {
                if (ex is HttpRequestException || ex is TaskCanceledException) networkFailures++;
                if (chunk.Count == 1)
                {
                    AppLogger.Warn($"[FileTree] Upload of '{chunk[0].Rel}' failed: {ex.Message}");
                    merged.Failures.Add(new() { FileName = chunk[0].Rel, Reason = ex.Message });
                    return;
                }
                AppLogger.Warn($"[FileTree] Batch upload of {chunk.Count} files failed ({ex.Message}); retrying one-by-one.");
                foreach (var f in chunk)
                    await TrySendAsync(new() { f }).ConfigureAwait(false);
            }
        }

        foreach (var chunk in chunks)
        {
            ct.ThrowIfCancellationRequested();
            await TrySendAsync(chunk).ConfigureAwait(false);
        }

        merged.SkippedCount = merged.Failures.Count;
        if (files.Count > 0 && merged.UploadedCount == 0 && attempts > 0 && networkFailures >= attempts)
            throw new HttpRequestException("File server is unreachable. " + (merged.Failures.Count > 0 ? merged.Failures[^1].Reason : string.Empty));
        return merged;
    }

    public static async Task<FileTreeEnsureFolderResponse?> EnsureFolderAsync(FileTreeEnsureFolderRequest request, CancellationToken ct = default)
    {
        if (ServerEnvironment.IsOffline) return null;
        try
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(10));
            using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/ensure-folder");
            req.Content = JsonBody(request);
            using var resp = await _http.SendAsync(req, cts.Token).ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                AppLogger.Warn($"File tree ensure-folder failed ({(int)resp.StatusCode} {resp.ReasonPhrase}).");
                return null;
            }
            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<FileTreeEnsureFolderResponse>(json, _json);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"File tree ensure-folder unavailable: {ex.Message}");
            return null;
        }
    }

    public static async Task<FileTreeOneDriveLinkResponse?> GetOneDriveLinkAsync(string? relativePath, CancellationToken ct = default)
    {
        if (ServerEnvironment.IsOffline) return null;
        try
        {
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(30));
            using var req = NewRequest(HttpMethod.Get, $"{BaseUrl}/onedrive-link?relativePath={Uri.EscapeDataString(relativePath ?? string.Empty)}");
            using var resp = await _http.SendAsync(req, cts.Token).ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                AppLogger.Warn($"File tree onedrive-link failed ({(int)resp.StatusCode} {resp.ReasonPhrase}).");
                return null;
            }
            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            return JsonSerializer.Deserialize<FileTreeOneDriveLinkResponse>(json, _json);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"File tree onedrive-link unavailable: {ex.Message}");
            return null;
        }
    }

    public static async Task<FileTreeEvaluateResponse> EvaluateAsync(string manager, IEnumerable<long>? fileIds = null,
        IEnumerable<string>? relativePaths = null, bool force = true, CancellationToken ct = default)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("AI evaluation is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();
        var body = new FileTreeEvaluateRequest
        {
            Manager = manager,
            FileIds = fileIds?.ToList(),
            RelativePaths = relativePaths?.ToList(),
            RequestedBy = AuthContext.ResolvedUsername,
            Force = force
        };
        using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/evaluate");
        req.Content = JsonBody(body);
        await AttachUserSignatureAsync(req, ct).ConfigureAwait(false);
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadAsync<FileTreeEvaluateResponse>(resp, "evaluate").ConfigureAwait(false);
    }

    public static async Task<List<FileTreeAssignTargetDto>> GetAssignTargetsAsync(string manager, CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        using var req = NewRequest(HttpMethod.Get, $"{BaseUrl}/assign-targets?manager={Uri.EscapeDataString(manager)}");
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadAsync<List<FileTreeAssignTargetDto>>(resp, "assign-targets").ConfigureAwait(false);
    }

    public static async Task<FileTreeAssignResponse> AssignFileAsync(string manager, long? fileId, string relativePath, string targetId, CancellationToken ct = default)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("Assigning files is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();
        var body = new FileTreeAssignRequest
        {
            Manager = manager,
            FileId = fileId,
            RelativePath = relativePath ?? string.Empty,
            TargetId = targetId,
            AssignedBy = AuthContext.ResolvedUsername
        };
        using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/assign");
        req.Content = JsonBody(body);
        await AttachUserSignatureAsync(req, ct).ConfigureAwait(false);
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadAsync<FileTreeAssignResponse>(resp, "assign").ConfigureAwait(false);
    }

    public static async Task<FileTreeStatusResponse> GetStatusAsync(string manager, CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
        cts.CancelAfter(TimeSpan.FromSeconds(10));
        using var req = NewRequest(HttpMethod.Get, $"{BaseUrl}/status?manager={Uri.EscapeDataString(manager)}");
        using var resp = await _http.SendAsync(req, cts.Token).ConfigureAwait(false);
        return await ReadAsync<FileTreeStatusResponse>(resp, "status").ConfigureAwait(false);
    }

#if DEBUG
    public sealed class FileTreeMirrorDebugResponse
    {
        public bool LocalMirrored { get; set; }
        public int Files { get; set; }
        public int Directories { get; set; }
        public long DurationMs { get; set; }
        public int ClearedOneDriveCacheEntries { get; set; }
        public bool OneDriveSyncStarted { get; set; }
        public string? OneDriveError { get; set; }
        public string? Excluded { get; set; }
    }

    public static async Task<FileTreeMirrorDebugResponse> MirrorReleaseToDebugAsync(CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        using var req = NewRequest(HttpMethod.Post, $"{BaseUrl}/mirror-release-to-debug");
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        return await ReadAsync<FileTreeMirrorDebugResponse>(resp, "mirror-release-to-debug").ConfigureAwait(false);
    }
#endif

    public static async Task<string> DownloadToTempReadOnlyAsync(string relativePath, long? fileId = null, CancellationToken ct = default)
    {
        string safeRel = string.Join("_", relativePath.Split(Path.GetInvalidFileNameChars().Concat(new[] { '/', '\\' }).ToArray(),
            StringSplitOptions.RemoveEmptyEntries));
        string dir = Path.Combine(Path.GetTempPath(), "SKSB_FileTree_ReadOnly", fileId?.ToString() ?? Guid.NewGuid().ToString("N"));
        string dest = Path.Combine(dir, Path.GetFileName(relativePath.Replace('/', Path.DirectorySeparatorChar)) is { Length: > 0 } n ? n : safeRel);
        await DownloadToPathAsync(relativePath, dest, fileId, makeReadOnly: true, ct).ConfigureAwait(false);
        return dest;
    }

    public static async Task<byte[]> DownloadBytesAsync(string relativePath, CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        using var req = NewRequest(HttpMethod.Get, $"{BaseUrl}/download?relativePath={Uri.EscapeDataString(relativePath)}");
        using var resp = await _http.SendAsync(req, ct).ConfigureAwait(false);
        await EnsureSuccessAsync(resp, "download").ConfigureAwait(false);
        return await resp.Content.ReadAsByteArrayAsync(ct).ConfigureAwait(false);
    }

    public static async Task DownloadToPathAsync(string relativePath, string destinationPath, long? fileId = null,
        bool makeReadOnly = false, CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        string url = $"{BaseUrl}/download?relativePath={Uri.EscapeDataString(relativePath)}";
        if (fileId.HasValue) url += $"&fileId={fileId.Value}";

        string? dir = Path.GetDirectoryName(destinationPath);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        if (File.Exists(destinationPath))
        {
            var attrs = File.GetAttributes(destinationPath);
            if ((attrs & FileAttributes.ReadOnly) != 0) File.SetAttributes(destinationPath, attrs & ~FileAttributes.ReadOnly);
        }

        var tmp = destinationPath + ".downloading";
        try
        {
            using var req = NewRequest(HttpMethod.Get, url);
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

        if (makeReadOnly) File.SetAttributes(destinationPath, File.GetAttributes(destinationPath) | FileAttributes.ReadOnly);
    }
}
