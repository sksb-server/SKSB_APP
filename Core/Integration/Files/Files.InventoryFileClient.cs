namespace SKSB_App.Core.Integration.Files;

using System.Net.Http;
using System.Text.Json;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;

/// <summary>HTTP client for the inventory File Vault (<c>/api/inventory-files</c>); mirrors <see cref="StaffFileClient"/>.</summary>
public static class InventoryFileClient
{
    private static string BaseUrl => EntityFileHttp.BaseUrl("inventory-files");

    public static async Task<List<InventoryFileRecord>> ListFilesAsync(string? entityType = null, string? entityId = null,
        string? category = null, CancellationToken ct = default)
    {
        ServerEnvironment.GuardConnection();
        var query = new List<string>();
        if (!string.IsNullOrWhiteSpace(entityType)) query.Add($"entityType={Uri.EscapeDataString(entityType)}");
        if (!string.IsNullOrWhiteSpace(entityId)) query.Add($"entityId={Uri.EscapeDataString(entityId)}");
        if (!string.IsNullOrWhiteSpace(category)) query.Add($"category={Uri.EscapeDataString(category)}");
        string url = query.Count > 0 ? $"{BaseUrl}?{string.Join("&", query)}" : BaseUrl;

        using var req = EntityFileHttp.NewRequest(HttpMethod.Get, url);
        using var resp = await EntityFileHttp.Http.SendAsync(req, ct).ConfigureAwait(false);
        await EntityFileHttp.EnsureSuccessAsync(resp, "list").ConfigureAwait(false);
        var json = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
        return JsonSerializer.Deserialize<List<InventoryFileRecord>>(json, EntityFileHttp.Json) ?? new List<InventoryFileRecord>();
    }

    public static Task<InventoryFileRecord> UploadFileAsync(string entityType, string entityId, string category, string localFilePath,
        string source = "Manual", string description = "", DateOnly? documentDate = null, CancellationToken ct = default)
        => EntityFileHttp.UploadAsync<InventoryFileRecord>(BaseUrl, localFilePath,
            new[] { ("entityType", entityType), ("entityId", entityId), ("category", category) },
            source, description, documentDate, ct);

    public static Task DownloadFileToPathAsync(long fileId, string destinationPath, bool makeReadOnly = false, CancellationToken ct = default)
        => EntityFileHttp.DownloadToPathAsync(BaseUrl, fileId, destinationPath, makeReadOnly, ct);

    public static async Task DeleteFileAsync(long fileId, CancellationToken ct = default)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) throw new UnauthorizedAccessException("File delete is disabled in Read-Only mode.");
        ServerEnvironment.GuardConnection();
        using var req = EntityFileHttp.NewRequest(HttpMethod.Delete, $"{BaseUrl}/{fileId}");
        using var resp = await EntityFileHttp.Http.SendAsync(req, ct).ConfigureAwait(false);
        await EntityFileHttp.EnsureSuccessAsync(resp, "delete").ConfigureAwait(false);
    }
}
