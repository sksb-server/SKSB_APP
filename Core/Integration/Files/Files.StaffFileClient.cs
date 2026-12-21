namespace SKSB_App.Core.Integration.Files;

using System.Globalization;

/// <summary>HTTP client for the staff File Vault (<c>/api/staff-files</c>); mirrors <see cref="VehicleFileClient"/>.</summary>
public static class StaffFileClient
{
    private static string BaseUrl => EntityFileHttp.BaseUrl("staff-files");

    public static Task<StaffFileRecord> UploadFileAsync(string category, string localFilePath, long? staffId = null,
        string source = "Manual", string description = "", DateOnly? documentDate = null, CancellationToken ct = default)
        => EntityFileHttp.UploadAsync<StaffFileRecord>(BaseUrl, localFilePath,
            new[] { ("category", category), ("staffId", staffId is > 0 ? staffId.Value.ToString(CultureInfo.InvariantCulture) : string.Empty) },
            source, description, documentDate, ct);

    public static Task<StaffFileRecord> UpdateFileContentAsync(long fileId, string localFilePath, CancellationToken ct = default)
        => EntityFileHttp.UpdateContentAsync<StaffFileRecord>(BaseUrl, fileId, localFilePath, ct);

    public static Task DownloadFileToPathAsync(long fileId, string destinationPath, bool makeReadOnly = false, CancellationToken ct = default)
        => EntityFileHttp.DownloadToPathAsync(BaseUrl, fileId, destinationPath, makeReadOnly, ct);
}
