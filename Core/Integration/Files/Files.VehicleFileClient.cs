namespace SKSB_App.Core.Integration.Files;

public static class VehicleFileClient
{
    private static string BaseUrl => EntityFileHttp.BaseUrl("vehicle-files");

    public static Task<VehicleFileRecord> UploadFileAsync(string category, string localFilePath, string vehiclePlate = "",
        string source = "Manual", string description = "", DateOnly? documentDate = null, CancellationToken ct = default)
        => EntityFileHttp.UploadAsync<VehicleFileRecord>(BaseUrl, localFilePath,
            new[] { ("category", category), ("vehiclePlate", vehiclePlate ?? string.Empty) },
            source, description, documentDate, ct);

    public static Task<VehicleFileRecord> UpdateFileContentAsync(long fileId, string localFilePath, CancellationToken ct = default)
        => EntityFileHttp.UpdateContentAsync<VehicleFileRecord>(BaseUrl, fileId, localFilePath, ct);

    public static Task DownloadFileToPathAsync(long fileId, string destinationPath, bool makeReadOnly = false, CancellationToken ct = default)
        => EntityFileHttp.DownloadToPathAsync(BaseUrl, fileId, destinationPath, makeReadOnly, ct);
}
