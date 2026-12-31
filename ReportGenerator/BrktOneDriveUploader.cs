namespace SKSB_App.ReportGenerator;

using System.Diagnostics;
using System.Globalization;
using Npgsql;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;

/// <summary>Uploads exported BRKT PDFs (03_Reports) and Penyata .xlsm (05_Claims) to the project's OneDrive folder.</summary>
public static class BrktOneDriveUploader
{
    public static async Task<(bool Ok, string? RelativePath, string? Error)> UploadExportAsync(
        BrktFormRecord record, string localPath, string subFolder)
    {
        try
        {
            if (ServerEnvironment.IsOffline) return (false, null, "Server is offline.");
            if (AuthContext.IsCurrentWorkbookReadOnly) return (false, null, "File upload is disabled in Read-Only mode.");
            if (!File.Exists(localPath)) return (false, null, "Export file not found.");

            var date = record.TarikhKerja ?? DateTime.Today;
            string? baseFolder = null;
            var proj = await Task.Run(() => LookupProject(record)).ConfigureAwait(true);
            if (proj != null)
            {
                var resp = await FileTreeClient.EnsureFolderAsync(new FileTreeEnsureFolderRequest
                {
                    Manager = "project",
                    ProjectCode = proj.Value.Id,
                    EntityId = proj.Value.Id,
                    StartDate = proj.Value.Start?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                    ProjectName = proj.Value.Name
                }).ConfigureAwait(true);
                if (resp != null && !string.IsNullOrWhiteSpace(resp.RelativeFolder))
                    baseFolder = resp.RelativeFolder.TrimEnd('/', '\\') + "/" + subFolder.Trim('/', '\\');
            }
            baseFolder ??= $"BRKT_Exports/{date:yyyy}/{date:yyyy-MM}";

            var name = Path.GetFileName(localPath);
            var res = await FileTreeClient.UploadFilesAsync("project", new[] { (localPath, name) },
                targetFolder: baseFolder, autoEvaluate: false, replaceExisting: true).ConfigureAwait(true);

            var rel = res.Items?.FirstOrDefault(i => !string.IsNullOrWhiteSpace(i.RelativePath))?.RelativePath;
            if ((res.UploadedCount > 0 || res.SkippedCount > 0) && !string.IsNullOrWhiteSpace(rel))
                return (true, rel, null);
            var reason = res.Failures.FirstOrDefault()?.Reason ?? "Upload returned no files.";
            return (false, null, reason);
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktOneDriveUploader.Upload", ex);
            return (false, null, ex.Message);
        }
    }

    public static async Task OpenInOneDriveAsync(string relativePath, Form owner)
    {
        try
        {
            var link = await FileTreeClient.GetOneDriveLinkAsync(relativePath).ConfigureAwait(true);
            if (!string.IsNullOrWhiteSpace(link?.OneDriveUrl))
                Process.Start(new ProcessStartInfo(link!.OneDriveUrl) { UseShellExecute = true });
            else
                MessageBox.Show(owner, "OneDrive link is not available yet.", "OneDrive", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            Logger.LogException("BrktOneDriveUploader.Open", ex);
            if (!owner.IsDisposed)
                MessageBox.Show(owner, "Could not open OneDrive link:\n" + ex.Message, "OneDrive", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static (string Id, string Name, DateTime? Start)? LookupProject(BrktFormRecord r)
    {
        var keys = new[] { r.ProjectId, r.AktivitiId }
            .Where(k => !string.IsNullOrWhiteSpace(k)).Select(k => k!.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (keys.Count == 0) return null;
        try
        {
            using var conn = new NpgsqlConnection(PostgreSqlService.DefaultConnectionString);
            conn.Open();
            foreach (var k in keys)
            {
                using var cmd = new NpgsqlCommand(
                    "SELECT project_id, COALESCE(project_name,''), start_date FROM public.project_master " +
                    "WHERE UPPER(TRIM(project_id)) = UPPER(TRIM(@code)) OR UPPER(TRIM(COALESCE(sql_account_project_code,''))) = UPPER(TRIM(@code)) LIMIT 1", conn);
                cmd.Parameters.AddWithValue("code", k);
                using var rd = cmd.ExecuteReader();
                if (rd.Read())
                    return (rd.GetString(0).Trim(), rd.GetString(1), rd.IsDBNull(2) ? null : rd.GetDateTime(2));
            }
        }
        catch (Exception ex) { Logger.LogException("BrktOneDriveUploader.LookupProject", ex); }
        return null;
    }
}
