namespace SKSB_App.Core.Integration.Auth;

using System.Security.Cryptography;
using Dapper;
using Npgsql;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Integration.Database;

/// <summary>Roaming per-user custom template sync between <c>app.user_templates</c> and the local Templates\Custom folder.</summary>
public static class TemplateSyncService
{
    public static string SanitizeUsername(string? username)
    {
        string name = string.IsNullOrWhiteSpace(username) ? "_" : username.Trim();
        foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
        return name.Trim().TrimEnd('.').Length == 0 ? "_" : name.Trim().TrimEnd('.');
    }

    public static string GetUserTemplatesDirectory(string username) =>
        Path.Combine(FolderRegistry.Templates.GetPath(), "Custom", SanitizeUsername(username));

    public static string ComputeSha256(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant();

    private static NpgsqlConnection OpenConnection()
    {
        AuthRepository.EnsureSchema();
        ServerEnvironment.GuardConnection();
        var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.DefaultConnectionString) { Timeout = 5, CommandTimeout = 60 };
        var conn = new NpgsqlConnection(csb.ConnectionString);
        try { conn.Open(); }
        catch { conn.Dispose(); throw; }
        return conn;
    }

    /// <summary>Downloads missing / hash-mismatched templates for the user. Returns the number of files written.</summary>
    public static int SyncDownForUser(int userId, string username)
    {
        try
        {
            string dir = GetUserTemplatesDirectory(username);
            using var conn = OpenConnection();
            var rows = conn.Query<(string TemplateName, string Sha256)>(
                "SELECT template_name AS TemplateName, sha256 AS Sha256 FROM app.user_templates WHERE user_id = @userId", new { userId }).ToList();
            int written = 0;
            foreach (var (name, hash) in rows)
            {
                string safeName = Path.GetFileName(name);
                if (safeName.Length == 0) continue;
                string path = Path.Combine(dir, safeName);
                if (File.Exists(path) && ComputeSha256(File.ReadAllBytes(path)).Equals(hash, StringComparison.OrdinalIgnoreCase))
                    continue;
                byte[]? bytes = conn.ExecuteScalar<byte[]>(
                    "SELECT file_bytes FROM app.user_templates WHERE user_id = @userId AND template_name = @name", new { userId, name });
                if (bytes == null) continue;
                Directory.CreateDirectory(dir);
                File.WriteAllBytes(path, bytes);
                written++;
            }
            return written;
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
        {
            return 0;
        }
    }

    public static bool UploadTemplate(int userId, string templateFilePath)
    {
        try
        {
            if (!File.Exists(templateFilePath)) return false;
            byte[] bytes = File.ReadAllBytes(templateFilePath);
            using var conn = OpenConnection();
            conn.Execute(@"
                INSERT INTO app.user_templates (user_id, template_name, file_bytes, sha256, updated_machine)
                VALUES (@userId, @name, @bytes, @sha, @machine)
                ON CONFLICT (user_id, template_name) DO UPDATE SET file_bytes = EXCLUDED.file_bytes,
                    sha256 = EXCLUDED.sha256, updated_machine = EXCLUDED.updated_machine, updated_at = CURRENT_TIMESTAMP",
                new { userId, name = Path.GetFileName(templateFilePath), bytes, sha = ComputeSha256(bytes), machine = MachineIdentity.GetMachineName() });
            return true;
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
        {
            return false;
        }
    }

    public static void DeleteAllUserTemplates(int userId, string username)
    {
        try
        {
            string dir = GetUserTemplatesDirectory(username);
            if (Directory.Exists(dir))
            {
                foreach (string f in Directory.GetFiles(dir, "*.xltx"))
                    try { File.Delete(f); } catch { }
            }
        }
        catch { }

        try
        {
            using var conn = OpenConnection();
            conn.Execute("DELETE FROM app.user_templates WHERE user_id = @userId", new { userId });
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex)) { }
    }
}
