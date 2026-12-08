namespace SKSB_App.Core.Integration.Auth;

using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using SKSB_App.Core.Localization;

/// <summary>DPAPI (CurrentUser) protected storage for the active session and the offline auth cache.</summary>
public static class AuthSessionStore
{
    public const string OfflineCacheFileName = "auth_cache.dat";
    public const string ActiveSessionFileName = "auth_session.dat";
    public const string DailyAuthFileName = "auth_daily.dat";
    public const string LastUsernameFileName = "last_username.txt";

    private static readonly object _ioLock = new();
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };
    private static readonly byte[] _entropy = Encoding.UTF8.GetBytes("SKSB_App.Auth.v1");

    private static string DataDir => UserPreferences.DirectoryPath;

    // =========================================================================
    // 1. PUBLIC API
    // =========================================================================
    public static void SaveOfflineCache(AuthSessionSnapshot session)
    {
        if (session == null || session.IsAdmin) return;
        var profile = new CachedAuthProfile { Session = session, CachedAtUtc = DateTime.UtcNow };
        WriteProtected(Path.Combine(DataDir, OfflineCacheFileName), JsonSerializer.Serialize(profile, _json));
    }

    public static AuthSessionSnapshot? LoadOfflineCache(string expectedMachineGuid)
    {
        string? json = ReadProtected(Path.Combine(DataDir, OfflineCacheFileName));
        if (json == null) return null;
        try
        {
            var profile = JsonSerializer.Deserialize<CachedAuthProfile>(json, _json);
            var s = profile?.Session;
            if (s == null || s.IsAdmin || string.IsNullOrWhiteSpace(s.Username)) return null;
            if (!string.Equals(s.MachineGuid, expectedMachineGuid, StringComparison.OrdinalIgnoreCase)) return null;
            s.IsOfflineSession = true;
            return s;
        }
        catch { return null; }
    }

    public static void SaveActiveSession(AuthSessionSnapshot? session)
    {
        string path = Path.Combine(DataDir, ActiveSessionFileName);
        if (session == null)
        {
            try { lock (_ioLock) { if (File.Exists(path)) File.Delete(path); } } catch { }
            return;
        }
        WriteProtected(path, JsonSerializer.Serialize(session, _json));
        SaveLastUsername(session.Username);
    }

    /// <summary>Remembers the last signed-in username (plain text; not a secret) to pre-fill the login dialog.</summary>
    public static void SaveLastUsername(string? username)
    {
        if (string.IsNullOrWhiteSpace(username)) return;
        try
        {
            lock (_ioLock)
            {
                Directory.CreateDirectory(DataDir);
                File.WriteAllText(Path.Combine(DataDir, LastUsernameFileName), username.Trim());
            }
        }
        catch { }
    }

    public static string? LoadLastUsername()
    {
        try
        {
            string path = Path.Combine(DataDir, LastUsernameFileName);
            lock (_ioLock)
            {
                if (!File.Exists(path)) return null;
                string s = File.ReadAllText(path).Trim();
                return s.Length == 0 ? null : s;
            }
        }
        catch { return null; }
    }

    public static AuthSessionSnapshot? LoadActiveSession()
    {
        string? json = ReadProtected(Path.Combine(DataDir, ActiveSessionFileName));
        if (json == null) return null;
        try { return JsonSerializer.Deserialize<AuthSessionSnapshot>(json, _json); }
        catch { return null; }
    }

    // =========================================================================
    // 1b. DAILY PASSWORD AUTH (forces one password entry per local calendar day)
    // =========================================================================
    private sealed class DailyPasswordAuthRecord
    {
        public string MachineGuid { get; set; } = string.Empty;
        public int UserId { get; set; }
        public string LocalDate { get; set; } = string.Empty;
    }

    public static void RecordDailyPasswordAuth(string machineGuid, int userId, DateOnly? localDate = null)
    {
        if (string.IsNullOrWhiteSpace(machineGuid) || userId <= 0) return;
        var rec = new DailyPasswordAuthRecord
        {
            MachineGuid = machineGuid,
            UserId = userId,
            LocalDate = (localDate ?? DateOnly.FromDateTime(DateTime.Today)).ToString("yyyy-MM-dd")
        };
        WriteProtected(Path.Combine(DataDir, DailyAuthFileName), JsonSerializer.Serialize(rec, _json));
    }

    public static bool HasValidDailyPasswordAuth(string expectedMachineGuid, int expectedUserId, DateOnly? today = null)
    {
        string? json = ReadProtected(Path.Combine(DataDir, DailyAuthFileName));
        if (json == null) return false;
        try
        {
            var rec = JsonSerializer.Deserialize<DailyPasswordAuthRecord>(json, _json);
            if (rec == null) return false;
            return string.Equals(rec.MachineGuid, expectedMachineGuid, StringComparison.OrdinalIgnoreCase)
                && rec.UserId == expectedUserId
                && rec.LocalDate == (today ?? DateOnly.FromDateTime(DateTime.Today)).ToString("yyyy-MM-dd");
        }
        catch { return false; }
    }

    public static void ClearDailyPasswordAuth()
    {
        string path = Path.Combine(DataDir, DailyAuthFileName);
        try { lock (_ioLock) { if (File.Exists(path)) File.Delete(path); } } catch { }
    }

    // =========================================================================
    // 2. FILE I/O
    // =========================================================================
    private static void WriteProtected(string path, string plaintext)
    {
        try
        {
            byte[]? enc = Protect(Encoding.UTF8.GetBytes(plaintext));
            if (enc == null) return;
            lock (_ioLock)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                File.WriteAllBytes(path, enc);
            }
        }
        catch { }
    }

    private static string? ReadProtected(string path)
    {
        try
        {
            byte[] raw;
            lock (_ioLock)
            {
                if (!File.Exists(path)) return null;
                raw = File.ReadAllBytes(path);
            }
            byte[]? dec = Unprotect(raw);
            return dec == null ? null : Encoding.UTF8.GetString(dec);
        }
        catch { return null; }
    }

    // =========================================================================
    // 3. DPAPI P/INVOKE
    // =========================================================================
    private const uint CRYPTPROTECT_UI_FORBIDDEN = 0x1;

    [StructLayout(LayoutKind.Sequential)]
    private struct DATA_BLOB
    {
        public int cbData;
        public IntPtr pbData;
    }

    [DllImport("crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool CryptProtectData(ref DATA_BLOB pDataIn, string? szDataDescr, ref DATA_BLOB pOptionalEntropy,
        IntPtr pvReserved, IntPtr pPromptStruct, uint dwFlags, out DATA_BLOB pDataOut);

    [DllImport("crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool CryptUnprotectData(ref DATA_BLOB pDataIn, IntPtr ppszDataDescr, ref DATA_BLOB pOptionalEntropy,
        IntPtr pvReserved, IntPtr pPromptStruct, uint dwFlags, out DATA_BLOB pDataOut);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr LocalFree(IntPtr hMem);

    private static byte[]? Protect(byte[] data) => Transform(data, protect: true);
    private static byte[]? Unprotect(byte[] data) => Transform(data, protect: false);

    private static byte[]? Transform(byte[] data, bool protect)
    {
        var inBlob = new DATA_BLOB();
        var entBlob = new DATA_BLOB();
        var outBlob = new DATA_BLOB();
        try
        {
            inBlob.cbData = data.Length;
            inBlob.pbData = Marshal.AllocHGlobal(data.Length);
            Marshal.Copy(data, 0, inBlob.pbData, data.Length);
            entBlob.cbData = _entropy.Length;
            entBlob.pbData = Marshal.AllocHGlobal(_entropy.Length);
            Marshal.Copy(_entropy, 0, entBlob.pbData, _entropy.Length);

            bool ok = protect
                ? CryptProtectData(ref inBlob, null, ref entBlob, IntPtr.Zero, IntPtr.Zero, CRYPTPROTECT_UI_FORBIDDEN, out outBlob)
                : CryptUnprotectData(ref inBlob, IntPtr.Zero, ref entBlob, IntPtr.Zero, IntPtr.Zero, CRYPTPROTECT_UI_FORBIDDEN, out outBlob);
            if (!ok) return null;

            byte[] result = new byte[outBlob.cbData];
            Marshal.Copy(outBlob.pbData, result, 0, outBlob.cbData);
            return result;
        }
        catch { return null; }
        finally
        {
            if (inBlob.pbData != IntPtr.Zero) Marshal.FreeHGlobal(inBlob.pbData);
            if (entBlob.pbData != IntPtr.Zero) Marshal.FreeHGlobal(entBlob.pbData);
            if (outBlob.pbData != IntPtr.Zero) LocalFree(outBlob.pbData);
        }
    }
}
