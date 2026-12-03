namespace SKSB_App.Core.Integration.Auth;

using System.Text.Json.Serialization;

// =========================================================================
// ENUMS & MANAGER KEYS
// =========================================================================

public enum ManagerAccessLevel { None = 0, ReadOnly = 1, Edit = 2 }

public static class ManagerKeys
{
    public const string Schedule = "schedule";
    public const string Project = "project";
    public const string Staff = "staff";
    public const string Vehicle = "vehicle";
    public const string Claim = "claim";

    public static readonly string[] All = [Schedule, Project, Staff, Vehicle, Claim];

    public static string DisplayName(string key) => (key ?? string.Empty).Trim().ToLowerInvariant() switch
    {
        Schedule => "Schedule Manager",
        Project => "Project Manager",
        Staff => "Staff Manager",
        Vehicle => "Vehicle Manager",
        Claim => "Claim Manager",
        _ => key ?? string.Empty
    };

    /// <summary>Maps module names ("Schedule Manager", "ScheduleManager", "schedule") to a manager key; empty if unknown.</summary>
    public static string FromModuleName(string? moduleName)
    {
        if (string.IsNullOrWhiteSpace(moduleName)) return string.Empty;
        string n = moduleName.Replace(" ", "").Replace("-AddIn", "", StringComparison.OrdinalIgnoreCase)
            .Replace("Manager", "", StringComparison.OrdinalIgnoreCase).Trim().ToLowerInvariant();
        return All.Contains(n) ? n : string.Empty;
    }

    public static List<string> ParseFallbackCsv(string? csv)
    {
        var result = new List<string>();
        if (string.IsNullOrWhiteSpace(csv)) return result;
        foreach (string part in csv.Split([',', ';', '|'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            if (part.Equals("All", StringComparison.OrdinalIgnoreCase))
            {
                foreach (string k in All) if (!result.Contains(k)) result.Add(k);
                continue;
            }
            string key = FromModuleName(part);
            if (key.Length > 0 && !result.Contains(key)) result.Add(key);
        }
        return result;
    }

    public static string FormatFallbackCsv(IEnumerable<string> keys)
    {
        var set = new List<string>();
        foreach (string k in keys ?? [])
        {
            string key = FromModuleName(k);
            if (key.Length > 0 && !set.Contains(key)) set.Add(key);
        }
        return set.Count == All.Length ? "All" : string.Join(",", set.Select(DisplayName));
    }
}

// =========================================================================
// DB MODELS
// =========================================================================

public sealed class UserAccount
{
    public int UserId { get; set; }
    public long? StaffId { get; set; }
    public string Username { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public string? Email { get; set; }
    public string EmailNotifyMode { get; set; } = "daily_digest";
    public string FallbackManagers { get; set; } = string.Empty;
    public string? PasswordHash { get; set; }
    public bool IsAdmin { get; set; }
    public bool IsActive { get; set; } = true;
    public string? ErpUsername { get; set; }
    public bool MustChangePassword { get; set; }
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
    public DateTime? LastLoginAt { get; set; }
}

public sealed class UserPermissionRow
{
    public int UserId { get; set; }
    public string ManagerKey { get; set; } = string.Empty;
    public string AccessLevel { get; set; } = "none";
    public string UpdatedBy { get; set; } = string.Empty;
    public DateTime UpdatedAt { get; set; }
}

public sealed class AccessDelegation
{
    public long DelegationId { get; set; }
    public int FromUserId { get; set; }
    public int ToUserId { get; set; }
    public string? ManagerKey { get; set; }
    public string GrantedLevel { get; set; } = "edit";
    public DateTime StartsOn { get; set; }
    public DateTime EndsOn { get; set; }
    public string Reason { get; set; } = string.Empty;
    public DateTime? RevokedAt { get; set; }
    public string CreatedBy { get; set; } = string.Empty;
    public DateTime CreatedAt { get; set; }
}

public sealed class DeviceBinding
{
    public string MachineGuid { get; set; } = string.Empty;
    public string MachineName { get; set; } = string.Empty;
    public int DefaultUserId { get; set; }
    public string BoundBy { get; set; } = string.Empty;
    public DateTime BoundAt { get; set; }
    public DateTime LastSeenAt { get; set; }
}

public sealed class KnownDevice
{
    public string MachineGuid { get; set; } = string.Empty;
    public string MachineName { get; set; } = string.Empty;
    public string WindowsUser { get; set; } = string.Empty;
    public DateTime LastSeenAt { get; set; }
    public int? BoundUserId { get; set; }
    public string? BoundUsername { get; set; }
}

public sealed class UserTemplateRow
{
    public int UserId { get; set; }
    public string TemplateName { get; set; } = string.Empty;
    public byte[] FileBytes { get; set; } = [];
    public string Sha256 { get; set; } = string.Empty;
    public DateTime UpdatedAt { get; set; }
    public string UpdatedMachine { get; set; } = string.Empty;
}

public sealed class EffectiveAccessGrant
{
    public ManagerAccessLevel Level { get; set; }
    public bool IsCoverageGrant { get; set; }
    public string? CoverageSource { get; set; }
}

// =========================================================================
// SESSION DTOs
// =========================================================================

public sealed class AuthSessionSnapshot
{
    public string SessionId { get; set; } = Guid.NewGuid().ToString("N");
    public int UserId { get; set; }
    public long? StaffId { get; set; }
    public string Username { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public string? Email { get; set; }
    public bool IsAdmin { get; set; }
    public bool IsSwitchedUser { get; set; }
    public string? DefaultUsername { get; set; }
    public bool IsOfflineSession { get; set; }
    public string MachineGuid { get; set; } = string.Empty;
    public Dictionary<string, ManagerAccessLevel> Permissions { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, string> CoverageGrants { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public DateTime IssuedAtUtc { get; set; } = DateTime.UtcNow;
}

public sealed class CachedAuthProfile
{
    public AuthSessionSnapshot Session { get; set; } = new();
    public DateTime CachedAtUtc { get; set; } = DateTime.UtcNow;
}

public sealed class AuthLoginResult
{
    public bool Success { get; set; }
    public string? ErrorMessage { get; set; }
    public AuthSessionSnapshot? Session { get; set; }
    public bool MustChangePassword { get; set; }

    public static AuthLoginResult Fail(string message) => new() { Success = false, ErrorMessage = message };
}
