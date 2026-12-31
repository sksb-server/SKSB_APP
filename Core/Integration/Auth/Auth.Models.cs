namespace SKSB_App.Core.Integration.Auth;

using System.Text.Json;
using System.Text.Json.Serialization;

// =========================================================================
// ENUMS & MANAGER KEYS
// =========================================================================

public enum ManagerAccessLevel { None = 0, ReadOnly = 1, ReadFull = 2, Edit = 3, EditFull = 4 }

public static class ManagerKeys
{
    public const string Schedule = "schedule";
    public const string Project = "project";
    public const string Staff = "staff";
    public const string Vehicle = "vehicle";
    public const string Claim = "claim";

    public const string Company = "company";
    public const string Inventory = "inventory";

    public static readonly string[] All = [Schedule, Project, Staff, Vehicle, Claim, Company, Inventory];

    public static string DisplayName(string key) => (key ?? string.Empty).Trim().ToLowerInvariant() switch
    {
        Schedule => "Schedule Manager",
        Project => "Project Manager",
        Staff => "Staff Manager",
        Vehicle => "Vehicle Manager",
        Claim => "Claim Manager",
        Company => "Company Manager",
        Inventory => "Inventory Manager",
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
    public DateTime? PasswordExpiresAt { get; set; }
    public DateTime CreatedAt { get; set; }
    public DateTime UpdatedAt { get; set; }
    public DateTime? LastLoginAt { get; set; }
    public string? PreferredLanguage { get; set; }
    /// <summary>Raw <c>project_focus</c> JSONB (<see cref="ProjectFocusConfig"/>); null = All Projects.</summary>
    public string? ProjectFocusJson { get; set; }
    /// <summary>Explicit permission tags (<c>app.users.permission_tags text[]</c>).</summary>
    public string[] PermissionTags { get; set; } = Array.Empty<string>();
}

public static class PermissionTagNames
{
    public const string OfficeUser = "office_user";
    public const string TelegramOnly = "telegram_only";
    public const string ScheduleEditor = "schedule_editor";
    public const string TeamLeader = "team_leader";
    public const string SoftProjectFocus = "soft_project_focus";
}

/// <summary>Per-user Project Manager focus (which General/Internal projects auto-filter on open). Empty = All.</summary>
public sealed class ProjectFocusConfig
{
    private static readonly JsonSerializerOptions _opts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true,
        WriteIndented = false
    };

    /// <summary>Entries like <c>iJob:CHK</c>, <c>MWO:*</c>, <c>PVT:SKSB</c>, <c>Other:*</c>.</summary>
    public List<string> General { get; set; } = new();
    /// <summary>Entries from <c>Vehicle</c>, <c>Office</c>, <c>Other</c>, or <c>*</c>.</summary>
    public List<string> Internal { get; set; } = new();
    /// <summary>Kept for backward-compatible JSON. Hard-gate is now enforced by default for any non-empty focus
    /// unless the user has the <c>soft_project_focus</c> permission tag.</summary>
    public bool HardGate { get; set; }

    [JsonIgnore] public bool HasGeneralFocus => General is { Count: > 0 };
    [JsonIgnore] public bool HasInternalFocus => Internal is { Count: > 0 };
    [JsonIgnore] public bool IsEmpty => !HasGeneralFocus && !HasInternalFocus;

    public static ProjectFocusConfig? ParseJson(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return null;
        try
        {
            var cfg = JsonSerializer.Deserialize<ProjectFocusConfig>(json, _opts);
            if (cfg == null) return null;
            cfg.General ??= new();
            cfg.Internal ??= new();
            return cfg.IsEmpty ? null : cfg;
        }
        catch { return null; }
    }

    public static string? ToJson(ProjectFocusConfig? cfg)
        => cfg == null || cfg.IsEmpty ? null : JsonSerializer.Serialize(cfg, _opts);

    public bool MatchesGeneral(SKSB_App.Core.Types.ProjectCategory category, string? companyName)
    {
        if (!HasGeneralFocus) return true;
        string cat = category.ToString();
        string company = (companyName ?? string.Empty).Trim();
        string all = $"{cat}:*";
        string one = $"{cat}:{company}";
        return General.Any(e => e != null
            && (e.Trim().Equals(all, StringComparison.OrdinalIgnoreCase)
                || e.Trim().Equals(one, StringComparison.OrdinalIgnoreCase)));
    }

    public bool MatchesInternal(IEnumerable<SKSB_App.Core.Types.ProjectType>? types)
    {
        if (!HasInternalFocus) return true;
        if (Internal.Any(e => string.Equals(e?.Trim(), "*", StringComparison.OrdinalIgnoreCase))) return true;
        if (types == null) return false;
        foreach (var t in types)
        {
            string? group = t switch
            {
                SKSB_App.Core.Types.ProjectType.Vehicle_Maintenance
                    or SKSB_App.Core.Types.ProjectType.Vehicle_Service
                    or SKSB_App.Core.Types.ProjectType.Vehicle_Renewal
                    or SKSB_App.Core.Types.ProjectType.Vehicle_Inspection
                    or SKSB_App.Core.Types.ProjectType.Vehicle_Improvement => "Vehicle",
                SKSB_App.Core.Types.ProjectType.Office_Improvement
                    or SKSB_App.Core.Types.ProjectType.IT_System
                    or SKSB_App.Core.Types.ProjectType.Admin_Internal => "Office",
                SKSB_App.Core.Types.ProjectType.Other => "Other",
                _ => null
            };
            if (group != null && Internal.Any(e => string.Equals(e?.Trim(), group, StringComparison.OrdinalIgnoreCase)))
                return true;
        }
        return false;
    }

    public string FormatSummary(bool isInternal)
    {
        string text;
        if (isInternal)
        {
            if (!HasInternalFocus) return "All";
            text = Internal.Any(e => e?.Trim() == "*") ? "All Internal" : string.Join(", ", Internal);
        }
        else
        {
            if (!HasGeneralFocus) return "All";
            var parts = new List<string>();
            foreach (var g in General.Where(e => !string.IsNullOrWhiteSpace(e)).Select(e => e.Trim()).GroupBy(e => e.Split(':')[0], StringComparer.OrdinalIgnoreCase))
            {
                var companies = g.Select(e => e.Contains(':') ? e[(e.IndexOf(':') + 1)..] : "*").ToList();
                parts.Add(companies.Contains("*") ? $"{g.Key} (All)" : $"{g.Key} ({string.Join(", ", companies)})");
            }
            text = string.Join(", ", parts);
        }
        return text.Length > 80 ? text[..77] + "..." : text;
    }

    /// <summary>Converts this focus into the shared TableSort filter spec (null = no focus / show all).</summary>
    public SKSB_App.Core.RuntimeUI.TableSort.TableFilterSpec? ToTableFilterSpec(bool isInternal)
    {
        if (isInternal)
        {
            if (!HasInternalFocus || Internal.Any(e => string.Equals(e?.Trim(), "*", StringComparison.OrdinalIgnoreCase))) return null;
            var types = new List<string>();
            foreach (var raw in Internal)
            {
                string g = (raw ?? string.Empty).Trim();
                IEnumerable<SKSB_App.Core.Types.ProjectType> mapped = g.ToLowerInvariant() switch
                {
                    "vehicle" => new[]
                    {
                        SKSB_App.Core.Types.ProjectType.Vehicle_Maintenance,
                        SKSB_App.Core.Types.ProjectType.Vehicle_Service,
                        SKSB_App.Core.Types.ProjectType.Vehicle_Renewal,
                        SKSB_App.Core.Types.ProjectType.Vehicle_Inspection,
                        SKSB_App.Core.Types.ProjectType.Vehicle_Improvement
                    },
                    "office" => new[]
                    {
                        SKSB_App.Core.Types.ProjectType.Office_Improvement,
                        SKSB_App.Core.Types.ProjectType.IT_System,
                        SKSB_App.Core.Types.ProjectType.Admin_Internal
                    },
                    "other" => new[] { SKSB_App.Core.Types.ProjectType.Other },
                    _ => Array.Empty<SKSB_App.Core.Types.ProjectType>()
                };
                foreach (var t in mapped)
                {
                    string name = t.ToString();
                    if (!types.Contains(name, StringComparer.OrdinalIgnoreCase)) types.Add(name);
                }
            }
            if (types.Count == 0) return null;
            var cond = new SKSB_App.Core.RuntimeUI.TableSort.TableFilterCondition("Type", types, SKSB_App.Core.RuntimeUI.TableSort.FilterMatchMode.Contains);
            return new SKSB_App.Core.RuntimeUI.TableSort.TableFilterSpec(
                new[] { new SKSB_App.Core.RuntimeUI.TableSort.TableFilterGroup(new[] { cond }) }, FormatSummary(true));
        }

        if (!HasGeneralFocus) return null;
        var groups = new List<SKSB_App.Core.RuntimeUI.TableSort.TableFilterGroup>();
        foreach (var g in General.Where(e => !string.IsNullOrWhiteSpace(e)).Select(e => e.Trim())
                     .GroupBy(e => e.Split(':')[0].Trim(), StringComparer.OrdinalIgnoreCase))
        {
            string cat = g.Key;
            if (cat.Length == 0) continue;
            var categoryCond = new SKSB_App.Core.RuntimeUI.TableSort.TableFilterCondition(
                "Category", new[] { cat }, SKSB_App.Core.RuntimeUI.TableSort.FilterMatchMode.Equals);
            var companies = g.Select(e => e.Contains(':') ? e[(e.IndexOf(':') + 1)..].Trim() : string.Empty).ToList();
            if (companies.Any(c => c.Length == 0 || c == "*"))
            {
                groups.Add(new SKSB_App.Core.RuntimeUI.TableSort.TableFilterGroup(new[] { categoryCond }));
            }
            else
            {
                var distinct = companies.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                groups.Add(new SKSB_App.Core.RuntimeUI.TableSort.TableFilterGroup(new[]
                {
                    categoryCond,
                    new SKSB_App.Core.RuntimeUI.TableSort.TableFilterCondition(
                        "Company Name", distinct, SKSB_App.Core.RuntimeUI.TableSort.FilterMatchMode.Equals)
                }));
            }
        }
        return groups.Count == 0 ? null : new SKSB_App.Core.RuntimeUI.TableSort.TableFilterSpec(groups, FormatSummary(false));
    }
}

/// <summary>Row of <c>public.staff_telegram_links</c> (shared with DMZ_Bots).</summary>
public sealed class StaffTelegramLink
{
    public long StaffId { get; set; }
    public long? UserId { get; set; }
    public long? TelegramUserId { get; set; }
    public string? LinkCode { get; set; }
    public DateTimeOffset? LinkCodeExpiresAt { get; set; }
    public string ReferencePhotoKey { get; set; } = string.Empty;
    public string ProfilePhotoStatus { get; set; } = "Unset";
    public DateTimeOffset? ProfilePhotoUpdatedAt { get; set; }
    public bool IsActive { get; set; } = true;
    public string? PreferredLanguage { get; set; }
    public bool LanguageLocked { get; set; }

    public bool IsLinked => TelegramUserId is > 0;
    public bool HasActiveLinkCode => !string.IsNullOrWhiteSpace(LinkCode)
        && (!LinkCodeExpiresAt.HasValue || LinkCodeExpiresAt.Value > DateTimeOffset.UtcNow);
    public bool HasReferencePhoto => !string.IsNullOrWhiteSpace(ReferencePhotoKey);
}

/// <summary>Staff directory row (<c>staff_master</c> left-joined to <c>app.users</c>) for Telegram enrollment.</summary>
public sealed class StaffTelegramDirectoryRow
{
    public long StaffId { get; set; }
    public string StaffName { get; set; } = string.Empty;
    public string ShortName { get; set; } = string.Empty;
    public string Department { get; set; } = string.Empty;
    public string Phone { get; set; } = string.Empty;
    public string ContractStatus { get; set; } = string.Empty;
    public long? UserId { get; set; }
    public string Username { get; set; } = string.Empty;

    public string DisplayName => !string.IsNullOrWhiteSpace(ShortName) ? ShortName : StaffName;
    public bool IsActiveContract => string.Equals(ContractStatus?.Trim(), "Active", StringComparison.OrdinalIgnoreCase);
}

/// <summary>Read-only expiry row for My Profile (work permits / driving licenses / skill licenses). Never carries numbers or costs.</summary>
public sealed class ProfileComplianceItem
{
    public string Category { get; set; } = string.Empty;
    public string Label { get; set; } = string.Empty;
    public DateTime? ExpiryDate { get; set; }
    public string Status { get; set; } = string.Empty;
}

/// <summary>Read-only Job Description / Job Scope document reference for My Profile.</summary>
public sealed class ProfileJobDocument
{
    public long FileId { get; set; }
    public string DisplayName { get; set; } = string.Empty;
    public string OriginalName { get; set; } = string.Empty;
    public DateTime? DocumentDate { get; set; }
    public DateTime UploadedAt { get; set; }
    public string Category { get; set; } = string.Empty;

    public string EffectiveName =>
        !string.IsNullOrWhiteSpace(DisplayName) ? DisplayName.Trim()
        : !string.IsNullOrWhiteSpace(OriginalName) ? OriginalName.Trim()
        : $"Document #{FileId}";
}

/// <summary>Self-service My Profile view. STRICT PRIVACY: no NRIC, passport number, salary, bank, EPF/SOCSO/tax or permit numbers/costs.</summary>
public sealed class MyProfileSnapshot
{
    // Account
    public int UserId { get; set; }
    public long? StaffId { get; set; }
    public string Username { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public string Email { get; set; } = string.Empty;
    public string? PreferredLanguage { get; set; }

    // Staff (read-only)
    public string StaffName { get; set; } = string.Empty;
    public string ShortName { get; set; } = string.Empty;
    public string JobTitle { get; set; } = string.Empty;
    public string Department { get; set; } = string.Empty;
    public string Company { get; set; } = string.Empty;
    public DateTime? JoinDate { get; set; }
    public string ContractStatus { get; set; } = string.Empty;
    public DateTime? PassportExpiryDate { get; set; }
    public List<ProfileComplianceItem> ComplianceItems { get; set; } = new();
    public List<ProfileJobDocument> JobDescriptionFiles { get; set; } = new();

    // Editable
    public string Nickname { get; set; } = string.Empty;
    public string Phone { get; set; } = string.Empty;
    public string RestDayPreference { get; set; } = "None";

    // Telegram & selfie (profile_photo_status: 'Unset' | 'PendingApproval' | 'Active')
    public bool IsTelegramLinked { get; set; }
    public long? TelegramUserId { get; set; }
    public string ReferencePhotoKey { get; set; } = string.Empty;
    public string ProfilePhotoStatus { get; set; } = "Unset";
    public bool LanguageLocked { get; set; }
    public string? ActiveLinkCode { get; set; }
    public DateTime? LinkCodeExpiresAt { get; set; }

    // Duty & access (read-only)
    public string RoleDescription { get; set; } = string.Empty;
    public List<UserPermissionRow> AssignedPermissions { get; set; } = new();
}

/// <summary>Upcoming approved leave whose primary Edit managers are not yet covered by a delegation.</summary>
public sealed class UncoveredLeaveSummary
{
    public DateOnly StartDate { get; set; }
    public DateOnly EndDate { get; set; }
    public int DayCount { get; set; }
    public string PrimaryLeaveType { get; set; } = string.Empty;
    public List<string> UncoveredManagerKeys { get; set; } = new();
}

public sealed class MyProfileUpdateRequest
{
    public string Nickname { get; set; } = string.Empty;
    public string Phone { get; set; } = string.Empty;
    public string Email { get; set; } = string.Empty;
    public string? PreferredLanguage { get; set; }
    public string RestDayPreference { get; set; } = "None";
    /// <summary>Used only for accounts not linked to staff (<c>StaffId == null</c>).</summary>
    public string? NonStaffDisplayName { get; set; }
}

public sealed class UserPermissionRow
{
    public int UserId { get; set; }
    public string ManagerKey { get; set; } = string.Empty;
    public string AccessLevel { get; set; } = "none";
    public bool CanApprove { get; set; }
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
    public bool CanApprove { get; set; }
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
    /// <summary>Restricted tray-only session (notifications + updates); never persisted, no manager access.</summary>
    public bool IsSoftLogin { get; set; }
    public string? PreferredLanguage { get; set; }
    public string MachineGuid { get; set; } = string.Empty;
    public Dictionary<string, ManagerAccessLevel> Permissions { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, string> CoverageGrants { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Per-manager orthogonal approve flag (independent of <see cref="Permissions"/> level).</summary>
    public Dictionary<string, bool> ApprovePermissions { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Per-manager edit signature text (delegation / fallback detail) used for provenance "via".</summary>
    public Dictionary<string, string> AccessSignatures { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public DateTime IssuedAtUtc { get; set; } = DateTime.UtcNow;
    public ProjectFocusConfig? EffectiveProjectFocus { get; set; }
    /// <summary>Explicit DB tags (<c>app.users.permission_tags</c>), trimmed + lowercased.</summary>
    public HashSet<string> PermissionTags { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Derived + explicit tags (office_user, schedule_editor, team_leader, ...).</summary>
    public HashSet<string> Tags { get; set; } = new(StringComparer.OrdinalIgnoreCase);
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
