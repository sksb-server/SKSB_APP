namespace SKSB_App.Core.Integration.Auth;

using System.Text.Json;
using SKSB_App.Core.Localization;

/// <summary>
/// Cross-AssemblyLoadContext shared auth session. State lives in <see cref="AppDomain"/> data as BCL strings
/// so Core-AddIn.xll and every module XLL observe the same session.
/// </summary>
public static class AuthContext
{
    private const string SessionKey = "SKSB_ACTIVE_AUTH_SESSION";
    private const string ModuleKey = "SKSB_ACTIVE_MODULE_KEY";
    private const string InitKey = "SKSB_ACTIVE_AUTH_SESSION_INIT";

    private const string SimulateReadOnlyKey = "SKSB_DEBUG_SIMULATE_READONLY";

    private static readonly object _lock = new();
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

    public static AuthSessionSnapshot? CurrentSession
    {
        get
        {
            string? json = AppDomain.CurrentDomain.GetData(SessionKey) as string;
            if (string.IsNullOrEmpty(json) && AppDomain.CurrentDomain.GetData(InitKey) == null)
            {
                lock (_lock)
                {
                    AppDomain.CurrentDomain.SetData(InitKey, "1");
                    var loaded = AuthSessionStore.LoadActiveSession();
                    if (loaded != null)
                    {
                        json = JsonSerializer.Serialize(loaded, _json);
                        AppDomain.CurrentDomain.SetData(SessionKey, json);
                    }
                }
            }
            if (string.IsNullOrEmpty(json)) return null;
            try { return JsonSerializer.Deserialize<AuthSessionSnapshot>(json, _json); }
            catch { return null; }
        }
    }

    public static void SetCurrentSession(AuthSessionSnapshot? session, bool persistToDisk = false)
    {
        lock (_lock)
        {
            AppDomain.CurrentDomain.SetData(InitKey, "1");
            AppDomain.CurrentDomain.SetData(SessionKey, session == null ? null : JsonSerializer.Serialize(session, _json));
            if (session is { IsSoftLogin: true }) AuthSessionStore.SaveActiveSession(null);
            else if (persistToDisk) AuthSessionStore.SaveActiveSession(session);
        }

        if (session is { IsOfflineSession: false } && !string.IsNullOrWhiteSpace(session.PreferredLanguage))
        {
            // Adopt the language saved in the DB (e.g. changed in DMZ_Bot) without echoing it back.
            try { Loc.SetLanguage(AppLanguageInfo.FromCode(session.PreferredLanguage), persist: true, syncToDb: false); }
            catch { }
        }
    }

    // =========================================================================
    // IDENTITY
    // =========================================================================
    public static string ResolvedUsername
    {
        get
        {
            string? u = CurrentSession?.Username;
            return !string.IsNullOrWhiteSpace(u) ? u : Environment.UserName ?? string.Empty;
        }
    }

    public static bool IsAuthenticated => CurrentSession is { IsSoftLogin: false };
    public static bool IsSoftLogin => CurrentSession?.IsSoftLogin ?? false;
    public static bool IsAdmin => CurrentSession is { IsSoftLogin: false, IsAdmin: true };
    public static bool IsSwitchedUser => CurrentSession?.IsSwitchedUser ?? false;
    public static bool IsOfflineSession => CurrentSession?.IsOfflineSession ?? false;
    public static ProjectFocusConfig? EffectiveProjectFocus => CurrentSession?.EffectiveProjectFocus;

    // =========================================================================
    // ACCESS
    // =========================================================================
    public static ManagerAccessLevel GetAccess(string managerKey)
    {
        var s = CurrentSession;
        if (s == null || s.IsSoftLogin || string.IsNullOrWhiteSpace(managerKey)) return ManagerAccessLevel.None;
        if (!s.Permissions.TryGetValue(managerKey.Trim().ToLowerInvariant(), out var lvl)) return ManagerAccessLevel.None;
#if DEBUG
        if (SimulateReadOnly)
        {
            if (lvl == ManagerAccessLevel.Edit) return ManagerAccessLevel.ReadOnly;
            if (lvl == ManagerAccessLevel.EditFull) return ManagerAccessLevel.ReadFull;
        }
#endif
        return lvl;
    }

#if DEBUG
    /// <summary>Debug-only: downgrades Edit access to Read-Only (shared across XLLs via AppDomain data).</summary>
    public static bool SimulateReadOnly
    {
        get => string.Equals(AppDomain.CurrentDomain.GetData(SimulateReadOnlyKey) as string, "1", StringComparison.Ordinal);
        set => AppDomain.CurrentDomain.SetData(SimulateReadOnlyKey, value ? "1" : null);
    }
#else
    public static bool SimulateReadOnly => false;
#endif

    public static bool CanEdit(string managerKey) => GetAccess(managerKey) >= ManagerAccessLevel.Edit;
    public static bool IsReadOnly(string managerKey) => GetAccess(managerKey) is ManagerAccessLevel.ReadOnly or ManagerAccessLevel.ReadFull;
    public static bool CanApprove(string managerKey)
    {
        if (GetAccess(managerKey) == ManagerAccessLevel.None || SimulateReadOnly) return false;
        if (IsAdmin) return true;
        return CurrentSession?.ApprovePermissions.TryGetValue(managerKey.Trim().ToLowerInvariant(), out var a) == true && a;
    }
    public static bool IsApproveOnly(string managerKey) => IsReadOnly(managerKey) && CanApprove(managerKey);
    public static bool CanSave(string managerKey) => CanEdit(managerKey) || CanApprove(managerKey);
    public static bool CanComment(string managerKey) => GetAccess(managerKey) >= ManagerAccessLevel.ReadOnly;
    public static bool CanViewSensitive(string managerKey) => IsAdmin || GetAccess(managerKey) is ManagerAccessLevel.ReadFull or ManagerAccessLevel.EditFull;
    public static bool CanModerateComments(string managerKey) => GetAccess(managerKey) >= ManagerAccessLevel.Edit;
    public static bool HasTag(string tag) => !string.IsNullOrWhiteSpace(tag) && CurrentSession?.Tags.Any(t => string.Equals(t, tag.Trim(), StringComparison.OrdinalIgnoreCase)) == true;
    public static bool IsProjectFocusHardGated => !IsAdmin && EffectiveProjectFocus is { IsEmpty: false } && !HasTag(PermissionTagNames.SoftProjectFocus);

    /// <summary>Edit signature (delegation / auto-fallback / switched-user) for the manager; null for plain direct edits.</summary>
    public static string? GetAccessSignature(string? managerKey = null)
    {
        var s = CurrentSession;
        if (s == null) return null;
        string key = string.IsNullOrWhiteSpace(managerKey)
            ? (AppDomain.CurrentDomain.GetData(ModuleKey) as string ?? string.Empty)
            : managerKey;
        key = key.Trim().ToLowerInvariant();
        var parts = new List<string>();
        if (key.Length > 0 && s.AccessSignatures != null
            && s.AccessSignatures.TryGetValue(key, out var sig) && !string.IsNullOrWhiteSpace(sig))
            parts.Add(sig);
        if (s.IsSwitchedUser && !string.IsNullOrWhiteSpace(s.DefaultUsername))
            parts.Add($"switched from {s.DefaultUsername}");
        return parts.Count == 0 ? null : string.Join("; ", parts);
    }

    public static string ActiveModuleKey
    {
        get => AppDomain.CurrentDomain.GetData(ModuleKey) as string ?? string.Empty;
        set => AppDomain.CurrentDomain.SetData(ModuleKey, value ?? string.Empty);
    }

    public static bool IsCurrentWorkbookReadOnly =>
        !string.IsNullOrEmpty(ActiveModuleKey) && GetAccess(ActiveModuleKey) < ManagerAccessLevel.Edit;

    public static bool CanCurrentWorkbookApprove =>
        !string.IsNullOrEmpty(ActiveModuleKey) && CanApprove(ActiveModuleKey);

    public static bool IsCurrentWorkbookApproveOnly =>
        !string.IsNullOrEmpty(ActiveModuleKey) && IsApproveOnly(ActiveModuleKey);

    public static bool CanCurrentWorkbookSave =>
        !string.IsNullOrEmpty(ActiveModuleKey) && CanSave(ActiveModuleKey);
}
