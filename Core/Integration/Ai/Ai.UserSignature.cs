namespace SKSB_App.Core.Integration.Ai;

using System.Text;
using SKSB_App.Core.Integration.Auth;

/// <summary>Signed-in user identity + permissions attached to every AI call ("No signature, no AI call").</summary>
public sealed class AiUserSignature
{
    public int UserId { get; set; }
    public long? StaffId { get; set; }
    public string Username { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public bool IsAdmin { get; set; }
    public Dictionary<string, string> Permissions { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, string> CoverageGrants { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public List<string> ReadableManagers { get; set; } = new();
    public List<string> EditableManagers { get; set; } = new();
    public Dictionary<string, bool> ApprovePermissions { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public List<string> ApprovableManagers { get; set; } = new();
    public ProjectFocusConfig? EffectiveProjectFocus { get; set; }
    public List<string> Tags { get; set; } = new();
    /// <summary>Gatekeeper-issued <c>X-User-Signature</c> token, when known.</summary>
    public string? SignedToken { get; set; }

    public static AiUserSignature? FromCurrentSession()
    {
        var s = AuthContext.CurrentSession;
        if (s == null || s.UserId <= 0) return null;

        var sig = new AiUserSignature
        {
            UserId = s.UserId,
            StaffId = s.StaffId,
            Username = s.Username ?? string.Empty,
            DisplayName = s.DisplayName ?? string.Empty,
            IsAdmin = s.IsAdmin,
            EffectiveProjectFocus = s.EffectiveProjectFocus,
            Tags = (s.Tags ?? new()).OrderBy(t => t, StringComparer.OrdinalIgnoreCase).ToList()
        };
        foreach (var k in ManagerKeys.All)
        {
            var level = AuthContext.GetAccess(k);
            sig.Permissions[k] = level switch
            {
                ManagerAccessLevel.EditFull => "edit_full",
                ManagerAccessLevel.Edit => "edit",
                ManagerAccessLevel.ReadFull => "read_full",
                ManagerAccessLevel.ReadOnly => "read_only",
                _ => "none"
            };
            if (level >= ManagerAccessLevel.ReadOnly) sig.ReadableManagers.Add(k);
            if (level >= ManagerAccessLevel.Edit) sig.EditableManagers.Add(k);
            bool canApprove = AuthContext.CanApprove(k);
            sig.ApprovePermissions[k] = canApprove;
            if (canApprove) sig.ApprovableManagers.Add(k);
        }
        if (s.CoverageGrants != null)
            foreach (var kv in s.CoverageGrants) sig.CoverageGrants[kv.Key] = kv.Value;
        return sig;
    }

    public static AiUserSignature RequireCurrent()
        => FromCurrentSession() ?? throw new InvalidOperationException("User signature is required for all AI calls. Please sign in first.");

    public string ToPromptBlock()
    {
        static string Clean(string? v) => (v ?? string.Empty).Replace('<', '(').Replace('>', ')').Replace(';', ',').Trim();
        static string Join(IEnumerable<string> v) => string.Join(",", v.Select(Clean));

        var f = EffectiveProjectFocus;
        string focus = f == null || f.IsEmpty
            ? "all"
            : $"general=[{Join(f.General)}]; internal=[{Join(f.Internal)}]";

        string mode = f == null || f.IsEmpty ? "all"
            : IsAdmin || Tags.Contains("soft_project_focus", StringComparer.OrdinalIgnoreCase) ? "soft" : "hard";

        var sb = new StringBuilder("<user_signature>");
        sb.Append("user_id=").Append(UserId)
          .Append("; username=").Append(Clean(Username))
          .Append("; name=").Append(Clean(DisplayName))
          .Append("; admin=").Append(IsAdmin ? "true" : "false")
          .Append("; readable_managers=").Append(Join(ReadableManagers))
          .Append("; editable_managers=").Append(Join(EditableManagers))
          .Append("; approvable_managers=").Append(Join(ApprovableManagers))
          .Append("; access=").Append(string.Join(",", Permissions.Select(p => $"{Clean(p.Key)}:{Clean(p.Value)}")))
          .Append("; coverage_grants=").Append(string.Join(",", CoverageGrants.Select(p => $"{Clean(p.Key)}:{Clean(p.Value)}")))
          .Append("; project_focus=").Append(focus)
          .Append("; tags=").Append(Join(Tags))
          .Append("; project_focus_mode=").Append(mode)
          .Append("</user_signature>");
        return sb.ToString();
    }

    public static string InjectIntoSystemInstruction(string? systemInstruction, AiUserSignature signature)
    {
        if (systemInstruction != null && systemInstruction.Contains("<user_signature>", StringComparison.OrdinalIgnoreCase))
            return systemInstruction;
        return (systemInstruction ?? string.Empty) + "\n" + signature.ToPromptBlock();
    }
}
