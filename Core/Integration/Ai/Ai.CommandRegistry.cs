namespace SKSB_App.Core.Integration.Ai;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.AiSearch;

/// <summary>Execution guardrail: Safe runs instantly, Confirm needs a click, HighImpact needs explicit confirmation.</summary>
public enum AiCommandTier { Safe, Confirm, HighImpact }

/// <summary>Allow-list entry sent to the AI so it only proposes commands the user may run.</summary>
public sealed record AiCommandItem(string Id, string Label, string Manager, string Tier, string Description = "");

/// <summary>Command proposed by the AI (label / manager / tier are always copied from the allow-list).</summary>
public sealed record AiCommandAction(string CommandId, string Label, string ManagerKey, string Tier, Dictionary<string, string>? Args = null);

/// <summary>A live, executable in-app command (Ribbon button or Portal action). <c>ManagerKey</c> is "current" (active manager), "portal" or a manager key.</summary>
public sealed record AiCommandSpec(
    string Id,
    Func<string> GetLabel,
    string ManagerKey,
    AiCommandTier Tier,
    Func<string> GetDescription,
    ManagerAccessLevel RequiredAccess,
    Action<IReadOnlyDictionary<string, string>?> Execute,
    bool RequireOnline = false,
    bool AdminOnly = false);

/// <summary>Permission-gated registry of in-app commands SKSB_AI may run on the user's behalf.</summary>
public static class AiCommandRegistry
{
    private const string PortalKey = "portal";
    private const string CurrentKey = "current";

    private static readonly object Gate = new();
    private static readonly Dictionary<string, AiCommandSpec> Specs = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Manager-specific commands the Portal can hand off to a Manager (executed there after launch).</summary>
    private static readonly (string Id, string Label, string Manager, AiCommandTier Tier, ManagerAccessLevel Access, bool Online, string Description)[] ManagerCatalog =
    {
        ("schedule.prev_day", "Previous Day", "schedule", AiCommandTier.Safe, ManagerAccessLevel.ReadOnly, false, "Go to the previous schedule day."),
        ("schedule.today", "Go to Today", "schedule", AiCommandTier.Safe, ManagerAccessLevel.ReadOnly, false, "Go to today's schedule."),
        ("schedule.next_day", "Next Day", "schedule", AiCommandTier.Safe, ManagerAccessLevel.ReadOnly, false, "Go to the next schedule day."),
        ("schedule.print", "Print Schedule", "schedule", AiCommandTier.Confirm, ManagerAccessLevel.ReadOnly, false, "Print the schedule."),
        ("schedule.stage_store", "Stage Store", "schedule", AiCommandTier.Confirm, ManagerAccessLevel.Edit, false, "Stage store items for the schedule."),
        ("schedule.check_in_sites", "Check In Sites", "schedule", AiCommandTier.Safe, ManagerAccessLevel.ReadOnly, false, "Check in the scheduled sites."),
        ("schedule.push_telegram", "Push Schedule to Telegram", "schedule", AiCommandTier.HighImpact, ManagerAccessLevel.Edit, true, "Send the schedule to workers via Telegram."),
        ("project.portal_sync", "Project Portal Sync", "project", AiCommandTier.HighImpact, ManagerAccessLevel.Edit, true, "Sync projects to the client portal."),
        ("staff.push_terminal", "Push to Terminal", "staff", AiCommandTier.HighImpact, ManagerAccessLevel.Edit, true, "Map active staff to thumbprint terminal UIDs and push updated IDs and names."),
        ("staff.send_telegram_invite", "Send Telegram Invite", "staff", AiCommandTier.HighImpact, ManagerAccessLevel.Edit, true, "Send Telegram bot invites to staff."),
        ("vehicle.sort_heal_odometers", "Sort & Heal Odometers", "vehicle", AiCommandTier.Confirm, ManagerAccessLevel.Edit, false, "Sort vehicle log rows and repair odometer readings."),
        ("claim.split_claim", "Split Claim", "claim", AiCommandTier.Confirm, ManagerAccessLevel.Edit, false, "Split the selected claim."),
    };

    public static void Register(AiCommandSpec spec)
    {
        lock (Gate) Specs[spec.Id] = spec;
    }

    public static void RegisterRange(IEnumerable<AiCommandSpec> specs)
    {
        lock (Gate)
        {
            foreach (var spec in specs) Specs[spec.Id] = spec;
        }
    }

    public static void ClearByManager(string managerKey)
    {
        lock (Gate)
        {
            foreach (string id in Specs.Where(kv => string.Equals(kv.Value.ManagerKey, managerKey, StringComparison.OrdinalIgnoreCase))
                                       .Select(kv => kv.Key).ToList())
                Specs.Remove(id);
        }
    }

    public static bool IsPermitted(AiCommandSpec spec, string? activeManagerKey)
    {
        if (spec.RequireOnline && ServerEnvironment.IsOffline) return false;
        if (spec.AdminOnly && !(AuthContext.CurrentSession?.IsAdmin ?? false)) return false;
        if (string.Equals(spec.ManagerKey, PortalKey, StringComparison.OrdinalIgnoreCase)) return true;

        string effectiveKey = string.Equals(spec.ManagerKey, CurrentKey, StringComparison.OrdinalIgnoreCase)
            ? activeManagerKey ?? AuthContext.ActiveModuleKey
            : spec.ManagerKey;
        return AuthContext.GetAccess(effectiveKey) >= spec.RequiredAccess; // None=0 < ReadOnly=1 < Edit=2
    }

    public static List<AiCommandItem> GetPermittedCommands(string surface, string? activeManagerKey = null)
    {
        var items = new List<AiCommandItem>();
        AiCommandSpec[] live;
        lock (Gate) live = Specs.Values.ToArray();

        bool portal = string.Equals(surface, "portal", StringComparison.OrdinalIgnoreCase);
        foreach (var spec in live)
        {
            bool isPortalSpec = string.Equals(spec.ManagerKey, PortalKey, StringComparison.OrdinalIgnoreCase);
            bool visible = portal
                ? isPortalSpec
                : string.Equals(spec.ManagerKey, CurrentKey, StringComparison.OrdinalIgnoreCase)
                  || string.Equals(spec.ManagerKey, activeManagerKey, StringComparison.OrdinalIgnoreCase);
            if (visible && IsPermitted(spec, activeManagerKey))
                items.Add(ToItem(spec, activeManagerKey));
        }

        if (portal)
        {
            foreach (var c in ManagerCatalog)
            {
                if (c.Online && ServerEnvironment.IsOffline) continue;
                if (AuthContext.GetAccess(c.Manager) < c.Access) continue;
                items.Add(new AiCommandItem(c.Id, c.Label, c.Manager, TierString(c.Tier), c.Description));
            }
        }

        return items.Take(55).ToList();
    }

    /// <summary>Tier-1 instant-search buttons for every permitted live Excel command.</summary>
    public static List<DeterministicSearchHit> GetTier1Buttons(string? activeManagerKey = null)
    {
        var hits = new List<DeterministicSearchHit>();
        AiCommandSpec[] live;
        lock (Gate) live = Specs.Values.ToArray();

        foreach (var spec in live)
        {
            bool visible = string.Equals(spec.ManagerKey, CurrentKey, StringComparison.OrdinalIgnoreCase)
                           || string.Equals(spec.ManagerKey, activeManagerKey, StringComparison.OrdinalIgnoreCase);
            if (!visible || !IsPermitted(spec, activeManagerKey)) continue;

            var captured = spec;
            hits.Add(new DeterministicSearchHit(
                SearchHitKind.Button,
                captured.Id,
                captured.GetLabel(),
                captured.GetDescription(),
                ManagerKey: activeManagerKey,
                Invoke: () => TryExecute(captured.Id, null, out _)));
        }
        return hits;
    }

    public static bool TryExecute(string commandId, IReadOnlyDictionary<string, string>? args, out string message)
    {
        AiCommandSpec? spec;
        lock (Gate) Specs.TryGetValue(commandId ?? string.Empty, out spec);
        if (spec == null)
        {
            message = $"Unknown command '{commandId}'.";
            return false;
        }
        if (!IsPermitted(spec, AuthContext.ActiveModuleKey))
        {
            message = $"'{spec.GetLabel()}' is not available for your access level right now.";
            return false;
        }

        try
        {
            spec.Execute(args);
            message = spec.GetLabel();
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiCommandRegistry] '{commandId}' failed: {ex.Message}");
            message = ex.Message;
            return false;
        }
    }

    public static bool TryGetTier(string commandId, out AiCommandTier tier)
    {
        AiCommandSpec? spec;
        lock (Gate) Specs.TryGetValue(commandId ?? string.Empty, out spec);
        tier = spec?.Tier ?? AiCommandTier.Safe;
        return spec != null;
    }

    private static AiCommandItem ToItem(AiCommandSpec spec, string? activeManagerKey)
    {
        string manager = string.Equals(spec.ManagerKey, CurrentKey, StringComparison.OrdinalIgnoreCase)
            ? activeManagerKey ?? AuthContext.ActiveModuleKey
            : spec.ManagerKey;
        return new AiCommandItem(spec.Id, spec.GetLabel(), manager, TierString(spec.Tier), spec.GetDescription());
    }

    private static string TierString(AiCommandTier tier) => tier switch
    {
        AiCommandTier.HighImpact => "high_impact",
        AiCommandTier.Confirm => "confirm",
        _ => "safe",
    };
}
