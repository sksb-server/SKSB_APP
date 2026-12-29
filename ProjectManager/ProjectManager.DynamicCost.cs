namespace SKSB_App.ProjectManager;

using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.WorkbookOpen.Sheet;

internal static class DynamicCostToggle
{
    // =========================================================================
    // 1. CONFIGURATION (shared logic lives in Core DynamicCostToggleController)
    // =========================================================================
    private static readonly DynamicCostToggleController Controller = new(new DynamicCostConfig
    {
        ComponentsByTable = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase)
        {
            [SheetMapper.GeneralTableName] = new[] { "Fuel Cost", "Labour Cost", "Claim Cost", "Parts Cost", "Materials Cost", "Tool Cost" },
            [SheetMapper.InternalTableName] = new[] { "Labour Cost", "Claim Cost", "Parts Cost", "Materials Cost", "Tool Cost" }
        },
        CostHeader = "Actual Project Cost",
        DependentHeaders = new[] { "Profit / Margin" },
        KeyHeaderFor = _ => "Project Code",
        IsModuleWorkbook = wb => SheetOperations.IsModuleWorkbook(wb, Events.ProjectSyncDescriptor),
        ClearAllDropdownsOnUnregister = true
    });

    // =========================================================================
    // 2. LIFECYCLE REGISTRATION
    // =========================================================================
    internal static void Register() => Controller.Register();

    internal static void Unregister() => Controller.Unregister();
}
