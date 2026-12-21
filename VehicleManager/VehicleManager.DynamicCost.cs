namespace SKSB_App.VehicleManager;

using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

internal static class DynamicCostToggle
{
    // =========================================================================
    // 1. CONFIGURATION (shared logic lives in Core DynamicCostToggleController)
    // =========================================================================
    private const string InsuranceClaimHeader = "Insurance Claim";
    private const string OtherClaimHeader = "Other Claim Cost";
    private const string SummaryTableName = "VehicleSummaryTable";
    private const string SummaryTableLegacyName = "AllVehiclesTable12";
    private const string ClaimExpr = "IF([Insurance Claim] > 0, -[Insurance Claim], null)";

    private static readonly string[] Components =
    {
        "Fuel Cost", "Service Cost", "Maintenance Cost", "Insurance Cost",
        "Permit Cost", "Road Tax and Inspection Cost", OtherClaimHeader, InsuranceClaimHeader
    };

    private static readonly DynamicCostToggleController Controller = new(new DynamicCostConfig
    {
        ComponentsByTable = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase)
        {
            [SheetMapper.MasterTableName] = Components,
            [SummaryTableName] = Components
        },
        Aliases = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            [SummaryTableLegacyName] = SummaryTableName
        },
        CostHeader = "Total Cost",
        KeyHeaderFor = table => table == SummaryTableName ? "Date" : "Vehicle Plate",
        ComponentExpression = c => c.Equals(InsuranceClaimHeader, StringComparison.OrdinalIgnoreCase) ? ClaimExpr : null,
        SummaryFormatter = FormatSummary,
        IsModuleWorkbook = wb => SheetOperations.IsModuleWorkbook(wb, Events.VehicleSyncDescriptor)
    });

    private static string FormatSummary(IReadOnlyList<string> active)
    {
        var additive = active.Where(c => !c.Equals(InsuranceClaimHeader, StringComparison.OrdinalIgnoreCase)).ToList();
        string summary = string.Join(" + ", additive);
        if (active.Count > additive.Count)
            summary += additive.Count > 0 ? " - Insurance Claim" : "-Insurance Claim";
        return summary;
    }

    // =========================================================================
    // 2. LIFECYCLE REGISTRATION
    // =========================================================================
    internal static void Register() => Controller.Register();

    internal static void Unregister() => Controller.Unregister();

    // =========================================================================
    // 3. SUMMARY ROW OVERRIDE
    // =========================================================================
    internal static void ApplySummaryOverride(List<VehicleSummaryRow> rows)
    {
        HashSet<string>? sel = Controller.GetSelectedSnapshot(SummaryTableName);
        if (sel == null) return;

        if (Components.All(sel.Contains)) return;

        if (sel.Count == 0)
        {
            foreach (var row in rows) row.TotalCost = 0m;
            return;
        }

        bool fuel = sel.Contains("Fuel Cost"), service = sel.Contains("Service Cost"),
             maint = sel.Contains("Maintenance Cost"), ins = sel.Contains("Insurance Cost"),
             permit = sel.Contains("Permit Cost"), road = sel.Contains("Road Tax and Inspection Cost"),
             other = sel.Contains(OtherClaimHeader), claim = sel.Contains(InsuranceClaimHeader);

        foreach (var row in rows)
        {
            decimal? total = null;
            void Add(bool on, decimal? v)
            {
                if (on && v.HasValue) total = (total ?? 0m) + v.Value;
            }

            Add(fuel, row.FuelCost);
            Add(service, row.ServiceCost);
            Add(maint, row.MaintenanceCost);
            Add(ins, row.InsuranceCost);
            Add(permit, row.PermitCost);
            Add(road, row.RoadTaxAndInspectionCost);
            Add(other, row.OtherClaimCost);
            if (claim && row.InsuranceClaimAmount is > 0m)
                total = (total ?? 0m) - row.InsuranceClaimAmount.Value;

            row.TotalCost = total;
        }
    }
}
