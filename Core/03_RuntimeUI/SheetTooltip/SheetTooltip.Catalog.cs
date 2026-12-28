namespace SKSB_App.Core.RuntimeUI.SheetTooltip;

using System.Drawing;

// =========================================================================
// SHEET TOOLTIP CATALOG
// =========================================================================

public enum SheetMode { Input, ReadOnly }

public readonly record struct SheetTooltipEntry(string SheetName, SheetMode Mode, string DescriptionKey, Color AccentColor);

public static class SheetTooltipCatalog
{
    private static readonly Color Staff = ColorTranslator.FromHtml("#809EC2");
    private static readonly Color Vehicle = ColorTranslator.FromHtml("#E7BC29");
    private static readonly Color Project = ColorTranslator.FromHtml("#A5B592");
    private static readonly Color Schedule = ColorTranslator.FromHtml("#F3A447");
    private static readonly Color Claim = ColorTranslator.FromHtml("#9C85C0");
    private static readonly Color Inventory = ColorTranslator.FromHtml("#8A995B");

    private static readonly Dictionary<string, SheetTooltipEntry> _entries = Build();

    private static Dictionary<string, SheetTooltipEntry> Build()
    {
        var d = new Dictionary<string, SheetTooltipEntry>(StringComparer.OrdinalIgnoreCase);
        void Add(string name, SheetMode mode, string key, Color accent) => d[name] = new SheetTooltipEntry(name, mode, key, accent);

        // StaffManager
        Add("All Staffs", SheetMode.ReadOnly, "sheet.allstaffs.desc", Staff);
        Add("Staff Summary", SheetMode.ReadOnly, "sheet.staffsummary.desc", Staff);
        Add("Staff Salaries", SheetMode.ReadOnly, "sheet.staffsalaries.desc", Staff);
        Add("Staff Leaves", SheetMode.ReadOnly, "sheet.staffleaves.desc", Staff);
        Add("Vehicle Licenses", SheetMode.Input, "sheet.vehiclelicenses.desc", Staff);
        Add("Skill Licenses", SheetMode.Input, "sheet.skilllicenses.desc", Staff);

        // VehicleManager
        Add("All Vehicles", SheetMode.Input, "sheet.allvehicles.desc", Vehicle);
        Add("Vehicle Summary", SheetMode.ReadOnly, "sheet.vehiclesummary.desc", Vehicle);
        Add("Odometers", SheetMode.Input, "sheet.odometers.desc", Vehicle);
        Add("Maintenances", SheetMode.Input, "sheet.maintenances.desc", Vehicle);
        Add("Services", SheetMode.Input, "sheet.services.desc", Vehicle);
        Add("Workshops", SheetMode.Input, "sheet.workshops.desc", Vehicle);
        Add("Permits", SheetMode.Input, "sheet.permits.desc", Vehicle);
        Add("Road Taxes", SheetMode.Input, "sheet.roadtaxes.desc", Vehicle);
        Add("Inspections", SheetMode.Input, "sheet.inspections.desc", Vehicle);
        Add("Insurances", SheetMode.Input, "sheet.insurances.desc", Vehicle);
        Add("Insurance Claims", SheetMode.Input, "sheet.insuranceclaims.desc", Vehicle);

        // ProjectManager
        Add("General Projects", SheetMode.Input, "sheet.generalprojects.desc", Project);
        Add("Internal Projects", SheetMode.Input, "sheet.internalprojects.desc", Project);
        Add("Project Summary", SheetMode.ReadOnly, "sheet.projectsummary.desc", Project);
        Add("Companies", SheetMode.Input, "sheet.companies.desc", Project);

        // ScheduleManager
        Add("Project Schedule", SheetMode.Input, "sheet.dailyschedule.desc", Schedule);
        Add("Duty Schedule", SheetMode.Input, "sheet.dailyschedule.desc", Schedule);
        Add("Daily Schedule", SheetMode.Input, "sheet.dailyschedule.desc", Schedule);
        Add("Daily Attendances", SheetMode.ReadOnly, "sheet.dailyattendances.desc", Schedule);
        Add("Attendance Entries", SheetMode.Input, "sheet.attendanceentries.desc", Schedule);
        Add("Preference", SheetMode.Input, "sheet.preference.desc", Schedule);

        // ClaimManager
        Add("Claims Out", SheetMode.Input, "sheet.claimsout.desc", Claim);
        Add("Claims In", SheetMode.Input, "sheet.claimsin.desc", Claim);
        Add("Claim Summary", SheetMode.ReadOnly, "sheet.claimsummary.desc", Claim);
        Add("Claim Types", SheetMode.ReadOnly, "sheet.claimtypes.desc", Claim);

        // InventoryManager
        Add("Stock Summary", SheetMode.ReadOnly, "sheet.summary.desc", Inventory);
        Add("Items", SheetMode.Input, "sheet.items.desc", Inventory);
        Add("Locations", SheetMode.Input, "sheet.locations.desc", Inventory);
        Add("Tools", SheetMode.Input, "sheet.tools.desc", Inventory);
        Add("Check In", SheetMode.Input, "sheet.checkin.desc", Inventory);
        Add("Check Out", SheetMode.Input, "sheet.checkout.desc", Inventory);

        return d;
    }

    public static bool TryGet(string? sheetName, out SheetTooltipEntry entry)
    {
        entry = default;
        if (string.IsNullOrWhiteSpace(sheetName)) return false;
        return _entries.TryGetValue(sheetName.Trim(), out entry);
    }
}
