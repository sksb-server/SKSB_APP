namespace SKSB_App.VehicleManager;

using SKSB_App.Core.RuntimeUI.DropDown;

internal static class FuelCardPasswordMask
{
    internal const string TableName = "FuelCardsTable";
    internal const string PasswordHeader = "Password";
    internal const string MaskedFormat = "\"****\";\"****\";\"****\";\"****\"";
    internal const string VisibleFormat = "@";

    private static readonly MaskedColumnBehavior Behavior = new(
        TableName, PasswordHeader, "Password", "Passwords", MaskedFormat, VisibleFormat, "FuelCardPasswordMask");

    internal static void Register() => Behavior.Register();

    internal static void PrepareForPopulate(dynamic wsOdometers) => Behavior.PrepareForPopulate(wsOdometers);

    internal static void ApplyMaskToTable(dynamic wsOdometers) => Behavior.ApplyMaskToTable(wsOdometers);
}
