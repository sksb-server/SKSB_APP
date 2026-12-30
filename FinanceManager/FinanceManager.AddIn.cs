namespace SKSB_App.FinanceManager;

using ExcelDna.Integration;

/// <summary>Read-only preview shell (no DB access, no sheet mutation). Cutover: 2027-04-01.</summary>
public sealed class AddIn : IExcelAddIn
{
    public void AutoOpen() { }

    public void AutoClose() { }
}
