namespace SKSB_App.InventoryManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookSave.Entry;

[ComVisible(true)]
public class RibbonController : ManagerRibbonBase
{
    // =========================================================================
    // 1. MODULE DESCRIPTOR
    // =========================================================================
    protected override ISaveContract Contract => Events.InventorySyncDescriptor;
    protected override string TabId => "tabInventoryManager";
    protected override string TabLabel => "Inventory Manager";

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpInventoryPersistence",
        groupLabel: "Inventory Database Sync",
        loadId: "btnLoadInventory",
        loadScreentip: "Load Inventory",
        loadSupertip: "Fetches items, locations, tools, check-in and check-out records from PostgreSQL or offline storage.",
        saveId: "btnSaveInventory",
        saveScreentip: "Save Inventory",
        saveSupertip: "Validates and commits new and edited inventory records (records are never bulk-deleted).");

    protected override bool PopulateWhenEmpty => true;
    protected override bool ShowEmptyLoadDialog => false;

    protected override string GetCustomGroupsXml() => @"
                <group id='grpInventoryBrkt' label='BRKT Extraction'>
                  <button id='btnScanBrkt' label='Scan BRKT PDFs' size='large' imageMso='FileDocumentInspect'
                          getEnabled='GetEditActionEnabled'
                          onAction='OnScanBrktPdfs'
                          screentip='Scan BRKT PDFs'
                          supertip='Uses AI vision to extract parts (Section 7.0) and tools (Section 4.0) from scanned BRKT PDFs into reviewable draft Check Out rows. Defaults to projects starting 2026-11-01 or later.' />
                </group>
                <group id='grpInventorySummary' label='Stock Summary'>
                  <button id='btnRefreshSummary' label='Refresh Summary' size='large' imageMso='RefreshAll'
                          getEnabled='GetEditActionEnabled'
                          onAction='OnRefreshSummary'
                          screentip='Refresh Summary'
                          supertip='Recalculates the Stock Summary from the Items, Check In and Check Out sheets in this workbook without contacting the database.' />
                </group>";

    /// <summary>Ribbon callback: rebuilds the Stock Summary table from workbook data.</summary>
    public void OnRefreshSummary(IRibbonControl control)
        => ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                SheetMapper.RefreshStockSummaryFromWorkbook();
            }
            catch (System.Exception ex)
            {
                Core.Diagnostics.AppLogger.Warn($"[InventoryManager] RefreshSummary failed: {ex.Message}");
                System.Windows.Forms.MessageBox.Show(
                    $"Failed to refresh Stock Summary:\n{ex.Message}",
                    "Inventory Manager",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);
            }
        });

    /// <summary>Ribbon callback: scans BRKT PDFs and appends draft Check Out rows.</summary>
    public void OnScanBrktPdfs(IRibbonControl control) => BrktExtractor.RunInteractiveScan();

    // =========================================================================
    // 2. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();
}
