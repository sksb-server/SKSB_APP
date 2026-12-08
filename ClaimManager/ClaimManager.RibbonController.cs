namespace SKSB_App.ClaimManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookSave.Entry;

[ComVisible(true)]
public class RibbonController : ManagerRibbonBase
{
    // =========================================================================
    // 1. MODULE DESCRIPTOR
    // =========================================================================
    protected override ISaveContract Contract => Events.ClaimSyncDescriptor;
    protected override string TabId => "tabClaimManager";
    protected override string TabLabel => "Claim Manager";

    protected override string PersistenceGroupXml => BuildPersistenceGroupXml(
        groupId: "grpClaimPersistence",
        groupLabel: "Claim Database Sync",
        loadId: "btnLoadClaims",
        loadScreentip: "Load Claim Records",
        loadSupertip: "Fetches claims and SQL Accounting claim types from PostgreSQL or offline storage.",
        saveId: "btnSaveClaims",
        saveScreentip: "Save Claim Records",
        saveSupertip: "Validates and commits new and edited claims (claims are never deleted; set Status to Rejected instead).");

    protected override WorkflowGuideSpec? WorkflowGuide => _workflowGuide;

    private static readonly WorkflowGuideSpec _workflowGuide = new(
        WindowTitle: "Claims, Receipts & SQL Accounting Guide",
        Subtitle: "Upload receipts and invoices in the Folder Tree to create claim entries automatically — avoid keying in claims manually whenever a receipt or document exists.",
        Steps: new[]
        {
            new WorkflowGuideStep("Upload Receipts / Invoices to Create Entries (Do Not Key In Manually)",
                "Always create new claim entries by uploading the receipt, invoice, or payment slip in the Folder Tree pane (left side) instead of typing rows by hand. AI automatically extracts the date, vendor, amount, tax, and details into Claims Out (Petty Cash, Supplier Payment, Direct Expense) or Claims In (Customer Invoice, Customer Receipt, Other Inflow) and attaches the file. Only key in manually when no document exists (or when reviewing Telegram-submitted claims)."),
            new WorkflowGuideStep("Verify Sheet, Flow Type & Supporting Docs",
                "Check that the auto-extracted entry is on the right sheet (Claims Out vs. Claims In) with the correct Flow Type, amount, date, and description. Use the Folder Tree (or click a claim's file cell) to attach any extra Delivery Orders, Payment Slips, or MCs."),
            new WorkflowGuideStep("Link Project, Claim Type & Vehicle Plate",
                "Select a Project (must have an umbrella SQL Account Project mapped in Project Manager) and Claim Type (SQL Accounting GL account). For vehicle-linked GL parents (e.g., 906-000 / 960-000), also fill in Vehicle Plate so the per-vehicle sub-account resolves automatically."),
            new WorkflowGuideStep("Approve & Save (Ctrl+S) to Auto-Sync SQL Accounting",
                "For Petty Cash claims ready for payout, set Status to Approved and fill in Payment Account and Payout Date. Saving (Ctrl+S) automatically groups unsynced Approved Petty Cash claims by Payment Account + Payout Date, posts Payment Vouchers to SQL Accounting, and marks them Paid."),
        },
        RulesHeading: "Quick Claim Manager Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("Upload Files First (Avoid Manual Key-In)",
                "Always upload the receipt/invoice in the Folder Tree rather than keying in by hand — it prevents typos, saves time, and ensures every claim has its supporting document attached for audit."),
            new WorkflowGuideRule("Never Delete Claims",
                "Claims are audit-tracked and never deleted. To cancel an invalid or duplicate claim, change its Status to Rejected and Save."),
            new WorkflowGuideRule("Auto-Sync Requirements (Petty Cash)",
                "Only Approved Petty Cash claims that have not yet been synced to ERP are auto-posted on Save. Missing umbrella SQL Account Project or missing Vehicle Plate (for vehicle-linked GLs) will skip that claim with a warning."),
            new WorkflowGuideRule("Tax Codes & Read-Only ERP Rows",
                "Select the matching SQL Accounting tax code (PSV 8%, PSV, PST, PST5, or blank for no tax). Rows already synced or imported from SQL Accounting carry their ERP document reference."),
        },
        AccentColor: Color.FromArgb(180, 83, 9));

    protected override string GetCustomGroupsXml() => @"
                <group id='grpClaimOperations' getLabel='GetCustomLabel'>
                  <toggleButton id='btnToggleFileTree'
                                getLabel='GetCustomLabel'
                                size='large'
                                imageMso='Folder'
                                getScreentip='GetCustomScreentip'
                                getSupertip='GetCustomSupertip'
                                getPressed='GetFileTreePanelPressed'
                                onAction='OnToggleFileTreePanelClicked' />
                </group>";

    protected override string FileTreeManagerKey => "claim";

    protected override void OnFileTreeNavigateToEntity(string entityId) => SheetMapper.SelectClaimRow(entityId);

    // An empty fetch still populates the Claim Types table and the summary sheet.
    protected override bool PopulateWhenEmpty => true;
    protected override bool ShowEmptyLoadDialog => false;

    // =========================================================================
    // 2. EXCEL COMMANDS (must live on a non-generic type)
    // =========================================================================
    [ExcelCommand(Name = "DelayedAutoLoadMacro")]
    public static void DelayedAutoLoadMacro() => Events.RunDelayedAutoLoad();

    [ExcelCommand(Name = "OnHotKeySave")]
    public static void OnHotKeySave() => Events.RunHotKeySave();
}
