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
            new WorkflowGuideStep("Staff: Drop Receipts / Invoices into the Folder Tree",
                "Drop the receipt, invoice, or payment slip into the Folder Tree dropzone (left side). AI auto-extracts date, vendor, amount, tax, and details into Claims Out (Petty Cash, Supplier Payment, Direct Expense) or Claims In (Customer Invoice, Customer Receipt, Other Inflow) and attaches the file. Attached receipts are automatically filed under the project's `05_Claims` folder and linked to the claim — no need to upload them into project folders manually. Key in manually only when no file exists."),
            new WorkflowGuideStep("Staff: Review Details & Attach Supporting Docs",
                "Review the entry on Claims Out / Claims In: Flow Type, Project (must have an umbrella SQL Account Project), Claim Type (GL) plus Vehicle Plate if the GL is vehicle-linked, and Tax Code. Attach extra Delivery Orders, Payment Slips, or MCs via the Folder Tree."),
            new WorkflowGuideStep("Approver: Set Status to Approved",
                "The approver sets Status = Approved. For Petty Cash, also fill in Payment Account and Payout Date."),
            new WorkflowGuideStep("Press Save to System (Ctrl+S)",
                "Approved Petty Cash claims are auto-posted into SQL Accounting as official auto-numbered Payment Vouchers (`PV-xxxxx`, including receipt date, receipt no, and vendor name; grouped by Payment Account + Payout Date) and auto-marked Paid. SQL Accounting stays the single source of truth for PV numbering, GL, and bank reconciliation. Supplier Payments are settled in SQL Accounting and auto-marked Paid on sync."),
            new WorkflowGuideStep("Accounts: Archive Signed PV & Bank Slip in OneDrive",
                "After paying via HLB ConnectFirst, save the signed SQL Accounting PV printout and bank slip into OneDrive `PAYMENT VOUCHER`. SKSB auto-syncs it into `Payment Vouchers / YYYY / YYYY-MM`, links it to matching claims by `PV No`, and shows it under each project's `05_Claims / Payment Vouchers` — no need to re-scan receipts already attached in Claim Manager."),
        },
        RulesHeading: "Quick Claim Manager Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("Upload Files First (Avoid Manual Key-In)",
                "Always upload the receipt/invoice in the Folder Tree rather than keying in by hand — it prevents typos, saves time, and ensures every claim has its supporting document attached for audit."),
            new WorkflowGuideRule("New vs Historical Receipts & Payment Vouchers",
                "For new claims, attach individual receipts in Claim Manager (auto-filed to each project's `05_Claims`). For older historical PVs, do not re-upload individual receipts — the linked PV PDF automatically appears under each project's `05_Claims / Payment Vouchers`."),
            new WorkflowGuideRule("Never Delete Rows & Never Type Paid Manually",
                "Claims are audit-tracked and never deleted — set Status = Rejected to cancel an invalid or duplicate claim. Never type Paid by hand; the system sets it after SQL Accounting posting/sync."),
            new WorkflowGuideRule("Petty Cash Auto-Posts on Ctrl+S",
                "Only Approved, not-yet-synced Petty Cash claims are posted on Save. A missing umbrella SQL Account Project, or a missing Vehicle Plate on vehicle-linked GLs, skips that claim with a warning."),
            new WorkflowGuideRule("Supplier Payments & ERP-Synced Rows Settle in SQL Accounting",
                "Supplier Payments are settled in SQL Accounting, and rows already synced or imported from it carry their ERP document reference and are read-only. Select the matching tax code (PSV 8%, PSV, PST, PST5, or blank for no tax)."),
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
                  <button id='btnSplitClaim'
                          size='large'
                          imageMso='WindowSplitToggle'
                          label='Split Claim'
                          screentip='Split Claim / Invoice'
                          supertip='Split the selected unsynced claim into multiple editable lines sharing the same attached file(s).'
                          onAction='OnSplitClaimClicked' />
                </group>";

    public void OnSplitClaimClicked(IRibbonControl control) =>
        ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.RunSplitActiveClaim());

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
