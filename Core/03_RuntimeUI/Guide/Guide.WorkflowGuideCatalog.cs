namespace SKSB_App.Core.RuntimeUI.Guide;

/// <summary>Single source of truth for the six Manager workflow guides. Excel-free so Portal and AI help search can read it.</summary>
public static class WorkflowGuideCatalog
{
    // =========================================================================
    // SCHEDULE
    // =========================================================================
    public static WorkflowGuideSpec Schedule { get; } = new(
        WindowTitle: "Daily Dispatch, Attendance & Payroll Guide",
        Subtitle: "One-time setup on the Preference & Daily Dispatch sheets (Skills -> Teams -> Worker Preferences -> Project Requirements -> Daily Dispatch), then follow this 5-step daily sequence to dispatch crews, reconcile punches, and auto-stage monthly hours into SQL Payroll.",
        Steps: new[]
        {
            new WorkflowGuideStep("Select the Working Day & Load from System",
                "Click Previous Day, Today, or Next Day in the Ribbon (or change the date in cells A2/B2). Load from System also pulls new biometric punches from the thumbprint terminal when it is reachable on the office network, and keeps your unsaved drafts (only conflicting drafts are offered for discard). Unscheduled approved check-ins are auto-added to the board (highlighted until saved). Editing past dates is guarded by PastRecordGuard."),
            new WorkflowGuideStep("Assign Workers/Teams & Vehicles on the Daily Schedule",
                "Assign workers/teams and vehicles to Day and Night project slots (enter manual Project Start/End times or premix holes when needed). General projects belong on Project Schedule and Duty/Internal projects belong on Duty Schedule; cross-board placement and duplicate worker assignments block saving until resolved (the exact conflicting cell is highlighted). Recurring slots live on Daily Dispatch (Dispatch Type: Project vs Duty). Use Auto-Assign to Store for anyone left unassigned, Print Schedule for a clean PDF for site supervisors, and Push Schedule to send the saved schedule to linked workers on Telegram immediately (otherwise it auto-pushes at 7:00 PM or 30 min after save)."),
            new WorkflowGuideStep("Review Attendance Entries & Proofs",
                "Review Telegram & WhatsApp check-ins in the Photo / Proof column of Attendance Entries (from Daily Attendances, open a cell's Cell Guide → Source tab and press 'Open in Entries'): double-click (or use the ▾ dropdown) to view the photo, approve the entry, or attach a missing proof. The Server Files pane lists date-sorted AttendanceProofs & ScheduleSheets — drop manual schedule sheets or proofs there. Use the Check-In Sites button for geofence coordinates & GPS policy. WhatsApp check-ins start Pending until set to Approved; void bad punches by setting Review Status = Rejected or Cancelled (with a Review Reason). Add an Override Reason on every Manual override."),
            new WorkflowGuideStep("Check the Automatic Attendance Rollup",
                "Daily Attendances rolls up automatically whenever the board or entries change: shifts, late/early-out half-shifts, overtime (HW1.5), night-shift (I - NW 1.5), Public Holiday multipliers, and extra-project bonuses. Check any blue ⚠ auto-fallback rows and blue auto-fallback times. Staff Nickname is shown across views."),
            new WorkflowGuideStep("Save (Ctrl+S) to Commit & Stage SQL Payroll",
                "Click Save (Ctrl+S) to validate and commit the day's schedule and attendance. Every online Save automatically recalculates the full month (1st–last day) and stages Pending Wages (PT_WA), Pending Overtime (PT_OT), and Pending Unpaid Leave (PT_UL) into SQL Payroll in the background. Click Push Schedule if workers must be notified before the automatic push."),
        },
        RulesHeading: "Quick Attendance & Payroll Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("One-Time Preference Setup",
                "Fill the Preference & Daily Dispatch sheets once, in order: Skills -> Teams -> Worker Preferences -> Project Requirements -> Daily Dispatch. Revisit only when skills, teams, or project needs change."),
            new WorkflowGuideRule("Regular Shift & Paid Leaves",
                "1.0 shift when present on time or on approved paid leave (AL/MC/HL); 0.5 when late or early checkout; 0 when absent or unpaid leave (UL deducted for MONTHLY staff)."),
            new WorkflowGuideRule("Public Holidays",
                "2025–2027 Malaysia & Selangor public holidays are pre-loaded. Everyone (including DW-X daily workers) gets 1.0 paid shift if unworked. If scheduled & worked on a Public Holiday → 2 × regular shift (PH 3.0 for DW-X, +1.0 DAY for MONTHLY on time; late 0.5 pays 1.0× base). Any OT on a Public Holiday is still 1.5× (HW1.5)."),
            new WorkflowGuideRule("Overtime & Night Shifts (Workers only)",
                "Office & Admin never earn OT. Regular OT + premix holes → HW1.5 (1.5×). Night-shift-only day (no day shift) → I - NW 1.5 (1.5×). Extra projects beyond 2 in a day → +0.5 shift (DAY)."),
        },
        AccentColor: GuideManagerPalette.Schedule.Base,
        ManagerKey: "schedule");

    // =========================================================================
    // PROJECT
    // =========================================================================
    public static WorkflowGuideSpec Project { get; } = new(
        WindowTitle: "Project Lifecycle, Files & Cost Guide",
        Subtitle: "No file, no entry — upload project documents in New Entry & Files (or via Portal search / SKSB App -> AI Search: live search and upload-to-manager handoff). Once a file is attached, the entry is editable.",
        Steps: new[]
        {
            new WorkflowGuideStep("Maintain Companies First",
                "Keep client and contractor records up to date on the Companies sheet so they appear in project dropdowns before creating new projects."),
            new WorkflowGuideStep("Upload PO / LOA / Folder in New Entry & Files",
                "Create projects by dropping the PO, LOA, project PDF, folder or .zip into New Entry & Files (or use Portal upload-to-manager) — AI extracts the details into General Projects (iJob / MWO / PVT / Other) or Internal Projects and links the file (inline file attachment overlays show attached files in-cell). Manual rows without a file stay as personal local Drafts on this PC only until a file is attached (double-click Source File or upload in New Entry & Files) or the row is deleted with Delete Row (Ctrl+Shift+D). Rows without a file cannot be committed to the system; once a file is attached, the entry is editable and ready to save (Ctrl+S)."),
            new WorkflowGuideStep("Verify SQL Account Project, Vehicles & Lifecycle Status",
                "Check each project is on the right sheet and that its SQL Account Project code (DP21, CHK, PVT 428, SK, etc.) and other required fields are filled. A vehicle plate in Project Specification auto-links the project to that vehicle. Premix Holes and single-day Workers & Vehicles sync to the Daily Schedule. Status is evaluated by the server: Draft, Planned, Active, Pending_Proof, Work_Done, Pending_Claim, Claimed, Completed."),
            new WorkflowGuideStep("Manage Supporting Files (New Entry & Files, OneDrive, Right-Click)",
                "Upload extra supporting documents in New Entry & Files, OR keep saving files in your OneDrive Shortcuts folders (MWO 2026, KERJA PRIVATE IKA, IJOB current/previous month) — the server syncs them into the matching project about every ~12 minutes. Right-click a file to re-evaluate with AI, open in Report Generator, or jump to its row; click a project's file cell to jump to it in the tree."),
            new WorkflowGuideStep("External Portal Sync (Salesforce, Oracle & Gmail)",
                "Click Project Sync in the Ribbon to see when the last sync ran or trigger a manual sync on demand, then click Load from System to pull new/updated projects."),
            new WorkflowGuideStep("Track Dynamic Costs & Save (Ctrl+S)",
                "Review rolled-up Fuel, Labour, and Claim costs on the project tables and Summary sheet. The Actual Project Cost / Profit / Margin cell dropdown is a view-only toggle for which cost components are included. Then Save (Ctrl+S) to commit; approvals use the unified Review Status (Pending / Approved / Rejected / Cancelled)."),
        },
        RulesHeading: "Quick Project Manager Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("What IS Synced Automatically",
                "• Air Selangor Salesforce (iJob): new iJob work orders, status updates, and cancellations sync automatically every ~30 minutes.\n• Air Selangor Oracle Fusion (MWO & Invoices): Manage Orders & View Invoices sync twice daily (07:30 & 18:30 MYT) across active panel companies — updates existing MWO projects by PO number, auto-creates new DP## rows for unmatched Open / 2026+ POs, attaches HTML PO/Invoice summaries into 01_Award_PO and 05_Claims, and flags Actual Return warnings if an Oracle invoice is missing or differs from SQL Accounting.\n• Gmail (sksb.system@gmail.com): polled every 10 minutes — forwarded Air Selangor/Oracle .xls/.xlsx/.csv/.pdf attachments upload automatically into the same pipeline.\n• OneDrive Shortcuts folders (MWO 2026, KERJA PRIVATE IKA, IJOB): synced every ~12 minutes."),
            new WorkflowGuideRule("What Is NOT Synced Automatically",
                "• Actual Return is NEVER overwritten by Oracle — SQL Accounting (Claims In) stays the sole source of truth; Oracle only attaches its invoice summary and flags warnings when SQL Accounting is missing or differs.\n• Old pre-2026 closed Oracle POs are archived in database history only and are NOT auto-created as new DP## rows.\n• Oracle Service Procurement Work Confirmations have no portal Excel export and are not auto-pulled.\n• Projects manually set to Cancelled are never overwritten by automatic status evaluation."),
            new WorkflowGuideRule("No File, No Entry (Editable Once Attached)",
                "No file, no entry. You cannot save a project entry without a supporting document in New Entry & Files / Source File. Once a file is attached, all editable fields can be reviewed and edited before saving (Ctrl+S)."),
            new WorkflowGuideRule("OneDrive Live Sync (Shortcuts Folders)",
                "Files saved in the existing OneDrive Shortcuts folders (MWO 2026, KERJA PRIVATE IKA, IJOB current/previous month) sync automatically into the matching project every ~12 minutes going forward. Deletions in OneDrive are mirrored to server Trash (after 2 consecutive scans). Use the ☁ OneDrive button in the New Entry & Files pane to open the clean read-only mirror (SKSB_Data/Projects)."),
            new WorkflowGuideRule("General vs. Internal Projects",
                "Operational revenue projects (iJob, MWO, PVT, Other) belong on General Projects; internal non-operational work belongs on Internal Projects. Project Codes are normalized to uppercase."),
            new WorkflowGuideRule("Umbrella SQL Account Mapping",
                "If SQL Account Project is left blank, Claim Manager cannot auto-post Petty Cash PVs for that project and Schedule Manager cannot tag its worked hours to an umbrella code."),
            new WorkflowGuideRule("Provenance & Access",
                "The Cell Guide shows who, when and where each value came from. 5-tier access permissions, column masking and self-delegation control who can view or edit sensitive columns."),
            new WorkflowGuideRule("Upsert-Only Concurrency",
                "Saves use optimistic row-delta concurrency and never silently wipe other users' rows. Use explicit Delete Row in the SKSB App tab when removing a row."),
        },
        AccentColor: GuideManagerPalette.Project.Base,
        ManagerKey: "project");

    // =========================================================================
    // STAFF
    // =========================================================================
    public static WorkflowGuideSpec Staff { get; } = new(
        WindowTitle: "Hours & Monthly Payroll Pipeline",
        Subtitle: "Follow this sequence to keep staff records, attendance hours, and SQL Payroll in sync.",
        Steps: new[]
        {
            new WorkflowGuideStep("Maintain Staff Profiles, Salaries & Leaves in Staff Manager",
                "Maintain employee profiles on All Staffs; salary revisions on Staff Salaries (Salary_Increment file required — Offer Letter for the initial rate, Increment / Confirmation / Adjustment letter for changes); renewals on Vehicle Licenses, Skill Licenses and Work Permits; HR documents in the Staff Files vault; an optional Nickname (shown across Schedule, Claim & Project views); personal details & preferences via My Profile in Portal; and leave entries + approvals on Staff Leaves (Leave_MC file required for Medical / Hospitalization leaves; Annual & Unpaid leaves are file-exempt, and only Approved leaves take effect in Schedules, Payroll & Office fallback)."),
            new WorkflowGuideStep("Attach Source Files & Commit Local Drafts",
                "No file, no entry for file-required tables (Staff Salaries, Vehicle Licenses, Skill Licenses, Work Permits, and Medical / Hospitalization leaves): rows stay as personal local Drafts (✎ Draft · ↑ Attach) on this PC until a file is attached. Once a file is attached, the entry is editable and can be saved (Ctrl+S). Annual & Unpaid leaves are file-exempt. Approve via the unified Review Status; the Cell Guide shows row/cell provenance. Never overwrite historical rows — always add a new row for salary revisions or license/permit renewals."),
            new WorkflowGuideStep("Sync Thumbprint Mapping & Telegram Enrollment",
                "Off-shift, after syncing attendance, click Sync Staff Names to Thumbprint in Staff Manager to map active staff to their thumbprint terminal UIDs and push matching IDs and names. Telegram worker enrollment/linking (for Telegram check-ins and schedule pushes) is managed in Portal (Users & Access / Telegram Enrollment) or via Send Telegram Invite in Staff Manager."),
            new WorkflowGuideStep("Map Umbrella Projects in Project Manager",
                "Ensure every active SKSB project has its SQL Account Project (DP21, CHK, PVT 428, SK, etc.) filled in Project Manager. SQL Payroll tags worked hours and wages using this umbrella code."),
            new WorkflowGuideStep("Daily Schedule, Punches & Roll-Up (Schedule Manager)",
                "In Schedule Manager, Load from System pulls thumbprint terminal punches automatically when reachable. Assign workers on the Daily Schedule (or use Auto-Assign to Store), review/approve Telegram & WhatsApp check-ins via the Photo / Proof cell in Attendance Entries (Daily Attendances rolls up automatically; jump there from its Cell Guide → Source tab), then click Save (Ctrl+S). Every online Save automatically recalculates the full month (1st–last day) and stages Pending Wages (PT_WA), Pending Overtime (PT_OT), and Pending Unpaid Leave (PT_UL) into SQL Payroll in the background."),
            new WorkflowGuideStep("Review & Process Monthly Salary in SQL Payroll",
                "Around the 1st of the month, open SQL Payroll → Payroll → Open Pending Payroll to review the auto-staged rows (individual SKSB project codes & dates appear in each row's Description). Click New Payroll → Process so SQL Payroll computes pay rates, EPF, SOCSO, EIS, PCB, HRDF, payslips, and bank GIRO. Once processed, that month is automatically locked against further overwrites."),
        },
        RulesHeading: "Quick Payroll Rules Reference",
        Rules: new[]
        {
            new WorkflowGuideRule("Regular Shift & Paid Leaves",
                "1.0 shift when present on time or on approved paid leave (AL/MC/HL); 0.5 when late or early checkout; 0 when absent or unpaid leave (UL deducted for MONTHLY staff)."),
            new WorkflowGuideRule("Public Holidays",
                "Everyone (including DW-X daily workers) gets 1.0 paid shift if unworked. If scheduled & worked on a Public Holiday → 2 × regular shift (PH 3.0 for DW-X, +1.0 DAY for MONTHLY on time; late 0.5 pays 1.0× base). Any OT on a Public Holiday is still 1.5× (HW1.5)."),
            new WorkflowGuideRule("Overtime & Night Shifts (Workers only)",
                "Office & Admin never earn OT. Regular OT + premix holes → HW1.5 (1.5×). Night-shift-only day (no day shift) → I - NW 1.5 (1.5×). Extra projects beyond 2 in a day → +0.5 shift (DAY)."),
        },
        AccentColor: GuideManagerPalette.Staff.Base,
        ManagerKey: "staff");

    // =========================================================================
    // VEHICLE
    // =========================================================================
    public static WorkflowGuideSpec Vehicle { get; } = new(
        WindowTitle: "Fleet, Compliance, Fuel & Cost Guide",
        Subtitle: "Follow this sequence to maintain fleet directories, compliance renewals, fuel reconciliation, and read-only cost rollups.",
        Steps: new[]
        {
            new WorkflowGuideStep("Maintain Reference Directories First",
                "Keep Workshops, Insurance Companies, Fuel Company Names, and Fuel Cards up to date before registering vehicles or logging compliance/fuel records."),
            new WorkflowGuideStep("Register Fleet on All Vehicles & Upload VOC / Geran",
                "Add the vehicle on All Vehicles, set Vehicle Type accurately (km odometer vs. machinery hrs), save (Ctrl+S) first, then double-click Source File (or upload via New Entry & Files) to attach the VOC / Geran (inline file attachment overlays show it in-cell) so Status can leave Pending_Document."),
            new WorkflowGuideStep("Log Maintenance, Compliance & Insurance Claims",
                "Record Services/Maintenance, Permits, Road Taxes, Inspections, Insurances, and Insurance Claims on their sheets. Always add a new row for renewals (never overwrite past records); saving auto-assigns a VEH-<PLATE>-... Project Code for Claim Manager linking."),
            new WorkflowGuideStep("Import Monthly Fuel Statements & Reconcile Odometers",
                "Drop PETRONAS or Shell PDF/CSV/Excel/.zip fuel statements into New Entry & Files (or use Portal upload-to-manager / SKSB App -> AI Search) -> reload (Load from System) -> fix any flagged plates -> click Sort & Match Odometers in the Ribbon. Right-click a file to re-evaluate with AI or jump to its row."),
            new WorkflowGuideStep("Save (Ctrl+S) & Review Vehicle Summary",
                "Click Save (Ctrl+S) to commit changes and review proofs, expiring compliance alerts, or warnings in the Validation pane and Vehicle Summary sheet. The Cell Guide shows provenance and Review Status per row."),
        },
        RulesHeading: "Quick Vehicle Manager Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("Directories -> Master -> Child Order",
                "Always add Workshops, Insurance Companies, Fuel Companies, and Fuel Cards first, then All Vehicles, then child compliance/service/fuel logs."),
            new WorkflowGuideRule("Costs Are Read-Only",
                "Vehicle cost totals roll up automatically from Claim Manager and fuel imports—submit vehicle expenses in Claim Manager against the VEH-... Project Code."),
            new WorkflowGuideRule("Never Delete Rows & Add New Rows for Renewals",
                "Historical compliance and service rows are audit-tracked (StackedEntryGuard); always append a new row for every renewal instead of overwriting or deleting rows."),
            new WorkflowGuideRule("VOC / Geran Required to Leave Pending_Document",
                "Save the new vehicle first, then upload its VOC / Geran via Source File / New Entry & Files so Status can transition out of Pending_Document. Once the VOC / Geran (or supporting document) is attached, the entry is editable and can leave Pending_Document."),
        },
        AccentColor: GuideManagerPalette.Vehicle.Base,
        ManagerKey: "vehicle");

    // =========================================================================
    // CLAIM
    // =========================================================================
    public static WorkflowGuideSpec Claim { get; } = new(
        WindowTitle: "Claims, Receipts & SQL Accounting Guide",
        Subtitle: "No file, no entry — upload receipts and invoices in New Entry & Files. Once a file is attached, the entry is editable.",
        Steps: new[]
        {
            new WorkflowGuideStep("Staff: Drop Receipts / Invoices into New Entry & Files",
                "Drop the receipt, invoice, or payment slip into New Entry & Files (or use Portal upload-to-manager). AI auto-extracts date, vendor, amount, tax, and details into Claims Out (Petty Cash, Supplier Payment, Direct Expense) or Claims In (Customer Invoice, Customer Receipt, Other Inflow) and attaches the file (shown via inline attachment overlays). Attached receipts are automatically filed under the project's `05_Claims` folder and linked to the claim — no need to upload them into project folders manually. Rows without a file cannot be committed to the system: they stay as personal local Drafts on this PC only. Once a file is attached, the entry is editable and ready to review and save (Ctrl+S)."),
            new WorkflowGuideStep("Staff: Review Details, Split Claim & Attach Supporting Docs",
                "Review the entry on Claims Out / Claims In: Flow Type, Project (must have an umbrella SQL Account Project), Claim Type (GL) plus Vehicle Plate if the GL is vehicle-linked, and Tax Code. Use Split Claim on the ribbon to split an unsynced claim/invoice into multiple project/GL lines that share the same attached file(s). Attach extra Delivery Orders, Payment Slips, or MCs via New Entry & Files."),
            new WorkflowGuideStep("Approver: Tick Approved",
                "The approver ticks the Approved checkbox (or sets Status = Approved). Mark open supplier invoices Unpaid. For Petty Cash, also fill in Payment Account, Payout Date, and an optional explicit PV No."),
            new WorkflowGuideStep("Press Save to System (Ctrl+S) & Confirm PV Sync",
                "On Save, SKSB prompts you to confirm posting ready Approved Petty Cash claims into SQL Accounting as Payment Vouchers (grouped by explicit PV No, or auto-numbered `PV-xxxxx` per Payment Account + Payout Date; an explicit PV batch containing any unapproved claim is held back until all its lines are approved) and marks them Paid. SQL Accounting stays the single source of truth for PV numbering, GL, and bank reconciliation. Supplier Payments are settled in SQL Accounting and auto-marked Paid on sync."),
            new WorkflowGuideStep("Accounts: Archive Signed PV & Bank Slip in OneDrive",
                "After paying via HLB ConnectFirst, save the signed SQL Accounting PV printout and bank slip into OneDrive `PAYMENT VOUCHER`. SKSB auto-syncs it into `Payment Vouchers / YYYY / YYYY-MM`, links it to matching claims by `PV No`, and shows it under each project's `05_Claims / Payment Vouchers` — no need to re-scan receipts already attached in Claim Manager."),
        },
        RulesHeading: "Quick Claim Manager Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("No File, No Entry (Editable Once Attached)",
                "No file, no entry. You cannot save a claim without a receipt/invoice attached via New Entry & Files. Once a file is attached, all editable fields can be reviewed and edited before saving (Ctrl+S)."),
            new WorkflowGuideRule("New vs Historical Receipts & Payment Vouchers",
                "For new claims, attach individual receipts in Claim Manager (auto-filed to each project's `05_Claims`). For older historical PVs, do not re-upload individual receipts — the linked PV PDF automatically appears under each project's `05_Claims / Payment Vouchers`."),
            new WorkflowGuideRule("Never Delete Rows & Never Type Paid Manually",
                "Claims are audit-tracked and never deleted — set Status = Rejected to cancel an invalid or duplicate claim. Never type Paid by hand; the system sets it after SQL Accounting posting/sync."),
            new WorkflowGuideRule("Petty Cash PV Sync Is Prompted on Ctrl+S",
                "Only Approved (checkbox ticked), not-yet-synced Petty Cash claims are offered for posting after you confirm the PV sync prompt on Save. A missing umbrella SQL Account Project, or a missing Vehicle Plate on vehicle-linked GLs, skips that claim with a warning."),
            new WorkflowGuideRule("Supplier Payments & ERP-Synced Rows Settle in SQL Accounting",
                "Supplier Payments are settled in SQL Accounting, and rows already synced or imported from it carry their ERP document reference and are read-only. Select the matching tax code (PSV 8%, PSV, PST, PST5, or blank for no tax)."),
        },
        AccentColor: GuideManagerPalette.Claim.Base,
        ManagerKey: "claim");

    // =========================================================================
    // INVENTORY
    // =========================================================================
    public static WorkflowGuideSpec Inventory { get; } = new(
        WindowTitle: "Inventory, Tools & Stock Movement Guide",
        Subtitle: "Manage consumable items, reusable tools, storage locations, bin positions, and daily stock movements — with automatic Stock Summary rollups and AI-assisted BRKT PDF extraction.",
        Steps: new[]
        {
            new WorkflowGuideStep("Load Inventory from System",
                "Click Load in the Ribbon (or open from Portal) to pull the latest Locations, Items, Tools, Check In, Check Out, and Stock Summary records from PostgreSQL (or the offline snapshot)."),
            new WorkflowGuideStep("Maintain Locations, Items & Tools",
                "Set up stores/sites on Locations, consumables on Items, and reusable assets on Tools. Fill the optional bin coordinates (Storage Room, Shelf, Row, Col) so storekeepers can locate stock quickly — they combine into Bin Location on Stock Summary."),
            new WorkflowGuideStep("Log Check In & Claim Receipts",
                "Record incoming parts or tools (purchases, returns, transfers in, or positive adjustments) on Check In. When a Check In row links to a Claim Manager claim, the read-only Claim Files column summarizes attached receipts/photos from public.claim_files."),
            new WorkflowGuideStep("Log Check Out or Scan BRKT PDFs",
                "Record outgoing usage, tool issues, transfers out, disposals, or negative adjustments on Check Out. Click Scan BRKT PDFs in the Ribbon to extract parts (Section 7.0) and tools (Section 4.0) from scanned BRKT PDFs into reviewable draft Check Out rows (defaults to projects starting 2026-11-01 or later)."),
            new WorkflowGuideStep("Review Stock Summary & Save (Ctrl+S)",
                "Check Stock Summary for auto-calculated Qty On Hand, Bin Location, Stock Value, and Low Stock alerts. Click Save (Ctrl+S) to validate and commit new and edited records — inventory records are never bulk-deleted."),
        },
        RulesHeading: "Quick Inventory Rules",
        Rules: new[]
        {
            new WorkflowGuideRule("Locations & Bin Coordinates",
                "Storage Room, Shelf, Row, and Col on Items and Tools are optional and format automatically into the combined Bin Location column on Stock Summary."),
            new WorkflowGuideRule("Never Bulk-Deleted",
                "Saving validates and upserts new/edited rows only; existing inventory transactions are never wiped on save."),
            new WorkflowGuideRule("BRKT PDF Extraction",
                "Extracted rows start as reviewable drafts on Check Out. Verify item/tool codes, quantities, and locations before saving (Ctrl+S)."),
            new WorkflowGuideRule("Claim Files (Read-Only)",
                "Claim Files on Check In mirrors attachments linked in Claim Manager (public.claim_files). Upload or change receipt files inside Claim Manager."),
        },
        AccentColor: GuideManagerPalette.Inventory.Base,
        ManagerKey: "inventory");

    // =========================================================================
    // LOOKUP
    // =========================================================================
    public static IReadOnlyDictionary<string, WorkflowGuideSpec> All { get; } =
        new Dictionary<string, WorkflowGuideSpec>(StringComparer.OrdinalIgnoreCase)
        {
            ["schedule"] = Schedule,
            ["project"] = Project,
            ["staff"] = Staff,
            ["vehicle"] = Vehicle,
            ["claim"] = Claim,
            ["inventory"] = Inventory,
        };

    public static WorkflowGuideSpec? GetByManagerKey(string? managerKey)
    {
        string k = (managerKey ?? string.Empty).Trim().ToLowerInvariant();
        if (k.EndsWith("manager", StringComparison.Ordinal)) k = k[..^"manager".Length].Trim();
        return All.TryGetValue(k, out var spec) ? spec : null;
    }
}

/// <summary>Official Microsoft Office "Paper" theme manager swatches (matches Portal cards and .xltx templates).</summary>
public readonly record struct GuideManagerPalette(
    string ManagerKey, Color Base, Color Tint80, Color Primary60, Color SubTopic40, Color Deep25, Color Dark50)
{
    private static Color H(int rgb) => Color.FromArgb((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);

    public static GuideManagerPalette Schedule { get; } = new("schedule", H(0xF3A447), H(0xFDEDDA), H(0xFADBB5), H(0xF8C891), H(0xDD7E0E), H(0x93540A));
    public static GuideManagerPalette Project { get; } = new("project", H(0xA5B592), H(0xEDF0E9), H(0xDBE1D3), H(0xC9D3BE), H(0x7D9263), H(0x536142));
    public static GuideManagerPalette Staff { get; } = new("staff", H(0x809EC2), H(0xE6ECF3), H(0xCCD8E7), H(0xB3C5DA), H(0x4E75A3), H(0x344E6D));
    public static GuideManagerPalette Vehicle { get; } = new("vehicle", H(0xE7BC29), H(0xFAF2D4), H(0xF5E4A9), H(0xF1D77F), H(0xB79315), H(0x7A620E));
    public static GuideManagerPalette Claim { get; } = new("claim", H(0x9C85C0), H(0xEBE7F2), H(0xD7CEE6), H(0xC4B6D9), H(0x7153A1), H(0x4C376B));
    public static GuideManagerPalette Inventory { get; } = new("inventory", H(0x8A995B), H(0xEFF2E5), H(0xD7DEBD), H(0xAEBE7B), H(0x333A1C), H(0x222613));
    public static GuideManagerPalette Default => Staff;

    private static GuideManagerPalette? TryResolve(string? key)
    {
        string k = (key ?? string.Empty).Trim().ToLowerInvariant().Replace(" ", "");
        if (k.EndsWith("manager", StringComparison.Ordinal)) k = k[..^"manager".Length];
        return k switch
        {
            "schedule" => Schedule,
            "project" => Project,
            "staff" => Staff,
            "vehicle" => Vehicle,
            "claim" => Claim,
            "inventory" => Inventory,
            _ => null
        };
    }

    public static GuideManagerPalette ForManager(string? managerKeyOrName) => TryResolve(managerKeyOrName) ?? Default;

    public static GuideManagerPalette ForSpec(WorkflowGuideSpec spec) => ForAccentOrManager(spec.ManagerKey, spec.AccentColor);

    public static GuideManagerPalette ForAccentOrManager(string? managerKey, Color? fallbackAccent)
    {
        var p = TryResolve(managerKey);
        if (p.HasValue) return p.Value;
        if (fallbackAccent is Color c)
        {
            foreach (var cand in new[] { Schedule, Project, Staff, Vehicle, Claim, Inventory })
                if (cand.Base.R == c.R && cand.Base.G == c.G && cand.Base.B == c.B) return cand;
        }
        return Default;
    }
}