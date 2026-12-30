namespace SKSB_App.ClaimManager;

using System.Globalization;
using SKSB_App.Core.Localization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

internal static partial class SheetMapper
{
    // =========================================================================
    // 1. CONSTANTS & CACHED STATE
    // =========================================================================
    private static readonly string[] SummarySheetAliases = { "Claim Summary", "ClaimSummary" };
    private const string SummarySheetDefaultName = "Claim Summary";

    // Top-bar parameter cells (labels on row 1, values on row 2).
    private const string SummaryDateRangeCell = "A2";
    private const string SummaryStartDateCell = "B2";
    private const string SummaryEndDateCell = "C2";
    private const string SummaryStatusCell = "D2";
    private const string SummaryProjectCell = "E2";
    private const string SummaryDirectionCell = "F2";
    private const string SummaryCompanyCell = "G2";

    // KPI value cells (labels on row 4, values on row 5).
    private const string KpiTotalCountCell = "A5";
    private const string KpiTotalClaimedCell = "B5";
    private const string KpiDraftTotalCell = "C5";
    private const string KpiApprovedTotalCell = "D5";
    private const string KpiPaidTotalCell = "E5";

    private const string RangeAll = "All";
    private const string RangeCustom = "Custom";
    private static readonly string[] DateRangeOptions =
        { RangeAll, "This Week", "Last Week", "This Month", "Last Month", "This Year", RangeCustom };

    private const string StatusAllActive = "All (excl. Rejected)";
    private const string StatusUnpaid = "Unpaid (Draft + Approved)";
    private static readonly string[] StatusOptions =
        { StatusAllActive, StatusUnpaid, nameof(ClaimStatus.Draft), nameof(ClaimStatus.Pending_Approval), nameof(ClaimStatus.Unpaid), nameof(ClaimStatus.In_Payroll), nameof(ClaimStatus.Approved), nameof(ClaimStatus.Paid), nameof(ClaimStatus.Rejected), nameof(ClaimStatus.Receivable) };

    private const string ScopeAll = "All Cashflow (Out + In)";
    private const string ScopeCashOut = "Cash Out";
    private const string ScopeCashIn = "Cash In";
    private const string ScopeStaffClaims = "Staff Claims (Payroll)";
    private static readonly string[] DirectionOptions = { ScopeAll, ScopeCashOut, ScopeCashIn, ScopeStaffClaims };

    private static List<ClaimRecord> _summaryClaimCache = new();

    // Date Range beats Start / End; filters coalesce with earlier cells winning.
    private static readonly SummarySheetObserver SummaryObserver = new(
        () => Events.ClaimSyncDescriptor,
        SummarySheetAliases,
        new[] { SummaryDateRangeCell, SummaryStartDateCell, SummaryEndDateCell, SummaryStatusCell, SummaryProjectCell, SummaryDirectionCell, SummaryCompanyCell },
        EnsureSummaryCache,
        ApplySummarySelection,
        "ClaimManager");

    // =========================================================================
    // 2. HOOKS (observer + top-bar dropdown providers)
    // =========================================================================
    internal static void RegisterSummaryHooks()
    {
        if (!SummaryObserver.Register()) return;

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryDateRangeCell), _ =>
            new CustomDropdownResult(
                DateRangeOptions.Select(o => new DropdownOption { Raw = o, Display = o, Section = 0 }).ToList(),
                (cell, opt) => { cell.Value2 = opt.Raw; }));

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryStatusCell), _ =>
            new CustomDropdownResult(
                StatusOptions.Select(o => new DropdownOption { Raw = o, Display = o, Section = 0 }).ToList(),
                (cell, opt) => { cell.Value2 = opt.Raw; }));

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryDirectionCell), _ =>
            new CustomDropdownResult(
                DirectionOptions.Select(o => new DropdownOption { Raw = o, Display = o, Section = 0 }).ToList(),
                (cell, opt) => { cell.Value2 = opt.Raw; }));

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryCompanyCell), _ =>
            new CustomDropdownResult(
                new[] { RangeAll }.Concat(ServerSyncCommands.InternalCompanyNames)
                    .Select(o => new DropdownOption { Raw = o, Display = o, Section = 0 }).ToList(),
                (cell, opt) => { cell.Value2 = opt.Raw; }));

        CustomDropdowns.Register(c => SummaryObserver.IsCell(c, SummaryProjectCell), _ =>
        {
            EnsureSummaryCache();
            var withClaims = new HashSet<string>(_summaryClaimCache.Select(x => x.ProjectId), StringComparer.OrdinalIgnoreCase);
            var options = withClaims.Concat(ServerSyncCommands.ProjectSqlMap.Keys)
                .Where(p => !string.IsNullOrWhiteSpace(p))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(p => withClaims.Contains(p) ? 0 : 1).ThenBy(p => p, StringComparer.OrdinalIgnoreCase)
                .Select(p =>
                {
                    bool has = withClaims.Contains(p);
                    string name = ServerSyncCommands.ProjectNameOf(p);
                    return new DropdownOption { Raw = p, Display = name.Length > 0 ? $"{p} — {name}" : p, IsValid = has, Section = has ? 0 : 1 };
                })
                .ToList();
            return new CustomDropdownResult(options, (cell, opt) => { cell.Value2 = opt.Raw; });
        });
    }

    internal static void UnregisterSummaryHooks() => SummaryObserver.Unregister();

    // =========================================================================
    // 2b. GL CODE / CLAIM TYPE DROPDOWNS ("GL Code - Description" with duplicate disambiguator tags)
    // =========================================================================
    internal static void RegisterClaimDropdowns() =>
        CustomDropdowns.Register(IsClaimDropdownCell, BuildClaimDropdown);

    private static bool IsClaimDropdownCell(dynamic singleCell)
    {
        if (SheetOperations.IsTemplateEditMode) return false;
        try
        {
            dynamic? table = null;
            try { table = singleCell.ListObject; } catch { }
            if (table == null) return false;
            if (!IsClaimTable(table.Name?.ToString())) return false;

            dynamic body = table.DataBodyRange;
            if (body == null) return false;
            int row = (int)singleCell.Row, col = (int)singleCell.Column;
            int r0 = (int)body.Row, c0 = (int)body.Column;
            if (row < r0 || row >= r0 + (int)body.Rows.Count || col < c0 || col >= c0 + (int)body.Columns.Count) return false;

            dynamic ws = singleCell.Worksheet;
            string header = ws.Cells[(int)table.HeaderRowRange.Row, col].Value2?.ToString()?.Trim() ?? string.Empty;
            var kind = ClaimDropdownKindOf(header);
            if (kind == ClaimDropdownKind.None) return false;

            return SheetOperations.IsModuleWorkbook((object)ws.Parent, Events.ClaimSyncDescriptor);
        }
        catch { return false; }
    }

    private enum ClaimDropdownKind { None, ClaimType, Project, Files, PvNo, ItemCode }

    private static ClaimDropdownKind ClaimDropdownKindOf(string header)
    {
        if (string.Equals(header, HdrClaimType, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(header, HdrGlCode, StringComparison.OrdinalIgnoreCase)) return ClaimDropdownKind.ClaimType;
        if (string.Equals(header, HdrProjectId, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(header, HdrProjectName, StringComparison.OrdinalIgnoreCase)) return ClaimDropdownKind.Project;
        if (ClaimFilesCoordinator.IsFileColumnHeader(header)) return ClaimDropdownKind.Files;
        if (string.Equals(header, HdrPvNo, StringComparison.OrdinalIgnoreCase)) return ClaimDropdownKind.PvNo;
        if (string.Equals(header, HdrItemCode, StringComparison.OrdinalIgnoreCase)) return ClaimDropdownKind.ItemCode;
        return ClaimDropdownKind.None;
    }

    private static CustomDropdownResult? BuildClaimDropdown(dynamic singleCell)
    {
        try
        {
            string header;
            try
            {
                dynamic t = singleCell.ListObject;
                header = ((dynamic)singleCell.Worksheet).Cells[(int)t.HeaderRowRange.Row, (int)singleCell.Column].Value2?.ToString()?.Trim() ?? string.Empty;
            }
            catch { return null; }
            var kind = ClaimDropdownKindOf(header);
            if (kind == ClaimDropdownKind.Project)
                return BuildProjectDropdown(string.Equals(header, HdrProjectName, StringComparison.OrdinalIgnoreCase));
            if (kind == ClaimDropdownKind.Files) return BuildFilesDropdown();
            if (kind == ClaimDropdownKind.PvNo) return BuildPvNoDropdown(singleCell);
            if (kind == ClaimDropdownKind.ItemCode) return BuildItemCodeDropdown(singleCell);

            ServerSyncCommands.EnsureLookupCaches();
            var types = ServerSyncCommands.CurrentClaimTypes;
            var labels = ClaimTypeRecord.BuildDropdownLabels(types);
            var options = types
                .Where(t => !string.IsNullOrWhiteSpace(t.GlCode))
                .Select(t => new DropdownOption
                {
                    Display = labels.TryGetValue(t.GlCode.Trim(), out string? l) ? l : t.DisplayLabel,
                    Raw = t.GlCode.Trim(),
                    Section = 0,
                    IsValid = true
                })
                .ToList();
            if (options.Count == 0) return null;
            return new CustomDropdownResult(options, (cell, opt) => CommitClaimDropdown(cell, opt.Raw));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim dropdown build failed: {ex.Message}");
            return null;
        }
    }

    /// <summary>Writes both "Claim Type" (clean description) and "GL Code" (vehicle sub-account when a plate is present). Runs with events suppressed.</summary>
    private static void CommitClaimDropdown(dynamic cell, string glCode)
    {
        try
        {
            var t = ServerSyncCommands.FindClaimType(glCode);
            if (t == null) return;

            dynamic table = cell.ListObject;
            dynamic body = table.DataBodyRange;
            int rowIdx = (int)cell.Row - (int)body.Row + 1;

            string ReadText(string header)
            {
                try { return (Convert.ToString(table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Text) ?? string.Empty).Trim(); }
                catch { return string.Empty; }
            }

            // Synced-row guard: ERP-owned rows keep their values (open AP_PI invoices stay editable).
            long.TryParse(ReadText(HdrClaimId), NumberStyles.Any, CultureInfo.InvariantCulture, out long claimId);
            string pvNo = ReadText(HdrPvNo), source = ReadText(HdrSource);
            ClaimRecord? baseline = claimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(claimId) : null;
            bool synced = (baseline != null && ServerSyncCommands.IsClaimSyncedToErp(baseline))
                || string.Equals(source, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase)
                || ServerSyncCommands.IsPvSyncedInErp(pvNo);
            bool openAp = baseline != null && baseline.IsOpenErpInvoice && !ServerSyncCommands.IsPvSyncedInErp(baseline.PvNo);
            if (synced && !openAp)
            {
                AppLogger.Warn("[ClaimManager] Claim Type / GL Code pick ignored: row is already synced to SQL Accounting.");
                SheetOperations.ShowStatusConfirmation("This record is already synced to SQL Accounting; edit it in SQL Accounting instead.");
                return;
            }

            string plate = ServerSyncCommands.VehiclePlateOf(ReadText(HdrProjectId));
            string resolved = ServerDispatcher.ResolveVehicleGlCode(t.GlCode, plate, ServerSyncCommands.CurrentVehicleGlAccounts).ResolvedCode;
            table.ListColumns[HdrClaimType].DataBodyRange.Cells[rowIdx, 1].Value2 = t.Description;
            table.ListColumns[HdrGlCode].DataBodyRange.Cells[rowIdx, 1].Value2 = resolved;

            object wb = ((dynamic)cell.Worksheet).Parent;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var rows = new List<ClaimRecord>();
                    foreach (var sheet in ClaimSheets)
                        if (ReadSheetTableGrid(wb, sheet) is { } g) rows.AddRange(g.ToClaims(sheet));
                    RefreshClaimSummary(wb, rows);
                }
                catch (Exception ex) { AppLogger.Warn($"[ClaimManager] Claim summary refresh after dropdown skipped: {ex.Message}"); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Claim dropdown commit failed", ex);
        }
    }

    // =========================================================================
    // 2a'. ITEM CODE DROPDOWN (inventory items + tools)
    // =========================================================================
    private static CustomDropdownResult? BuildItemCodeDropdown(dynamic singleCell)
    {
        ServerSyncCommands.EnsureLookupCaches();
        var options = ServerSyncCommands.CurrentInventoryChoices
            .Where(e => !string.IsNullOrWhiteSpace(e.Code))
            .Select(e =>
            {
                string label = string.IsNullOrWhiteSpace(e.Name) ? e.Code : $"{e.Code} - {e.Name}";
                return new DropdownOption
                {
                    Display = e.IsTool ? $"{label} [Tool]" : label,
                    Raw = e.Code,
                    Section = e.IsTool ? 1 : 0,
                    IsValid = true
                };
            })
            .ToList();
        if (options.Count == 0) return null;
        return new CustomDropdownResult(options, (cell, opt) => CommitItemCodeDropdown(cell, opt.Raw));
    }

    private static void CommitItemCodeDropdown(dynamic cell, string code)
    {
        try
        {
            dynamic table = cell.ListObject;
            dynamic body = table.DataBodyRange;
            int rowIdx = (int)cell.Row - (int)body.Row + 1;

            string ReadText(string header)
            {
                try { return (Convert.ToString(table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Text) ?? string.Empty).Trim(); }
                catch { return string.Empty; }
            }

            long.TryParse(ReadText(HdrClaimId), NumberStyles.Any, CultureInfo.InvariantCulture, out long claimId);
            string pvNo = ReadText(HdrPvNo), source = ReadText(HdrSource);
            ClaimRecord? baseline = claimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(claimId) : null;
            bool synced = (baseline != null && ServerSyncCommands.IsClaimSyncedToErp(baseline))
                || string.Equals(source, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase)
                || ServerSyncCommands.IsPvSyncedInErp(pvNo);
            bool openAp = baseline != null && baseline.IsOpenErpInvoice && !ServerSyncCommands.IsPvSyncedInErp(baseline.PvNo);
            if (synced && !openAp)
            {
                AppLogger.Warn("[ClaimManager] Item Code pick ignored: row is already synced to SQL Accounting.");
                SheetOperations.ShowStatusConfirmation("This record is already synced to SQL Accounting; edit it in SQL Accounting instead.");
                return;
            }

            cell.Value2 = code;
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Item Code dropdown commit failed", ex);
        }
    }

    // =========================================================================
    // 2b'. PV NO DROPDOWN (ClaimsOutTable: next available PV + unsynced PVs already used in the sheet)
    // =========================================================================
    private static CustomDropdownResult? BuildPvNoDropdown(dynamic singleCell)
    {
        var unsynced = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        try
        {
            dynamic table = singleCell.ListObject;
            object? raw = null;
            try { raw = table.ListColumns[HdrPvNo].DataBodyRange.Value2; } catch { }
            void Count(object? v)
            {
                string pv = (Convert.ToString(v, CultureInfo.InvariantCulture) ?? string.Empty).Trim();
                if (pv.Length == 0 || ServerSyncCommands.IsPvSyncedInErp(pv)) return;
                unsynced[pv] = unsynced.TryGetValue(pv, out int n) ? n + 1 : 1;
            }
            if (raw is object[,] arr)
            {
                int lo0 = arr.GetLowerBound(0), hi0 = arr.GetUpperBound(0), lo1 = arr.GetLowerBound(1);
                for (int r = lo0; r <= hi0; r++) Count(arr[r, lo1]);
            }
            else Count(raw);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] PV No dropdown scan failed: {ex.Message}");
        }

        string nextPv = ServerSyncCommands.ComputeNextAvailablePvNo(unsynced.Keys);
        var options = new List<DropdownOption>();
        if (nextPv.Length > 0)
            options.Add(new DropdownOption { Raw = nextPv, Display = $"{nextPv}  (Next available PV)", Section = 0, IsValid = true });
        foreach (var kv in unsynced.OrderBy(k => k.Key, StringComparer.OrdinalIgnoreCase))
        {
            if (string.Equals(kv.Key, nextPv, StringComparison.OrdinalIgnoreCase)) continue;
            options.Add(new DropdownOption
            {
                Raw = kv.Key,
                Display = $"{kv.Key}  ({kv.Value} {(kv.Value == 1 ? "entry" : "entries")} — unsynced)",
                Section = 1,
                IsValid = true
            });
        }
        if (options.Count == 0) return null;
        return new CustomDropdownResult(options, (cell, opt) => CommitPvNoDropdown(cell, opt.Raw));
    }

    private static void CommitPvNoDropdown(dynamic cell, string pvNo)
    {
        try
        {
            dynamic table = cell.ListObject;
            dynamic body = table.DataBodyRange;
            int rowIdx = (int)cell.Row - (int)body.Row + 1;
            string ReadText(string header)
            {
                try { return (Convert.ToString(table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Text) ?? string.Empty).Trim(); }
                catch { return string.Empty; }
            }

            // Synced-row guard: PV No of an ERP-synced row is owned by SQL Accounting.
            long.TryParse(ReadText(HdrClaimId), NumberStyles.Any, CultureInfo.InvariantCulture, out long claimId);
            ClaimRecord? baseline = claimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(claimId) : null;
            bool synced = (baseline != null && ServerSyncCommands.IsClaimSyncedToErp(baseline))
                || string.Equals(ReadText(HdrSource), ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase)
                || ServerSyncCommands.IsPvSyncedInErp(ReadText(HdrPvNo));
            if (synced)
            {
                AppLogger.Warn("[ClaimManager] PV No pick ignored: row is already synced to SQL Accounting.");
                SheetOperations.ShowStatusConfirmation("This record is already synced to SQL Accounting; edit it in SQL Accounting instead.");
                return;
            }
            cell.Value2 = pvNo;
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] PV No dropdown commit failed", ex);
        }
    }

    // =========================================================================
    // 2c. PROJECT CODE / PROJECT NAME DROPDOWN (with Start Date) + CLAIM FILES DROPDOWN
    // =========================================================================
    private const string FileActionUpload = "__UPLOAD__";
    private const string FileActionOpenTree = "__OPEN_TREE__";
    private const string FilePickPrefix = "FILE:";

    private static CustomDropdownResult? BuildProjectDropdown(bool byName)
    {
        ServerSyncCommands.EnsureLookupCaches();
        var options = ServerSyncCommands.ProjectSqlMap.Keys
            .Where(k => !string.IsNullOrWhiteSpace(k))
            .OrderByDescending(k => ServerSyncCommands.ProjectStartDateOf(k) ?? DateOnly.MinValue)
            .ThenBy(k => k, StringComparer.OrdinalIgnoreCase)
            .Select((code, i) =>
            {
                string name = ServerSyncCommands.ProjectNameOf(code);
                DateOnly? start = ServerSyncCommands.ProjectStartDateOf(code);
                string date = start.HasValue ? $" ({start.Value.ToString("dd MMM yyyy", CultureInfo.InvariantCulture)})" : string.Empty;
                string display = byName
                    ? (name.Length > 0 ? $"{name} [{code}]" : code) + date
                    : code + (name.Length > 0 ? $" — {name}" : string.Empty) + date;
                return new DropdownOption { Raw = code, Display = display, Section = i, IsValid = true };
            })
            .ToList();
        if (options.Count == 0) return null;
        return new CustomDropdownResult(options, (cell, opt) => CommitProjectDropdown(cell, opt.Raw));
    }

    private static void CommitProjectDropdown(dynamic cell, string code)
    {
        try
        {
            dynamic table = cell.ListObject;
            dynamic body = table.DataBodyRange;
            int rowIdx = (int)cell.Row - (int)body.Row + 1;
            string ReadText(string header)
            {
                try { return (Convert.ToString(table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Text) ?? string.Empty).Trim(); }
                catch { return string.Empty; }
            }

            // Synced-row guard (same rule as the Claim Type / GL Code dropdown).
            long.TryParse(ReadText(HdrClaimId), NumberStyles.Any, CultureInfo.InvariantCulture, out long claimId);
            ClaimRecord? baseline = claimId > 0 ? ServerSyncCommands.TryGetBaselineClaim(claimId) : null;
            bool synced = (baseline != null && ServerSyncCommands.IsClaimSyncedToErp(baseline))
                || string.Equals(ReadText(HdrSource), ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase)
                || ServerSyncCommands.IsPvSyncedInErp(ReadText(HdrPvNo));
            bool openAp = baseline != null && baseline.IsOpenErpInvoice && !ServerSyncCommands.IsPvSyncedInErp(baseline.PvNo);
            if (synced && !openAp)
            {
                SheetOperations.ShowStatusConfirmation("This record is already synced to SQL Accounting; edit it in SQL Accounting instead.");
                return;
            }

            string key = RowDelta.NormUpperKey(code);
            table.ListColumns[HdrProjectId].DataBodyRange.Cells[rowIdx, 1].Value2 = key;
            try
            {
                dynamic nameCell = table.ListColumns[HdrProjectName].DataBodyRange.Cells[rowIdx, 1];
                if (!(bool)nameCell.HasFormula) nameCell.Value2 = ServerSyncCommands.ProjectNameOf(key);
            }
            catch { /* Project Name column absent */ }

            // Vehicle project -> re-resolve the per-vehicle GL sub-account (as AutoFillClaimRows does).
            string plate = ServerSyncCommands.VehiclePlateOf(key);
            if (plate.Length > 0)
            {
                var t = ServerSyncCommands.FindClaimType(ReadText(HdrClaimType));
                if (t != null && !string.IsNullOrWhiteSpace(t.GlCode))
                    table.ListColumns[HdrGlCode].DataBodyRange.Cells[rowIdx, 1].Value2 =
                        ServerDispatcher.ResolveVehicleGlCode(t.GlCode, plate, ServerSyncCommands.CurrentVehicleGlAccounts).ResolvedCode;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Project dropdown commit failed", ex);
        }
    }

    private static CustomDropdownResult BuildFilesDropdown()
    {
        var options = new List<DropdownOption>
        {
            new() { Raw = FileActionUpload, Display = "⬆ Upload file from PC…", Section = 0, IsValid = true },
            new() { Raw = FileActionOpenTree, Display = "📂 Open in Folder Tree", Section = 0, IsValid = true }
        };
        try
        {
            var tree = Task.Run(() => SKSB_App.Core.Integration.Files.FileTreeClient.GetTreeAsync("claim", refresh: false)).GetAwaiter().GetResult();
            var seen = new HashSet<long>();
            void Walk(IEnumerable<SKSB_App.Core.Integration.Files.FileTreeNodeDto> nodes)
            {
                foreach (var n in nodes)
                {
                    if (!n.IsFolder && n.FileId is > 0 && seen.Add(n.FileId.Value)
                        && ((n.RelativePath ?? string.Empty).StartsWith("_Inbox/", StringComparison.OrdinalIgnoreCase)
                            || string.IsNullOrWhiteSpace(n.LinkedEntityId)
                            || n.TrackingState is "New" or "Failed"))
                    {
                        string hint = n.TrackingState is "New" or "Failed" ? $" ({n.TrackingState})" : string.Empty;
                        options.Add(new DropdownOption
                        {
                            Raw = $"{FilePickPrefix}{n.FileId.Value}|{n.Name}",
                            Display = $"📄 {n.Name}{hint}",
                            Section = 1,
                            IsValid = true
                        });
                    }
                    if (n.Children.Count > 0) Walk(n.Children);
                }
            }
            Walk(tree.Nodes);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim Files dropdown: Folder Tree unavailable ({ex.Message}); showing actions only.");
        }
        return new CustomDropdownResult(options, (cell, opt) => CommitFileDropdown(cell, opt.Raw), AllowOnLockedCell: true);
    }

    /// <summary>Opens the file picker and uploads/queues the chosen file(s) for the claim row of <paramref name="cell"/> (dropdown "Upload" + double-click). Macro thread only.</summary>
    internal static void PromptAttachClaimFiles(dynamic cell) => CommitFileDropdown(cell, FileActionUpload);

    private static void CommitFileDropdown(dynamic cell, string raw)
    {
        try
        {
            if (raw == FileActionOpenTree) { ClaimFileActionOverlay.OpenCellInTree(cell); return; }

            dynamic table = cell.ListObject;
            dynamic body = table.DataBodyRange;
            int rowIdx = (int)cell.Row - (int)body.Row + 1;
            string ReadText(string header)
            {
                try { return (Convert.ToString(table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Text) ?? string.Empty).Trim(); }
                catch { return string.Empty; }
            }
            object? ReadValue(string header)
            {
                try { return table.ListColumns[header].DataBodyRange.Cells[rowIdx, 1].Value2; }
                catch { return null; }
            }
            long.TryParse(ReadText(HdrClaimId), NumberStyles.Any, CultureInfo.InvariantCulture, out long claimId);
            string projectId = RowDelta.NormUpperKey(ReadText(HdrProjectId));

            void ShowCell(ClaimRecord fresh)
            {
                string text = ClaimFilesCoordinator.DisplayFor(fresh);
                cell.Value2 = text;
                FileButtonCellStyler.StyleSingleCell(cell, ClaimFilesCoordinator.ClassifyCellLabel(text));
            }

            if (raw.StartsWith(FilePickPrefix, StringComparison.Ordinal))
            {
                string[] parts = raw.Substring(FilePickPrefix.Length).Split('|', 2);
                if (!long.TryParse(parts[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out long fileId) || fileId <= 0) return;
                string fileName = parts.Length > 1 ? parts[1] : string.Empty;
                SheetOperations.UnfreezeForModal();
                if (claimId <= 0)
                {
                    MessageBox.Show(ExcelOwnerWindow.TryCreate(), Loc.T("claim.files.saveFirst"),
                        Loc.T("claim.files.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                var fresh = ServerSyncCommands.AttachFilesToSavedClaim(claimId, new[] { new ClaimFileLink(fileId, fileName) });
                if (fresh == null)
                {
                    MessageBox.Show(ExcelOwnerWindow.TryCreate(), Loc.T("claim.files.claimNotFound", claimId), Loc.T("claim.files.title"),
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                ShowCell(fresh);
                SKSB_App.Core.RuntimeUI.FileTree.FileTreeTaskPaneManager.RefreshActiveIfVisible();
                return;
            }

            if (raw != FileActionUpload || SKSB_App.Core.Integration.Auth.AuthContext.IsCurrentWorkbookReadOnly) return;

            decimal amount = 0m;
            try { amount = Convert.ToDecimal(ReadValue(HdrAmount) ?? 0m, CultureInfo.InvariantCulture); } catch { }
            DateOnly? receiptDate = null;
            if (ReadValue(HdrReceiptDate) is double oa && oa > 0) receiptDate = DateOnly.FromDateTime(DateTime.FromOADate(oa));
            long.TryParse(ReadText(HdrStaffId), NumberStyles.Any, CultureInfo.InvariantCulture, out long staffId);
            var probe = new ClaimRecord
            {
                ClaimId = claimId,
                ReceiptDate = receiptDate,
                ProjectId = projectId,
                StaffId = staffId,
                ClaimType = ReadText(HdrClaimType),
                ResolvedGlCode = ReadText(HdrGlCode),
                Amount = amount,
                ReceiptNo = ReadText("Receipt / Inv No"),
                Description = ReadText(HdrDescription)
            };

            SheetOperations.UnfreezeForModal();
            string[] paths;
            using (var dlg = new OpenFileDialog { Title = "Select claim file(s)", Filter = ClaimFilesCoordinator.ReceiptFileFilter, Multiselect = true, CheckFileExists = true })
            {
                if (dlg.ShowDialog(ExcelOwnerWindow.TryCreate()) != DialogResult.OK) return;
                paths = dlg.FileNames;
            }
            if (paths.Length == 0) return;

            if (claimId > 0)
            {
                bool ok = ClaimFilesCoordinator.TryUploadAndLinkMany(claimId, projectId, probe.Description, receiptDate ?? DateOnly.FromDateTime(DateTime.Today),
                    paths.Select(p => (p, ClaimDocTypes.Receipt)), ClaimFilesCoordinator.SourceManual, out string err);
                if (!ok)
                    MessageBox.Show(ExcelOwnerWindow.TryCreate(), Loc.T("claim.files.uploadPartial", err), Loc.T("claim.files.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                var fresh = ServerSyncCommands.TryGetBaselineClaim(claimId);
                if (fresh != null) ShowCell(fresh);
                SKSB_App.Core.RuntimeUI.FileTree.FileTreeTaskPaneManager.RefreshActiveIfVisible();
            }
            else
            {
                foreach (string p in paths)
                    ClaimFilesCoordinator.QueueForNewClaim(probe, p, ClaimFilesCoordinator.SourceManual);
                ShowCell(probe);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ClaimManager] Claim Files dropdown commit failed", ex);
        }
    }

    // =========================================================================
    // 3. CONTEXT INITIALISATION & REFRESH
    // =========================================================================
    private static void InitializeClaimSummaryContext(object wbObj, List<ClaimRecord> claims)
    {
        try
        {
            _summaryClaimCache = claims?.ToList() ?? new List<ClaimRecord>();
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, SummarySheetDefaultName);
            if (ws == null) return;
            if (SummaryCellHelper.ReadText(ws, SummaryDateRangeCell).Length == 0) ws.Range[SummaryDateRangeCell].Value2 = RangeAll;
            if (SummaryCellHelper.ReadText(ws, SummaryStatusCell).Length == 0) ws.Range[SummaryStatusCell].Value2 = StatusAllActive;
            if (SummaryCellHelper.ReadText(ws, SummaryDirectionCell).Length == 0) ws.Range[SummaryDirectionCell].Value2 = ScopeAll;
            if (SummaryCellHelper.ReadText(ws, SummaryCompanyCell).Length == 0) ws.Range[SummaryCompanyCell].Value2 = RangeAll;
            WriteSummary(ws);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim Summary init warning: {ex.Message}");
        }
    }

    /// <summary>Re-renders the Claim Summary from fresh ClaimsTable rows (macro thread, own frozen scope).</summary>
    private static void RefreshClaimSummary(object wbObj, List<ClaimRecord> claims)
    {
        try
        {
            _summaryClaimCache = claims;
            dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wbObj, SummarySheetAliases, SummarySheetDefaultName);
            if (ws == null) return;
            SummaryObserver.ApplyFrozen(ws, SummaryStatusCell);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim Summary refresh warning: {ex.Message}");
        }
    }

    /// <summary>
    /// Merges freshly saved claims into the summary cache (replace by Claim ID; a newly inserted claim replaces its
    /// blank-ID placeholder) and re-renders the Claim Summary (macro thread). Used by the surgical post-save patch.
    /// </summary>
    private static void UpsertSummaryCacheAndRefresh(object wbObj, IReadOnlyList<ClaimRecord> touchedClaims)
    {
        EnsureSummaryCache();
        var merged = _summaryClaimCache.ToList();
        var indexById = new Dictionary<long, int>();
        for (int i = 0; i < merged.Count; i++)
            if (merged[i].ClaimId > 0) indexById.TryAdd(merged[i].ClaimId, i);

        static string PlaceholderKey(ClaimRecord c) => string.Join("|",
            c.ReceiptDate?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty,
            RowDelta.NormUpperKey(c.ProjectId),
            c.StaffId.ToString(CultureInfo.InvariantCulture),
            ServerSyncCommands.ResolveParentGlCode(c).ToUpperInvariant(),
            decimal.Round(c.Amount, 2).ToString("0.00", CultureInfo.InvariantCulture));

        foreach (var c in touchedClaims)
        {
            if (c.ClaimId > 0 && indexById.TryGetValue(c.ClaimId, out int idx))
            {
                merged[idx] = c;
                continue;
            }
            string key = PlaceholderKey(c);
            int placeholder = merged.FindIndex(x => x.ClaimId <= 0 && PlaceholderKey(x) == key);
            if (placeholder >= 0) merged[placeholder] = c;
            else merged.Add(c);
            if (c.ClaimId > 0) indexById[c.ClaimId] = placeholder >= 0 ? placeholder : merged.Count - 1;
        }

        RefreshClaimSummary(wbObj, merged);
    }

    private static void EnsureSummaryCache()
    {
        if (_summaryClaimCache.Count > 0) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? wb = xlApp.ActiveWorkbook;
            if (wb == null) return;
            var all = new List<ClaimRecord>();
            foreach (var sheet in ClaimSheets)
            {
                SheetTableGrid? grid = ReadSheetTableGrid((object)wb, sheet);
                if (grid != null) all.AddRange(grid.ToClaims(sheet));
            }
            _summaryClaimCache = all;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimManager] Claim Summary cache load failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 4. SELECTION LOGIC (observer + freeze + re-entrancy guard: SummarySheetObserver)
    // =========================================================================
    private static void ApplySummarySelection(dynamic ws, string source)
    {
        if (source == SummaryDateRangeCell)
        {
            string preset = SummaryCellHelper.ReadText(ws, SummaryDateRangeCell);
            if (DatePresetRangeResolver.TryResolvePreset(preset, DateOnly.FromDateTime(DateTime.Today), out var from, out var to))
            {
                SummaryCellHelper.WriteDate(ws, SummaryStartDateCell, from);
                SummaryCellHelper.WriteDate(ws, SummaryEndDateCell, to);
            }
            else if (string.Equals(preset, RangeAll, StringComparison.OrdinalIgnoreCase) || preset.Length == 0)
            {
                SummaryCellHelper.ClearCells(ws, SummaryStartDateCell, SummaryEndDateCell);
            }
        }
        else if (source == SummaryStartDateCell || source == SummaryEndDateCell)
        {
            // A manual date edit switches the preset to Custom.
            try { ws.Range[SummaryDateRangeCell].Value2 = RangeCustom; } catch { }
        }

        WriteSummary(ws);
    }

    private static void WriteSummary(dynamic ws)
    {
        DateOnly? from = SummaryCellHelper.ReadDate(ws, SummaryStartDateCell);
        DateOnly? to = SummaryCellHelper.ReadDate(ws, SummaryEndDateCell);
        string status = SummaryCellHelper.ReadText(ws, SummaryStatusCell);
        string project = RowDelta.NormUpperKey(SummaryCellHelper.ReadText(ws, SummaryProjectCell));
        string dir = SummaryCellHelper.ReadText(ws, SummaryDirectionCell);
        string company = SummaryCellHelper.ReadText(ws, SummaryCompanyCell);
        bool byCompany = company.Length > 0 && !string.Equals(company, RangeAll, StringComparison.OrdinalIgnoreCase);

        // Scope: "All" excludes deferred Staff Claims so they are not double-counted against generated Payroll Payout rows.
        bool InScope(ClaimRecord c) => dir switch
        {
            ScopeCashOut or ClaimDirections.Out => string.Equals(c.Direction, ClaimDirections.Out, StringComparison.OrdinalIgnoreCase) && !c.IsStaffClaim,
            ScopeCashIn or ClaimDirections.In => string.Equals(c.Direction, ClaimDirections.In, StringComparison.OrdinalIgnoreCase),
            ScopeStaffClaims => string.Equals(c.Direction, ClaimDirections.Out, StringComparison.OrdinalIgnoreCase) && c.IsStaffClaim,
            _ => !c.IsStaffClaim
        };

        // Date + project + company scope (KPIs per status ignore the status filter).
        var scoped = _summaryClaimCache.Where(c =>
                (!from.HasValue || c.ReceiptDate >= from.Value) &&
                (!to.HasValue || c.ReceiptDate <= to.Value) &&
                (project.Length == 0 || string.Equals(c.ProjectId, project, StringComparison.OrdinalIgnoreCase)) &&
                (!byCompany || string.Equals(c.PayingCompany, company, StringComparison.OrdinalIgnoreCase)) &&
                InScope(c))
            .ToList();
        var filtered = scoped.Where(c => MatchesStatus(c, status)).ToList();

        decimal Sum(IEnumerable<ClaimRecord> list) => list.Sum(c => c.Amount + c.TaxAmount);
        try { ws.Range[KpiTotalCountCell].Value2 = (double)filtered.Count; } catch { }
        try { ws.Range[KpiTotalClaimedCell].Value2 = (double)Sum(filtered); } catch { }
        try { ws.Range[KpiDraftTotalCell].Value2 = (double)Sum(scoped.Where(c => c.Status == ClaimStatus.Pending_Approval && c.ReviewStatus == ReviewStatus.Pending_Review)); } catch { }
        try
        {
            ws.Range[KpiApprovedTotalCell].Value2 = (double)Sum(scoped.Where(c =>
                c.Status is ClaimStatus.Unpaid or ClaimStatus.In_Payroll or ClaimStatus.Receivable
                || (c.ReviewStatus == ReviewStatus.Approved && c.Status is not (ClaimStatus.Paid or ClaimStatus.Settled or ClaimStatus.Rejected))));
        }
        catch { }
        try { ws.Range[KpiPaidTotalCell].Value2 = (double)Sum(scoped.Where(c => c.Status is ClaimStatus.Paid or ClaimStatus.Settled)); } catch { }

        var rows = BuildSummaryRows(filtered);
        TableMapper.PopulateTableSafe<ClaimSummaryRow>((object)ws, rows, SummaryTableName);
    }

    private static bool MatchesStatus(ClaimRecord c, string statusFilter)
    {
        if (c.Status == ClaimStatus.Settled) return false;
        if (statusFilter.Length == 0 || string.Equals(statusFilter, StatusAllActive, StringComparison.OrdinalIgnoreCase))
            return c.Status != ClaimStatus.Rejected;
        if (string.Equals(statusFilter, StatusUnpaid, StringComparison.OrdinalIgnoreCase))
            return c.Status is ClaimStatus.Draft or ClaimStatus.Pending_Approval or ClaimStatus.Unpaid or ClaimStatus.In_Payroll or ClaimStatus.Approved;
        if (string.Equals(statusFilter, nameof(ClaimStatus.Approved), StringComparison.OrdinalIgnoreCase))
            return (c.ReviewStatus == ReviewStatus.Approved || c.Status == ClaimStatus.Approved) && c.ReviewStatus != ReviewStatus.Rejected && c.Status is not (ClaimStatus.Paid or ClaimStatus.Rejected);
        return Enum.TryParse<ClaimStatus>(statusFilter, ignoreCase: true, out var s) ? c.Status == s : c.Status != ClaimStatus.Rejected;
    }

    private sealed class GlFlowComparer : IEqualityComparer<(string Gl, string Flow)>
    {
        public bool Equals((string Gl, string Flow) x, (string Gl, string Flow) y) =>
            string.Equals(x.Gl, y.Gl, StringComparison.OrdinalIgnoreCase) && string.Equals(x.Flow, y.Flow, StringComparison.OrdinalIgnoreCase);
        public int GetHashCode((string Gl, string Flow) k) =>
            HashCode.Combine(StringComparer.OrdinalIgnoreCase.GetHashCode(k.Gl), StringComparer.OrdinalIgnoreCase.GetHashCode(k.Flow));
    }

    /// <summary>One row per claim type (GL code), ordered by total descending; '% of Total' is a fraction (format as %).</summary>
    internal static List<ClaimSummaryRow> BuildSummaryRows(IEnumerable<ClaimRecord> claims)
    {
        var list = claims.ToList();
        decimal grand = list.Sum(c => c.Amount + c.TaxAmount);
        return list
            .GroupBy(c =>
            {
                string gl = ServerSyncCommands.ResolveParentGlCode(c);
                return gl.Length > 0 ? (Gl: gl, Flow: string.Empty) : (Gl: string.Empty, Flow: c.FlowType ?? string.Empty);
            }, new GlFlowComparer())
            .Select(g =>
            {
                bool byFlow = g.Key.Gl.Length == 0;
                var type = byFlow ? null : ServerSyncCommands.FindClaimType(g.Key.Gl);
                decimal amount = g.Sum(c => c.Amount);
                decimal tax = g.Sum(c => c.TaxAmount);
                return new ClaimSummaryRow
                {
                    ClaimType = byFlow ? g.Key.Flow : type?.Description ?? g.Select(c => c.ClaimType).FirstOrDefault(t => t.Length > 0) ?? g.Key.Gl,
                    GlCode = byFlow ? g.Select(c => c.Direction).FirstOrDefault(d => !string.IsNullOrEmpty(d)) ?? string.Empty : g.Key.Gl,
                    ClaimCount = g.Count(),
                    AmountExTax = amount,
                    TaxAmount = tax,
                    TotalAmount = amount + tax,
                    PercentOfTotal = grand == 0m ? 0m : decimal.Round((amount + tax) / grand, 4)
                };
            })
            .OrderByDescending(r => r.TotalAmount)
            .ThenBy(r => r.GlCode, StringComparer.Ordinal)
            .ToList();
    }
}
