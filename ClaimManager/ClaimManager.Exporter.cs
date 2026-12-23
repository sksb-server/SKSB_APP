namespace SKSB_App.ClaimManager;

using System.Drawing;
using System.Globalization;
using System.Text;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>
/// User-confirmed post-save SQL Accounting sync: after a Save, lists the Approved, unsynced Petty Cash claims grouped
/// into Payment Vouchers (explicit PV No, or auto-numbered per Payment Account + payout date) and, only when the user
/// confirms, posts them via the server-side SqlAccBridge and soft-links each row to its GL_CBDTL line.
/// </summary>
internal static class ClaimExporter
{
    private const string Module = "ClaimManager";
    private const string HeaderDescription = "PETTY CASH";
    private const int MaxDescriptionLength = 200;
    private const string AutoPvLabel = "(auto PV)";

    private sealed record PvItem(ClaimRecord Claim, SqlAccPvLineRequest Line);

    private sealed record PvBatch(string ExplicitPvNo, string PmGl, DateOnly DocDate, List<PvItem> Items)
    {
        public string DisplayPv => ExplicitPvNo.Length > 0 ? ExplicitPvNo : AutoPvLabel;
        public decimal Total => Items.Sum(i => i.Line.Amount + i.Line.TaxAmount);
    }

    /// <summary>
    /// Prompts the user to sync ready PVs to SQL Accounting. Returns the claims marked Paid (empty when the user
    /// clicked "Not Yet" or nothing was ready); <paramref name="warningMessage"/> is set when anything was blocked,
    /// skipped or failed. Must run on the Excel macro thread. Never throws.
    /// </summary>
    internal static List<ClaimRecord> PromptAndSyncApprovedPvs(out string? warningMessage)
    {
        warningMessage = null;
        var paid = new List<ClaimRecord>();
        var warnings = new List<string>();

        try
        {
            var approved = ServerSyncCommands.GetUnsyncedApprovedPettyCashClaims()
                .Where(c => !c.IsFromSqlAccounting).ToList();
            if (approved.Count == 0) return paid;

            // ---- PV batches containing an unapproved claim are held back entirely.
            var blockedPvKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var c in ServerSyncCommands.GetUnsyncedPettyCashClaims())
            {
                string key = PvKeyOf(c);
                if (key.Length == 0 || c.ReviewStatus == ReviewStatus.Approved) continue;
                if (!approved.Any(a => PvKeyOf(a) == key)) continue;
                if (blockedPvKeys.Add(key))
                    warnings.Add($"PV '{key}' cannot be synced because Claim #{c.ClaimId.ToString(CultureInfo.InvariantCulture)} is not approved yet. Set Review Status to 'Approved' first.");
            }

            // ---- Build lines (SQL Account Project + GL code required).
            var vehicleGl = ServerSyncCommands.CurrentVehicleGlAccounts;
            var ready = new List<(PvItem Item, string PvKey, string PmGl, DateOnly DocDate)>();
            var noProject = new List<ClaimRecord>();
            var noGl = new List<ClaimRecord>();
            foreach (var c in approved)
            {
                string pvKey = PvKeyOf(c);
                if (pvKey.Length > 0 && blockedPvKeys.Contains(pvKey)) continue;

                string sqlProject = (c.SqlAccountProject ?? string.Empty).Trim();
                if (sqlProject.Length == 0) sqlProject = ServerSyncCommands.SqlProjectOf(c.ProjectId);
                if (sqlProject.Length == 0) { noProject.Add(c); continue; }

                var (glCode, _) = ServerDispatcher.ResolveVehicleGlCode(ServerSyncCommands.ResolveParentGlCode(c), c.VehiclePlate, vehicleGl);
                if (string.IsNullOrWhiteSpace(glCode)) { noGl.Add(c); continue; }

                string pmGl = ServerSyncCommands.ResolvePaymentMethodGl(c.PaymentAccount, c.PaymentMethodGl);
                DateOnly docDate = c.PayoutDate ?? DateOnly.FromDateTime(DateTime.Today);
                string payee = PayeeOf(c);
                var line = new SqlAccPvLineRequest(c.ClaimId, glCode, sqlProject, BuildDescription(c, payee),
                    (c.TaxCode ?? string.Empty).Trim(), decimal.Round(c.TaxAmount, 2), decimal.Round(c.Amount, 2),
                    c.ReceiptDate?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty,
                    (c.ReceiptNo ?? string.Empty).Trim(), (c.VendorName ?? string.Empty).Trim());
                ready.Add((new PvItem(c, line), pvKey, pmGl, docDate));
            }
            if (noProject.Count > 0)
                warnings.Add($"No SQL Account Project mapped in Project Manager for: {Labels(noProject)}.");
            if (noGl.Count > 0)
                warnings.Add($"No GL code for claim type: {Labels(noGl)}.");

            // ---- Group: explicit PV No -> one batch per PV; blank PV No -> one auto-numbered batch per (Payment Account, date).
            var batches = new List<PvBatch>();
            foreach (var g in ready.Where(r => r.PvKey.Length > 0).GroupBy(r => r.PvKey, StringComparer.OrdinalIgnoreCase))
            {
                var heads = g.Select(r => (r.PmGl, r.DocDate)).Distinct().ToList();
                if (heads.Count > 1)
                {
                    warnings.Add($"PV '{g.Key}' cannot be synced because its entries have different Payment Accounts or Payout Dates. Make them match first.");
                    continue;
                }
                batches.Add(new PvBatch(g.Key, heads[0].PmGl, heads[0].DocDate, OrderItems(g.Select(r => r.Item))));
            }
            foreach (var g in ready.Where(r => r.PvKey.Length == 0).GroupBy(r => (r.PmGl, r.DocDate)))
                batches.Add(new PvBatch(string.Empty, g.Key.PmGl, g.Key.DocDate, OrderItems(g.Select(r => r.Item))));

            // ---- Explicit PV numbers must not already exist in SQL Accounting.
            if (batches.Any(b => b.ExplicitPvNo.Length > 0))
            {
                var fb = new FirebirdAccountingService();
                foreach (var b in batches.Where(b => b.ExplicitPvNo.Length > 0).ToList())
                {
                    bool exists = ServerSyncCommands.IsPvSyncedInErp(b.ExplicitPvNo);
                    if (!exists)
                    {
                        try { exists = fb.CheckPvExportReadiness(b.ExplicitPvNo, b.PmGl).PvNoExists; }
                        catch (Exception ex) { AppLogger.Warn($"[{Module}] PV precheck for {b.ExplicitPvNo} skipped: {ex.Message}"); }
                    }
                    if (!exists) continue;
                    batches.Remove(b);
                    warnings.Add($"PV No '{b.ExplicitPvNo}' already exists in SQL Accounting. Choose from the dropdown instead.");
                }
            }

            batches = batches.OrderBy(b => b.DocDate).ThenBy(b => b.DisplayPv, StringComparer.OrdinalIgnoreCase).ToList();

            if (batches.Count > 0)
            {
                SheetOperations.UnfreezeForModal();
                if (ConfirmSync(batches))
                {
                    string? failure = null;
                    foreach (var b in batches)
                    {
                        try
                        {
                            var resp = SqlAccBridgeClient.PostPaymentVoucher(b.DocDate, b.PmGl, HeaderDescription,
                                b.Items.Select(i => i.Line).ToList(), docNo: b.ExplicitPvNo.Length > 0 ? b.ExplicitPvNo : null);
                            ServerSyncCommands.RecordSyncedPvNo(resp.DocNo);

                            var keys = resp.DtlKeys != null && resp.DtlKeys.Count == b.Items.Count ? resp.DtlKeys : null;
                            var pairs = b.Items.Select((it, i) => (it.Claim.ClaimId, keys != null && keys[i] > 0 ? (long?)keys[i] : null)).ToList();
                            var updated = ServerDispatcher.MarkClaimsSyncedToErp(pairs, resp.DocNo, resp.DocKey, b.DocDate, b.PmGl);
                            paid.AddRange(updated);
                            AppLogger.Info($"[{Module}] Synced {b.Items.Count} claim(s) to SQL Accounting as {resp.DocNo} " +
                                           $"(DocKey {resp.DocKey.ToString(CultureInfo.InvariantCulture)}, {(keys != null ? "DTLKEYs linked" : "no DTLKEYs")}, " +
                                           $"RM {resp.TotalAmount.ToString("N2", CultureInfo.InvariantCulture)}).");
                        }
                        catch (Exception ex)
                        {
                            failure = $"{b.DisplayPv}: {ex.Message}";
                            AppLogger.Warn($"[{Module}] SQL Accounting PV sync failed ({b.DisplayPv}): {ex.Message}");
                            break;
                        }
                    }
                    if (failure != null)
                        warnings.Insert(0, $"Some PVs could not be synced to SQL Accounting:\n\n{failure}\n\nThe remaining claims stay Approved; you will be asked again on the next Save.");
                    if (paid.Count > 0) ServerSyncCommands.ApplySyncedClaimsToBaseline(paid);
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] SQL Accounting PV sync failed: {ex.Message}");
            warnings.Insert(0, $"Claims were saved, but could not be synced to SQL Accounting:\n\n{ex.Message}\n\nYou will be asked again on the next Save.");
        }

        if (warnings.Count > 0) warningMessage = string.Join("\n\n", warnings);
        return paid;
    }

    private static string PvKeyOf(ClaimRecord c) => (c.PvNo ?? string.Empty).Trim().ToUpperInvariant();

    private static List<PvItem> OrderItems(IEnumerable<PvItem> items) => items
        .OrderBy(i => PayeeOf(i.Claim), StringComparer.OrdinalIgnoreCase)
        .ThenBy(i => i.Claim.ReceiptDate).ThenBy(i => i.Claim.ClaimId).ToList();

    // =========================================================================
    // CONFIRMATION DIALOG
    // =========================================================================
    private static bool ConfirmSync(List<PvBatch> batches)
    {
        using var form = new Form
        {
            Text = "Sync to SQL Accounting",
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterScreen,
            MaximizeBox = false,
            MinimizeBox = false,
            ShowInTaskbar = false,
            AutoScaleMode = AutoScaleMode.Dpi,
            ClientSize = new Size(640, 360),
            Font = new Font("Segoe UI", 9F)
        };

        var header = new Label
        {
            Text = $"{batches.Count} Payment Voucher(s) are ready to sync to SQL Accounting:",
            AutoSize = false, Dock = DockStyle.Top, Height = 28, Padding = new Padding(10, 8, 10, 0)
        };

        var list = new ListView
        {
            View = View.Details, FullRowSelect = true, GridLines = true, HeaderStyle = ColumnHeaderStyle.Nonclickable,
            Dock = DockStyle.Fill, MultiSelect = false
        };
        list.Columns.Add("PV No", 120);
        list.Columns.Add("Payment Account", 190);
        list.Columns.Add("Payout Date", 100);
        list.Columns.Add("Lines", 60, HorizontalAlignment.Right);
        list.Columns.Add("Total (RM)", 120, HorizontalAlignment.Right);
        foreach (var b in batches)
        {
            var item = new ListViewItem(b.DisplayPv);
            item.SubItems.Add(ServerSyncCommands.PaymentAccountNameOf(b.PmGl));
            item.SubItems.Add(b.DocDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture));
            item.SubItems.Add(b.Items.Count.ToString(CultureInfo.InvariantCulture));
            item.SubItems.Add(b.Total.ToString("N2", CultureInfo.InvariantCulture));
            list.Items.Add(item);
        }

        var listHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 4, 10, 4) };
        listHost.Controls.Add(list);

        var warn = new Label
        {
            Text = "Once synced to SQL Accounting, these PVs and entries cannot be directly edited inside SKSB App — " +
                   "any further edits must be carried out in SQL Accounting.",
            AutoSize = false, Dock = DockStyle.Bottom, Height = 48, Padding = new Padding(10, 6, 10, 0),
            ForeColor = Color.FromArgb(160, 60, 0)
        };

        var btnSync = new Button { Text = "Sync to SQL Accounting", DialogResult = DialogResult.OK, AutoSize = true, Padding = new Padding(6, 2, 6, 2) };
        var btnLater = new Button { Text = "Not Yet", DialogResult = DialogResult.Cancel, AutoSize = true, Padding = new Padding(6, 2, 6, 2) };
        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Height = 46, Padding = new Padding(10, 6, 10, 6)
        };
        buttons.Controls.Add(btnLater);
        buttons.Controls.Add(btnSync);

        form.Controls.Add(listHost);
        form.Controls.Add(header);
        form.Controls.Add(warn);
        form.Controls.Add(buttons);
        form.AcceptButton = btnSync;
        form.CancelButton = btnLater;

        var owner = ExcelOwnerWindow.TryCreate();
        var result = owner != null ? form.ShowDialog(owner) : form.ShowDialog();
        return result == DialogResult.OK;
    }

    private static string Labels(List<ClaimRecord> claims)
    {
        string list = string.Join(", ", claims.Take(10).Select(c => $"Claim {c.ClaimId.ToString(CultureInfo.InvariantCulture)} (Project '{c.ProjectId}')"));
        return claims.Count > 10 ? $"{list} … and {claims.Count - 10} more" : list;
    }

    private static string PayeeOf(ClaimRecord c)
    {
        string name = ServerSyncCommands.StaffNameOf(c.StaffId);
        if (name.Length == 0) name = (c.StaffName ?? string.Empty).Trim();
        return name.Length > 0 ? name : $"Staff {c.StaffId.ToString(CultureInfo.InvariantCulture)}";
    }

    /// <summary>"&lt;ProjectId&gt; - &lt;Description&gt;[ - &lt;Staff&gt;][ (&lt;Other Staffs&gt;)]", capped for SQL Accounting.</summary>
    private static string BuildDescription(ClaimRecord c, string staffName)
    {
        string desc = (c.Description ?? string.Empty).Trim();
        var sb = new StringBuilder();
        sb.Append(c.ProjectId.Trim());
        if (desc.Length > 0) sb.Append(" - ").Append(desc);
        if (staffName.Length > 0 && desc.IndexOf(staffName, StringComparison.OrdinalIgnoreCase) < 0) sb.Append(" - ").Append(staffName);
        string others = (c.OtherStaffs ?? string.Empty).Trim();
        if (others.Length > 0) sb.Append(" (").Append(others).Append(')');
        string text = sb.ToString();
        return text.Length > MaxDescriptionLength ? text[..MaxDescriptionLength] : text;
    }
}
