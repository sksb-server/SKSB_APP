namespace SKSB_App.ClaimManager;

using System.Globalization;
using System.Text;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.Types;

/// <summary>
/// Automatic post-save SQL Accounting sync: posts unsynced Approved Petty Cash claims to the server-side SqlAccBridge
/// (one auto-numbered Payment Voucher per Payment Account + payout date) and marks them Paid.
/// </summary>
internal static class ClaimExporter
{
    private const string Module = "ClaimManager";
    private const string HeaderDescription = "PETTY CASH";
    private const int MaxDescriptionLength = 200;

    private sealed record PvLine(ClaimRecord Claim, SqlAccPvLineRequest Request);

    /// <summary>
    /// Syncs the unsynced Approved Petty Cash claims among <paramref name="candidateClaims"/>. Returns the claims
    /// marked Paid (including those that succeeded before a failure); <paramref name="warningMessage"/> is set when
    /// anything was skipped or failed. Never throws.
    /// </summary>
    internal static List<ClaimRecord> AutoSyncApprovedClaims(IEnumerable<ClaimRecord> candidateClaims, out string? warningMessage)
    {
        warningMessage = null;
        var paid = new List<ClaimRecord>();
        var warnings = new List<string>();

        try
        {
            var unsynced = (candidateClaims ?? Enumerable.Empty<ClaimRecord>())
                .Where(c => c.ClaimId > 0 && c.Status == ClaimStatus.Approved && c.IsPettyCash && !ServerSyncCommands.IsClaimSyncedToErp(c))
                .ToList();
            if (unsynced.Count == 0) return paid;

            var vehicleGl = ServerSyncCommands.CurrentVehicleGlAccounts;
            var ready = new List<(ClaimRecord Claim, string PmGl, DateOnly DocDate, SqlAccPvLineRequest Line)>();
            var noProject = new List<ClaimRecord>();
            var noGl = new List<ClaimRecord>();

            foreach (var c in unsynced)
            {
                string sqlProject = ServerSyncCommands.SqlProjectOf(c.ProjectId);
                if (sqlProject.Length == 0) { noProject.Add(c); continue; }

                var (glCode, _) = ServerDispatcher.ResolveVehicleGlCode(ServerSyncCommands.ResolveParentGlCode(c), c.VehiclePlate, vehicleGl);
                if (string.IsNullOrWhiteSpace(glCode)) { noGl.Add(c); continue; }

                string pmGl = ServerSyncCommands.ResolvePaymentMethodGl(c.PaymentAccount, c.PaymentMethodGl);
                DateOnly docDate = c.PayoutDate ?? DateOnly.FromDateTime(DateTime.Today);
                string payee = PayeeOf(c);
                var line = new SqlAccPvLineRequest(c.ClaimId, glCode, sqlProject, BuildDescription(c, payee),
                    (c.TaxCode ?? string.Empty).Trim(), decimal.Round(c.TaxAmount, 2), decimal.Round(c.Amount, 2),
                    c.ReceiptDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), (c.ReceiptNo ?? string.Empty).Trim(), (c.VendorName ?? string.Empty).Trim());
                ready.Add((c, pmGl, docDate, line));
            }

            if (noProject.Count > 0)
                warnings.Add($"No SQL Account Project mapped in Project Manager for: {Labels(noProject)}.");
            if (noGl.Count > 0)
                warnings.Add($"No GL code for claim type: {Labels(noGl)}.");

            string? failure = null;
            foreach (var group in ready.GroupBy(r => (r.PmGl, r.DocDate)).OrderBy(g => g.Key.DocDate))
            {
                var items = group.OrderBy(r => PayeeOf(r.Claim), StringComparer.OrdinalIgnoreCase)
                    .ThenBy(r => r.Claim.ReceiptDate).ThenBy(r => r.Claim.ClaimId).ToList();
                try
                {
                    var resp = SqlAccBridgeClient.PostPaymentVoucher(group.Key.DocDate, group.Key.PmGl, HeaderDescription,
                        items.Select(i => i.Line).ToList());
                    ServerSyncCommands.RecordSyncedPvNo(resp.DocNo);
                    var updated = ServerDispatcher.MarkClaimsSyncedToErp(items.Select(i => i.Claim.ClaimId), resp.DocNo, group.Key.DocDate, group.Key.PmGl);
                    paid.AddRange(updated);
                    AppLogger.Info($"[{Module}] Synced {items.Count} claim(s) to SQL Accounting as {resp.DocNo} (RM {resp.TotalAmount.ToString("N2", CultureInfo.InvariantCulture)}).");
                }
                catch (Exception ex)
                {
                    failure = ex.Message;
                    AppLogger.Warn($"[{Module}] SQL Accounting auto-sync failed: {ex.Message}");
                    break;
                }
            }

            if (failure != null)
                warnings.Insert(0, $"Claims were saved to the system as Approved, but could not sync to SQL Accounting:\n\n{failure}\n\nThey will auto-sync on the next Save.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{Module}] SQL Accounting auto-sync failed: {ex.Message}");
            warnings.Insert(0, $"Claims were saved to the system as Approved, but could not sync to SQL Accounting:\n\n{ex.Message}\n\nThey will auto-sync on the next Save.");
        }

        if (warnings.Count > 0) warningMessage = string.Join("\n\n", warnings);
        return paid;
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
