namespace SKSB_App.StaffManager;

using ExcelDna.Integration;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.Auth;

/// <summary>Sends a Telegram enrollment invite (24h link code) to the staff row selected on All Staffs.</summary>
internal static class TelegramInvite
{
    private const string Title = "Telegram Invite";
    private const string SheetName = "All Staffs";
    private const string TableName = "AllStaffsTable";

    public static void RunForSelectedStaff()
    {
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show("You are offline. Telegram invites need a server connection.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        if (!TryReadSelectedRow(out long staffId, out string displayName, out string phone))
        {
            MessageBox.Show("Please select a staff row on the All Staffs sheet first.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        try
        {
            var existing = AuthRepository.GetTelegramLinkByStaffId(staffId);
            if (existing is { IsLinked: true } &&
                MessageBox.Show($"{displayName} is already linked to Telegram.\n\nGenerate a new invite code anyway?", Title,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            var link = AuthRepository.GenerateTelegramLinkCode(staffId, existing?.UserId);
            string message = TelegramInviteHelper.BuildWhatsAppInviteMessage(displayName, link.LinkCode!);
            try { Clipboard.SetText(message); } catch { }

            if (TelegramInviteHelper.NormalizeWhatsAppPhone(phone) != null)
                TelegramInviteHelper.OpenWhatsAppInvite(phone, displayName, link.LinkCode!);
            else
                MessageBox.Show($"The invite for {displayName} was copied to the clipboard because no phone number is recorded for this staff member.",
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Failed to send Telegram invite: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static bool TryReadSelectedRow(out long staffId, out string displayName, out string phone)
    {
        staffId = 0; displayName = ""; phone = "";
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic ws = app.ActiveSheet;
            if (ws == null || !string.Equals((string)ws.Name, SheetName, StringComparison.OrdinalIgnoreCase)) return false;
            dynamic lo = ws.ListObjects[TableName];
            dynamic body = lo.DataBodyRange;
            dynamic sel = app.Selection;
            if (body == null || sel == null) return false;

            int row = (int)sel.Row;
            int first = (int)body.Row;
            int idx = row - first + 1;
            if (idx < 1 || idx > (int)body.Rows.Count) return false;

            int Col(string header)
            {
                int n = (int)lo.ListColumns.Count;
                for (int i = 1; i <= n; i++)
                    if (string.Equals(((string)lo.ListColumns[i].Name).Trim(), header, StringComparison.OrdinalIgnoreCase)) return i;
                return 0;
            }
            string Cell(int col) => col == 0 ? "" : Convert.ToString(body.Cells[idx, col].Value2)?.Trim() ?? "";

            if (!long.TryParse(Cell(Col("Staff ID")), out staffId) || staffId <= 0) return false;
            displayName = Cell(Col("Short Name"));
            if (displayName.Length == 0) displayName = Cell(Col("Staff Name"));
            int phoneCol = Col("Phone Number");
            if (phoneCol == 0) phoneCol = Col("Phone");
            phone = Cell(phoneCol);
            return true;
        }
        catch { return false; }
    }
}
