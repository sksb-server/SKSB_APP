namespace SKSB_App.ReportGenerator;

using ExcelDna.Integration;

public static class BrktAutoFiller
{
    private const string Title = "Fill from BRKT";

    public const string CellAktivitiId = "B1";
    public const string CellTeam = "F1";
    public const string CellTarikh = "B2";
    public const string CellMasaMula = "C3";
    public const string CellMasaSiap = "F3";
    public const string CellLokasi = "B4";

    public static IReadOnlyList<(string Address, object Value)> BuildCellUpdates(BrktFormRecord record)
    {
        var list = new List<(string, object)>();
        void Add(string addr, string? v)
        {
            if (!string.IsNullOrWhiteSpace(v)) list.Add((addr, v.Trim()));
        }
        Add(CellAktivitiId, record.AktivitiId);
        Add(CellTeam, record.Team);
        Add(CellTarikh, record.TarikhKerja?.ToString("yyyy-MM-dd"));
        Add(CellMasaMula, record.MasaMulaKerja);
        Add(CellMasaSiap, record.MasaSiapKerja);
        Add(CellLokasi, record.Lokasi);
        return list;
    }

    public static int FillActiveWorksheet(BrktFormRecord record)
    {
        var updates = BuildCellUpdates(record);
        int count = 0;
        dynamic app = ExcelDnaUtil.Application;
        dynamic ws = app.ActiveSheet;
        foreach (var (address, value) in updates)
        {
            try
            {
                dynamic cell = ws.Range[address];
                // Write into the top-left cell of a merged area as text.
                cell.NumberFormat = "@";
                cell.Value2 = value;
                count++;
            }
            catch (Exception ex)
            {
                Logger.Log($"BrktAutoFiller: failed writing {address}: {ex.Message}");
            }
        }
        return count;
    }

    public static void PromptAndFillFromBrkt()
    {
        var records = BrktFormRepository.LoadSubmissions(limit: 100);
        if (records.Count == 0 && !string.IsNullOrWhiteSpace(BrktFormRepository.LastError))
        {
            MessageBox.Show(new ExcelWindowOwner(), $"Could not load BRKT form submissions:\n\n{BrktFormRepository.LastError}", Title,
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (records.Count == 0)
        {
            MessageBox.Show(new ExcelWindowOwner(), "No BRKT form submissions were found.", Title,
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        BrktFormRecord? chosen;
        using (var dlg = new BrktFormPickerDialog(records, () => BrktFormRepository.LoadSubmissions(limit: 100)))
        {
            chosen = dlg.ShowDialog(new ExcelWindowOwner()) == DialogResult.OK ? dlg.SelectedRecord : null;
        }
        if (chosen == null) return;

        FillRecordWithPrompt(chosen);
    }

    public static void FillRecordWithPrompt(BrktFormRecord record)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                var addresses = BuildCellUpdates(record).Select(u => u.Address).ToList();
                int n = FillActiveWorksheet(record);
                if (n > 0) BrktFormRepository.RecordUsage(record.Id);
                MessageBox.Show(new ExcelWindowOwner(), n == 0
                    ? "No cells were updated."
                    : $"Filled {n} cell(s): {string.Join(", ", addresses)}",
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Logger.LogException("BrktAutoFiller.Fill", ex);
                MessageBox.Show(new ExcelWindowOwner(), "Could not fill the sheet: " + ex.Message, Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        });
    }
}
