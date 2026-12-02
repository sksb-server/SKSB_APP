namespace SKSB_App.ClaimManager;

using System.Globalization;
using System.Text;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Erp;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>
/// SQL Accounting Cash Book Payment Voucher (CSV) + printable weekly PV summary (.xlsx) for petty cash claims.
/// Every entry point runs on the Excel STA macro thread (queued from the Ribbon).
/// </summary>
internal static class ClaimExporter
{
    private const string Module = "ClaimManager";
    private const string DialogTitle = "Export Payment Voucher";
    private const string HeaderDescription = "PETTY CASH";
    private const string NoProject = "----";
    private const int MaxDescriptionLength = 200;

    private static readonly string[] CsvHeaders =
    {
        "DOCNO", "DOCDATE", "POSTDATE", "PAYMENTMETHOD", "HDR_DESC", "CODE", "PROJECT", "DESCRIPTION",
        "GST_DOCDATE", "GST_DOCNO", "COMPANYNAME", "AMOUNT", "TAX", "TAXAMT"
    };

    private static string? _lastFolder;

    private sealed record PvLine(ClaimRecord Claim, string Payee, string GlCode, string Project, string Description, bool IsGlFallback);

    // =========================================================================
    // 1. INTERACTIVE ENTRY POINT
    // =========================================================================
    internal static void RunInteractive()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            if (!SheetOperations.IsModuleWorkbook(null, Events.ClaimSyncDescriptor))
            {
                MessageBox.Show("Open the Claim Manager workbook first.", DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            List<ClaimRecord> sheetClaims = SheetMapper.ReadClaimsForExport();

            // Modal dialog: Excel must repaint & respond while it is open.
            SheetOperations.UnfreezeForModal((object)xlApp);
            ClaimExportOptions? options;
            using (var dialog = new ClaimExportDialog(_lastFolder))
            {
                var owner = ExcelOwnerWindow.TryCreate((object)xlApp);
                options = (owner != null ? dialog.ShowDialog(owner) : dialog.ShowDialog()) == DialogResult.OK ? dialog.Options : null;
            }
            if (options == null) return;
            _lastFolder = options.OutputFolder;

            Run(options, sheetClaims);
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
            AppLogger.Error($"[{Module}] PV export failed", root);
            MessageBox.Show($"The payment voucher could not be exported.\n\n{root.Message}", DialogTitle,
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static void Run(ClaimExportOptions o, List<ClaimRecord> sheetClaims)
    {
        // 1. Scope.
        var selected = SelectClaims(o, sheetClaims);
        if (selected.Count == 0)
        {
            MessageBox.Show("No claims match the selected scope.", DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        // 2. Marking Paid writes to the server and reloads the sheet: it needs the server and a saved workbook.
        if (o.MarkAsPaid)
        {
            if (!ServerEnvironment.IsOnline)
            {
                MessageBox.Show("The server is offline, so claims cannot be marked Paid.\n\nUntick 'Mark exported claims as Paid' or ping the server first.",
                    DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (ServerSyncCommands.HasUnsavedChanges(sheetClaims))
            {
                MessageBox.Show("The Claims sheet has unsaved changes.\n\nClick 'Save to System' first, then export again " +
                                "(marking claims Paid reloads the sheet from the server).",
                    DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
        }

        // 3. Voucher lines (grouped by payee) + GL fallback warnings.
        var lines = BuildLines(selected);
        var fallbacks = lines.Where(l => l.IsGlFallback).ToList();
        if (fallbacks.Count > 0)
        {
            string list = string.Join("\n", fallbacks.Take(10).Select(l =>
                $"• Claim {ClaimLabel(l.Claim)}: vehicle '{(l.Claim.VehiclePlate.Length > 0 ? l.Claim.VehiclePlate : "(none)")}' -> {l.GlCode}"));
            if (fallbacks.Count > 10) list += $"\n… and {fallbacks.Count - 10} more";
            if (!SheetOperations.ConfirmWarningYesNo(
                    $"{fallbacks.Count} vehicle claim(s) have no matching SQL Accounting 906-xxx / 926-xxx sub-account and will post to the parent GL code:\n\n" +
                    list + "\n\nContinue the export?", DialogTitle))
                return;
        }

        decimal docAmount = lines.Sum(l => l.Claim.Amount + l.Claim.TaxAmount);
        string baseName = BuildBaseFileName(o, lines);
        var written = new List<string>();

        // 4. Files.
        using (LoadingOverlay.BeginScope("Claim Manager — Export Payment Voucher", "Writing payment voucher files…",
                   operationKey: "Claim Manager — Exporting PV"))
        {
            if (o.ExportCsv)
            {
                string csvPath = Path.Combine(o.OutputFolder, baseName + ".csv");
                ErpExporter.ExportToFile(csvPath, CsvHeaders, lines.Select(l => BuildCsvRow(o, l)).ToList());
                written.Add(csvPath);
                AppLogger.Info($"[{Module}] PV CSV written: {csvPath} ({lines.Count} line(s), DOCAMT {docAmount:F2}).");
            }

            if (o.ExportSummaryXlsx)
            {
                LoadingOverlay.Report("Building printable PV summary…");
                string xlsxPath = Path.Combine(o.OutputFolder, baseName + "_Summary.xlsx");
                WriteSummaryWorkbook(xlsxPath, o, lines, docAmount);
                written.Add(xlsxPath);
                AppLogger.Info($"[{Module}] PV summary written: {xlsxPath}.");
            }
        }

        // 5. Mark Paid + reload the workbook.
        int markedPaid = 0;
        if (o.MarkAsPaid)
        {
            var ids = lines.Select(l => l.Claim)
                .Where(c => c.ClaimId > 0 && c.Status is ClaimStatus.Approved or ClaimStatus.Paid)
                .Select(c => c.ClaimId)
                .ToList();
            markedPaid = ServerDispatcher.MarkClaimsPaid(ids, o.PvNo, o.PayoutDate);
            var fresh = ServerSyncCommands.FetchClaimRecords();
            SheetMapper.PopulateWorksheet(fresh);
        }

        // 6. Report.
        var sb = new StringBuilder();
        sb.AppendLine($"Exported {lines.Count} claim(s) for {lines.Select(l => l.Payee).Distinct(StringComparer.OrdinalIgnoreCase).Count()} payee(s).");
        sb.AppendLine($"Voucher total (DOCAMT): {docAmount.ToString("N2", CultureInfo.InvariantCulture)}");
        if (o.MarkAsPaid) sb.AppendLine($"Marked Paid: {markedPaid} claim(s) (PV {o.PvNo}, {o.PayoutDate:dd/MM/yyyy}).");
        if (written.Count > 0)
        {
            sb.AppendLine();
            foreach (var path in written) sb.AppendLine(path);
        }
        SheetOperations.ShowStatusConfirmation($"PV export complete: {lines.Count} claim(s), total {docAmount.ToString("N2", CultureInfo.InvariantCulture)}.");
        MessageBox.Show(sb.ToString().TrimEnd(), DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    // =========================================================================
    // 2. SCOPE & LINE BUILDING
    // =========================================================================
    private static List<ClaimRecord> SelectClaims(ClaimExportOptions o, List<ClaimRecord> claims) => o.Scope switch
    {
        ClaimExportScope.SpecificPvNo => claims.Where(c => c.Status != ClaimStatus.Rejected &&
            string.Equals(c.PvNo.Trim(), o.PvNo, StringComparison.OrdinalIgnoreCase)).ToList(),
        ClaimExportScope.DateRange => claims.Where(c => c.Status is ClaimStatus.Approved or ClaimStatus.Paid &&
            c.ReceiptDate >= o.RangeFrom && c.ReceiptDate <= o.RangeTo).ToList(),
        _ => claims.Where(c => c.Status == ClaimStatus.Approved).ToList()
    };

    private static List<PvLine> BuildLines(List<ClaimRecord> claims)
    {
        var vehicleGl = ServerSyncCommands.CurrentVehicleGlAccounts;
        return claims
            .Select(c =>
            {
                string payee = PayeeOf(c);
                var (code, fallback) = ServerDispatcher.ResolveVehicleGlCode(c.ClaimType, c.VehiclePlate, vehicleGl);
                string project = !string.IsNullOrWhiteSpace(c.SqlAccountProject) ? c.SqlAccountProject.Trim()
                    : ServerSyncCommands.SqlProjectOf(c.ProjectId) is { Length: > 0 } sql ? sql : NoProject;
                return new PvLine(c, payee, code, project, BuildDescription(c, payee), fallback);
            })
            .OrderBy(l => l.Payee, StringComparer.OrdinalIgnoreCase)
            .ThenBy(l => l.Claim.ReceiptDate)
            .ThenBy(l => l.Claim.ClaimId)
            .ToList();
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

    private static IEnumerable<object?> BuildCsvRow(ClaimExportOptions o, PvLine l)
    {
        var c = l.Claim;
        string docDate = o.PayoutDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
        return new object?[]
        {
            o.PvNo,
            docDate,
            docDate,
            o.PaymentMethod,
            HeaderDescription,
            l.GlCode,
            l.Project,
            l.Description,
            c.ReceiptDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
            (c.ReceiptNo ?? string.Empty).Trim(),
            (c.VendorName ?? string.Empty).Trim(),
            decimal.Round(c.Amount, 2).ToString("0.00", CultureInfo.InvariantCulture),
            (c.TaxCode ?? string.Empty).Trim(),
            decimal.Round(c.TaxAmount, 2).ToString("0.00", CultureInfo.InvariantCulture)
        };
    }

    private static string ClaimLabel(ClaimRecord c) =>
        c.ClaimId > 0 ? c.ClaimId.ToString(CultureInfo.InvariantCulture) : $"(new) {c.Description}";

    private static string BuildBaseFileName(ClaimExportOptions o, List<PvLine> lines)
    {
        string pv = o.PvNo.Length > 0 ? o.PvNo : $"{lines.Min(l => l.Claim.ReceiptDate):yyyyMMdd}-{lines.Max(l => l.Claim.ReceiptDate):yyyyMMdd}";
        string raw = $"PV_{pv}_{o.PayoutDate.ToString("yyyyMMdd", CultureInfo.InvariantCulture)}";
        var invalid = Path.GetInvalidFileNameChars();
        return new string(raw.Select(ch => invalid.Contains(ch) ? '-' : ch).ToArray());
    }

    // =========================================================================
    // 3. PRINTABLE WEEKLY PV SUMMARY (.xlsx via Excel COM, STA macro thread)
    // =========================================================================
    private const int ColCount = 12;
    private const int ColAmount = 10, ColTax = 11, ColTotal = 12, ColDescription = 8;
    private const int HeaderRow = 5;

    private static int Rgb(int r, int g, int b) => r | (g << 8) | (b << 16);

    /// <summary>
    /// Builds a standalone workbook in the current Excel instance (frozen: no repaint, no events), saves it as .xlsx
    /// and closes it, then restores the module workbook / sheet that was active before.
    /// </summary>
    private static void WriteSummaryWorkbook(string path, ClaimExportOptions o, List<PvLine> lines, decimal docAmount)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);

        // ---- 1. Layout in memory ----
        var rows = new List<object?[]>();
        var groupRows = new List<int>();
        var subtotalRows = new List<int>();
        object?[] Row(params object?[] cells)
        {
            var r = new object?[ColCount];
            Array.Copy(cells, r, Math.Min(cells.Length, ColCount));
            rows.Add(r);
            return r;
        }
        static double Num(decimal d) => (double)decimal.Round(d, 2);
        static double Date(DateOnly d) => d.ToDateTime(TimeOnly.MinValue).ToOADate();

        DateOnly from = lines.Min(l => l.Claim.ReceiptDate), to = lines.Max(l => l.Claim.ReceiptDate);
        int payeeCount = lines.Select(l => l.Payee).Distinct(StringComparer.OrdinalIgnoreCase).Count();

        Row("PETTY CASH PAYMENT VOUCHER — WEEKLY SUMMARY");
        Row("PV No:", o.PvNo, null, "Payout Date:", o.PayoutDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture), null,
            "Payment Method:", o.PaymentMethod);
        Row("Period:", $"{from:dd/MM/yyyy} – {to:dd/MM/yyyy}", null, "Claims:", (double)lines.Count, null, "Payees:", (double)payeeCount);
        Row();
        Row("No", "Receipt Date", "Claim ID", "Project", "GL Code", "Claim Type", "Vehicle", "Description",
            "Receipt / Inv No", "Amount (Ex-Tax)", "Tax", "Total");

        int seq = 0;
        foreach (var group in lines.GroupBy(l => l.Payee, StringComparer.OrdinalIgnoreCase))
        {
            var items = group.ToList();
            long staffId = items[0].Claim.StaffId;
            Row($"Payee: {group.Key}  (Staff ID {staffId.ToString(CultureInfo.InvariantCulture)})");
            groupRows.Add(rows.Count);

            foreach (var l in items)
            {
                var c = l.Claim;
                var type = ServerSyncCommands.FindClaimType(c.ClaimType);
                Row((double)++seq, Date(c.ReceiptDate), c.ClaimId > 0 ? (double)c.ClaimId : null, c.ProjectId, l.GlCode,
                    type?.Description ?? c.ClaimType, c.VehiclePlate, l.Description, c.ReceiptNo,
                    Num(c.Amount), Num(c.TaxAmount), Num(c.Amount + c.TaxAmount));
            }

            Row(null, null, null, null, null, null, null, $"Payout to {group.Key} ({items.Count} receipt(s))", null,
                Num(items.Sum(l => l.Claim.Amount)), Num(items.Sum(l => l.Claim.TaxAmount)),
                Num(items.Sum(l => l.Claim.Amount + l.Claim.TaxAmount)));
            subtotalRows.Add(rows.Count);
        }

        Row();
        Row(null, null, null, null, null, null, null, "GRAND TOTAL (DOCAMT)", null,
            Num(lines.Sum(l => l.Claim.Amount)), Num(lines.Sum(l => l.Claim.TaxAmount)), Num(docAmount));
        int grandRow = rows.Count;

        Row(); Row(); Row();
        Row(null, "Prepared By", null, null, null, "Checked By", null, null, "Approved By");
        int signRow = rows.Count;
        Row(null, "Name:", null, null, null, "Name:", null, null, "Name:");
        Row(null, "Date:", null, null, null, "Date:", null, null, "Date:");

        var grid = new object?[rows.Count, ColCount];
        for (int r = 0; r < rows.Count; r++)
            for (int c = 0; c < ColCount; c++) grid[r, c] = rows[r][c];

        // ---- 2. COM write (frozen; previous active workbook / sheet restored in finally) ----
        dynamic xlApp = ExcelDnaUtil.Application;
        object? originalWb = null, originalWs = null;
        try { originalWb = xlApp.ActiveWorkbook; originalWs = xlApp.ActiveSheet; } catch { }

        dynamic? newWb = null;
        bool prevAlerts = true;
        using (SheetOperations.Freeze((object)xlApp))
        {
            try
            {
                try { prevAlerts = (bool)xlApp.DisplayAlerts; xlApp.DisplayAlerts = false; } catch { }

                newWb = xlApp.Workbooks.Add(-4167); // xlWBATWorksheet: a single blank sheet
                dynamic ws = newWb.Worksheets[1];
                ws.Name = "PV Summary";

                dynamic Cell(int r, int c) => ws.Cells[r, c];
                dynamic Span(int r1, int c1, int r2, int c2) => ws.Range[Cell(r1, c1), Cell(r2, c2)];

                int lastRow = rows.Count;
                Span(1, 1, lastRow, ColCount).Value2 = grid;

                // Base font + number formats.
                dynamic all = Span(1, 1, lastRow, ColCount);
                all.Font.Name = "Calibri";
                all.Font.Size = 10;
                all.VerticalAlignment = -4160; // xlTop
                Span(HeaderRow + 1, 2, grandRow, 2).NumberFormat = "dd/mm/yyyy";
                Span(HeaderRow + 1, 3, grandRow, 3).NumberFormat = "0";
                Span(HeaderRow + 1, ColAmount, grandRow, ColTotal).NumberFormat = "#,##0.00";
                Span(HeaderRow + 1, ColDescription, grandRow, ColDescription).WrapText = true;

                // Title + voucher header.
                Cell(1, 1).Font.Size = 14;
                Cell(1, 1).Font.Bold = true;
                foreach (int c in new[] { 1, 4, 7 }) Span(2, c, 3, c).Font.Bold = true;

                // Column header.
                dynamic header = Span(HeaderRow, 1, HeaderRow, ColCount);
                header.Font.Bold = true;
                header.Font.Color = Rgb(255, 255, 255);
                header.Interior.Color = Rgb(156, 133, 192);
                header.WrapText = true;
                header.HorizontalAlignment = -4108; // xlCenter

                foreach (int r in groupRows)
                {
                    dynamic g = Span(r, 1, r, ColCount);
                    g.Font.Bold = true;
                    g.Interior.Color = Rgb(235, 230, 244);
                }
                foreach (int r in subtotalRows)
                {
                    dynamic s = Span(r, 1, r, ColCount);
                    s.Font.Bold = true;
                    s.Borders[8].LineStyle = 1; // xlEdgeTop, xlContinuous
                    Cell(r, ColDescription).HorizontalAlignment = -4152; // xlRight
                }

                dynamic grand = Span(grandRow, 1, grandRow, ColCount);
                grand.Font.Bold = true;
                grand.Font.Size = 11;
                grand.Borders[8].LineStyle = -4119; // xlDouble
                Cell(grandRow, ColDescription).HorizontalAlignment = -4152;

                // Signature block: a line above each title.
                foreach (int c in new[] { 2, 6, 9 })
                {
                    dynamic sig = Span(signRow, c, signRow, c + 2);
                    sig.Borders[8].LineStyle = 1;
                    sig.Borders[8].Weight = -4138; // xlMedium
                    Cell(signRow, c).Font.Bold = true;
                }

                // Column widths.
                double[] widths = { 5, 11, 8, 14, 10, 24, 11, 46, 14, 13, 9, 13 };
                for (int c = 1; c <= ColCount; c++) ws.Columns[c].ColumnWidth = widths[c - 1];

                // Page setup (printer round-trips suppressed while configuring).
                bool prevComm = true;
                try { prevComm = (bool)xlApp.PrintCommunication; xlApp.PrintCommunication = false; } catch { }
                try
                {
                    dynamic ps = ws.PageSetup;
                    ps.Orientation = 2; // xlLandscape
                    ps.Zoom = false;
                    ps.FitToPagesWide = 1;
                    ps.FitToPagesTall = false;
                    ps.PrintTitleRows = $"${HeaderRow}:${HeaderRow}";
                    ps.CenterFooter = "Page &P of &N";
                    ps.LeftFooter = $"PV {o.PvNo}";
                    ps.LeftMargin = xlApp.InchesToPoints(0.4);
                    ps.RightMargin = xlApp.InchesToPoints(0.4);
                    ps.TopMargin = xlApp.InchesToPoints(0.5);
                    ps.BottomMargin = xlApp.InchesToPoints(0.6);
                }
                catch (Exception exPage) { AppLogger.Warn($"[{Module}] PV summary page setup skipped: {exPage.Message}"); }
                finally { try { xlApp.PrintCommunication = prevComm; } catch { } }

                newWb.SaveAs(path, 51); // xlOpenXMLWorkbook
            }
            finally
            {
                if (newWb != null) { try { newWb.Close(false); } catch { } }
                try { xlApp.DisplayAlerts = prevAlerts; } catch { }
                // Workbooks.Add switched the active window: put the module workbook / sheet back.
                try { if (originalWb != null) ((dynamic)originalWb).Activate(); } catch { }
                try { if (originalWs != null) ((dynamic)originalWs).Activate(); } catch { }
            }
        }
    }
}
