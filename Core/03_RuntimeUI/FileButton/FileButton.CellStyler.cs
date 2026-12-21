namespace SKSB_App.Core.RuntimeUI.FileButton;

using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

public enum FileButtonState { Empty, Upload, Preview, Pending, Offline, Draft }

// =========================================================================
// SOFT-TINTED "BUTTON" CELL STYLING FOR FILE-ACTION COLUMNS
// =========================================================================
public static class FileButtonCellStyler
{
    private const int XlCenter = -4108, XlNone = -4142, XlAutomatic = -4105;
    private const int XlContinuous = 1, XlThin = 2;
    private static readonly int[] Edges = { 7, 8, 9, 10, 12 }; // left, top, bottom, right, inside-horizontal
    private const int MaxAddressChars = 240;               // keep each multi-area address below Excel's 255-char limit

    /// <summary>Label shown in the Source File cell of a personal local Draft row (no file attached yet).</summary>
    public const string DraftAttachLabel = "✎ Draft · ↑ Attach";

    public static bool IsDraftLabel(string? text)
    {
        string t = (text ?? string.Empty).Trim();
        return t.StartsWith("✎", StringComparison.Ordinal) || t.Contains("Draft ·", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Label of a file cell with a local file queued for upload.</summary>
    public const string PendingLabel = "◷ Pending Upload";

    /// <summary>Label of an empty, attachable file cell on a saved row.</summary>
    public const string AttachLabel = "↑ Attach";

    public static bool IsPendingLabel(string? text)
    {
        string t = (text ?? string.Empty).Trim();
        return t.StartsWith("◷", StringComparison.Ordinal)
            || t.Equals(PendingLabel, StringComparison.OrdinalIgnoreCase)
            || t.Equals("Pending Upload", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Default label classifier shared by all file-button columns.</summary>
    public static FileButtonState ClassifyDefault(string? raw, string? emptyUploadLabel = null)
    {
        if (string.IsNullOrWhiteSpace(raw)) return FileButtonState.Empty;
        string t = raw.Trim();
        if (IsDraftLabel(t)) return FileButtonState.Draft;
        if (IsPendingLabel(t)) return FileButtonState.Pending;
        if (t.StartsWith("↑", StringComparison.Ordinal)
            || t.Contains("Attach", StringComparison.OrdinalIgnoreCase)
            || (!string.IsNullOrEmpty(emptyUploadLabel) && string.Equals(t, emptyUploadLabel, StringComparison.OrdinalIgnoreCase)))
            return FileButtonState.Upload;
        if (t.StartsWith("(", StringComparison.Ordinal)) return FileButtonState.Offline;
        return FileButtonState.Preview;
    }

    /// <summary>Writes <paramref name="label"/> into one cell (frozen) and applies the matching button style.</summary>
    public static void WriteAndStyleCell(dynamic ws, int row, int col, string label, Func<string, FileButtonState>? classify = null)
    {
        dynamic cell = ws.Cells[row, col];
        SheetOperations.RunFrozen(() => { cell.Value2 = label; });
        StyleSingleCell(cell, (classify ?? (s => ClassifyDefault(s)))(label));
    }

    private readonly record struct Palette(int Fill, int Font, int Border, bool Bold);

    // Excel colours are BGR.
    private static int Bgr(int rgb) => ((rgb >> 16) & 0xFF) | (rgb & 0xFF00) | ((rgb & 0xFF) << 16);

    private static Palette PaletteOf(FileButtonState s) => s switch
    {
        FileButtonState.Upload  => new Palette(Bgr(0xDBEAFE), Bgr(0x1D4ED8), Bgr(0x93C5FD), true),
        FileButtonState.Preview => new Palette(Bgr(0xCCFBF1), Bgr(0x0F766E), Bgr(0x5EEAD4), true),
        FileButtonState.Pending => new Palette(Bgr(0xFEF3C7), Bgr(0xB45309), Bgr(0xFCD34D), true),
        FileButtonState.Draft   => new Palette(Bgr(0xEDE9FE), Bgr(0x6D28D9), Bgr(0xC4B5FD), true),
        _                      => new Palette(Bgr(0xF1F5F9), Bgr(0x64748B), Bgr(0xCBD5E1), false)
    };

    // =========================================================================
    // 1. SINGLE CELL / RANGE
    // =========================================================================
    public static void StyleSingleCell(dynamic cell, FileButtonState state)
    {
        try { ApplyStyle(cell, state); }
        catch (Exception ex) { AppLogger.Warn($"[FileButton] Style failed: {ex.Message}"); }
        // Attaching / removing a file changes the row's Purple/Amber approval colours.
        try { SKSB_App.Core.WorkbookSave.Provenance.ProvenanceApprovalStyler.RefreshRowForCell(cell); } catch { }
    }

    private static void ApplyStyle(dynamic range, FileButtonState state)
    {
        if (state == FileButtonState.Empty)
        {
            try { range.Interior.ColorIndex = XlNone; } catch { }
            try { range.Font.Bold = false; } catch { }
            try { range.Font.ColorIndex = XlAutomatic; } catch { }
            foreach (int e in Edges) { try { range.Borders[e].LineStyle = XlNone; } catch { } }
            return;
        }

        var p = PaletteOf(state);
        try { range.Interior.Color = p.Fill; } catch { }
        try { range.Font.Bold = p.Bold; } catch { }
        try { range.Font.Color = p.Font; } catch { }
        foreach (int e in Edges)
        {
            try
            {
                dynamic b = range.Borders[e];
                b.LineStyle = XlContinuous;
                b.Weight = XlThin;
                b.Color = p.Border;
            }
            catch { }
        }
        try { range.HorizontalAlignment = XlCenter; } catch { }
        try { range.VerticalAlignment = XlCenter; } catch { }
    }

    // =========================================================================
    // 2. TABLE COLUMNS (batched runs)
    // =========================================================================
    public static void StyleTableColumns(dynamic ws, IEnumerable<string> fallbackTableNames, IReadOnlyList<string> columnHeaders, Func<string, FileButtonState> classify)
    {
        try
        {
            foreach (string name in fallbackTableNames)
            {
                bool exists = false;
                try { dynamic lo = ws.ListObjects[name]; exists = lo != null; } catch { }
                if (!exists) continue;
                StyleTableColumns(ws, name, columnHeaders, classify);
                return;
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[FileButton] Table resolve failed: {ex.Message}"); }
    }

    public static void StyleTableColumns(dynamic ws, string tableName, IReadOnlyList<string> columnHeaders, Func<string, FileButtonState> classify)
    {
        try
        {
            dynamic table = ws.ListObjects[tableName];
            dynamic? body = table.DataBodyRange;
            if (body == null) return;

            int colCount = (int)table.Range.Columns.Count;
            int rowCount = (int)body.Rows.Count;
            int bodyRow = (int)body.Row, bodyCol = (int)body.Column;
            if (rowCount <= 0 || colCount <= 0) return;

            object[,] hdr = TableMapper.GetRange2DValues((object)table.HeaderRowRange, 1, colCount);
            var wanted = new HashSet<string>(columnHeaders.Select(TableMapper.NormalizeHeader), StringComparer.OrdinalIgnoreCase);

            for (int c = 1; c <= colCount; c++)
            {
                string h = TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty);
                if (!wanted.Contains(h)) continue;

                object[,] vals = TableMapper.GetRange2DValues((object)body.Columns[c], rowCount, 1);
                var runs = new Dictionary<FileButtonState, List<(int Start, int End)>>();
                int runStart = 1;
                FileButtonState runState = classify(vals[1, 1]?.ToString() ?? string.Empty);
                for (int r = 2; r <= rowCount + 1; r++)
                {
                    FileButtonState s = r <= rowCount ? classify(vals[r, 1]?.ToString() ?? string.Empty) : (FileButtonState)(-1);
                    if (s == runState) continue;
                    if (!runs.TryGetValue(runState, out var list)) runs[runState] = list = new();
                    list.Add((runStart, r - 1));
                    runStart = r;
                    runState = s;
                }

                string colLetter = ColumnLetter(bodyCol + c - 1);
                foreach (var (state, list) in runs)
                {
                    foreach (string address in BuildAddresses(list, colLetter, bodyRow))
                    {
                        try { ApplyStyle(ws.Range[address], state); }
                        catch (Exception ex) { AppLogger.Warn($"[FileButton] Run style failed ({address}): {ex.Message}"); }
                    }
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[FileButton] Column styling failed for '{tableName}': {ex.Message}");
        }
    }

    /// <summary>Joins runs into multi-area A1 addresses ("F5:F9,F12"), chunked below Excel's address-length limit (one COM call per chunk).</summary>
    private static IEnumerable<string> BuildAddresses(List<(int Start, int End)> runs, string colLetter, int bodyRow)
    {
        var sb = new System.Text.StringBuilder();
        foreach (var (s, e) in runs)
        {
            string part = s == e ? $"{colLetter}{bodyRow + s - 1}" : $"{colLetter}{bodyRow + s - 1}:{colLetter}{bodyRow + e - 1}";
            if (sb.Length > 0 && sb.Length + part.Length + 1 > MaxAddressChars)
            {
                yield return sb.ToString();
                sb.Clear();
            }
            if (sb.Length > 0) sb.Append(',');
            sb.Append(part);
        }
        if (sb.Length > 0) yield return sb.ToString();
    }

    private static string ColumnLetter(int col)
    {
        var sb = new System.Text.StringBuilder();
        while (col > 0)
        {
            int rem = (col - 1) % 26;
            sb.Insert(0, (char)('A' + rem));
            col = (col - 1) / 26;
        }
        return sb.ToString();
    }
}
