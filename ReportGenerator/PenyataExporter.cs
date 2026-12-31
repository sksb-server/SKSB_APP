namespace SKSB_App.ReportGenerator;

using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;
using ExcelDna.Integration;

public sealed record PenyataTemplateOption(string ResourceName, string ShortName, string ContractorLabel)
{
    public override string ToString() => ShortName;
}

/// <summary>Fills an embedded Penyata .xltm template from a BRKT submission and saves it as .xlsm.</summary>
public static class PenyataExporter
{
    private const string Prefix = "SKSB_App.ReportGenerator.Templates.";

    public static readonly IReadOnlyList<PenyataTemplateOption> Templates = new[]
    {
        new PenyataTemplateOption(Prefix + "Penyata_SKSB_Team_A.xltm", "SKSB Team A", "SKSB (TEAM A)"),
        new PenyataTemplateOption(Prefix + "Penyata_SKSB_Team_B.xltm", "SKSB Team B", "SKSB (TEAM B)"),
        new PenyataTemplateOption(Prefix + "Penyata_CHK.xltm", "CHK", "CHK CONSTRUCTION SDN BHD"),
        new PenyataTemplateOption(Prefix + "Penyata_Hikmat_Duta_Team_A.xltm", "Hikmat Duta Team A", "HIKMAT DUTA SDN BHD (TEAM A)")
    };

    public static PenyataTemplateOption? TryMatchTemplateForTeam(string? team)
    {
        var t = (team ?? string.Empty).Trim().ToUpperInvariant();
        bool chk = t.Contains("CHK");
        bool hikmat = t.Contains("HIKMAT") || t.Contains("HDSM");
        bool teamB = t == "B" || Regex.IsMatch(t, @"\bTEAM\s*B\b") || Regex.IsMatch(t, @"\(\s*B\s*\)");
        bool teamA = t == "A" || Regex.IsMatch(t, @"\bTEAM\s*A\b") || Regex.IsMatch(t, @"\(\s*A\s*\)");

        // Ambiguous combinations (e.g. "HIKMAT DUTA TEAM B", "HIKMAT / CHK", "TEAM A / TEAM B") open the picker.
        if (hikmat) return teamB || chk ? null : Templates[3];
        if (chk) return teamA || teamB ? null : Templates[2];
        if (teamA && teamB) return null;
        if (teamB) return Templates[1];
        if (teamA) return Templates[0];
        return null;
    }

    public static string BuildDefaultFileName(BrktFormRecord record, PenyataTemplateOption template)
    {
        var id = string.IsNullOrWhiteSpace(record.AktivitiId) ? record.Rujukan : record.AktivitiId;
        var name = BrktFormPdfExporter.SanitizeFileName($"PENYATA - {template.ShortName} - {(id ?? string.Empty).Trim()}");
        return name + ".xlsm";
    }

    // ===========================================================================
    // Pure mapping helpers (no COM)
    // ===========================================================================

    public static Dictionary<string, string> BuildBrktSheetUpdates(BrktFormFullRecord full)
        => BuildBrktSheetUpdates(full, null);

    public static Dictionary<string, string> BuildBrktSheetUpdates(BrktFormFullRecord full, PenyataTemplateOption? template)
    {
        ArgumentNullException.ThrowIfNull(full);
        var u = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var p = ParsePayload(full.ParsedPayloadJson);
        string Date(DateTime? d) => d.HasValue ? d.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : string.Empty;
        void Set(string addr, string? v) { if (!string.IsNullOrWhiteSpace(v)) u[addr] = v.Trim(); }

        Set("J3", p.F("Wilayah"));
        Set("J4", full.Lokasi);
        Set("J5", full.AktivitiId);
        Set("J6", Date(full.TarikhAduan));
        Set("J8", full.JenisAduan);
        var kontraktor = p.F("Kontraktor");
        Set("J10", kontraktor.Length > 0 ? kontraktor : template?.ContractorLabel);
        Set("J11", full.Team);
        Set("J13", Date(full.TarikhKerja));
        Set("AG12", full.MasaTiba);
        Set("AG13", full.MasaMulaKerja);
        Set("AG14", full.MasaSiapKerja);

        Set("AF6", p.F("Masa Aduan"));
        Set("J7", p.F("Tarikh Arahan", "Tarikh arahan kerja diterima", "Tarikh arahan kerja"));
        Set("AF7", p.F("Masa Arahan", "Masa arahan kerja diterima", "Masa arahan kerja"));
        Set("AF8", p.F("Punca", "Punca masalah", "Punca masalah sebenar"));
        Set("J12", p.F("Tarikh Tiba"));
        Set("J14", p.F("Tarikh Siap"));
        Set("AQ47", p.F("Masa Tutup Air"));
        Set("AQ49", p.F("Masa Buka Air"));
        Set("AQ51", p.F("Flushing", "Flushing minit", "Flushing (minit)"));

        // Lubang: P47..V49 -> rows 47..49, columns P (P), R (L), T (D), V (MC)
        string[] cols = { "P", "R", "T", "V" };
        for (int i = 0; i < Math.Min(3, p.Lubang.Count); i++)
        {
            var cells = LubangCells(p.Lubang[i]);
            for (int c = 0; c < 4; c++) Set(cols[c] + (47 + i), cells[c]);
        }

        Set("A56", full.Catatan);
        Set("AO61", full.NamaPengisi);
        Set("AO62", Date(full.TarikhKerja));

        MapBarang(p, u);
        return u;
    }

    public static Dictionary<string, string> BuildInputSheetUpdates(BrktFormFullRecord full, PenyataTemplateOption template)
    {
        ArgumentNullException.ThrowIfNull(full);
        ArgumentNullException.ThrowIfNull(template);
        var u = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (!string.IsNullOrWhiteSpace(full.AktivitiId)) u["C4"] = full.AktivitiId.Trim();
        u["C6"] = template.ContractorLabel;
        var d = full.TarikhAduan ?? full.TarikhKerja;
        if (d.HasValue) u["C7"] = d.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        return u;
    }

    // Barang -> BRKT rows 35..44. Only exact "<material> <item>" label matches on the first row of each block are mapped;
    // the item label is placed by the template, so we match by row label order given below (best effort, never throws).
    private static readonly (string Mat, string Item, string SizeCol, string QtyCol, int Row)[] BarangRows =
    {
        ("poly", "paip", "H", "K", 35), ("poly", "straight coupler", "H", "K", 36), ("poly", "mta", "H", "K", 37),
        ("poly", "fta", "H", "K", 38), ("poly", "elbow", "H", "K", 39),
        ("injap", "sluive valve", "H", "K", 41), ("injap", "butterfly valve", "H", "K", 42), ("injap", "air valve", "H", "K", 43),
        ("ms", "paip", "T", "W", 35), ("ms", "collar", "T", "W", 36), ("ms", "tee", "T", "W", 37), ("ms", "bend", "T", "W", 38),
        ("ms", "tapper", "T", "W", 39), ("ms", "flange", "T", "W", 40), ("ms", "adaptor", "T", "W", 41),
        ("ms", "end cap", "T", "W", 42), ("ms", "vjc", "T", "W", 43), ("ms", "v.a", "T", "W", 44),
        ("ss", "paip", "AF", "AI", 35), ("ss", "elbow", "AF", "AI", 36), ("ss", "nipple", "AF", "AI", 37), ("ss", "socket", "AF", "AI", 38),
        ("upvc", "paip", "AF", "AI", 41)
    };

    private static void MapBarang(Payload p, Dictionary<string, string> u)
    {
        var used = new HashSet<(string, int)>();
        foreach (var (name, size, qty) in p.Barang)
        {
            try
            {
                var n = (name ?? string.Empty).ToLowerInvariant().Trim();
                if (n.Length == 0) continue;
                string? mat = null;
                if (W(n, "upvc", "u.p.v.c", "pvc")) mat = "upvc";
                else if (W(n, "stainless", "stainless steel", "ss", "s.s")) mat = "ss";
                else if (W(n, "mild steel", "ms", "m.s")) mat = "ms";
                else if (W(n, "poly", "hdpe", "pe")) mat = "poly";
                else if (W(n, "sluive valve", "sluice valve", "gate valve", "sluive", "sluice")) mat = "injap";
                else if (W(n, "butterfly valve", "butterfly", "air valve")) mat = "injap";
                if (mat == null) continue;

                string? item = null;
                if (mat == "injap")
                    item = W(n, "sluive valve", "sluice valve", "gate valve", "sluive", "sluice") ? "sluive valve"
                        : W(n, "butterfly valve", "butterfly") ? "butterfly valve" : "air valve";
                else
                {
                    var cand = BarangRows.Where(r => r.Mat == mat).Select(r => r.Item).ToList();
                    item = cand.FirstOrDefault(i => i != "paip" && W(n, i, i == "tapper" ? "taper" : i, i == "adaptor" ? "adapter" : i))
                        ?? (W(n, "paip", "pipe") ? "paip" : null);
                }
                if (item == null) continue;
                var row = BarangRows.FirstOrDefault(r => r.Mat == mat && r.Item == item);
                if (row.Item == null || !used.Add((row.Mat + row.Item, row.Row))) continue; // clear match only; first wins
                if (!string.IsNullOrWhiteSpace(size)) u[row.SizeCol + row.Row] = size.Trim();
                if (!string.IsNullOrWhiteSpace(qty)) u[row.QtyCol + row.Row] = qty.Trim();
            }
            catch { /* best effort */ }
        }
    }

    // ===========================================================================
    // Export (COM)
    // ===========================================================================

    public static void ExportToXlsm(BrktFormFullRecord full, PenyataTemplateOption template, string outputPath)
    {
        ArgumentNullException.ThrowIfNull(full);
        ArgumentNullException.ThrowIfNull(template);
        if (string.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("Output path is required.", nameof(outputPath));

        var tempXltm = Path.Combine(Path.GetTempPath(), $"SKSB_Penyata_{Guid.NewGuid():N}.xltm");
        using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(template.ResourceName)
                       ?? throw new FileNotFoundException("Embedded Penyata template not found: " + template.ResourceName))
        using (var fs = File.Create(tempXltm))
            s.CopyTo(fs);

        var sw = System.Diagnostics.Stopwatch.StartNew();
        dynamic? app = null; dynamic? wb = null;
        bool? ev = null, da = null, su = null;
        int? calc = null, autoSec = null;
        try
        {
            app = ExcelDnaUtil.Application;
            ev = app.EnableEvents; da = app.DisplayAlerts; su = app.ScreenUpdating;
            try { calc = (int)app.Calculation; } catch { }
            app.EnableEvents = false; app.DisplayAlerts = false; app.ScreenUpdating = false;
            try { app.Calculation = -4135; } catch { }

            try { autoSec = (int)app.AutomationSecurity; app.AutomationSecurity = 3; } catch { autoSec = null; }
            Logger.Log("[PenyataExporter] template extracted (" + sw.ElapsedMilliseconds + "ms)");

            wb = app.Workbooks.Add(tempXltm);
            Logger.Log("[PenyataExporter] Workbooks.Add done (" + sw.ElapsedMilliseconds + "ms)");
            WriteSheet(wb, "BRKT", BuildBrktSheetUpdates(full, template));
            Logger.Log("[PenyataExporter] WriteSheet BRKT done (" + sw.ElapsedMilliseconds + "ms)");
            WriteSheet(wb, "INPUT", BuildInputSheetUpdates(full, template));
            Logger.Log("[PenyataExporter] WriteSheet INPUT done (" + sw.ElapsedMilliseconds + "ms)");
            foreach (var sn in new[] { "BRKT", "INPUT", "PENYATA", "INVOICE" })
            {
                dynamic? cws = null;
                try { cws = wb.Worksheets[sn]; cws.Calculate(); } catch { }
                finally { Release(cws); }
            }
            Logger.Log("[PenyataExporter] Calculate done (" + sw.ElapsedMilliseconds + "ms)");

            if (File.Exists(outputPath)) File.Delete(outputPath);
            try { wb.SaveAs(outputPath, 52); } // xlOpenXMLWorkbookMacroEnabled
            catch (Exception ex) { Logger.LogException("PenyataExporter.SaveAs", ex); throw; }
            Logger.Log("[PenyataExporter] SaveAs done (" + sw.ElapsedMilliseconds + "ms)");
            wb.Close(false);
            Release(wb); wb = null;
            Logger.Log("[PenyataExporter] Close done (" + sw.ElapsedMilliseconds + "ms)");
        }
        finally
        {
            try { if (app != null && autoSec.HasValue) app.AutomationSecurity = autoSec.Value; } catch { }
            try { if (wb != null) { wb.Close(false); Release(wb); } } catch { }
            try { if (app != null) { if (ev.HasValue) app.EnableEvents = ev.Value; } } catch { }
            try { if (app != null) { if (da.HasValue) app.DisplayAlerts = da.Value; } } catch { }
            try { if (app != null) { if (su.HasValue) app.ScreenUpdating = su.Value; } } catch { }
            try { if (app != null && calc.HasValue) app.Calculation = calc.Value; } catch { }
            try { if (File.Exists(tempXltm)) File.Delete(tempXltm); } catch { }
        }
    }

    private static void WriteSheet(dynamic wb, string sheetName, Dictionary<string, string> updates)
    {
        dynamic? ws = null;
        try
        {
            try { ws = wb.Worksheets[sheetName]; } catch { ws = null; }
            if (ws == null) return;
            foreach (var kv in updates)
            {
                dynamic? cell = null;
                try
                {
                    cell = ws.Range[kv.Key];
                    if (cell.HasFormula is true) continue; // never overwrite formulas
                    try
                    {
                        string? nf = null;
                        try { nf = cell.NumberFormat as string; } catch { }
                        if (string.IsNullOrEmpty(nf) || string.Equals(nf, "General", StringComparison.OrdinalIgnoreCase))
                            cell.NumberFormat = "@";
                    }
                    catch { /* sheet protection may block NumberFormat on unlocked cells; still write Value2 */ }
                    cell.Value2 = kv.Value;
                }
                catch (Exception ex) { Logger.LogException("PenyataExporter.WriteCell " + sheetName + "!" + kv.Key, ex); }
                finally { Release(cell); }
            }
        }
        finally { Release(ws); }
    }

    private static void Release(object? o)
    {
        try { if (o != null && Marshal.IsComObject(o)) Marshal.FinalReleaseComObject(o); } catch { }
    }

    // ===========================================================================
    // Payload parsing (mirrors BrktFormHtmlRenderer)
    // ===========================================================================

    private sealed class Payload
    {
        public List<(string Name, string Size, string Qty)> Barang { get; } = new();
        public List<string> Lubang { get; } = new();
        public Dictionary<string, string> Fields { get; } = new(StringComparer.OrdinalIgnoreCase);

        public string F(params string[] keys)
        {
            foreach (var k in keys)
                if (Fields.TryGetValue(k, out var v) && !string.IsNullOrWhiteSpace(v)) return v.Trim();
            return string.Empty;
        }
    }

    private static Payload ParsePayload(string? json)
    {
        var p = new Payload();
        try
        {
            using var doc = JsonDocument.Parse(string.IsNullOrWhiteSpace(json) ? "{}" : json);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return p;
            if (root.TryGetProperty("barang", out var b) && b.ValueKind == JsonValueKind.Array)
                foreach (var it in b.EnumerateArray())
                    if (it.ValueKind == JsonValueKind.Object)
                        p.Barang.Add((Prop(it, "name"), Prop(it, "size"), Prop(it, "qty")));
            if (root.TryGetProperty("lubang", out var l) && l.ValueKind == JsonValueKind.Array)
                foreach (var it in l.EnumerateArray())
                {
                    var s = ScalarText(it);
                    if (!string.IsNullOrWhiteSpace(s)) p.Lubang.Add(s);
                }
            if (root.TryGetProperty("fields", out var f) && f.ValueKind == JsonValueKind.Object)
                foreach (var kv in f.EnumerateObject())
                    p.Fields[kv.Name] = ScalarText(kv.Value);
        }
        catch (JsonException) { }
        catch (InvalidOperationException) { }
        return p;
    }

    private static string ScalarText(JsonElement e) => e.ValueKind switch
    {
        JsonValueKind.String => e.GetString() ?? string.Empty,
        JsonValueKind.Number => e.GetRawText(),
        JsonValueKind.True => "true",
        JsonValueKind.False => "false",
        _ => string.Empty
    };

    private static string Prop(JsonElement e, string name) =>
        e.TryGetProperty(name, out var v) ? ScalarText(v) : string.Empty;

    private static string[] LubangCells(string raw)
    {
        var parts = (raw ?? string.Empty).Split('|').Select(x => x.Trim()).ToList();
        while (parts.Count < 4) parts.Add(string.Empty);
        string pp = parts[1], ll = parts[2], dd = parts[3], mc = string.Empty;
        if (TryNum(pp, out var a) && TryNum(ll, out var b) && TryNum(dd, out var c))
            mc = (a * b * c).ToString("0.###", CultureInfo.InvariantCulture);
        return new[] { pp, ll, dd, mc };
    }

    private static bool TryNum(string s, out double v) =>
        double.TryParse(s.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out v);

    private static bool W(string text, params string[] aliases)
    {
        foreach (var a in aliases)
            if (Regex.IsMatch(text, @"(?<![a-z0-9])" + Regex.Escape(a) + @"(?![a-z0-9])")) return true;
        return false;
    }
}
