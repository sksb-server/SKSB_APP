namespace SKSB_App.ReportGenerator;

using System.Globalization;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

/// <summary>Renders a BRKT submission as a single-page A4 HTML replica of the Air Selangor BRKT form.</summary>
public static class BrktFormHtmlRenderer
{
    private sealed class Payload
    {
        public List<(string Name, string Size, string Qty)> Barang { get; } = new();
        public List<string> Lubang { get; } = new();
        public List<string> Keselamatan { get; } = new();
        public List<string> Mesin { get; } = new();
        public Dictionary<string, string> Fields { get; } = new(StringComparer.OrdinalIgnoreCase);

        public string F(params string[] keys)
        {
            foreach (var k in keys)
                if (Fields.TryGetValue(k, out var v) && !string.IsNullOrWhiteSpace(v)) return v.Trim();
            return string.Empty;
        }
    }

    private const string Tick = "&#10003;";

    private const string Css =
        "@page{size:A4 portrait;margin:6mm}" +
        "*{box-sizing:border-box}" +
        "html,body{margin:0;padding:0;-webkit-print-color-adjust:exact;print-color-adjust:exact}" +
        "body{font-family:Arial,Helvetica,sans-serif;font-size:6.8pt;line-height:1.15;color:#111;background:#fff}" +
        ".page{width:100%;max-width:198mm;margin:0 auto;break-inside:avoid;page-break-inside:avoid}" +
        ".banner{background:#1f2d46;color:#fff;text-align:center;font-weight:bold;font-style:italic;text-transform:uppercase;" +
        "font-size:11.5pt;padding:1.8mm 2mm;position:relative;letter-spacing:.3px}" +
        ".banner .ref{position:absolute;right:2mm;bottom:.7mm;font-size:5.5pt;font-style:normal;font-weight:normal;opacity:.8;text-transform:none}" +
        ".sec{border:.3mm solid #333;margin-top:1mm;break-inside:avoid;page-break-inside:avoid}" +
        ".sh{background:#dfe5ee;font-weight:bold;padding:.4mm 1.4mm;border-bottom:.3mm solid #333;font-size:6.8pt}" +
        "table{border-collapse:collapse;width:100%}" +
        "td,th{border:.2mm solid #666;padding:.32mm 1.1mm;vertical-align:middle;text-align:left}" +
        "th{background:#f0f3f8;font-weight:bold;font-size:6.4pt}" +
        "td.l{background:#f7f9fc;white-space:nowrap}" +
        "td.c,th.c{text-align:center}" +
        "table.split{border:0;break-inside:avoid;page-break-inside:avoid}table.split>tbody>tr>td{border:0;padding:0;vertical-align:top}" +
        "table.split .gap{width:1.2mm}" +
        "table.nb td{border:0}" +
        ".cb{display:inline-block;width:2.7mm;height:2.7mm;border:.25mm solid #222;text-align:center;line-height:2.4mm;" +
        "font-size:6.2pt;font-weight:bold;vertical-align:middle;margin-right:.9mm;background:#fff}" +
        ".ci{padding:.12mm 0;white-space:nowrap}" +
        ".ci b{font-weight:bold;margin-left:.5mm}" +
        ".sub{background:#eef1f6;font-weight:bold;text-align:center}" +
        ".v{font-weight:bold;overflow-wrap:anywhere;word-break:break-word}" +
        ".note{width:6mm;padding:0;position:relative;border-left:.2mm solid #666!important}" +
        ".note-in{position:absolute;inset:.8mm .4mm;display:flex;align-items:center;justify-content:center;" +
        "writing-mode:vertical-rl;transform:rotate(180deg);font-size:4.6pt;line-height:1.15;text-align:center}" +
        ".sig{height:9mm}" +
        ".muted{color:#555;font-size:5.8pt;margin-top:.6mm;overflow-wrap:anywhere;word-break:break-word}" +
        ".cat{white-space:pre-wrap;min-height:11mm;padding:.8mm 1.4mm;flex:1;overflow-wrap:anywhere;word-break:break-word}" +
        ".bot{display:flex;gap:1.2mm;margin-top:1mm;align-items:stretch;break-inside:avoid;page-break-inside:avoid}" +
        ".bot>.sec{margin-top:0;min-width:0;display:flex;flex-direction:column}";

    private static readonly string[] MesinCol1 = { "Mesin Pemotong Jalan", "Mesin Pemampat", "Mesin Pemecah Batu", "Mesin Kimpal" };
    private static readonly string[] MesinCol2 = { "Pemotong Paip", "Pam Air", "Kren", "Jengkaut" };
    private static readonly string[] MesinCol3 = { "Jengkorek", "Janakuasa", "Pemotong Oxy", "Lori Tipper" };
    private static readonly string[] MesinCol4 = { "Lain-Lain", "Spotlight" };

    private static readonly string[] SafeCol1 = { "Papan Tanda", "Kon Keselamatan", "Papan Tanda Bahaya", "Lampu Baton", "Pengawal Trafik" };
    private static readonly string[] SafeCol2 = { "Topi Keselamatan", "Lampu Sorot", "Janakuasa", "Pemadam Api", "Pita Keselamatan" };
    private static readonly string[] SafeCol3 = { "Vest Pantulan", "Tag Nama", "Baju-T Air Selangor", "Kasut Keselamatan", "Peti Pertolongan Kecemasan" };
    private static readonly string[] SafeCol4 = { "Permit Bekerja", "Lain-Lain" };

    private static readonly string[] PipeTypes = { "MS", "AC", "PE", "UPVC", "GI", "CI", "PS", "SS" };
    private static readonly string[] DamageHub = { "TPL", "SGL", "SBC", "FRL", "CPL", "JEL", "SCL", "LVL" };
    private static readonly string[] DamageRet = { "LCR", "JCR", "DCR", "RSD", "PBU", "HIP", "VCR", "BLC" };

    // Fittings: group -> (row label, aliases)
    private static readonly Dictionary<string, (string Label, string[] Aliases)[]> Fit = new()
    {
        ["poly"] = new[]
        {
            ("Paip", new[] { "paip", "pipe" }),
            ("Straight Coupler", new[] { "straight coupler", "str coupler", "coupler" }),
            ("MTA", new[] { "mta" }), ("FTA", new[] { "fta" }), ("Elbow", new[] { "elbow" })
        },
        ["injap"] = new[]
        {
            ("Sluive Valve", new[] { "sluive valve", "sluice valve", "gate valve", "sluive", "sluice", "gate" }),
            ("Butterfly Valve", new[] { "butterfly valve", "butterfly" }),
            ("Air Valve", new[] { "air valve" })
        },
        ["ms"] = new[]
        {
            ("Paip", new[] { "paip", "pipe" }), ("Collar", new[] { "collar" }), ("Tee", new[] { "tee" }),
            ("Bend", new[] { "bend" }), ("Tapper", new[] { "tapper", "taper", "reducer" }),
            ("Flange", new[] { "flange" }), ("Adaptor", new[] { "adaptor", "adapter" }),
            ("End Cap", new[] { "end cap", "endcap" }), ("VJC", new[] { "vjc" }), ("V.A", new[] { "v.a", "va" })
        },
        ["ss"] = new[]
        {
            ("Paip", new[] { "paip", "pipe" }), ("Elbow", new[] { "elbow" }),
            ("Nipple", new[] { "nipple" }), ("Socket", new[] { "socket" })
        },
        ["upvc"] = new[] { ("Paip", new[] { "paip", "pipe" }) }
    };

    public static string Render(BrktFormFullRecord record)
    {
        ArgumentNullException.ThrowIfNull(record);
        var p = ParsePayload(record.ParsedPayloadJson);

        // Fittings first so we can size the page.
        var fitted = new Dictionary<string, List<(string Size, string Qty)>>(StringComparer.Ordinal);
        var overflow = new List<(string Name, string Size, string Qty)>();
        foreach (var b in p.Barang)
        {
            var key = ResolveFitting(b.Name);
            if (key == null) { overflow.Add(b); continue; }
            if (!fitted.TryGetValue(key, out var l)) fitted[key] = l = new();
            l.Add((b.Size, b.Qty));
        }

        int catLines = (record.Catatan ?? string.Empty).Replace("\r", string.Empty)
            .Split('\n').Sum(l => 1 + l.Length / 100);
        int locLines = (record.Lokasi ?? string.Empty).Replace("\r", string.Empty)
            .Split('\n').Sum(l => 1 + l.Length / 120);
        int fitExtraLines = fitted.Values.Sum(l => Math.Max(0, l.Count - 1));
        int extraRows = Math.Max(0, overflow.Count - 8) + Math.Max(0, p.Lubang.Count - 3)
            + Math.Max(0, catLines - 4) + Math.Max(0, locLines - 2) + fitExtraLines;
        double zoom = Math.Max(0.65, 1.0 - 0.022 * extraRows);

        var sb = new StringBuilder(16 * 1024);
        sb.Append("<!DOCTYPE html><html lang=\"ms\"><head><meta charset=\"utf-8\"><title>BRKT - ")
          .Append(E(string.IsNullOrWhiteSpace(record.AktivitiId) ? record.Rujukan : record.AktivitiId))
          .Append("</title><style>").Append(Css)
          .Append(".page{zoom:").Append(zoom.ToString("0.###", CultureInfo.InvariantCulture)).Append('}')
          .Append("</style></head><body><div class=\"page\">");

        sb.Append("<div class=\"banner\">BORANG REKOD KERJA DITAPAK (BRKT)<span class=\"ref\">")
          .Append(E(record.Rujukan)).Append(" · v").Append(record.Versi).Append("</span></div>");

        AppendAduan(sb, record, p);
        AppendKontraktor(sb, record, p);

        sb.Append("<table class=\"split\" style=\"margin-top:1.2mm\"><tr><td style=\"width:26%\">");
        AppendTenaga(sb, p);
        sb.Append("</td><td class=\"gap\"></td><td style=\"width:74%\">");
        AppendMesin(sb, p);
        sb.Append("</td></tr></table>");

        AppendPaip(sb, p, out var extraPipeTypes);
        AppendKeselamatan(sb, p);
        AppendFittings(sb, fitted, overflow);

        sb.Append("<table class=\"split\" style=\"margin-top:1.2mm\"><tr><td style=\"width:74%\">");
        AppendTurapan(sb, p);
        sb.Append("</td><td class=\"gap\"></td><td style=\"width:26%\">");
        AppendLainAktiviti(sb, p);
        sb.Append("</td></tr></table>");

        sb.Append("<div class=\"bot\"><div class=\"sec\" style=\"flex:68\">");
        AppendCatatanBody(sb, record, p, extraPipeTypes);
        sb.Append("</div><div class=\"sec\" style=\"flex:32\">");
        AppendPengesahanBody(sb, record);
        sb.Append("</div></div>");

        sb.Append("</div></body></html>");
        return sb.ToString();
    }

    // ===========================================================================
    // Sections
    // ===========================================================================

    private static void AppendAduan(StringBuilder sb, BrktFormFullRecord r, Payload p)
    {
        sb.Append("<div class=\"sec\"><div class=\"sh\">1.0 MAKLUMAT ADUAN</div><table>");
        sb.Append("<tr>").Append(L("Wilayah")).Append(V(p.F("Wilayah")))
          .Append(L("Aktiviti ID")).Append(V(r.AktivitiId)).Append("</tr>");
        sb.Append("<tr>").Append(L("Lokasi Kerja Pembaikkan")).Append("<td class=\"v\" colspan=\"3\">")
          .Append(E(r.Lokasi)).Append("</td></tr>");
        sb.Append("<tr>").Append(L("Tarikh Aduan")).Append(V(D(r.TarikhAduan)))
          .Append(L("Masa Aduan")).Append(V(p.F("Masa aduan"))).Append("</tr>");
        sb.Append("<tr>").Append(L("Tarikh Arahan Kerja Diterima"))
          .Append(V(p.F("Tarikh arahan kerja diterima", "Tarikh arahan kerja", "Tarikh arahan")))
          .Append(L("Masa Arahan Kerja Diterima"))
          .Append(V(p.F("Masa arahan kerja diterima", "Masa arahan kerja", "Masa arahan"))).Append("</tr>");
        sb.Append("<tr>").Append(L("Jenis Aduan")).Append(V(r.JenisAduan))
          .Append(L("Punca Masalah Sebenar")).Append(V(p.F("Punca masalah", "Punca masalah sebenar"))).Append("</tr>");
        sb.Append("</table></div>");
    }

    private static void AppendKontraktor(StringBuilder sb, BrktFormFullRecord r, Payload p)
    {
        string name = r.Team ?? string.Empty, teamNo = p.F("Team No");
        var m = Regex.Match(name, @"^(?<name>.+?)\s*\((?<team>[^)]+)\)\s*$");
        if (m.Success) { name = m.Groups["name"].Value.Trim(); teamNo = m.Groups["team"].Value.Trim(); }

        var d = D(r.TarikhKerja);
        sb.Append("<div class=\"sec\"><div class=\"sh\">2.0 MAKLUMAT KONTRAKTOR</div><table>");
        sb.Append("<tr>").Append(L("Nama Kontraktor")).Append(V(name)).Append(L("Team No.")).Append(V(teamNo)).Append("</tr>");
        sb.Append("<tr>").Append(L("Tarikh Tiba Ditapak")).Append(V(d)).Append(L("Masa Tiba Ditapak")).Append(V(r.MasaTiba)).Append("</tr>");
        sb.Append("<tr>").Append(L("Tarikh Mula Kerja")).Append(V(d)).Append(L("Masa Mula Kerja")).Append(V(r.MasaMulaKerja)).Append("</tr>");
        sb.Append("<tr>").Append(L("Tarikh Kerja Siap")).Append(V(d)).Append(L("Masa Kerja Siap")).Append(V(r.MasaSiapKerja)).Append("</tr>");
        sb.Append("</table></div>");
    }

    private static void AppendTenaga(StringBuilder sb, Payload p)
    {
        sb.Append("<div class=\"sec\" style=\"margin-top:0\"><div class=\"sh\">3.0 TENAGA KERJA</div><table>");
        sb.Append("<tr><th>Perkara</th><th class=\"c\" style=\"width:10mm\">Qty</th></tr>");
        Row("Penyelia", p.F("Penyelia"));
        Row("Tukang Paip", p.F("Tukang paip"));
        Row("Jurukimpal", p.F("Jurukimpal"));
        Row("Pekerja Am", p.F("Pekerja am"));
        var lori = p.F("Pemandu lori");
        if (lori.Length > 0) Row("Pemandu Lori", lori);
        var op = p.F("Operator mesin");
        if (op.Length > 0) Row("Operator Mesin", op);
        sb.Append("</table></div>");

        void Row(string label, string qty) =>
            sb.Append("<tr><td class=\"l\">").Append(E(label)).Append("</td><td class=\"c v\">").Append(E(qty)).Append("</td></tr>");
    }

    private static void AppendMesin(StringBuilder sb, Payload p)
    {
        var (matched, others) = MatchItems(p.Mesin, MesinCol1.Concat(MesinCol2).Concat(MesinCol3).Concat(MesinCol4));
        var lain = new List<string>();
        lain.AddRange(others);
        sb.Append("<div class=\"sec\" style=\"margin-top:0\"><div class=\"sh\">4.0 MESIN YANG DIGUNAKAN</div>");
        AppendCheckGrid(sb, new[] { MesinCol1, MesinCol2, MesinCol3, MesinCol4 }, matched, lain, 4);
        sb.Append("</div>");
    }

    private static void AppendPaip(StringBuilder sb, Payload p, out List<string> extraTypes)
    {
        extraTypes = new List<string>();
        var types = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var seg in p.F("Jenis paip rosak", "Jenis paip").Split(new[] { ',', ';', '/' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var segTrim = seg.Trim();
            if (segTrim.Length == 0) continue;
            var found = new List<string>();
            bool allKnown = true;
            foreach (Match m in Regex.Matches(segTrim, @"[A-Za-z][A-Za-z.]*"))
            {
                var t = m.Value.Replace(".", string.Empty).ToUpperInvariant();
                if (t == "HDPE") t = "PE";
                else if (t == "PVC") t = "UPVC";
                if (Array.IndexOf(PipeTypes, t) >= 0) found.Add(t); else allKnown = false;
            }
            if (allKnown && found.Count > 0) foreach (var t in found) types.Add(t);
            else extraTypes.Add(segTrim); // multi-word non-code values (e.g. "Service Valve") stay intact
        }
        var dmg = new HashSet<string>(
            Regex.Matches(p.F("Jenis kerosakan"), @"[A-Za-z]{2,}").Select(m => m.Value.ToUpperInvariant()),
            StringComparer.OrdinalIgnoreCase);
        var size = p.F("Saiz paip rosak", "Saiz paip");

        sb.Append("<div class=\"sec\"><div class=\"sh\">5.0 JENIS, SAIZ DAN KEROSAKAN PAIP</div><table>");
        sb.Append("<tr>").Append(L("Jenis Paip")).Append("<td>").Append(Inline(PipeTypes, types)).Append("</td>")
          .Append(L("Saiz Paip (mm)")).Append(V(size)).Append("</tr>");
        sb.Append("<tr>").Append(L("Jenis Kerosakan - Paip Perhubungan")).Append("<td colspan=\"3\">")
          .Append(Inline(DamageHub, dmg)).Append("</td></tr>");
        sb.Append("<tr>").Append(L("Jenis Kerosakan - Paip Retikulasi")).Append("<td colspan=\"3\">")
          .Append(Inline(DamageRet, dmg)).Append("</td></tr>");
        sb.Append("</table></div>");
    }

    private static void AppendKeselamatan(StringBuilder sb, Payload p)
    {
        var (matched, others) = MatchItems(p.Keselamatan, SafeCol1.Concat(SafeCol2).Concat(SafeCol3).Concat(SafeCol4));
        sb.Append("<div class=\"sec\"><div class=\"sh\">6.0 PERSEDIAAN AWALAN - PERALATAN KESELAMATAN &amp; KESIHATAN</div>");
        AppendCheckGrid(sb, new[] { SafeCol1, SafeCol2, SafeCol3, SafeCol4 }, matched, others, 4);
        sb.Append("</div>");
    }

    private static void AppendFittings(StringBuilder sb,
        Dictionary<string, List<(string Size, string Qty)>> fitted,
        List<(string Name, string Size, string Qty)> overflow)
    {
        var cols = new List<List<string>>();

        var c1 = new List<string>();
        c1.Add(SubRow("POLY (HDPE)"));
        foreach (var f in Fit["poly"]) c1.Add(FitRow(f.Label, fitted, "poly"));
        c1.Add(SubRow("INJAP"));
        foreach (var f in Fit["injap"]) c1.Add(FitRow(f.Label, fitted, "injap"));
        cols.Add(c1);

        var c2 = new List<string> { SubRow("MILD STEEL (M.S)") };
        foreach (var f in Fit["ms"]) c2.Add(FitRow(f.Label, fitted, "ms"));
        cols.Add(c2);

        var c3 = new List<string> { SubRow("STAINLESS STEEL (S.S)") };
        foreach (var f in Fit["ss"]) c3.Add(FitRow(f.Label, fitted, "ss"));
        c3.Add(SubRow("U.P.V.C"));
        foreach (var f in Fit["upvc"]) c3.Add(FitRow(f.Label, fitted, "upvc"));
        cols.Add(c3);

        var c4 = new List<string> { SubRow("LAIN-LAIN") };
        c4.Add(FitRow("STOPCOCK", fitted, "lain"));
        c4.Add(FitRow("M COUPLING", fitted, "lain"));
        foreach (var o in overflow) c4.Add(Cells(o.Name, o.Size, o.Qty));
        for (int i = overflow.Count; i < 8; i++) c4.Add(Cells(string.Empty, string.Empty, string.Empty));
        cols.Add(c4);

        int rows = cols.Max(c => c.Count);
        string blank = Cells(string.Empty, string.Empty, string.Empty);

        sb.Append("<div class=\"sec\"><div class=\"sh\">7.0 BAHAN-BAHAN PELENGKAP (FITTINGS)</div>");
        sb.Append("<table class=\"split\"><tr><td>");
        sb.Append("<table><tr>");
        for (int c = 0; c < 4; c++) sb.Append("<th>Item</th><th class=\"c\">Saiz</th><th class=\"c\">Qty</th>");
        sb.Append("</tr>");
        for (int i = 0; i < rows; i++)
        {
            sb.Append("<tr>");
            foreach (var col in cols) sb.Append(i < col.Count ? col[i] : blank);
            sb.Append("</tr>");
        }
        sb.Append("</table></td><td class=\"note\"><div class=\"note-in\">")
          .Append(E("Sila Pastikan Saiz Adalah Dalam Unit Milimeter (MM) Dan Kuantiti di Tulis Dengan Jelas."))
          .Append("</div></td></tr></table></div>");
    }

    private static void AppendTurapan(StringBuilder sb, Payload p)
    {
        sb.Append("<div class=\"sec\" style=\"margin-top:0\"><div class=\"sh\">8.0 PEMBAIKAN JALAN (TURAPAN) / LAIN-LAIN</div>");
        sb.Append("<table class=\"split\"><tr><td style=\"width:34%\"><table>");
        Left("Tarikh Turapan", p.F("Tarikh turapan"), string.Empty);
        Left("Masa Turapan", p.F("Masa turapan"), string.Empty);
        Left("Tarikh Siap", p.F("Tarikh siap turapan", "Tarikh siap"), string.Empty);
        Left("Masa Siap", p.F("Masa siap turapan", "Masa siap"), string.Empty);
        Left("Buang Tanah", p.F("Buang tanah m3", "Buang tanah"), "mc");
        Left("Interlocking", p.F("Interlocking m2", "Interlocking"), "mcq");
        Left("Longkang", p.F("Longkang m", "Longkang"), "mr");
        Left("Turapan Lantai", p.F("Turapan lantai m2", "Turapan lantai"), "msq");
        Left("Potong Pokok", p.F("Potong pokok btg", "Potong pokok"), "btg");
        sb.Append("</table></td><td class=\"gap\"></td><td><table class=\"split\"><tr><td style=\"width:50%\">");

        // Korekan
        var kor = new List<string[]>();
        for (int i = 0; i < 3; i++) kor.Add(i < p.Lubang.Count ? LubangCells(p.Lubang[i]) : new[] { "", "", "", "" });
        SubTable("Korekan", kor);
        sb.Append("</td><td class=\"gap\"></td><td>");
        var tur = new List<string[]>
        {
            new[] { "", "", "", Meas("Simen", p.F("Simen m2", "Simen"), "m²") },
            new[] { "", "", "", Meas("Tar", p.F("Tar m2", "Tar"), "m²") },
            new[] { "", "", "", "" }
        };
        SubTable("Turapan", tur);
        sb.Append("</td></tr><tr><td style=\"padding-top:1mm\">");
        SubTable("Pasir", new List<string[]>
        {
            new[] { "", "", "", p.F("Pasir m3", "Pasir") }, new[] { "", "", "", "" }, new[] { "", "", "", "" }
        });
        sb.Append("</td><td class=\"gap\"></td><td style=\"padding-top:1mm\">");
        SubTable("Batu Kasaran", new List<string[]>
        {
            new[] { "", "", "", p.F("Batu m3", "Batu kasaran m3", "Batu") }, new[] { "", "", "", "" }, new[] { "", "", "", "" }
        });
        sb.Append("</td></tr></table></td></tr></table></div>");

        void Left(string label, string val, string unit) =>
            sb.Append("<tr><td class=\"l\">").Append(E(label)).Append("</td><td class=\"v\">").Append(E(val))
              .Append("</td><td class=\"c\" style=\"width:7mm\">").Append(E(unit)).Append("</td></tr>");

        void SubTable(string title, List<string[]> rows)
        {
            sb.Append("<table><tr><th>").Append(E(title)).Append("</th><th class=\"c\">P</th><th class=\"c\">L</th><th class=\"c\">D</th><th class=\"c\">mc</th></tr>");
            for (int i = 0; i < rows.Count; i++)
            {
                sb.Append("<tr><td class=\"l\">").Append(i + 1).Append("</td>");
                foreach (var c in rows[i]) sb.Append("<td class=\"c\">").Append(E(c)).Append("</td>");
                sb.Append("</tr>");
            }
            sb.Append("</table>");
        }
    }

    private static void AppendLainAktiviti(StringBuilder sb, Payload p)
    {
        sb.Append("<div class=\"sec\" style=\"margin-top:0\"><div class=\"sh\">9.0 LAIN-LAIN AKTIVITI</div><table>");
        sb.Append("<tr>").Append(L("Masa Tutup Air")).Append(V(p.F("Masa tutup air"))).Append("</tr>");
        sb.Append("<tr>").Append(L("Masa Buka Air")).Append(V(p.F("Masa buka air"))).Append("</tr>");
        sb.Append("<tr>").Append(L("Flushing (Minit)")).Append(V(p.F("Flushing minit", "Flushing (minit)", "Flushing"))).Append("</tr>");
        sb.Append("</table></div>");
    }

    private static void AppendCatatanBody(StringBuilder sb, BrktFormFullRecord r, Payload p, List<string> extraPipeTypes)
    {
        sb.Append("<div class=\"sh\">10.0 CATATAN KONTRAKTOR DITAPAK</div><div class=\"cat\">")
          .Append(E((r.Catatan ?? string.Empty).Replace("\r", string.Empty).Trim())).Append("</div>");

        var meta = new List<string> { $"Rujukan: {r.Rujukan} (v{r.Versi})" };
        var brc = p.F("Besi BRC m2", "Besi BRC");
        if (brc.Length > 0) meta.Add($"Besi BRC: {brc} m²");
        if (extraPipeTypes.Count > 0) meta.Add("Jenis Paip: " + string.Join(", ", extraPipeTypes));
        var lub = p.Lubang.Select(x => x.Split('|')[0].Trim()).Where(x => x.Length > 0).ToList();
        if (lub.Count > 0) meta.Add("Lubang: " + string.Join("; ", lub));
        sb.Append("<div class=\"muted\" style=\"padding:0 1.4mm .8mm\">").Append(E(string.Join(" · ", meta))).Append("</div>");
    }

    private static void AppendPengesahanBody(StringBuilder sb, BrktFormFullRecord r)
    {
        sb.Append("<div class=\"sh\">11.0 PENGESAHAN KERJA SIAP</div><table style=\"flex:1\">");
        sb.Append("<tr><td class=\"l\" colspan=\"2\">Tandatangan Pihak Kontraktor;</td></tr>");
        sb.Append("<tr><td colspan=\"2\" class=\"sig\"></td></tr>");
        sb.Append("<tr>").Append(L("Nama")).Append(V(r.NamaPengisi)).Append("</tr>");
        sb.Append("<tr>").Append(L("Tarikh")).Append(V(D(r.TarikhKerja))).Append("</tr>");
        sb.Append("</table>");
    }

    // ===========================================================================
    // Helpers
    // ===========================================================================

    private static string E(string? s) => WebUtility.HtmlEncode(s ?? string.Empty);
    private static string L(string label) => "<td class=\"l\">" + E(label) + "</td>";
    private static string V(string? val) => "<td class=\"v\">" + E(val) + "</td>";
    private static string D(DateTime? d) => d.HasValue ? d.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : string.Empty;
    private static string SubRow(string title) => "<td class=\"sub\" colspan=\"3\">" + E(title) + "</td>";

    private static string Cells(string item, string size, string qty) =>
        "<td>" + E(item) + "</td><td class=\"c\">" + E(size) + "</td><td class=\"c\">" + E(qty) + "</td>";

    private static string FitRow(string label, Dictionary<string, List<(string Size, string Qty)>> fitted, string group)
    {
        if (!fitted.TryGetValue(group + "|" + label, out var list) || list.Count == 0)
            return Cells(label, string.Empty, string.Empty);
        string Join(IEnumerable<string> xs) => string.Join("<br>", xs.Select(x => x.Length == 0 ? "&nbsp;" : E(x)));
        return "<td>" + E(label) + "</td><td class=\"c\">" + Join(list.Select(x => x.Size))
            + "</td><td class=\"c\">" + Join(list.Select(x => x.Qty)) + "</td>";
    }

    private static string? ResolveFitting(string name)
    {
        var n = (name ?? string.Empty).ToLowerInvariant().Trim();
        if (n.Length == 0) return null;
        if (W(n, "stopcock")) return "lain|STOPCOCK";
        if (W(n, "m coupling", "m. coupling", "m-coupling", "mcoupling")) return "lain|M COUPLING";

        foreach (var (label, aliases) in Fit["injap"])
            if (W(n, aliases)) return "injap|" + label;

        string? mat = null;
        if (W(n, "upvc", "u.p.v.c", "pvc")) mat = "upvc";
        else if (W(n, "stainless", "stainless steel", "ss", "s.s")) mat = "ss";
        else if (W(n, "mild steel", "mild", "ms", "m.s")) mat = "ms";
        else if (W(n, "poly", "hdpe", "pe")) mat = "poly";
        if (mat == null) return null;

        foreach (var (label, aliases) in Fit[mat])
            if (label != "Paip" && W(n, aliases)) return mat + "|" + label;
        return W(n, "paip", "pipe") ? mat + "|Paip" : null;
    }

    private static bool W(string text, params string[] aliases)
    {
        foreach (var a in aliases)
            if (Regex.IsMatch(text, @"(?<![a-z0-9])" + Regex.Escape(a) + @"(?![a-z0-9])")) return true;
        return false;
    }

    private static string Norm(string s) => new string(s.Where(char.IsLetterOrDigit).ToArray()).ToLowerInvariant();

    /// <summary>Matches submitted items against known labels. Returns label -> suffix ("" or "x2"), and unmatched items.</summary>
    private static (Dictionary<string, string> Matched, List<string> Others) MatchItems(
        IEnumerable<string> items, IEnumerable<string> labels)
    {
        var labelList = labels.Where(l => !l.Equals("Lain-Lain", StringComparison.OrdinalIgnoreCase)).Distinct().ToList();
        var matched = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var others = new List<string>();
        foreach (var raw in items)
        {
            var item = (raw ?? string.Empty).Trim();
            if (item.Length == 0) continue;
            string name = item, suffix = string.Empty;
            var q = Regex.Match(item, @"^(?<n>.+?)\s*[x×]\s*(?<q>\d+)\s*$", RegexOptions.IgnoreCase);
            if (q.Success)
            {
                name = q.Groups["n"].Value.Trim();
                if (int.TryParse(q.Groups["q"].Value, out var qty) && qty > 1) suffix = "x" + qty;
            }
            var nn = Norm(name);
            string? best = labelList.FirstOrDefault(l => Norm(l) == nn);
            if (best == null && nn.Length >= 4)
                best = labelList.Where(l => Norm(l).Contains(nn) || nn.Contains(Norm(l)))
                    .OrderBy(l => Math.Abs(Norm(l).Length - nn.Length)).FirstOrDefault();
            if (best != null) matched[best] = suffix;
            else others.Add(item);
        }
        return (matched, others);
    }

    private static void AppendCheckGrid(StringBuilder sb, string[][] cols, Dictionary<string, string> matched,
        List<string> others, int colCount)
    {
        int rows = cols.Max(c => c.Length);
        sb.Append("<table class=\"nb\"><tr>");
        for (int c = 0; c < colCount; c++)
        {
            sb.Append("<td style=\"vertical-align:top;width:").Append(100 / colCount).Append("%\">");
            foreach (var label in cols[c])
            {
                if (label.Equals("Lain-Lain", StringComparison.OrdinalIgnoreCase))
                {
                    bool on = others.Count > 0;
                    sb.Append("<div class=\"ci\" style=\"white-space:normal\"><span class=\"cb\">").Append(on ? Tick : string.Empty)
                      .Append("</span>Lain-Lain");
                    if (on) sb.Append(": <b>").Append(E(string.Join(", ", others))).Append("</b>");
                    sb.Append("</div>");
                    continue;
                }
                bool sel = matched.TryGetValue(label, out var suffix);
                sb.Append("<div class=\"ci\"><span class=\"cb\">").Append(sel ? Tick : string.Empty).Append("</span>")
                  .Append(E(label));
                if (sel && !string.IsNullOrEmpty(suffix)) sb.Append(" <b>").Append(E(suffix)).Append("</b>");
                sb.Append("</div>");
            }
            sb.Append("</td>");
        }
        _ = rows;
        sb.Append("</tr></table>");
    }

    private static string Inline(string[] labels, HashSet<string> selected)
    {
        var sb = new StringBuilder();
        foreach (var l in labels)
            sb.Append("<span class=\"ci\" style=\"margin-right:2.5mm\"><span class=\"cb\">")
              .Append(selected.Contains(l) ? Tick : string.Empty).Append("</span>").Append(E(l)).Append("</span>");
        return sb.ToString();
    }

    private static string Meas(string label, string value, string unit) =>
        value.Length == 0 ? string.Empty : $"{label}: {value} {unit}";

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
            AddStrings(root, "lubang", p.Lubang);
            AddStrings(root, "keselamatan", p.Keselamatan);
            AddStrings(root, "mesin_digunakan", p.Mesin);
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

    private static void AddStrings(JsonElement root, string name, List<string> into)
    {
        if (!root.TryGetProperty(name, out var a) || a.ValueKind != JsonValueKind.Array) return;
        foreach (var it in a.EnumerateArray())
        {
            var s = ScalarText(it);
            if (!string.IsNullOrWhiteSpace(s)) into.Add(s);
        }
    }
}
