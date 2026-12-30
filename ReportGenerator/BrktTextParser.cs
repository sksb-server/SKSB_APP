namespace SKSB_App.ReportGenerator;

using System.Globalization;
using System.Text.Json;

public sealed class BrktParsedForm
{
    public string SubmissionKind { get; init; } = "form";
    public string Rujukan { get; init; } = string.Empty;
    public int Versi { get; init; } = 1;
    public string AktivitiId { get; init; } = string.Empty;
    public string Team { get; init; } = string.Empty;
    public string Lokasi { get; init; } = string.Empty;
    public string JenisAduan { get; init; } = string.Empty;
    public DateTime? TarikhAduan { get; init; }
    public DateTime? TarikhKerja { get; init; }
    public string MasaTiba { get; init; } = string.Empty;
    public string MasaMulaKerja { get; init; } = string.Empty;
    public string MasaSiapKerja { get; init; } = string.Empty;
    public string NamaPengisi { get; init; } = string.Empty;
    public string Catatan { get; init; } = string.Empty;
    public string ParsedPayloadJson { get; init; } = "{}";
    public string RawText { get; init; } = string.Empty;
}

/// <summary>Deterministic port of DMZ_Bots/shared/brkt_parser.py.</summary>
public static class BrktTextParser
{
    private const string Incomplete = "Borang tidak lengkap (tiada TAMAT). Sila hantar semula.";
    private static readonly string[] Required = { "Rujukan", "Aktiviti ID", "Team", "Lokasi" };

    public static (BrktParsedForm? parsed, string? error) Parse(string? text)
    {
        text ??= string.Empty;
        var (kind, body) = SplitLines(text);
        if (kind == null) return (null, Incomplete);

        var fields = new Dictionary<string, string>(StringComparer.Ordinal);
        var barang = new List<Dictionary<string, string>>();
        var lubang = new List<string>();

        foreach (var ln in body)
        {
            int idx = ln.IndexOf(':');
            if (idx < 0) continue;
            var key = ln[..idx].Trim();
            var val = ln[(idx + 1)..].Trim();
            if (key.Length == 0 || val.Length == 0) continue;

            if (IsIndexed(key, "Barang", 2, 1, 99)) barang.Add(ParseBarang(val));
            else if (IsIndexed(key, "Lubang", 1, 1, 3)) lubang.Add(val);
            else fields[key] = val;
        }

        foreach (var k in Required)
            if (!fields.TryGetValue(k, out var v) || v.Length == 0)
                return (null, $"Borang tiada {k}. Sila betulkan dan hantar semula.");

        int versi = 1;
        if (fields.TryGetValue("Versi", out var vs))
        {
            fields.Remove("Versi");
            versi = int.TryParse(vs, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : 0;
        }
        if (versi < 1) return (null, "Versi tidak sah. Sila betulkan dan hantar semula.");

        var keselamatan = Pop(fields, "Keselamatan");
        var mesin = Pop(fields, "Mesin digunakan");

        var payload = new Dictionary<string, object>
        {
            ["barang"] = barang,
            ["lubang"] = lubang,
            ["keselamatan"] = keselamatan,
            ["mesin_digunakan"] = mesin,
            ["fields"] = fields,
        };

        string G(string k) => fields.TryGetValue(k, out var v) ? v : string.Empty;

        return (new BrktParsedForm
        {
            SubmissionKind = kind,
            Rujukan = fields["Rujukan"],
            Versi = versi,
            AktivitiId = fields["Aktiviti ID"],
            Team = fields["Team"],
            Lokasi = fields["Lokasi"],
            JenisAduan = G("Jenis aduan"),
            TarikhAduan = ParseDate(G("Tarikh aduan")),
            TarikhKerja = ParseDate(G("Tarikh kerja")),
            MasaTiba = G("Masa tiba"),
            MasaMulaKerja = G("Masa mula kerja"),
            MasaSiapKerja = G("Masa siap kerja"),
            NamaPengisi = G("Nama pengisi"),
            Catatan = G("Catatan"),
            ParsedPayloadJson = JsonSerializer.Serialize(payload),
            RawText = text,
        }, null);
    }

    private static (string? kind, List<string> body) SplitLines(string text)
    {
        var lines = text.Replace("\r", string.Empty).Split('\n').Select(l => l.Trim()).ToList();
        for (int i = 0; i < lines.Count; i++)
        {
            string? kind = lines[i] switch { "BORANG BRKT" => "form", "BATAL BRKT" => "cancel", _ => null };
            if (kind == null) continue;
            for (int j = i + 1; j < lines.Count; j++)
                if (lines[j] == "TAMAT") return (kind, lines.GetRange(i + 1, j - i - 1));
            return (null, new List<string>());
        }
        return (null, new List<string>());
    }

    // Matches "<prefix> <digits>" case-insensitively with 1..maxDigits digits in [min,max] shape (regex-equivalent).
    private static bool IsIndexed(string key, string prefix, int maxDigits, int min, int max)
    {
        if (key.Length <= prefix.Length + 1) return false;
        if (!key.StartsWith(prefix + " ", StringComparison.OrdinalIgnoreCase)) return false;
        var d = key[(prefix.Length + 1)..];
        if (d.Length > maxDigits || !d.All(c => c is >= '0' and <= '9')) return false;
        return max != 3 || (d.Length == 1 && d[0] >= '1' && d[0] <= '3');
    }

    private static Dictionary<string, string> ParseBarang(string value)
    {
        var parts = value.Split('|').Select(p => p.Trim()).ToList();
        while (parts.Count < 3) parts.Add(string.Empty);
        return new Dictionary<string, string> { ["name"] = parts[0], ["size"] = parts[1], ["qty"] = parts[2] };
    }

    private static List<string> Pop(Dictionary<string, string> f, string key)
    {
        if (!f.Remove(key, out var v)) return new List<string>();
        return v.Split(';').Select(p => p.Trim()).Where(p => p.Length > 0).ToList();
    }

    private static DateTime? ParseDate(string v) =>
        DateTime.TryParseExact(v.Trim(), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d)
            ? d : null;
}
