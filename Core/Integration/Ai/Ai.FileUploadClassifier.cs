namespace SKSB_App.Core.Integration.Ai;

using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;

public sealed record FileUploadClassification(string ManagerKey, string TargetFolder, string? EntityId, string? TargetDate, string Summary, bool UsedAi);

/// <summary>Routes a local file to a manager + server folder: deterministic heuristics first, optional Gemini refinement.</summary>
public static class FileUploadClassifier
{
    private const long MaxAiBytes = 20L * 1024 * 1024;

    private static readonly string[] ScheduleKeywords = { "schedule", "roster", "attendance", "timesheet", "jadual", "kehadiran", "thumbprint" };
    private static readonly string[] VehicleKeywords =
    {
        "geran", "voc", "puspakom", "roadtax", "road tax", "road_tax", "insurance", "cover note", "covernote", "permit", "apad",
        "dbkl", "pma", "pmt", "dosh", "jkkp", "span", "bomba", "jkr", "jpj",
        "fuel", "petronas", "shell", "fleet", "odometer", "workshop", "maintenance", "service"
    };
    private static readonly string[] ClaimKeywords =
    {
        "receipt", "resit", "invoice", "claim", "tuntutan", "petty cash", "pettycash", "payment voucher", "toll", "tng",
        "parking", "hotel", "grab", "meal", "hardware"
    };
    private static readonly string[] ClaimShortTokens = { "inv", "pv" };
    private static readonly string[] ProjectKeywords =
    {
        "purchase order", "letter of award", "ijob", "mwo", "pvt", "boq", "drawing", "penyata kerja", "gambar siap",
        "laporan", "report", "cidb", "hse", "site photo"
    };
    private static readonly string[] ProjectShortTokens = { "po", "loa", "bq" };
    private static readonly string[] StaffKeywords =
    {
        "passport", "work permit", "work_permit", "plks", "fomema", "mykad", "ic copy", "nric", "driving license",
        "driving licence", "gdl", "medical certificate", "leave form", "borang cuti", "kwsp", "perkeso", "socso",
        "payslip", "offer letter"
    };

    // 0-token cross-manager mismatch signals (high-confidence only).
    private static readonly (string Manager, string DisplayName, string[] Keywords)[] StrongSignals =
    {
        ("vehicle", "Vehicle Manager", new[] { "petronas", "smartpay", "shell", "puspakom", "roadtax", "road tax", "road_tax", "cover note", "covernote", "geran" }),
        ("project", "Project Manager", new[] { "ijob", "mwo", "purchase order", "purchase_order", "letter of award", "letter_of_award" }),
        ("claim", "Claim Manager", new[] { "payment voucher", "payment_voucher", "petty cash", "petty_cash", "pettycash" }),
        ("staff", "Staff Manager", new[] { "work permit", "work_permit", "plks", "fomema", "mykad", "borang cuti", "borang_cuti", "medical certificate", "medical_certificate" }),
        ("schedule", "Schedule Manager", new[] { "attendance", "timesheet", "thumbprint", "jadual" })
    };

    private static readonly Regex PlateRegex = new(@"(?<![A-Za-z0-9])[A-Z]{1,3}\s?\d{1,4}\s?[A-Z]?(?![A-Za-z0-9])", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    private static readonly Regex ProjectCodeRegex = new(@"\b(iJob-[A-Za-z0-9]+(?:\([A-Za-z0-9]+\))?-(?:\d{2}/\d{2}/\d{2}(?:-\d+)?|(?:SA-)?\d+[A-Za-z0-9\-_]*)|(IJOB|MWO|PVT|INT|OTH|DP)[-_ ]?\d+[A-Za-z0-9\-_/]*)", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    private static readonly Regex DateRegex = new(@"(20\d{2})[-_.]?(0[1-9]|1[0-2])[-_.]?(0[1-9]|[12]\d|3[01])", RegexOptions.Compiled);

    public static async Task<FileUploadClassification> ClassifyAsync(string localFilePath, CancellationToken ct = default)
    {
        var baseline = ClassifyDeterministic(localFilePath);

        try
        {
            if (ServerEnvironment.IsOnline && File.Exists(localFilePath))
            {
                int userId = AuthContext.CurrentSession?.UserId ?? 0;
                if (userId > 0)
                {
                    var remote = await AiServiceClient.ClassifyFileAsync(userId, localFilePath, ct).ConfigureAwait(false);
                    if (remote != null && remote.ManagerKey is "project" or "vehicle" or "claim" or "staff" or "schedule")
                    {
                        string folder = await ResolveFolderAsync(remote.ManagerKey, remote.EntityId, baseline, ct).ConfigureAwait(false);
                        return remote with { TargetFolder = folder };
                    }
                }

                string? mime = GeminiClient.GetDocumentMimeType(localFilePath);
                var cfg = AiSettingsRepository.GetGeminiConfig();
                if (mime != null && !string.IsNullOrWhiteSpace(cfg.ApiKey) && new FileInfo(localFilePath).Length <= MaxAiBytes)
                {
                    byte[] bytes = await File.ReadAllBytesAsync(localFilePath, ct).ConfigureAwait(false);
                    string json = await GeminiClient.ExtractJsonFromDocumentAsync(
                        cfg.ApiKey, AiSettingsRepository.GetGeminiLiteModel(), bytes, mime, BuildPrompt(Path.GetFileName(localFilePath)),
                        null, BuildSchema(), 1024, ct, thinkingLevel: "minimal").ConfigureAwait(false);

                    var ai = await ParseAiAsync(json, baseline, ct).ConfigureAwait(false);
                    if (ai != null) return ai;
                }
            }
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[FileUploadClassifier] AI classification failed, using heuristics ({ex.GetType().Name}: {ex.Message})");
        }

        return baseline;
    }

    // =========================================================================
    // 1. DETERMINISTIC HEURISTICS
    // =========================================================================
    private static FileUploadClassification ClassifyDeterministic(string path)
    {
        string name = Path.GetFileNameWithoutExtension(path ?? string.Empty);
        string ext = Path.GetExtension(path ?? string.Empty).ToLowerInvariant();
        string hay = ((path ?? string.Empty) + " " + name).ToLowerInvariant().Replace('\\', ' ').Replace('/', ' ');
        var tokens = Regex.Split(hay, @"[^a-z0-9]+").Where(t => t.Length > 0).ToHashSet();

        bool isSheet = ext is ".xlsx" or ".xlsm" or ".xls" or ".csv";
        bool isImage = ext is ".jpg" or ".jpeg" or ".png" or ".webp";
        bool hasAttendanceHint = ContainsAny(hay, "attendance", "proof", "kehadiran", "thumbprint") || DateRegex.IsMatch(name);

        string? date = null;
        var dm = DateRegex.Match(name);
        if (dm.Success) date = $"{dm.Groups[1].Value}-{dm.Groups[2].Value}-{dm.Groups[3].Value}";

        bool scheduleKw = ContainsAny(hay, ScheduleKeywords);
        if ((isSheet && scheduleKw) || (isImage && ContainsAny(hay, "attendance", "kehadiran", "thumbprint")) ||
            (isImage && hasAttendanceHint && ContainsAny(hay, "proof")))
        {
            string folder = isImage ? "AttendanceProofs" : "ScheduleSheets";
            return new("schedule", folder, null, date, $"Looks like a schedule/attendance file ({folder}).", false);
        }

        var pm = ProjectCodeRegex.Match(name);
        string? plate = FindPlate(name);

        if (ContainsAny(hay, StaffKeywords))
            return new("staff", "_Inbox/Staff", null, date, "Looks like a staff document (_Inbox/Staff).", false);

        if (ContainsAny(hay, VehicleKeywords) || (plate != null && !pm.Success))
            return new("vehicle", "_Inbox/Vehicles", plate, date, "Looks like a vehicle document (_Inbox/Vehicles).", false);

        if (ContainsAny(hay, ClaimKeywords) || tokens.Overlaps(ClaimShortTokens))
            return new("claim", "_Inbox/Claims", null, date, "Looks like a claim receipt/document (_Inbox/Claims).", false);

        if (pm.Success || ContainsAny(hay, ProjectKeywords) || tokens.Overlaps(ProjectShortTokens))
            return new("project", "_Inbox/Projects", pm.Success ? pm.Value.ToUpperInvariant() : null, date,
                "Looks like a project document (_Inbox/Projects).", false);

        return new("project", "_Inbox/Projects", null, date, "No clear match; defaulting to Projects (_Inbox/Projects).", false);
    }

    /// <summary>
    /// Fast 0-token check (filename only): returns a different manager only when every strong signal in the batch
    /// agrees on it and nothing points to <paramref name="currentManagerKey"/>.
    /// </summary>
    public static (string TargetManager, string DisplayName, string Reason)? TryDetectManagerMismatch(
        string currentManagerKey, IEnumerable<string> localFilePaths)
    {
        if (localFilePaths == null) return null;
        string current = (currentManagerKey ?? string.Empty).Trim().ToLowerInvariant();

        string? detected = null, display = null;
        var hits = new List<string>();
        int checkedCount = 0;

        foreach (var path in localFilePaths)
        {
            if (string.IsNullOrWhiteSpace(path)) continue;
            checkedCount++;
            string hay = Path.GetFileName(path).ToLowerInvariant().Replace('-', ' ');

            foreach (var (mgr, name, kws) in StrongSignals)
            {
                foreach (var kw in kws)
                {
                    if (!hay.Contains(kw, StringComparison.Ordinal)) continue;
                    if (mgr == current) return null;                        // current manager scores > 0
                    if (detected != null && detected != mgr) return null;   // conflicting signals
                    detected = mgr;
                    display = name;
                    string h = kw.Replace('_', ' ');
                    if (!hits.Contains(h)) hits.Add(h);
                }
            }
        }

        if (checkedCount == 0 || detected == null || display == null || detected == current) return null;
        return (detected, display, "filename mentions " + string.Join(", ", hits.Take(3).Select(h => $"\"{h}\"")));
    }

    private static bool ContainsAny(string hay, params string[] needles)
    {
        foreach (var n in needles)
            if (hay.Contains(n, StringComparison.Ordinal)) return true;
        return false;
    }

    private static string? FindPlate(string name)
    {
        var m = PlateRegex.Match(name);
        return m.Success && m.Value.Any(char.IsDigit) && m.Value.Any(char.IsLetter) ? m.Value.Replace(" ", "").ToUpperInvariant() : null;
    }

    // =========================================================================
    // 2. GEMINI REFINEMENT
    // =========================================================================
    private static string BuildPrompt(string fileName) =>
        "Classify this uploaded business document for routing. " +
        "manager: project (POs, LOA, drawings, reports, site photos), vehicle (geran, VOC, puspakom, road tax, insurance, fuel, workshop), " +
        "claim (receipts, invoices, petty cash, toll, parking, hotel), " +
        "staff (IC/MyKad, passport, work permit/PLKS, FOMEMA, driving or skill license, medical certificate, leave form, payslip, KWSP/SOCSO), " +
        "schedule (rosters, timesheets, attendance proofs). " +
        "entity_id: project code, vehicle plate or staff ID if visible, else null. target_date: YYYY-MM-DD if clearly shown, else null. " +
        "summary: one short sentence. target_folder: your suggested server folder. File name: " + fileName;

    private static JsonObject BuildSchema() => new()
    {
        ["type"] = "OBJECT",
        ["properties"] = new JsonObject
        {
            ["manager"] = new JsonObject
            {
                ["type"] = "STRING",
                ["enum"] = new JsonArray("project", "vehicle", "claim", "staff", "schedule")
            },
            ["target_folder"] = new JsonObject { ["type"] = "STRING" },
            ["entity_id"] = new JsonObject { ["type"] = "STRING", ["nullable"] = true },
            ["target_date"] = new JsonObject { ["type"] = "STRING", ["nullable"] = true },
            ["summary"] = new JsonObject { ["type"] = "STRING" }
        },
        ["required"] = new JsonArray("manager", "target_folder", "summary")
    };

    private static async Task<FileUploadClassification?> ParseAiAsync(string json, FileUploadClassification baseline, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(json)) return null;
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;
        if (root.ValueKind != JsonValueKind.Object) return null;

        string? Str(string prop) =>
            root.TryGetProperty(prop, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString()?.Trim() : null;

        string manager = (Str("manager") ?? string.Empty).ToLowerInvariant();
        if (manager is not ("project" or "vehicle" or "claim" or "staff" or "schedule")) return null;

        string? entityId = Str("entity_id");
        if (string.IsNullOrWhiteSpace(entityId)) entityId = null;
        string? date = Str("target_date");
        if (date != null && !DateOnly.TryParseExact(date, "yyyy-MM-dd", out _)) date = null;
        string summary = Str("summary") ?? string.Empty;
        if (summary.Length > 300) summary = summary[..300];

        string folder = await ResolveFolderAsync(manager, entityId, baseline, ct).ConfigureAwait(false);
        return new FileUploadClassification(manager, folder, entityId, date,
            string.IsNullOrWhiteSpace(summary) ? $"AI routed to {manager} ({folder})." : summary, true);
    }

    private static async Task<string> ResolveFolderAsync(string manager, string? entityId, FileUploadClassification baseline, CancellationToken ct)
    {
        switch (manager)
        {
            case "claim":
                return "_Inbox/Claims";
            case "staff":
                return await FindFolderAsync("staff", entityId, "StaffProfiles/", ct).ConfigureAwait(false) ?? "_Inbox/Staff";
            case "schedule":
                return baseline.ManagerKey == "schedule" ? baseline.TargetFolder
                     : (baseline.TargetFolder == "AttendanceProofs" ? "AttendanceProofs" : "ScheduleSheets");
            case "project":
                return await FindFolderAsync("project", entityId, null, ct).ConfigureAwait(false) ?? "_Inbox/Projects";
            default:
                return await FindFolderAsync("vehicle", entityId, "Vehicles/", ct).ConfigureAwait(false) ?? "_Inbox/Vehicles";
        }
    }

    /// <summary>Best-effort lookup of an existing top-level folder matching <paramref name="entityId"/> in the server tree.</summary>
    private static async Task<string?> FindFolderAsync(string manager, string? entityId, string? requiredPrefix, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(entityId)) return null;
        try
        {
            var tree = await FileTreeClient.GetTreeAsync(manager, refresh: false, ct: ct).ConfigureAwait(false);
            string key = entityId.Trim().Replace(" ", "");
            foreach (var n in tree.Nodes)
            {
                if (!n.IsFolder || string.IsNullOrWhiteSpace(n.RelativePath)) continue;
                string rel = n.RelativePath.Replace('\\', '/').Trim('/');
                if (rel.StartsWith("_Inbox", StringComparison.OrdinalIgnoreCase)) continue;
                if (requiredPrefix != null && !rel.StartsWith(requiredPrefix, StringComparison.OrdinalIgnoreCase)) continue;

                string leaf = rel[(rel.LastIndexOf('/') + 1)..].Replace(" ", "");
                bool linked = string.Equals(n.LinkedEntityId, entityId, StringComparison.OrdinalIgnoreCase);
                if (linked || leaf.StartsWith(key, StringComparison.OrdinalIgnoreCase) || leaf.Equals(key, StringComparison.OrdinalIgnoreCase))
                    return rel;
            }
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex)
        {
            AppLogger.Warn($"[FileUploadClassifier] Folder lookup skipped ({ex.GetType().Name}: {ex.Message})");
        }
        return null;
    }
}
