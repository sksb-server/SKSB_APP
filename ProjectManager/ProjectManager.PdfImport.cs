namespace SKSB_App.ProjectManager;

using System.Globalization;
using System.Text;
using System.Text.Json;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// SHEETMAPPER HOOKS (reuse the private code-generation / SQL Account rules)
// =========================================================================
internal static partial class SheetMapper
{
    /// <summary>Next sequential Project Code for <paramref name="category"/> (IJOB- / MWO- / PVT- / OTH- / INT-).</summary>
    internal static string NextProjectCodeFor(ProjectCategory category, IEnumerable<string> knownCodes)
    {
        string prefix = category switch
        {
            ProjectCategory.Internal => InternalPrefix,
            ProjectCategory.iJob => CategoryPrefix(GeneralProjectCategory.iJob),
            ProjectCategory.MWO => CategoryPrefix(GeneralProjectCategory.MWO),
            ProjectCategory.PVT => CategoryPrefix(GeneralProjectCategory.PVT),
            _ => CategoryPrefix(GeneralProjectCategory.Other)
        };
        return NextCode(prefix, knownCodes);
    }

    /// <summary>Same category rule as the sheet-change auto-fill (iJob follows the company's default).</summary>
    internal static string DefaultSqlAccountProjectFor(ProjectCategory category, CompanyRecord? company) => category switch
    {
        ProjectCategory.MWO => "2016 - C6-MWO",
        ProjectCategory.PVT => "2016 - PRIV - SHORT",
        ProjectCategory.Other or ProjectCategory.Internal => "----",
        _ => company?.DefaultSqlAccountProject?.Trim() ?? string.Empty
    };
}

// =========================================================================
// MODELS
// =========================================================================
internal sealed class WorkbookImportContext
{
    public List<CompanyRecord> Companies { get; init; } = new();
    public List<StaffRecord> Staff { get; init; } = new();
    public HashSet<string> KnownProjectCodes { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    public HashSet<string> ExistingReferenceNos { get; init; } = new(StringComparer.OrdinalIgnoreCase);
}

internal sealed class ProjectPdfImportResult
{
    public ProjectRecord Record { get; init; } = new();
    public List<string> Warnings { get; init; } = new();
    public string DocumentType { get; init; } = string.Empty;
    public string FileName { get; init; } = string.Empty;
    public bool IsInternal => Record.Category == ProjectCategory.Internal;
    public string TargetSheetName => IsInternal ? SheetMapper.InternalSheet.DefaultSheetName : SheetMapper.GeneralSheet.DefaultSheetName;
}

/// <summary>One file of a bulk PDF import: either a parsed <see cref="Result"/> or an <see cref="ErrorMessage"/>.</summary>
internal sealed class ProjectPdfBatchItem
{
    public string FilePath { get; init; } = string.Empty;
    public string FileName { get; init; } = string.Empty;
    public ProjectPdfImportResult? Result { get; init; }
    public string? ErrorMessage { get; init; }
    public bool Succeeded => Result != null && string.IsNullOrEmpty(ErrorMessage);
}

/// <summary>
/// Project letter PDF import: (A) read workbook context on the STA macro thread, (B) call Gemini on a
/// background thread, (C) insert the confirmed record back on the STA macro thread.
/// </summary>
internal static class ProjectPdfImporter
{
    // =========================================================================
    // A. WORKBOOK CONTEXT (Excel STA thread)
    // =========================================================================
    internal static WorkbookImportContext ReadWorkbookContext()
    {
        dynamic app = ExcelDnaUtil.Application;
        object wb = app.ActiveWorkbook ?? throw new InvalidOperationException("No active workbook is open.");

        var ctx = new WorkbookImportContext();

        try { ctx.Companies.AddRange(SheetMapper.ExtractCompanies(wb)); }
        catch (Exception ex) { AppLogger.Warn($"[ProjectPdfImport] CompaniesTable read failed: {ex.Message}"); }

        foreach (var sheet in SheetMapper.ProjectSheets)
        {
            try
            {
                dynamic? ws = SheetMapperHelper.ResolveSheetSafely(wb, sheet.Aliases, sheet.DefaultSheetName);
                if (ws == null) continue;
                foreach (var p in TableMapper.ExtractFromTable<ProjectRecord>((object)ws, sheet.TableName))
                {
                    string code = (p.ProjectCode ?? string.Empty).Trim().ToUpperInvariant();
                    if (code.Length > 0) ctx.KnownProjectCodes.Add(code);
                    string reference = (p.ProjectDetails.ReferenceNo ?? string.Empty).Trim();
                    if (reference.Length > 0) ctx.ExistingReferenceNos.Add(reference);
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ProjectPdfImport] Reading '{sheet.TableName}' failed: {ex.Message}");
            }
        }

        foreach (string c in ServerSyncCommands.GetBaselineProjectCodes())
        {
            string n = (c ?? string.Empty).Trim().ToUpperInvariant();
            if (n.Length > 0) ctx.KnownProjectCodes.Add(n);
        }

        try { ctx.Staff.AddRange(StaffLookupHelper.LoadCachedStaff().Where(s => s.StaffID > 0)); }
        catch (Exception ex) { AppLogger.Warn($"[ProjectPdfImport] Staff directory unavailable: {ex.Message}"); }

        return ctx;
    }

    // =========================================================================
    // B. AI EXTRACTION (background thread; no COM access)
    // =========================================================================
    internal static async Task<ProjectPdfImportResult> ExtractFromPdfAsync(string pdfPath, WorkbookImportContext ctx, CancellationToken ct = default)
    {
        var (apiKey, model) = GetRequiredGeminiConfig();

        byte[] bytes = await File.ReadAllBytesAsync(pdfPath, ct).ConfigureAwait(false);
        string prompt = BuildPrompt(ctx);

        AppLogger.Info($"[ProjectPdfImport] Sending '{Path.GetFileName(pdfPath)}' ({bytes.Length:N0} bytes) to Gemini model '{model}'.");
        string json = await GeminiClient.ExtractJsonFromPdfAsync(apiKey, model, bytes, prompt, ct).ConfigureAwait(false);

        return BuildResult(json, ctx, Path.GetFileName(pdfPath));
    }

    private const int MaxConcurrentGeminiCalls = 3;

    /// <summary>
    /// Bulk extraction: Gemini calls run with bounded concurrency; parsing runs sequentially afterwards so each
    /// PDF reserves a unique Project Code and duplicate Reference Nos within the batch are flagged.
    /// A failure on one file becomes an item-level <see cref="ProjectPdfBatchItem.ErrorMessage"/>.
    /// </summary>
    internal static async Task<List<ProjectPdfBatchItem>> ExtractBatchFromPdfsAsync(
        IReadOnlyList<string> pdfPaths,
        WorkbookImportContext ctx,
        Action<int, int, string>? onProgress = null,
        CancellationToken ct = default)
    {
        var (apiKey, model) = GetRequiredGeminiConfig();
        string prompt = BuildPrompt(ctx);

        int total = pdfPaths.Count;
        var jsons = new string?[total];
        var errors = new string?[total];
        int completed = 0;

        void SafeProgress(int done, string fileName)
        {
            try { onProgress?.Invoke(done, total, fileName); }
            catch (Exception ex) { AppLogger.Warn($"[ProjectPdfImport] Progress callback failed: {ex.Message}"); }
        }

        using (var gate = new SemaphoreSlim(MaxConcurrentGeminiCalls))
        {
            var tasks = pdfPaths.Select(async (path, i) =>
            {
                string fileName = Path.GetFileName(path);
                await gate.WaitAsync(ct).ConfigureAwait(false);
                try
                {
                    SafeProgress(Volatile.Read(ref completed), fileName);
                    byte[] bytes = await File.ReadAllBytesAsync(path, ct).ConfigureAwait(false);
                    AppLogger.Info($"[ProjectPdfImport] [Batch {i + 1}/{total}] Sending '{fileName}' ({bytes.Length:N0} bytes) to Gemini model '{model}'.");
                    jsons[i] = await GeminiClient.ExtractJsonFromPdfAsync(apiKey, model, bytes, prompt, ct).ConfigureAwait(false);
                }
                catch (OperationCanceledException) when (ct.IsCancellationRequested)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                    errors[i] = root.Message;
                    AppLogger.Warn($"[ProjectPdfImport] [Batch {i + 1}/{total}] '{fileName}' failed: {root.Message}");
                }
                finally
                {
                    gate.Release();
                    SafeProgress(Interlocked.Increment(ref completed), fileName);
                }
            }).ToList();

            await Task.WhenAll(tasks).ConfigureAwait(false);
        }

        // Sequential parse: reserve codes / references in order so the batch is internally consistent.
        var batchReferenceNos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var items = new List<ProjectPdfBatchItem>(total);
        for (int i = 0; i < total; i++)
        {
            string path = pdfPaths[i];
            string fileName = Path.GetFileName(path);

            if (errors[i] != null || string.IsNullOrWhiteSpace(jsons[i]))
            {
                items.Add(new ProjectPdfBatchItem
                {
                    FilePath = path,
                    FileName = fileName,
                    ErrorMessage = errors[i] ?? "The AI returned an empty response."
                });
                continue;
            }

            try
            {
                var result = BuildResult(jsons[i]!, ctx, fileName, batchReferenceNos);

                string code = (result.Record.ProjectCode ?? string.Empty).Trim().ToUpperInvariant();
                if (code.Length > 0) ctx.KnownProjectCodes.Add(code);

                string reference = (result.Record.ProjectDetails.ReferenceNo ?? string.Empty).Trim();
                if (reference.Length > 0) batchReferenceNos.Add(reference);

                items.Add(new ProjectPdfBatchItem { FilePath = path, FileName = fileName, Result = result });
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ProjectPdfImport] [Batch {i + 1}/{total}] Parsing '{fileName}' failed: {ex.Message}");
                items.Add(new ProjectPdfBatchItem { FilePath = path, FileName = fileName, ErrorMessage = ex.Message });
            }
        }

        AppLogger.Info($"[ProjectPdfImport] Batch finished: {items.Count(x => x.Succeeded)}/{total} succeeded.");
        return items;
    }

    private static (string ApiKey, string Model) GetRequiredGeminiConfig()
    {
        var (apiKey, model) = AiSettingsRepository.GetGeminiConfig();
        if (string.IsNullOrWhiteSpace(apiKey))
            throw new InvalidOperationException(
                "The Gemini API key is not configured. Ask an administrator to set 'gemini_api_key' in the PostgreSQL " +
                "'app.settings' table (or set the GEMINI_API_KEY environment variable on this PC).");
        return (apiKey, model);
    }

    private static string BuildPrompt(WorkbookImportContext ctx)
    {
        static string Names<TEnum>() where TEnum : struct, Enum =>
            string.Join(", ", Enum.GetNames<TEnum>().Where(n => n != "None"));

        var sb = new StringBuilder();
        sb.AppendLine("You are a data-extraction assistant for SKSB, a Malaysian water-utility contractor.");
        sb.AppendLine("The attached PDF is a project letter / work order from a client. Layouts vary and are often inconsistent:");
        sb.AppendLine("it may be an iJob, an MWO (Minor Works Order), an LOA / PO (Letter of Award / Purchase Order), a private (PVT) job,");
        sb.AppendLine("an internal SKSB project, or something else. Extract ONE project and return ONLY a JSON object (no markdown).");
        sb.AppendLine();
        sb.AppendLine("Required JSON keys:");
        sb.AppendLine("- documentType: short label of the document kind, e.g. \"iJob\", \"MWO\", \"LOA\", \"PO\", \"PVT Quotation\", \"Internal Memo\".");
        sb.AppendLine($"- category: one of [{Names<ProjectCategory>()}]. LOA/PO from a utility/government client usually maps to iJob or MWO per its wording; private customers map to PVT; SKSB-internal work maps to Internal; otherwise Other.");
        sb.AppendLine("- projectName: concise descriptive title of the work (include location if it is part of the title).");
        sb.AppendLine("- referenceNo: the CLIENT's letter / WO / MWO / iJob / LOA / PO reference number as printed. Do NOT invent an SKSB project code; SKSB's internal ProjectCode is generated automatically by the app.");
        sb.AppendLine($"- projectTypes: array of one or more of [{Names<GeneralProjectType>()}] for non-Internal categories, or [{Names<InternalProjectType>()}] for Internal.");
        sb.AppendLine($"- priority: one of [{Names<ProjectPriority>()}] (use Standard unless the letter states urgency/emergency).");
        sb.AppendLine($"- status: one of [{Names<ProjectStatus>()}] (normally Active).");
        sb.AppendLine("- companyId: number, the ID of the matching client company from the COMPANY DIRECTORY below, or null if no confident match.");
        sb.AppendLine("- companyNameRaw: the client / issuer name exactly as printed on the letter.");
        sb.AppendLine("- staffId: number, the ID of the SKSB person-in-charge from the STAFF DIRECTORY below if named on the letter, or null.");
        sb.AppendLine("- picRaw: the SKSB person-in-charge name as printed, or empty string.");
        sb.AppendLine($"- district: one of [{Names<ProjectDistrict>()}] based on the site address (Petaling Jaya = PJ, Kuala Lumpur = KL), or null.");
        sb.AppendLine("- address: work-site address / location as printed.");
        sb.AppendLine("- startDate: work start / commencement / letter date as \"YYYY-MM-DD\", or null.");
        sb.AppendLine("- targetEndDate: completion / due date as \"YYYY-MM-DD\", or null (compute from start date + duration if a duration is stated).");
        sb.AppendLine("- estimatedCost: number (SKSB's estimated cost) or null. Do not include currency symbols.");
        sb.AppendLine("- promisedReturn: number, the contract / award / order value payable to SKSB, or null. Do not include currency symbols.");
        sb.AppendLine("- remarks: short notes useful to office staff (scope summary, special conditions), or empty string.");
        sb.AppendLine("- warnings: array of short strings describing anything missing, ambiguous, illegible or guessed.");
        sb.AppendLine();
        sb.AppendLine("Use null for unknown values. Never fabricate numbers or dates; add a warning instead.");
        sb.AppendLine("Enum values must match the listed names exactly (underscores included).");
        sb.AppendLine();

        sb.AppendLine("COMPANY DIRECTORY (ID: ShortName (LegalName)):");
        if (ctx.Companies.Count == 0) sb.AppendLine("(none)");
        foreach (var c in ctx.Companies.Where(c => c.CompanyID > 0))
            sb.AppendLine($"{c.CompanyID}: {c.ShortCompanyName} ({c.LegalCompanyName})");
        sb.AppendLine();

        sb.AppendLine("STAFF DIRECTORY (ID: ShortName (FullName)):");
        if (ctx.Staff.Count == 0) sb.AppendLine("(none)");
        foreach (var s in ctx.Staff)
            sb.AppendLine($"{s.StaffID}: {s.StaffDetails.StaffShortName} ({s.StaffDetails.StaffName})");

        return sb.ToString();
    }

    // -------------------------------------------------------------------------
    // B1. RESPONSE -> ProjectRecord
    // -------------------------------------------------------------------------
    private static ProjectPdfImportResult BuildResult(string json, WorkbookImportContext ctx, string fileName,
        HashSet<string>? batchReferenceNos = null)
    {
        JsonElement root;
        try
        {
            using var doc = JsonDocument.Parse(json, new JsonDocumentOptions { AllowTrailingCommas = true, CommentHandling = JsonCommentHandling.Skip });
            root = doc.RootElement.ValueKind == JsonValueKind.Array && doc.RootElement.GetArrayLength() > 0
                ? doc.RootElement[0].Clone()
                : doc.RootElement.Clone();
        }
        catch (JsonException ex)
        {
            AppLogger.Warn($"[ProjectPdfImport] Unparseable Gemini JSON: {ex.Message}");
            throw new InvalidOperationException("The AI response could not be read as project data. Please try again.");
        }
        if (root.ValueKind != JsonValueKind.Object)
            throw new InvalidOperationException("The AI response did not contain a project object.");

        var warnings = new List<string>();
        if (TryGet(root, "warnings", out var w) && w.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in w.EnumerateArray())
            {
                string s = AsString(item);
                if (s.Length > 0) warnings.Add(s);
            }
        }

        // ---- Category ----
        string rawCategory = Str(root, "category");
        var category = ParseEnum(rawCategory, ProjectCategory.Other);
        if (category == ProjectCategory.None) category = ProjectCategory.Other;
        if (rawCategory.Length > 0 && !TryParseEnum<ProjectCategory>(rawCategory, out _))
            warnings.Add($"Category '{rawCategory}' was not recognised; defaulted to 'Other'.");
        bool isInternal = category == ProjectCategory.Internal;

        var record = new ProjectRecord { Category = category };
        var d = record.ProjectDetails;

        d.ProjectName = Str(root, "projectName");
        d.ReferenceNo = Str(root, "referenceNo");
        d.Address = Str(root, "address");
        d.Remarks = Str(root, "remarks");
        if (d.ProjectName.Length == 0) warnings.Add("Project Name could not be determined; please fill it in.");
        if (d.ReferenceNo.Length == 0) warnings.Add("No client reference number was found on the letter.");

        // ---- Project types (restricted to the target sheet's dropdown list) ----
        var allowed = new HashSet<string>(
            isInternal ? Enum.GetNames<InternalProjectType>() : Enum.GetNames<GeneralProjectType>(),
            StringComparer.OrdinalIgnoreCase);
        if (TryGet(root, "projectTypes", out var types))
        {
            IEnumerable<JsonElement> items = types.ValueKind == JsonValueKind.Array ? types.EnumerateArray() : new[] { types };
            foreach (var t in items)
            {
                foreach (string part in AsString(t).Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                {
                    if (TryParseEnum<ProjectType>(part, out var pt) && pt != ProjectType.None && allowed.Contains(pt.ToString()))
                    {
                        if (!d.ProjectType.Contains(pt)) d.ProjectType.Add(pt);
                    }
                    else
                    {
                        warnings.Add($"Project type '{part}' is not valid for this sheet and was skipped.");
                    }
                }
            }
        }
        if (d.ProjectType.Count == 0) d.ProjectType.Add(ProjectType.Other);

        // ---- Priority / Status / District ----
        d.Priority = ParseEnum(Str(root, "priority"), ProjectPriority.Standard);
        if (d.Priority == ProjectPriority.None) d.Priority = ProjectPriority.Standard;
        d.Status = ParseEnum(Str(root, "status"), ProjectStatus.Active);
        if (d.Status == ProjectStatus.None) d.Status = ProjectStatus.Active;
        d.District = ParseEnum(Str(root, "district"), ProjectDistrict.None);

        // ---- Dates ----
        var start = Date(root, "startDate");
        if (start == null)
        {
            start = DateOnly.FromDateTime(DateTime.Today);
            warnings.Add("Start Date was not found; defaulted to today.");
        }
        d.StartDate = start.Value;

        var end = Date(root, "targetEndDate");
        if (end == null || end.Value <= d.StartDate)
        {
            if (end != null) warnings.Add("Target End Date was not after the Start Date; defaulted to Start Date + 365 days.");
            else warnings.Add("Target End Date was not found; defaulted to Start Date + 365 days.");
            end = d.StartDate.AddDays(365);
        }
        d.TargetEndDate = end.Value;

        // ---- Money ----
        d.EstimatedCost = Dec(root, "estimatedCost") ?? 0m;
        d.PromisedReturn = isInternal ? 0m : Dec(root, "promisedReturn") ?? 0m;

        // ---- Company ----
        CompanyRecord? company = null;
        if (!isInternal)
        {
            company = ResolveCompany(ctx.Companies, Long(root, "companyId"), Str(root, "companyNameRaw"));
            if (company != null)
            {
                d.CompanyID = company.CompanyID;
                d.CompanyName = company.ShortCompanyName;
            }
            else
            {
                string raw = Str(root, "companyNameRaw");
                warnings.Add(raw.Length > 0
                    ? $"Client '{raw}' did not match any company in 'Companies'. Please select the Company ID / Name after insert."
                    : "No client company was identified. Please select the Company ID / Name after insert.");
            }
        }

        d.SqlAccountProjectCode = SheetMapper.DefaultSqlAccountProjectFor(category, company);
        if (category == ProjectCategory.iJob && d.SqlAccountProjectCode.Length == 0 && company != null)
            warnings.Add($"Company '{company.ShortCompanyName}' has no default iJob SQL Account Project; please select one.");

        // ---- PIC ----
        var staff = ResolveStaff(ctx.Staff, Long(root, "staffId"), Str(root, "picRaw"));
        if (staff != null)
        {
            d.StaffID = staff.StaffID;
            d.PIC = staff.StaffDetails.StaffShortName;
        }
        else
        {
            d.StaffID = null;
            string picRaw = Str(root, "picRaw");
            if (picRaw.Length > 0) warnings.Add($"PIC '{picRaw}' did not match any staff member; please select the PIC after insert.");
        }

        // ---- Duplicate reference ----
        if (d.ReferenceNo.Length > 0 && ctx.ExistingReferenceNos.Contains(d.ReferenceNo.Trim()))
            warnings.Insert(0, $"Reference No '{d.ReferenceNo}' already exists in this workbook. This may be a duplicate project.");
        else if (d.ReferenceNo.Length > 0 && batchReferenceNos != null && batchReferenceNos.Contains(d.ReferenceNo.Trim()))
            warnings.Insert(0, $"Reference No '{d.ReferenceNo}' also appears in another PDF in this batch. This may be a duplicate project.");

        // ---- Project Code (last, so it reflects the final category) ----
        record.ProjectCode = SheetMapper.NextProjectCodeFor(category, ctx.KnownProjectCodes);

        return new ProjectPdfImportResult
        {
            Record = record,
            Warnings = warnings.Distinct(StringComparer.OrdinalIgnoreCase).ToList(),
            DocumentType = Str(root, "documentType"),
            FileName = fileName
        };
    }

    // -------------------------------------------------------------------------
    // B2. DIRECTORY MATCHING
    // -------------------------------------------------------------------------
    private static CompanyRecord? ResolveCompany(List<CompanyRecord> companies, long? id, string rawName)
    {
        if (companies.Count == 0) return null;

        if (id is > 0)
        {
            var byId = companies.FirstOrDefault(c => c.CompanyID == id.Value);
            if (byId != null) return byId;
        }

        string needle = NormalizeCompany(rawName);
        if (needle.Length == 0) return null;

        // Exact (normalized) match on short or legal name.
        var exact = companies.FirstOrDefault(c =>
            NormalizeCompany(c.ShortCompanyName) == needle || NormalizeCompany(c.LegalCompanyName) == needle);
        if (exact != null) return exact;

        // Substring either direction; prefer the longest matching name (most specific).
        CompanyRecord? best = null;
        int bestLen = 0;
        foreach (var c in companies)
        {
            foreach (string candidate in new[] { NormalizeCompany(c.ShortCompanyName), NormalizeCompany(c.LegalCompanyName) })
            {
                if (candidate.Length < 3) continue;
                if ((needle.Contains(candidate, StringComparison.Ordinal) || candidate.Contains(needle, StringComparison.Ordinal))
                    && candidate.Length > bestLen)
                {
                    best = c;
                    bestLen = candidate.Length;
                }
            }
        }
        return best;
    }

    private static string NormalizeCompany(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return string.Empty;
        var sb = new StringBuilder(name.Length);
        foreach (char ch in name.ToUpperInvariant())
            sb.Append(char.IsLetterOrDigit(ch) ? ch : ' ');
        string s = " " + string.Join(' ', sb.ToString().Split(' ', StringSplitOptions.RemoveEmptyEntries)) + " ";
        foreach (string suffix in new[] { " SDN BHD ", " SDN ", " BHD ", " BERHAD ", " PLC ", " LTD " })
            s = s.Replace(suffix, " ", StringComparison.Ordinal);
        return s.Trim();
    }

    private static StaffRecord? ResolveStaff(List<StaffRecord> staff, long? id, string rawName)
    {
        if (staff.Count == 0) return null;
        if (id is > 0)
        {
            var byId = staff.FirstOrDefault(s => s.StaffID == id.Value);
            if (byId != null) return byId;
        }

        string needle = StaffLookupHelper.NormalizeName(rawName);
        if (needle.Length == 0) return null;
        return staff.FirstOrDefault(s =>
                   string.Equals(StaffLookupHelper.NormalizeName(s.StaffDetails.StaffShortName), needle, StringComparison.OrdinalIgnoreCase)
                || string.Equals(StaffLookupHelper.NormalizeName(s.StaffDetails.StaffName), needle, StringComparison.OrdinalIgnoreCase));
    }

    // -------------------------------------------------------------------------
    // B3. TOLERANT JSON READERS
    // -------------------------------------------------------------------------
    private static bool TryGet(JsonElement obj, string name, out JsonElement value)
    {
        foreach (var p in obj.EnumerateObject())
        {
            if (string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                value = p.Value;
                return value.ValueKind is not (JsonValueKind.Null or JsonValueKind.Undefined);
            }
        }
        value = default;
        return false;
    }

    private static string AsString(JsonElement e) => e.ValueKind switch
    {
        JsonValueKind.String => (e.GetString() ?? string.Empty).Trim(),
        JsonValueKind.Number => e.GetRawText(),
        JsonValueKind.True => "true",
        JsonValueKind.False => "false",
        _ => string.Empty
    };

    private static string Str(JsonElement obj, string name)
    {
        string s = TryGet(obj, name, out var e) ? AsString(e) : string.Empty;
        return s.Equals("null", StringComparison.OrdinalIgnoreCase) ? string.Empty : s;
    }

    private static decimal? Dec(JsonElement obj, string name)
    {
        if (!TryGet(obj, name, out var e)) return null;
        if (e.ValueKind == JsonValueKind.Number && e.TryGetDecimal(out decimal n)) return n;

        var sb = new StringBuilder();
        foreach (char ch in AsString(e))
            if (char.IsDigit(ch) || ch == '.' || ch == '-') sb.Append(ch);
        return decimal.TryParse(sb.ToString(), NumberStyles.Number, CultureInfo.InvariantCulture, out decimal v) ? v : null;
    }

    private static long? Long(JsonElement obj, string name)
    {
        var d = Dec(obj, name);
        return d is > 0 ? (long)d.Value : null;
    }

    private static DateOnly? Date(JsonElement obj, string name)
    {
        string s = Str(obj, name);
        if (s.Length == 0) return null;
        string[] formats = { "yyyy-MM-dd", "yyyy/MM/dd", "dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d MMM yyyy", "d MMMM yyyy" };
        if (DateOnly.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out var exact)) return exact;
        if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out var dt)) return DateOnly.FromDateTime(dt);
        return null;
    }

    private static bool TryParseEnum<TEnum>(string raw, out TEnum value) where TEnum : struct, Enum
    {
        value = default;
        if (string.IsNullOrWhiteSpace(raw)) return false;
        string normalized = raw.Trim().Replace(' ', '_').Replace('-', '_');
        return Enum.TryParse(normalized, ignoreCase: true, out value) && Enum.IsDefined(value);
    }

    private static TEnum ParseEnum<TEnum>(string raw, TEnum fallback) where TEnum : struct, Enum
        => TryParseEnum<TEnum>(raw, out var v) ? v : fallback;

    // =========================================================================
    // C. INSERT (Excel STA macro thread)
    // =========================================================================
    /// <summary>Appends <paramref name="record"/> to its project table, heals it, and shows the sheet.</summary>
    internal static string InsertExtractedProject(ProjectRecord record)
    {
        InsertExtractedProjects(new[] { record });
        return record.Category == ProjectCategory.Internal
            ? SheetMapper.InternalSheet.DefaultSheetName
            : SheetMapper.GeneralSheet.DefaultSheetName;
    }

    /// <summary>
    /// Appends <paramref name="records"/> to General / Internal Projects (one bulk write per table), heals both
    /// tables, and shows the General sheet (or Internal if nothing went to General).
    /// </summary>
    internal static (int GeneralInserted, int InternalInserted) InsertExtractedProjects(IReadOnlyList<ProjectRecord> records)
    {
        if (records.Count == 0) return (0, 0);

        dynamic app = ExcelDnaUtil.Application;
        object wb = app.ActiveWorkbook ?? throw new InvalidOperationException("No active workbook is open.");

        int generalInserted = 0, internalInserted = 0;
        dynamic? generalWs = null, internalWs = null;

        using (SheetOperations.Freeze())
        {
            foreach (var sheet in new[] { SheetMapper.GeneralSheet, SheetMapper.InternalSheet })
            {
                var newRows = records.Where(r => (r.Category == ProjectCategory.Internal) == sheet.IsInternal).ToList();
                if (newRows.Count == 0) continue;

                dynamic? target = SheetMapperHelper.ResolveSheetSafely(wb, sheet.Aliases, sheet.DefaultSheetName);
                if (target == null)
                    throw new InvalidOperationException($"Worksheet '{sheet.DefaultSheetName}' was not found in this workbook.");

                var rows = TableMapper.ExtractFromTable<ProjectRecord>((object)target, sheet.TableName);
                foreach (var r in rows) RuleCalculator.ApplyRecordCalculations(r);

                foreach (var record in newRows)
                {
                    if (sheet.IsInternal) record.ProjectDetails.SqlAccountProjectCode = "----";
                    RuleCalculator.ApplyRecordCalculations(record);
                    rows.Add(record);
                }

                ProjectFilesCoordinator.ApplyFileLabels(rows);
                TableMapper.PopulateTableSafe<ProjectRecord>((object)target, sheet.TableName, rows);

                try
                {
                    dynamic table = target.ListObjects[sheet.TableName];
                    RuleEvaluator.EvaluateAndHealTable(target, table);
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"[ProjectPdfImport] Heal after insert on '{sheet.TableName}' failed: {ex.Message}");
                }

                if (sheet.IsInternal) { internalInserted = newRows.Count; internalWs = target; }
                else { generalInserted = newRows.Count; generalWs = target; }

                AppLogger.Info($"[ProjectPdfImport] Inserted {newRows.Count} project(s) into '{sheet.TableName}': " +
                               string.Join(", ", newRows.Select(r => r.ProjectCode)));
            }
        }

        // Show the user the inserted rows (outside the frozen scope so the repaint is visible).
        dynamic? toShow = generalInserted > 0 ? generalWs : internalWs;
        if (toShow != null)
        {
            try { toShow.Activate(); }
            catch (Exception ex) { AppLogger.Warn($"[ProjectPdfImport] Could not activate the target sheet: {ex.Message}"); }
        }

        return (generalInserted, internalInserted);
    }
}
