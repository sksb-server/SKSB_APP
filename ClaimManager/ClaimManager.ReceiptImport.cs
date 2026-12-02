namespace SKSB_App.ClaimManager;

using System.Globalization;
using System.Text;
using System.Text.Json;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// MODELS
// =========================================================================
internal sealed class ClaimReceiptImportContext
{
    public List<ClaimTypeRecord> ClaimTypes { get; init; } = new();
    public List<VehicleGlAccountRecord> VehicleGlAccounts { get; init; } = new();
    public List<string> ProjectIds { get; init; } = new();
    public List<string> VehiclePlates { get; init; } = new();
    public List<(long Id, string Name)> Staffs { get; init; } = new();
    public HashSet<string> ExistingReceiptNos { get; init; } = new(StringComparer.OrdinalIgnoreCase);
}

internal sealed class ClaimReceiptImportResult
{
    public ClaimRecord Record { get; init; } = new();
    public List<string> Warnings { get; init; } = new();
    public string FileName { get; init; } = string.Empty;
    public string FilePath { get; init; } = string.Empty;
}

/// <summary>One file of a receipt batch: either a parsed <see cref="Result"/> or an <see cref="ErrorMessage"/>.</summary>
internal sealed class ClaimReceiptBatchItem
{
    public string FilePath { get; init; } = string.Empty;
    public string FileName { get; init; } = string.Empty;
    public ClaimReceiptImportResult? Result { get; init; }
    public string? ErrorMessage { get; init; }
    public bool Succeeded => Result != null && string.IsNullOrEmpty(ErrorMessage);
}

/// <summary>
/// AI receipt import: (A) read workbook / lookup context on the STA macro thread, (B) call Gemini on a background
/// thread, (C) review each receipt in <see cref="ClaimReceiptImportDialog"/> and insert confirmed claims as Draft
/// rows with the receipt queued for upload on 'Save to System'.
/// </summary>
internal static class ClaimReceiptImporter
{
    private const string Title = "Import Claim Receipt";
    private const int MaxConcurrentGeminiCalls = 3;

    internal const string FileFilter =
        "Receipts (PDF / Images)|*.pdf;*.jpg;*.jpeg;*.png;*.webp|PDF Files (*.pdf)|*.pdf|Image Files|*.jpg;*.jpeg;*.png;*.webp";

    // =========================================================================
    // 0. INTERACTIVE ENTRY (Excel macro thread)
    // =========================================================================
    internal static void RunInteractive()
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            object? wb = xlApp.ActiveWorkbook;
            if (wb == null || !SheetOperations.IsModuleWorkbook(wb, Events.ClaimSyncDescriptor))
            {
                MessageBox.Show("Open the Claim Manager workbook first.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SheetOperations.UnfreezeForModal();
            string[] files;
            using (var dlg = new OpenFileDialog
            {
                Title = "Select Receipt(s) — PDF / JPG / PNG / WEBP",
                Filter = FileFilter,
                Multiselect = true,
                CheckFileExists = true,
                RestoreDirectory = true
            })
            {
                if (dlg.ShowDialog() != DialogResult.OK) return;
                files = dlg.FileNames;
            }
            if (files.Length == 0) return;

            List<ClaimReceiptBatchItem> items;
            ClaimReceiptImportContext ctx;
            using (LoadingOverlay.BeginScope("Claim Manager — Import Receipt",
                       files.Length == 1 ? $"Reading '{Path.GetFileName(files[0])}' with AI…" : $"Reading {files.Length} receipts with AI…",
                       operationKey: "Claim Manager — Importing Claim Receipts"))
            {
                ctx = ReadWorkbookContext();
                items = Task.Run(() => ExtractBatchAsync(files, ctx,
                        (done, total, name) => LoadingOverlay.Report($"Reading receipts with AI… ({done}/{total} done)", name)))
                    .GetAwaiter().GetResult();
            }

            // Overlay scope ended (Excel state restored) before showing modals.
            var accepted = new List<ClaimReceiptImportResult>();
            var skipped = new List<string>();
            var ok = items.Where(i => i.Succeeded).ToList();
            bool cancelledAll = false;

            for (int i = 0; i < ok.Count; i++)
            {
                if (cancelledAll) { skipped.Add(ok[i].FileName); continue; }
                SheetOperations.UnfreezeForModal();
                using var dialog = new ClaimReceiptImportDialog(ok[i].Result!, ctx, i + 1, ok.Count);
                var choice = dialog.ShowDialog();
                if (choice == DialogResult.OK) accepted.Add(ok[i].Result!);
                else
                {
                    skipped.Add(ok[i].FileName);
                    if (choice == DialogResult.Abort) cancelledAll = true;
                }
            }

            // Queue before insert so each row is labelled 'Pending Upload'; files upload on 'Save to System'.
            foreach (var r in accepted)
            {
                r.Record.Status = ClaimStatus.Draft;
                r.Record.SubmittedVia = ClaimSources.ReceiptImport;
                r.Record.ReceiptFileDisplay = ClaimFilesCoordinator.PendingLabel;
                ClaimFilesCoordinator.QueueForNewClaim(r.Record, r.FilePath, ClaimFilesCoordinator.SourceImport);
            }
            int inserted = accepted.Count > 0 ? SheetMapper.InsertImportedClaims(accepted.Select(a => a.Record).ToList()) : 0;

            ShowSummary(items, inserted, skipped);
        }
        catch (Exception ex)
        {
            var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
            AppLogger.Error("[ClaimReceiptImport] Import failed", root);
            SheetOperations.UnfreezeForModal();
            MessageBox.Show($"The receipt could not be imported.\n\n{root.Message}", Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static void ShowSummary(List<ClaimReceiptBatchItem> items, int inserted, List<string> skipped)
    {
        var failed = items.Where(i => !i.Succeeded).ToList();
        if (inserted == 0 && failed.Count == 0) return; // user skipped everything

        var sb = new StringBuilder();
        if (inserted > 0)
        {
            sb.AppendLine($"{inserted} claim{(inserted == 1 ? string.Empty : "s")} added to '{SheetMapper.MasterSheetName}' as Draft.");
            sb.AppendLine();
            sb.AppendLine("Review or edit any cell if needed, then click 'Save to System' to commit.");
            sb.AppendLine("The receipt files will be uploaded automatically when you click 'Save to System'.");
        }
        if (skipped.Count > 0)
        {
            sb.AppendLine();
            sb.AppendLine($"{skipped.Count} receipt(s) skipped: {string.Join(", ", skipped)}");
        }
        if (failed.Count > 0)
        {
            sb.AppendLine();
            sb.AppendLine($"{failed.Count} receipt(s) could not be read:");
            foreach (var f in failed) sb.AppendLine($"• {f.FileName}: {f.ErrorMessage}");
        }

        SheetOperations.UnfreezeForModal();
        MessageBox.Show(sb.ToString().TrimEnd(), inserted > 0 ? "Claims Imported" : Title, MessageBoxButtons.OK,
            failed.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
    }

    // =========================================================================
    // A. WORKBOOK CONTEXT (Excel STA thread)
    // =========================================================================
    internal static ClaimReceiptImportContext ReadWorkbookContext()
    {
        ServerSyncCommands.EnsureLookupCaches();
        var ctx = new ClaimReceiptImportContext
        {
            ClaimTypes = ServerSyncCommands.CurrentClaimTypes.ToList(),
            VehicleGlAccounts = ServerSyncCommands.CurrentVehicleGlAccounts.ToList(),
            ProjectIds = ServerSyncCommands.ProjectSqlMap.Keys.OrderBy(k => k, StringComparer.OrdinalIgnoreCase).ToList(),
            Staffs = ServerSyncCommands.StaffNameMap.Where(kv => kv.Key > 0 && kv.Value.Length > 0)
                .OrderBy(kv => kv.Key).Select(kv => (kv.Key, kv.Value)).ToList()
        };

        try
        {
            ctx.VehiclePlates.AddRange(ServerSyncHelper.LoadVehiclePlateDirectory("ClaimManager")
                .Select(v => RowDelta.NormUpperKey(v.Plate)).Where(p => p.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(p => p, StringComparer.OrdinalIgnoreCase));
        }
        catch (Exception ex) { AppLogger.Warn($"[ClaimReceiptImport] Vehicle directory unavailable: {ex.Message}"); }

        try { ctx.ExistingReceiptNos.UnionWith(SheetMapper.ReadExistingReceiptNos()); }
        catch (Exception ex) { AppLogger.Warn($"[ClaimReceiptImport] ClaimsTable read failed: {ex.Message}"); }

        return ctx;
    }

    // =========================================================================
    // B. AI EXTRACTION (background thread; no COM access)
    // =========================================================================
    internal static async Task<List<ClaimReceiptBatchItem>> ExtractBatchAsync(
        IReadOnlyList<string> paths, ClaimReceiptImportContext ctx, Action<int, int, string>? onProgress = null, CancellationToken ct = default)
    {
        var (apiKey, model) = GetRequiredGeminiConfig();
        string prompt = BuildPrompt(ctx);

        int total = paths.Count;
        var jsons = new string?[total];
        var errors = new string?[total];
        int completed = 0;

        void SafeProgress(int done, string fileName)
        {
            try { onProgress?.Invoke(done, total, fileName); }
            catch (Exception ex) { AppLogger.Warn($"[ClaimReceiptImport] Progress callback failed: {ex.Message}"); }
        }

        using (var gate = new SemaphoreSlim(MaxConcurrentGeminiCalls))
        {
            var tasks = paths.Select(async (path, i) =>
            {
                string fileName = Path.GetFileName(path);
                await gate.WaitAsync(ct).ConfigureAwait(false);
                try
                {
                    SafeProgress(Volatile.Read(ref completed), fileName);
                    string mime = GeminiClient.GetDocumentMimeType(path)
                        ?? throw new InvalidOperationException("Unsupported file type. Use a PDF, JPG, PNG or WEBP file.");
                    byte[] bytes = await File.ReadAllBytesAsync(path, ct).ConfigureAwait(false);
                    AppLogger.Info($"[ClaimReceiptImport] [{i + 1}/{total}] Sending '{fileName}' ({bytes.Length:N0} bytes, {mime}) to Gemini model '{model}'.");
                    jsons[i] = await GeminiClient.ExtractJsonFromDocumentAsync(apiKey, model, bytes, mime, prompt, ct).ConfigureAwait(false);
                }
                catch (OperationCanceledException) when (ct.IsCancellationRequested)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                    errors[i] = root.Message;
                    AppLogger.Warn($"[ClaimReceiptImport] [{i + 1}/{total}] '{fileName}' failed: {root.Message}");
                }
                finally
                {
                    gate.Release();
                    SafeProgress(Interlocked.Increment(ref completed), fileName);
                }
            }).ToList();

            await Task.WhenAll(tasks).ConfigureAwait(false);
        }

        // Sequential parse so duplicate receipt numbers within the batch are flagged.
        var batchReceiptNos = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var items = new List<ClaimReceiptBatchItem>(total);
        for (int i = 0; i < total; i++)
        {
            string path = paths[i];
            string fileName = Path.GetFileName(path);
            if (errors[i] != null || string.IsNullOrWhiteSpace(jsons[i]))
            {
                items.Add(new ClaimReceiptBatchItem { FilePath = path, FileName = fileName, ErrorMessage = errors[i] ?? "The AI returned an empty response." });
                continue;
            }
            try
            {
                var result = BuildResult(jsons[i]!, ctx, path, batchReceiptNos);
                string no = result.Record.ReceiptNo.Trim();
                if (no.Length > 0) batchReceiptNos.Add(no);
                items.Add(new ClaimReceiptBatchItem { FilePath = path, FileName = fileName, Result = result });
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ClaimReceiptImport] Parsing '{fileName}' failed: {ex.Message}");
                items.Add(new ClaimReceiptBatchItem { FilePath = path, FileName = fileName, ErrorMessage = ex.Message });
            }
        }

        AppLogger.Info($"[ClaimReceiptImport] Batch finished: {items.Count(x => x.Succeeded)}/{total} succeeded.");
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

    private static string BuildPrompt(ClaimReceiptImportContext ctx)
    {
        var sb = new StringBuilder();
        sb.AppendLine("You are a data-extraction assistant for SKSB, a Malaysian water-utility contractor.");
        sb.AppendLine("The attached file (PDF or photo) is ONE staff expense receipt / tax invoice / bill to be claimed.");
        sb.AppendLine("Photos may be skewed, faded or partially cropped. Return ONLY a JSON object (no markdown) with these keys:");
        sb.AppendLine("- receipt_date: the receipt / invoice date as \"YYYY-MM-DD\", or null. Malaysian receipts print dates as DD/MM/YYYY.");
        sb.AppendLine("- vendor_name: merchant / supplier name as printed (without the company registration number).");
        sb.AppendLine("- receipt_no: receipt / invoice / bill number as printed, or empty string.");
        sb.AppendLine("- description: a short (max ~80 chars) summary of what was purchased, e.g. \"Diesel 45.2L\", \"Toll RFID reload\", \"PVC pipe fittings x12\".");
        sb.AppendLine("- amount_ex_tax: number, the amount BEFORE SST/tax, or null if not printed.");
        sb.AppendLine("- tax_code: \"PSV 8%\" when 8% SST is charged on the receipt, otherwise one of the TAX CODES below, or \"\" when no tax is charged.");
        sb.AppendLine("- tax_amount: number, the SST / service tax amount printed, or 0 when none, or null if unclear.");
        sb.AppendLine("- total_amount: number, the grand total actually paid (after rounding adjustment), or null.");
        sb.AppendLine("- suggested_claim_type_gl_code: the GL Code from the CLAIM TYPES list below that best fits the expense, or null.");
        sb.AppendLine("  Fuel / toll / parking / vehicle repair / tyres / service for a company vehicle usually maps to a Vehicle-Linked type.");
        sb.AppendLine("- vehicle_plate: Malaysian vehicle registration number if printed (e.g. on fuel or workshop receipts), preferring one from the VEHICLE PLATES list; else empty string.");
        sb.AppendLine("- notes: short notes useful to the accounts clerk, or empty string.");
        sb.AppendLine("- warnings: array of short strings describing anything missing, illegible, ambiguous or guessed.");
        sb.AppendLine();
        sb.AppendLine("Amounts are in MYR: return plain numbers without currency symbols or thousands separators.");
        sb.AppendLine("Never fabricate numbers or dates; use null and add a warning instead.");
        sb.AppendLine();
        sb.AppendLine($"TAX CODES: {string.Join(", ", ClaimTaxCodes.All.Where(t => t.Length > 0).Select(t => $"\"{t}\""))}");
        sb.AppendLine();
        sb.AppendLine("CLAIM TYPES (GL Code - Description [Vehicle-Linked]):");
        if (ctx.ClaimTypes.Count == 0) sb.AppendLine("(none)");
        foreach (var t in ctx.ClaimTypes)
            sb.AppendLine($"{t.GlCode} - {t.Description}{(t.RequiresVehiclePlate || ServerSyncCommands.RequiresVehiclePlate(t.GlCode) ? " [Vehicle-Linked]" : string.Empty)}");
        sb.AppendLine();
        sb.AppendLine("VEHICLE PLATES:");
        sb.AppendLine(ctx.VehiclePlates.Count == 0 ? "(none)" : string.Join(", ", ctx.VehiclePlates));
        return sb.ToString();
    }

    // -------------------------------------------------------------------------
    // B1. RESPONSE -> ClaimRecord
    // -------------------------------------------------------------------------
    private static ClaimReceiptImportResult BuildResult(string json, ClaimReceiptImportContext ctx, string path, HashSet<string> batchReceiptNos)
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
            AppLogger.Warn($"[ClaimReceiptImport] Unparseable Gemini JSON: {ex.Message}");
            throw new InvalidOperationException("The AI response could not be read as receipt data. Please try again.");
        }
        if (root.ValueKind != JsonValueKind.Object)
            throw new InvalidOperationException("The AI response did not contain a receipt object.");

        var warnings = new List<string>();
        if (TryGet(root, "warnings", out var w) && w.ValueKind == JsonValueKind.Array)
            foreach (var item in w.EnumerateArray())
            {
                string s = AsString(item);
                if (s.Length > 0) warnings.Add(s);
            }

        var c = new ClaimRecord
        {
            Status = ClaimStatus.Draft,
            SubmittedVia = ClaimSources.ReceiptImport,
            VendorName = Str(root, "vendor_name"),
            ReceiptNo = Str(root, "receipt_no"),
            Remarks = Str(root, "notes")
        };

        // ---- Date ----
        var date = Date(root, "receipt_date");
        if (date == null) { date = DateOnly.FromDateTime(DateTime.Today); warnings.Add("Receipt Date was not found; defaulted to today."); }
        else if (date.Value > DateOnly.FromDateTime(DateTime.Today)) warnings.Add($"Receipt Date {date.Value:yyyy-MM-dd} is in the future; please check.");
        c.ReceiptDate = date.Value;

        // ---- Description ----
        c.Description = Str(root, "description");
        if (c.Description.Length == 0)
        {
            c.Description = c.VendorName.Length > 0 ? $"{c.VendorName} receipt" : string.Empty;
            warnings.Add("Description could not be determined; please fill it in.");
        }

        // ---- Amounts / tax ----
        ResolveAmounts(c, NormalizeTaxCode(Str(root, "tax_code"), warnings),
            Dec(root, "amount_ex_tax"), Dec(root, "tax_amount"), Dec(root, "total_amount"), warnings);

        // ---- Claim type (exact ClaimTypesTable DisplayLabel) ----
        string suggested = ClaimTypeRecord.ExtractGlCode(Str(root, "suggested_claim_type_gl_code"));
        var type = ctx.ClaimTypes.FirstOrDefault(t => string.Equals(t.GlCode, suggested, StringComparison.OrdinalIgnoreCase));
        if (type != null) c.ClaimType = type.DisplayLabel;
        else warnings.Add(suggested.Length > 0
            ? $"Suggested Claim Type '{suggested}' is not an active SQL Accounting claim account; please select one."
            : "No Claim Type could be suggested; please select one.");

        // ---- Vehicle plate + resolved GL ----
        string rawPlate = Str(root, "vehicle_plate");
        if (rawPlate.Length > 0)
        {
            string key = VehicleGlAccountRecord.NormalizePlateKey(rawPlate);
            string? known = ctx.VehiclePlates.FirstOrDefault(p => VehicleGlAccountRecord.NormalizePlateKey(p) == key);
            c.VehiclePlate = known ?? RowDelta.NormUpperKey(rawPlate);
            if (known == null) warnings.Add($"Vehicle '{rawPlate}' is not in the vehicle list; please check the plate.");
        }
        RefreshResolvedGl(c, ctx, warnings);

        // ---- Duplicate receipt no ----
        string no = c.ReceiptNo.Trim();
        if (no.Length > 0 && ctx.ExistingReceiptNos.Contains(no))
            warnings.Insert(0, $"Receipt No '{no}' already exists in ClaimsTable. This may be a duplicate claim.");
        else if (no.Length > 0 && batchReceiptNos.Contains(no))
            warnings.Insert(0, $"Receipt No '{no}' also appears in another file of this batch. This may be a duplicate claim.");

        warnings.Add("Select the Project ID and Main Staff for this claim.");

        return new ClaimReceiptImportResult
        {
            Record = c,
            Warnings = warnings.Distinct(StringComparer.OrdinalIgnoreCase).ToList(),
            FileName = Path.GetFileName(path),
            FilePath = path
        };
    }

    /// <summary>Resolved GL (per-vehicle sub-account when the plate matches) + vehicle-linked warnings.</summary>
    internal static void RefreshResolvedGl(ClaimRecord c, ClaimReceiptImportContext ctx, List<string>? warnings)
    {
        string code = ClaimTypeRecord.ExtractGlCode(c.ClaimType);
        if (code.Length == 0) { c.ResolvedGlCode = string.Empty; return; }
        var (resolved, fallback) = ServerDispatcher.ResolveVehicleGlCode(code, c.VehiclePlate, ctx.VehicleGlAccounts);
        c.ResolvedGlCode = resolved;
        if (warnings == null || !ServerSyncCommands.RequiresVehiclePlate(code)) return;
        if (string.IsNullOrWhiteSpace(c.VehiclePlate))
            warnings.Add($"Claim Type '{code}' is vehicle-linked: please select the Vehicle Plate.");
        else if (fallback)
            warnings.Add($"Vehicle '{c.VehiclePlate}' has no sub-account under '{code}'; the claim will post to '{resolved}'.");
    }

    private static string NormalizeTaxCode(string raw, List<string> warnings)
    {
        string s = raw.Trim();
        if (s.Length == 0 || s.Equals("none", StringComparison.OrdinalIgnoreCase)) return string.Empty;
        string? exact = ClaimTaxCodes.All.FirstOrDefault(t => t.Length > 0 && t.Equals(s, StringComparison.OrdinalIgnoreCase));
        if (exact != null) return exact;
        if (s.Contains('8')) return SheetMapper.Sst8TaxCode; // "SST 8%", "8%", "ST8" ...
        warnings.Add($"Tax code '{s}' is not a SQL Accounting tax code; please select one.");
        return string.Empty;
    }

    /// <summary>
    /// Fills Amount (Ex-Tax) / Tax Code / Tax Amount from whatever the receipt printed. A receipt showing only the
    /// grand total with 8% SST is split as total / 1.08; mismatched totals are warned, never silently changed.
    /// </summary>
    private static void ResolveAmounts(ClaimRecord c, string taxCode, decimal? ex, decimal? tax, decimal? total, List<string> warnings)
    {
        static decimal R(decimal v) => Math.Round(v, 2, MidpointRounding.AwayFromZero);
        bool isSst8 = taxCode == SheetMapper.Sst8TaxCode;

        // Tax charged but no code: infer 8% when it fits.
        if (taxCode.Length == 0 && tax is > 0)
        {
            decimal baseAmt = ex ?? (total.HasValue ? total.Value - tax.Value : 0m);
            if (baseAmt > 0 && Math.Abs(R(baseAmt * SheetMapper.Sst8Rate) - tax.Value) <= 0.05m) { taxCode = SheetMapper.Sst8TaxCode; isSst8 = true; }
            else warnings.Add($"Tax of {tax.Value:N2} was found but no tax code; please select the Tax Code.");
        }

        if (ex.HasValue && tax.HasValue) { }
        else if (ex.HasValue) tax = isSst8 ? R(ex.Value * SheetMapper.Sst8Rate) : 0m;
        else if (total.HasValue && tax.HasValue) ex = total.Value - tax.Value;
        else if (total.HasValue && isSst8)
        {
            ex = R(total.Value / (1m + SheetMapper.Sst8Rate));
            tax = total.Value - ex.Value;
            warnings.Add("Only the grand total was printed; Amount (Ex-Tax) and Tax Amount were split at 8% SST.");
        }
        else if (total.HasValue) { ex = total.Value; tax = 0m; }
        else
        {
            ex = 0m; tax = 0m;
            warnings.Add("No amount could be read from the receipt; please fill in Amount (Ex-Tax).");
        }

        c.TaxCode = taxCode;
        c.Amount = R(ex ?? 0m);
        c.TaxAmount = taxCode.Length == 0 && (tax ?? 0m) == 0m ? 0m : R(tax ?? 0m);
        c.TotalAmount = c.Amount + c.TaxAmount;

        if (total.HasValue && Math.Abs(c.TotalAmount - total.Value) > 0.05m)
            warnings.Add($"Amount + Tax ({c.TotalAmount:N2}) differs from the printed total ({total.Value:N2}); please check (rounding / discounts).");
    }

    // -------------------------------------------------------------------------
    // B2. TOLERANT JSON READERS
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

    private static DateOnly? Date(JsonElement obj, string name)
    {
        string s = Str(obj, name);
        if (s.Length == 0) return null;
        string[] formats = { "yyyy-MM-dd", "yyyy/MM/dd", "dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d MMM yyyy", "d MMMM yyyy", "dd/MM/yy" };
        if (DateOnly.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out var exact)) return exact;
        if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out var dt)) return DateOnly.FromDateTime(dt);
        return null;
    }
}
