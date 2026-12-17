namespace SKSB_App.ScheduleManager;

using System.Text.Json;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>One slot read from a hand-written / printed schedule sheet.</summary>
internal sealed class ParsedScheduleSlot
{
    public Shifts Shift { get; set; } = Shifts.Morning;
    public string ProjectID { get; set; } = string.Empty;
    public List<string> Workers { get; set; } = new();
    public List<string> Vehicles { get; set; } = new();
    public string Remarks { get; set; } = string.Empty;
    public string SourceFile { get; set; } = string.Empty;
    public bool Included { get; set; } = true;
}

/// <summary>Uploads manual schedule sheets to the file server and (optionally) AI-parses them onto the Daily Schedule Board.</summary>
internal static class ScheduleSheetImporter
{
    private const string Title = "Schedule Manager — Upload Schedule Sheet";
    private const string FileFilter = "Schedule Sheets (*.pdf;*.jpg;*.jpeg;*.png;*.webp)|*.pdf;*.jpg;*.jpeg;*.png;*.webp";
    private const int MaxSlotsPerShift = 8;

    internal static void RunInteractive(bool fromFolder = false)
    {
        try
        {
            if (AuthContext.IsCurrentWorkbookReadOnly)
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(ExcelOwnerWindow.TryCreate(), "This workbook is read-only. Uploading schedule sheets is disabled.", Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SheetOperations.UnfreezeForModal();
            string[] files;
            if (fromFolder)
                files = ImportFilePicker.PickFolderFiles("Select a folder of schedule sheets", Title, "schedule sheets");
            else
            {
                using var dlg = new OpenFileDialog { Title = Title, Filter = FileFilter, Multiselect = true, CheckFileExists = true };
                if (dlg.ShowDialog(ExcelOwnerWindow.TryCreate()) != DialogResult.OK) return;
                files = dlg.FileNames;
            }
            files = files.Where(f => GeminiClient.GetDocumentMimeType(f) != null).ToArray();
            if (files.Length == 0) return;

            DateOnly date = Events.CurrentDate();
            var uploaded = new List<string>();
            var slots = new List<ParsedScheduleSlot>();
            string? uploadError = null;
            bool online = ServerEnvironment.IsOnline;
            var (apiKey, model) = AiSettingsRepository.GetGeminiConfig();
            bool canParse = !string.IsNullOrWhiteSpace(apiKey) && online;

            using (LoadingOverlay.BeginScope(Title, $"Uploading {files.Length} file(s)…", operationKey: "Schedule Manager — Uploading Schedule Sheets"))
            {
                if (online)
                {
                    try
                    {
                        string folder = $"ScheduleSheets/{date:yyyy}/{date:yyyy-MM}/{date:yyyy-MM-dd}";
                        var items = files.Select(f => (f, $"{DateTime.Now:HHmmss}_{Path.GetFileName(f)}")).ToList();
                        Task.Run(() => FileTreeClient.UploadFilesAsync("schedule", items, targetFolder: folder, autoEvaluate: false))
                            .GetAwaiter().GetResult();
                        uploaded.AddRange(items.Select(i => $"{folder}/{i.Item2}"));
                    }
                    catch (Exception ex)
                    {
                        uploadError = ex.Message;
                        AppLogger.Error("[ScheduleImport] Upload failed", ex);
                    }
                }

                if (canParse)
                {
                    foreach (string file in files)
                    {
                        try
                        {
                            slots.AddRange(Task.Run(() => ParseFileAsync(apiKey, model, file)).GetAwaiter().GetResult());
                        }
                        catch (Exception ex)
                        {
                            AppLogger.Warn($"[ScheduleImport] Parse failed for {Path.GetFileName(file)}: {ex.Message}");
                        }
                    }
                }
            }

            SheetOperations.UnfreezeForModal();
            string archive = $"ScheduleSheets/{date:yyyy}/{date:yyyy-MM}/{date:yyyy-MM-dd}";
            if (!online)
                MessageBox.Show(ExcelOwnerWindow.TryCreate(), "The file server is offline, so the sheet(s) were not uploaded and cannot be AI-parsed. Try again when online.",
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else if (uploadError != null)
                MessageBox.Show(ExcelOwnerWindow.TryCreate(), $"Upload failed:\n{uploadError}", Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);

            if (!online) return;
            if (slots.Count == 0)
            {
                string why = string.IsNullOrWhiteSpace(apiKey)
                    ? "The AI reader is not configured, so nothing was staged."
                    : "No schedule slots could be read from the file(s).";
                if (uploadError == null)
                    MessageBox.Show(ExcelOwnerWindow.TryCreate(), $"{uploaded.Count} file(s) uploaded to {archive}.\n{why}", Title,
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            CarryOverMorningVehicles(date, slots);
            using var review = new ScheduleImportDialog(date, uploaded, slots);
            if (review.ShowDialog(ExcelOwnerWindow.TryCreate()) != DialogResult.OK || review.Result.Count == 0) return;
            var chosen = review.Result;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { ApplyToBoard(date, chosen); }
                catch (Exception ex) { AppLogger.Error("[ScheduleImport] Apply failed", ex); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleImport] Run failed", ex);
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(ExcelOwnerWindow.TryCreate(), $"Schedule sheet upload failed:\n{ex.Message}", Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    /// <summary>Night slots often omit vehicles: reuse vehicles of morning slots on the same project or sharing a worker.</summary>
    private static void CarryOverMorningVehicles(DateOnly date, List<ParsedScheduleSlot> parsed)
    {
        try
        {
            if (!parsed.Any(p => p.Shift == Shifts.Night)) return;
            var morning = new List<(string ProjectID, List<string> Workers, List<string> Vehicles)>();

            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic? wb = app.ActiveWorkbook;
                if (wb != null)
                {
                    object wbObj = wb;
                    foreach (var (aliases, def) in new[]
                    {
                        (ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName),
                        (ScheduleBoardMapper.DutySheetAliases, ScheduleBoardMapper.DutyDefaultSheetName)
                    })
                    {
                        dynamic? sheet = SheetMapperHelper.ResolveSheetSafely(wbObj, aliases, def);
                        if (sheet == null) continue;
                        foreach (var s in ScheduleBoardMapper.Read((object)sheet!, date))
                            if (s.Shift == Shifts.Morning && s.Vehicles.Count > 0)
                                morning.Add((s.ProjectID, s.Workers, s.Vehicles));
                    }
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ScheduleImport] Morning board read skipped: {ex.Message}");
            }

            foreach (var m in parsed.Where(p => p.Shift == Shifts.Morning && p.Vehicles.Count > 0))
                morning.Add((m.ProjectID, m.Workers, m.Vehicles));
            if (morning.Count == 0) return;

            foreach (var night in parsed.Where(p => p.Shift == Shifts.Night))
            {
                var carry = new List<string>();
                if (night.ProjectID.Length > 0)
                    foreach (var m in morning.Where(m => string.Equals(m.ProjectID, night.ProjectID, StringComparison.OrdinalIgnoreCase)))
                        carry.AddRange(m.Vehicles);
                foreach (var m in morning.Where(m => m.Workers.Any(w => night.Workers.Contains(w, StringComparer.OrdinalIgnoreCase))))
                    carry.AddRange(m.Vehicles);

                foreach (string v in carry)
                {
                    string plate = v.Trim().ToUpperInvariant();
                    if (plate.Length > 0 && !night.Vehicles.Contains(plate, StringComparer.OrdinalIgnoreCase))
                        night.Vehicles.Add(plate);
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleImport] Vehicle carry-over failed: {ex.Message}");
        }
    }

    // =========================================================================
    // AI PARSING
    // =========================================================================
    private static async Task<List<ParsedScheduleSlot>> ParseFileAsync(string apiKey, string model, string file)
    {
        string mime = GeminiClient.GetDocumentMimeType(file)!;
        byte[] bytes = await File.ReadAllBytesAsync(file).ConfigureAwait(false);
        string projects = string.Join(", ", Roster.Projects.Where(p => !ProjectStatusRules.IsScheduleBlocked(p.Status)).Select(p => p.Id).Take(300));
        string workers = string.Join(", ", Roster.AttendanceStaff.Select(s => s.ShortName).Where(n => n.Length > 0).Take(400));
        string vehicles = string.Join(", ", Roster.Vehicles.Select(v => v.Plate).Take(200));
        string system =
            "You read a hand-written or printed daily work schedule sheet. Return ONLY JSON: " +
            "{\"slots\":[{\"shift\":\"Day\"|\"Night\",\"project_id\":\"...\",\"workers\":[\"...\"],\"vehicles\":[\"...\"],\"remarks\":\"...\"}]}. " +
            "Prefer these known values when a name matches. Project codes: " + projects + ". Worker names: " + workers +
            ". Vehicle plates: " + vehicles + ". If a name is not in the lists, copy it as written. " +
            "Do not invent entries; leave vehicles empty when none are written (night work often omits them).";
        string json = await GeminiClient.ExtractJsonFromDocumentAsync(apiKey, model, bytes, mime, "Extract the schedule slots.", system).ConfigureAwait(false);

        var result = new List<ParsedScheduleSlot>();
        using var doc = JsonDocument.Parse(json, new JsonDocumentOptions { AllowTrailingCommas = true, CommentHandling = JsonCommentHandling.Skip });
        var root = doc.RootElement;
        JsonElement arr = root;
        if (root.ValueKind == JsonValueKind.Object && root.TryGetProperty("slots", out var s)) arr = s;
        if (arr.ValueKind != JsonValueKind.Array) return result;

        foreach (var e in arr.EnumerateArray())
        {
            if (e.ValueKind != JsonValueKind.Object) continue;
            string project = Str(e, "project_id").ToUpperInvariant();
            var slot = new ParsedScheduleSlot
            {
                Shift = Str(e, "shift").StartsWith("N", StringComparison.OrdinalIgnoreCase) ? Shifts.Night : Shifts.Morning,
                ProjectID = Roster.FindProject(project)?.Id ?? project,
                Remarks = Str(e, "remarks"),
                SourceFile = Path.GetFileName(file)
            };
            foreach (string w in List(e, "workers"))
                slot.Workers.Add(Roster.FindAttendanceStaff(w)?.ShortName is { Length: > 0 } sn ? sn : w);
            foreach (string v in List(e, "vehicles"))
                slot.Vehicles.Add(v.ToUpperInvariant());
            slot.Workers = slot.Workers.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            slot.Vehicles = slot.Vehicles.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (slot.ProjectID.Length > 0 || slot.Workers.Count > 0) result.Add(slot);
        }
        return result;
    }

    private static string Str(JsonElement e, string name) =>
        e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? (v.GetString() ?? string.Empty).Trim() : string.Empty;

    private static IEnumerable<string> List(JsonElement e, string name)
    {
        if (!e.TryGetProperty(name, out var v)) yield break;
        if (v.ValueKind == JsonValueKind.Array)
        {
            foreach (var x in v.EnumerateArray())
                if (x.ValueKind == JsonValueKind.String && (x.GetString() ?? "").Trim() is { Length: > 0 } t) yield return t;
        }
        else if (v.ValueKind == JsonValueKind.String)
        {
            foreach (string t in (v.GetString() ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                yield return t;
        }
    }

    // =========================================================================
    // BOARD MERGE (Excel macro thread)
    // =========================================================================
    private static void ApplyToBoard(DateOnly date, List<ParsedScheduleSlot> chosen)
    {
        dynamic app = ExcelDnaUtil.Application;
        dynamic? wb = app.ActiveWorkbook;
        if (wb == null) return;
        object wbObj = wb;
        dynamic? board = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.SheetAliases, ScheduleBoardMapper.DefaultSheetName);
        dynamic? duty = SheetMapperHelper.ResolveSheetSafely(wbObj, ScheduleBoardMapper.DutySheetAliases, ScheduleBoardMapper.DutyDefaultSheetName);
        dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely(wbObj, SheetMapper.EntriesAliases, "Attendance Entries");
        if (board == null) return;

        int skipped = 0;
        SheetOperations.RunFrozen(() =>
        {
            var slots = ScheduleBoardMapper.Read((object)board!, date);
            var dutySlots = duty != null ? ScheduleBoardMapper.Read((object)duty!, date) : new List<DailyProjectSchedule>();

            bool dutyChanged = false;
            foreach (var p in chosen)
            {
                bool toDuty = duty != null && ScheduleBoardMapper.IsDutyOrInternalProjectId(p.ProjectID);
                var targetSlots = toDuty ? dutySlots : slots;
                if (toDuty) dutyChanged = true;
                var band = targetSlots.Where(s => s.Shift == p.Shift).ToList();
                var target = band.FirstOrDefault(s => string.Equals(s.ProjectID, p.ProjectID, StringComparison.OrdinalIgnoreCase));
                if (target == null)
                {
                    var used = band.Select(s => s.SlotIndex).ToHashSet();
                    int free = Enumerable.Range(0, MaxSlotsPerShift).FirstOrDefault(i => !used.Contains(i), -1);
                    if (free < 0) { skipped++; continue; }
                    target = new DailyProjectSchedule { DailyScheduleDate = date, Shift = p.Shift, SlotIndex = free, ProjectID = p.ProjectID };
                    targetSlots.Add(target);
                    band.Add(target);
                }

                // A worker may only appear once per shift band (duplicates block saving).
                var inBand = slots.Concat(dutySlots).Where(s => s.Shift == p.Shift).SelectMany(s => s.Workers).ToHashSet(StringComparer.OrdinalIgnoreCase);
                foreach (string w in p.Workers)
                    if (inBand.Add(w)) target.Workers.Add(w);
                foreach (string v in p.Vehicles)
                    if (!target.Vehicles.Contains(v, StringComparer.OrdinalIgnoreCase)) target.Vehicles.Add(v);
                if (p.Remarks.Length > 0 && !target.Remarks.Contains(p.Remarks, StringComparison.OrdinalIgnoreCase))
                    target.Remarks = target.Remarks.Length == 0 ? p.Remarks : $"{target.Remarks}; {p.Remarks}";
            }

            var entries = entriesSheet != null
                ? TableMapper.ExtractFromTable<AttendanceEntry>((object)entriesSheet!, SheetMapper.EntriesTableName)
                : new List<AttendanceEntry>();
            ScheduleBoardMapper.Render((object)board!, date, slots, entries, otherBoardSlots: dutySlots);
            if (dutyChanged && duty != null)
                ScheduleBoardMapper.Render((object)duty!, date, dutySlots, entries, otherBoardSlots: slots);
        });

        SheetMapper.RegisterRecordEdit();
        SheetMapper.QueueRefresh(reloadContext: false, rollup: true);
        if (skipped > 0)
        {
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(ExcelOwnerWindow.TryCreate(), $"{skipped} slot(s) could not be placed because the shift band is full.", Title,
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
