namespace SKSB_App.Core.Integration.Ai;

using System.Globalization;
using System.Text.Json;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.TableSort;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>Strictly read-only display helpers: jump to headers, filter views, and hand off display intents between Portal and Managers.</summary>
public static class AiManagerDisplayDispatcher
{
    private sealed class PendingIntent
    {
        public string ManagerKey { get; set; } = "";
        public List<string> ProjectIds { get; set; } = new();
        public string? TargetDate { get; set; }
        public string? SearchTerm { get; set; }
        public DateTime ExpiresUtc { get; set; }
        public PendingSort? Sort { get; set; }
        public string? CommandId { get; set; }
        public string? CommandLabel { get; set; }
        public Dictionary<string, string>? CommandArgs { get; set; }
        public PendingChatHandoff? ChatHandoff { get; set; }
        public List<string>? HiddenColumns { get; set; }
        public string? TargetSheet { get; set; }
        public string? TargetTable { get; set; }
    }

    private sealed class PendingChatTurn
    {
        public string Role { get; set; } = "";
        public string Text { get; set; } = "";
    }

    private sealed class PendingChatHandoff
    {
        public Guid SessionId { get; set; }
        public int TurnIndex { get; set; }
        public List<PendingChatTurn> Turns { get; set; } = new();
    }

    private sealed class PendingSortCriterion
    {
        public string Column { get; set; } = "";
        public bool Descending { get; set; }
    }

    private sealed class PendingSort
    {
        public string? SheetName { get; set; }
        public string? TableName { get; set; }
        public List<PendingSortCriterion> Criteria { get; set; } = new();
    }

    private static string IntentPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App", "Data", "ai_display_intent.json");

    private sealed class PendingLaunchRequest
    {
        public string ManagerKey { get; set; } = "";
        public DateTime ExpiresUtc { get; set; }
    }

    private static string LaunchRequestPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App", "Data", "ai_launch_request.json");

    public static void WritePendingLaunchRequest(string managerKey)
    {
        if (string.IsNullOrWhiteSpace(managerKey)) return;
        try
        {
            string path = LaunchRequestPath;
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            var req = new PendingLaunchRequest { ManagerKey = managerKey, ExpiresUtc = DateTime.UtcNow.AddSeconds(60) };
            File.WriteAllText(path, JsonSerializer.Serialize(req));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiDisplay] WritePendingLaunchRequest failed ({ex.GetType().Name}: {ex.Message})");
        }
    }

    public static bool TryConsumePendingLaunchRequest(out string? managerKey)
    {
        managerKey = null;
        try
        {
            string path = LaunchRequestPath;
            if (!File.Exists(path)) return false;
            var req = JsonSerializer.Deserialize<PendingLaunchRequest>(File.ReadAllText(path));
            TryDelete(path);
            if (req == null || req.ExpiresUtc < DateTime.UtcNow || string.IsNullOrWhiteSpace(req.ManagerKey)) return false;
            managerKey = req.ManagerKey;
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiDisplay] TryConsumePendingLaunchRequest failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    public static void RequestOpenManager(AiDisplayAction action)
    {
        WritePendingIntent(action);
        WritePendingLaunchRequest(action.ManagerKey);
    }

    // =========================================================================
    // 1. PORTAL -> MANAGER HAND-OFF
    // =========================================================================
    public static void WritePendingIntent(AiDisplayAction action)
    {
        try
        {
            string path = IntentPath;
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            var intent = new PendingIntent
            {
                ManagerKey = action.ManagerKey,
                ProjectIds = action.ProjectIds ?? new(),
                TargetDate = action.TargetDate,
                SearchTerm = action.SearchTerm,
                HiddenColumns = action.HiddenColumns,
                TargetSheet = action.TargetSheet,
                TargetTable = action.TargetTable,
                ExpiresUtc = DateTime.UtcNow.AddSeconds(60),
                Sort = action.Sort == null ? null : new PendingSort
                {
                    SheetName = action.Sort.SheetName,
                    TableName = action.Sort.TableName,
                    Criteria = action.Sort.Criteria
                        .Select(c => new PendingSortCriterion { Column = c.ColumnHeader, Descending = c.Direction == SortDirection.Descending })
                        .ToList()
                },
                CommandId = action.Command?.CommandId,
                CommandLabel = action.Command?.Label,
                CommandArgs = action.Command?.Args,
                ChatHandoff = action.ChatHandoff is { Turns: { Count: > 0 } ht } h
                    ? new PendingChatHandoff
                    {
                        SessionId = h.SessionId,
                        TurnIndex = h.TurnIndex,
                        Turns = ht.Select(t => new PendingChatTurn { Role = t.Role ?? "", Text = t.Text ?? "" }).ToList()
                    }
                    : null
            };
            File.WriteAllText(path, JsonSerializer.Serialize(intent));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiDisplay] WritePendingIntent failed ({ex.GetType().Name}: {ex.Message})");
        }
    }

    public static AiDisplayAction? TryConsumePendingIntent(string expectedManagerKey)
    {
        try
        {
            string path = IntentPath;
            if (!File.Exists(path)) return null;

            var intent = JsonSerializer.Deserialize<PendingIntent>(File.ReadAllText(path));
            if (intent == null) { TryDelete(path); return null; }

            if (intent.ExpiresUtc < DateTime.UtcNow) { TryDelete(path); return null; }
            if (!string.Equals(intent.ManagerKey, expectedManagerKey, StringComparison.OrdinalIgnoreCase)) return null;

            TryDelete(path);
            AiSortSpec? sort = null;
            if (intent.Sort?.Criteria is { Count: > 0 } pc)
            {
                sort = new AiSortSpec(intent.Sort.SheetName, intent.Sort.TableName,
                    pc.Select(c => new TableSortCriterion(c.Column, c.Descending ? SortDirection.Descending : SortDirection.Ascending)).ToList());
            }
            AiCommandAction? cmd = string.IsNullOrWhiteSpace(intent.CommandId)
                ? null
                : new AiCommandAction(intent.CommandId, intent.CommandLabel ?? intent.CommandId, intent.ManagerKey, "confirm", intent.CommandArgs);
            AiChatHandoff? chat = null;
            if (intent.ChatHandoff is { Turns: { Count: > 0 } pt } ph)
            {
                var turns = pt.Where(t => !string.IsNullOrWhiteSpace(t.Text)).Select(t => new AiChatTurn(t.Role, t.Text)).ToList();
                if (turns.Count > 0) chat = new AiChatHandoff(ph.SessionId, ph.TurnIndex, turns);
            }
            return new AiDisplayAction(intent.ManagerKey, intent.ProjectIds ?? new(), intent.TargetDate, intent.SearchTerm, sort, cmd, chat, intent.HiddenColumns, intent.TargetSheet, intent.TargetTable);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiDisplay] TryConsumePendingIntent failed ({ex.GetType().Name}: {ex.Message})");
            return null;
        }
    }

    private static void TryDelete(string path)
    {
        try { File.Delete(path); } catch { }
    }

    // =========================================================================
    // 2. EXCEL DISPLAY (read-only: activate / select / filter only)
    // =========================================================================
    public static void JumpToHeaderInExcel(string sheetName, string? tableName, int columnIndex)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic wb = app.ActiveWorkbook;
                if (wb == null) return;
                dynamic ws = wb.Worksheets[sheetName];
                ws.Activate();

                int col = Math.Max(1, columnIndex);
                dynamic cell = !string.IsNullOrWhiteSpace(tableName)
                    ? ws.ListObjects[tableName].HeaderRowRange.Cells[1, col]
                    : ws.Cells[1, col];
                cell.Select();
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[AiDisplay] JumpToHeaderInExcel failed ({ex.GetType().Name}: {ex.Message})");
            }
        });
    }

    public static void ApplyDisplayActionInExcel(AiDisplayAction action)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            SheetOperations.RunFrozen(() =>
            {
                try
                {
                    bool dateHandled = false;
                    if (DateOnly.TryParse(action.TargetDate, CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsedDate))
                        dateHandled = ManagerRibbonBase.NavigateToDate(parsedDate);

                    if (!TryApplyAutoFilter(action, dateHandled))
                    {
                        string? target = action.ProjectIds?.FirstOrDefault() ?? action.SearchTerm ?? (dateHandled ? null : action.TargetDate);
                        if (!string.IsNullOrWhiteSpace(target))
                            ManagerRibbonBase.NavigateToEntity(target);
                    }

                    if (action.Sort is { Criteria.Count: > 0 } sort)
                    {
                        var result = TableSortEngine.ApplySortByName(sort.SheetName, sort.TableName, sort.Criteria, persist: false, activateSheet: true);
                        if (result.Success)
                            SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.sort.applied", result.TableName ?? string.Empty,
                                TableSortEngine.FormatSortSummary(result.AppliedCriteria, 5)));
                        else if (!string.IsNullOrWhiteSpace(result.ErrorMessage))
                            AppLogger.Warn($"[AiDisplay] Sort not applied: {result.ErrorMessage}");
                    }

                    if (action.HiddenColumns is { Count: > 0 })
                        TableSortEngine.ApplyHiddenColumnsByName(action.Sort?.SheetName, action.Sort?.TableName, action.HiddenColumns, persist: false, activateSheet: true);
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"[AiDisplay] ApplyDisplayActionInExcel failed ({ex.GetType().Name}: {ex.Message})");
                }
            });

            if (action.Command != null && !string.IsNullOrWhiteSpace(action.Command.CommandId))
            {
                var cmd = action.Command;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    if (AiCommandRegistry.TryGetTier(cmd.CommandId, out var tier) && tier == AiCommandTier.HighImpact)
                    {
                        var confirm = System.Windows.Forms.MessageBox.Show(
                            $"Run '{cmd.Label}'?",
                            "SKSB Assistant",
                            System.Windows.Forms.MessageBoxButtons.YesNo,
                            System.Windows.Forms.MessageBoxIcon.Question);
                        if (confirm != System.Windows.Forms.DialogResult.Yes) return;
                    }
                    if (!AiCommandRegistry.TryExecute(cmd.CommandId, cmd.Args, out string msg))
                        AppLogger.Warn($"[AiDisplay] Command '{cmd.CommandId}' did not run: {msg}");
                });
            }
        });
    }

    // =========================================================================
    // 3. GENERALIZED AUTO-FILTER (all managers)
    // =========================================================================
    private static readonly string[] DateColumns = { "Date", "Claim Date", "Invoice Date", "Log Date", "Work Date" };

    private static string[] TablePriority(string manager) => manager switch
    {
        "project" => new[] { "AllProjectsTable", "GeneralProjectsTable" },
        "claim" => new[] { "ClaimsInTable", "ClaimsOutTable" },
        "vehicle" => new[] { "VehiclesTable", "VehicleLogTable" },
        "staff" => new[] { "StaffTable", "WorkPermitsTable", "StaffSalariesTable" },
        _ => Array.Empty<string>()
    };

    private static string[] IdColumns(string manager) => manager switch
    {
        "project" => new[] { "Project ID", "Project Code", "Project Name" },
        "claim" => new[] { "Project Code", "Project ID", "Claim ID", "Vendor", "Description" },
        "vehicle" => new[] { "Plate", "Plate No", "Vehicle No", "Registration", "Project Code", "Project ID", "Source File" },
        "staff" => new[] { "Staff ID", "Employee ID", "Emp ID", "Name", "Staff Name", "Full Name", "IC", "IC No" },
        "schedule" => new[] { "Project Code", "Project ID", "Project Name", "Worker", "Staff Name" },
        _ => new[] { "Project ID", "Project Code", "Claim ID", "Plate", "Plate No", "Staff ID", "Employee ID", "Name" }
    };

    private static bool TryApplyAutoFilter(AiDisplayAction action, bool dateHandledByRibbon)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic wb = app.ActiveWorkbook;
            if (wb == null) return false;

            string manager = (action.ManagerKey ?? string.Empty).Trim().ToLowerInvariant();
            var ids = (action.ProjectIds ?? new List<string>()).Where(x => !string.IsNullOrWhiteSpace(x)).Select(x => x.Trim()).ToArray();
            string? term = string.IsNullOrWhiteSpace(action.SearchTerm) ? null : action.SearchTerm.Trim();
            bool hasDate = DateOnly.TryParse(action.TargetDate, CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsedDate);

            var all = new List<(object Ws, object Lo, string Name)>();
            foreach (dynamic ws in wb.Worksheets)
                foreach (dynamic lo in ws.ListObjects)
                    all.Add((ws, lo, (string)lo.Name));

            var tables = all.Where(t => !IsSummaryOrTypes(t.Name)).ToList();
            if (tables.Count == 0) tables = all;
            string? targetSheet = (string.IsNullOrWhiteSpace(action.TargetSheet) ? action.Sort?.SheetName : action.TargetSheet)?.Trim();
            if (string.IsNullOrEmpty(targetSheet)) targetSheet = null;
            string? targetTable = (string.IsNullOrWhiteSpace(action.TargetTable) ? action.Sort?.TableName : action.TargetTable)?.Trim();
            if (string.IsNullOrEmpty(targetTable)) targetTable = null;
            bool hasExplicitTarget = targetSheet != null || targetTable != null;

            if (hasExplicitTarget)
            {
                // Explicit targets may name summary tables, so rank across all tables.
                tables = all;
                tables = tables
                    .Where(t => (targetTable != null && t.Name.Equals(targetTable, StringComparison.OrdinalIgnoreCase)) || SheetMatches(t.Ws, targetSheet))
                    .OrderBy(t => targetTable != null && t.Name.Equals(targetTable, StringComparison.OrdinalIgnoreCase) ? 0 : 1)
                    .ToList();
            }
            else
            {
                var prio = TablePriority(manager);
                tables = tables.OrderBy(t =>
                {
                    int i = Array.FindIndex(prio, p => p.Equals(t.Name, StringComparison.OrdinalIgnoreCase));
                    return i < 0 ? int.MaxValue : i;
                }).ToList();
            }

            string[] idCols = IdColumns(manager);
            string[] termCols = idCols.Concat(new[] { "Vendor", "Description", "Project Name", "Name", "Source File" }).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();

            bool applied = false;
            if (ids.Length > 0)
                applied = TryFilterFirstMatch(tables, idCols, vals => vals.Any(v => ids.Contains(v, StringComparer.OrdinalIgnoreCase)), ids, useWildcard: false);
            if (!applied && term != null)
                applied = TryFilterFirstMatch(tables, termCols,
                    vals => vals.Any(v => v.Contains(term, StringComparison.OrdinalIgnoreCase)), new[] { $"*{term}*" }, useWildcard: true);
            if (!applied && hasDate && (!dateHandledByRibbon || hasExplicitTarget))
                applied = TryFilterFirstMatch(tables, DateColumns, vals => vals.Any(v => IsSameDate(v, parsedDate)),
                    Array.Empty<string>(), useWildcard: false, dateFilter: parsedDate);

            if (!applied && hasExplicitTarget && tables.Count > 0)
            {
                // Land on the requested tab even when no row filter applies.
                dynamic ws = tables[0].Ws;
                dynamic lo = tables[0].Lo;
                ws.Activate();
                try { lo.HeaderRowRange.Cells[1, 1].Select(); } catch { }
                return true;
            }

            return applied;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiDisplay] TryApplyAutoFilter failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    private static string NormSheet(string s) => s.Replace('_', ' ').Trim();

    private static bool SheetMatches(object wsObj, string? sheet)
    {
        if (sheet == null) return false;
        try { return NormSheet((string)((dynamic)wsObj).Name).Equals(NormSheet(sheet), StringComparison.OrdinalIgnoreCase); }
        catch { return false; }
    }

    private static bool IsSummaryOrTypes(string name) =>
        name.Contains("Summary", StringComparison.OrdinalIgnoreCase) || name.Contains("Types", StringComparison.OrdinalIgnoreCase);

    private static bool IsSameDate(string v, DateOnly d)
    {
        if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out double oa))
        {
            try { return DateOnly.FromDateTime(DateTime.FromOADate(oa)) == d; } catch { return false; }
        }
        return DateOnly.TryParse(v, CultureInfo.InvariantCulture, DateTimeStyles.None, out var p) && p == d;
    }

    private static bool TryFilterFirstMatch(List<(object Ws, object Lo, string Name)> tables, string[] candidateCols,
        Func<List<string>, bool> hasMatch, string[] criteria, bool useWildcard, DateOnly? dateFilter = null)
    {
        foreach (var (wsObj, loObj, _) in tables)
        {
            try
            {
                dynamic ws = wsObj;
                dynamic lo = loObj;
                if (lo.HeaderRowRange == null || lo.DataBodyRange == null) continue;

                var headers = new List<string>();
                foreach (dynamic c in lo.HeaderRowRange.Cells)
                    headers.Add((Convert.ToString(c.Value2) ?? string.Empty).Trim());

                foreach (string cand in candidateCols)
                {
                    int colIdx = headers.FindIndex(h => h.Equals(cand, StringComparison.OrdinalIgnoreCase)) + 1;
                    if (colIdx <= 0) continue;

                    var vals = ReadColumnValues(lo.DataBodyRange.Columns[colIdx].Value2);
                    if (!hasMatch(vals)) continue;

                    ws.Activate();
                    try { if (lo.AutoFilter != null) lo.AutoFilter.ShowAllData(); } catch { }
                    if (dateFilter.HasValue)
                    {
                        // Locale-independent: filter on the Excel serial range [d, d+1).
                        double serial = Math.Floor(dateFilter.Value.ToDateTime(TimeOnly.MinValue).ToOADate());
                        lo.Range.AutoFilter(Field: colIdx,
                            Criteria1: ">=" + serial.ToString(CultureInfo.InvariantCulture),
                            Operator: 1 /* xlAnd */,
                            Criteria2: "<" + (serial + 1).ToString(CultureInfo.InvariantCulture));
                    }
                    else if (useWildcard)
                        lo.Range.AutoFilter(Field: colIdx, Criteria1: criteria[0]);
                    else
                        lo.Range.AutoFilter(Field: colIdx, Criteria1: criteria, Operator: 7 /* xlFilterValues */);

                    try
                    {
                        dynamic visible = lo.DataBodyRange.SpecialCells(12 /* xlCellTypeVisible */);
                        visible.Cells[1, 1].Select();
                    }
                    catch { /* no visible rows */ }
                    return true;
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[AiDisplay] Auto-filter skipped a table ({ex.GetType().Name}: {ex.Message})");
            }
        }
        return false;
    }

    private static List<string> ReadColumnValues(object? raw)
    {
        var list = new List<string>();
        if (raw is object[,] arr)
        {
            foreach (var o in arr)
                if (o != null) list.Add(Convert.ToString(o, CultureInfo.InvariantCulture)?.Trim() ?? string.Empty);
        }
        else if (raw != null)
            list.Add(Convert.ToString(raw, CultureInfo.InvariantCulture)?.Trim() ?? string.Empty);
        return list;
    }

    // =========================================================================
    // 4. ONEDRIVE
    // =========================================================================
    public static void OpenOneDrivePath(IReadOnlyDictionary<string, string>? args)
    {
        string relPath = "";
        if (args != null && args.TryGetValue("path", out string? p) && !string.IsNullOrWhiteSpace(p))
            relPath = p.Trim().Replace('\\', '/').TrimStart('/');

        _ = Task.Run(async () =>
        {
            try
            {
                var link = await SKSB_App.Core.Integration.Files.FileTreeClient.GetOneDriveLinkAsync(relPath);
                if (!string.IsNullOrWhiteSpace(link?.OneDriveUrl))
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(link.OneDriveUrl) { UseShellExecute = true });
                }
                else
                {
                    AppLogger.Warn($"[AiDisplay] OneDrive link unavailable for '{relPath}'.");
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            System.Windows.Forms.MessageBox.Show(
                                "This item is not available in OneDrive yet (offline or waiting for the next sync).",
                                "SKSB Assistant", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                        }
                        catch (Exception ex2) { AppLogger.Warn($"[AiDisplay] OneDrive notice failed ({ex2.Message})"); }
                    });
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[AiDisplay] OpenOneDrivePath failed ({ex.GetType().Name}: {ex.Message})");
            }
        });
    }
}
