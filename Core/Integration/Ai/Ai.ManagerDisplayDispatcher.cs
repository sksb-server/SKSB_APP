namespace SKSB_App.Core.Integration.Ai;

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
            return new AiDisplayAction(intent.ManagerKey, intent.ProjectIds ?? new(), intent.TargetDate, intent.SearchTerm, sort, cmd, chat, intent.HiddenColumns);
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
                    if (string.Equals(action.ManagerKey, "project", StringComparison.OrdinalIgnoreCase))
                    {
                        if (action.ProjectIds != null && action.ProjectIds.Count > 0)
                            ApplyProjectFilter(action);
                        else if (!string.IsNullOrWhiteSpace(action.SearchTerm))
                            ManagerRibbonBase.NavigateToEntity(action.SearchTerm);
                    }
                    else if (string.Equals(action.ManagerKey, "claim", StringComparison.OrdinalIgnoreCase)
                          || string.Equals(action.ManagerKey, "vehicle", StringComparison.OrdinalIgnoreCase)
                          || string.Equals(action.ManagerKey, "staff", StringComparison.OrdinalIgnoreCase)
                          || string.Equals(action.ManagerKey, "schedule", StringComparison.OrdinalIgnoreCase))
                    {
                        string? target = action.ProjectIds?.FirstOrDefault() ?? action.SearchTerm ?? action.TargetDate;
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

    private static void ApplyProjectFilter(AiDisplayAction action)
    {
        if (action.ProjectIds == null || action.ProjectIds.Count == 0) return;

        dynamic app = ExcelDnaUtil.Application;
        dynamic wb = app.ActiveWorkbook;
        if (wb == null) return;

        foreach (dynamic ws in wb.Worksheets)
        {
            foreach (dynamic lo in ws.ListObjects)
            {
                string name = lo.Name;
                if (!string.Equals(name, "AllProjectsTable", StringComparison.OrdinalIgnoreCase)
                    && !string.Equals(name, "GeneralProjectsTable", StringComparison.OrdinalIgnoreCase))
                    continue;

                int colIdx = 0, i = 0;
                foreach (dynamic c in lo.HeaderRowRange.Cells)
                {
                    i++;
                    string h = Convert.ToString(c.Value2) ?? string.Empty;
                    h = h.Trim();
                    if (h.Equals("Project ID", StringComparison.OrdinalIgnoreCase) || h.Equals("Project Code", StringComparison.OrdinalIgnoreCase))
                    {
                        colIdx = i;
                        break;
                    }
                }
                if (colIdx == 0) continue;

                string[] ids = action.ProjectIds.ToArray();
                ws.Activate();
                lo.Range.AutoFilter(Field: colIdx, Criteria1: ids, Operator: 7 /* xlFilterValues */);

                try
                {
                    dynamic visible = lo.DataBodyRange.SpecialCells(12 /* xlCellTypeVisible */);
                    visible.Cells[1, 1].Select();
                }
                catch { /* no visible rows */ }
                return;
            }
        }
    }
}
