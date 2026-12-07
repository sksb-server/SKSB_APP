namespace SKSB_App.ProjectManager;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// FLOATING QUICK ACTION BAR (Upload / Preview / Download) OVER FILE-VAULT CELLS
// =========================================================================
internal static class ProjectFileActionOverlay
{
    private static readonly string[] FileTables = { SheetMapper.GeneralTableName, SheetMapper.InternalTableName };

    // Pinned COM event delegates (registered and unregistered with the same instances).
    private delegate void SheetSelectionChangeDelegate(dynamic sh, dynamic target);
    private delegate void SheetBeforeDoubleClickDelegate(dynamic sh, dynamic target, ref bool cancel);
    private delegate void WindowDeactivateDelegate(dynamic wb, dynamic wn);
    private delegate void SheetDeactivateDelegate(dynamic sh);
    private static SheetSelectionChangeDelegate? _selectionHandler;
    private static SheetBeforeDoubleClickDelegate? _doubleClickHandler;
    private static WindowDeactivateDelegate? _windowDeactivateHandler;
    private static SheetDeactivateDelegate? _sheetDeactivateHandler;
    private static bool _isHooked;

    private static FileActionBarOverlay? _bar;
    private static bool _isBusy;

    private static readonly Color Blue = Color.FromArgb(0x25, 0x63, 0xEB);
    private static readonly Color Teal = Color.FromArgb(0x0F, 0x76, 0x6E);
    private static readonly Color Amber = Color.FromArgb(0xB4, 0x53, 0x09);
    private static readonly Color Slate = Color.FromArgb(0x33, 0x41, 0x55);

    // =========================================================================
    // 1. REGISTER / UNREGISTER
    // =========================================================================
    public static void Register()
    {
        if (_isHooked) return;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            _selectionHandler = new SheetSelectionChangeDelegate(OnSelectionChange);
            _doubleClickHandler = new SheetBeforeDoubleClickDelegate(OnBeforeDoubleClick);
            _windowDeactivateHandler = new WindowDeactivateDelegate((wb, wn) => Hide());
            _sheetDeactivateHandler = new SheetDeactivateDelegate(sh => Hide());
            xlApp.SheetSelectionChange += _selectionHandler;
            xlApp.SheetBeforeDoubleClick += _doubleClickHandler;
            xlApp.WindowDeactivate += _windowDeactivateHandler;
            xlApp.SheetDeactivate += _sheetDeactivateHandler;
            _isHooked = true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Overlay hook failed: {ex.Message}");
        }
    }

    public static void Unregister()
    {
        try
        {
            if (_isHooked)
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                try { xlApp.SheetSelectionChange -= _selectionHandler; } catch { }
                try { xlApp.SheetBeforeDoubleClick -= _doubleClickHandler; } catch { }
                try { xlApp.WindowDeactivate -= _windowDeactivateHandler; } catch { }
                try { xlApp.SheetDeactivate -= _sheetDeactivateHandler; } catch { }
            }
        }
        catch { }
        _isHooked = false;
        _selectionHandler = null;
        _doubleClickHandler = null;
        _windowDeactivateHandler = null;
        _sheetDeactivateHandler = null;

        try { _bar?.Dispose(); } catch { }
        _bar = null;
    }

    // =========================================================================
    // 2. EVENT HANDLERS
    // =========================================================================
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (_isBusy) return;
            if (!TryResolveFileCell(target, out string table, out string code, out string category, out string sheetName, out DateOnly? documentDate))
            {
                Hide();
                return;
            }
            Show(target, table, code, category, sheetName, documentDate);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Overlay selection failed: {ex.Message}");
            Hide();
        }
    }

    private static void OnBeforeDoubleClick(dynamic sh, dynamic target, ref bool cancel)
    {
        try
        {
            if (_isBusy) return;
            if (!TryResolveFileCell(target, out string table, out string code, out string category, out string sheetName, out DateOnly? documentDate)) return;
            cancel = true;
            Hide();
            if (category == SheetMapper.SummaryOneDriveAction) QueueOneDrive(code);
            else if (IsOtherMenuCell(table, category)) QueueMenu(code, table, sheetName);
            else QueueAction(code, category, table, sheetName, documentDate);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    /// <summary>True when <paramref name="target"/> is one data-body cell in a file column with a non-empty Project Code.</summary>
    private static bool TryResolveFileCell(dynamic target, out string table, out string code, out string category, out string sheetName, out DateOnly? documentDate)
    {
        table = code = category = sheetName = string.Empty;
        documentDate = null;
        if (Convert.ToInt64((object)target.CountLarge) != 1) return false;

        dynamic? lo;
        try { lo = target.ListObject; } catch { lo = null; }
        string name = lo == null ? string.Empty : (string)lo.Name;
        if (lo == null || !FileTables.Contains(name, StringComparer.OrdinalIgnoreCase))
        {
            // Project Summary: file bar (A5:E5) or daily Claim Files / Daily Reports cells.
            try
            {
                string wsName = (string)target.Worksheet.Name;
                if (!SheetMapper.IsSummarySheet(wsName)) return false;
                code = SheetMapper.GetSummarySelectedProjectCode(target.Worksheet);
                if (code.Length == 0) return false;
                sheetName = wsName;
                if (SheetMapper.TryGetSummaryFileCategory((int)target.Row, (int)target.Column, out category))
                {
                    table = string.Empty;
                    return true;
                }
                if (lo == null || !name.Equals("ProjectSummaryTable", StringComparison.OrdinalIgnoreCase)) return false;
                return TryResolveSummaryDailyCell(target, lo, name, out table, out category, out documentDate);
            }
            catch { return false; }
        }

        dynamic? body = lo.DataBodyRange;
        if (body == null) return false;
        int row = (int)target.Row, col = (int)target.Column;
        int bodyTop = (int)body.Row;
        if (row < bodyTop || row >= bodyTop + (int)body.Rows.Count) return false;

        dynamic range = lo.Range;
        int colIdx = col - (int)range.Column + 1;
        int rowIdx = row - (int)range.Row + 1;
        if (colIdx < 1 || colIdx > (int)range.Columns.Count) return false;

        string header = Convert.ToString(range.Cells[1, colIdx].Value2) ?? string.Empty;
        if (!ProjectFilesCoordinator.TryGetCategory(header, out category)) return false;

        // Locate the Project Code column.
        object? headerRaw = lo.HeaderRowRange.Value2;
        if (headerRaw is not object[,] headers) return false;
        int hl = headers.GetLowerBound(1), hu = headers.GetUpperBound(1);
        int codeIdx = -1;
        for (int c = hl; c <= hu; c++)
        {
            string h = (Convert.ToString(headers[headers.GetLowerBound(0), c]) ?? string.Empty).Trim();
            if (h.Equals(ProjectFilesCoordinator.ProjectCodeHeader, StringComparison.OrdinalIgnoreCase)) { codeIdx = c - hl + 1; break; }
        }

        if (codeIdx < 0) return false;
        // Blank rows resolve with code = "" so the '↑ Upload' bar can offer 'Import Project Files'.
        code = (Convert.ToString(range.Cells[rowIdx, codeIdx].Value2) ?? string.Empty).Trim().ToUpperInvariant();

        table = name;
        sheetName = (string)target.Worksheet.Name;
        return true;
    }

    private static bool TryResolveSummaryDailyCell(dynamic target, dynamic lo, string name, out string table, out string category, out DateOnly? documentDate)
    {
        table = category = string.Empty;
        documentDate = null;
        dynamic? body = lo.DataBodyRange;
        if (body == null) return false;
        int row = (int)target.Row, col = (int)target.Column;
        int bodyTop = (int)body.Row;
        if (row < bodyTop || row >= bodyTop + (int)body.Rows.Count) return false;

        dynamic range = lo.Range;
        int colIdx = col - (int)range.Column + 1;
        int rowIdx = row - (int)range.Row + 1;
        int colCount = (int)range.Columns.Count;
        if (colIdx < 1 || colIdx > colCount) return false;

        string header = (Convert.ToString(range.Cells[1, colIdx].Value2) ?? string.Empty).Trim();
        if (header.Equals("Claim Files", StringComparison.OrdinalIgnoreCase)) category = ProjectFileCategory.CombinedClaimsQuery;
        else if (header.Equals("Daily Reports", StringComparison.OrdinalIgnoreCase)) category = ProjectFileCategory.DailyReport;
        else return false;

        int dateIdx = -1;
        for (int c = 1; c <= colCount; c++)
        {
            string h = (Convert.ToString(range.Cells[1, c].Value2) ?? string.Empty).Trim();
            if (h.Equals("Date", StringComparison.OrdinalIgnoreCase)) { dateIdx = c; break; }
        }
        if (dateIdx < 0) return false;

        object? rawDate = range.Cells[rowIdx, dateIdx].Value2;
        documentDate = SheetMapper.CellToDate(rawDate);
        if (!documentDate.HasValue) return false;
        table = name;
        return true;
    }

    private static bool IsOtherMenuCell(string table, string category)
        => category == ProjectFileCategory.Other && FileTables.Contains(table, StringComparer.OrdinalIgnoreCase);

    // =========================================================================
    // 3. QUICK ACTION BAR
    // =========================================================================
    private static void Hide() => _bar?.Hide();

    private static int CountFor(string code, string category, DateOnly? date)
        => date.HasValue ? ProjectFilesCoordinator.GetDateCount(code, category, date.Value) : ProjectFilesCoordinator.GetCount(code, category);

    private static string UploadCategory(string category)
        => category == ProjectFileCategory.CombinedClaimsQuery ? ProjectFileCategory.Claim : category;

    private static void Show(dynamic target, string table, string code, string category, string sheetName, DateOnly? documentDate)
    {
        _bar ??= new FileActionBarOverlay();

        if (category == SheetMapper.SummaryOneDriveAction)
        {
            _bar.Show(target, new[] { new ActionBarButton("☁ Open in OneDrive", Blue, () => QueueOneDrive(code)) }, 150);
            return;
        }
        if (IsOtherMenuCell(table, category))
        {
            _bar.Show(target, new[] { new ActionBarButton("▾ Files...", Slate, () => QueueMenu(code, table, sheetName)) }, 110);
            return;
        }

        int count = code.Length == 0 ? 0 : CountFor(code, category, documentDate);
        bool pending = code.Length > 0 && ProjectFilesCoordinator.HasPendingUpload(code, category);

        ActionBarButton[] buttons;
        int minWidthDip;
        if (AuthContext.IsCurrentWorkbookReadOnly)
        {
            if (count == 0) { Hide(); return; }
            buttons = new[]
            {
                new ActionBarButton(count > 1 ? $"▸ Preview ({count})" : "▸ Preview", Teal,
                    () => QueuePreview(code, category, table, sheetName, documentDate), 44f, "Preview files"),
                new ActionBarButton("↓ Download", Slate,
                    () => QueueDownload(code, category, table, sheetName, documentDate), 32f, "Download file")
            };
            minWidthDip = 170;
        }
        else if (count == 0 && pending)
        {
            buttons = new[] { new ActionBarButton("◷ Pending Save", Amber, () => QueueAction(code, category, table, sheetName, documentDate)) };
            minWidthDip = 120;
        }
        else if (count == 0)
        {
            buttons = new[] { new ActionBarButton("↑ Upload", Blue, () => QueueUpload(code, category, table, sheetName, documentDate)) };
            minWidthDip = 96;
        }
        else
        {
            buttons = new[]
            {
                new ActionBarButton(count > 1 ? $"▸ Preview ({count})" : "▸ Preview", Teal,
                    () => QueuePreview(code, category, table, sheetName, documentDate), 44f, "Preview files"),
                new ActionBarButton("↓ Download", Slate,
                    () => QueueDownload(code, category, table, sheetName, documentDate), 32f, "Download file"),
                new ActionBarButton("+ Upload", Blue,
                    () => QueueUpload(code, category, table, sheetName, documentDate), 24f, "Upload more files")
            };
            minWidthDip = 225;
        }
        _bar.Show(target, buttons, minWidthDip);
    }

    // =========================================================================
    // 4. ACTIONS (always on the Excel macro thread)
    // =========================================================================
    /// <summary>Primary (double-click) action: Pending info / Upload / Preview.</summary>
    private static void QueueAction(string code, string category, string table, string sheetName, DateOnly? documentDate = null)
    {
        RunQueued(code, () =>
        {
            int count = CountFor(code, category, documentDate);
            if (count == 0 && AuthContext.IsCurrentWorkbookReadOnly) return;
            if (count == 0 && code.Length > 0 && ProjectFilesCoordinator.HasPendingUpload(code, category))
            {
                SheetOperations.UnfreezeForModal();
                int pendingCount = ProjectFilesCoordinator.GetPendingCount(code, category, aggregateOther: category == ProjectFileCategory.Other);
                MessageBox.Show(
                    $"{pendingCount} file{(pendingCount == 1 ? string.Empty : "s")} queued for '{code}' ({ProjectFileCategory.GetDisplayLabel(category)}) will be uploaded automatically when you click 'Save to System'.",
                    "Pending Upload", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else if (count == 0) RunDirectUpload(code, category, table, sheetName, documentDate, promptIfNewProject: true);
            else RunPreviewDialog(code, category, table, sheetName, documentDate);
        });
    }

    private static void QueuePreview(string code, string category, string table, string sheetName, DateOnly? documentDate = null)
        => RunQueued(code, () => RunPreviewDialog(code, category, table, sheetName, documentDate));

    private static void QueueDownload(string code, string category, string table, string sheetName, DateOnly? documentDate = null)
        => RunQueued(code, () => RunDirectDownload(code, category, table, sheetName, documentDate));

    private static void QueueUpload(string code, string category, string table, string sheetName, DateOnly? documentDate = null)
        => RunQueued(code, () =>
        {
            if (AuthContext.IsCurrentWorkbookReadOnly) return;
            bool firstUpload = code.Length == 0 || CountFor(code, category, documentDate) == 0;
            RunDirectUpload(code, category, table, sheetName, documentDate, promptIfNewProject: firstUpload);
        });

    private static void QueueOneDrive(string code) => RunQueued(code, () => RunOpenOneDrive(code, null));

    // "Other Files" compact menu (Technical & HSE / Other / Project Summary / OneDrive).
    private static ContextMenuStrip? _otherMenu;

    private static void QueueMenu(string code, string table, string sheetName)
        => RunQueued(code, () => ShowOtherMenu(code, table, sheetName));

    private static void ShowOtherMenu(string code, string table, string sheetName)
    {
        bool readOnly = AuthContext.IsCurrentWorkbookReadOnly;
        int techCount = ProjectFilesCoordinator.GetCount(code, ProjectFileCategory.TechnicalHse);
        int otherCount = ProjectFilesCoordinator.GetCount(code, ProjectFileCategory.Other);

        void Bucket(string category)
        {
            int n = ProjectFilesCoordinator.GetCount(code, category);
            if (n == 0 && !readOnly) RunQueued(code, () => RunDirectUpload(code, category, table, sheetName, promptIfNewProject: true));
            else RunQueued(code, () => RunPreviewDialog(code, category, table, sheetName));
        }

        try { _otherMenu?.Dispose(); } catch { }
        var menu = new ContextMenuStrip();
        menu.Items.Add($"Technical & HSE ({techCount})", null, (_, _) => Bucket(ProjectFileCategory.TechnicalHse));
        menu.Items.Add($"Other ({otherCount})", null, (_, _) => Bucket(ProjectFileCategory.Other));
        if (code.Length > 0)
        {
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Open in Project Summary", null, (_, _) =>
                ExcelAsyncUtil.QueueAsMacro(() => SheetMapper.NavigateToProjectSummary(ResolveActiveWorkbook(), code)));
            menu.Items.Add("Open in OneDrive", null, (_, _) => QueueOneDrive(code));
        }
        _otherMenu = menu;
        menu.Show(Control.MousePosition);
    }

    private static void RunOpenOneDrive(string code, string? category)
    {
        if (!CheckOnline()) return;
        SheetOperations.UnfreezeForModal();
        ProjectFolderLinkResult? link = null;
        try { link = Task.Run(() => ProjectFileClient.GetFolderLinkAsync(code, category)).GetAwaiter().GetResult(); }
        catch (Exception ex) { AppLogger.Warn($"[ProjectFiles] OneDrive link failed: {ex.Message}"); }

        if (link == null || string.IsNullOrWhiteSpace(link.OneDriveUrl))
        {
            MessageBox.Show("The OneDrive folder link is not available yet. The folder may not be synced; try again later.",
                "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(link.OneDriveUrl) { UseShellExecute = true });
    }

    private static void RunQueued(string code, Action action)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            if (_isBusy) return;
            _isBusy = true;
            try { action(); }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Error($"[ProjectFiles] Action failed for '{code}'", root);
                SheetOperations.UnfreezeForModal();
                MessageBox.Show($"The file action failed.\n\n{root.Message}", "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally { _isBusy = false; }
        });
    }

    private static dynamic? ResolveSheet(string sheetName)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            return xlApp.ActiveWorkbook.Worksheets[sheetName];
        }
        catch { return null; }
    }

    private static bool CheckOnline()
    {
        if (!ServerEnvironment.IsOffline) return true;
        SheetOperations.UnfreezeForModal();
        MessageBox.Show("The file server is unavailable (Offline Mode). Project files can only be uploaded, previewed or downloaded while online.",
            "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Information);
        return false;
    }

    private static string BuildFilter(string category) => category switch
    {
        ProjectFileCategory.Letter => "PDF and Word|*.pdf;*.docx;*.doc|PDF Files (*.pdf)|*.pdf|Word Files|*.docx;*.doc|All Files (*.*)|*.*",
        ProjectFileCategory.ClaimReceipt => "Images and PDFs|*.jpg;*.jpeg;*.png;*.pdf|PDF Files (*.pdf)|*.pdf|Image Files|*.jpg;*.jpeg;*.png|All Files (*.*)|*.*",
        ProjectFileCategory.Claim or ProjectFileCategory.CombinedClaimsQuery
            => "Images, PDF and Word|*.jpg;*.jpeg;*.png;*.pdf;*.docx;*.doc|PDF Files (*.pdf)|*.pdf|Word Files|*.docx;*.doc|Image Files|*.jpg;*.jpeg;*.png|All Files (*.*)|*.*",
        ProjectFileCategory.Report or ProjectFileCategory.DailyReport
            => "Excel, PDF and Word|*.xlsx;*.xlsm;*.xls;*.pdf;*.docx;*.doc|Excel Files|*.xlsx;*.xlsm;*.xls|PDF Files (*.pdf)|*.pdf|Word Files|*.docx;*.doc|All Files (*.*)|*.*",
        ProjectFileCategory.TechnicalHse or ProjectFileCategory.Other
            => "Documents|*.pdf;*.docx;*.doc;*.xlsx;*.xlsm;*.xls;*.jpg;*.jpeg;*.png|Word Files|*.docx;*.doc|PDF Files (*.pdf)|*.pdf|All Files (*.*)|*.*",
        _ => "All Files (*.*)|*.*"
    };

    private static void SyncCount(string code, string category, string table, string sheetName, int count, DateOnly? documentDate = null)
    {
        if (documentDate.HasValue)
        {
            ProjectFilesCoordinator.SetDateCount(code, category, documentDate.Value, count);
            SheetMapper.RefreshSummaryDateCellIfShowing(ResolveActiveWorkbook(), code, category, documentDate.Value);
            return;
        }
        ProjectFilesCoordinator.SetCount(code, category, count);
        ProjectFilesCoordinator.UpdateFileCellLabelsAcrossWorkbook(ResolveActiveWorkbook(), code, category);
    }

    private static object? ResolveActiveWorkbook()
    {
        try { dynamic xlApp = ExcelDnaUtil.Application; return (object?)xlApp.ActiveWorkbook; }
        catch { return null; }
    }

    private static void RunDirectUpload(string code, string category, string table, string sheetName, DateOnly? documentDate = null, bool promptIfNewProject = false)
    {
        bool isNewProjectRow = !documentDate.HasValue && FileTables.Contains(table, StringComparer.OrdinalIgnoreCase)
            && (code.Length == 0 || (!ServerSyncCommands.IsSavedProjectCode(code) && CountFor(code, category, null) == 0));

        if (promptIfNewProject && isNewProjectRow)
        {
            SheetOperations.UnfreezeForModal();
            string message = code.Length == 0
                ? "This row is empty. Would you like to use 'Import Project Files' (AI) to auto-fill a new project from your project letter/document?\n\n" +
                  "• Yes — Open Import Project Files (AI)\n• No — Upload file(s) manually to this row"
                : $"Project '{code}' has not been saved yet. Would you like to use 'Import Project Files' (AI) to auto-fill a new project from your project letter/document?\n\n" +
                  $"• Yes — Open Import Project Files (AI)\n• No — Queue file(s) manually for '{code}' (uploads on 'Save to System')";
            var answer = MessageBox.Show(message, "Project Files", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Cancel) return;
            if (answer == DialogResult.Yes)
            {
                ProjectPdfImporter.RunInteractive();
                return;
            }

            // No
            if (code.Length == 0)
            {
                MessageBox.Show("Please enter a Project Code for this row first (or use 'Import Project Files') before attaching files manually.",
                    "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string[] queued;
            using (var dlg = new OpenFileDialog
            {
                Title = $"Upload — {ProjectFileCategory.GetDisplayLabel(category)} ({code})",
                Filter = BuildFilter(category),
                Multiselect = true,
                CheckFileExists = true,
                RestoreDirectory = true
            })
            {
                if (dlg.ShowDialog() != DialogResult.OK) return;
                queued = dlg.FileNames;
            }
            foreach (string path in queued)
                ProjectFilesCoordinator.QueuePendingUpload(code, path, UploadCategory(category), "Manual");
            ProjectFilesCoordinator.UpdateFileCellLabelsAcrossWorkbook(ResolveActiveWorkbook(), code, UploadCategory(category));
            SheetOperations.ShowStatusConfirmation("Files queued; they will be uploaded when you click 'Save to System'.");
            return;
        }

        if (code.Length == 0) return;
        if (!CheckOnline()) return;
        if (!ServerSyncCommands.IsSavedProjectCode(code))
        {
            SheetOperations.UnfreezeForModal();
            MessageBox.Show($"Please click 'Save to System' first to save project '{code}' before uploading files.",
                "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        SheetOperations.UnfreezeForModal();
        string[] files;
        using (var dlg = new OpenFileDialog
        {
            Title = $"Upload — {ProjectFileCategory.GetDisplayLabel(category)} ({code})",
            Filter = BuildFilter(category),
            Multiselect = true,
            CheckFileExists = true,
            RestoreDirectory = true
        })
        {
            if (dlg.ShowDialog() != DialogResult.OK) return;
            files = dlg.FileNames;
        }

        int ok = 0;
        var errors = new List<string>();
        using (LoadingOverlay.BeginScope("Project Manager — Uploading Files", $"Uploading {files.Length} file(s) for {code}…",
            operationKey: "Project Manager — Uploading Project Files"))
        {
            foreach (string path in files)
            {
                try
                {
                    Task.Run(() => ProjectFileClient.UploadFileAsync(code, UploadCategory(category), path, documentDate: documentDate)).GetAwaiter().GetResult();
                    ok++;
                }
                catch (Exception ex)
                {
                    var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                    errors.Add($"{Path.GetFileName(path)}: {root.Message}");
                }
            }
        }

        if (ok > 0)
        {
            if (documentDate.HasValue)
            {
                ProjectFilesCoordinator.IncrementLocalDateCount(code, category, documentDate.Value, ok);
                SheetMapper.RefreshSummaryDateCellIfShowing(ResolveActiveWorkbook(), code, category, documentDate.Value);
            }
            else
            {
                ProjectFilesCoordinator.IncrementLocalCount(code, category, ok);
                ProjectFilesCoordinator.UpdateFileCellLabelsAcrossWorkbook(ResolveActiveWorkbook(), code, category);
            }
        }
        if (errors.Count > 0)
        {
            MessageBox.Show($"{errors.Count} file(s) failed to upload:\n\n{string.Join("\n", errors)}",
                "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static void RunPreviewDialog(string code, string category, string table, string sheetName, DateOnly? documentDate = null)
    {
        if (!CheckOnline()) return;
        SheetOperations.UnfreezeForModal();

        int latest;
        using (var dlg = new ProjectFilesPreviewDialog(code, category, documentDate))
        {
            dlg.ShowDialog();
            latest = dlg.LatestFileCount;
        }

        if (latest >= 0) SyncCount(code, category, table, sheetName, latest, documentDate);
    }

    private static void RunDirectDownload(string code, string category, string table, string sheetName, DateOnly? documentDate = null)
    {
        if (!CheckOnline()) return;
        SheetOperations.UnfreezeForModal();

        List<ProjectFileRecord> files;
        using (LoadingOverlay.BeginScope("Project Manager — Download", $"Looking up files for {code}…",
            operationKey: "Project Manager — Listing Project Files"))
        {
            files = Task.Run(() => ProjectFileClient.ListFilesAsync(code, category, documentDate)).GetAwaiter().GetResult();
        }

        if (files.Count == 0)
        {
            SyncCount(code, category, table, sheetName, 0, documentDate);
            MessageBox.Show("No files were found on the server for this cell.", "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        if (files.Count == 1)
        {
            var file = files[0];
            string name = string.IsNullOrWhiteSpace(file.DisplayName) ? file.OriginalName : file.DisplayName;
            using var dlg = new SaveFileDialog
            {
                Title = $"Download — {ProjectFileCategory.GetDisplayLabel(category)} ({code})",
                FileName = name,
                OverwritePrompt = true,
                RestoreDirectory = true
            };
            if (dlg.ShowDialog() != DialogResult.OK) return;

            string dest = dlg.FileName;
            using (LoadingOverlay.BeginScope("Project Manager — Download", $"Downloading '{Path.GetFileName(dest)}'…",
                operationKey: "Project Manager — Downloading Project File"))
            {
                Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(file.FileId, dest, makeReadOnly: false)).GetAwaiter().GetResult();
            }
            SheetOperations.ShowStatusConfirmation($"Downloaded '{Path.GetFileName(dest)}'.");
            return;
        }

        // Several files: let the user choose which to download from the preview dialog.
        int latest;
        using (var dlg = new ProjectFilesPreviewDialog(code, category, documentDate))
        {
            dlg.ShowDialog();
            latest = dlg.LatestFileCount;
        }
        if (latest >= 0) SyncCount(code, category, table, sheetName, latest, documentDate);
    }
}
