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
            if (!TryResolveFileCell(target, out string table, out string code, out string category, out string sheetName))
            {
                Hide();
                return;
            }
            Show(target, table, code, category, sheetName);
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
            if (!TryResolveFileCell(target, out string table, out string code, out string category, out string sheetName)) return;
            cancel = true;
            Hide();
            QueueAction(code, category, table, sheetName);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    /// <summary>True when <paramref name="target"/> is one data-body cell in a file column with a non-empty Project Code.</summary>
    private static bool TryResolveFileCell(dynamic target, out string table, out string code, out string category, out string sheetName)
    {
        table = code = category = sheetName = string.Empty;
        if ((int)target.Cells.Count != 1) return false;

        dynamic? lo;
        try { lo = target.ListObject; } catch { lo = null; }
        string name = lo == null ? string.Empty : (string)lo.Name;
        if (lo == null || !FileTables.Contains(name, StringComparer.OrdinalIgnoreCase))
        {
            // Project Summary file bar (A5:C5).
            try
            {
                string wsName = (string)target.Worksheet.Name;
                if (!SheetMapper.IsSummarySheet(wsName)) return false;
                if (!SheetMapper.TryGetSummaryFileCategory((int)target.Row, (int)target.Column, out category)) return false;
                code = SheetMapper.GetSummarySelectedProjectCode(target.Worksheet);
                if (code.Length == 0) return false;
                table = string.Empty;
                sheetName = wsName;
                return true;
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
        code = (Convert.ToString(range.Cells[rowIdx, codeIdx].Value2) ?? string.Empty).Trim().ToUpperInvariant();
        if (code.Length == 0) return false;

        table = name;
        sheetName = (string)target.Worksheet.Name;
        return true;
    }

    // =========================================================================
    // 3. QUICK ACTION BAR
    // =========================================================================
    private static void Hide() => _bar?.Hide();

    private static void Show(dynamic target, string table, string code, string category, string sheetName)
    {
        _bar ??= new FileActionBarOverlay();
        int count = ProjectFilesCoordinator.GetCount(code, category);
        bool pending = ProjectFilesCoordinator.HasPendingUpload(code, category);

        ActionBarButton[] buttons;
        int minWidthDip;
        if (AuthContext.IsCurrentWorkbookReadOnly)
        {
            if (count == 0) { Hide(); return; }
            buttons = new[]
            {
                new ActionBarButton(count > 1 ? $"▸ Preview ({count})" : "▸ Preview", Teal,
                    () => QueuePreview(code, category, table, sheetName), 44f, "Preview files"),
                new ActionBarButton("↓ Download", Slate,
                    () => QueueDownload(code, category, table, sheetName), 32f, "Download file")
            };
            minWidthDip = 170;
        }
        else if (count == 0 && pending)
        {
            buttons = new[] { new ActionBarButton("◷ Pending Save", Amber, () => QueueAction(code, category, table, sheetName)) };
            minWidthDip = 120;
        }
        else if (count == 0)
        {
            buttons = new[] { new ActionBarButton("↑ Upload", Blue, () => QueueUpload(code, category, table, sheetName)) };
            minWidthDip = 96;
        }
        else
        {
            buttons = new[]
            {
                new ActionBarButton(count > 1 ? $"▸ Preview ({count})" : "▸ Preview", Teal,
                    () => QueuePreview(code, category, table, sheetName), 44f, "Preview files"),
                new ActionBarButton("↓ Download", Slate,
                    () => QueueDownload(code, category, table, sheetName), 32f, "Download file"),
                new ActionBarButton("+ Upload", Blue,
                    () => QueueUpload(code, category, table, sheetName), 24f, "Upload more files")
            };
            minWidthDip = 225;
        }
        _bar.Show(target, buttons, minWidthDip);
    }

    // =========================================================================
    // 4. ACTIONS (always on the Excel macro thread)
    // =========================================================================
    /// <summary>Primary (double-click) action: Pending info / Upload / Preview.</summary>
    private static void QueueAction(string code, string category, string table, string sheetName)
    {
        RunQueued(code, () =>
        {
            int count = ProjectFilesCoordinator.GetCount(code, category);
            if (count == 0 && AuthContext.IsCurrentWorkbookReadOnly) return;
            if (count == 0 &&ProjectFilesCoordinator.HasPendingUpload(code, category))
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(
                    $"The project letter for '{code}' was imported from a PDF and will be uploaded automatically when you click 'Save to System'.",
                    "Pending Upload", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else if (count == 0) RunDirectUpload(code, category, table, sheetName);
            else RunPreviewDialog(code, category, table, sheetName);
        });
    }

    private static void QueuePreview(string code, string category, string table, string sheetName)
        => RunQueued(code, () => RunPreviewDialog(code, category, table, sheetName));

    private static void QueueDownload(string code, string category, string table, string sheetName)
        => RunQueued(code, () => RunDirectDownload(code, category, table, sheetName));

    private static void QueueUpload(string code, string category, string table, string sheetName)
        => RunQueued(code, () =>
        {
            if (AuthContext.IsCurrentWorkbookReadOnly) return;
            RunDirectUpload(code, category, table, sheetName);
        });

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
        ProjectFileCategory.Letter => "PDF Files (*.pdf)|*.pdf|All Files (*.*)|*.*",
        ProjectFileCategory.ClaimReceipt => "Images and PDFs|*.jpg;*.jpeg;*.png;*.pdf|PDF Files (*.pdf)|*.pdf|Image Files|*.jpg;*.jpeg;*.png|All Files (*.*)|*.*",
        ProjectFileCategory.Report => "Excel Files|*.xlsx;*.xlsm;*.xls|PDF Files (*.pdf)|*.pdf|All Files (*.*)|*.*",
        _ => "All Files (*.*)|*.*"
    };

    private static void SyncCount(string code, string category, string table, string sheetName, int count)
    {
        ProjectFilesCoordinator.SetCount(code, category, count);
        ProjectFilesCoordinator.UpdateFileCellLabelsAcrossWorkbook(ResolveActiveWorkbook(), code, category);
    }

    private static object? ResolveActiveWorkbook()
    {
        try { dynamic xlApp = ExcelDnaUtil.Application; return (object?)xlApp.ActiveWorkbook; }
        catch { return null; }
    }

    private static void RunDirectUpload(string code, string category, string table, string sheetName)
    {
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
                    Task.Run(() => ProjectFileClient.UploadFileAsync(code, category, path, documentDate: null)).GetAwaiter().GetResult();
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
            ProjectFilesCoordinator.IncrementLocalCount(code, category, ok);
            ProjectFilesCoordinator.UpdateFileCellLabelsAcrossWorkbook(ResolveActiveWorkbook(), code, category);
        }
        if (errors.Count > 0)
        {
            MessageBox.Show($"{errors.Count} file(s) failed to upload:\n\n{string.Join("\n", errors)}",
                "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static void RunPreviewDialog(string code, string category, string table, string sheetName)
    {
        if (!CheckOnline()) return;
        SheetOperations.UnfreezeForModal();

        if (category == ProjectFileCategory.ClaimReceipt || category == ProjectFileCategory.Other)
        {
            try
            {
                var link = Task.Run(() => ProjectFileClient.GetFolderLinkAsync(code, category)).GetAwaiter().GetResult();
                if (link != null && !string.IsNullOrWhiteSpace(link.OneDriveUrl))
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(link.OneDriveUrl) { UseShellExecute = true });
                    return;
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[ProjectFiles] OneDrive folder open failed, using preview dialog: {ex.Message}");
            }
        }

        int latest;
        using (var dlg = new ProjectFilesPreviewDialog(code, category, null))
        {
            dlg.ShowDialog();
            latest = dlg.LatestFileCount;
        }

        if (latest >= 0) SyncCount(code, category, table, sheetName,latest);
    }

    private static void RunDirectDownload(string code, string category, string table, string sheetName)
    {
        if (!CheckOnline()) return;
        SheetOperations.UnfreezeForModal();

        List<ProjectFileRecord> files;
        using (LoadingOverlay.BeginScope("Project Manager — Download", $"Looking up files for {code}…",
            operationKey: "Project Manager — Listing Project Files"))
        {
            files = Task.Run(() => ProjectFileClient.ListFilesAsync(code, category, null)).GetAwaiter().GetResult();
        }

        if (files.Count == 0)
        {
            SyncCount(code, category, table, sheetName,0);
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
        using (var dlg = new ProjectFilesPreviewDialog(code, category, null))
        {
            dlg.ShowDialog();
            latest = dlg.LatestFileCount;
        }
        if (latest >= 0) SyncCount(code, category, table, sheetName,latest);
    }
}
