namespace SKSB_App.ProjectManager;

using System.Diagnostics;
using SKSB_App.Core.Bootstrap.Environment;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Files;

// =========================================================================
// PROJECT FILE VAULT PREVIEW DIALOG (no delete; PDFs read-only, Excel editable via Report Generator)
// =========================================================================
internal sealed class ProjectFilesPreviewDialog : Form
{
    private readonly string _projectCode;
    private readonly string _category;
    private readonly DataGridView _grid = new();
    private readonly Button _btnOpen = new();
    private readonly Button _btnSaveEdits = new();
    private readonly Button _btnDownload = new();
    private readonly Button _btnUpload = new();
    private readonly Button _btnOneDrive = new();
    private readonly Button _btnClose = new();
    private List<ProjectFileRecord> _files = new();
    // fileId -> local editable copy opened from this dialog.
    private readonly Dictionary<long, string> _editCopies = new();

    /// <summary>Number of files in this category after the last successful load (-1 if never loaded).</summary>
    public int LatestFileCount { get; private set; } = -1;
    public int UploadedCount { get; private set; }

    private readonly DateOnly? _documentDate;

    public ProjectFilesPreviewDialog(string projectCode, string category, DateOnly? documentDate = null)
    {
        _projectCode = projectCode;
        _category = category;
        _documentDate = documentDate;

        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "Project Files";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(760, 480);
        Size = new Size(900, 540);
        AllowDrop = true;
        Font = new Font("Segoe UI", 9f);
        BackColor = Color.White;
        ShowInTaskbar = false;

        var header = new Label
        {
            Text = documentDate.HasValue
                ? $"{ProjectFileCategory.GetDisplayLabel(category)} — {projectCode} ({documentDate.Value:dd MMM yyyy})"
                : $"{ProjectFileCategory.GetDisplayLabel(category)} — {projectCode}",
            Font = new Font("Segoe UI", 13f, FontStyle.Bold),
            Dock = DockStyle.Top,
            Height = 34,
            Padding = new Padding(12, 8, 0, 0)
        };
        var subtitle = new Label
        {
            Text = "PDFs open read-only. Excel files open in Report Generator for editing. File deletion is disabled.",
            ForeColor = Color.FromArgb(100, 100, 110),
            Dock = DockStyle.Top,
            Height = 26,
            Padding = new Padding(12, 2, 0, 0)
        };

        _grid.Dock = DockStyle.Fill;
        _grid.ReadOnly = true;
        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToDeleteRows = false;
        _grid.AllowUserToResizeRows = false;
        _grid.MultiSelect = false;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.RowHeadersVisible = false;
        _grid.BackgroundColor = Color.White;
        _grid.BorderStyle = BorderStyle.None;
        _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        _grid.EnableHeadersVisualStyles = false;
        _grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
        _grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _grid.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
        foreach (var (name, weight) in new[] { ("File Name", 34f), ("Type", 14f), ("Size", 9f), ("Source", 10f), ("Uploaded By", 13f), ("Last Updated", 18f) })
            _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = name, Name = name, FillWeight = weight });
        _grid.SelectionChanged += (_, _) => UpdateButtons();
        _grid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0) _btnOpen.PerformClick(); };

        var bar = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 52,
            FlowDirection = FlowDirection.LeftToRight,
            Padding = new Padding(10, 8, 10, 8),
            BackColor = Color.FromArgb(248, 250, 252),
            WrapContents = false
        };
        StyleButton(_btnOpen, "Preview (Read-Only)", 190, Color.FromArgb(0x0F, 0x76, 0x6E), Color.White);
        StyleButton(_btnSaveEdits, "Save Edits to Server", 170, Color.FromArgb(0x25, 0x63, 0xEB), Color.White);
        StyleButton(_btnDownload, "Download / Save As...", 160, Color.White, Color.Black);
        StyleButton(_btnUpload, "Upload More...", 120, Color.White, Color.Black);
        StyleButton(_btnOneDrive, "Open in OneDrive", 135, Color.White, Color.Black);
        StyleButton(_btnClose, "Close", 80, Color.White, Color.Black);
        _btnOneDrive.Click += (_, _) => OpenOneDrive();
        _btnSaveEdits.Visible = false;
        _btnOpen.Click += (_, _) => OpenSelected();
        _btnSaveEdits.Click += (_, _) => SaveEdits();
        _btnDownload.Click += (_, _) => DownloadSelected();
        _btnUpload.Click += (_, _) => UploadMore();
        _btnClose.Click += (_, _) => Close();
        bar.Controls.AddRange(new Control[] { _btnOpen, _btnSaveEdits, _btnDownload, _btnUpload, _btnOneDrive, _btnClose });

        Controls.Add(_grid);
        Controls.Add(bar);
        Controls.Add(subtitle);
        Controls.Add(header);

        DragEnter += (_, e) => e.Effect = e.Data?.GetDataPresent(DataFormats.FileDrop) == true ? DragDropEffects.Copy : DragDropEffects.None;
        DragDrop += (_, e) =>
        {
            if (!AuthContext.IsCurrentWorkbookReadOnly && e.Data?.GetData(DataFormats.FileDrop) is string[] paths) UploadPaths(paths.Where(File.Exists).ToArray());
        };
        Shown += (_, _) => LoadFiles();
    }

    private static void StyleButton(Button b, string text, int width, Color back, Color fore)
    {
        b.Text = text;
        b.Size = new Size(width, 34);
        b.FlatStyle = FlatStyle.Flat;
        b.BackColor = back;
        b.ForeColor = fore;
        b.UseVisualStyleBackColor = false;
        b.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
        b.Margin = new Padding(0, 0, 8, 0);
    }

    // =========================================================================
    // DATA
    // =========================================================================
    private ProjectFileRecord? Selected
        => _grid.CurrentRow is { Index: >= 0 } row && row.Index < _files.Count ? _files[row.Index] : null;

    private void LoadFiles()
    {
        try
        {
            UseWaitCursor = true;
            _files = Task.Run(() => ProjectFileClient.ListFilesAsync(_projectCode, _category, _documentDate)).GetAwaiter().GetResult();
            LatestFileCount = _files.Count;
        }
        catch (Exception ex)
        {
            ShowError("Could not load the file list", ex);
        }
        finally { UseWaitCursor = false; }

        _grid.Rows.Clear();
        foreach (var f in _files)
        {
            string type = ProjectFileRecord.IsExcelFile(f.DisplayName) ? "Excel (Editable)"
                : ProjectFileRecord.IsPdfFile(f.DisplayName) ? "PDF (Read-Only)"
                : ProjectFileRecord.IsWordFile(f.DisplayName) ? "Word (Read-Only)" : "File";
            DateTime updated = DateTime.SpecifyKind(f.UpdatedAt == default ? f.UploadedAt : f.UpdatedAt, DateTimeKind.Utc).ToLocalTime();
            _grid.Rows.Add(f.DisplayName, type, ProjectFileRecord.FormatFileSize(f.FileSize), f.Source, f.UploadedBy, updated.ToString("yyyy-MM-dd HH:mm"));
        }
        if (_grid.Rows.Count > 0) _grid.Rows[0].Selected = true;
        UpdateButtons();
    }

    private void UpdateButtons()
    {
        var sel = Selected;
        bool has = sel != null;
        bool excel = has && ProjectFileRecord.IsExcelFile(sel!.DisplayName);
        _btnOpen.Enabled = has;
        _btnDownload.Enabled = has;
        _btnOpen.Text = excel ? "Edit in Report Generator" : "Preview (Read-Only)";
        bool readOnly = AuthContext.IsCurrentWorkbookReadOnly;
        _btnSaveEdits.Visible = !readOnly && _editCopies.Count > 0;
        _btnSaveEdits.Enabled = !readOnly && _editCopies.Count > 0;
        _btnUpload.Visible = !readOnly;
        _btnUpload.Enabled = !readOnly;
    }

    // =========================================================================
    // ACTIONS
    // =========================================================================
    private static string AppDataRoot => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App");

    private static string SafeName(string name)
        => string.Concat(name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));

    private void OpenSelected()
    {
        var f = Selected;
        if (f == null) return;
        try
        {
            UseWaitCursor = true;
            if (ProjectFileRecord.IsExcelFile(f.DisplayName))
            {
                string path = Path.Combine(AppDataRoot, "FileEdit", SafeName(_projectCode), f.FileId.ToString(), SafeName(f.DisplayName));
                if (File.Exists(path) && _editCopies.ContainsKey(f.FileId))
                {
                    var choice = MessageBox.Show(this,
                        "A local edit copy is already open from this dialog.\n\nYes = re-download the server version (discards unsaved local edits)\nNo = reopen the existing local copy\nCancel = do nothing",
                        "Edit Copy Exists", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                    if (choice == DialogResult.Cancel) return;
                    if (choice == DialogResult.Yes) Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(f.FileId, path)).GetAwaiter().GetResult();
                }
                else
                {
                    Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(f.FileId, path)).GetAwaiter().GetResult();
                }
                _editCopies[f.FileId] = path;
                LaunchExcelWithReportGenerator(path);
                UpdateButtons();
            }
            else
            {
                string path = Path.Combine(AppDataRoot, "FileCache", SafeName(_projectCode), $"{f.FileId}_{SafeName(f.DisplayName)}");
                Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(f.FileId, path, makeReadOnly: true)).GetAwaiter().GetResult();
                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            }
        }
        catch (Exception ex) { ShowError($"Could not open '{f.DisplayName}'", ex); }
        finally { UseWaitCursor = false; }
    }

    private void SaveEdits()
    {
        var sel = Selected;
        long fileId;
        if (sel != null && _editCopies.ContainsKey(sel.FileId)) fileId = sel.FileId;
        else if (_editCopies.Count == 1) fileId = _editCopies.Keys.First();
        else
        {
            MessageBox.Show(this, "Select the Excel file whose edits you want to save.", "Save Edits to Server", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string localPath = _editCopies[fileId];
        string fileName = Path.GetFileName(localPath);
        try
        {
            if (!File.Exists(localPath))
            {
                MessageBox.Show(this, $"The local copy of '{fileName}' no longer exists.", "Save Edits to Server", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _editCopies.Remove(fileId);
                UpdateButtons();
                return;
            }

            try
            {
                using var probe = File.Open(localPath, FileMode.Open, FileAccess.Read, FileShare.None);
            }
            catch (IOException)
            {
                MessageBox.Show(this, $"Please save and close '{fileName}' in Excel first, then click 'Save Edits to Server'.",
                    "Save Edits to Server", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            UseWaitCursor = true;
            Task.Run(() => ProjectFileClient.UpdateFileContentAsync(fileId, localPath)).GetAwaiter().GetResult();
            _editCopies.Remove(fileId);
            LoadFiles();
            MessageBox.Show(this, $"'{fileName}' was saved to the server.", "Save Edits to Server", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) { ShowError("Could not save edits to the server", ex); }
        finally { UseWaitCursor = false; }
    }

    private void DownloadSelected()
    {
        var f = Selected;
        if (f == null) return;
        using var dlg = new SaveFileDialog { FileName = f.DisplayName, Title = "Download / Save As", OverwritePrompt = true };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            UseWaitCursor = true;
            Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(f.FileId, dlg.FileName)).GetAwaiter().GetResult();
        }
        catch (Exception ex) { ShowError($"Could not download '{f.DisplayName}'", ex); }
        finally { UseWaitCursor = false; }
    }

    private void UploadMore()
    {
        using var dlg = new OpenFileDialog
        {
            Title = $"Upload More — {ProjectFileCategory.GetDisplayLabel(_category)}",
            Multiselect = true,
            CheckFileExists = true,
            RestoreDirectory = true
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        UploadPaths(dlg.FileNames);
    }

    private void UploadPaths(string[] paths)
    {
        if (paths.Length == 0) return;
        var errors = new List<string>();
        try
        {
            UseWaitCursor = true;
            foreach (string p in paths)
            {
                try
                {
                    Task.Run(() => ProjectFileClient.UploadFileAsync(_projectCode, _category == ProjectFileCategory.CombinedClaimsQuery ? ProjectFileCategory.Claim : _category, p, documentDate: _documentDate)).GetAwaiter().GetResult();
                    UploadedCount++;
                }
                catch (Exception ex)
                {
                    var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                    errors.Add($"{Path.GetFileName(p)}: {root.Message}");
                }
            }
        }
        finally { UseWaitCursor = false; }
        LoadFiles();
        if (errors.Count > 0)
            MessageBox.Show(this, $"{errors.Count} file(s) failed to upload:\n\n{string.Join("\n", errors)}", "Upload More", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    private void OpenOneDrive()
    {
        try
        {
            UseWaitCursor = true;
            string uploadCategory = _category == ProjectFileCategory.CombinedClaimsQuery ? ProjectFileCategory.Claim : _category;
            var link = Task.Run(() => ProjectFileClient.GetFolderLinkAsync(_projectCode, uploadCategory)).GetAwaiter().GetResult();
            if (link == null || string.IsNullOrWhiteSpace(link.OneDriveUrl))
                link = Task.Run(() => ProjectFileClient.GetFolderLinkAsync(_projectCode, null)).GetAwaiter().GetResult();

            if (link == null || string.IsNullOrWhiteSpace(link.OneDriveUrl))
            {
                MessageBox.Show(this, "The OneDrive folder is unavailable (offline or not synced yet). Please try again later.",
                    "Open in OneDrive", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            Process.Start(new ProcessStartInfo(link.OneDriveUrl) { UseShellExecute = true });
        }
        catch (Exception ex) { ShowError("Could not open OneDrive", ex); }
        finally { UseWaitCursor = false; }
    }

    private void ShowError(string message, Exception ex)
    {
        var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
        AppLogger.Error($"[ProjectFiles] {message}", root);
        MessageBox.Show(this, $"{message}.\n\n{root.Message}", "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    // =========================================================================
    // EXCEL / REPORT GENERATOR LAUNCH
    // =========================================================================
    private static void LaunchExcelWithReportGenerator(string localExcelPath)
    {
        string excelPath = string.IsNullOrWhiteSpace(ExcelRegistry.ExcelPath) ? "excel.exe" : ExcelRegistry.ExcelPath;

        string[] candidates =
        {
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "AddIns", "PhotoReportAddIn.xll"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App", "AddIns",
                ExcelRegistry.OfficeBitness == Bitness.Win32 ? "Report_Generator-AddIn-packed.xll" : "Report_Generator-AddIn64-packed.xll")
        };
        string? xll = candidates.FirstOrDefault(File.Exists);

        string args = xll != null ? $"/x \"{localExcelPath}\" \"{xll}\"" : $"/x \"{localExcelPath}\"";
        Process.Start(new ProcessStartInfo { FileName = excelPath, Arguments = args, UseShellExecute = true });
    }
}
