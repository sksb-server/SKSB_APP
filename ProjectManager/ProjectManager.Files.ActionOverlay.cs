namespace SKSB_App.ProjectManager;

using System.Runtime.InteropServices;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// FLOATING "Upload" / "Preview" ACTION BUTTON OVER FILE-VAULT CELLS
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

    private static OverlayForm? _host;
    private static Button? _button;
    private static System.Windows.Forms.Timer? _timer;
    private static bool _isVisible;
    private static bool _isBusy;

    // Context of the cell the overlay is currently attached to.
    private static string _projectCode = string.Empty;
    private static string _category = string.Empty;
    private static string _tableName = string.Empty;
    private static string _sheetName = string.Empty;
    private static DateOnly? _rowDate;
    private const string SummaryTable = "ProjectSummaryTable";

    private const int GWL_HWNDPARENT = -8;
    private const uint SWP_NOSIZE = 0x0001, SWP_NOMOVE = 0x0002, SWP_NOZORDER = 0x0004, SWP_NOACTIVATE = 0x0010, SWP_SHOWWINDOW = 0x0040, SWP_HIDEWINDOW = 0x0080;
    private const int WM_MOUSEACTIVATE = 0x0021, MA_NOACTIVATE = 3;
    private static readonly IntPtr HWND_TOP = new(0);

    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hWnd);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")] private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int idx, IntPtr v);
    [DllImport("user32.dll", EntryPoint = "SetWindowLong")] private static extern int SetWindowLong32(IntPtr hWnd, int idx, int v);

    private static IntPtr SetOwner(IntPtr hWnd, IntPtr owner)
        => IntPtr.Size == 8 ? SetWindowLongPtr64(hWnd, GWL_HWNDPARENT, owner) : new IntPtr(SetWindowLong32(hWnd, GWL_HWNDPARENT, owner.ToInt32()));

    private sealed class OverlayForm : Form
    {
        public OverlayForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
        }
        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ExStyle |= 0x00000080; // WS_EX_TOOLWINDOW
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
                return cp;
            }
        }
        protected override bool ShowWithoutActivation => true;
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_MOUSEACTIVATE) { m.Result = new IntPtr(MA_NOACTIVATE); return; }
            base.WndProc(ref m);
        }
    }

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

        try { _timer?.Stop(); _timer?.Dispose(); } catch { }
        _timer = null;
        try { _host?.Dispose(); } catch { }
        _host = null;
        _button = null;
        _isVisible = false;
    }

    // =========================================================================
    // 2. EVENT HANDLERS
    // =========================================================================
    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        try
        {
            if (_isBusy) return;
            if (!TryResolveFileCell(target, out string table, out string code, out string category, out string sheetName, out DateOnly? rowDate))
            {
                Hide();
                return;
            }
            Show(target, table, code, category, sheetName, rowDate);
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
            if (!TryResolveFileCell(target, out string table, out string code, out string category, out string sheetName, out DateOnly? rowDate)) return;
            cancel = true;
            Hide();
            QueueAction(code, category, table, sheetName, rowDate);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ProjectFiles] Overlay double-click failed: {ex.Message}");
        }
    }

    /// <summary>True when <paramref name="target"/> is one data-body cell in a file column with a non-empty Project Code.</summary>
    private static bool TryResolveFileCell(dynamic target, out string table, out string code, out string category, out string sheetName, out DateOnly? rowDate)
    {
        table = code = category = sheetName = string.Empty;
        rowDate = null;
        if ((int)target.Cells.Count != 1) return false;

        dynamic lo;
        try { lo = target.ListObject; } catch { return false; }
        if (lo == null) return false;
        string name = (string)lo.Name;
        bool isSummary = name.Equals(SummaryTable, StringComparison.OrdinalIgnoreCase);
        if (!isSummary && !FileTables.Contains(name, StringComparer.OrdinalIgnoreCase)) return false;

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

        // Claim Receipts live on the summary table only; the project tables keep one-time files.
        bool isClaim = category == ProjectFileCategory.ClaimReceipt;
        if (isSummary != isClaim) return false;

        // Locate the Project Code / Date column.
        object? headerRaw = lo.HeaderRowRange.Value2;
        if (headerRaw is not object[,] headers) return false;
        int hl = headers.GetLowerBound(1), hu = headers.GetUpperBound(1);
        int codeIdx = -1, dateIdx = -1;
        for (int c = hl; c <= hu; c++)
        {
            string h = (Convert.ToString(headers[headers.GetLowerBound(0), c]) ?? string.Empty).Trim();
            if (h.Equals(ProjectFilesCoordinator.ProjectCodeHeader, StringComparison.OrdinalIgnoreCase)) codeIdx = c - hl + 1;
            else if (h.Equals("Date", StringComparison.OrdinalIgnoreCase) && dateIdx < 0) dateIdx = c - hl + 1;
        }

        if (isSummary)
        {
            if (dateIdx < 0) return false;
            string raw = Convert.ToString(target.Worksheet.Range["A2"].Value2) ?? string.Empty;
            int sep = raw.IndexOf(" — ", StringComparison.Ordinal);
            if (sep >= 0) raw = raw[..sep];
            code = raw.Trim().ToUpperInvariant();
            if (code.Length == 0) return false;
            object? dateRaw = range.Cells[rowIdx, dateIdx].Value2;
            if (!ProjectFilesCoordinator.TryParseDate(dateRaw, out DateOnly d)) return false;
            rowDate = d;
        }
        else
        {
            if (codeIdx < 0) return false;
            code = (Convert.ToString(range.Cells[rowIdx, codeIdx].Value2) ?? string.Empty).Trim().ToUpperInvariant();
            if (code.Length == 0) return false;
        }

        table = name;
        sheetName = (string)target.Worksheet.Name;
        return true;
    }

    // =========================================================================
    // 3. OVERLAY RENDERING
    // =========================================================================
    private static void EnsureHost()
    {
        if (_host != null && !_host.IsDisposed) return;
        _host = new OverlayForm { BackColor = Color.White };
        _button = new Button
        {
            Dock = DockStyle.Fill,
            FlatStyle = FlatStyle.Flat,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            Cursor = Cursors.Hand,
            Margin = Padding.Empty,
            Padding = Padding.Empty,
            UseVisualStyleBackColor = false
        };
        _button.FlatAppearance.BorderSize = 0;
        _button.Click += (_, _) =>
        {
            string code = _projectCode, cat = _category, table = _tableName, sheet = _sheetName;
            DateOnly? date = _rowDate;
            Hide();
            QueueAction(code, cat, table, sheet, date);
        };
        _host.Controls.Add(_button);
    }

    private static void Show(dynamic target, string table, string code, string category, string sheetName, DateOnly? rowDate)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        if (xlApp.WindowState == -4140) { Hide(); return; }

        EnsureHost();
        int count = rowDate.HasValue
            ? ProjectFilesCoordinator.GetDateCount(code, category, rowDate.Value)
            : ProjectFilesCoordinator.GetCount(code, category);
        bool pending = !rowDate.HasValue && ProjectFilesCoordinator.HasPendingUpload(code, category);

        string text; Color back;
        if (count == 0 && pending) { text = "Pending Save"; back = Color.FromArgb(0xB4, 0x53, 0x09); }
        else if (count == 0) { text = "Upload"; back = Color.FromArgb(0x25, 0x63, 0xEB); }
        else { text = count > 1 ? $"Preview ({count})" : "Preview"; back = Color.FromArgb(0x0F, 0x76, 0x6E); }

        _projectCode = code; _category = category; _tableName = table; _sheetName = sheetName; _rowDate = rowDate;
        _button!.Text = text;
        _button.BackColor = back;
        _button.FlatAppearance.MouseOverBackColor = ControlPaint.Light(back, 0.15f);
        _button.FlatAppearance.MouseDownBackColor = ControlPaint.Dark(back, 0.1f);

        dynamic cell = target.Cells[1, 1];
        dynamic window = xlApp.ActiveWindow;
        dynamic pane = ResolvePane(window, (int)cell.Row, (int)cell.Column);
        int left = pane.PointsToScreenPixelsX((double)cell.Left);
        int right = pane.PointsToScreenPixelsX((double)cell.Left + (double)cell.Width);
        int top = pane.PointsToScreenPixelsY((double)cell.Top);
        int bottom = pane.PointsToScreenPixelsY((double)cell.Top + (double)cell.Height);

        var screen = SystemInformation.VirtualScreen;
        if (right <= screen.Left || bottom <= screen.Top || left >= screen.Right || top >= screen.Bottom) { Hide(); return; }

        IntPtr excelHwnd = Arrow.GetExcelHwnd(xlApp);
        double dpi = 1.0;
        try { uint d = excelHwnd == IntPtr.Zero ? 0 : GetDpiForWindow(excelHwnd); if (d != 0) dpi = d / 96.0; } catch { }
        int inset = Math.Max(1, (int)Math.Round(2 * dpi));
        int x = left + inset, y = top + inset;
        int w = Math.Max(24, right - left - inset * 2), h = Math.Max(14, bottom - top - inset * 2);

        if (!_host!.Visible) _host.Show();
        if (excelHwnd != IntPtr.Zero) SetOwner(_host.Handle, excelHwnd);
        SetWindowPos(_host.Handle, HWND_TOP, x, y, w, h, SWP_SHOWWINDOW | SWP_NOACTIVATE);
        _isVisible = true;
        _button.Invalidate();
        EnsureTimer();
    }

    private static dynamic ResolvePane(dynamic window, int row, int col)
    {
        try
        {
            int panes = (int)window.Panes.Count;
            if (panes > 1)
            {
                for (int i = 1; i <= panes; i++)
                {
                    try
                    {
                        dynamic p = window.Panes[i];
                        dynamic vr = p.VisibleRange;
                        int r1 = (int)vr.Row, c1 = (int)vr.Column;
                        if (row >= r1 && row <= r1 + (int)vr.Rows.Count - 1 && col >= c1 && col <= c1 + (int)vr.Columns.Count - 1) return p;
                    }
                    catch { }
                }
            }
        }
        catch { }
        return window.ActivePane;
    }

    private static void EnsureTimer()
    {
        if (_timer == null)
        {
            _timer = new System.Windows.Forms.Timer { Interval = 250 };
            _timer.Tick += (_, _) =>
            {
                if (!_isVisible) { _timer?.Stop(); return; }
                try
                {
                    // Hide when another application owns the foreground.
                    IntPtr fg = GetForegroundWindow();
                    if (fg == IntPtr.Zero) { Hide(); return; }
                    GetWindowThreadProcessId(fg, out uint pid);
                    if (pid != (uint)Environment.ProcessId) Hide();
                }
                catch { Hide(); }
            };
        }
        if (!_timer.Enabled) _timer.Start();
    }

    private static void Hide()
    {
        try { _timer?.Stop(); } catch { }
        if (!_isVisible) return;
        _isVisible = false;
        var host = _host;
        if (host == null || host.IsDisposed || !host.IsHandleCreated) return;
        try
        {
            SetOwner(host.Handle, IntPtr.Zero);
            SetWindowPos(host.Handle, IntPtr.Zero, 0, 0, 0, 0, SWP_HIDEWINDOW | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
            host.Visible = false;
        }
        catch { }
    }

    // =========================================================================
    // 4. ACTIONS (always on the Excel macro thread)
    // =========================================================================
    private static void QueueAction(string code, string category, string table, string sheetName, DateOnly? rowDate)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            if (_isBusy) return;
            _isBusy = true;
            try
            {
                int count = rowDate.HasValue
                    ? ProjectFilesCoordinator.GetDateCount(code, category, rowDate.Value)
                    : ProjectFilesCoordinator.GetCount(code, category);
                if (!rowDate.HasValue && count == 0 && ProjectFilesCoordinator.HasPendingUpload(code, category))
                {
                    MessageBox.Show(
                        $"The project letter for '{code}' was imported from a PDF and will be uploaded automatically when you click 'Save to System'.",
                        "Pending Upload", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (count == 0) RunDirectUpload(code, category, table, sheetName, rowDate);
                else RunPreviewDialog(code, category, table, sheetName, rowDate);
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Error($"[ProjectFiles] Action failed for '{code}'", root);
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
        MessageBox.Show("The file server is unavailable (Offline Mode). Project files can only be uploaded or previewed while online.",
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

    private static void RunDirectUpload(string code, string category, string table, string sheetName, DateOnly? rowDate)
    {
        if (!CheckOnline()) return;
        if (!ServerSyncCommands.IsSavedProjectCode(code))
        {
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
                    Task.Run(() => ProjectFileClient.UploadFileAsync(code, category, path, documentDate: rowDate)).GetAwaiter().GetResult();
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
            var ws = ResolveSheet(sheetName);
            if (rowDate.HasValue)
            {
                ProjectFilesCoordinator.IncrementDateCount(code, category, rowDate.Value, ok);
                if (ws != null) ProjectFilesCoordinator.UpdateSummaryRowCellLabel(ws, table, rowDate.Value, code, category);
            }
            else
            {
                ProjectFilesCoordinator.IncrementLocalCount(code, category, ok);
                if (ws != null) ProjectFilesCoordinator.UpdateSingleRowCellLabel(ws, table, code, category);
            }
        }
        if (errors.Count > 0)
        {
            MessageBox.Show($"{errors.Count} file(s) failed to upload:\n\n{string.Join("\n", errors)}",
                "Project Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static void RunPreviewDialog(string code, string category, string table, string sheetName, DateOnly? rowDate)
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
        using (var dlg = new ProjectFilesPreviewDialog(code, category, rowDate))
        {
            dlg.ShowDialog();
            latest = dlg.LatestFileCount;
        }

        if (latest >= 0)
        {
            var ws = ResolveSheet(sheetName);
            if (rowDate.HasValue)
            {
                ProjectFilesCoordinator.SetDateCount(code, category, rowDate.Value, latest);
                if (ws != null) ProjectFilesCoordinator.UpdateSummaryRowCellLabel(ws, table, rowDate.Value, code, category);
            }
            else
            {
                ProjectFilesCoordinator.SetCount(code, category, latest);
                if (ws != null) ProjectFilesCoordinator.UpdateSingleRowCellLabel(ws, table, code, category);
            }
        }
    }
}
