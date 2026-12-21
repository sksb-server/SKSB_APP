namespace SKSB_App.ScheduleManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.FileTree;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.ThumbprintSync;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>
/// Attendance Entries "Photo / Proof" support: server metadata cache (Telegram AI verification JSON), proof path
/// resolution, cell styling, manual proof upload, row helpers and the per-cell dropdown.
/// </summary>
internal static class ScheduleFilesCoordinator
{
    public const string ProofHeader = "Photo / Proof";
    public const string LegacyProofHeader = "WhatsApp Picture";
    public const string AttachLabel = "↑ Attach";
    public const string ReviewStatusHeader = "Review Status";
    /// <summary>Legacy boolean column on old .xltx workbooks (fallback when "Review Status" is absent).</summary>
    public const string ApprovedHeader = "Is Approved";
    public const string OverrideReasonHeader = "Override Reason";
    internal const string ProofFileFilter = "Images / PDF|*.jpg;*.jpeg;*.png;*.webp;*.bmp;*.pdf";

    private const string ActionView = "proof:view";
    private const string ActionUpload = "proof:upload";
    private const string ActionApprove = "proof:approve";
    private const string ActionUnapprove = "proof:unapprove";
    private const string ActionReject = "proof:reject";

    private static readonly string[] ProofExtensions = { ".jpg", ".jpeg", ".png", ".webp", ".bmp", ".pdf" };

    internal static bool IsProofColumnHeader(string? header)
    {
        if (string.IsNullOrWhiteSpace(header)) return false;
        string n = TableMapper.NormalizeHeader(header);
        return string.Equals(n, TableMapper.NormalizeHeader(ProofHeader), StringComparison.OrdinalIgnoreCase)
            || string.Equals(n, TableMapper.NormalizeHeader(LegacyProofHeader), StringComparison.OrdinalIgnoreCase);
    }

    // =========================================================================
    // 1. NATURAL KEY + SERVER METADATA CACHE
    // =========================================================================
    private static readonly object _sync = new();
    private static readonly Dictionary<string, AttendanceEntry> _server = new(StringComparer.Ordinal);

    internal static string EntryKey(DateOnly date, TimeOnly time, long staffId, AttendanceEntryType entryType, AttendanceSource source) =>
        string.Join("|",
            date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
            time.ToString("HH:mm:ss", CultureInfo.InvariantCulture),
            staffId.ToString(CultureInfo.InvariantCulture),
            entryType, source);

    internal static string EntryKey(AttendanceEntry e) => EntryKey(e.Date, e.Time, e.StaffID, e.EntryType, e.Source);

    internal static void RememberServerEntries(IEnumerable<AttendanceEntry> entries)
    {
        lock (_sync)
        {
            foreach (var e in entries ?? Enumerable.Empty<AttendanceEntry>())
            {
                if (e.StaffID <= 0) continue;
                string key = EntryKey(e);
                // Entries re-read from the sheet carry no metadata: never overwrite cached metadata with blanks.
                if (string.IsNullOrWhiteSpace(e.ProofMetadataJson) && e.EntryId <= 0 && _server.ContainsKey(key)) continue;
                if (string.IsNullOrWhiteSpace(e.ProofMetadataJson) && _server.TryGetValue(key, out var old) && !string.IsNullOrWhiteSpace(old.ProofMetadataJson))
                    e.ProofMetadataJson = old.ProofMetadataJson;
                _server[key] = e;
            }
        }
    }

    internal static void RestoreProofMetadata(IEnumerable<AttendanceEntry> entries)
    {
        lock (_sync)
        {
            foreach (var e in entries ?? Enumerable.Empty<AttendanceEntry>())
            {
                if (!string.IsNullOrWhiteSpace(e.ProofMetadataJson) || e.StaffID <= 0) continue;
                if (_server.TryGetValue(EntryKey(e), out var cached))
                {
                    e.ProofMetadataJson = cached.ProofMetadataJson;
                    if (e.EntryId <= 0) e.EntryId = cached.EntryId;
                }
            }
        }
    }

    /// <summary>Server entry with <paramref name="entryId"/> from the metadata cache (null when unknown).</summary>
    internal static AttendanceEntry? TryFindCachedEntryById(long entryId)
    {
        if (entryId <= 0) return null;
        lock (_sync)
            return _server.Values.FirstOrDefault(e => e.EntryId == entryId);
    }

    internal static AttendanceProofMetadata? TryGetMetadata(AttendanceEntry entry)
    {
        var parsed = AttendanceProofMetadata.TryParse(entry.ProofMetadataJson);
        if (parsed != null) return parsed;
        lock (_sync)
            return _server.TryGetValue(EntryKey(entry), out var cached) ? AttendanceProofMetadata.TryParse(cached.ProofMetadataJson) : null;
    }

    // =========================================================================
    // 2. PATH RESOLUTION
    // =========================================================================
    /// <summary>Blank for empty / placeholder; otherwise a File Tree relative path (prefixed with AttendanceProofs/ when needed).</summary>
    internal static string NormalizeProofRelativePath(string? rawValue)
    {
        string v = (rawValue ?? string.Empty).Trim().Replace('\\', '/');
        if (v.Length == 0 || v.Equals(AttachLabel, StringComparison.Ordinal) || v.StartsWith("↑", StringComparison.Ordinal)) return string.Empty;
        v = v.TrimStart('/');
        if (v.StartsWith("AttendanceProofs/", StringComparison.OrdinalIgnoreCase)
            || v.StartsWith("ScheduleSheets/", StringComparison.OrdinalIgnoreCase)) return v;
        return "AttendanceProofs/" + v;
    }

    // =========================================================================
    // 3. CELL STYLING (value stays the raw photo_key so ExtractFromTable keeps round-tripping it)
    // =========================================================================
    internal static FileButtonState ClassifyCellValue(string? text) =>
        string.IsNullOrWhiteSpace(text) ? FileButtonState.Empty : FileButtonState.Preview;

    internal static void StyleProofColumn(dynamic entriesSheet)
    {
        try
        {
            using var _ = SheetOperations.Freeze();
            FileButtonCellStyler.StyleTableColumns(entriesSheet, SheetMapper.EntriesTableName, new[] { ProofHeader, LegacyProofHeader },
                (Func<string, FileButtonState>)ClassifyCellValue);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Style proof column failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 4. MANUAL PROOF UPLOAD
    // =========================================================================
    internal static async Task<string> UploadManualProofAsync(DateOnly date, long staffId, string localFilePath, CancellationToken ct = default)
    {
        if (staffId <= 0) throw new InvalidOperationException("The entry has no Staff ID.");
        if (string.IsNullOrWhiteSpace(localFilePath) || !File.Exists(localFilePath))
            throw new FileNotFoundException("The selected file no longer exists.", localFilePath);
        string ext = Path.GetExtension(localFilePath).ToLowerInvariant();
        if (!ProofExtensions.Contains(ext)) throw new InvalidOperationException("Only image (jpg, png, webp, bmp) or PDF files can be attached as proof.");

        string safeName = new string(Path.GetFileNameWithoutExtension(localFilePath)
            .Select(c => char.IsLetterOrDigit(c) || c is '-' or '_' ? c : '_').ToArray()).Trim('_');
        if (safeName.Length == 0) safeName = "proof";
        if (safeName.Length > 60) safeName = safeName[..60];
        string fileName = $"{staffId}_{DateTime.Now:HHmmssfff}_{safeName}{ext}";
        string targetFolder = $"AttendanceProofs/{date:yyyy}/{date:yyyy-MM}/{date:yyyy-MM-dd}";

        await FileTreeClient.UploadFilesAsync("schedule", new[] { (localFilePath, fileName) },
            targetFolder: targetFolder, autoEvaluate: false, ct: ct).ConfigureAwait(false);
        return $"{date:yyyy}/{date:yyyy-MM}/{date:yyyy-MM-dd}/{fileName}";
    }

    // =========================================================================
    // 5. SHEET ROW HELPERS (Excel macro thread)
    // =========================================================================
    /// <summary>Reads the table row at absolute <paramref name="sheetRow"/>; column outputs are absolute sheet columns (0 when absent).</summary>
    internal static bool TryReadRowAt(object sheetObj, int sheetRow, out AttendanceEntry entry, out int proofColIndex, out int approvedColIndex)
    {
        dynamic entriesSheet = sheetObj;
        entry = new AttendanceEntry();
        proofColIndex = 0;
        approvedColIndex = 0;
        try
        {
            dynamic lo = entriesSheet.ListObjects[SheetMapper.EntriesTableName];
            dynamic? body = lo.DataBodyRange;
            if (body == null) return false;
            int bodyTop = (int)body.Row;
            if (sheetRow < bodyTop || sheetRow >= bodyTop + (int)body.Rows.Count) return false;

            dynamic range = lo.Range;
            int firstCol = (int)range.Column;
            int colCount = (int)range.Columns.Count;
            object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, colCount);
            var headers = new string[colCount];
            bool hasReviewCol = false;
            for (int c = 1; c <= colCount; c++)
            {
                headers[c - 1] = TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty);
                if (IsProofColumnHeader(headers[c - 1]) && proofColIndex == 0) proofColIndex = firstCol + c - 1;
                if (headers[c - 1].Equals(TableMapper.NormalizeHeader(ReviewStatusHeader), StringComparison.OrdinalIgnoreCase)) { approvedColIndex = firstCol + c - 1; hasReviewCol = true; }
                else if (!hasReviewCol && headers[c - 1].Equals(TableMapper.NormalizeHeader(ApprovedHeader), StringComparison.OrdinalIgnoreCase)) approvedColIndex = firstCol + c - 1;
            }

            object rowRange = entriesSheet.Range[entriesSheet.Cells[sheetRow, firstCol], entriesSheet.Cells[sheetRow, firstCol + colCount - 1]];
            object[,] vals = TableMapper.GetRange2DValues(rowRange, 1, colCount);
            object? V(string header)
            {
                string key = TableMapper.NormalizeHeader(header);
                for (int i = 0; i < headers.Length; i++)
                    if (string.Equals(headers[i], key, StringComparison.OrdinalIgnoreCase)) return vals[1, i + 1];
                return null;
            }
            string S(string header) => (V(header)?.ToString() ?? string.Empty).Trim();

            DateOnly date = V("Date") switch
            {
                double d => DateOnly.FromDateTime(DateTime.FromOADate(d)),
                DateTime dt => DateOnly.FromDateTime(dt),
                _ => DateOnly.TryParse(S("Date"), CultureInfo.CurrentCulture, out var pd) ? pd : DateOnly.FromDateTime(DateTime.Today)
            };
            TimeOnly time = V("Time") switch
            {
                double t => TimeOnly.FromTimeSpan(TimeSpan.FromSeconds(Math.Round((t - Math.Floor(t)) * 86400d))),
                DateTime dt => TimeOnly.FromDateTime(dt),
                _ => TimeOnly.TryParse(S("Time"), CultureInfo.CurrentCulture, out var pt) ? pt : TimeOnly.MinValue
            };
            long staffId = V("Staff ID") is double sd ? (long)sd : long.TryParse(S("Staff ID"), NumberStyles.Any, CultureInfo.InvariantCulture, out var sl) ? sl : 0;
            if (!Enum.TryParse<AttendanceEntryType>(S("Entry Type"), true, out var type)) type = AttendanceEntryType.CheckIn;
            if (!Enum.TryParse<AttendanceSource>(S("Source"), true, out var source)) source = AttendanceSource.Manual;
            ReviewStatus review;
            if (hasReviewCol)
            {
                review = Enum.TryParse<ReviewStatus>(S(ReviewStatusHeader).Replace(' ', '_'), true, out var rs) ? rs : ReviewStatus.Approved;
            }
            else
            {
                bool approved = V(ApprovedHeader) switch
                {
                    bool b => b,
                    double d => d != 0,
                    _ => !bool.TryParse(S(ApprovedHeader), out var pb) || pb
                };
                review = ReviewPolicy.FromLegacyApproval(approved);
            }

            entry = new AttendanceEntry
            {
                Date = date,
                Time = time,
                StaffID = staffId,
                StaffName = Roster.NameOf(staffId, S("Staff Name")),
                ProjectID = S("Project ID"),
                EntryType = type,
                Source = source,
                OverrideReason = S("Override Reason"),
                ReviewStatus = review,
                WhatsAppPicture = proofColIndex > 0 ? (V(ProofHeader) ?? V(LegacyProofHeader))?.ToString()?.Trim() ?? string.Empty : string.Empty
            };
            lock (_sync)
            {
                if (_server.TryGetValue(EntryKey(entry), out var cached))
                {
                    entry.ProofMetadataJson = cached.ProofMetadataJson;
                    entry.EntryId = cached.EntryId;
                }
            }
            return true;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Read row {sheetRow} failed: {ex.Message}");
            return false;
        }
    }

    internal static void WriteProofKeyToRow(dynamic entriesSheet, int sheetRow, string photoKey)
    {
        if (!TryReadRowAt((object)entriesSheet, sheetRow, out AttendanceEntry _, out int proofCol, out int _) || proofCol <= 0) return;
        SheetOperations.RunFrozen(() => { entriesSheet.Cells[sheetRow, proofCol].Value2 = photoKey ?? string.Empty; });
        SheetMapper.RegisterRecordEdit();
        StyleProofColumn(entriesSheet);
        // Daily Attendances[Proof] mirrors the entries: refresh it straight away.
        SheetMapper.QueueRefresh(reloadContext: false, rollup: true);
    }

    private static int FindOverrideReasonColumn(dynamic entriesSheet)
    {
        try
        {
            dynamic lo = entriesSheet.ListObjects[SheetMapper.EntriesTableName];
            int firstCol = (int)lo.Range.Column;
            int colCount = (int)lo.Range.Columns.Count;
            object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, colCount);
            string want = TableMapper.NormalizeHeader(OverrideReasonHeader);
            for (int c = 1; c <= colCount; c++)
                if (TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty).Equals(want, StringComparison.OrdinalIgnoreCase))
                    return firstCol + c - 1;
        }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Override Reason column lookup failed: {ex.Message}"); }
        return 0;
    }

    /// <summary>Writes the row's "Review Status" cell (falls back to the legacy "Is Approved" boolean column). Thumbprint rows are never changed.</summary>
    internal static void SetRowReviewStatus(dynamic entriesSheet, int sheetRow, ReviewStatus status, string? overrideReason = null)
    {
        if (!TryReadRowAt((object)entriesSheet, sheetRow, out AttendanceEntry current, out int _, out int approvedCol) || approvedCol <= 0) return;
        if (ReviewPolicy.IsAutoApprovedSource(current.Source)) return;
        string hdr = string.Empty;
        try { hdr = (entriesSheet.Cells[(int)entriesSheet.ListObjects[SheetMapper.EntriesTableName].HeaderRowRange.Row, approvedCol].Value2?.ToString() ?? string.Empty).Trim(); } catch { }
        bool legacy = string.Equals(hdr, ApprovedHeader, StringComparison.OrdinalIgnoreCase);
        int reasonCol = overrideReason == null ? 0 : FindOverrideReasonColumn(entriesSheet);
        SheetOperations.RunFrozen(() =>
        {
            if (legacy) entriesSheet.Cells[sheetRow, approvedCol].Value2 = status == ReviewStatus.Approved;
            else entriesSheet.Cells[sheetRow, approvedCol].Value2 = status.ToString();
            if (overrideReason != null && reasonCol > 0) entriesSheet.Cells[sheetRow, reasonCol].Value2 = overrideReason;
        });
        SheetMapper.RegisterRecordEdit();
        SheetMapper.QueueRefresh(reloadContext: false, rollup: true);
    }

    // =========================================================================
    // 6. DIALOG / UPLOAD ENTRY POINTS
    // =========================================================================
    internal static void OpenProofDialogForActiveSelection()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic cell = app.ActiveCell;
            OpenProofDialogForRow(cell.Worksheet, (int)cell.Row);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Open proof for selection failed: {ex.Message}");
        }
    }

    internal static void OpenProofDialogForRow(dynamic entriesSheet, int sheetRow)
    {
        try
        {
            if (!TryReadRowAt((object)entriesSheet, sheetRow, out AttendanceEntry entry, out int _, out int _)) return;
            using var overlayPause = LoadingOverlay.Suspend();
            SheetOperations.UnfreezeForModal();
            using var dlg = new AttendanceProofDialog(entry,
                key => ExcelAsyncUtil.QueueAsMacro(() => Guard(() => WriteProofKeyToRow(entriesSheet, sheetRow, key))),
                (status, overrideReason) => ExcelAsyncUtil.QueueAsMacro(() => Guard(() => SetRowReviewStatus(entriesSheet, sheetRow, status, overrideReason))));
            dlg.ShowDialog(ExcelOwnerWindow.TryCreate());
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleFiles] Proof dialog failed", ex);
        }
    }

    private static void Guard(Action a)
    {
        try { a(); }
        catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Row write failed: {ex.Message}"); }
    }

    internal static void UploadProofForRowInteractive(dynamic entriesSheet, int sheetRow)
    {
        try
        {
            if (AuthContext.IsCurrentWorkbookReadOnly) return;
            if (!TryReadRowAt((object)entriesSheet, sheetRow, out AttendanceEntry entry, out int _, out int _)) return;
            SheetOperations.UnfreezeForModal();
            string path;
            using (var dlg = new OpenFileDialog { Title = "Select proof photo / PDF", Filter = ProofFileFilter, CheckFileExists = true })
            {
                if (dlg.ShowDialog(ExcelOwnerWindow.TryCreate()) != DialogResult.OK) return;
                path = dlg.FileName;
            }

            string key;
            using (LoadingOverlay.BeginScope("Uploading proof...", Path.GetFileName(path)))
                key = Task.Run(() => UploadManualProofAsync(entry.Date, entry.StaffID, path)).GetAwaiter().GetResult();
            ExcelAsyncUtil.QueueAsMacro(() => Guard(() => WriteProofKeyToRow(entriesSheet, sheetRow, key)));
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleFiles] Proof upload failed", ex);
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(ExcelOwnerWindow.TryCreate(), $"Proof upload failed:\n{ex.Message}", "Attendance Proof", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    /// <summary>
    /// Ribbon entry: attaches a proof photo to the active Attendance Entry row, or (when the cursor is elsewhere)
    /// lets the user pick one of the current working date's entries first.
    /// </summary>
    internal static void RunManualProofUploadInteractive()
    {
        try
        {
            if (AuthContext.IsCurrentWorkbookReadOnly)
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(ExcelOwnerWindow.TryCreate(), "This workbook is read-only. Uploading proof photos is disabled.", "Attendance Proof",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            ServerEnvironment.GuardConnection();

            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            if (wb == null) return;
            dynamic? entriesSheet = SheetMapperHelper.ResolveSheetSafely((object)wb!, SheetMapper.EntriesAliases, "Attendance Entries");
            if (entriesSheet == null) return;

            // Active cell already on a valid entry row of this sheet.
            try
            {
                dynamic cell = app.ActiveCell;
                if (cell != null && string.Equals((string)cell.Worksheet.Name, (string)entriesSheet.Name, StringComparison.OrdinalIgnoreCase))
                {
                    int activeRow = (int)cell.Row;
                    if (TryReadRowAt((object)entriesSheet!, activeRow, out AttendanceEntry active, out int _, out int _) && active.StaffID > 0)
                    {
                        UploadProofForRowInteractive(entriesSheet, activeRow);
                        return;
                    }
                }
            }
            catch (Exception ex) { AppLogger.Warn($"[ScheduleFiles] Active row check failed: {ex.Message}"); }

            // Quick picker over the working date's rows.
            DateOnly date = Events.CurrentDate();
            var rows = new List<(int Row, AttendanceEntry Entry)>();
            dynamic lo = entriesSheet.ListObjects[SheetMapper.EntriesTableName];
            dynamic? body = lo.DataBodyRange;
            if (body != null)
            {
                int top = (int)body.Row, count = (int)body.Rows.Count;
                for (int r = top; r < top + count; r++)
                    if (TryReadRowAt((object)entriesSheet!, r, out AttendanceEntry e, out int _, out int _) && e.StaffID > 0 && e.Date == date)
                        rows.Add((r, e));
            }

            SheetOperations.UnfreezeForModal();
            if (rows.Count == 0)
            {
                MessageBox.Show(ExcelOwnerWindow.TryCreate(), $"No attendance entries found for {date:yyyy-MM-dd}. Add or sync an entry first.", "Attendance Proof",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            int? chosen = PickEntryRow(date, rows);
            if (chosen is int row) UploadProofForRowInteractive(entriesSheet, row);
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleFiles] Manual proof upload failed", ex);
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(ExcelOwnerWindow.TryCreate(), $"Proof upload failed:\n{ex.Message}", "Attendance Proof", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static int? PickEntryRow(DateOnly date, List<(int Row, AttendanceEntry Entry)> rows) =>
        PickEntryRow($"Upload Proof Photo — {date:yyyy-MM-dd}", "Select the attendance entry to attach the proof photo to:", "Choose Photo…", rows);

    private static int? PickEntryRow(string title, string prompt, string okText, List<(int Row, AttendanceEntry Entry)> rows)
    {
        using var form = new Form
        {
            Text = title,
            AutoScaleMode = AutoScaleMode.Dpi,
            ClientSize = new Size(480, 360),
            StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.Sizable,
            MinimumSize = new Size(380, 280),
            ShowInTaskbar = false
        };
        var label = new Label { Dock = DockStyle.Top, Height = 32, Padding = new Padding(8, 8, 8, 0), Text = prompt };
        var list = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
        foreach (var (_, e) in rows)
            list.Items.Add(DescribeEntry(e));
        list.SelectedIndex = 0;
        var ok = new Button { Text = okText, AutoSize = true, DialogResult = DialogResult.OK };
        var cancel = new Button { Text = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
        var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Height = 44, Padding = new Padding(6) };
        bar.Controls.Add(cancel);
        bar.Controls.Add(ok);
        form.Controls.Add(list);
        form.Controls.Add(label);
        form.Controls.Add(bar);
        form.AcceptButton = ok;
        form.CancelButton = cancel;
        list.DoubleClick += (_, _) => { if (list.SelectedIndex >= 0) form.DialogResult = DialogResult.OK; };
        if (form.ShowDialog(ExcelOwnerWindow.TryCreate()) != DialogResult.OK || list.SelectedIndex < 0) return null;
        return rows[list.SelectedIndex].Row;
    }

    // =========================================================================
    // 7. CUSTOM DROPDOWN
    // =========================================================================
    internal static void RegisterProofDropdown()
    {
        CustomDropdowns.Register(IsProofCell, BuildProofDropdown, allowOnLockedCell: true);
        CustomDropdowns.Register(IsDailyProofCell, BuildDailyProofDropdown, allowOnLockedCell: true);
    }

    internal static bool TryResolveProofCell(dynamic cell, out int row)
    {
        row = 0;
        if (!TableMapper.TryResolveDataCell((object)cell,
                name => string.Equals(name, SheetMapper.EntriesTableName, StringComparison.OrdinalIgnoreCase),
                IsProofColumnHeader, out ResolvedTableCell resolved))
            return false;
        row = resolved.Row;
        return true;
    }

    private static bool IsProofCell(dynamic cell) => TryResolveProofCell(cell, out int _);

    private static CustomDropdownResult? BuildProofDropdown(dynamic cell)
    {
        bool readOnly = AuthContext.IsCurrentWorkbookReadOnly;
        ReviewStatus review = ReviewStatus.Approved;
        bool auto = false;
        try
        {
            if (TryResolveProofCell(cell, out int row))
            {
                object ws = cell.Worksheet;
                if (TryReadRowAt(ws, row, out AttendanceEntry e, out int _, out int _))
                {
                    review = e.ReviewStatus;
                    auto = ReviewPolicy.IsAutoApprovedSource(e.Source);
                }
            }
        }
        catch { }

        var options = new List<DropdownOption>
        {
            new() { Raw = ActionView, Display = "👁 View Proof & Verification...", Section = 0, IsValid = true }
        };
        if (!readOnly)
        {
            options.Add(new() { Raw = ActionUpload, Display = "↑ Upload / Attach Proof Photo...", Section = 1, IsValid = true });
            if (!auto)
            {
                if (review != ReviewStatus.Approved)
                    options.Add(new DropdownOption { Raw = ActionApprove, Display = "✓ Approve Entry", Section = 2, IsValid = true });
                if (review == ReviewStatus.Approved)
                    options.Add(new DropdownOption { Raw = ActionUnapprove, Display = "↺ Back to Pending Review", Section = 2, IsValid = true });
                if (review != ReviewStatus.Rejected)
                    options.Add(new DropdownOption { Raw = ActionReject, Display = "✕ Reject Entry", Section = 2, IsValid = true });
            }
        }
        return new CustomDropdownResult(options, (c, opt) => CommitProofDropdown(c, opt.Raw), AllowOnLockedCell: true);
    }

    private static void CommitProofDropdown(dynamic cell, string raw)
    {
        try
        {
            if (!TryResolveProofCell(cell, out int row)) return;
            dynamic ws = cell.Worksheet;
            switch (raw)
            {
                case ActionView: OpenProofDialogForRow(ws, row); break;
                case ActionUpload: UploadProofForRowInteractive(ws, row); break;
                case ActionApprove when !AuthContext.IsCurrentWorkbookReadOnly: SetRowReviewStatus(ws, row, ReviewStatus.Approved); break;
                case ActionUnapprove when !AuthContext.IsCurrentWorkbookReadOnly: SetRowReviewStatus(ws, row, ReviewStatus.Pending_Review); break;
                case ActionReject when !AuthContext.IsCurrentWorkbookReadOnly: SetRowReviewStatus(ws, row, ReviewStatus.Rejected); break;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleFiles] Proof dropdown commit failed", ex);
        }
    }

    // =========================================================================
    // 8. DAILY ATTENDANCES["Proof"] IN-COLUMN BUTTON
    // =========================================================================
    public const string DailyProofHeader = "Proof";
    private const string DailyActionAttach = "daily:attach";
    private const string DailyActionRowPrefix = "daily:row:";

    private static bool HasProof(AttendanceEntry e) => NormalizeProofRelativePath(e.WhatsAppPicture).Length > 0;

    /// <summary>
    /// Button text for a worker's working day: "⚠ Review Proof" / "⚠ Review (N)" when a proof is unapproved, else
    /// "👁 View Proof" / "👁 View (N)", else "↑ Attach" when the worker has entries without proof, else blank.
    /// </summary>
    internal static string FormatDailyProofLabel(long staffId, DateOnly date, IReadOnlyList<AttendanceEntry> dayEntries)
    {
        if (staffId <= 0 || dayEntries == null) return string.Empty;
        var mine = dayEntries.Where(e => e.StaffID == staffId).ToList();
        if (mine.Count == 0) return string.Empty;
        var proofs = mine.Where(HasProof).ToList();
        int unapproved = proofs.Count(e => e.ReviewStatus == ReviewStatus.Pending_Review);   // Rejected is not "pending"
        if (unapproved > 0) return unapproved == 1 ? "⚠ Review Proof" : $"⚠ Review ({unapproved})";
        if (proofs.Count == 1) return "👁 View Proof";
        if (proofs.Count > 1) return $"👁 View ({proofs.Count})";
        return AttachLabel;
    }

    internal static FileButtonState ClassifyDailyProofLabel(string? text)
    {
        string t = (text ?? string.Empty).Trim();
        if (t.Length == 0) return FileButtonState.Empty;
        if (t.StartsWith("⚠", StringComparison.Ordinal)) return FileButtonState.Pending;
        if (t.StartsWith("↑", StringComparison.Ordinal)) return FileButtonState.Upload;
        return FileButtonState.Preview;
    }

    internal static void StyleDailyProofColumn(dynamic attendanceSheet)
    {
        try
        {
            using var _ = SheetOperations.Freeze();
            FileButtonCellStyler.StyleTableColumns(attendanceSheet, SheetMapper.MasterTableName, new[] { DailyProofHeader },
                (Func<string, FileButtonState>)ClassifyDailyProofLabel);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Style daily proof column failed: {ex.Message}");
        }
    }

    /// <summary>True iff DailyAttendanceTable has a "Proof" column.</summary>
    internal static bool HasDailyProofColumn(dynamic? attendanceSheet)
    {
        if (attendanceSheet == null) return false;
        try
        {
            dynamic lo = attendanceSheet.ListObjects[SheetMapper.MasterTableName];
            string want = TableMapper.NormalizeHeader(DailyProofHeader);
            int n = (int)lo.ListColumns.Count;
            for (int i = 1; i <= n; i++)
                if (string.Equals(TableMapper.NormalizeHeader(Convert.ToString(lo.ListColumns[i].Name) ?? string.Empty), want, StringComparison.OrdinalIgnoreCase))
                    return true;
        }
        catch { }
        return false;
    }

    /// <summary>Re-styles manually edited/cleared "Photo / Proof" cells (small edits only).</summary>
    internal static void RestyleEditedProofCells(object entriesSheetObj, object targetRangeObj)
    {
        try
        {
            dynamic target = targetRangeObj;
            if ((int)target.Cells.Count > 50) return;
            dynamic sheet = entriesSheetObj;
            dynamic lo = sheet.ListObjects[SheetMapper.EntriesTableName];
            dynamic? body = lo.DataBodyRange;
            if (body == null) return;
            var wanted = new[] { TableMapper.NormalizeHeader(ProofHeader), TableMapper.NormalizeHeader(LegacyProofHeader) };
            int colCount = (int)lo.ListColumns.Count;
            dynamic? proofBody = null;
            for (int i = 1; i <= colCount && proofBody == null; i++)
            {
                string h = TableMapper.NormalizeHeader(Convert.ToString(lo.ListColumns[i].Name) ?? string.Empty);
                if (wanted.Contains(h, StringComparer.OrdinalIgnoreCase)) proofBody = lo.ListColumns[i].DataBodyRange;
            }
            if (proofBody == null) return;
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? hit = xlApp.Intersect(target, proofBody);
            if (hit == null) return;
            using var _ = SheetOperations.Freeze();
            foreach (dynamic c in hit.Cells)
                FileButtonCellStyler.StyleSingleCell(c, ClassifyCellValue(Convert.ToString(c.Value2)));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Restyle edited proof cells failed: {ex.Message}");
        }
    }

    /// <summary>Resolves a DailyAttendanceTable["Proof"] body cell to its sheet row, Staff ID and the loaded working date.</summary>
    internal static bool TryResolveDailyProofCell(dynamic cell, out int sheetRow, out long staffId, out DateOnly date)
    {
        sheetRow = 0;
        staffId = 0;
        date = SheetMapper.LoadedDate ?? Events.CurrentDate();
        string proofKey = TableMapper.NormalizeHeader(DailyProofHeader);
        if (!TableMapper.TryResolveDataCell((object)cell,
                name => string.Equals(name, SheetMapper.MasterTableName, StringComparison.OrdinalIgnoreCase),
                h => string.Equals(h, proofKey, StringComparison.OrdinalIgnoreCase), out ResolvedTableCell resolved))
            return false;
        try
        {
            string idKey = TableMapper.NormalizeHeader("Staff ID");
            if (!resolved.NormalizedHeaders.Contains(idKey, StringComparer.OrdinalIgnoreCase)) return false;
            object? raw = resolved.ReadRow()("Staff ID");
            staffId = raw is double d ? (long)d : long.TryParse(Convert.ToString(raw, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out var l) ? l : 0;
            if (staffId <= 0) return false;
            sheetRow = resolved.Row;
            return true;
        }
        catch { return false; }
    }

    private static bool IsDailyProofCell(dynamic cell) => TryResolveDailyProofCell(cell, out int _, out long _, out DateOnly _);

    private static dynamic? ResolveEntriesSheet()
    {
        dynamic app = ExcelDnaUtil.Application;
        dynamic? wb = app.ActiveWorkbook;
        return wb == null ? null : SheetMapperHelper.ResolveSheetSafely((object)wb!, SheetMapper.EntriesAliases, "Attendance Entries");
    }

    /// <summary>
    /// The worker's entries for the working day (bulk 2D read of the key columns; full rows only for the matches).
    /// Ordered by date / time.
    /// </summary>
    internal static List<(int Row, AttendanceEntry Entry)> FindWorkerDayRows(object entriesSheetObj, long staffId, DateOnly date)
    {
        dynamic entriesSheet = entriesSheetObj;
        var result = new List<(int Row, AttendanceEntry Entry)>();
        try
        {
            dynamic lo = entriesSheet.ListObjects[SheetMapper.EntriesTableName];
            dynamic? body = lo.DataBodyRange;
            if (body == null) return result;
            int top = (int)body.Row, rows = (int)body.Rows.Count;
            int colCount = (int)lo.Range.Columns.Count;
            object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, colCount);
            int idCol = 0, dateCol = 0, timeCol = 0;
            for (int c = 1; c <= colCount; c++)
            {
                string h = TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty);
                if (h.Equals(TableMapper.NormalizeHeader("Staff ID"), StringComparison.OrdinalIgnoreCase)) idCol = c;
                else if (h.Equals(TableMapper.NormalizeHeader("Date"), StringComparison.OrdinalIgnoreCase)) dateCol = c;
                else if (h.Equals(TableMapper.NormalizeHeader("Time"), StringComparison.OrdinalIgnoreCase)) timeCol = c;
            }
            if (idCol == 0 || dateCol == 0) return result;

            object[,] vals = TableMapper.GetRange2DValues((object)body, rows, colCount);
            for (int r = 1; r <= rows; r++)
            {
                object? rawId = vals[r, idCol];
                long id = rawId is double d ? (long)d : long.TryParse(Convert.ToString(rawId, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out var l) ? l : 0;
                if (id != staffId) continue;
                DateOnly? rowDate = vals[r, dateCol] switch
                {
                    double od => DateOnly.FromDateTime(DateTime.FromOADate(od)),
                    DateTime dt => DateOnly.FromDateTime(dt),
                    _ => null
                };
                if (rowDate == null) continue;
                TimeOnly t = timeCol > 0 && vals[r, timeCol] is double tv
                    ? TimeOnly.FromTimeSpan(TimeSpan.FromSeconds(Math.Round((tv - Math.Floor(tv)) * 86400d)))
                    : TimeOnly.MinValue;
                if (!DeviceSyncManager.IsInWorkingDay(rowDate.Value, t, date, BoardContext.DayStartTime, BoardContext.NextDayStartTime)) continue;
                if (TryReadRowAt((object)entriesSheet, top + r - 1, out AttendanceEntry e, out int _, out int _)) result.Add((top + r - 1, e));
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Worker day scan failed: {ex.Message}");
        }
        return result.OrderBy(x => x.Entry.Date).ThenBy(x => x.Entry.Time).ToList();
    }

    private static string DescribeEntry(AttendanceEntry e)
    {
        string proof = HasProof(e) ? (e.ReviewStatus switch { ReviewStatus.Approved => "  ✓ proof (Approved)", ReviewStatus.Rejected => "  ✕ proof (Rejected)", _ => "  ⚠ proof (Pending Review)" }) : "  (no proof)";
        return $"{Roster.NameOf(e.StaffID, e.StaffName)}  —  {e.Date:dd MMM} {e.Time:HH:mm}  {e.EntryType}  ({e.Source}){proof}";
    }

    /// <summary>
    /// Daily Attendances["Proof"]: opens the proof dialog for the worker's working day directly when there is one proof
    /// (or one entry), otherwise asks which entry first. Macro thread.
    /// </summary>
    internal static void OpenProofDialogForDailyWorker(long staffId, DateOnly date)
    {
        try
        {
            dynamic? entriesSheet = ResolveEntriesSheet();
            if (entriesSheet == null) return;
            var rows = FindWorkerDayRows((object)entriesSheet, staffId, date);
            if (rows.Count == 0)
            {
                using (LoadingOverlay.Suspend())
                {
                    SheetOperations.UnfreezeForModal();
                    MessageBox.Show(ExcelOwnerWindow.TryCreate(),
                        $"{Roster.NameOf(staffId)} (#{staffId}) has no attendance entries on {date:dd MMM yyyy}.\nAdd or sync an entry on 'Attendance Entries' first.",
                        "Attendance Proof", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                return;
            }

            var proofRows = rows.Where(x => HasProof(x.Entry)).ToList();
            int? row = proofRows.Count == 1 ? proofRows[0].Row
                : proofRows.Count == 0 && rows.Count == 1 ? rows[0].Row
                : null;
            if (row == null)
            {
                var choices = proofRows.Count > 1 ? proofRows : rows;
                using (LoadingOverlay.Suspend())
                {
                    SheetOperations.UnfreezeForModal();
                    row = PickEntryRow($"Attendance Proof — {Roster.NameOf(staffId)} — {date:yyyy-MM-dd}",
                        "Select the attendance entry to view:", "Open", choices);
                }
            }
            if (row is int r)
            {
                FocusEntryInFileTree(entriesSheet, r, focusTree: false);
                OpenProofDialogForRow(entriesSheet, r);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleFiles] Daily proof dialog failed", ex);
        }
    }

    private static CustomDropdownResult? BuildDailyProofDropdown(dynamic cell)
    {
        try
        {
            if (!TryResolveDailyProofCell(cell, out int _, out long staffId, out DateOnly date)) return null;
            dynamic? entriesSheet = ResolveEntriesSheet();
            if (entriesSheet == null) return null;
            var rows = FindWorkerDayRows((object)entriesSheet, staffId, date);
            if (rows.Count == 0) return null;

            var options = rows.Select(x => new DropdownOption
            {
                Raw = DailyActionRowPrefix + x.Row.ToString(CultureInfo.InvariantCulture),
                Display = $"{(HasProof(x.Entry) ? (x.Entry.ReviewStatus switch { ReviewStatus.Approved => "👁", ReviewStatus.Rejected => "✕", _ => "⚠" }) : "•")} {x.Entry.Time:HH:mm} {x.Entry.EntryType} ({x.Entry.Source}){(HasProof(x.Entry) ? string.Empty : " — no proof")}",
                Section = 0,
                IsValid = true
            }).ToList();
            if (!AuthContext.IsCurrentWorkbookReadOnly)
                options.Add(new DropdownOption { Raw = DailyActionAttach, Display = "↑ Upload / Attach Proof Photo...", Section = 1, IsValid = true });
            return new CustomDropdownResult(options, (c, opt) => CommitDailyProofDropdown(staffId, date, opt.Raw), AllowOnLockedCell: true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] Daily proof dropdown failed: {ex.Message}");
            return null;
        }
    }

    private static void CommitDailyProofDropdown(long staffId, DateOnly date, string raw)
    {
        try
        {
            dynamic? entriesSheet = ResolveEntriesSheet();
            if (entriesSheet == null) return;
            if (raw.StartsWith(DailyActionRowPrefix, StringComparison.Ordinal) &&
                int.TryParse(raw[DailyActionRowPrefix.Length..], NumberStyles.Integer, CultureInfo.InvariantCulture, out int row))
            {
                FocusEntryInFileTree(entriesSheet, row, focusTree: false);
                OpenProofDialogForRow(entriesSheet, row);
                return;
            }
            if (raw == DailyActionAttach && !AuthContext.IsCurrentWorkbookReadOnly)
            {
                var rows = FindWorkerDayRows((object)entriesSheet, staffId, date);
                if (rows.Count == 0) return;
                int? target = rows.Count == 1 ? rows[0].Row : null;
                if (target == null)
                {
                    var withoutProof = rows.Where(x => !HasProof(x.Entry)).ToList();
                    SheetOperations.UnfreezeForModal();
                    target = PickEntryRow($"Upload Proof Photo — {date:yyyy-MM-dd}", "Select the attendance entry to attach the proof photo to:", "Choose Photo…",
                        withoutProof.Count > 0 ? withoutProof : rows);
                }
                if (target is int t) UploadProofForRowInteractive(entriesSheet, t);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[ScheduleFiles] Daily proof dropdown commit failed", ex);
        }
    }

    // =========================================================================
    // 9. SERVER FILES PANE FOCUS
    // =========================================================================
    /// <summary>Highlights an entry's proof file (or the worker's date folder) in the Server Files pane.</summary>
    internal static void FocusEntryInFileTree(dynamic entriesSheet, int sheetRow, bool focusTree)
    {
        try
        {
            if (!TryReadRowAt((object)entriesSheet, sheetRow, out AttendanceEntry e, out int _, out int _) || e.StaffID <= 0) return;
            string rel = NormalizeProofRelativePath(e.WhatsAppPicture);
            if (rel.Length > 0) FocusFileTreePath(rel, focusTree);
            else FocusWorkerInFileTree(e.Date, e.StaffID, focusTree);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] File tree focus failed: {ex.Message}");
        }
    }

    /// <summary>Highlights <c>AttendanceProofs/&lt;yyyy&gt;/&lt;yyyy-MM&gt;/&lt;yyyy-MM-dd&gt;</c> (files there are prefixed with the staff ID).</summary>
    internal static void FocusWorkerInFileTree(DateOnly date, long staffId, bool focusTree)
    {
        if (staffId <= 0) return;
        FocusFileTreePath($"AttendanceProofs/{date:yyyy}/{date:yyyy-MM}/{date:yyyy-MM-dd}", focusTree);
    }

    private static void FocusFileTreePath(string relativePath, bool focusTree)
    {
        try
        {
            // Passive selection never pops the pane open; explicit actions (double-click) do.
            if (!focusTree && !FileTreeTaskPaneManager.IsVisibleForActiveWorkbook()) return;
            ManagerRibbonBase.FocusFileTreeEntity(relativePath, null, focusTree);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ScheduleFiles] File tree focus '{relativePath}' failed: {ex.Message}");
        }
    }
}
