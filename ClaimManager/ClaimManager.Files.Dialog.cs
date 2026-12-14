namespace SKSB_App.ClaimManager;

using System.Diagnostics;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// CLAIM FILES DIALOG (server-linked + pending files of one ClaimsTable row)
// =========================================================================
internal sealed class ClaimFilesDialog : Form
{
    private sealed record Item(ClaimFileLink? Server, ClaimFilesCoordinator.PendingClaimFile? Pending)
    {
        public string Name => Server?.FileName is { Length: > 0 } n ? n : Path.GetFileName(Pending?.LocalPath ?? string.Empty);
        public string DocType => Server?.DocType ?? Pending?.DocType ?? ClaimDocTypes.Receipt;
    }

    private static readonly string CacheDir = Path.Combine(Path.GetTempPath(), "SKSB_ReceiptCache");

    private readonly ClaimRecord _claim;
    private readonly string _signature;
    private readonly DataGridView _grid = new();
    private readonly Button _btnPreview = new();
    private readonly Button _btnDownload = new();
    private readonly Button _btnAdd = new();
    private readonly Button _btnDocType = new();
    private readonly Button _btnRemove = new();
    private readonly Button _btnClose = new();
    private readonly ToolTip _tip = new();
    private List<Item> _items = new();

    /// <summary>True when files were added, removed or re-typed (the caller refreshes the sheet cell regardless).</summary>
    public bool Changed { get; private set; }

    /// <param name="claim">Plain-value probe of the row (ClaimId, ProjectId, Description, ReceiptDate + signature fields).</param>
    public ClaimFilesDialog(ClaimRecord claim)
    {
        _claim = claim;
        _signature = ClaimFilesCoordinator.SignatureOf(claim);

        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "Claim Files";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(720, 440);
        Size = new Size(860, 500);
        AllowDrop = true;
        Font = new Font("Segoe UI", 9f);
        BackColor = Color.White;
        ShowInTaskbar = false;

        var header = new Label
        {
            Text = claim.ClaimId > 0 ? $"Claim Files — Claim #{claim.ClaimId}" : "Claim Files — New Claim (unsaved)",
            Font = new Font("Segoe UI", 13f, FontStyle.Bold),
            Dock = DockStyle.Top,
            Height = 34,
            Padding = new Padding(12, 8, 0, 0)
        };
        var subtitle = new Label
        {
            Text = "Uploaded files are archived in the File Vault. Pending files upload on 'Save to System'. Only an Admin can unlink an uploaded file.",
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
        foreach (var (name, weight) in new[] { ("File Name", 55f), ("Doc Type", 20f), ("Status", 25f) })
            _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = name, Name = name, FillWeight = weight });
        _grid.SelectionChanged += (_, _) => UpdateButtons();
        _grid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0) _btnPreview.PerformClick(); };

        var bar = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 52,
            FlowDirection = FlowDirection.LeftToRight,
            Padding = new Padding(10, 8, 10, 8),
            BackColor = Color.FromArgb(248, 250, 252),
            WrapContents = false
        };
        StyleButton(_btnPreview, "▸ Preview", 100, Color.FromArgb(0x0F, 0x76, 0x6E), Color.White);
        StyleButton(_btnDownload, "↓ Download", 105, Color.White, Color.Black);
        StyleButton(_btnAdd, "+ Add Files…", 115, Color.White, Color.Black);
        StyleButton(_btnDocType, "Doc Type ▾", 105, Color.White, Color.Black);
        StyleButton(_btnRemove, "Remove / Unlink", 130, Color.White, Color.FromArgb(0xB9, 0x1C, 0x1C));
        StyleButton(_btnClose, "Close", 80, Color.White, Color.Black);
        _btnPreview.Click += (_, _) => Guarded(PreviewSelected);
        _btnDownload.Click += (_, _) => Guarded(DownloadSelected);
        _btnAdd.Click += (_, _) => Guarded(AddFromPicker);
        _btnDocType.Click += (_, _) => ShowDocTypeMenu();
        _btnRemove.Click += (_, _) => Guarded(RemoveSelected);
        _btnClose.Click += (_, _) => Close();
        bar.Controls.AddRange(new Control[] { _btnPreview, _btnDownload, _btnAdd, _btnDocType, _btnRemove, _btnClose });

        Controls.Add(_grid);
        Controls.Add(bar);
        Controls.Add(subtitle);
        Controls.Add(header);

        DragEnter += (_, e) => e.Effect = !AuthContext.IsCurrentWorkbookReadOnly && e.Data?.GetDataPresent(DataFormats.FileDrop) == true
            ? DragDropEffects.Copy : DragDropEffects.None;
        DragDrop += (_, e) =>
        {
            if (!AuthContext.IsCurrentWorkbookReadOnly && e.Data?.GetData(DataFormats.FileDrop) is string[] paths)
                Guarded(() => AddPaths(paths.Where(File.Exists).ToArray()));
        };
        Shown += (_, _) => Reload();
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
    private Item? Selected
        => _grid.CurrentRow is { Index: >= 0 } row && row.Index < _items.Count ? _items[row.Index] : null;

    private void Reload()
    {
        _items = ClaimFilesCoordinator.GetServerFiles(_claim.ClaimId).Select(f => new Item(f, null))
            .Concat(ClaimFilesCoordinator.GetPendingFor(_claim.ClaimId, _signature).Select(p => new Item(null, p)))
            .ToList();
        _grid.Rows.Clear();
        foreach (var it in _items)
            _grid.Rows.Add(it.Name, it.DocType, it.Server != null ? "Uploaded" : "Pending Upload");
        if (_grid.Rows.Count > 0) _grid.Rows[0].Selected = true;
        UpdateButtons();
    }

    private void UpdateButtons()
    {
        var sel = Selected;
        bool has = sel != null;
        bool readOnly = AuthContext.IsCurrentWorkbookReadOnly;
        bool online = !ServerEnvironment.IsOffline;
        bool isServer = sel?.Server != null;

        _btnPreview.Enabled = has && (!isServer || online);
        _btnDownload.Enabled = isServer && online;
        _btnAdd.Visible = !readOnly;
        _btnDocType.Visible = !readOnly;
        _btnDocType.Enabled = has && (!isServer || online);
        _btnRemove.Visible = !readOnly;

        bool canRemove = has && (isServer ? AuthContext.IsAdmin && online : true);
        _btnRemove.Enabled = canRemove;
        _tip.SetToolTip(_btnRemove, !has ? "Select a file."
            : isServer && !AuthContext.IsAdmin ? "Only an Admin can unlink a file that has been saved to the claim."
            : isServer && !online ? "Unlinking requires a server connection."
            : isServer ? "Unlink this file from the claim (it stays archived in the File Vault)."
            : "Remove this pending file before saving.");
    }

    private void Guarded(Action action)
    {
        try { action(); }
        catch (Exception ex)
        {
            var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
            AppLogger.Error($"[ClaimFiles] Dialog action failed for claim {_claim.ClaimId}", root);
            MessageBox.Show(this, $"The action failed.\n\n{root.Message}", "Claim Files", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static string SafeFileName(string? name, string fallback)
    {
        string raw = string.IsNullOrWhiteSpace(name) ? fallback : name;
        var invalid = Path.GetInvalidFileNameChars();
        return string.Concat(raw.Select(ch => invalid.Contains(ch) ? '_' : ch));
    }

    // =========================================================================
    // ACTIONS
    // =========================================================================
    private void PreviewSelected()
    {
        var it = Selected;
        if (it == null) return;
        if (it.Pending != null)
        {
            if (!File.Exists(it.Pending.LocalPath))
            {
                MessageBox.Show(this, "The local file no longer exists on this PC.", "Claim Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            Process.Start(new ProcessStartInfo(it.Pending.LocalPath) { UseShellExecute = true });
            return;
        }

        var link = it.Server!;
        string path = Path.Combine(CacheDir, $"{link.FileId}_{SafeFileName(link.FileName, "file")}");
        using (LoadingOverlay.BeginScope("Claim Manager — View File", $"Downloading '{link.FileName}'…", operationKey: "Claim Manager — Downloading Claim File"))
            Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(link.FileId, path, makeReadOnly: true)).GetAwaiter().GetResult();
        Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
    }

    private void DownloadSelected()
    {
        var link = Selected?.Server;
        if (link == null) return;
        string dest;
        using (var dlg = new SaveFileDialog
        {
            Title = $"Download — Claim {_claim.ClaimId}",
            FileName = SafeFileName(link.FileName, $"claim_{_claim.ClaimId}_file"),
            OverwritePrompt = true,
            RestoreDirectory = true
        })
        {
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            dest = dlg.FileName;
        }
        using (LoadingOverlay.BeginScope("Claim Manager — Download File", $"Downloading '{Path.GetFileName(dest)}'…", operationKey: "Claim Manager — Downloading Claim File"))
            Task.Run(() => ProjectFileClient.DownloadFileToPathAsync(link.FileId, dest, makeReadOnly: false)).GetAwaiter().GetResult();
    }

    private void AddFromPicker()
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        string[] files = PickFiles(_claim.ClaimId > 0 ? $"Add Claim Files — Claim {_claim.ClaimId}" : "Add Claim Files", this);
        if (files.Length > 0) AddPaths(files);
    }

    /// <summary>Multi-select picker shared with the cell overlay.</summary>
    internal static string[] PickFiles(string title, IWin32Window? owner)
    {
        using var dlg = new OpenFileDialog
        {
            Title = title,
            Filter = ClaimFilesCoordinator.ReceiptFileFilter,
            Multiselect = true,
            CheckFileExists = true,
            RestoreDirectory = true
        };
        return dlg.ShowDialog(owner) == DialogResult.OK ? dlg.FileNames : Array.Empty<string>();
    }

    /// <summary>Saved claim + online: confirm and upload now; otherwise queue for 'Save to System'.</summary>
    private void AddPaths(string[] paths)
    {
        if (paths.Length == 0 || AuthContext.IsCurrentWorkbookReadOnly) return;
        string docType = ClaimDocTypes.Receipt;

        if (_claim.ClaimId > 0 && !ServerEnvironment.IsOffline)
        {
            if (!ConfirmSavedClaimAttach(this, _claim.ClaimId, paths)) return;
            bool ok;
            string error;
            using (LoadingOverlay.BeginScope("Claim Manager — Upload Claim Files", $"Uploading {paths.Length} file(s)…", operationKey: "Claim Manager — Uploading Claim Files"))
            {
                ok = ClaimFilesCoordinator.TryUploadAndLinkMany(_claim.ClaimId, _claim.ProjectId, _claim.Description, _claim.ReceiptDate ?? DateOnly.FromDateTime(DateTime.Today),
                    paths.Select(p => (p, docType)), ClaimFilesCoordinator.SourceManual, out error);
            }
            if (!ok)
                MessageBox.Show(this, $"Some files could not be attached: {error}", "Claim Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        else
        {
            foreach (var p in paths)
            {
                if (_claim.ClaimId > 0) ClaimFilesCoordinator.QueueForSavedClaim(_claim.ClaimId, p, ClaimFilesCoordinator.SourceManual, docType);
                else ClaimFilesCoordinator.QueueForNewClaim(_claim, p, ClaimFilesCoordinator.SourceManual, docType);
            }
        }
        Changed = true;
        Reload();
    }

    /// <summary>Yes/No confirmation before files are uploaded to an already-saved claim.</summary>
    internal static bool ConfirmSavedClaimAttach(IWin32Window? owner, long claimId, IReadOnlyCollection<string> paths)
    {
        string names = string.Join("\n", paths.Select(p => "• " + Path.GetFileName(p)));
        return MessageBox.Show(owner,
            $"Attach {paths.Count} file(s) to Claim #{claimId}?\n\n{names}\n\nNote: Once uploaded to a saved claim, files can only be unlinked by an Admin.",
            "Attach Claim Files", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
    }

    private void ShowDocTypeMenu()
    {
        var it = Selected;
        if (it == null || AuthContext.IsCurrentWorkbookReadOnly) return;
        var menu = new ContextMenuStrip();
        foreach (string t in ClaimDocTypes.All)
        {
            var mi = new ToolStripMenuItem(t) { Checked = string.Equals(t, it.DocType, StringComparison.OrdinalIgnoreCase) };
            mi.Click += (_, _) => Guarded(() => ApplyDocType(it, t));
            menu.Items.Add(mi);
        }
        menu.Show(_btnDocType, new Point(0, _btnDocType.Height));
    }

    private void ApplyDocType(Item it, string docType)
    {
        if (it.Server != null)
        {
            if (ServerEnvironment.IsOffline) return;
            ServerSyncCommands.UpdateFileDocTypeOnSavedClaim(_claim.ClaimId, it.Server.FileId, docType);
        }
        else if (it.Pending != null)
        {
            ClaimFilesCoordinator.SetPendingDocType(it.Pending, docType);
        }
        Changed = true;
        Reload();
    }

    private void RemoveSelected()
    {
        var it = Selected;
        if (it == null || AuthContext.IsCurrentWorkbookReadOnly) return;

        if (it.Pending != null)
        {
            ClaimFilesCoordinator.RemovePending(_claim.ClaimId, it.Pending.LocalPath, _signature);
        }
        else if (it.Server != null)
        {
            if (!AuthContext.IsAdmin || ServerEnvironment.IsOffline) return;
            if (MessageBox.Show(this,
                    $"Unlink '{it.Server.FileName}' from Claim #{_claim.ClaimId}? The file will remain safely archived in the File Vault.",
                    "Unlink File", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            ServerSyncCommands.UnlinkFileFromSavedClaim(_claim.ClaimId, it.Server.FileId);
        }
        Changed = true;
        Reload();
    }
}
