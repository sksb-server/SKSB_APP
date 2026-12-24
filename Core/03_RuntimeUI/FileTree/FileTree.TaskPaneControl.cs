namespace SKSB_App.Core.RuntimeUI.FileTree;

using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using SKSB_App.Core.Bootstrap.Environment;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.Integration.ReportGenerator;
using Timer = System.Windows.Forms.Timer;

[ComVisible(true)]
[Guid("A4E7B2C1-8D3F-4E9A-B5C6-1F2E3D4C5B6A")]
public interface IFileTreeTaskPaneControl { }

/// <summary>
/// Left-docked Server File Tree pane: browse server files, upload (button / drag-drop), trigger AI evaluation.
/// Pure WinForms + HTTP; never touches Excel COM (callbacks are marshalled by <see cref="FileTreeTaskPaneManager"/>).
/// </summary>
[ComVisible(true)]
[Guid("B8F1C3D2-9E4A-4F0B-C6D7-2A3B4C5D6E7F")]
[ProgId("SKSB_App.FileTreeTaskPaneControl")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IFileTreeTaskPaneControl))]
public class FileTreeTaskPaneControl : UserControl, IFileTreeTaskPaneControl
{
    // =========================================================================
    // 1. STATE & CONTROLS
    // =========================================================================
    private const string InboxLabel = "Inbox (Auto)";
    private const string UploadTargetHint = "Uploads go to Pending Evaluation (auto-sorted by AI)";
    private const int PollIntervalMs = 4000;
    private const string DropText = "Drop files, folders, or .zip here";

    private string _managerKey = string.Empty;
    private Action<string>? _onNavigateToEntity;
    private Action? _onReloadRequested;

    private readonly Panel _uploadHeader = new();
    private readonly Button _chevronButton = new();
    private readonly Panel _uploadBody = new();
    private readonly Button _uploadFilesButton = new();
    private readonly Button _uploadFolderButton = new();
    private readonly Panel _dropZone = new();
    private readonly Label _dropLabel = new();
    private readonly Label _targetLabel = new();

    private static readonly Color PaneBack = Color.FromArgb(248, 249, 251);
    private static readonly Color CardBack = Color.White;
    private static readonly Color CardBorder = Color.FromArgb(222, 226, 232);
    private static readonly Color TextPrimary = Color.FromArgb(32, 33, 36);
    private static readonly Color TextMuted = Color.FromArgb(95, 99, 104);
    private static readonly Color Accent = Color.FromArgb(26, 115, 232);
    private static readonly Color AccentSoft = Color.FromArgb(232, 240, 254);
    private static readonly Color SuccessSoft = Color.FromArgb(230, 244, 234);
    private static readonly Color SuccessFore = Color.FromArgb(19, 115, 51);
    private static readonly Color WarnFore = Color.FromArgb(176, 96, 0);
    private static readonly Color DangerFore = Color.FromArgb(197, 34, 31);

    private readonly Panel _uploadCard = new();
    private readonly Panel _actionBar = new();
    private readonly Panel _treeCard = new();
    private readonly Panel _footer = new();
    private readonly Button _refreshButton = new();
    private readonly Button _oneDriveButton = new();
    private readonly ToolTip _toolbarTips = new();
    private readonly ComboBox _filterCombo = new();
    private readonly TextBox _searchBox = new();
    private readonly Button _clearSearchButton = new();

    private readonly Label _banner = new();
    private readonly TreeView _tree = new();
    private readonly Label _statusLabel = new();

    private readonly Timer _pollTimer = new() { Interval = PollIntervalMs };

    private FileTreeResponse? _lastTree;
    private DateTime? _lastEvaluatedAtUtc;
    private bool _uploadExpanded = true;
    private bool _dropHighlight;
    private bool _busy;
    private bool _polling;
    private bool _pendingReloadBanner;
    private string? _offlineNotice;

    // fileId -> local editable copy opened via "Edit in Report Generator".
    private readonly Dictionary<long, string> _editCopies = new();
    private string? _pendingFocusEntityId;
    private string? _pendingFocusSubfolderHint;
    private bool _pendingFocusStealFocus;
    private bool _pendingFocusRetriedRefresh;
    private string? _focusNotice;
    private string? _pendingFocusFileNameHint;

    private static readonly string[] Filters = { "All", "New / Evaluating", "Drafts (Waiting for File)", "Pre-existing", "Failed" };

    public FileTreeTaskPaneControl()
    {
        AutoScaleMode = AutoScaleMode.Dpi;
        Dock = DockStyle.Fill;
        BackColor = PaneBack;
        ForeColor = TextPrimary;
        Padding = new Padding(Px(8));
        Font = SystemFonts.MessageBoxFont ?? Font;
        MinimumSize = new Size(220, 300);

        BuildUploadBar();
        BuildToolbar();
        BuildBanner();
        BuildTree();
        BuildStatus();

        // Dock order: last added is laid out first -> add fill first, then bottom/top in order of proximity to the edge.
        Controls.Add(_treeCard);
        Controls.Add(_footer);
        Controls.Add(_banner);
        Controls.Add(_actionBar);
        Controls.Add(_uploadCard);

        _pollTimer.Tick += async (_, _) => await PollAsync();
        ApplyReadOnlyState();
    }

    /// <summary>Binds the pane to a manager and hooks host callbacks; triggers the first load.</summary>
    public void Configure(string managerKey, Action<string>? onNavigateToEntity, Action? onReloadRequested)
    {
        _managerKey = managerKey ?? string.Empty;
        _onNavigateToEntity = onNavigateToEntity;
        _onReloadRequested = onReloadRequested;
        UpdateChevron();
        ApplyReadOnlyState();
    }

    // =========================================================================
    // 2. UI CONSTRUCTION
    // =========================================================================
    private int Px(int v) => (int)Math.Round(v * DeviceDpi / 96.0);

    private void StyleFlat(Button b, Color back, Color fore, Color border, int borderSize, bool bold)
    {
        b.FlatStyle = FlatStyle.Flat;
        b.FlatAppearance.BorderSize = borderSize;
        b.FlatAppearance.BorderColor = border;
        b.BackColor = back;
        b.ForeColor = fore;
        b.UseVisualStyleBackColor = false;
        b.Font = bold ? new Font(Font, FontStyle.Bold) : Font;
        b.Cursor = Cursors.Hand;
        b.Dock = DockStyle.Fill;
    }

    private static void PaintBorder(object? sender, PaintEventArgs e)
    {
        if (sender is not Control c) return;
        using var pen = new Pen(CardBorder);
        e.Graphics.DrawRectangle(pen, 0, 0, c.Width - 1, c.Height - 1);
    }

    private TableLayoutPanel TwoColumnRow(Control left, Control right, int height)
    {
        var row = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = height,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Color.Transparent,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        row.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        left.Margin = new Padding(0, 0, Px(3), 0);
        right.Margin = new Padding(Px(3), 0, 0, 0);
        row.Controls.Add(left, 0, 0);
        row.Controls.Add(right, 1, 0);
        return row;
    }

    private void BuildUploadBar()
    {
        _uploadCard.Dock = DockStyle.Top;
        _uploadCard.BackColor = CardBack;
        _uploadCard.Padding = new Padding(1);
        _uploadCard.Paint += PaintBorder;

        _uploadHeader.Dock = DockStyle.Top;
        _uploadHeader.Height = Px(32);
        _uploadHeader.BackColor = CardBack;
        _uploadHeader.Paint += (_, e) =>
        {
            if (!_uploadExpanded) return;
            using var pen = new Pen(CardBorder);
            e.Graphics.DrawLine(pen, 0, _uploadHeader.Height - 1, _uploadHeader.Width, _uploadHeader.Height - 1);
        };

        _chevronButton.Dock = DockStyle.Fill;
        _chevronButton.FlatStyle = FlatStyle.Flat;
        _chevronButton.FlatAppearance.BorderSize = 0;
        _chevronButton.FlatAppearance.MouseOverBackColor = AccentSoft;
        _chevronButton.FlatAppearance.MouseDownBackColor = AccentSoft;
        _chevronButton.BackColor = CardBack;
        _chevronButton.ForeColor = TextPrimary;
        _chevronButton.UseVisualStyleBackColor = false;
        _chevronButton.TextAlign = ContentAlignment.MiddleLeft;
        _chevronButton.Padding = new Padding(Px(6), 0, 0, 1);
        _chevronButton.Font = new Font(Font, FontStyle.Bold);
        _chevronButton.Cursor = Cursors.Hand;
        _chevronButton.Click += (_, _) => SetUploadExpanded(!_uploadExpanded);
        _uploadHeader.Controls.Add(_chevronButton);

        var helpButton = new Button
        {
            Text = "?",
            Dock = DockStyle.Right,
            Width = Px(28),
            FlatStyle = FlatStyle.Flat,
            BackColor = CardBack,
            ForeColor = Accent,
            UseVisualStyleBackColor = false,
            Font = new Font(Font, FontStyle.Bold),
            Cursor = Cursors.Hand
        };
        helpButton.FlatAppearance.BorderSize = 0;
        helpButton.FlatAppearance.MouseOverBackColor = AccentSoft;
        helpButton.FlatAppearance.MouseDownBackColor = AccentSoft;
        new ToolTip().SetToolTip(helpButton, "How new entries & uploads work");
        helpButton.Click += (_, _) => ShowHelp();
        _uploadHeader.Controls.Add(helpButton);
        helpButton.BringToFront();
        _chevronButton.BringToFront();
        helpButton.SendToBack();

        _uploadBody.Dock = DockStyle.Top;
        _uploadBody.Height = Px(190);
        _uploadBody.BackColor = CardBack;
        _uploadBody.Padding = new Padding(Px(8));

        _uploadFilesButton.Text = "Upload Files";
        _uploadFolderButton.Text = "Upload Folder";
        StyleFlat(_uploadFilesButton, Accent, Color.White, Accent, 0, true);
        StyleFlat(_uploadFolderButton, CardBack, TextPrimary, CardBorder, 1, false);
        _uploadFilesButton.FlatAppearance.MouseOverBackColor = Color.FromArgb(23, 100, 205);
        _uploadFolderButton.FlatAppearance.MouseOverBackColor = PaneBack;
        _uploadFilesButton.Click += async (_, _) => await UploadFilesViaDialogAsync(null);
        _uploadFolderButton.Click += async (_, _) => await UploadFolderViaDialogAsync(null);

        var buttonRow = TwoColumnRow(_uploadFilesButton, _uploadFolderButton, Px(32));

        _targetLabel.Text = UploadTargetHint;
        _targetLabel.Dock = DockStyle.Bottom;
        _targetLabel.Height = Px(36);
        _targetLabel.Padding = new Padding(Px(6), Px(3), Px(6), Px(3));
        _targetLabel.TextAlign = ContentAlignment.MiddleLeft;
        _targetLabel.AutoEllipsis = false;
        ApplyRuleStripStyle(false);

        _dropZone.Dock = DockStyle.Fill;
        _dropZone.BackColor = PaneBack;
        _dropZone.AllowDrop = true;
        _dropZone.Padding = new Padding(Px(4));
        _dropZone.Paint += DropZone_Paint;
        _dropZone.DragEnter += DropTarget_DragEnter;
        _dropZone.DragOver += DropTarget_DragEnter;
        _dropZone.DragLeave += (_, _) => SetDropHighlight(false);
        _dropZone.DragDrop += async (_, e) => { SetDropHighlight(false); await HandleDropAsync(e, null); };

        _dropLabel.Dock = DockStyle.Fill;
        _dropLabel.Text = DropText;
        _dropLabel.TextAlign = ContentAlignment.MiddleCenter;
        _dropLabel.ForeColor = TextMuted;
        _dropLabel.BackColor = Color.Transparent;
        _dropLabel.UseMnemonic = false;
        _dropLabel.AllowDrop = true;
        _dropLabel.DragEnter += DropTarget_DragEnter;
        _dropLabel.DragOver += DropTarget_DragEnter;
        _dropLabel.DragLeave += (_, _) => SetDropHighlight(false);
        _dropLabel.DragDrop += async (_, e) => { SetDropHighlight(false); await HandleDropAsync(e, null); };
        _dropZone.Controls.Add(_dropLabel);

        var gapTop = new Panel { Dock = DockStyle.Top, Height = Px(6), BackColor = CardBack };
        var gapBottom = new Panel { Dock = DockStyle.Bottom, Height = Px(6), BackColor = CardBack };

        _uploadBody.Controls.Add(_dropZone);
        _uploadBody.Controls.Add(gapBottom);
        _uploadBody.Controls.Add(_targetLabel);
        _uploadBody.Controls.Add(gapTop);
        _uploadBody.Controls.Add(buttonRow);

        _uploadCard.Controls.Add(_uploadBody);
        _uploadCard.Controls.Add(_uploadHeader);

        UpdateChevron();
        UpdateTargetLabel();
        UpdateUploadCardHeight();
    }

    private void UpdateUploadCardHeight() =>
        _uploadCard.Height = Px(32) + (_uploadExpanded ? Px(190) : 0) + 2;

    private void BuildToolbar()
    {
        _actionBar.Dock = DockStyle.Top;
        _actionBar.Height = Px(30) + Px(28) + Px(28) + Px(12);
        _actionBar.BackColor = PaneBack;
        _actionBar.Padding = new Padding(0, Px(6), 0, Px(6));

        _refreshButton.Text = "↻ Refresh";
        _oneDriveButton.Text = "☁ OneDrive";
        StyleFlat(_refreshButton, CardBack, TextPrimary, CardBorder, 1, false);
        StyleFlat(_oneDriveButton, AccentSoft, Accent, Color.FromArgb(195, 217, 252), 1, true);
        _refreshButton.Click += async (_, _) => await LoadTreeAsync(refresh: true);
        _oneDriveButton.Click += async (_, _) => await OpenRootInOneDriveAsync();
        _toolbarTips.SetToolTip(_oneDriveButton, "Open server files root folder in OneDrive");
        var row1 = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = Px(30),
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Color.Transparent,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };
        row1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        row1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        row1.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        _refreshButton.Margin = new Padding(0, 0, Px(3), 0);
        _oneDriveButton.Margin = new Padding(Px(3), 0, 0, 0);
        row1.Controls.Add(_refreshButton, 0, 0);
        row1.Controls.Add(_oneDriveButton, 1, 0);

        var showLabel = new Label
        {
            Text = "Show:",
            Dock = DockStyle.Left,
            Width = Px(44),
            ForeColor = TextMuted,
            BackColor = PaneBack,
            TextAlign = ContentAlignment.MiddleLeft
        };
        _filterCombo.Dock = DockStyle.Fill;
        _filterCombo.DropDownStyle = ComboBoxStyle.DropDownList;
        _filterCombo.FlatStyle = FlatStyle.Flat;
        _filterCombo.BackColor = CardBack;
        _filterCombo.ForeColor = TextPrimary;
        _filterCombo.Items.AddRange(Filters);
        _filterCombo.SelectedIndex = 0;
        _filterCombo.SelectedIndexChanged += (_, _) => RebuildTree();

        var row2 = new Panel
        {
            Dock = DockStyle.Top,
            Height = Px(28),
            BackColor = PaneBack,
            Padding = new Padding(0, Px(4), 0, 0)
        };
        row2.Controls.Add(_filterCombo);
        row2.Controls.Add(showLabel);

        _searchBox.Dock = DockStyle.Fill;
        _searchBox.BorderStyle = BorderStyle.None;
        _searchBox.BackColor = CardBack;
        _searchBox.ForeColor = TextPrimary;
        _searchBox.PlaceholderText = "Search project or file…";

        _clearSearchButton.Text = "✕";
        _clearSearchButton.Dock = DockStyle.Right;
        _clearSearchButton.Width = Px(20);
        _clearSearchButton.FlatStyle = FlatStyle.Flat;
        _clearSearchButton.FlatAppearance.BorderSize = 0;
        _clearSearchButton.BackColor = CardBack;
        _clearSearchButton.ForeColor = TextMuted;
        _clearSearchButton.UseVisualStyleBackColor = false;
        _clearSearchButton.Cursor = Cursors.Hand;
        _clearSearchButton.TabStop = false;
        _clearSearchButton.Visible = false;

        _searchBox.TextChanged += (_, _) => { _clearSearchButton.Visible = _searchBox.TextLength > 0; RebuildTree(); };
        _clearSearchButton.Click += (_, _) => { _searchBox.Clear(); _searchBox.Focus(); };

        var searchHost = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = CardBack,
            Padding = new Padding(Px(6), Px(3), Px(2), Px(2))
        };
        searchHost.Paint += PaintBorder;
        searchHost.Controls.Add(_searchBox);
        searchHost.Controls.Add(_clearSearchButton);

        var row3 = new Panel
        {
            Dock = DockStyle.Top,
            Height = Px(28),
            BackColor = PaneBack,
            Padding = new Padding(0, Px(4), 0, 0)
        };
        row3.Controls.Add(searchHost);

        _actionBar.Controls.Add(row3);
        _actionBar.Controls.Add(row2);
        _actionBar.Controls.Add(row1);
    }

    private void BuildBanner()
    {
        _banner.Dock = DockStyle.Top;
        _banner.Height = Px(30);
        _banner.Text = "AI evaluation complete — Click here to reload sheet";
        _banner.TextAlign = ContentAlignment.MiddleCenter;
        _banner.AutoEllipsis = true;
        _banner.BackColor = SuccessSoft;
        _banner.ForeColor = SuccessFore;
        _banner.Font = new Font(Font, FontStyle.Bold);
        _banner.BorderStyle = BorderStyle.FixedSingle;
        _banner.Cursor = Cursors.Hand;
        _banner.Visible = false;
        _banner.Click += (_, _) =>
        {
            _banner.Visible = false;
            try { _onReloadRequested?.Invoke(); } catch (Exception ex) { AppLogger.Warn($"[FileTree] Reload callback failed: {ex.Message}"); }
        };
    }

    private static readonly object SeparatorTag = new();
    private static bool IsSeparator(TreeNode? n) => n != null && ReferenceEquals(n.Tag, SeparatorTag);
    private static TreeNode CreateSeparatorNode() => new(string.Empty) { Tag = SeparatorTag };

    private static readonly object LazyPlaceholderTag = new();
    private static bool IsLazyPlaceholder(TreeNode? n) => n != null && ReferenceEquals(n.Tag, LazyPlaceholderTag);
    private static TreeNode CreateLazyPlaceholderNode() => new(string.Empty) { Tag = LazyPlaceholderTag };
    private static bool HasLazyPlaceholder(TreeNode n) => n.Nodes.Count == 1 && IsLazyPlaceholder(n.Nodes[0]);

    private static int GetPinnedRank(FileTreeNodeDto dto)
    {
        if (!dto.IsFolder) return -1;
        string rel = (dto.RelativePath ?? string.Empty).Trim().Replace('\\', '/');
        string name = (dto.Name ?? string.Empty).Trim();
        if (rel.Equals("_Inbox/Projects", StringComparison.OrdinalIgnoreCase)
            || rel.Equals("_Inbox/Claims", StringComparison.OrdinalIgnoreCase)
            || rel.Equals("_Inbox/Vehicles", StringComparison.OrdinalIgnoreCase)
            || name.StartsWith("Pending", StringComparison.OrdinalIgnoreCase)) return 0;
        if (name.Equals("UNASSIGNED", StringComparison.OrdinalIgnoreCase)
            || name.StartsWith("Unassigned", StringComparison.OrdinalIgnoreCase)) return 1;
        if (name.Equals("Fuel Statements", StringComparison.OrdinalIgnoreCase)
            || name.Equals("Payment Vouchers", StringComparison.OrdinalIgnoreCase)) return 2;
        return -1;
    }

    private void Tree_DrawNode(object? sender, DrawTreeNodeEventArgs e)
    {
        if (e.Node == null || e.Bounds.IsEmpty) return;
        if (IsLazyPlaceholder(e.Node)) return;
        if (!IsSeparator(e.Node))
        {
            e.DrawDefault = false;
            bool selected = (e.State & TreeNodeStates.Selected) != 0;
            bool focused = _tree.Focused;
            Color back = selected ? (focused ? SystemColors.Highlight : AccentSoft) : _tree.BackColor;
            Color fore = selected ? (focused ? SystemColors.HighlightText : TextPrimary) : (e.Node.ForeColor.IsEmpty ? _tree.ForeColor : e.Node.ForeColor);
            var textRect = new Rectangle(e.Bounds.Left, e.Bounds.Top, Math.Max(e.Bounds.Width, _tree.ClientSize.Width - e.Bounds.Left), e.Bounds.Height);
            using (var bgBrush = new SolidBrush(back))
                e.Graphics.FillRectangle(bgBrush, textRect);
            TextRenderer.DrawText(e.Graphics, e.Node.Text, e.Node.NodeFont ?? _tree.Font, textRect, fore,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            return;
        }
        e.DrawDefault = false;
        using (var bg = new SolidBrush(_tree.BackColor))
            e.Graphics.FillRectangle(bg, new Rectangle(0, e.Bounds.Top, _tree.ClientSize.Width, e.Bounds.Height));
        int y = e.Bounds.Top + e.Bounds.Height / 2;
        using var pen = new Pen(CardBorder);
        e.Graphics.DrawLine(pen, Px(8), y, Math.Max(Px(8), _tree.ClientSize.Width - Px(8)), y);
    }

    private void BuildTree()
    {
        _tree.Dock = DockStyle.Fill;
        _treeCard.Dock = DockStyle.Fill;
        _treeCard.BackColor = CardBack;
        _treeCard.Padding = new Padding(Px(4));
        _treeCard.Paint += PaintBorder;
        _treeCard.Controls.Add(_tree);

        _tree.BorderStyle = BorderStyle.None;
        _tree.BackColor = CardBack;
        _tree.ForeColor = TextPrimary;
        _tree.ShowNodeToolTips = true;
        _tree.HideSelection = false;
        _tree.ShowLines = false;
        _tree.ShowRootLines = true;
        _tree.FullRowSelect = true;
        _tree.Indent = Px(16);
        _tree.ItemHeight = Px(24);
        _tree.AllowDrop = true;
        _tree.DrawMode = TreeViewDrawMode.OwnerDrawText;
        _tree.DrawNode += Tree_DrawNode;
        _tree.BeforeExpand += (_, e) => { if (e.Node != null) MaterializeChildren(e.Node); };
        _tree.BeforeSelect += (_, e) => { if (IsSeparator(e.Node)) e.Cancel = true; };
        _tree.AfterSelect += (_, _) => { UpdateTargetLabel(); UpdateOneDriveButtonState(); };
        _tree.NodeMouseDoubleClick += async (_, e) =>
        {
            if (e.Node?.Tag is FileTreeNodeDto { IsFolder: false } dto) await OpenReadOnlyAsync(dto);
        };
        _tree.NodeMouseClick += (_, e) =>
        {
            if (e.Node == null || IsSeparator(e.Node)) return;
            if (e.Button != MouseButtons.Right) return;
            _tree.SelectedNode = e.Node;
            var menu = BuildContextMenu(e.Node);
            menu.Show(_tree, e.Location);
        };
        _tree.DragOver += (_, e) =>
        {
            if (!CanAcceptDrop(e)) { e.Effect = DragDropEffects.None; return; }
            var node = _tree.GetNodeAt(_tree.PointToClient(new Point(e.X, e.Y)));
            if (node != null && IsSeparator(node)) { e.Effect = DragDropEffects.None; return; }
            var folderNode = node == null ? null : FolderOf(node);
            if (folderNode?.Tag is FileTreeNodeDto folderDto && IsYearGroup(folderDto))
            {
                e.Effect = DragDropEffects.None;
                return;
            }
            e.Effect = DragDropEffects.Copy;
            if (folderNode != null) _tree.SelectedNode = folderNode;
        };
        _tree.DragEnter += (_, e) => e.Effect = CanAcceptDrop(e) ? DragDropEffects.Copy : DragDropEffects.None;
        _tree.DragDrop += async (_, e) =>
        {
            var node = _tree.GetNodeAt(_tree.PointToClient(new Point(e.X, e.Y)));
            if (node != null && IsSeparator(node)) return;
            var folderNode = node == null ? null : FolderOf(node);
            if (folderNode?.Tag is FileTreeNodeDto folderDto && IsYearGroup(folderDto)) return;
            await HandleDropAsync(e, (folderNode?.Tag as FileTreeNodeDto)?.RelativePath);
        };
    }

    private void BuildStatus()
    {
        _footer.Dock = DockStyle.Bottom;
        _footer.Height = Px(24);
        _footer.BackColor = PaneBack;
        _statusLabel.Dock = DockStyle.Fill;
        _statusLabel.ForeColor = TextMuted;
        _statusLabel.BackColor = PaneBack;
        _statusLabel.AutoEllipsis = true;
        _statusLabel.UseMnemonic = false;
        _statusLabel.TextAlign = ContentAlignment.MiddleLeft;
        _statusLabel.Text = "Not loaded";
        _footer.Controls.Add(_statusLabel);
    }

    // =========================================================================
    // 3. UPLOAD BAR STATE
    // =========================================================================
    private void SetUploadExpanded(bool expanded)
    {
        _uploadExpanded = expanded;
        _uploadBody.Visible = expanded;
        UpdateUploadCardHeight();
        _uploadHeader.Invalidate();
        UpdateChevron();
    }

    private void UpdateChevron()
    {
        string header = (_managerKey ?? string.Empty).ToLowerInvariant() switch
        {
            "project" => "AI Import: Project / PO / LOA",
            "claim" => "AI Import: Claim Receipt / Invoice",
            "vehicle" => "AI Import: Fuel & Compliance",
            "staff" => "AI Import: Staff ID / Permit / Leave",
            "company" => "Upload: Company Certificates & Docs",
            "schedule" => "Upload: Schedule Sheet & Proof",
            _ => "AI Import & Upload"
        };
        _chevronButton.Text = (_uploadExpanded ? "▾  " : "▸  ") + header;
    }

    private void ApplyRuleStripStyle(bool readOnly)
    {
        _targetLabel.BackColor = readOnly ? CardBack : Color.FromArgb(254, 247, 224);
        _targetLabel.ForeColor = readOnly ? TextMuted : WarnFore;
    }

    private void UpdateDropLabel()
    {
        if (IsReadOnly()) { _dropLabel.Text = "Read-Only Mode (Browse Only)"; return; }
        _dropLabel.Text = (_managerKey ?? string.Empty).ToLowerInvariant() switch
        {
            "project" => "Drop PO / LOA / Project Folder (.zip) here\nto create a new project",
            "claim" => "Drop Receipt / Invoice here to create a new claim\n(or drop onto a project folder below → 05_Claims)",
            "vehicle" => "Drop Fuel Statement / Compliance PDF here\nto add new odometer or compliance entries",
            "staff" => "Drop IC, Passport, Work Permit, License, or MC/Leave here\nto auto-extract and file under Staff Profile",
            "company" => "Drop SSM, CIDB, SPAN, MOF, Bank Statement or LOA here\nto file under Companies/",
            "schedule" => "Drop Manual Schedule Sheet or Proof Photo here\n(auto-filed into YYYY / YYYY-MM / YYYY-MM-DD)",
            _ => "Drop files, folders, or .zip here\nto create a new entry"
        };
    }

    private void SetDropHighlight(bool on)
    {
        if (_dropHighlight == on) return;
        _dropHighlight = on;
        _dropZone.BackColor = on ? AccentSoft : PaneBack;
        _dropZone.Invalidate();
    }

    private void DropZone_Paint(object? sender, PaintEventArgs e)
    {
        var r = _dropZone.ClientRectangle;
        r.Width -= 1; r.Height -= 1;
        using var pen = new Pen(_dropHighlight ? Accent : CardBorder, 1.5f) { DashStyle = DashStyle.Dash };
        e.Graphics.DrawRectangle(pen, r);
    }

    private static bool IsReadOnly()
    {
        try { return AuthContext.IsCurrentWorkbookReadOnly; } catch { return false; }
    }

    private bool CanAcceptDrop(DragEventArgs e) =>
        !IsReadOnly() && !_busy && e.Data?.GetDataPresent(DataFormats.FileDrop) == true;

    private void DropTarget_DragEnter(object? sender, DragEventArgs e)
    {
        if (CanAcceptDrop(e))
        {
            e.Effect = DragDropEffects.Copy;
            SetDropHighlight(true);
        }
        else
        {
            e.Effect = DragDropEffects.None;
        }
    }

    private void ApplyReadOnlyState()
    {
        bool ro = IsReadOnly();
        _uploadFilesButton.Enabled = !ro;
        _uploadFolderButton.Enabled = !ro;
        _dropZone.AllowDrop = !ro;
        _dropLabel.AllowDrop = !ro;
        _tree.AllowDrop = !ro;
        _searchBox.PlaceholderText = (_managerKey ?? string.Empty).ToLowerInvariant() switch
        {
            "schedule" => "Search date, staff ID or file…",
            "vehicle" => "Search plate, category or file…",
            "staff" => "Search staff ID, name or file…",
            "company" => "Search company, category or file…",
            "claim" => "Search claim ID, PV or file…",
            _ => "Search project code or file…"
        };
        UpdateDropLabel();
        UpdateChevron();
        _uploadCard.Visible = !ro;
        UpdateTargetLabel();
        UpdateOneDriveButtonState();
    }

    private static bool CanOpenInOneDrive(FileTreeNodeDto? dto)
    {
        if (dto == null || string.IsNullOrWhiteSpace(dto.RelativePath) || IsYearGroup(dto)) return false;
        string rel = dto.RelativePath.Trim().Replace('\\', '/').TrimStart('/');
        if (rel.Length == 0) return false;
        if (rel.Equals("_Inbox", StringComparison.OrdinalIgnoreCase) ||
            rel.StartsWith("_Inbox/", StringComparison.OrdinalIgnoreCase)) return false;
        return true;
    }

    private void UpdateOneDriveButtonState()
    {
        if (IsDisposed) return;
        _oneDriveButton.Enabled = !_busy;
    }

    private static TreeNode? FolderOf(TreeNode node)
    {
        var n = node;
        while (n != null)
        {
            if (n.Tag is FileTreeNodeDto { IsFolder: true }) return n;
            n = n.Parent;
        }
        return null;
    }

    private void UpdateTargetLabel()
    {
        ApplyRuleStripStyle(IsReadOnly());
        if (IsReadOnly()) { _targetLabel.Text = "Read-Only Mode (Browse Only)"; return; }
        if (string.Equals(_managerKey, "vehicle", StringComparison.OrdinalIgnoreCase))
            _targetLabel.Text = "Rule: Upload comes first — statements & certs are auto-parsed and filed by AI.";
        else if (IsClaimMode())
            _targetLabel.Text = "Rule: Upload comes first. Rows typed without a receipt stay Draft (uncommitted).";
        else if (string.Equals(_managerKey, "staff", StringComparison.OrdinalIgnoreCase))
            _targetLabel.Text = "Master profiles sync from SQL Payroll — uploaded permits, licenses & leave docs are auto-parsed by AI.";
        else if (IsScheduleMode())
            _targetLabel.Text = "Auto-filed by date (0 AI tokens) under ScheduleSheets or AttendanceProofs.";
        else
            _targetLabel.Text = "Rule: Upload comes first. Rows typed without a file stay Draft (uncommitted).";
    }

    // =========================================================================
    // 4. TREE LOAD / RENDER
    // =========================================================================
    /// <summary>Loads (or reloads) the server tree. Safe to call repeatedly.</summary>
    public async Task LoadTreeAsync(bool refresh = true)
    {
        if (IsDisposed || string.IsNullOrEmpty(_managerKey)) return;
        ApplyReadOnlyState();
        try
        {
            SetStatus("Loading…");
            var tree = await FileTreeClient.GetTreeAsync(_managerKey, refresh, CanSeeDuplicates());
            if (IsDisposed) return;
            _lastTree = tree;
            _offlineNotice = null;
            RebuildTree();
            UpdatePollingState();
        }
        catch (Exception ex)
        {
            if (IsDisposed) return;
            _offlineNotice = ServerEnvironment.IsOffline ? "Offline — server file tree unavailable" : "Server unavailable: " + ex.Message;
            AppLogger.Warn($"[FileTree] Load failed: {ex.Message}");
            _pollTimer.Stop();
            UpdateStatusText();
        }
    }

    private bool PassesFilter(FileTreeNodeDto n) => _filterCombo.SelectedIndex switch
    {
        1 => n.TrackingState is "New" or "Evaluating",
        2 => n.TrackingState == "DraftFolder",
        3 => n.TrackingState == "PreExisting",
        4 => n.TrackingState == "Failed",
        _ => true
    };

    private bool IsClaimMode() => string.Equals(_managerKey, "claim", StringComparison.OrdinalIgnoreCase);

    private bool IsScheduleMode() => string.Equals(_managerKey, "schedule", StringComparison.OrdinalIgnoreCase);

    private static string NormalizeRelPath(string? path) =>
        (path ?? string.Empty).Trim().Replace('\\', '/').Trim('/');

    /// <summary>AttendanceProofs / ScheduleSheets root folders (their subtrees are sorted newest date first).</summary>
    private static bool IsDatedScheduleRoot(FileTreeNodeDto dto)
    {
        if (!dto.IsFolder) return false;
        string rel = NormalizeRelPath(dto.RelativePath);
        return rel.Equals("AttendanceProofs", StringComparison.OrdinalIgnoreCase)
            || rel.Equals("ScheduleSheets", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsUnderDatedScheduleRoot(FileTreeNodeDto dto)
    {
        string rel = NormalizeRelPath(dto.RelativePath);
        return rel.StartsWith("AttendanceProofs/", StringComparison.OrdinalIgnoreCase)
            || rel.StartsWith("ScheduleSheets/", StringComparison.OrdinalIgnoreCase);
    }

    private static readonly string[] DatedFolderFormats = { "yyyy-MM-dd", "yyyy-MM", "yyyy", "dd-MM-yyyy" };

    private static DateTime? ParseFolderDate(string? name)
    {
        string n = (name ?? string.Empty).Trim();
        if (n.Length == 0) return null;
        return DateTime.TryParseExact(n, DatedFolderFormats, System.Globalization.CultureInfo.InvariantCulture,
            System.Globalization.DateTimeStyles.None, out var d) ? d : null;
    }

    /// <summary>Date-descending (parsed folder name), then ModifiedAt descending, then Name ascending.</summary>
    private static IEnumerable<FileTreeNodeDto> SortDateDescending(IEnumerable<FileTreeNodeDto> children) =>
        children
            .OrderByDescending(c => ParseFolderDate(c.Name) ?? DateTime.MinValue)
            .ThenByDescending(c => c.ModifiedAt ?? DateTime.MinValue)
            .ThenBy(c => c.Name ?? string.Empty, StringComparer.OrdinalIgnoreCase);

    private static bool IsYearGroup(FileTreeNodeDto dto) =>
        string.Equals(dto.TrackingState, "YearGroup", StringComparison.OrdinalIgnoreCase) ||
        (dto.RelativePath ?? string.Empty).StartsWith("__year__/", StringComparison.OrdinalIgnoreCase);

    private static bool MatchesSearchTerms(FileTreeNodeDto n, string[] terms)
    {
        if (terms.Length == 0) return true;
        const StringComparison cmp = StringComparison.OrdinalIgnoreCase;
        return terms.All(t =>
            (n.Name ?? string.Empty).Contains(t, cmp) ||
            (n.LinkedEntityId ?? string.Empty).Contains(t, cmp) ||
            (n.RelativePath ?? string.Empty).Contains(t, cmp));
    }

    private bool HasVisibleNode(FileTreeNodeDto n, string[] terms, bool ancestorMatchedSearch)
    {
        bool selfSearch = ancestorMatchedSearch || MatchesSearchTerms(n, terms);
        if (!n.IsFolder) return selfSearch && PassesFilter(n);
        if (_filterCombo.SelectedIndex <= 0)
            return selfSearch || n.Children.Any(c => HasVisibleNode(c, terms, false));
        return (selfSearch && PassesFilter(n)) || n.Children.Any(c => HasVisibleNode(c, terms, selfSearch));
    }

    private static void ExpandAllWithChildren(TreeNodeCollection nodes)
    {
        foreach (TreeNode n in nodes)
        {
            if (n.Nodes.Count > 0) { n.Expand(); ExpandAllWithChildren(n.Nodes); }
        }
    }

    private void RebuildTree()
    {
        if (_lastTree == null) { UpdateStatusText(); return; }

        string[] terms = _searchBox.Text.Trim().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        bool lazy = terms.Length == 0;

        string? keepPath = (_tree.SelectedNode?.Tag as FileTreeNodeDto)?.RelativePath;
        var expanded = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        CollectExpanded(_tree.Nodes, expanded);
        bool first = _tree.Nodes.Count == 0;

        _tree.BeginUpdate();
        try
        {
            _tree.Nodes.Clear();
            var visibleRoots = _lastTree.Nodes.Where(d => HasVisibleNode(d, terms, false)).ToList();
            var pinned = visibleRoots.Select((d, i) => (Dto: d, Rank: GetPinnedRank(d), Index: i))
                .Where(x => x.Rank >= 0).OrderBy(x => x.Rank).ThenBy(x => x.Index).Select(x => x.Dto).ToList();
            var regular = visibleRoots.Where(d => GetPinnedRank(d) < 0).ToList();
            foreach (var dto in pinned)
                _tree.Nodes.Add(CreateNode(dto, terms, false, lazy));
            if (pinned.Count > 0 && regular.Count > 0)
                _tree.Nodes.Add(CreateSeparatorNode());
            foreach (var dto in regular)
                _tree.Nodes.Add(CreateNode(dto, terms, false, lazy));

            TreeNode? toSelect = null;
            if (terms.Length > 0)
            {
                ExpandAllWithChildren(_tree.Nodes);
                RestoreState(_tree.Nodes, new HashSet<string>(StringComparer.OrdinalIgnoreCase), keepPath, false, ref toSelect);
            }
            else RestoreState(_tree.Nodes, expanded, keepPath, first, ref toSelect);
            if (toSelect != null) _tree.SelectedNode = toSelect;
        }
        finally { _tree.EndUpdate(); }

        UpdateTargetLabel();
        UpdateOneDriveButtonState();
        UpdateStatusText();

        if (_pendingFocusEntityId != null) TryApplyPendingFocus();
    }

    // =========================================================================
    // 4b. FOCUS ENTITY FOLDER
    // =========================================================================
    /// <summary>Selects/expands the folder for <paramref name="entityId"/> (applied once the tree is loaded).</summary>
    public void FocusEntity(string entityId, string? subfolderHint = null, bool focusTree = false, string? fileNameHint = null)
    {
        entityId = (entityId ?? string.Empty).Trim();
        if (entityId.Length == 0 && string.IsNullOrWhiteSpace(fileNameHint)) return;
        _pendingFocusEntityId = entityId;
        _pendingFocusSubfolderHint = subfolderHint;
        _pendingFocusFileNameHint = string.IsNullOrWhiteSpace(fileNameHint) ? null : fileNameHint.Trim();
        _pendingFocusStealFocus = focusTree;
        _pendingFocusRetriedRefresh = false;
        _focusNotice = null;
        if (_lastTree != null) TryApplyPendingFocus();
    }

    /// <summary>
    /// Queues the focus and reloads the tree. Unlike <see cref="FocusEntity"/> it does not apply the focus to the
    /// stale <c>_lastTree</c>; <c>RebuildTree()</c> applies it once the fresh tree (with the new upload) arrives.
    /// </summary>
    public void QueueFocusAndRefresh(string entityId, string? subfolderHint = null, bool focusTree = false, string? fileNameHint = null)
    {
        entityId = (entityId ?? string.Empty).Trim();
        if (entityId.Length == 0 && string.IsNullOrWhiteSpace(fileNameHint)) return;
        _pendingFocusEntityId = entityId;
        _pendingFocusSubfolderHint = subfolderHint;
        _pendingFocusFileNameHint = string.IsNullOrWhiteSpace(fileNameHint) ? null : fileNameHint.Trim();
        _pendingFocusStealFocus = focusTree;
        _pendingFocusRetriedRefresh = true;
        _focusNotice = null;
        _ = LoadTreeAsync(refresh: true);
    }

    private static bool IsFolderNode(TreeNode n) => n.Tag is FileTreeNodeDto { IsFolder: true };

    private static IEnumerable<TreeNode> Descendants(TreeNodeCollection nodes)
    {
        foreach (TreeNode n in nodes)
        {
            yield return n;
            foreach (var c in Descendants(n.Nodes)) yield return c;
        }
    }

    private static bool NameMatchesEntity(string name, string id)
    {
        const StringComparison cmp = StringComparison.OrdinalIgnoreCase;
        return name.Equals(id, cmp) || name.StartsWith(id + " ", cmp) || name.StartsWith(id + "_", cmp)
            || name.StartsWith(id + "-", cmp) || name.StartsWith(id + " —", cmp);
    }

    private TreeNode? FindEntityNode(string id)
    {
        if (_lastTree == null) return null;
        return MaterializeDtoPath(FindEntityDtoPath(_lastTree.Nodes, id));
    }

    /// <summary>Materializes lazy children down a DTO path and returns the matching tree node (null when filtered out).</summary>
    private TreeNode? MaterializeDtoPath(List<FileTreeNodeDto>? path)
    {
        if (path == null || path.Count == 0) return null;

        TreeNode? cur = null;
        TreeNodeCollection level = _tree.Nodes;
        foreach (var dto in path)
        {
            if (cur != null) MaterializeChildren(cur);
            TreeNode? next = null;
            foreach (TreeNode n in level)
                if (ReferenceEquals(n.Tag, dto)) { next = n; break; }
            if (next == null) return null; // filtered out of the current view
            cur = next;
            level = cur.Nodes;
        }
        return cur;
    }

    /// <summary>
    /// DTO path (root → file) of the first non-folder node whose name / file name equals <paramref name="fileNameHint"/>
    /// (or whose normalized relative path equals it when the hint contains a path separator).
    /// </summary>
    private static List<FileTreeNodeDto>? FindFileDtoPath(IEnumerable<FileTreeNodeDto> roots, string fileNameHint)
    {
        const StringComparison cmp = StringComparison.OrdinalIgnoreCase;
        string hint = fileNameHint.Trim();
        if (hint.Length == 0) return null;
        bool hasPath = hint.Contains('/') || hint.Contains('\\');
        string hintPath = hasPath ? NormalizeRelPath(hint) : string.Empty;

        List<FileTreeNodeDto>? Walk(IEnumerable<FileTreeNodeDto> nodes, List<FileTreeNodeDto> parent)
        {
            foreach (var d in nodes)
            {
                var p = new List<FileTreeNodeDto>(parent) { d };
                if (!d.IsFolder)
                {
                    string rel = (d.RelativePath ?? string.Empty).Replace('\\', '/');
                    if (string.Equals(d.Name, hint, cmp)
                        || string.Equals(Path.GetFileName(rel), hint, cmp)
                        || (hasPath && string.Equals(NormalizeRelPath(rel), hintPath, cmp)))
                        return p;
                }
                if (d.Children.Count > 0)
                {
                    var r = Walk(d.Children, p);
                    if (r != null) return r;
                }
            }
            return null;
        }
        return Walk(roots, new List<FileTreeNodeDto>());
    }

    private List<FileTreeNodeDto>? FindEntityDtoPath(IEnumerable<FileTreeNodeDto> roots, string id)
    {
        var all = new List<(FileTreeNodeDto Dto, List<FileTreeNodeDto> Path)>();
        void Walk(IEnumerable<FileTreeNodeDto> nodes, List<FileTreeNodeDto> parent)
        {
            foreach (var d in nodes)
            {
                var p = new List<FileTreeNodeDto>(parent) { d };
                all.Add((d, p));
                if (d.Children.Count > 0) Walk(d.Children, p);
            }
        }
        Walk(roots, new List<FileTreeNodeDto>());

        if (long.TryParse(id, out long fid))
        {
            var f = all.FirstOrDefault(x => !x.Dto.IsFolder && x.Dto.FileId == fid);
            if (f.Dto != null) return f.Path;
        }
        var hit = all.FirstOrDefault(x => x.Dto.IsFolder &&
            string.Equals(x.Dto.LinkedEntityId, id, StringComparison.OrdinalIgnoreCase));
        if (hit.Dto != null) return hit.Path;

        hit = all.FirstOrDefault(x => x.Dto.IsFolder && NameMatchesEntity(x.Dto.Name ?? string.Empty, id));
        if (hit.Dto != null) return hit.Path;

        var any = all.FirstOrDefault(x => string.Equals(x.Dto.LinkedEntityId, id, StringComparison.OrdinalIgnoreCase));
        if (any.Dto != null)
        {
            var p = any.Path;
            for (int i = p.Count - 1; i >= 0; i--)
                if (p[i].IsFolder) return p.GetRange(0, i + 1);
            return p;
        }

        // Relative path (e.g. "AttendanceProofs/2026/2026-12/2026-12-15" or a file path).
        string wantPath = NormalizeRelPath(id);
        if (wantPath.Length == 0) return null;
        hit = all.FirstOrDefault(x => string.Equals(NormalizeRelPath(x.Dto.RelativePath), wantPath, StringComparison.OrdinalIgnoreCase));
        if (hit.Dto != null) return hit.Path;

        // Schedule: worker subfolder not uploaded yet -> fall back to its parent date folder.
        if (IsScheduleMode())
        {
            int slash = wantPath.LastIndexOf('/');
            if (slash > 0)
            {
                string parentPath = wantPath[..slash];
                hit = all.FirstOrDefault(x => x.Dto.IsFolder &&
                    string.Equals(NormalizeRelPath(x.Dto.RelativePath), parentPath, StringComparison.OrdinalIgnoreCase));
                if (hit.Dto != null) return hit.Path;
            }
        }
        return null;
    }

    private void TryApplyPendingFocus()
    {
        string? id = _pendingFocusEntityId;
        string? fileHint = _pendingFocusFileNameHint;
        bool hasFileHint = !string.IsNullOrWhiteSpace(fileHint);
        if ((string.IsNullOrEmpty(id) && !hasFileHint) || IsDisposed) return;
        id ??= string.Empty;

        var target = id.Length > 0 ? FindEntityNode(id) : null;
        bool exactFile = false;
        if (hasFileHint && _lastTree != null)
        {
            if (target != null && IsFolderNode(target))
            {
                var prefix = new List<FileTreeNodeDto>();
                for (var t = target; t != null; t = t.Parent)
                    if (t.Tag is FileTreeNodeDto td) prefix.Insert(0, td);
                var sub = prefix.Count > 0 ? FindFileDtoPath(prefix[^1].Children, fileHint!) : null;
                if (sub != null)
                {
                    var fileNode = MaterializeDtoPath(prefix.Concat(sub).ToList());
                    if (fileNode != null) { target = fileNode; exactFile = true; }
                }
            }
            else if (target == null)
            {
                var fileNode = MaterializeDtoPath(FindFileDtoPath(_lastTree.Nodes, fileHint!));
                if (fileNode != null) { target = fileNode; exactFile = true; }
            }
        }

        if (target == null)
        {
            if (_filterCombo.SelectedIndex != 0)
            {
                _filterCombo.SelectedIndex = 0; // triggers RebuildTree(), which retries
                return;
            }
            string label = id.Length > 0 ? id : fileHint!;
            if (!_pendingFocusRetriedRefresh)
            {
                _pendingFocusRetriedRefresh = true;
                SetStatus($"Refreshing to look for '{label}'...");
                _ = LoadTreeAsync(refresh: true);
                return;
            }
            _pendingFocusEntityId = null;
            _pendingFocusSubfolderHint = null;
            _pendingFocusFileNameHint = null;
            _pendingFocusStealFocus = false;
            _pendingFocusRetriedRefresh = false;
            _focusNotice = $"Folder for '{label}' not found on server (local draft or no folder yet).";
            SetStatus(_focusNotice);
            return;
        }

        _pendingFocusRetriedRefresh = false;
        _focusNotice = null;

        string? hint = _pendingFocusSubfolderHint;
        bool stealFocus = _pendingFocusStealFocus;
        _pendingFocusStealFocus = false;
        _pendingFocusEntityId = null;
        _pendingFocusSubfolderHint = null;
        _pendingFocusFileNameHint = null;

        if (!exactFile)
        {
            MaterializeChildren(target);
            if (!string.IsNullOrWhiteSpace(hint))
            {
                var child = target.Nodes.Cast<TreeNode>().FirstOrDefault(c => c.Tag is FileTreeNodeDto { IsFolder: true } d &&
                    (d.Name ?? string.Empty).Contains(hint, StringComparison.OrdinalIgnoreCase));
                if (child != null) target = child;
            }
        }

        for (var p = target.Parent; p != null; p = p.Parent) p.Expand();
        if (IsFolderNode(target)) target.Expand();
        _tree.SelectedNode = target;
        target.EnsureVisible();
        if (stealFocus) _tree.Focus();
    }

    private static void CollectExpanded(TreeNodeCollection nodes, HashSet<string> set)
    {
        foreach (TreeNode n in nodes)
        {
            if (n.IsExpanded && n.Tag is FileTreeNodeDto d) set.Add(d.RelativePath);
            if (!HasLazyPlaceholder(n)) CollectExpanded(n.Nodes, set);
        }
    }

    private static bool ShouldAutoExpandOnFirstLoad(FileTreeNodeDto dto)
    {
        if (!dto.IsFolder) return false;
        string rel = (dto.RelativePath ?? string.Empty).Trim().Replace('\\', '/');
        string name = (dto.Name ?? string.Empty).Trim();
        return rel.Equals("_Inbox/Projects", StringComparison.OrdinalIgnoreCase)
            || rel.Trim('/').Equals("AttendanceProofs", StringComparison.OrdinalIgnoreCase)
            || rel.Trim('/').Equals("ScheduleSheets", StringComparison.OrdinalIgnoreCase)
            || rel.Equals("_Inbox/Claims", StringComparison.OrdinalIgnoreCase)
            || rel.Equals("_Inbox/Vehicles", StringComparison.OrdinalIgnoreCase)
            || name.StartsWith("Pending", StringComparison.OrdinalIgnoreCase)
            || name.Equals("UNASSIGNED", StringComparison.OrdinalIgnoreCase)
            || name.StartsWith("Unassigned", StringComparison.OrdinalIgnoreCase)
            || name.StartsWith("Unmatched", StringComparison.OrdinalIgnoreCase)
            || name.StartsWith("Blocked", StringComparison.OrdinalIgnoreCase);
    }

    private void RestoreState(TreeNodeCollection nodes, HashSet<string> expanded, string? keepPath, bool expandTop, ref TreeNode? sel)
    {
        foreach (TreeNode n in nodes)
        {
            if (n.Tag is FileTreeNodeDto d)
            {
                if (expanded.Contains(d.RelativePath) || (expandTop && ShouldAutoExpandOnFirstLoad(d)))
                {
                    MaterializeChildren(n);
                    n.Expand();
                }
                if (keepPath != null && string.Equals(d.RelativePath, keepPath, StringComparison.OrdinalIgnoreCase)) sel = n;
            }
            if (!HasLazyPlaceholder(n))
                RestoreState(n.Nodes, expanded, keepPath, expandTop, ref sel);
        }
    }

    private void ShowHelp()
    {
        if (IsScheduleMode())
        {
            MessageBox.Show(this,
                "1. ATTENDANCE PROOFS\n" +
                "   Telegram / WhatsApp check-in photos and manually attached proofs are filed under AttendanceProofs / <Year> / <Month> / <Date>/ (files prefixed with the Staff ID). Schedule sheets go under ScheduleSheets / <Year> / <Month> / <Date>/. Newest dates are listed first.\n\n" +
                "2. VIEW OR ATTACH PROOF FROM EXCEL\n" +
                "   Double-click (or use the ▾ dropdown on) a 'Photo / Proof' cell in Attendance Entries (jump there from any Daily Attendances cell via Details → Source tab) to view the photo, AI verification and GPS pin, approve the entry, or attach a missing proof. Selecting the cell highlights its folder here.\n\n" +
                "3. SCHEDULE SHEETS\n" +
                "   Clicking Print Schedule or Push Schedule (Telegram) automatically saves a combined historical PDF copy (Schedule_<Date>.pdf) under ScheduleSheets / <Year> / <Month> / <Date>/ while keeping database records as the source of truth. You can also drop hand-written or scanned schedule sheets here.\n\n" +
                "4. BROWSING FILES\n" +
                "   Double-click any file to open it read-only, or right-click → 'Jump to Row in Excel' to switch the board to that date and select the worker's row.",
                "How to Use Server Files — Schedule Manager", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (string.Equals(_managerKey, "vehicle", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this,
                "1. NEW ENTRIES START WITH AN UPLOAD (FUEL & COMPLIANCE)\n" +
                "   Drag & drop fuel statements (PETRONAS SmartPay / Shell Fleet Hub PDFs, CSV/Excel, or .zip) into the dropzone above. Statements are automatically parsed, deduplicated, reconciled (hour-meters, cross-card matching, Odometer Before), and filed under Fuel Statements / <Year>/. Unknown formats fall back to AI.\n\n" +
                "2. REFRESH EXCEL\n" +
                "   Click the green reload banner once processing finishes to refresh OdometersTable.\n\n" +
                "3. FAILED FILES\n" +
                "   If a file shows [Eval Failed], hover over it for details, then right-click → 'Re-evaluate File with AI'.\n\n" +
                "4. BROWSING FILES\n" +
                "   Double-click any file to open it read-only, or right-click → 'Jump to Row in Excel'.",
                "How to Use Server Files — Vehicle Manager", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (string.Equals(_managerKey, "staff", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this,
                "1. MASTER PROFILES SYNC FROM SQL PAYROLL\n" +
                "   Staff master records (name, IC, position, company) are synced from SQL Payroll — you do not create staff by uploading.\n\n" +
                "2. AI IMPORT: STAFF DOCUMENTS\n" +
                "   Drag & drop IC / MyKad, Passport, Work Permit (PLKS / FOMEMA), Driving or Skill Licenses, and MC / Leave forms into the AI Import & Upload drawer above. AI extracts the document number, expiry and details, then links the file under StaffProfiles / <StaffID>/.\n\n" +
                "3. FAILED FILES\n" +
                "   If a file shows [Eval Failed], hover over it for details, then right-click → 'Re-evaluate File with AI'.\n\n" +
                "4. BROWSING FILES\n" +
                "   Double-click any file to open it read-only, or right-click → 'Jump to Row in Excel'.",
                "How to Use Server Files — Staff Manager", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (string.Equals(_managerKey, "company", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this,
                "1. BROWSING COMPANY FILES\n" +
                "   The tree shows /srv/SKSB_Files/Companies/, one folder per company.\n\n" +
                "2. UPLOADING\n" +
                "   Drag & drop company certificates (SSM, CIDB, SPAN, MOF), bank statements or LOA into the upload drawer above to file them under Companies/.\n\n" +
                "3. OPENING FILES\n" +
                "   Double-click any file to open it read-only.",
                "How to Use Server Files — Company Manager", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        bool project = !string.Equals(_managerKey, "claim", StringComparison.OrdinalIgnoreCase);
        string title = project ? "How to Use Server Files — Project Manager" : "How to Use Server Files — Claim Manager";
        string body = project
            ? "1. NEW ENTRIES START WITH AN UPLOAD (REQUIRED)\n   To create a new project, drag & drop its PO/LOA PDF, project folder (with CLAIM & GAMBAR photos), or OneDrive .zip into the dropzone above. AI reads the document, creates the project row automatically, and files all sibling documents and photos into the right subfolders.\n\n" +
              "2. NO UPLOAD = DRAFT (UNCOMMITTED)\n   Typing a project directly in Excel without a file only saves a local Draft on your PC (not committed to the server). Upload the PO/LOA via the dropzone or right-click → 'Upload File(s) Here' to commit it and unlock Active status.\n\n" +
              "3. FIXING AI DETAILS OR FAILED FILES\n" +
              "   • Click the green reload banner once AI finishes, then edit any cell directly in Excel and Save.\n" +
              "   • If a file shows [Eval Failed], hover over it for details, then right-click → 'Re-evaluate File with AI' (retries in Vision mode).\n\n" +
              "4. BROWSING FILES\n" +
              "   Double-click any file to open a read-only copy, or right-click → 'Jump to Row in Excel'. Files are read-only and upload-only so nothing can be accidentally deleted."
            : "1. NEW CLAIMS START WITH AN UPLOAD (REQUIRED)\n   Drag & drop receipts/invoices directly onto a Project folder below (filed into 05_Claims with Project ID pre-filled), or drop into the top dropzone to send to Inbox (auto-sorted by AI). AI creates the claim row automatically.\n\n" +
              "2. NO UPLOAD = DRAFT (UNCOMMITTED)\n   Typing a claim directly in Excel without a receipt only keeps it as an uncommitted Draft. Upload the receipt onto the left pane (or its Draft folder) to commit it.\n\n" +
              "3. FAILED FILES\n" +
              "   If a file shows [Eval Failed], hover over it for details, then right-click → 'Re-evaluate File with AI' (Vision mode).\n\n" +
              "4. BROWSING FILES\n" +
              "   Double-click any file to open a read-only copy, or right-click → 'Jump to Row in Excel'. Files are upload-only so nothing can be accidentally deleted.";
        MessageBox.Show(this, body, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private TreeNode CreateNode(FileTreeNodeDto dto, string[] terms, bool ancestorMatchedSearch, bool lazy = false)
    {
        bool selfSearch = ancestorMatchedSearch || MatchesSearchTerms(dto, terms);
        bool yearGroup = IsYearGroup(dto);
        bool claimProject = dto.IsFolder && IsClaimMode() &&
            string.Equals(dto.LinkedEntityType, "Project", StringComparison.OrdinalIgnoreCase);

        var (suffix, color) = dto.TrackingState switch
        {
            "DraftFolder" => ("  [Draft — Waiting for File]", WarnFore),
            "New" => ("  [New]", SuccessFore),
            "Evaluating" => ("  [Evaluating...]", Accent),
            "Linked" => (!string.IsNullOrWhiteSpace(dto.LinkedEntityId) ? $"  [{dto.LinkedEntityId}]" : string.Empty, TextPrimary),
            "PreExisting" => (string.Empty, TextMuted),
            "Failed" => ("  [Eval Failed]", DangerFore),
            "Duplicate" => ("  [Duplicate]", Color.FromArgb(180, 100, 0)),
            _ => (string.Empty, TextPrimary)
        };
        if (dto.TrackingState == "PreExisting"
            && !string.IsNullOrWhiteSpace(dto.EvalNote)
            && dto.EvalNote.StartsWith("Partial parse", StringComparison.OrdinalIgnoreCase))
        {
            suffix = "  [Partial]";
            color = WarnFore;
        }

        string icon = "📁 ";
        if (yearGroup)
        {
            suffix = $"  ({dto.Children.Count})";
            color = TextPrimary;
        }
        else if (claimProject && dto.Children.Count > 0 && suffix.Length == 0)
        {
            suffix = $"  ({dto.Children.Count})";
        }
        if (!dto.IsFolder)
        {
            string ext = Path.GetExtension(dto.Name ?? string.Empty).ToLowerInvariant();
            icon = ext is ".jpg" or ".jpeg" or ".png" or ".webp" or ".heic" ? "🖼 " : "📄 ";
        }

        var node = new TreeNode(icon + dto.Name + suffix)
        {
            Tag = dto,
            ForeColor = color
        };
        if (yearGroup)
            node.ToolTipText = IsReadOnly()
                ? $"{dto.Name} ({dto.Children.Count} project(s))"
                : $"{dto.Name} ({dto.Children.Count} project(s)) — expand and drop receipts onto a project.";
        else if (claimProject)
            node.ToolTipText = IsReadOnly()
                ? dto.Name
                : $"{dto.Name}\nDrop receipts/invoices here to upload directly into 05_Claims.";
        string? LastEvaluatedLine()
        {
            if (dto.EvaluatedAt.HasValue)
            {
                var localEval = dto.EvaluatedAt.Value.Kind == DateTimeKind.Local
                    ? dto.EvaluatedAt.Value
                    : DateTime.SpecifyKind(dto.EvaluatedAt.Value, DateTimeKind.Utc).ToLocalTime();
                return $"Last evaluated: {localEval:yyyy-MM-dd HH:mm}";
            }
            if (!dto.IsFolder && (dto.TrackingState == "Failed" ||
                dto.RelativePath.Contains("/Unmatched_Uploads/") ||
                dto.RelativePath.Contains("/Blocked_Uploads/") ||
                dto.TrackingState is "New" or "Evaluating"))
                return "Last evaluated: Never";
            return null;
        }

        if (dto.TrackingState == "Failed")
        {
            string rawErr = string.IsNullOrWhiteSpace(dto.EvalError) ? "Unknown evaluation error." : dto.EvalError.Trim();
            string? evalLine = LastEvaluatedLine();
            node.ToolTipText =
                "AI evaluation failed. How to proceed:\n" +
                "1. Right-click this file → 'Re-evaluate File with AI' (retries in high-detail Vision mode).\n" +
                "2. If it still fails (e.g. blurry scan or server spike), key the project/claim manually in Excel (it saves as Pending), then drag this file into its [Pending] folder to confirm it.\n\n" +
                (evalLine != null ? evalLine + "\n\n" : string.Empty) +
                "Technical details (Gemini):\n" + rawErr;
        }
        else if (!dto.IsFolder)
        {
            string modText = string.Empty;
            if (dto.ModifiedAt.HasValue)
            {
                var localMod = dto.ModifiedAt.Value.Kind == DateTimeKind.Local
                    ? dto.ModifiedAt.Value
                    : DateTime.SpecifyKind(dto.ModifiedAt.Value, DateTimeKind.Utc).ToLocalTime();
                modText = $" — {localMod:yyyy-MM-dd HH:mm}";
            }
            node.ToolTipText = $"{dto.Name} ({FormatSize(dto.FileSize)})" + modText;
            string? evalLine = LastEvaluatedLine();
            if (evalLine != null)
                node.ToolTipText += "\n" + evalLine;
            if (!string.IsNullOrWhiteSpace(dto.EvalNote))
                node.ToolTipText += "\n\n" + dto.EvalNote.Trim();
        }
        if (dto.IsFolder && string.IsNullOrEmpty(node.ToolTipText) &&
            string.Equals(dto.Name, "UNASSIGNED", StringComparison.OrdinalIgnoreCase))
            node.ToolTipText = "Documents where AI could not detect a printed vehicle plate on the page.\nHover over individual files to see the reason and source PDF.";

        if (lazy && dto.IsFolder)
        {
            if (dto.Children.Any(c => HasVisibleNode(c, terms, selfSearch)))
                node.Nodes.Add(CreateLazyPlaceholderNode());
            return node;
        }

        IEnumerable<FileTreeNodeDto> children = dto.Children.Where(c => HasVisibleNode(c, terms, selfSearch));
        // AttendanceProofs / ScheduleSheets: newest date folder first (whole subtree in Schedule Manager).
        if (dto.IsFolder && (IsDatedScheduleRoot(dto) || (IsScheduleMode() && IsUnderDatedScheduleRoot(dto))))
            children = SortDateDescending(children);
        foreach (var child in children)
            node.Nodes.Add(CreateNode(child, terms, selfSearch, lazy: false));
        return node;
    }

    private void MaterializeChildren(TreeNode node)
    {
        if (!HasLazyPlaceholder(node) || node.Tag is not FileTreeNodeDto dto) return;
        var terms = Array.Empty<string>();
        _tree.BeginUpdate();
        try
        {
            node.Nodes.Clear();
            IEnumerable<FileTreeNodeDto> children = dto.Children.Where(c => HasVisibleNode(c, terms, false));
            if (IsDatedScheduleRoot(dto) || (IsScheduleMode() && IsUnderDatedScheduleRoot(dto)))
                children = SortDateDescending(children);
            foreach (var child in children)
                node.Nodes.Add(CreateNode(child, terms, false, lazy: true));
        }
        finally { _tree.EndUpdate(); }
    }

    private static string FormatSize(long bytes) => bytes switch
    {
        < 1024 => $"{bytes} B",
        < 1024 * 1024 => $"{bytes / 1024.0:0.#} KB",
        _ => $"{bytes / 1024.0 / 1024.0:0.#} MB"
    };

    private void SetStatus(string text) { if (!IsDisposed) _statusLabel.Text = text; }

    private void UpdateStatusText()
    {
        if (IsDisposed) return;
        if (_offlineNotice != null) { _statusLabel.Text = _offlineNotice; return; }
        if (_focusNotice != null) { _statusLabel.Text = _focusNotice; return; }
        if (_lastTree == null) { _statusLabel.Text = "Not loaded"; return; }
        _statusLabel.Text =
            $"New {_lastTree.NewCount} · Evaluating {_lastTree.EvaluatingCount} · Drafts {_lastTree.DraftFoldersCount} · Failed {_lastTree.FailedCount} · {DateTime.Now:HH:mm:ss}";
    }

    // =========================================================================
    // 5. CONTEXT MENU & OPEN
    // =========================================================================
    private ContextMenuStrip BuildContextMenu(TreeNode node)
    {
        var dto = (FileTreeNodeDto)node.Tag;
        bool ro = IsReadOnly();
        var menu = new ContextMenuStrip();
        menu.Closed += (_, _) => BeginInvoke(new Action(menu.Dispose));

        if (!dto.IsFolder && IsScheduleMode())
        {
            // Schedule files are proofs / archived sheets: no project/vehicle assignment, AI re-evaluation or Report Generator.
            menu.Items.Add("Open (Read-Only)", null, async (_, _) => await OpenReadOnlyAsync(dto));
            if (CanOpenInOneDrive(dto))
                menu.Items.Add("Open in OneDrive", null, async (_, _) => await OpenNodeInOneDriveAsync(dto));
            menu.Items.Add("Download / Save As...", null, async (_, _) => await DownloadSaveAsAsync(dto));
            string rel = NormalizeRelPath(dto.RelativePath);
            bool datedPath = rel.StartsWith("AttendanceProofs/", StringComparison.OrdinalIgnoreCase)
                || rel.StartsWith("ScheduleSheets/", StringComparison.OrdinalIgnoreCase);
            if (!string.IsNullOrWhiteSpace(dto.LinkedEntityId) || datedPath)
            {
                string navId = !string.IsNullOrWhiteSpace(dto.LinkedEntityId) ? dto.LinkedEntityId!.Trim() : rel;
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add("Jump to Row in Excel", null, (_, _) =>
                {
                    try { _onNavigateToEntity?.Invoke(navId); }
                    catch (Exception ex) { AppLogger.Warn($"[FileTree] Navigate failed: {ex.Message}"); }
                });
            }
            return menu;
        }

        if (!dto.IsFolder)
        {
            menu.Items.Add("Open (Read-Only)", null, async (_, _) => await OpenReadOnlyAsync(dto));
            if (CanOpenInOneDrive(dto))
                menu.Items.Add("Open in OneDrive", null, async (_, _) => await OpenNodeInOneDriveAsync(dto));
            if (ProjectFileRecord.IsExcelFile(dto.Name ?? string.Empty) && dto.FileId.HasValue && !ro
                && !string.Equals(_managerKey, "vehicle", StringComparison.OrdinalIgnoreCase))
            {
                string? projectCode = ResolveProjectCode(node);
                menu.Items.Add("Edit in Report Generator", null, async (_, _) => await EditInReportGeneratorAsync(dto, projectCode));
                if (_editCopies.ContainsKey(dto.FileId.Value))
                    menu.Items.Add("Save Edits to Server", null, async (_, _) => await SaveEditsToServerAsync(dto));
            }
            menu.Items.Add("Download / Save As...", null, async (_, _) => await DownloadSaveAsAsync(dto));
            menu.Items.Add(new ToolStripSeparator());
            string targetNoun = IsVehicleMode() ? "Vehicle" : "Project";
            string assignLabel = IsUnassignedFile(dto) ? $"Assign to {targetNoun}..." : $"Reassign to {targetNoun}...";
            var assignItem = menu.Items.Add(assignLabel, null, async (_, _) => await AssignFileAsync(dto));
            assignItem.Enabled = !ro && !_busy;
            if (dto.TrackingState == "Duplicate")
            {
                if (!ro && CanSeeDuplicates() && dto.FileId.HasValue)
                    menu.Items.Add("Restore && Re-evaluate with AI", null, async (_, _) => await RestoreDuplicateAsync(dto));
            }
            else
            {
                var reeval = menu.Items.Add("Re-evaluate File with AI", null, async (_, _) => await EvaluateAsync(dto));
                reeval.Enabled = !ro;
            }
            if (!string.IsNullOrWhiteSpace(dto.LinkedEntityId))
            {
                string id = dto.LinkedEntityId!;
                menu.Items.Add("Jump to Row in Excel", null, (_, _) =>
                {
                    try { _onNavigateToEntity?.Invoke(id); }
                    catch (Exception ex) { AppLogger.Warn($"[FileTree] Navigate failed: {ex.Message}"); }
                });
            }
        }
        else
        {
            string folder = dto.RelativePath;
            if (IsYearGroup(dto))
            {
                menu.Items.Add("Evaluate Folder with AI", null, async (_, _) => await EvaluateAsync(dto)).Enabled = !ro && dto.Children.Count > 0;
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add("Refresh", null, async (_, _) => await LoadTreeAsync(true));
                return menu;
            }
            bool claimProject = IsClaimMode() &&
                string.Equals(dto.LinkedEntityType, "Project", StringComparison.OrdinalIgnoreCase);
            menu.Items.Add(claimProject ? "Upload Claim File(s) Here" : "Upload File(s) Here", null, async (_, _) => await UploadFilesViaDialogAsync(folder)).Enabled = !ro;
            menu.Items.Add(claimProject ? "Upload Claim Folder Here" : "Upload Folder Here", null, async (_, _) => await UploadFolderViaDialogAsync(folder)).Enabled = !ro;
            menu.Items.Add("Evaluate Folder with AI", null, async (_, _) => await EvaluateAsync(dto)).Enabled = !ro;
            if (CanOpenInOneDrive(dto))
                menu.Items.Add("Open in OneDrive", null, async (_, _) => await OpenNodeInOneDriveAsync(dto));
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Refresh", null, async (_, _) => await LoadTreeAsync(true));
        }
        return menu;
    }

    private async Task OpenReadOnlyAsync(FileTreeNodeDto dto)
    {
        try
        {
            SetStatus($"Downloading {dto.Name}…");
            string path = await FileTreeClient.DownloadToTempReadOnlyAsync(dto.RelativePath, dto.FileId);
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            UpdateStatusText();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[FileTree] Open failed: {ex.Message}");
            SetStatus("Open failed: " + ex.Message);
        }
    }

    private static string? ResolveProjectCode(TreeNode node)
    {
        for (var n = node; n != null; n = n.Parent)
            if (n.Tag is FileTreeNodeDto d && !string.IsNullOrWhiteSpace(d.LinkedEntityId)) return d.LinkedEntityId!.Trim();
        foreach (TreeNode c in node.Nodes)
            if (c.Tag is FileTreeNodeDto d && !string.IsNullOrWhiteSpace(d.LinkedEntityId)) return d.LinkedEntityId!.Trim();
        return null;
    }

    private static string SafeName(string name)
        => string.Concat(name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));

    private void ShowActionError(string message, Exception ex)
    {
        AppLogger.Warn($"[FileTree] {message}: {ex.Message}");
        SetStatus($"{message}: {ex.Message}");
        MessageBox.Show(this, $"{message}.\n\n{ex.Message}", "Server Files", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    private async Task EditInReportGeneratorAsync(FileTreeNodeDto dto, string? projectCode)
    {
        if (!dto.FileId.HasValue) return;
        long fileId = dto.FileId.Value;
        try
        {
            string path = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SKSB_App", "FileEdit",
                SafeName(string.IsNullOrWhiteSpace(projectCode) ? "General" : projectCode!), fileId.ToString(), SafeName(dto.Name ?? "file.xlsx"));

            bool download = true;
            if (File.Exists(path) && _editCopies.ContainsKey(fileId))
            {
                var choice = MessageBox.Show(this,
                    "A local edit copy is already open.\n\nYes = re-download the server version (discards unsaved local edits)\nNo = reopen the existing local copy\nCancel = do nothing",
                    "Edit Copy Exists", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (choice == DialogResult.Cancel) return;
                download = choice == DialogResult.Yes;
            }

            SetStatus($"Downloading {dto.Name}…");
            if (download) await ProjectFileClient.DownloadFileToPathAsync(fileId, path);
            _editCopies[fileId] = path;
            ReportGeneratorLauncher.OpenFile(path, new ReportLaunchContext(projectCode ?? string.Empty, fileId, SourceModule: _managerKey));
            SetStatus($"Opened '{dto.Name}' in Report Generator — right-click to Save Edits to Server.");
        }
        catch (Exception ex) { ShowActionError($"Could not open '{dto.Name}' for editing", ex); }
    }

    private async Task SaveEditsToServerAsync(FileTreeNodeDto dto)
    {
        if (!dto.FileId.HasValue || !_editCopies.TryGetValue(dto.FileId.Value, out string? localPath)) return;
        long fileId = dto.FileId.Value;
        string fileName = Path.GetFileName(localPath);
        try
        {
            if (!File.Exists(localPath))
            {
                MessageBox.Show(this, $"The local copy of '{fileName}' no longer exists.", "Save Edits to Server", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _editCopies.Remove(fileId);
                return;
            }
            try { using var probe = File.Open(localPath, FileMode.Open, FileAccess.Read, FileShare.None); }
            catch (IOException)
            {
                MessageBox.Show(this, $"Please save and close '{fileName}' in Excel first, then choose 'Save Edits to Server' again.",
                    "Save Edits to Server", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SetStatus($"Saving '{fileName}'…");
            await ProjectFileClient.UpdateFileContentAsync(fileId, localPath);
            _editCopies.Remove(fileId);
            await LoadTreeAsync(true);
            MessageBox.Show(this, $"'{fileName}' was saved to the server.", "Save Edits to Server", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex) { ShowActionError("Could not save edits to the server", ex); }
    }

    private async Task DownloadSaveAsAsync(FileTreeNodeDto dto)
    {
        using var dlg = new SaveFileDialog { FileName = dto.Name, Title = "Download / Save As", OverwritePrompt = true };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            SetStatus($"Downloading {dto.Name}…");
            await FileTreeClient.DownloadToPathAsync(dto.RelativePath, dlg.FileName, dto.FileId, makeReadOnly: false);
            SetStatus($"Downloaded '{Path.GetFileName(dlg.FileName)}'.");
        }
        catch (Exception ex) { ShowActionError($"Could not download '{dto.Name}'", ex); }
    }

    private async Task OpenRootInOneDriveAsync()
    {
        string rootRel = string.Equals(_managerKey, "vehicle", StringComparison.OrdinalIgnoreCase) ? "Vehicles" : string.Empty;
        string label = string.IsNullOrEmpty(rootRel) ? "OneDrive root folder" : "OneDrive Vehicles folder";
        await OpenPathInOneDriveAsync(rootRel, label);
    }

    private async Task OpenNodeInOneDriveAsync(FileTreeNodeDto dto)
        => await OpenPathInOneDriveAsync(dto.RelativePath, dto.Name);

    private async Task OpenPathInOneDriveAsync(string relativePath, string displayName)
    {
        if (_busy) return;
        SetBusy(true);
        try
        {
            SetStatus($"Opening '{displayName}' in OneDrive…");
            var link = await FileTreeClient.GetOneDriveLinkAsync(relativePath);
            if (link == null || string.IsNullOrWhiteSpace(link.OneDriveUrl))
            {
                UpdateStatusText();
                MessageBox.Show(this, "This item is not available in OneDrive yet (offline or waiting for the next sync). Please try again in a few minutes.",
                    "Open in OneDrive", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            Process.Start(new ProcessStartInfo(link.OneDriveUrl) { UseShellExecute = true });
            UpdateStatusText();
        }
        catch (Exception ex)
        {
            UpdateStatusText();
            ShowActionError("Could not open OneDrive", ex);
        }
        finally { SetBusy(false); }
    }

    // =========================================================================
    // 6. UPLOAD
    // =========================================================================
    private async Task UploadFilesViaDialogAsync(string? targetFolder)
    {
        if (IsReadOnly()) return;
        using var dlg = new OpenFileDialog { Multiselect = true, Title = "Select file(s) to upload" };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        await UploadAsync(dlg.FileNames.Select(f => (f, Path.GetFileName(f))).ToList(), targetFolder);
    }

    private async Task UploadFolderViaDialogAsync(string? targetFolder)
    {
        if (IsReadOnly()) return;
        using var dlg = new FolderBrowserDialog { Description = "Select a folder to upload", ShowNewFolderButton = false };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        await UploadAsync(CollectFolder(dlg.SelectedPath), targetFolder);
    }

    private static List<(string LocalPath, string RelativePath)> CollectFolder(string root)
    {
        string rootName = new DirectoryInfo(root).Name;
        var list = new List<(string, string)>();
        var pending = new Stack<string>();
        pending.Push(root);
        while (pending.Count > 0)
        {
            string dir = pending.Pop();
            try
            {
                foreach (var f in Directory.EnumerateFiles(dir))
                {
                    string rel = Path.GetRelativePath(root, f).Replace('\\', '/');
                    list.Add((f, $"{rootName}/{rel}"));
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[FileTree] Cannot read files in '{dir}': {ex.Message}");
            }
            try
            {
                foreach (var d in Directory.EnumerateDirectories(dir)) pending.Push(d);
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[FileTree] Cannot read subfolders of '{dir}': {ex.Message}");
            }
        }
        return list;
    }

    private async Task HandleDropAsync(DragEventArgs e, string? folder)
    {
        if (IsReadOnly() || e.Data?.GetData(DataFormats.FileDrop) is not string[] paths || paths.Length == 0) return;
        var files = new List<(string LocalPath, string RelativePath)>();
        foreach (var p in paths)
        {
            if (Directory.Exists(p)) files.AddRange(CollectFolder(p));
            else if (File.Exists(p)) files.Add((p, Path.GetFileName(p)));
        }
        await UploadAsync(files, folder);
    }

    private bool CanSeeDuplicates() =>
        AuthContext.CurrentSession?.IsAdmin == true || AuthContext.GetAccess(_managerKey) >= ManagerAccessLevel.EditFull;

    private async Task RestoreDuplicateAsync(FileTreeNodeDto dto)
    {
        if (_busy || !dto.FileId.HasValue || string.IsNullOrEmpty(_managerKey)) return;
        SetBusy(true);
        try
        {
            SetStatus($"Restoring {dto.Name}…");
            var res = await FileTreeClient.RestoreDuplicateAsync(_managerKey, dto.FileId.Value);
            SetStatus(res.Ok ? $"Restored {res.DisplayName}; queued for AI re-evaluation." : "Restore failed.");
            await LoadTreeAsync(true);
            _pendingReloadBanner = res.Ok;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[FileTree] Restore duplicate failed: {ex.Message}");
            SetStatus("Restore failed: " + ex.Message);
        }
        finally { SetBusy(false); }
    }

    private static string FormatUploadSummary(FileTreeUploadResponse res, string? routedDisplayName = null)
    {
        int dupCount = res.Items.Count(i => i.TrackingState == "Duplicate");
        string head = routedDisplayName != null
            ? $"Routed {res.UploadedCount} file(s) to {routedDisplayName}"
            : $"Uploaded {res.UploadedCount} file(s)";
        string tail = dupCount > 0 && routedDisplayName == null
            ? $"{dupCount} duplicate(s) flagged in _Duplicates"
            : $"{res.QueuedForEvalCount} queued for AI";
        string s = $"{head}; {tail}";
        if (res.Failures.Count > 0) s += $"; {res.Failures.Count} skipped/failed";
        return s + ".";
    }

    private void ReportUploadFailures(FileTreeUploadResponse res)
    {
        if (res.Failures.Count == 0) return;
        foreach (var f in res.Failures)
            AppLogger.Warn($"[FileTree] Upload skipped/failed '{f.FileName}': {f.Reason}");
        var lines = res.Failures.Take(10).Select(f => $"• {f.FileName}: {f.Reason}").ToList();
        if (res.Failures.Count > 10) lines.Add($"...and {res.Failures.Count - 10} more");
        MessageBox.Show(this, string.Join("\n", lines), "Some Files Could Not Be Uploaded",
            MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    private async Task UploadAsync(IReadOnlyList<(string LocalPath, string RelativePath)> files, string? targetFolder)
    {
        if (files.Count == 0 || _busy || string.IsNullOrEmpty(_managerKey)) return;

        if (string.IsNullOrWhiteSpace(targetFolder))
        {
            var mismatch = FileUploadClassifier.TryDetectManagerMismatch(_managerKey, files.Select(f => f.LocalPath));
            if (mismatch is { } mm && AuthContext.CanEdit(mm.TargetManager))
            {
                var choice = MessageBox.Show(this,
                    $"Selected file(s) look like {mm.DisplayName} documents ({mm.Reason}).\n\nRoute this upload to {mm.DisplayName} instead?\n• Yes = Upload to {mm.DisplayName}\n• No = Keep in current manager",
                    $"Route to {mm.DisplayName}?", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (choice == DialogResult.Cancel) return;
                if (choice == DialogResult.Yes)
                {
                    SetBusy(true);
                    try
                    {
                        SetStatus($"Uploading {files.Count} file(s) to {mm.DisplayName}…");
                        var routed = await FileTreeClient.UploadFilesAsync(mm.TargetManager, files, null);
                        SetStatus(FormatUploadSummary(routed, mm.DisplayName));
                        if ((routed.UploadedCount > 0 || routed.Items.Count > 0)
                            && string.Equals(mm.TargetManager, _managerKey, StringComparison.OrdinalIgnoreCase))
                            await LoadTreeAsync(true);
                        _pendingReloadBanner = routed.QueuedForEvalCount > 0;
                        ReportUploadFailures(routed);
                    }
                    catch (Exception ex)
                    {
                        AppLogger.Warn($"[FileTree] Routed upload failed: {ex.Message}");
                        SetStatus("Upload failed: " + ex.Message);
                    }
                    finally { SetBusy(false); }
                    return;
                }
            }
        }

        SetBusy(true);
        try
        {
            SetStatus($"Uploading {files.Count} file(s)…");
            var res = await FileTreeClient.UploadFilesAsync(_managerKey, files, targetFolder);
            SetStatus(FormatUploadSummary(res));
            if (res.UploadedCount > 0 || res.Items.Count > 0)
                await LoadTreeAsync(true);
            _pendingReloadBanner = res.QueuedForEvalCount > 0;
            ReportUploadFailures(res);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[FileTree] Upload failed: {ex.Message}");
            SetStatus("Upload failed: " + ex.Message);
        }
        finally { SetBusy(false); }
    }

    private void SetBusy(bool busy)
    {
        _busy = busy;
        if (IsDisposed) return;
        bool ro = IsReadOnly();
        _uploadFilesButton.Enabled = !busy && !ro;
        _uploadFolderButton.Enabled = !busy && !ro;
        UseWaitCursor = busy;
        UpdateOneDriveButtonState();
    }

    // =========================================================================
    // 7. EVALUATION
    // =========================================================================
    // =========================================================================
    // 7b. ASSIGN / REASSIGN
    // =========================================================================
    private bool IsVehicleMode() => string.Equals(_managerKey, "vehicle", StringComparison.OrdinalIgnoreCase);

    private bool IsUnassignedFile(FileTreeNodeDto dto)
    {
        if (dto.IsFolder) return false;
        string rel = (dto.RelativePath ?? string.Empty).Trim().Replace('\\', '/');
        string linked = (dto.LinkedEntityId ?? string.Empty).Trim();
        return rel.StartsWith("_Inbox/", StringComparison.OrdinalIgnoreCase)
            || rel.StartsWith("Vehicles/UNASSIGNED/", StringComparison.OrdinalIgnoreCase)
            || linked.Length == 0
            || linked.Equals("UNASSIGNED", StringComparison.OrdinalIgnoreCase)
            || string.Equals(dto.TrackingState, "Failed", StringComparison.OrdinalIgnoreCase);
    }

    private async Task AssignFileAsync(FileTreeNodeDto dto)
    {
        if (IsReadOnly() || _busy || string.IsNullOrEmpty(_managerKey)) return;
        List<FileTreeAssignTargetDto>? targets;
        SetBusy(true);
        try { targets = await FileTreeClient.GetAssignTargetsAsync(_managerKey); }
        catch (Exception ex)
        {
            SetBusy(false);
            ShowActionError($"Could not load {(IsVehicleMode() ? "vehicles" : "projects")}", ex);
            return;
        }
        SetBusy(false);

        if (targets == null || targets.Count == 0)
        {
            MessageBox.Show(this, $"No {(IsVehicleMode() ? "vehicles" : "projects")} found on server.", "Assign File",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string? chosenId = ShowAssignPickerDialog(dto.Name, IsVehicleMode() ? "Vehicle" : "Project", targets);
        if (string.IsNullOrWhiteSpace(chosenId)) return;

        SetBusy(true);
        try
        {
            SetStatus($"Assigning '{dto.Name}' to {chosenId}…");
            var res = await FileTreeClient.AssignFileAsync(_managerKey, dto.FileId, dto.RelativePath, chosenId);
            await LoadTreeAsync(true);
            if (!string.IsNullOrWhiteSpace(res.TargetId)) FocusEntity(res.TargetId);
            SetStatus($"Assigned '{dto.Name}' to {res.TargetId}.");
        }
        catch (Exception ex) { ShowActionError($"Could not assign '{dto.Name}'", ex); }
        finally { SetBusy(false); }
    }

    private string? ShowAssignPickerDialog(string fileName, string targetNoun, List<FileTreeAssignTargetDto> targets)
    {
        using var form = new Form
        {
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false,
            ShowInTaskbar = false,
            Size = new Size(Px(420), Px(440)),
            Text = $"Assign to {targetNoun}",
            BackColor = Color.White,
            Font = Font
        };
        var lbl = new Label
        {
            Text = $"Assign '{fileName}' to {targetNoun}:",
            Dock = DockStyle.Top,
            AutoEllipsis = true,
            Height = Px(28),
            Padding = new Padding(Px(8), Px(8), Px(8), 0)
        };
        var search = new TextBox
        {
            Dock = DockStyle.Top,
            PlaceholderText = $"Type to filter {targetNoun.ToLowerInvariant()}…"
        };
        var list = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
        var bar = new Panel { Dock = DockStyle.Bottom, Height = Px(48), BackColor = Color.White };
        var ok = new Button
        {
            Text = "Assign",
            DialogResult = DialogResult.OK,
            Enabled = false,
            FlatStyle = FlatStyle.Flat,
            BackColor = Accent,
            ForeColor = Color.White,
            Size = new Size(Px(90), Px(30)),
            Location = new Point(Px(200), Px(8))
        };
        ok.FlatAppearance.BorderSize = 0;
        var cancel = new Button
        {
            Text = "Cancel",
            DialogResult = DialogResult.Cancel,
            Size = new Size(Px(90), Px(30)),
            Location = new Point(Px(298), Px(8))
        };
        bar.Controls.Add(ok);
        bar.Controls.Add(cancel);

        var shown = new List<FileTreeAssignTargetDto>();
        void Refilter()
        {
            var terms = (search.Text ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries);
            shown = targets.Where(t => terms.All(term =>
                    (t.Id ?? string.Empty).Contains(term, StringComparison.OrdinalIgnoreCase)
                    || (t.Label ?? string.Empty).Contains(term, StringComparison.OrdinalIgnoreCase)
                    || (t.Sublabel ?? string.Empty).Contains(term, StringComparison.OrdinalIgnoreCase)))
                .ToList();
            list.BeginUpdate();
            list.Items.Clear();
            foreach (var t in shown)
                list.Items.Add(string.IsNullOrWhiteSpace(t.Sublabel) ? t.Label : $"{t.Label}  —  {t.Sublabel}");
            if (list.Items.Count > 0) list.SelectedIndex = 0;
            list.EndUpdate();
            ok.Enabled = list.SelectedIndex >= 0;
        }
        search.TextChanged += (_, _) => Refilter();
        list.SelectedIndexChanged += (_, _) => ok.Enabled = list.SelectedIndex >= 0;
        list.DoubleClick += (_, _) =>
        {
            if (list.SelectedIndex >= 0) { form.DialogResult = DialogResult.OK; form.Close(); }
        };
        search.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Down && list.SelectedIndex < list.Items.Count - 1) { list.SelectedIndex++; e.Handled = true; }
            else if (e.KeyCode == Keys.Up && list.SelectedIndex > 0) { list.SelectedIndex--; e.Handled = true; }
        };

        form.Controls.Add(list);
        form.Controls.Add(search);
        form.Controls.Add(lbl);
        form.Controls.Add(bar);
        form.AcceptButton = ok;
        form.CancelButton = cancel;
        form.Shown += (_, _) => search.Focus();
        Refilter();

        if (form.ShowDialog(this) != DialogResult.OK) return null;
        int idx = list.SelectedIndex;
        return idx >= 0 && idx < shown.Count ? shown[idx].Id : null;
    }

    private async Task EvaluateAsync(FileTreeNodeDto? target)
    {
        if (IsReadOnly() || _busy || _lastTree == null) return;
        var ids = new List<long>();
        var paths = new List<string>();
        if (target == null || string.IsNullOrEmpty(target.RelativePath))
            CollectPending(_lastTree.Nodes, ids, paths);
        else
            CollectAll(target, ids, paths);

        if (ids.Count == 0 && paths.Count == 0) { SetStatus("Nothing to evaluate."); return; }

        SetBusy(true);
        try
        {
            var res = await FileTreeClient.EvaluateAsync(_managerKey, ids, paths, force: true);
            SetStatus($"Queued {res.QueuedCount} file(s) for AI evaluation.");
            _pendingReloadBanner = res.QueuedCount > 0;
            await LoadTreeAsync(true);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[FileTree] Evaluate failed: {ex.Message}");
            SetStatus("Evaluate failed: " + ex.Message);
        }
        finally { SetBusy(false); }
    }

    private static void CollectPending(IEnumerable<FileTreeNodeDto> nodes, List<long> ids, List<string> paths)
    {
        foreach (var n in nodes)
        {
            if (!n.IsFolder && n.TrackingState is "New" or "Failed") AddFile(n, ids, paths);
            CollectPending(n.Children, ids, paths);
        }
    }

    private static void CollectAll(FileTreeNodeDto n, List<long> ids, List<string> paths)
    {
        if (!n.IsFolder) AddFile(n, ids, paths);
        foreach (var c in n.Children) CollectAll(c, ids, paths);
    }

    private static void AddFile(FileTreeNodeDto n, List<long> ids, List<string> paths)
    {
        if (n.FileId.HasValue) ids.Add(n.FileId.Value);
        else paths.Add(n.RelativePath);
    }

    // =========================================================================
    // 8. BACKGROUND POLLER
    // =========================================================================
    private void UpdatePollingState()
    {
        bool pending = _lastTree != null && _lastTree.NewCount + _lastTree.EvaluatingCount > 0;
        if (pending) { if (!_pollTimer.Enabled) _pollTimer.Start(); }
        else _pollTimer.Stop();
    }

    private async Task PollAsync()
    {
        if (_polling || IsDisposed || _busy) return;
        _polling = true;
        try
        {
            var st = await FileTreeClient.GetStatusAsync(_managerKey);
            if (IsDisposed) return;
            bool advanced = st.LastEvaluatedAtUtc.HasValue &&
                            (!_lastEvaluatedAtUtc.HasValue || st.LastEvaluatedAtUtc > _lastEvaluatedAtUtc);
            bool idle = st.PendingCount + st.ProcessingCount == 0;
            if (st.LastEvaluatedAtUtc.HasValue) _lastEvaluatedAtUtc = st.LastEvaluatedAtUtc;

            if (idle || advanced)
            {
                await LoadTreeAsync(true);
                if (idle) { _banner.Visible = true; _pendingReloadBanner = false; }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[FileTree] Status poll failed: {ex.Message}");
        }
        finally { _polling = false; }
    }

    // =========================================================================
    // 9. DISPOSE
    // =========================================================================
    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _pollTimer.Stop();
            _pollTimer.Dispose();
        }
        base.Dispose(disposing);
    }
}
