namespace SKSB_App.Portal;

using System.Drawing.Drawing2D;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.AiSearch;

/// <summary>
/// Portal search box: magnifier + borderless query + "press Enter again" hint + paperclip upload button.
/// Enter (no live selection) arms AI; a second Enter asks AI. Accepts file drag-and-drop.
/// </summary>
public sealed class PortalSearchBar : UserControl
{
    private static readonly Color BorderIdle = Color.FromArgb(203, 213, 225);
    private static readonly Color BorderFocus = Color.FromArgb(79, 70, 229);
    private static readonly Color DragOverBack = Color.FromArgb(238, 242, 255);
    private static readonly Color IconGrey = Color.FromArgb(100, 116, 139);

    private readonly TextBox _txtQuery;
    private readonly Label _lblHint;
    private readonly Button _btnUpload;
    private readonly ToolTip _tip = new();

    private bool _isAiArmed;
    private bool _dragOver;
    private bool _suppressTextEvent;

    public event EventHandler? QueryChanged;
    public event Action<int>? NavigateResultsRequested;
    public event EventHandler? ActivateSelectedResultRequested;
    public event EventHandler? DismissRequested;
    public event Action<string>? AskAiRequested;
    public event Action<string[]>? FilesUploadRequested;

    /// <summary>Returns true when the live dropdown has a highlighted result (Enter then activates it).</summary>
    public Func<bool>? HasSelectedResult { get; set; }

    public string QueryText => _txtQuery.Text.Trim();

    public new bool Focus() => _txtQuery.Focus();

    public PortalSearchBar()
    {
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9.5f);
        Height = 36;
        Width = 360;
        AllowDrop = true;

        _txtQuery = new TextBox
        {
            BorderStyle = BorderStyle.None,
            BackColor = Color.White,
            ForeColor = Color.FromArgb(15, 23, 42),
            Font = new Font("Segoe UI", 9.5f),
            AllowDrop = true
        };
        _lblHint = new Label
        {
            AutoSize = false,
            Visible = false,
            ForeColor = Color.FromArgb(148, 163, 184),
            BackColor = Color.White,
            Font = new Font("Segoe UI", 8f),
            TextAlign = ContentAlignment.MiddleRight,
            AllowDrop = true
        };
        _btnUpload = new Button
        {
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.White,
            Cursor = Cursors.Hand,
            TabStop = false,
            AllowDrop = true
        };
        _btnUpload.FlatAppearance.BorderSize = 0;
        _btnUpload.FlatAppearance.MouseOverBackColor = Color.FromArgb(241, 245, 249);
        _btnUpload.FlatAppearance.MouseDownBackColor = Color.FromArgb(226, 232, 240);
        _btnUpload.Paint += PaintPaperclip;
        _btnUpload.Click += (s, e) => PickFiles();

        Controls.Add(_txtQuery);
        Controls.Add(_lblHint);
        Controls.Add(_btnUpload);

        _lblHint.VisibleChanged += (s, e) => LayoutChildren();
        _txtQuery.TextChanged += OnTextChanged;
        _txtQuery.KeyDown += OnQueryKeyDown;
        _txtQuery.Enter += (s, e) => Invalidate();
        _txtQuery.Leave += (s, e) => Invalidate();

        foreach (Control c in new Control[] { this, _txtQuery, _lblHint, _btnUpload })
        {
            c.DragEnter += OnDragEnter;
            c.DragOver += OnDragEnter;
            c.DragLeave += OnDragLeave;
            c.DragDrop += OnDragDrop;
        }

        // Clicking anywhere in the box (background, magnifier, hint) focuses the query input.
        MouseDown += (s, e) => _txtQuery.Focus();
        Click += (s, e) => _txtQuery.Focus();
        _lblHint.MouseDown += (s, e) => _txtQuery.Focus();

        ApplyLanguage();
        LayoutChildren();
    }

    // =========================================================================
    // PUBLIC API
    // =========================================================================
    /// <summary>Opens the file picker (same flow as the paperclip button).</summary>
    public void ShowFilePicker() => PickFiles();

    public void ApplyLanguage()
    {
        try { _txtQuery.PlaceholderText = Loc.T("aiSearch.placeholder"); } catch { }
        _lblHint.Text = Loc.T("aiSearch.pressEnterAgain");
        _tip.SetToolTip(_btnUpload, Loc.T("aiSearch.uploadTooltip"));
        LayoutChildren();
    }

    public void ClearSearch()
    {
        DisarmAi();
        _suppressTextEvent = true;
        try { _txtQuery.Clear(); } finally { _suppressTextEvent = false; }
    }

    public void DisarmAi()
    {
        _isAiArmed = false;
        _lblHint.Visible = false;
    }

    // =========================================================================
    // INPUT
    // =========================================================================
    private void OnTextChanged(object? sender, EventArgs e)
    {
        if (_suppressTextEvent) return;
        DisarmAi();
        QueryChanged?.Invoke(this, EventArgs.Empty);
    }

    private void OnQueryKeyDown(object? sender, KeyEventArgs e)
    {
        switch (e.KeyCode)
        {
            case Keys.Down:
            case Keys.Up:
                e.Handled = e.SuppressKeyPress = true;
                NavigateResultsRequested?.Invoke(e.KeyCode == Keys.Down ? 1 : -1);
                break;

            case Keys.Escape:
                e.Handled = e.SuppressKeyPress = true;
                DisarmAi();
                DismissRequested?.Invoke(this, EventArgs.Empty);
                break;

            case Keys.Enter:
                e.Handled = e.SuppressKeyPress = true;
                if (HasSelectedResult?.Invoke() == true)
                {
                    DisarmAi();
                    ActivateSelectedResultRequested?.Invoke(this, EventArgs.Empty);
                }
                else if (QueryText.Length > 0)
                {
                    if (!_isAiArmed)
                    {
                        _isAiArmed = true;
                        _lblHint.Visible = true;
                    }
                    else
                    {
                        string q = QueryText;
                        DisarmAi();
                        AskAiRequested?.Invoke(q);
                    }
                }
                break;
        }
    }

    // =========================================================================
    // UPLOAD (button + drag/drop)
    // =========================================================================
    private void PickFiles()
    {
        using var dlg = new OpenFileDialog
        {
            Title = Loc.T("aiSearch.uploadToManager"),
            Filter = "Supported Documents|*.pdf;*.jpg;*.jpeg;*.png;*.webp;*.xlsx;*.xlsm;*.xls;*.csv;*.zip|All Files|*.*",
            CheckFileExists = true,
            Multiselect = false
        };
        if (dlg.ShowDialog(FindForm()) == DialogResult.OK && dlg.FileNames.Length > 0)
            FilesUploadRequested?.Invoke(dlg.FileNames);
    }

    private static string[] ResolveDroppedFiles(IDataObject? data)
    {
        if (data?.GetData(DataFormats.FileDrop) is not string[] paths) return Array.Empty<string>();
        var result = new List<string>();
        foreach (var p in paths)
        {
            try
            {
                if (File.Exists(p)) result.Add(p);
                else if (Directory.Exists(p))
                {
                    string? first = Directory.EnumerateFiles(p).FirstOrDefault();
                    if (first != null) result.Add(first);
                }
            }
            catch { }
        }
        return result.ToArray();
    }

    private void OnDragEnter(object? sender, DragEventArgs e)
    {
        bool ok = e.Data?.GetDataPresent(DataFormats.FileDrop) == true;
        e.Effect = ok ? DragDropEffects.Copy : DragDropEffects.None;
        if (ok && !_dragOver) { _dragOver = true; SetBack(DragOverBack); }
    }

    private void OnDragLeave(object? sender, EventArgs e)
    {
        if (!_dragOver) return;
        _dragOver = false;
        SetBack(Color.White);
    }

    private void OnDragDrop(object? sender, DragEventArgs e)
    {
        _dragOver = false;
        SetBack(Color.White);
        var files = ResolveDroppedFiles(e.Data);
        if (files.Length > 0) FilesUploadRequested?.Invoke(files);
    }

    private void SetBack(Color c)
    {
        BackColor = c;
        _txtQuery.BackColor = c;
        _lblHint.BackColor = c;
        _btnUpload.BackColor = c;
        Invalidate();
    }

    // =========================================================================
    // LAYOUT & PAINT
    // =========================================================================
    private float Scale => DeviceDpi / 96f;
    private int S(int v) => (int)Math.Round(v * Scale);

    protected override void OnLayout(LayoutEventArgs e)
    {
        base.OnLayout(e);
        LayoutChildren();
    }

    protected override void OnDpiChangedAfterParent(EventArgs e)
    {
        base.OnDpiChangedAfterParent(e);
        int h = S(36);
        if (Height != h) Height = h;
        LayoutChildren();
        Invalidate();
    }

    private void LayoutChildren()
    {
        if (_txtQuery == null || _lblHint == null || _btnUpload == null) return;
        int h = ClientSize.Height;
        int w = ClientSize.Width;
        if (h <= 0 || w <= 0) return;

        int pad = S(8);
        int iconW = S(26);
        int btnSize = Math.Max(S(24), h - S(8));
        _btnUpload.SetBounds(w - btnSize - S(4), (h - btnSize) / 2, btnSize, btnSize);

        int hintW = 0;
        if (_lblHint.Visible || !string.IsNullOrEmpty(_lblHint.Text))
        {
            hintW = TextRenderer.MeasureText(_lblHint.Text, _lblHint.Font).Width + S(6);
            hintW = Math.Min(hintW, Math.Max(0, w / 2));
        }
        int hintX = _btnUpload.Left - S(4) - hintW;
        _lblHint.SetBounds(hintX, (h - S(18)) / 2, hintW, S(18));

        int txtX = iconW + pad;
        int txtRight = (_lblHint.Visible ? hintX : _btnUpload.Left) - S(4);
        int txtH = _txtQuery.PreferredHeight;
        _txtQuery.SetBounds(txtX, (h - txtH) / 2, Math.Max(S(40), txtRight - txtX), txtH);
    }

    protected override void OnVisibleChanged(EventArgs e)
    {
        base.OnVisibleChanged(e);
        LayoutChildren();
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;

        bool focused = _txtQuery.Focused || _dragOver;
        using (var pen = new Pen(focused ? BorderFocus : BorderIdle, 1f))
        {
            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            g.DrawRectangle(pen, rect);
        }

        // Magnifier
        using var ip = new Pen(IconGrey, Math.Max(1.5f, 1.6f * Scale)) { StartCap = LineCap.Round, EndCap = LineCap.Round };
        float cx = S(16), cy = Height / 2f - S(1);
        float r = S(5);
        g.DrawEllipse(ip, cx - r, cy - r, r * 2, r * 2);
        float d = r * 0.72f;
        g.DrawLine(ip, cx + d, cy + d, cx + d + S(4), cy + d + S(4));
    }

    protected override void OnPaintBackground(PaintEventArgs e)
    {
        e.Graphics.Clear(BackColor);
    }

    private void PaintPaperclip(object? sender, PaintEventArgs e)
        => DrawPaperclip(e.Graphics, _btnUpload.ClientRectangle, IconGrey);

    internal static void DrawPaperclip(Graphics g, Rectangle b, Color color)
    {
        g.SmoothingMode = SmoothingMode.AntiAlias;
        float s = Math.Min(b.Width, b.Height);
        float u = s / 24f;
        float ox = (b.Width - s) / 2f, oy = (b.Height - s) / 2f;
        PointF P(float x, float y) => new(ox + x * u, oy + y * u);

        using var pen = new Pen(color, Math.Max(1.4f, 1.6f * u)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
        using var path = new GraphicsPath();
        // Paperclip: outer loop + inner return.
        path.AddLine(P(16.5f, 7f), P(16.5f, 15.5f));
        path.AddArc(ox + 9.5f * u, oy + 12.5f * u, 7f * u, 7f * u, 0, 180);
        path.AddLine(P(9.5f, 16f), P(9.5f, 7f));
        path.AddArc(ox + 9.5f * u, oy + 3.5f * u, 4f * u, 7f * u, 180, 180);
        path.AddLine(P(13.5f, 7f), P(13.5f, 15.5f));
        g.DrawPath(pen, path);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _tip.Dispose();
        base.Dispose(disposing);
    }
}

/// <summary>
/// Floating, non-activating live-results dropdown shown beneath <see cref="PortalSearchBar"/>.
/// Never steals focus so typing continues uninterrupted. Nothing is selected until the user navigates/hovers.
/// </summary>
public sealed class PortalSearchDropdown : Form
{
    private const int CS_DROPSHADOW = 0x00020000;
    private static readonly Color Indigo = Color.FromArgb(79, 70, 229);
    private static readonly Color Slate900 = Color.FromArgb(15, 23, 42);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color Slate200 = Color.FromArgb(226, 232, 240);
    private static readonly Color Indigo50 = Color.FromArgb(238, 242, 255);

    private readonly ListBox _list;
    private readonly Label _lblStatus;
    private List<DeterministicSearchHit> _hits = new();
    private int _hoverIndex = -1;
    private bool _searching;

    public event EventHandler<DeterministicSearchHit>? ItemActivated;

    public DeterministicSearchHit? SelectedHit
        => _list.SelectedIndex >= 0 && _list.SelectedIndex < _hits.Count ? _hits[_list.SelectedIndex] : null;

    public PortalSearchDropdown()
    {
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.Manual;
        BackColor = Slate200;
        Padding = new Padding(1);
        Font = new Font("Segoe UI", 9f);

        _lblStatus = new Label
        {
            Dock = DockStyle.Bottom,
            AutoSize = false,
            Height = S(22),
            ForeColor = Slate500,
            BackColor = Color.White,
            Font = new Font("Segoe UI", 8f),
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(S(10), 0, 0, 0),
            Visible = false
        };
        _list = new ListBox
        {
            Dock = DockStyle.Fill,
            BorderStyle = BorderStyle.None,
            BackColor = Color.White,
            DrawMode = DrawMode.OwnerDrawFixed,
            IntegralHeight = false,
            ItemHeight = S(46),
            TabStop = false
        };
        _list.DrawItem += OnDrawItem;
        _list.MouseMove += OnListMouseMove;
        _list.MouseLeave += (s, e) => { _hoverIndex = -1; _list.Invalidate(); };
        _list.MouseDown += OnListMouseDown;
        Controls.Add(_list);
        Controls.Add(_lblStatus);
    }

    private int S(int v) => (int)Math.Round(v * DeviceDpi / 96f);

    protected override void OnDpiChanged(DpiChangedEventArgs e)
    {
        base.OnDpiChanged(e);
        _lblStatus.Height = S(22);
        _lblStatus.Padding = new Padding(S(10), 0, 0, 0);
        _list.ItemHeight = S(46);
        _list.Invalidate();
    }

    protected override bool ShowWithoutActivation => true;

    protected override CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.ClassStyle |= CS_DROPSHADOW;
            cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
            return cp;
        }
    }

    protected override void WndProc(ref Message m)
    {
        const int WM_MOUSEACTIVATE = 0x0021;
        const int MA_NOACTIVATE = 3;
        if (m.Msg == WM_MOUSEACTIVATE) { m.Result = (IntPtr)MA_NOACTIVATE; return; }
        base.WndProc(ref m);
    }

    // =========================================================================
    // PUBLIC API
    // =========================================================================
    public void SetResults(IReadOnlyList<DeterministicSearchHit> hits, bool searching)
    {
        _hits = new List<DeterministicSearchHit>(hits);
        _searching = searching;
        _hoverIndex = -1;
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var h in _hits) _list.Items.Add(h);
        _list.SelectedIndex = -1;
        _list.EndUpdate();

        string status = _hits.Count == 0 && !searching ? Loc.T("aiSearch.noResults") : (searching ? Loc.T("aiSearch.searching") : string.Empty);
        _lblStatus.Text = status;
        _lblStatus.Visible = status.Length > 0;
        ResizeToContent();
    }

    public void MoveSelection(int delta)
    {
        if (_hits.Count == 0) return;
        int idx = _list.SelectedIndex;
        if (idx < 0) idx = delta > 0 ? 0 : _hits.Count - 1;
        else idx = Math.Clamp(idx + delta, 0, _hits.Count - 1);
        _list.SelectedIndex = idx;
    }

    public void ShowBelow(Control anchor, Form owner)
    {
        PositionBelow(anchor);
        if (!Visible)
        {
            Owner = owner;
            Show(owner);
        }
    }

    public new void Hide()
    {
        _list.SelectedIndex = -1;
        if (Visible) base.Hide();
    }

    private void PositionBelow(Control anchor)
    {
        var pt = anchor.PointToScreen(new Point(0, anchor.Height + S(2)));
        Width = Math.Max(anchor.Width, S(320));
        Location = pt;
        ResizeToContent();
    }

    private void ResizeToContent()
    {
        int rows = Math.Min(Math.Max(_hits.Count, 0), 7);
        int h = rows * _list.ItemHeight + (_lblStatus.Visible ? _lblStatus.Height : 0) + Padding.Vertical;
        if (_hits.Count == 0 && !_lblStatus.Visible) h = Padding.Vertical + S(4);
        Height = Math.Max(h, S(24));
    }

    // =========================================================================
    // INPUT & PAINT
    // =========================================================================
    private void OnListMouseMove(object? sender, MouseEventArgs e)
    {
        int i = _list.IndexFromPoint(e.Location);
        if (i == _hoverIndex) return;
        _hoverIndex = i;
        if (i >= 0 && i < _hits.Count) _list.SelectedIndex = i;
        _list.Invalidate();
    }

    private void OnListMouseDown(object? sender, MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left) return;
        int i = _list.IndexFromPoint(e.Location);
        if (i >= 0 && i < _hits.Count) ItemActivated?.Invoke(this, _hits[i]);
    }

    private string KindLabel(SearchHitKind kind) => kind switch
    {
        SearchHitKind.Button => Loc.T("aiSearch.kindAction"),
        SearchHitKind.Data => Loc.T("aiSearch.kindData"),
        _ => Loc.T("aiSearch.kindModule")
    };

    private void OnDrawItem(object? sender, DrawItemEventArgs e)
    {
        if (e.Index < 0 || e.Index >= _hits.Count) return;
        var hit = _hits[e.Index];
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        bool active = e.Index == _list.SelectedIndex || e.Index == _hoverIndex;
        using (var back = new SolidBrush(active ? Indigo50 : Color.White)) g.FillRectangle(back, e.Bounds);

        bool isModule = hit.Kind == SearchHitKind.Button && hit.Id.StartsWith("portal:", StringComparison.OrdinalIgnoreCase);
        string badge = isModule ? Loc.T("aiSearch.kindModule") : KindLabel(hit.Kind);
        Color badgeColor = isModule ? Indigo : hit.Kind == SearchHitKind.Data ? Color.FromArgb(5, 150, 105) : Slate500;

        int padX = S(10);
        using var badgeFont = new Font("Segoe UI", 7.5f, FontStyle.Bold);
        var badgeSize = TextRenderer.MeasureText(g, badge, badgeFont, Size.Empty, TextFormatFlags.NoPadding);
        var badgeRect = new Rectangle(e.Bounds.X + padX, e.Bounds.Y + (e.Bounds.Height - (badgeSize.Height + S(6))) / 2,
            badgeSize.Width + S(12), badgeSize.Height + S(6));
        using (var path = RoundedRect(badgeRect, S(4)))
        using (var bb = new SolidBrush(Color.FromArgb(24, badgeColor)))
            g.FillPath(bb, path);
        TextRenderer.DrawText(g, badge, badgeFont, badgeRect, badgeColor,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);

        int textX = badgeRect.Right + S(10);
        int textW = e.Bounds.Right - textX - padX;
        using var titleFont = new Font("Segoe UI", 9.5f, FontStyle.Bold);
        using var subFont = new Font("Segoe UI", 8.5f, FontStyle.Regular);
        var fl = TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine;
        int half = e.Bounds.Height / 2;
        bool hasSub = !string.IsNullOrWhiteSpace(hit.Subtitle);
        var titleRect = hasSub
            ? new Rectangle(textX, e.Bounds.Y + S(4), textW, half - S(4))
            : new Rectangle(textX, e.Bounds.Y, textW, e.Bounds.Height);
        TextRenderer.DrawText(g, hit.Title, titleFont, titleRect, Slate900,
            fl | (hasSub ? TextFormatFlags.Bottom : TextFormatFlags.VerticalCenter));
        if (hasSub)
            TextRenderer.DrawText(g, hit.Subtitle, subFont, new Rectangle(textX, e.Bounds.Y + half, textW, half - S(4)), Slate500,
                fl | TextFormatFlags.Top);

        using var sep = new Pen(Slate200);
        g.DrawLine(sep, e.Bounds.X, e.Bounds.Bottom - 1, e.Bounds.Right, e.Bounds.Bottom - 1);
    }

    private static GraphicsPath RoundedRect(Rectangle r, int radius)
    {
        int d = radius * 2;
        var p = new GraphicsPath();
        p.AddArc(r.X, r.Y, d, d, 180, 90);
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }
}
