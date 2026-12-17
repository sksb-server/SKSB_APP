namespace SKSB_App.Core.RuntimeUI.AiSearch;

using System.Runtime.InteropServices;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.TableSort;

[ComVisible(true)]
[Guid("3B7D5E91-2C4A-4F68-A1D3-9E6B8C0F4A52")]
public interface IAiSearchTaskPaneControl { }

/// <summary>
/// Content of the "AI Search" Custom Task Pane. Read-only: it only displays search hits and answers and never
/// writes workbook data or the database. Must stay public, [ComVisible(true)] with a parameterless constructor.
/// </summary>
[ComVisible(true)]
[Guid("7A1E4C26-8D3B-4B95-9F20-5C6D1E8A3B74")]
[ProgId("SKSB_App.AiSearchTaskPaneControl")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IAiSearchTaskPaneControl))]
public class AiSearchTaskPaneControl : UserControl, IAiSearchTaskPaneControl
{
    // =========================================================================
    // Palette
    // =========================================================================
    private static readonly Color Indigo = Color.FromArgb(79, 70, 229);
    private static readonly Color IndigoDark = Color.FromArgb(67, 56, 202);
    private static readonly Color DangerRed = Color.FromArgb(220, 38, 38);
    private static readonly Color DangerRedDark = Color.FromArgb(185, 28, 28);
    private static readonly Color IndigoSoft = Color.FromArgb(238, 242, 255);
    private static readonly Color IndigoBorder = Color.FromArgb(199, 210, 254);
    private static readonly Color BorderGray = Color.FromArgb(226, 232, 240);
    private static readonly Color BorderSearchIdle = Color.FromArgb(203, 213, 225);
    private static readonly Color Canvas = Color.FromArgb(248, 250, 252);
    private static readonly Color Ink = Color.FromArgb(30, 41, 59);
    private static readonly Color Muted = Color.FromArgb(100, 116, 139);
    private static readonly Color HintGray = Color.FromArgb(148, 163, 184);

    private static readonly Dictionary<string, Color> ManagerAccent = new()
    {
        ["schedule"] = Color.FromArgb(0xF3, 0xA4, 0x47),
        ["project"] = Color.FromArgb(0xA5, 0xB5, 0x92),
        ["staff"] = Color.FromArgb(0x80, 0x9E, 0xC2),
        ["vehicle"] = Color.FromArgb(0xE7, 0xBC, 0x29),
        ["claim"] = Color.FromArgb(0x9C, 0x85, 0xC0)
    };

    private const TextFormatFlags MeasureFlags =
        TextFormatFlags.WordBreak | TextFormatFlags.NoPadding | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPrefix;

    // =========================================================================
    // Small types
    // =========================================================================
    private sealed class HitItem
    {
        public HitItem(DeterministicSearchHit hit) { Hit = hit; }
        public DeterministicSearchHit Hit { get; }
        public override string ToString()
        {
            string tag = Hit.Kind switch { SearchHitKind.Button => "[Button]", SearchHitKind.Header => "[Header]", _ => "[Data]" };
            return string.IsNullOrWhiteSpace(Hit.Subtitle) ? $"{tag} {Hit.Title}" : $"{tag} {Hit.Title} — {Hit.Subtitle}";
        }
    }

    private sealed class BufferedPanel : Panel
    {
        public BufferedPanel() { DoubleBuffered = true; ResizeRedraw = true; }
    }

    private sealed class ThreadPanel : FlowLayoutPanel
    {
        public ThreadPanel() { DoubleBuffered = true; }
    }

    private sealed class ThreadItem
    {
        public ThreadItem(Control root, Func<int, int> layout) { Root = root; Layout = layout; }
        public Control Root { get; }
        public Func<int, int> Layout { get; }
    }

    // =========================================================================
    // Fields
    // =========================================================================
    private readonly Font _fBody = new("Segoe UI", 9.5f);
    private readonly Font _fMeta = new("Segoe UI", 8f);
    private readonly Font _fMetaBold = new("Segoe UI", 8f, FontStyle.Bold);
    private readonly Font _fTitle = new("Segoe UI", 10.5f, FontStyle.Bold);
    private readonly Font _fInput = new("Segoe UI", 9.5f);

    private readonly BufferedPanel _shellPanel = new();
    private readonly Label _lblTitle = new();
    private readonly Label _lblBadge = new();
    private Button _btnNewChat = null!;
    private readonly CheckBox _chkAutoDisplay = new();

    private readonly BufferedPanel _searchBox = new();
    private readonly TextBox _txtSearch = new();
    private readonly Label _lblArmHint = new();
    private readonly Label _lblStatus = new();
    private readonly ListBox _lstHits = new();

    private readonly ThreadPanel _thread = new();
    private readonly List<ThreadItem> _items = new();
    private ThreadItem? _welcome;
    private ThreadItem? _thinking;

    private readonly BufferedPanel _composerCard = new();
    private readonly TextBox _txtFollowUp = new();
    private readonly Label _lblFollowPlaceholder = new();
    private Button _btnSend = null!;

    private readonly System.Windows.Forms.Timer _debounce = new() { Interval = 250 };

    private IReadOnlyList<DeterministicSearchHit> _buttons = Array.Empty<DeterministicSearchHit>();
    private IReadOnlyList<DeterministicSearchHit> _headers = Array.Empty<DeterministicSearchHit>();
    private string? _workbookSortContext;
    private CancellationTokenSource? _searchCts;
    private CancellationTokenSource? _askCts;
    private int _searchVersion;
    private int _opId;
    private bool _busy;
    private string _searchPlaceholder = string.Empty;
    private bool _isAiArmed;

    private Guid _sessionId = Guid.NewGuid();
    private int _turnIndex;
    private readonly List<AiChatTurn> _history = new();

    public AiSearchTaskPaneControl()
    {
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9f);
        BackColor = Canvas;
        MinimumSize = new Size(S(220), S(240));

        BuildUi();
        AddWelcome();
        RefreshLanguage();
    }

    private int S(int v) => (int)Math.Round(v * DeviceDpi / 96.0);

    private static string Norm(string? s)
        => (s ?? string.Empty).Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", Environment.NewLine);

    private static int MeasureH(string text, Font f, int width)
        => TextRenderer.MeasureText(Norm(text), f, new Size(Math.Max(20, width), int.MaxValue / 4), MeasureFlags).Height;

    private static string ManagerDisplay(string key)
        => key.Length == 0 ? key : char.ToUpperInvariant(key[0]) + key[1..] + " Manager";

    // =========================================================================
    // UI construction
    // =========================================================================
    private Button MakeButton(Color back, Color fore, Color border, Color hover, bool bold = false)
    {
        var b = new Button
        {
            FlatStyle = FlatStyle.Flat,
            BackColor = back,
            ForeColor = fore,
            Font = bold ? _fMetaBold : _fMeta,
            Cursor = Cursors.Hand,
            UseVisualStyleBackColor = false,
            UseMnemonic = false,
            AutoSize = false
        };
        b.FlatAppearance.BorderSize = border.IsEmpty ? 0 : 1;
        if (!border.IsEmpty) b.FlatAppearance.BorderColor = border;
        b.FlatAppearance.MouseOverBackColor = hover;
        return b;
    }

    private void BuildUi()
    {
        _shellPanel.Dock = DockStyle.Fill;
        _shellPanel.BackColor = Canvas;

        // ---- Header (2 rows) ----
        var header = new BufferedPanel { Dock = DockStyle.Top, BackColor = Color.White, Height = S(66) };
        header.Paint += (s, e) =>
        {
            using var pen = new Pen(BorderGray);
            e.Graphics.DrawLine(pen, 0, header.Height - 1, header.Width, header.Height - 1);
        };

        _lblTitle.AutoSize = true;
        _lblTitle.Font = _fTitle;
        _lblTitle.ForeColor = Ink;
        _lblTitle.BackColor = Color.White;
        _lblTitle.UseMnemonic = false;

        _lblBadge.AutoSize = true;
        _lblBadge.Font = _fMetaBold;
        _lblBadge.ForeColor = Indigo;
        _lblBadge.BackColor = IndigoSoft;
        _lblBadge.Padding = new Padding(S(5), S(1), S(5), S(1));
        _lblBadge.UseMnemonic = false;

        _btnNewChat = MakeButton(Color.White, Indigo, IndigoBorder, IndigoSoft);
        _btnNewChat.Click += (s, e) => NewChat();

        _chkAutoDisplay.AutoSize = true;
        _chkAutoDisplay.Checked = true;
        _chkAutoDisplay.Font = _fMeta;
        _chkAutoDisplay.ForeColor = Muted;
        _chkAutoDisplay.BackColor = Color.White;
        _chkAutoDisplay.UseMnemonic = false;

        header.Controls.AddRange(new Control[] { _lblTitle, _lblBadge, _btnNewChat, _chkAutoDisplay });
        header.Resize += (s, e) => LayoutHeader(header);

        // ---- Search ----
        var searchHost = new Panel { Dock = DockStyle.Top, Height = S(44), BackColor = Canvas, Padding = new Padding(S(10), S(8), S(10), S(4)) };
        _searchBox.Dock = DockStyle.Fill;
        _searchBox.BackColor = Color.White;
        _searchBox.Padding = new Padding(S(8), S(6), S(8), S(4));
        _searchBox.Cursor = Cursors.IBeam;
        _searchBox.MouseDown += (s, e) => { _txtSearch.Select(); _txtSearch.Focus(); };
        _searchBox.Paint += (s, e) =>
        {
            using var pen = new Pen(_txtSearch.Focused ? Indigo : BorderSearchIdle, _txtSearch.Focused ? 2f : 1f);
            if (_txtSearch.Focused) e.Graphics.DrawRectangle(pen, 1, 1, _searchBox.Width - 2, _searchBox.Height - 2);
            else e.Graphics.DrawRectangle(pen, 0, 0, _searchBox.Width - 1, _searchBox.Height - 1);
        };

        _txtSearch.BorderStyle = BorderStyle.None;
        _txtSearch.Dock = DockStyle.Fill;
        _txtSearch.Font = _fInput;
        _txtSearch.ForeColor = Ink;
        _txtSearch.BackColor = Color.White;
        _txtSearch.GotFocus += (s, e) =>
        {
            try { _txtSearch.PlaceholderText = string.Empty; } catch { }
            _searchBox.Invalidate();
        };
        _txtSearch.LostFocus += (s, e) =>
        {
            try { _txtSearch.PlaceholderText = _searchPlaceholder; } catch { }
            _searchBox.Invalidate();
        };
        _txtSearch.TextChanged += (s, e) =>
        {
            SetArmed(false);
            _debounce.Stop();
            _debounce.Start();
        };
        _txtSearch.KeyDown += OnSearchKeyDown;

        _lblArmHint.AutoSize = true;
        _lblArmHint.Dock = DockStyle.Right;
        _lblArmHint.Font = _fMeta;
        _lblArmHint.ForeColor = HintGray;
        _lblArmHint.BackColor = Color.White;
        _lblArmHint.TextAlign = ContentAlignment.MiddleRight;
        _lblArmHint.Visible = false;
        _lblArmHint.UseMnemonic = false;

        _searchBox.Controls.Add(_txtSearch);
        _searchBox.Controls.Add(_lblArmHint);
        searchHost.Controls.Add(_searchBox);

        _lblStatus.Dock = DockStyle.Top;
        _lblStatus.AutoSize = false;
        _lblStatus.Height = S(18);
        _lblStatus.Padding = new Padding(S(12), 0, 0, 0);
        _lblStatus.Font = _fMeta;
        _lblStatus.ForeColor = Muted;
        _lblStatus.BackColor = Canvas;
        _lblStatus.Visible = false;

        _lstHits.Dock = DockStyle.Top;
        _lstHits.IntegralHeight = false;
        _lstHits.HorizontalScrollbar = true;
        _lstHits.Font = _fBody;
        _lstHits.Visible = false;
        _lstHits.DoubleClick += (s, e) => ActivateSelectedHit();
        _lstHits.KeyDown += (s, e) =>
        {
            if (e.KeyCode == Keys.Enter) { e.Handled = e.SuppressKeyPress = true; ActivateSelectedHit(); }
            else if (e.KeyCode == Keys.Escape) { e.Handled = e.SuppressKeyPress = true; CollapseHits(); _txtSearch.Focus(); }
            else if (e.KeyCode == Keys.Up && _lstHits.SelectedIndex <= 0) { e.Handled = true; _lstHits.ClearSelected(); _txtSearch.Focus(); }
        };

        // ---- Thread ----
        _thread.Dock = DockStyle.Fill;
        _thread.FlowDirection = FlowDirection.TopDown;
        _thread.WrapContents = false;
        _thread.AutoScroll = true;
        _thread.BackColor = Canvas;
        _thread.Padding = new Padding(S(10), S(8), S(6), S(8));
        _thread.Resize += (s, e) => RelayoutAll();

        // ---- Composer ----
        var composer = new Panel { Dock = DockStyle.Bottom, Height = S(78), BackColor = Canvas, Padding = new Padding(S(10), S(6), S(10), S(10)) };
        _composerCard.Dock = DockStyle.Fill;
        _composerCard.BackColor = Color.White;
        _composerCard.Padding = new Padding(S(8), S(6), S(6), S(6));
        _composerCard.Paint += (s, e) =>
        {
            using var pen = new Pen(_txtFollowUp.Focused ? Indigo : BorderGray, _txtFollowUp.Focused ? 2f : 1f);
            if (_txtFollowUp.Focused) e.Graphics.DrawRectangle(pen, 1, 1, _composerCard.Width - 2, _composerCard.Height - 2);
            else e.Graphics.DrawRectangle(pen, 0, 0, _composerCard.Width - 1, _composerCard.Height - 1);
        };

        _btnSend = MakeButton(Indigo, Color.White, Color.Empty, IndigoDark, bold: true);
        _btnSend.Dock = DockStyle.Right;
        _btnSend.Width = S(64);
        _btnSend.Cursor = Cursors.Hand;
        _btnSend.Click += (s, e) => { if (_busy) CancelActiveRequest(); else SendFollowUp(); };
        _composerCard.Cursor = Cursors.IBeam;

        _txtFollowUp.Multiline = true;
        _txtFollowUp.AcceptsReturn = true;
        _txtFollowUp.WordWrap = true;
        _txtFollowUp.BorderStyle = BorderStyle.None;
        _txtFollowUp.Dock = DockStyle.Fill;
        _txtFollowUp.Font = _fInput;
        _txtFollowUp.ForeColor = Ink;
        _txtFollowUp.BackColor = Color.White;
        _txtFollowUp.GotFocus += (s, e) => { UpdateFollowUpPlaceholder(); _composerCard.Invalidate(); };
        _txtFollowUp.Enter += (s, e) => { UpdateFollowUpPlaceholder(); _composerCard.Invalidate(); };
        _txtFollowUp.LostFocus += (s, e) => { UpdateFollowUpPlaceholder(); _composerCard.Invalidate(); };
        _txtFollowUp.Leave += (s, e) => { UpdateFollowUpPlaceholder(); _composerCard.Invalidate(); };
        _txtFollowUp.TextChanged += (s, e) => UpdateFollowUpPlaceholder();
        _txtFollowUp.KeyDown += (s, e) =>
        {
            if (e.KeyCode == Keys.Escape && _busy) { e.Handled = e.SuppressKeyPress = true; CancelActiveRequest(); return; }
            if (e.KeyCode == Keys.Enter && !e.Shift) { e.Handled = e.SuppressKeyPress = true; SendFollowUp(); }
        };

        _lblFollowPlaceholder.AutoSize = false;
        _lblFollowPlaceholder.Font = _fMeta;
        _lblFollowPlaceholder.ForeColor = HintGray;
        _lblFollowPlaceholder.BackColor = Color.White;
        _lblFollowPlaceholder.UseMnemonic = false;
        _lblFollowPlaceholder.Cursor = Cursors.IBeam;
        // Placeholder label overlays the (multiline) text box, since PlaceholderText is not drawn for multiline boxes.
        var inputHost = new Panel { Dock = DockStyle.Fill, BackColor = Color.White };
        inputHost.Controls.Add(_txtFollowUp);
        inputHost.Controls.Add(_lblFollowPlaceholder);
        _lblFollowPlaceholder.BringToFront();
        inputHost.Cursor = Cursors.IBeam;
        void FocusFollowUp()
        {
            _lblFollowPlaceholder.Visible = false;
            _txtFollowUp.Select();
            _txtFollowUp.Focus();
            _composerCard.Invalidate();
        }
        _lblFollowPlaceholder.MouseDown += (s, e) => FocusFollowUp();
        inputHost.MouseDown += (s, e) => FocusFollowUp();
        _composerCard.MouseDown += (s, e) => FocusFollowUp();
        inputHost.Resize += (s, e) => _lblFollowPlaceholder.Bounds = _txtFollowUp.Bounds;

        _composerCard.Controls.Add(inputHost);
        _composerCard.Controls.Add(_btnSend);
        composer.Controls.Add(_composerCard);

        // Fill first, then Bottom, then Top controls (last added docks first / outermost).
        _shellPanel.Controls.Add(_thread);
        _shellPanel.Controls.Add(composer);
        _shellPanel.Controls.Add(_lstHits);
        _shellPanel.Controls.Add(_lblStatus);
        _shellPanel.Controls.Add(searchHost);
        _shellPanel.Controls.Add(header);
        Controls.Add(_shellPanel);

        _debounce.Tick += (s, e) => { _debounce.Stop(); _ = RunDeterministicAsync(); };
        LayoutHeader(header);
    }

    private void LayoutHeader(Control header)
    {
        int pad = S(10);
        int bh = S(24);
        _lblTitle.Location = new Point(pad, S(8));
        _lblBadge.Location = new Point(_lblTitle.Right + S(6), _lblTitle.Top + Math.Max(0, (_lblTitle.Height - _lblBadge.Height) / 2));

        int bwNew = Math.Max(S(64), TextRenderer.MeasureText(_btnNewChat.Text, _fMeta).Width + S(18));
        _btnNewChat.Size = new Size(bwNew, bh);
        _btnNewChat.Location = new Point(Math.Max(pad, header.Width - pad - bwNew), S(7));

        _chkAutoDisplay.Location = new Point(pad, S(38));
    }

    // =========================================================================
    // Localization
    // =========================================================================
    public void RefreshLanguage()
    {
        _lblTitle.Text = Loc.T("aiSearch.assistantTitle");
        _lblBadge.Text = Loc.T("aiSearch.assistantBadge");
        _btnNewChat.Text = Loc.T("aiSearch.newChat");
        _chkAutoDisplay.Text = Loc.T("aiSearch.autoDisplay");
        _searchPlaceholder = Loc.T("aiSearch.placeholder");
        try { _txtSearch.PlaceholderText = _txtSearch.Focused ? string.Empty : _searchPlaceholder; } catch { }
        _lblArmHint.Text = Loc.T("aiSearch.pressEnterAgain");
        _lblFollowPlaceholder.Text = Loc.T("aiSearch.followUpPlaceholder");
        _btnSend.Text = _busy ? Loc.T("aiSearch.cancel") : Loc.T("aiSearch.send");
        if (_shellPanel.Controls.Count > 0 && _shellPanel.Controls[^1] is Control h) LayoutHeader(h);
    }

    /// <summary>Compact active-workbook tables/headers summary for AI sort requests (call on the Excel thread).</summary>
    public void SetWorkbookContext(string? context) => _workbookSortContext = context;

    /// <summary>Supplies the registered safe buttons and a fresh header snapshot (call on the Excel thread).</summary>
    public void SetContext(IReadOnlyList<DeterministicSearchHit> buttons, IReadOnlyList<DeterministicSearchHit> headers)
    {
        _buttons = buttons ?? Array.Empty<DeterministicSearchHit>();
        _headers = headers ?? Array.Empty<DeterministicSearchHit>();
        if (_txtSearch.Text.Trim().Length > 0) _ = RunDeterministicAsync();
    }

    private static int CurrentUserId()
    {
        try { return AuthContext.CurrentSession?.UserId ?? 0; } catch { return 0; }
    }

    // =========================================================================
    // Search bar / Tier 1
    // =========================================================================
    private void SetArmed(bool armed)
    {
        _isAiArmed = armed;
        _lblArmHint.Visible = armed;
    }

    private void UpdateFollowUpPlaceholder() => _lblFollowPlaceholder.Visible = !_txtFollowUp.Focused && _txtFollowUp.TextLength == 0;

    private void OnSearchKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.KeyCode == Keys.Escape && _busy) { e.Handled = e.SuppressKeyPress = true; CancelActiveRequest(); return; }
        if (e.KeyCode == Keys.Enter)
        {
            e.Handled = e.SuppressKeyPress = true;
            if (_lstHits.Visible && _lstHits.SelectedIndex >= 0) { ActivateSelectedHit(); return; }
            string q = _txtSearch.Text.Trim();
            if (q.Length == 0) return;
            if (_isAiArmed)
            {
                SetArmed(false);
                CollapseHits();
                _txtSearch.Clear();
                _ = AskAsync(q);
            }
            else
            {
                SetArmed(true);
            }
        }
        else if (e.KeyCode == Keys.Down && _lstHits.Visible && _lstHits.Items.Count > 0)
        {
            e.Handled = true;
            _lstHits.Focus();
            if (_lstHits.SelectedIndex < 0) _lstHits.SelectedIndex = 0;
        }
        else if (e.KeyCode == Keys.Escape)
        {
            e.Handled = e.SuppressKeyPress = true;
            SetArmed(false);
            CollapseHits();
        }
    }

    private void CollapseHits()
    {
        _searchCts?.Cancel();
        _searchVersion++;
        _lstHits.Items.Clear();
        _lstHits.Visible = false;
        _lblStatus.Text = string.Empty;
        _lblStatus.Visible = false;
    }

    private void SetHits(IEnumerable<DeterministicSearchHit> hits)
    {
        _lstHits.BeginUpdate();
        try
        {
            _lstHits.Items.Clear();
            foreach (var h in hits) _lstHits.Items.Add(new HitItem(h));
            _lstHits.ClearSelected(); // never auto-select: Enter must arm AI by default
        }
        finally { _lstHits.EndUpdate(); }

        int n = _lstHits.Items.Count;
        if (n == 0 || _txtSearch.Text.Trim().Length == 0)
        {
            _lstHits.Visible = false;
        }
        else
        {
            _lstHits.Height = Math.Min(n, 7) * _lstHits.ItemHeight + S(6);
            _lstHits.Visible = true;
        }
    }

    private void SetStatus(string text)
    {
        _lblStatus.Text = text;
        _lblStatus.Visible = text.Length > 0;
    }

    private async Task RunDeterministicAsync()
    {
        string query = _txtSearch.Text.Trim();
        _searchCts?.Cancel();
        int version = ++_searchVersion;
        if (query.Length == 0) { CollapseHits(); return; }

        var cts = _searchCts = new CancellationTokenSource();
        var local = new List<DeterministicSearchHit>();
        local.AddRange(DeterministicIndex.SearchButtons(query, _buttons));
        local.AddRange(DeterministicIndex.SearchHeaders(query, _headers));
        SetHits(local);

        int userId = CurrentUserId();
        if (userId <= 0)
        {
            SetStatus(local.Count == 0 ? Loc.T("aiSearch.noResults") : string.Empty);
            return;
        }

        SetStatus(Loc.T("aiSearch.searching"));
        try
        {
            var data = await DeterministicIndex.SearchDataAsync(userId, query, 10, cts.Token);
            if (IsDisposed || version != _searchVersion || cts.IsCancellationRequested) return;
            local.AddRange(data);
            string selectedKey = _lstHits.SelectedItem?.ToString() ?? string.Empty;
            SetHits(local);
            if (selectedKey.Length > 0)
            {
                for (int i = 0; i < _lstHits.Items.Count; i++)
                    if (_lstHits.Items[i].ToString() == selectedKey) { _lstHits.SelectedIndex = i; break; }
            }
            SetStatus(local.Count == 0 ? Loc.T("aiSearch.noResults") : string.Empty);
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSearchPane] Data search failed: {ex.Message}");
            if (!IsDisposed && version == _searchVersion)
                SetStatus(local.Count == 0 ? Loc.T("aiSearch.noResults") : string.Empty);
        }
    }

    private void ActivateSelectedHit()
    {
        if (_lstHits.SelectedItem is not HitItem item) return;
        var hit = item.Hit;
        try
        {
            switch (hit.Kind)
            {
                case SearchHitKind.Button:
                    hit.Invoke?.Invoke();
                    break;
                case SearchHitKind.Header:
                    if (!string.IsNullOrEmpty(hit.SheetName))
                        AiManagerDisplayDispatcher.JumpToHeaderInExcel(hit.SheetName!, hit.TableName, hit.ColumnIndex);
                    break;
                case SearchHitKind.Data:
                    if (!string.IsNullOrWhiteSpace(hit.ManagerKey))
                    {
                        bool isProj = string.Equals(hit.ManagerKey, "project", StringComparison.OrdinalIgnoreCase)
                                   || string.Equals(hit.ManagerKey, "schedule", StringComparison.OrdinalIgnoreCase);
                        AiManagerDisplayDispatcher.ApplyDisplayActionInExcel(new AiDisplayAction(hit.ManagerKey!, isProj ? [hit.Id] : [], hit.TargetDate, hit.Id));
                    }
                    break;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSearchPane] Hit activation failed: {ex.Message}");
        }
    }

    // =========================================================================
    // Thread management
    // =========================================================================
    private int ThreadAvail()
        => _thread.ClientSize.Width - _thread.Padding.Horizontal - SystemInformation.GetVerticalScrollBarWidthForDpi(DeviceDpi) - S(2);

    private void RelayoutAll()
    {
        int avail = ThreadAvail();
        if (avail < S(160)) return;
        _thread.SuspendLayout();
        foreach (var it in _items)
        {
            int h = it.Layout(avail);
            it.Root.Size = new Size(avail, h);
        }
        _thread.ResumeLayout(true);
    }

    private void AddItem(ThreadItem it)
    {
        _items.Add(it);
        _thread.Controls.Add(it.Root);
        RelayoutAll();
        ScrollTo(it.Root);
    }

    private void RemoveItem(ThreadItem? it)
    {
        if (it == null) return;
        _items.Remove(it);
        _thread.Controls.Remove(it.Root);
        it.Root.Dispose();
    }

    private void ScrollTo(Control c)
    {
        if (!IsHandleCreated) return;
        BeginInvoke(new Action(() =>
        {
            if (IsDisposed || c.IsDisposed) return;
            try { _thread.PerformLayout(); _thread.ScrollControlIntoView(c); } catch { }
        }));
    }

    private void ScrollThread(int delta)
    {
        int cur = -_thread.AutoScrollPosition.Y;
        _thread.AutoScrollPosition = new Point(0, Math.Max(0, cur - delta));
    }

    private void ClearThread()
    {
        foreach (var it in _items.ToList()) RemoveItem(it);
        _welcome = null;
        _thinking = null;
    }

    private BufferedPanel NewCardRoot()
    {
        var root = new BufferedPanel { BackColor = Color.White, Margin = new Padding(0, 0, 0, S(10)) };
        root.Paint += (s, e) =>
        {
            using var pen = new Pen(BorderGray);
            e.Graphics.DrawRectangle(pen, 0, 0, root.Width - 1, root.Height - 1);
            using var br = new SolidBrush(Indigo);
            e.Graphics.FillRectangle(br, 0, 0, S(4), root.Height);
        };
        return root;
    }

    private TextBox NewSelectableText(string text)
    {
        var tb = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            BorderStyle = BorderStyle.None,
            WordWrap = true,
            BackColor = Color.White,
            ForeColor = Ink,
            Font = _fBody,
            ScrollBars = ScrollBars.None,
            TabStop = false,
            Text = Norm(text)
        };
        tb.MouseWheel += (s, e) => ScrollThread(e.Delta);
        return tb;
    }

    private void AddWelcome()
    {
        _welcome = BuildAssistantCard(Loc.T("aiSearch.welcomeMessage"), null);
        AddItem(_welcome);
    }

    private void RemoveWelcome()
    {
        if (_welcome == null) return;
        RemoveItem(_welcome);
        _welcome = null;
    }

    private void AddUserBubble(string text)
    {
        var root = new BufferedPanel { BackColor = Canvas, Margin = new Padding(0, 0, 0, S(10)) };
        var hdr = new Label { Text = $"{Loc.T("aiSearch.you")} · {DateTime.Now:HH:mm}", AutoSize = true, Font = _fMeta, ForeColor = Muted, BackColor = Canvas, UseMnemonic = false };
        var bubble = new BufferedPanel { BackColor = IndigoSoft };
        bubble.Paint += (s, e) =>
        {
            using var pen = new Pen(IndigoBorder);
            e.Graphics.DrawRectangle(pen, 0, 0, bubble.Width - 1, bubble.Height - 1);
        };
        var body = new Label { Text = Norm(text), AutoSize = false, Font = _fBody, ForeColor = Ink, BackColor = IndigoSoft, UseMnemonic = false };
        bubble.Controls.Add(body);
        root.Controls.Add(hdr);
        root.Controls.Add(bubble);

        int Layout(int avail)
        {
            int pad = S(10);
            int maxW = Math.Max(S(160), (int)(avail * 0.86));
            var sz = TextRenderer.MeasureText(Norm(text), _fBody, new Size(maxW - 2 * pad, int.MaxValue / 4), MeasureFlags);
            body.Location = new Point(pad, pad);
            body.Size = new Size(sz.Width + S(6), sz.Height + S(2));
            bubble.Size = new Size(body.Width + 2 * pad, body.Height + 2 * pad);
            var hs = hdr.PreferredSize;
            hdr.Location = new Point(Math.Max(0, avail - hs.Width), 0);
            bubble.Location = new Point(Math.Max(0, avail - bubble.Width), hs.Height + S(3));
            return bubble.Bottom;
        }
        AddItem(new ThreadItem(root, Layout));
    }

    private ThreadItem BuildAssistantCard(string text, AiDisplayAction? action, AiPendingAction? pendingAction = null,
        AiCommandAction? commandAction = null, bool commandAutoRan = false)
    {
        var root = NewCardRoot();
        var hdr = new Label
        {
            Text = $"{Loc.T("aiSearch.assistantTitle")} · {DateTime.Now:HH:mm}",
            AutoSize = true,
            Font = _fMetaBold,
            ForeColor = Indigo,
            BackColor = Color.White,
            UseMnemonic = false
        };
        var txt = NewSelectableText(text);
        root.Controls.Add(hdr);
        root.Controls.Add(txt);

        Button? btnAction = null;
        if (action != null)
        {
            bool accented = ManagerAccent.TryGetValue(action.ManagerKey, out var accent);
            Color fill = accented ? accent : IndigoSoft;
            btnAction = MakeButton(fill, Ink, accented ? Color.Empty : IndigoBorder, ControlPaint.Light(fill, 0.25f), bold: true);
            btnAction.Text = Loc.T("aiSearch.showInManager");
            btnAction.Size = new Size(Math.Max(S(120), TextRenderer.MeasureText(btnAction.Text, _fMetaBold).Width + S(24)), S(26));
            var captured = action;
            btnAction.Click += (s, e) =>
            {
                try { AiManagerDisplayDispatcher.ApplyDisplayActionInExcel(captured); }
                catch (Exception ex) { AppLogger.Warn($"[AiSearchPane] Show in Manager failed: {ex.Message}"); }
            };
            root.Controls.Add(btnAction);
        }

        Label? lblPending = null;
        Button? btnConfirm = null, btnCancel = null;
        if (pendingAction != null && string.Equals(pendingAction.ActionType, "post_comment", StringComparison.OrdinalIgnoreCase))
        {
            var captured = pendingAction;
            string mentions = captured.MentionedNames.Count > 0 ? " · @" + string.Join(" @", captured.MentionedNames) : string.Empty;
            lblPending = new Label
            {
                Text = $"Pending comment on {captured.ManagerKey}{mentions}",
                AutoSize = false, Font = _fBody, ForeColor = Ink, BackColor = Color.White, UseMnemonic = false
            };
            var green = Color.FromArgb(22, 163, 74);
            btnConfirm = MakeButton(green, Color.White, Color.Empty, Color.FromArgb(21, 128, 61), bold: true);
            btnConfirm.Text = "Confirm & Post Comment";
            btnCancel = MakeButton(Color.White, Ink, BorderGray, IndigoSoft);
            btnCancel.Text = "Cancel";
            var bc = btnConfirm; var bx = btnCancel; var lp = lblPending;
            bc.Click += async (s, e) =>
            {
                bc.Enabled = bx.Enabled = false;
                lp.Text = "Posting…";
                try
                {
                    int uid = CurrentUserId();
                    var (ok, msg) = await AiServiceClient.PostCommentWithFallbackAsync(uid, captured);
                    if (IsDisposed) return;
                    lp.Text = ok ? "✓ Posted — " + msg : msg;
                    if (ok) bc.Text = "✓ Posted";
                    else bc.Enabled = bx.Enabled = true;
                }
                catch (Exception ex) { if (!IsDisposed) { lp.Text = ex.Message; bc.Enabled = bx.Enabled = true; } }
            };
            bx.Click += (s, e) => { bc.Enabled = bx.Enabled = false; lp.Text = "Cancelled"; };
            root.Controls.Add(lblPending);
            root.Controls.Add(btnConfirm);
            root.Controls.Add(btnCancel);
        }

        Label? lblCmd = null;
        Button? btnCmdRun = null, btnCmdCancel = null;
        if (commandAction != null)
        {
            var captured = commandAction;
            bool isHigh = string.Equals(captured.Tier, "high_impact", StringComparison.OrdinalIgnoreCase);
            bool isSafe = string.Equals(captured.Tier, "safe", StringComparison.OrdinalIgnoreCase);

            lblCmd = new Label
            {
                Text = commandAutoRan
                    ? "✓ Ran: " + captured.Label
                    : (isHigh ? "High-impact action: " + captured.Label : "Action: " + captured.Label),
                AutoSize = false, Font = _fBody, ForeColor = commandAutoRan ? Muted : Ink, BackColor = Color.White, UseMnemonic = false
            };

            if (commandAutoRan)
            {
                btnCmdRun = MakeButton(Color.White, Ink, BorderGray, IndigoSoft);
                btnCmdRun.Text = "Run again";
            }
            else if (isHigh)
            {
                var amber = Color.FromArgb(217, 119, 6);
                btnCmdRun = MakeButton(amber, Color.White, Color.Empty, Color.FromArgb(180, 83, 9), bold: true);
                btnCmdRun.Text = "Confirm & Run: " + captured.Label;
            }
            else if (!isSafe)
            {
                var green = Color.FromArgb(22, 163, 74);
                btnCmdRun = MakeButton(green, Color.White, Color.Empty, Color.FromArgb(21, 128, 61), bold: true);
                btnCmdRun.Text = "Run: " + captured.Label;
            }
            else
            {
                btnCmdRun = MakeButton(Indigo, Color.White, Color.Empty, ControlPaint.Dark(Indigo, 0.12f), bold: true);
                btnCmdRun.Text = "Run: " + captured.Label;
            }

            if (!commandAutoRan && !isSafe)
            {
                btnCmdCancel = MakeButton(Color.White, Ink, BorderGray, IndigoSoft);
                btnCmdCancel.Text = "Cancel";
            }

            var br = btnCmdRun; var bcx = btnCmdCancel; var lc = lblCmd;
            br.Click += (s, e) =>
            {
                bool ok = AiCommandRegistry.TryExecute(captured.CommandId, captured.Args, out string msg);
                lc.Text = ok ? "✓ Ran: " + msg : "✗ " + msg;
                lc.ForeColor = ok ? Muted : Color.FromArgb(185, 28, 28);
                if (ok && !commandAutoRan)
                {
                    br.Text = "Run again";
                    if (bcx != null) bcx.Enabled = false;
                }
            };
            if (bcx != null)
            {
                bcx.Click += (s, e) => { br.Enabled = bcx.Enabled = false; lc.Text = "Cancelled"; lc.ForeColor = Muted; };
            }

            root.Controls.Add(lblCmd);
            root.Controls.Add(btnCmdRun);
            if (btnCmdCancel != null) root.Controls.Add(btnCmdCancel);
        }

        int Layout(int avail)
        {
            int pad = S(10);
            int x0 = S(4) + pad;
            int w = Math.Max(S(100), avail - x0 - pad);
            int y = S(8);
            var hs = hdr.PreferredSize;
            hdr.Location = new Point(x0, y);
            y += hs.Height + S(4);

            txt.Location = new Point(x0, y);
            txt.Size = new Size(w, MeasureH(txt.Text, _fBody, w - S(8)) + S(6));
            y += txt.Height + S(6);

            if (btnAction != null)
            {
                btnAction.Location = new Point(x0, y);
                y += btnAction.Height + S(8);
            }
            if (lblPending != null && btnConfirm != null && btnCancel != null)
            {
                lblPending.Location = new Point(x0, y);
                lblPending.Size = new Size(w, MeasureH(lblPending.Text, _fBody, w - S(8)) + S(4));
                y += lblPending.Height + S(4);
                btnConfirm.Size = new Size(TextRenderer.MeasureText("Confirm & Post Comment", _fMetaBold).Width + S(24), S(26));
                btnCancel.Size = new Size(S(72), S(26));
                btnConfirm.Location = new Point(x0, y);
                btnCancel.Location = new Point(x0 + btnConfirm.Width + S(8), y);
                y += btnConfirm.Height + S(8);
            }
            if (lblCmd != null && btnCmdRun != null)
            {
                lblCmd.Location = new Point(x0, y);
                lblCmd.Size = new Size(w, MeasureH(lblCmd.Text, _fBody, w - S(8)) + S(4));
                y += lblCmd.Height + S(4);
                int runW = Math.Min(w - (btnCmdCancel != null ? S(80) : 0),
                    Math.Max(S(88), TextRenderer.MeasureText(btnCmdRun.Text, btnCmdRun.Font).Width + S(24)));
                btnCmdRun.Size = new Size(Math.Max(S(72), runW), S(26));
                btnCmdRun.Location = new Point(x0, y);
                if (btnCmdCancel != null)
                {
                    btnCmdCancel.Size = new Size(S(72), S(26));
                    btnCmdCancel.Location = new Point(x0 + btnCmdRun.Width + S(8), y);
                }
                y += btnCmdRun.Height + S(8);
            }
            return y + S(2);
        }
        return new ThreadItem(root, Layout);
    }

    private void AddAssistantCard(string text, AiDisplayAction? action, AiPendingAction? pendingAction = null,
        AiCommandAction? commandAction = null, bool commandAutoRan = false)
        => AddItem(BuildAssistantCard(text, action, pendingAction, commandAction, commandAutoRan));

    private void ShowThinking()
    {
        HideThinking();
        var root = new BufferedPanel { BackColor = Canvas, Margin = new Padding(0, 0, 0, S(10)) };
        var lbl = new Label { Text = Loc.T("aiSearch.evaluatingFile"), AutoSize = true, Font = _fMeta, ForeColor = Muted, BackColor = Canvas, UseMnemonic = false };
        var bar = new ProgressBar { Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 30 };
        root.Controls.Add(lbl);
        root.Controls.Add(bar);
        _thinking = new ThreadItem(root, avail =>
        {
            lbl.Location = new Point(0, 0);
            bar.Size = new Size(Math.Min(avail, S(160)), S(6));
            bar.Location = new Point(0, lbl.PreferredSize.Height + S(4));
            return bar.Bottom + S(2);
        });
        AddItem(_thinking);
    }

    private void HideThinking()
    {
        RemoveItem(_thinking);
        _thinking = null;
    }

    // =========================================================================
    // Tier 2 (multi-turn AI)
    // =========================================================================
    private void SendFollowUp()
    {
        if (_busy) return;
        string q = _txtFollowUp.Text.Trim();
        if (q.Length == 0) return;
        _txtFollowUp.Clear();
        _ = AskAsync(q);
    }

    private void SetBusy(bool busy)
    {
        _busy = busy;
        _btnSend.Enabled = true;
        _btnSend.Text = busy ? Loc.T("aiSearch.cancel") : Loc.T("aiSearch.send");
        _btnSend.BackColor = busy ? DangerRed : Indigo;
        _btnSend.FlatAppearance.MouseOverBackColor = busy ? DangerRedDark : IndigoDark;
    }

    private void CancelActiveRequest()
    {
        if (!_busy) return;
        _opId++;
        try { _askCts?.Cancel(); } catch { }
        HideThinking();
        SetBusy(false);
        var lbl = new Label { Text = Loc.T("aiSearch.requestCancelled"), AutoSize = true, Font = _fMeta, ForeColor = Muted, BackColor = Canvas, UseMnemonic = false };
        var root = new BufferedPanel { BackColor = Canvas, Margin = new Padding(0, 0, 0, S(10)) };
        root.Controls.Add(lbl);
        AddItem(new ThreadItem(root, avail => { lbl.Location = new Point(0, 0); return lbl.PreferredSize.Height + S(2); }));
        try { _txtFollowUp.Focus(); } catch { }
    }

    private void NewChat()
    {
        _askCts?.Cancel();
        _opId++;
        _sessionId = Guid.NewGuid();
        _turnIndex = 0;
        _history.Clear();
        SetBusy(false);
        SetArmed(false);
        CollapseHits();
        _txtSearch.Clear();
        _txtFollowUp.Clear();
        ClearThread();
        AddWelcome();
    }

    /// <summary>Replaces the current thread with a conversation transferred from the Portal AI bot.</summary>
    public void ImportChatHandoff(AiChatHandoff handoff)
    {
        try
        {
            if (handoff == null || handoff.Turns == null || handoff.Turns.Count == 0 || IsDisposed) return;
            if (InvokeRequired)
            {
                BeginInvoke(new Action(() => ImportChatHandoff(handoff)));
                return;
            }
            try { _askCts?.Cancel(); } catch { }
            _opId++;
            SetBusy(false);
            SetArmed(false);
            CollapseHits();
            _txtSearch.Clear();
            _txtFollowUp.Clear();
            ClearThread();
            RemoveWelcome();

            _sessionId = handoff.SessionId != Guid.Empty ? handoff.SessionId : Guid.NewGuid();
            _history.Clear();
            foreach (var turn in handoff.Turns)
            {
                if (turn == null || string.IsNullOrWhiteSpace(turn.Text)) continue;
                if (string.Equals(turn.Role, "user", StringComparison.OrdinalIgnoreCase))
                {
                    AddUserBubble(turn.Text);
                    _history.Add(new AiChatTurn("user", turn.Text));
                }
                else
                {
                    AddAssistantCard(turn.Text, null);
                    _history.Add(new AiChatTurn("assistant", turn.Text));
                }
            }
            _turnIndex = handoff.TurnIndex > 0
                ? handoff.TurnIndex
                : _history.Count(t => string.Equals(t.Role, "user", StringComparison.OrdinalIgnoreCase));
            try { _txtFollowUp.Focus(); } catch { }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSearch] ImportChatHandoff failed ({ex.GetType().Name}: {ex.Message})");
        }
    }

    /// <summary>Runs <paramref name="question"/> as if the user had typed and submitted it (marshals to the UI thread).</summary>
    public void SubmitQuestion(string question)
    {
        try
        {
            string q = (question ?? string.Empty).Trim();
            if (q.Length == 0 || IsDisposed) return;
            if (InvokeRequired)
            {
                BeginInvoke(new Action(() => SubmitQuestion(q)));
                return;
            }
            SetArmed(false);
            CollapseHits();
            _txtSearch.Clear();
            _ = AskAsync(q);
        }
        catch { }
    }

    private async Task AskAsync(string query)
    {
        query = (query ?? string.Empty).Trim();
        if (query.Length == 0 || _busy) return;

        CollapseHits();
        _askCts?.Cancel();
        var cts = _askCts = new CancellationTokenSource();
        int op = ++_opId;
        RemoveWelcome();
        AddUserBubble(query);
        ShowThinking();
        SetBusy(true);
        try
        {
            int userId = CurrentUserId();
            if (userId <= 0)
            {
                HideThinking();
                AddAssistantCard(Loc.T("aiSearch.noResults"), null);
                return;
            }

            var snapshot = _history.ToList();
            string? username = null;
            try { username = AuthContext.CurrentSession?.Username; } catch { }
            var result = await AiSearchOrchestrator.AskAsync(userId, query, cts.Token, _workbookSortContext,
                history: snapshot, sessionId: _sessionId, turnIndex: _turnIndex, surface: "excel", username: username);
            if (IsDisposed || op != _opId || cts.IsCancellationRequested) return;

            string text = string.IsNullOrWhiteSpace(result.AnswerText) ? (result.ErrorMessage ?? Loc.T("aiSearch.noResults")) : result.AnswerText;
            bool commandAutoRan = false;
            if (result.CommandAction != null
                && string.Equals(result.CommandAction.Tier, "safe", StringComparison.OrdinalIgnoreCase)
                && _chkAutoDisplay.Checked)
            {
                commandAutoRan = AiCommandRegistry.TryExecute(result.CommandAction.CommandId, result.CommandAction.Args, out _);
            }
            HideThinking();
            AddAssistantCard(text, result.DisplayAction, result.PendingAction, result.CommandAction, commandAutoRan);

            if (!string.IsNullOrWhiteSpace(result.AnswerText))
            {
                _history.Add(new AiChatTurn("user", query));
                _history.Add(new AiChatTurn("assistant", result.AnswerText));
            }
            _turnIndex++;

            if (result.DisplayAction != null && _chkAutoDisplay.Checked)
            {
                try { AiManagerDisplayDispatcher.ApplyDisplayActionInExcel(result.DisplayAction); }
                catch (Exception ex) { AppLogger.Warn($"[AiSearchPane] Auto-display failed: {ex.Message}"); }
            }
        }
        catch (OperationCanceledException) { }
        catch (Exception ex)
        {
            AppLogger.Warn($"[AiSearchPane] AI search failed: {ex.Message}");
            if (!IsDisposed && op == _opId) { HideThinking(); AddAssistantCard(ex.Message, null); }
        }
        finally
        {
            if (!IsDisposed && op == _opId)
            {
                HideThinking();
                SetBusy(false);
                try { _txtFollowUp.Focus(); } catch { }
            }
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _debounce.Stop();
            _debounce.Dispose();
            _searchCts?.Cancel();
            _askCts?.Cancel();
            try { if (!_shellPanel.IsDisposed) _shellPanel.Dispose(); } catch { }
            _fBody.Dispose();
            _fMeta.Dispose();
            _fMetaBold.Dispose();
            _fTitle.Dispose();
            _fInput.Dispose();
        }
        base.Dispose(disposing);
    }
}
