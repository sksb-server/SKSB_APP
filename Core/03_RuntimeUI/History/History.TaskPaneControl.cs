namespace SKSB_App.Core.RuntimeUI.History;

using System.Drawing;
using System.Globalization;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using SKSB_App.Core.Localization;

[ComVisible(true)]
[Guid("A54EFF67-02FF-4ED8-B178-82A6567E5C1B")]
public interface IHistoryTaskPaneControl { }

/// <summary>
/// Read-only per-cell History hosted in the History Custom Task Pane / Cell Guide. HTTP runs on thread-pool threads;
/// every UI mutation is marshalled back with <see cref="Control.BeginInvoke(Delegate)"/>. Never touches Excel COM.
/// Must stay public, <c>[ComVisible(true)]</c>, and keep a parameterless constructor (required for CTP COM hosting).
/// </summary>
[ComVisible(true)]
[Guid("DB05AC3C-9CEF-4FB5-894B-CE239FA93C07")]
[ProgId("SKSB_App.HistoryTaskPaneControl")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IHistoryTaskPaneControl))]
public class HistoryTaskPaneControl : UserControl, IHistoryTaskPaneControl
{
    private const int PageSize = 30;
    private static string PromptSelect => Loc.T("history.prompt.select");
    private static string PromptSaveFirst => Loc.T("history.prompt.saveFirst");
    private static readonly Color ColSource = Color.FromArgb(37, 99, 235);
    private static readonly TimeSpan Myt = TimeSpan.FromHours(8);

    private static readonly Color ColText = Color.FromArgb(31, 41, 55);
    private static readonly Color ColMuted = Color.FromArgb(107, 114, 128);
    private static readonly Color ColAdd = Color.FromArgb(22, 163, 74);
    private static readonly Color ColMod = Color.FromArgb(202, 138, 4);
    private static readonly Color ColDel = Color.FromArgb(220, 38, 38);

    private readonly Font _font = new("Segoe UI", 9f);
    private readonly Font _fontBold = new("Segoe UI Semibold", 9f);
    private readonly Font _fontSmall = new("Segoe UI", 8f);

    private readonly Label _cellLabel = new();
    private readonly Label _status = new();
    private readonly Button _refresh = new();
    private readonly FlowLayoutPanel _list = new();
    private Button? _loadOlder;
    private Panel? _header;

    private string _module = string.Empty;
    private string? _tableKey, _rowKey, _field, _displayTitle;
    private string? _srcOrigin, _srcHeadline, _srcFile, _srcRowLine, _srcApproved;
    private Control? _sourceCard;
    private int _offset;
    private int _generation;
    private bool _loading;
    private bool _embedded;
    private int _lastItemWidth;
    private CancellationTokenSource _cts = new();

    private float DpiScale => (DeviceDpi > 0 ? DeviceDpi : 96f) / 96f;
    private int S(int px) => Math.Max(1, (int)Math.Round(px * DpiScale));

    /// <summary>Compacts the layout when embedded in the Cell Guide pane (cell label + Refresh stay visible).</summary>
    public void SetEmbeddedMode(bool embedded)
    {
        try
        {
            _embedded = embedded;
            MinimumSize = embedded ? Size.Empty : new Size(S(300), S(200));
            ApplyHeaderLayout();
        }
        catch { }
    }

    private void ApplyHeaderLayout()
    {
        _refresh.AutoSize = true;
        _refresh.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _refresh.Padding = new Padding(S(6), S(2), S(6), S(2));
        _refresh.MinimumSize = _embedded ? new Size(S(64), S(24)) : new Size(S(74), S(26));
        if (_header != null) _header.Height = Math.Max(S(36), _refresh.PreferredSize.Height + S(10));
    }

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        ApplyHeaderLayout();
    }

    protected override void OnDpiChangedAfterParent(EventArgs e)
    {
        base.OnDpiChangedAfterParent(e);
        MinimumSize = _embedded ? Size.Empty : new Size(S(300), S(200));
        ApplyHeaderLayout();
        UpdateStatusHeight();
        ResizeItems(force: true);
    }

    protected override void OnResize(EventArgs e)
    {
        base.OnResize(e);
        UpdateStatusHeight();
    }

    /// <summary>Grows the status strip so wrapped error/status text is not clipped.</summary>
    private void UpdateStatusHeight()
    {
        try
        {
            if (IsDisposed) return;
            string text = _status.Text ?? string.Empty;
            var sz = TextRenderer.MeasureText(text, _status.Font,
                new Size(Math.Max(S(100), ClientSize.Width - _status.Padding.Horizontal), int.MaxValue), TextFormatFlags.WordBreak);
            int h = Math.Max(S(24), sz.Height + _status.Padding.Vertical + S(4));
            if (_status.Height != h) _status.Height = h;
        }
        catch { }
    }

    public HistoryTaskPaneControl()
    {
        AutoScaleMode = AutoScaleMode.Dpi;
        DoubleBuffered = true;
        BackColor = Color.White;
        Font = _font;
        Dock = DockStyle.Fill;
        MinimumSize = new Size(S(300), S(200));

        _list.Dock = DockStyle.Fill;
        _list.FlowDirection = FlowDirection.TopDown;
        _list.WrapContents = false;
        _list.AutoScroll = true;
        _list.BackColor = Color.White;
        _list.Padding = new Padding(4, 4, 4, 8);
        _list.Resize += (_, _) => ResizeItems();

        _status.Dock = DockStyle.Top;
        _status.Height = S(24);
        _status.ForeColor = ColMuted;
        _status.Font = _fontSmall;
        _status.Padding = new Padding(S(10), S(4), S(10), 0);
        _status.Text = PromptSelect;
        _status.TextChanged += (_, _) => UpdateStatusHeight();

        _cellLabel.Dock = DockStyle.Fill;
        _cellLabel.Font = _fontBold;
        _cellLabel.ForeColor = ColText;
        _cellLabel.TextAlign = ContentAlignment.MiddleLeft;
        _cellLabel.AutoEllipsis = true;
        _cellLabel.Text = "History";

        _refresh.Text = Loc.T("history.btn.refresh");
        _refresh.Dock = DockStyle.Right;
        _refresh.FlatStyle = FlatStyle.Flat;
        _refresh.FlatAppearance.BorderColor = Color.FromArgb(209, 213, 219);
        _refresh.Click += (_, _) => Reload();

        _header = new Panel { Dock = DockStyle.Top, Height = S(36), Padding = new Padding(S(10), S(4), S(8), S(4)), BackColor = Color.White };
        _header.Controls.Add(_cellLabel);
        _header.Controls.Add(_refresh);
        ApplyHeaderLayout();

        // Docking order: Fill first, then Top controls from bottom-most to top-most.
        Controls.Add(_list);
        Controls.Add(_status);
        Controls.Add(_header);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            try { _cts.Cancel(); } catch { }
            _cts.Dispose();
            _font.Dispose(); _fontBold.Dispose(); _fontSmall.Dispose();
        }
        base.Dispose(disposing);
    }

    // =========================================================================
    // Context & loading
    // =========================================================================
    /// <summary>Remembers the module; shows the empty prompt when no cell context has been set yet.</summary>
    public void EnsureLoaded(string moduleName)
    {
        _module = moduleName ?? string.Empty;
        if (string.IsNullOrWhiteSpace(_tableKey) && string.IsNullOrWhiteSpace(_field) && _list.Controls.Count == 0 && !_loading)
            ShowMessage(null, PromptSelect);
    }

    /// <summary>Sets the selected cell whose history is shown. Safe to call from any thread.</summary>
    public void SetCellContext(string? moduleName, string? tableKey, string? rowKey, string? field, string? displayTitle = null)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(() => SetCellContext(moduleName, tableKey, rowKey, field, displayTitle))); } catch { }
            return;
        }
        _module = moduleName ?? _module;
        string? t = Norm(tableKey), r = Norm(rowKey), f = Norm(field);
        bool changed = !string.Equals(t, _tableKey, StringComparison.OrdinalIgnoreCase)
                    || !string.Equals(r, _rowKey, StringComparison.OrdinalIgnoreCase)
                    || !string.Equals(f, _field, StringComparison.OrdinalIgnoreCase);
        if (!changed) return;
        _tableKey = t; _rowKey = r; _field = f;
        _displayTitle = string.IsNullOrWhiteSpace(displayTitle) ? null : displayTitle.Trim();
        Reload();
    }

    private static string? Norm(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();

    private bool HasDataCell => !string.IsNullOrWhiteSpace(_tableKey) && !string.IsNullOrWhiteSpace(_field);

    /// <summary>Sets the cell's current Source/provenance. Call before <see cref="SetCellContext"/>; repaints the Source card in place only.</summary>
    public void SetSourceInfo(string? origin, string? headline, string? fileName, string? rowLine, string? approvedLine)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(() => SetSourceInfo(origin, headline, fileName, rowLine, approvedLine))); } catch { }
            return;
        }
        string? o = Norm(origin), h = Norm(headline), f = Norm(fileName), r = Norm(rowLine), a = Norm(approvedLine);
        if (o == _srcOrigin && h == _srcHeadline && f == _srcFile && r == _srcRowLine && a == _srcApproved) return;
        _srcOrigin = o; _srcHeadline = h; _srcFile = f; _srcRowLine = r; _srcApproved = a;
        if (_sourceCard != null && HasDataCell && _list.Controls.Contains(_sourceCard))
        {
            _list.SuspendLayout();
            var old = _sourceCard;
            _list.Controls.Remove(old); old.Dispose();
            _sourceCard = BuildSourceCard();
            _list.Controls.Add(_sourceCard);
            _list.Controls.SetChildIndex(_sourceCard, 0);
            _list.ResumeLayout(true);
        }
    }

    /// <summary>Re-applies localized text. Safe to call from any thread.</summary>
    public void RefreshLanguage()
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(RefreshLanguage)); } catch { }
            return;
        }
        _refresh.Text = Loc.T("history.btn.refresh");
        ApplyHeaderLayout();
        Reload();
    }

    private void ClearList()
    {
        _sourceCard = null;
        _loadOlder = null;
        _list.SuspendLayout();
        var snapshot = _list.Controls.Cast<Control>().ToArray();
        _list.Controls.Clear();
        foreach (var c in snapshot) c.Dispose();
        _list.ResumeLayout();
        _lastItemWidth = 0;
    }

    private void CancelPending()
    {
        try { _cts.Cancel(); } catch { }
        try { _cts.Dispose(); } catch { }
        _cts = new CancellationTokenSource();
        _generation++;
        _loading = false;
    }

    private void ShowMessage(string? cellText, string message)
    {
        CancelPending();
        ClearList();
        _offset = 0;
        _cellLabel.Text = cellText ?? "History";
        _status.Text = message;
    }

    private void Reload()
    {
        if (string.IsNullOrWhiteSpace(_tableKey) || string.IsNullOrWhiteSpace(_field))
        {
            ShowMessage(null, PromptSelect);
            return;
        }
        if (string.IsNullOrWhiteSpace(_rowKey))
        {
            ShowMessage(_field, PromptSaveFirst);
            AddSourceCard();
            return;
        }
        CancelPending();
        ClearList();
        AddSourceCard();
        _offset = 0;
        _cellLabel.Text = $"{_displayTitle ?? _field} · {_rowKey}";
        _ = LoadPageAsync();
    }

    private void Ui(Action action)
    {
        try
        {
            if (IsDisposed || !IsHandleCreated) return;
            BeginInvoke(action);
        }
        catch { /* control torn down */ }
    }

    private async Task LoadPageAsync()
    {
        if (_loading) return;
        string? table = _tableKey, row = _rowKey, field = _field;
        if (table == null || row == null || field == null) return;
        _loading = true;
        int gen = _generation;
        var ct = _cts.Token;
        int offset = _offset;
        _status.Text = Loc.T("history.status.loading");
        if (_loadOlder != null) _loadOlder.Enabled = false;

        try
        {
            var resp = await Task.Run(() => HistoryClient.GetCellHistoryAsync(table, row, field, PageSize, offset, ct), ct).ConfigureAwait(false);
            Ui(() =>
            {
                if (gen != _generation) return;
                RenderPage(resp);
            });
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { }
        catch (Exception ex)
        {
            Ui(() =>
            {
                if (gen != _generation) return;
                _loading = false;
                _status.Text = ex is HttpRequestException or TaskCanceledException
                    ? Loc.T("history.status.unreachable")
                    : string.Format(Loc.T("history.status.error"), ex.Message);
                if (_loadOlder != null) _loadOlder.Enabled = true;
            });
        }
    }

    private void RenderPage(CellHistoryResponse resp)
    {
        _loading = false;
        _list.SuspendLayout();
        if (_loadOlder != null) { _list.Controls.Remove(_loadOlder); _loadOlder.Dispose(); _loadOlder = null; }

        foreach (var item in resp.Items) _list.Controls.Add(BuildCard(item));
        _offset = resp.Offset + resp.Items.Count;

        if (resp.HasMore)
        {
            _loadOlder = new Button { Text = Loc.T("history.btn.loadOlder"), AutoSize = true, FlatStyle = FlatStyle.Flat, Margin = new Padding(8, 8, 8, 8) };
            _loadOlder.FlatAppearance.BorderColor = Color.FromArgb(209, 213, 219);
            _loadOlder.Click += (_, _) => _ = LoadPageAsync();
            _list.Controls.Add(_loadOlder);
        }
        _status.Text = _offset == 0
            ? Loc.T("history.status.empty")
            : string.Format(Loc.T("history.status.showing"), Math.Min(_offset, Math.Max(resp.Total, _offset)), Math.Max(resp.Total, _offset));
        _list.ResumeLayout(true);
        _lastItemWidth = ItemWidth;
    }

    // =========================================================================
    // Layout helpers
    // =========================================================================
    private int ItemWidth => Math.Max(220, _list.ClientSize.Width - _list.Padding.Horizontal - 8);

    private void ResizeItems(bool force = false)
    {
        int w = ItemWidth;
        if (_list.Controls.Count == 0) return;
        if (!force && w == _lastItemWidth) return;
        _lastItemWidth = w;
        _list.SuspendLayout();
        foreach (Control c in _list.Controls)
        {
            if (c is Button) continue;
            c.SuspendLayout();
            c.Width = w;
            ApplyWrap(c, w);
            c.ResumeLayout(false);
        }
        _list.ResumeLayout(true);
    }

    private static void ApplyWrap(Control parent, int width)
    {
        foreach (Control c in parent.Controls)
        {
            if (c is Label { Tag: int indent } lbl)
            {
                var max = new Size(Math.Max(60, width - indent), 0);
                if (lbl.MaximumSize != max) lbl.MaximumSize = max;
            }
            if (c.HasChildren) ApplyWrap(c, width);
        }
    }

    /// <summary>Wrapping label; Tag holds the horizontal space reserved to the left/right of it.</summary>
    private Label MakeLabel(string text, Font font, Color color, int indent) => new()
    {
        Text = text, Font = font, ForeColor = color, AutoSize = true, Tag = indent,
        MaximumSize = new Size(Math.Max(60, ItemWidth - indent), 0), Margin = new Padding(0, 1, 0, 1)
    };

    // =========================================================================
    // History card
    // =========================================================================
    private enum Kind { Inserted, Updated, Deleted }

    private static (Kind Kind, string Text, Color Color) ActionStyle(string? action)
    {
        string a = (action ?? string.Empty).Trim().ToLowerInvariant();
        if (a.StartsWith("add") || a.StartsWith("ins") || a.StartsWith("creat")) return (Kind.Inserted, Loc.T("history.action.inserted"), ColAdd);
        if (a.StartsWith("del") || a.StartsWith("rem")) return (Kind.Deleted, Loc.T("history.action.deleted"), ColDel);
        return (Kind.Updated, Loc.T("history.action.updated"), ColMod);
    }

    private void AddSourceCard()
    {
        if (!HasDataCell) return;
        _sourceCard = BuildSourceCard();
        _list.Controls.Add(_sourceCard);
        _list.Controls.SetChildIndex(_sourceCard, 0);
    }

    private Control BuildSourceCard()
    {
        var card = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Width = ItemWidth, Padding = new Padding(S(24), S(4), S(4), S(6)), Margin = new Padding(0), BackColor = Color.White
        };
        card.SuspendLayout();
        card.Paint += (_, e) =>
        {
            e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using var b = new SolidBrush(ColSource);
            e.Graphics.FillEllipse(b, S(6), S(8), S(12), S(12));
        };
        card.Controls.Add(MakeLabel(Loc.T("history.action.source"), _fontBold, ColSource, S(30)));
        if (!string.IsNullOrEmpty(_srcOrigin)) card.Controls.Add(MakeLabel(_srcOrigin, _fontBold, ColText, S(30)));
        if (!string.IsNullOrEmpty(_srcHeadline)) card.Controls.Add(MakeLabel(_srcHeadline, _font, ColText, S(30)));
        if (!string.IsNullOrEmpty(_srcFile)) card.Controls.Add(MakeLabel(string.Format(Loc.T("history.label.file"), _srcFile), _fontSmall, ColMuted, S(30)));
        if (!string.IsNullOrEmpty(_srcRowLine)) card.Controls.Add(MakeLabel(_srcRowLine, _fontSmall, ColMuted, S(30)));
        if (!string.IsNullOrEmpty(_srcApproved)) card.Controls.Add(MakeLabel(_srcApproved, _fontSmall, ColMuted, S(30)));
        if (card.Controls.Count == 1)
            card.Controls.Add(MakeLabel(Loc.T("history.source.none"), new Font(_fontSmall, FontStyle.Italic), ColMuted, S(30)));
        card.ResumeLayout(false);
        return card;
    }

    private static string ShowValue(string? v) => string.IsNullOrEmpty(v) ? "∅" : (v.Length > 120 ? v[..117] + "…" : v);

    private Control BuildCard(CellHistoryItem item)
    {
        var (kind, label, dot) = ActionStyle(item.Action);
        var card = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Width = ItemWidth, Padding = new Padding(S(24), S(4), S(4), S(6)), Margin = new Padding(0), BackColor = Color.White
        };
        card.SuspendLayout();
        card.Paint += (_, e) =>
        {
            e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using var b = new SolidBrush(dot);
            e.Graphics.FillEllipse(b, S(6), S(8), S(12), S(12));
        };

        card.Controls.Add(MakeLabel(label, _fontBold, dot, S(30)));

        string act = (item.Action ?? string.Empty).Trim().ToLowerInvariant();
        if (kind == Kind.Updated)
            card.Controls.Add(MakeLabel($"{ShowValue(item.OldValue)} → {ShowValue(item.NewValue)}", _font, ColText, S(30)));
        else if (kind == Kind.Inserted && !string.IsNullOrEmpty(item.NewValue))
            card.Controls.Add(MakeLabel(ShowValue(item.NewValue), _font, ColText, S(30)));
        else if (kind == Kind.Deleted && !string.IsNullOrEmpty(item.OldValue))
            card.Controls.Add(MakeLabel(ShowValue(item.OldValue), _font, ColText, S(30)));

        string by = string.IsNullOrWhiteSpace(item.By) || string.Equals(item.By.Trim(), "snapshot", StringComparison.OrdinalIgnoreCase)
            ? Loc.T("history.label.preTracking") : item.By.Trim();
        card.Controls.Add(MakeLabel(string.Format(Loc.T("history.label.by"), by), _fontSmall, ColMuted, S(30)));

        var from = new List<string>();
        if (!string.IsNullOrWhiteSpace(item.Via)) from.Add(item.Via!.Trim());
        if (!string.IsNullOrWhiteSpace(item.SourceFile)) from.Add(item.SourceFile!.Trim());
        if (!string.IsNullOrWhiteSpace(item.Source) && !string.Equals(item.Source.Trim(), "snapshot", StringComparison.OrdinalIgnoreCase)
            && !from.Contains(item.Source.Trim(), StringComparer.OrdinalIgnoreCase))
            from.Add(item.Source.Trim());
        if (from.Count > 0) card.Controls.Add(MakeLabel(string.Format(Loc.T("history.label.from"), string.Join(" · ", from)), _fontSmall, ColMuted, S(30)));

        if (!string.IsNullOrWhiteSpace(item.ApprovedBy))
            card.Controls.Add(MakeLabel(string.IsNullOrWhiteSpace(item.ApprovedVia)
                ? string.Format(Loc.T("history.label.approvedBy"), item.ApprovedBy!.Trim())
                : string.Format(Loc.T("history.label.approvedByVia"), item.ApprovedBy!.Trim(), item.ApprovedVia!.Trim()), _fontSmall, ColMuted, S(30)));

        string when = item.At.HasValue
            ? item.At.Value.ToUniversalTime().Add(Myt).ToString("dd MMM yyyy HH:mm", CultureInfo.InvariantCulture) + " MYT"
            : Loc.T("history.label.unknownTime");
        card.Controls.Add(MakeLabel(when, _fontSmall, ColMuted, S(30)));

        card.ResumeLayout(false);
        return card;
    }
}
