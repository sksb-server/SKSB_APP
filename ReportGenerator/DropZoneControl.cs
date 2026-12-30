namespace SKSB_App.ReportGenerator;

using SKSB_App.Core.Localization;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;
// Drop zone panel

/// <summary>Wraps Excel's main window handle so forms can be owned by it.</summary>
public sealed class ExcelWindowOwner : IWin32Window
{
    public IntPtr Handle { get; }

    public ExcelWindowOwner()
    {
        IntPtr h = IntPtr.Zero;
        try { h = (IntPtr)(int)((dynamic)ExcelDnaUtil.Application).Hwnd; } catch { }
        Handle = h;
    }
}

/// <summary>
/// Modeless Bulk Photo Staging Tray: drop / add many photos (or folders), preview them, then insert them one by one,
/// in bulk into the selection, or into empty "Photo" cells. Files are inserted from their original paths so EXIF
/// timestamp and GPS survive.
/// </summary>
[ComVisible(true)]
[Guid("A3F1C7E2-5B94-4D68-8E2A-7C1D9B04F6A3")]
public interface IDropZoneTaskPaneControl { }

/// <summary>Task pane content. Must stay public with a parameterless constructor (CustomTaskPaneFactory requirement).</summary>
[ComVisible(true)]
[Guid("6D2E8B15-C4A7-49F0-B3D1-2E8A5F7C9140")]
[ProgId("SKSB_App.ReportGenerator.DropZoneTaskPaneControl")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IDropZoneTaskPaneControl))]
public class DropZoneTaskPaneControl : UserControl, IDropZoneTaskPaneControl
{
    private int _thumbSize;
    private int TileSize => _thumbSize + 4;
    private int _sizeGen;
    private readonly System.Windows.Forms.Timer _resizeDebounceTimer;
    private readonly TrackBar _slider;
    private readonly Label _lblThumbSize;
    private ImageList _imageList;

    private sealed class StagedPhoto
    {
        public string FilePath = string.Empty;
        public string FileName = string.Empty;
        public string Timestamp = string.Empty;
        public bool IsInserted;
        public Bitmap? RawThumb;
        public int ImageIndex;
        public ListViewItem? Item;
    }

    private sealed class BufferedListView : ListView
    {
        public BufferedListView() { DoubleBuffered = true; }
    }

    private enum InsertMode { Selection, EmptyCells }

    private readonly List<StagedPhoto> _items = new();
    private readonly HashSet<string> _paths = new(StringComparer.OrdinalIgnoreCase);
    private readonly BufferedListView _list;
    private readonly Panel _stage;
    private readonly Label _hint;
    private readonly Panel _previewPanel;
    private readonly Splitter _previewSplitter;
    private readonly PictureBox _previewBox;
    private readonly Label _previewCaption;
    private readonly Button _btnPreviewToggle;
    private readonly Button _btnClearInserted;
    private readonly Button _btnClearAll;
    private readonly Label _lblTarget;
    private readonly Button _btnInsertSelected;
    private readonly Button _btnInsertAll;
    private readonly Button _btnFillEmpty;
    private readonly CheckBox _chkTime;
    private readonly CheckBox _chkLoc;
    private readonly ToolStripMenuItem _miInsert;
    private readonly ToolStripMenuItem _miUnmark;
    private readonly ToolStripMenuItem _miRemove;

    private int _previewGen;
    private bool _busy;
    private bool _suppressSelection;
    private StagedPhoto? _previewed;

    public DropZoneTaskPaneControl()
    {
        _thumbSize = SettingsManager.ThumbnailSize;
        AllowDrop = true;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9f);

        _imageList = new ImageList { ImageSize = new Size(TileSize, TileSize), ColorDepth = ColorDepth.Depth32Bit };
        _sizeGen = 0;
        // Force native HIMAGELIST creation immediately so Images.Add/set copies pixels right away instead of
        // deferring references to managed Bitmaps that are disposed by 'using'.
        _ = _imageList.Handle;

        // ---------------- Center staging area
        _stage = new Panel { Dock = DockStyle.Fill, AllowDrop = true, Padding = new Padding(10) };
        _stage.Paint += PaintStage;
        _stage.Resize += (_, _) => _stage.Invalidate();

        _hint = new Label
        {
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = Color.FromArgb(51, 65, 85),
            Font = new Font("Segoe UI", 10f, FontStyle.Bold),
            Text = Loc.T("report.dropZone.hint"),
            AllowDrop = true,
            BackColor = Color.Transparent
        };

        _list = new BufferedListView
        {
            Dock = DockStyle.Fill,
            View = View.LargeIcon,
            MultiSelect = true,
            HideSelection = false,
            AllowDrop = true,
            LargeImageList = _imageList,
            BorderStyle = BorderStyle.None,
            Visible = false
        };
        _list.SelectedIndexChanged += (_, _) => OnSelectionChangedInternal();
        _list.MouseDoubleClick += OnListMouseDoubleClick;
        _list.KeyDown += OnListKeyDown;

        var menu = new ContextMenuStrip();
        _miInsert = new ToolStripMenuItem(Loc.T("report.dropZone.btn.insertSelected"));
        _miUnmark = new ToolStripMenuItem(Loc.T("report.dropZone.menu.unmark"));
        _miRemove = new ToolStripMenuItem(Loc.T("report.dropZone.menu.remove"));
        _miInsert.Click += (_, _) => InsertSelected();
        _miUnmark.Click += (_, _) => MarkSelectedUninserted();
        _miRemove.Click += (_, _) => RemoveSelected();
        menu.Items.AddRange(new ToolStripItem[] { _miInsert, _miUnmark, _miRemove });
        menu.Opening += (_, e) =>
        {
            bool any = _list.SelectedItems.Count > 0;
            if (!any) { e.Cancel = true; return; }
            _miInsert.Enabled = !_busy;
        };
        _list.ContextMenuStrip = menu;

        _stage.Controls.Add(_list);
        _stage.Controls.Add(_hint);

        // ---------------- Collapsible preview pane
        _previewBox = new PictureBox { Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom, Cursor = Cursors.Hand, BackColor = Color.FromArgb(241, 245, 249) };
        _previewBox.Click += (_, _) => OpenLightbox();
        _previewCaption = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 20,
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = Color.FromArgb(71, 85, 105),
            Text = Loc.T("report.dropZone.previewHint")
        };
        _previewPanel = new Panel { Dock = DockStyle.Top, Height = SettingsManager.PreviewHeight, Padding = new Padding(6, 4, 6, 2) };
        _previewPanel.Controls.Add(_previewBox);
        _previewPanel.Controls.Add(_previewCaption);

        _previewSplitter = new Splitter
        {
            Dock = DockStyle.Top,
            Height = 6,
            MinSize = 80,
            MinExtra = 100,
            BackColor = Color.FromArgb(226, 232, 240),
            Cursor = Cursors.HSplit
        };
        _previewSplitter.MouseEnter += (_, _) => _previewSplitter.BackColor = Color.FromArgb(148, 163, 184);
        _previewSplitter.MouseLeave += (_, _) => _previewSplitter.BackColor = Color.FromArgb(226, 232, 240);
        _previewSplitter.SplitterMoved += (_, _) =>
        {
            SettingsManager.PreviewHeight = _previewPanel.Height;
            if (_previewed != null && _previewPanel.Visible)
                ShowPreview(_previewed);
        };

        // ---------------- Top toolbar
        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = true,
            Padding = new Padding(4, 4, 4, 2)
        };
        Button MakeBtn(string text)
        {
            var b = new Button { Text = text, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Height = 26, Margin = new Padding(2), Font = new Font("Segoe UI", 8.5f) };
            toolbar.Controls.Add(b);
            return b;
        }
        var btnAdd = MakeBtn(Loc.T("report.dropZone.btn.addPhotos"));
        var btnAddFolder = MakeBtn(Loc.T("report.dropZone.btn.addFolder"));
        _btnClearInserted = MakeBtn(Loc.T("report.dropZone.btn.clearInserted"));
        _btnClearAll = MakeBtn(Loc.T("report.dropZone.btn.clearAll"));
        _btnPreviewToggle = MakeBtn(Loc.T("report.dropZone.btn.preview") + " \u25BE");
        btnAdd.Click += (_, _) => BrowseAndStage();
        btnAddFolder.Click += (_, _) => BrowseFolderAndStage();
        _btnClearInserted.Click += (_, _) => ClearItems(onlyInserted: true);
        _btnClearAll.Click += (_, _) => ClearItems(onlyInserted: false);
        _btnPreviewToggle.Click += (_, _) => TogglePreview();

        // ---------------- Bottom action & metadata panel
        var bottom = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 166,
            ColumnCount = 1,
            RowCount = 5,
            Padding = new Padding(10, 4, 10, 6)
        };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        bottom.RowStyles.Add(new RowStyle(SizeType.Absolute, 22f));
        bottom.RowStyles.Add(new RowStyle(SizeType.Absolute, 34f));
        bottom.RowStyles.Add(new RowStyle(SizeType.Absolute, 32f));
        bottom.RowStyles.Add(new RowStyle(SizeType.Absolute, 24f));
        bottom.RowStyles.Add(new RowStyle(SizeType.Absolute, 24f));

        _lblTarget = new Label
        {
            Dock = DockStyle.Fill,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.FromArgb(30, 64, 175),
            Text = Loc.T("report.dropZone.target.default")
        };
        _btnInsertSelected = new Button { Text = Loc.T("report.dropZone.btn.insertSelected"), Dock = DockStyle.Fill, Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), Enabled = false };
        _btnInsertSelected.Click += (_, _) => InsertSelected();

        var secondary = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
        secondary.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        secondary.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        _btnInsertAll = new Button { Text = Loc.T("report.dropZone.btn.insertAll"), Dock = DockStyle.Fill, Enabled = false };
        _btnFillEmpty = new Button { Text = Loc.T("report.dropZone.btn.fillEmpty"), Dock = DockStyle.Fill, Enabled = false };
        _btnInsertAll.Click += (_, _) => InsertAllRemaining();
        _btnFillEmpty.Click += (_, _) => FillEmptyCells();
        secondary.Controls.Add(_btnInsertAll, 0, 0);
        secondary.Controls.Add(_btnFillEmpty, 1, 0);

        _chkTime = new CheckBox { Text = Loc.T("report.dropZone.chk.timestamp"), Dock = DockStyle.Fill, Checked = SettingsManager.IncludeTimestamp };
        _chkLoc = new CheckBox { Text = Loc.T("report.dropZone.chk.location"), Dock = DockStyle.Fill, Checked = SettingsManager.IncludeLocation };
        _chkTime.CheckedChanged += (_, _) => { SettingsManager.IncludeTimestamp = _chkTime.Checked; RibbonController.RefreshMetadataToggles(); };
        _chkLoc.CheckedChanged += (_, _) => { SettingsManager.IncludeLocation = _chkLoc.Checked; RibbonController.RefreshMetadataToggles(); };

        bottom.Controls.Add(_lblTarget, 0, 0);
        bottom.Controls.Add(_btnInsertSelected, 0, 1);
        bottom.Controls.Add(secondary, 0, 2);
        bottom.Controls.Add(_chkTime, 0, 3);
        bottom.Controls.Add(_chkLoc, 0, 4);

        // ---------------- Thumbnail size slider row
        _resizeDebounceTimer = new System.Windows.Forms.Timer { Interval = 120 };
        _resizeDebounceTimer.Tick += (_, _) => { _resizeDebounceTimer.Stop(); ApplyThumbnailSize(); };

        var sizeRow = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 32,
            ColumnCount = 3,
            RowCount = 1,
            Padding = new Padding(8, 0, 8, 0)
        };
        sizeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 34f));
        sizeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        sizeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 48f));
        sizeRow.Controls.Add(new Label { Text = "Size", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Color.FromArgb(71, 85, 105) }, 0, 0);
        _slider = new TrackBar
        {
            Minimum = 48,
            Maximum = 252,
            SmallChange = 8,
            LargeChange = 34,
            TickStyle = TickStyle.BottomRight,
            TickFrequency = 34,
            AutoSize = false,
            Height = 28,
            Dock = DockStyle.Fill,
            Value = _thumbSize
        };
        _lblThumbSize = new Label { Text = $"{_thumbSize} px", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleRight, ForeColor = Color.FromArgb(71, 85, 105) };
        _slider.ValueChanged += (_, _) =>
        {
            _lblThumbSize.Text = $"{_slider.Value} px";
            _resizeDebounceTimer.Stop();
            _resizeDebounceTimer.Start();
        };
        sizeRow.Controls.Add(_slider, 1, 0);
        sizeRow.Controls.Add(_lblThumbSize, 2, 0);

        // Fill first, then edge-docked controls (last added is docked outermost).
        Controls.Add(_stage);
        Controls.Add(bottom);
        Controls.Add(_previewSplitter);
        Controls.Add(_previewPanel);
        Controls.Add(sizeRow);
        Controls.Add(toolbar);

        DragEnter += OnDragEnterInternal;
        DragDrop += OnDragDropInternal;
        foreach (Control c in new Control[] { _stage, _hint, _list })
        {
            c.DragEnter += OnDragEnterInternal;
            c.DragDrop += OnDragDropInternal;
        }

        UpdateButtons();
    }

    // ------------------------------------------------------------------ Public API

    /// <summary>Re-reads the metadata toggles (they may have been changed from the ribbon).</summary>
    public void SyncCheckboxes()
    {
        _chkTime.Checked = SettingsManager.IncludeTimestamp;
        _chkLoc.Checked = SettingsManager.IncludeLocation;
    }

    /// <summary>Updates the live "Target: ..." label (thread-safe).</summary>
    public void UpdateTargetLabel(string text)
    {
        if (IsDisposed) return;
        if (IsHandleCreated)
        {
            BeginInvoke(new Action(() => { if (!IsDisposed) _lblTarget.Text = text; }));
        }
        else
        {
            _lblTarget.Text = text;
        }
    }

    /// <summary>Applies the debounced slider value: rebuilds the image list at the new tile size and refreshes crisp thumbs.</summary>
    private void ApplyThumbnailSize()
    {
        if (IsDisposed) return;
        int newSize = Math.Clamp(_slider.Value, 48, 252);
        _thumbSize = newSize;
        SettingsManager.ThumbnailSize = _thumbSize;
        int gen = ++_sizeGen;

        _suppressSelection = true;
        _list.BeginUpdate();
        try
        {
            var old = _imageList;
            var fresh = new ImageList { ImageSize = new Size(TileSize, TileSize), ColorDepth = ColorDepth.Depth32Bit };
            _ = fresh.Handle;
            foreach (var sp in _items)
            {
                sp.ImageIndex = fresh.Images.Count;
                using (var tile = ComposeTile(sp.RawThumb, sp.IsInserted)) fresh.Images.Add(tile);
                if (sp.Item != null) sp.Item.ImageIndex = sp.ImageIndex;
            }
            _imageList = fresh;
            _list.LargeImageList = fresh;
            old.Dispose();
        }
        finally
        {
            _list.EndUpdate();
            _suppressSelection = false;
        }
        _list.Refresh();

        foreach (var sp in _items.ToList())
        {
            if (sp.RawThumb == null || Math.Max(sp.RawThumb.Width, sp.RawThumb.Height) < _thumbSize)
                ReloadThumbAsync(sp, gen, _thumbSize);
        }
    }

    private void ReloadThumbAsync(StagedPhoto sp, int gen, int targetSize)
    {
        string path = sp.FilePath;
        Task.Run(() =>
        {
            Bitmap? thumb = null;
            try { thumb = ImageProcessor.CreateThumbnail(path, targetSize); } catch { }
            if (thumb == null || IsDisposed || !IsHandleCreated) { thumb?.Dispose(); return; }
            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (IsDisposed || gen != _sizeGen || !_items.Contains(sp)) { thumb.Dispose(); return; }
                    sp.RawThumb?.Dispose();
                    sp.RawThumb = thumb;
                    RefreshTile(sp);
                }));
            }
            catch { thumb.Dispose(); }
        });
    }

    // ------------------------------------------------------------------ Staging

    private void PaintStage(object? sender, PaintEventArgs e)
    {
        if (_items.Count > 0) return;
        var r = _stage.ClientRectangle;
        r.Inflate(-6, -6);
        using var pen = new Pen(Color.FromArgb(148, 163, 184), 2f) { DashStyle = DashStyle.Dash };
        e.Graphics.DrawRectangle(pen, r);
    }

    private void BrowseAndStage()
    {
        using var fd = new OpenFileDialog
        {
            Title = Loc.T("report.dropZone.addTitle"),
            Filter = Loc.T("report.photo.imageFilter") + " (*.jpg;*.jpeg;*.png;*.bmp;*.webp)|*.jpg;*.jpeg;*.png;*.bmp;*.webp",
            Multiselect = true
        };
        if (fd.ShowDialog(new ExcelWindowOwner()) == DialogResult.OK) AddFiles(fd.FileNames);
    }

    private void BrowseFolderAndStage()
    {
        string? selectedPath = ShowModernFolderDialog(new ExcelWindowOwner(),Loc.T("report.dropZone.folderTitle"));
        if (string.IsNullOrEmpty(selectedPath)) return;

        var images = Directory.EnumerateFiles(selectedPath!)
            .Where(ImageProcessor.IsSupportedImage)
            .OrderBy(f => Path.GetFileName(f), StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (images.Count == 0)
        {
            MessageBox.Show(new ExcelWindowOwner(),Loc.T("report.dropZone.noImages"), Loc.T("report.dropZone.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        AddFiles(images);
    }

    private void AddFiles(IEnumerable<string> files)
    {
        _ = _imageList.Handle;
        var added = new List<StagedPhoto>();
        _list.BeginUpdate();
        try
        {
            foreach (string f in files)
            {
                string full;
                try { full = Path.GetFullPath(f); } catch { continue; }
                if (!ImageProcessor.IsSupportedImage(full) || !_paths.Add(full)) continue;

                var sp = new StagedPhoto { FilePath = full, FileName = Path.GetFileName(full) };
                sp.ImageIndex = _imageList.Images.Count;
                using (var tile = ComposeTile(null, false)) _imageList.Images.Add(tile);
                sp.Item = new ListViewItem(sp.FileName, sp.ImageIndex) { Tag = sp, ToolTipText = full };
                _items.Add(sp);
                _list.Items.Add(sp.Item);
                added.Add(sp);
            }
        }
        finally { _list.EndUpdate(); }

        if (added.Count == 0) return;
        UpdateStageState();
        foreach (var sp in added) LoadThumbAsync(sp);
        UpdateButtons();
    }

    private void LoadThumbAsync(StagedPhoto sp)
    {
        string path = sp.FilePath;
        Task.Run(() =>
        {
            Bitmap? thumb = null;
            string ts = string.Empty;
            try { thumb = ImageProcessor.CreateThumbnail(path, _thumbSize); } catch { }
            try { ts = ImageProcessor.GetPhotoTimestamp(path); } catch { }

            if (IsDisposed || !IsHandleCreated) { thumb?.Dispose(); return; }
            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (IsDisposed || !_items.Contains(sp)) { thumb?.Dispose(); return; }
                    sp.RawThumb?.Dispose();
                    sp.RawThumb = thumb;
                    sp.Timestamp = ts;
                    RefreshTile(sp);
                    if (ReferenceEquals(_previewed, sp)) UpdatePreviewCaption(sp);
                }));
            }
            catch { thumb?.Dispose(); }
        });
    }

    private void UpdateStageState()
    {
        bool any = _items.Count > 0;
        _list.Visible = any;
        _hint.Visible = !any;
        _stage.Invalidate();
    }

    private void RefreshTile(StagedPhoto sp)
    {
        _ = _imageList.Handle;
        if (sp.ImageIndex < 0 || sp.ImageIndex >= _imageList.Images.Count) return;
        using var tile = ComposeTile(sp.RawThumb, sp.IsInserted);
        _imageList.Images[sp.ImageIndex] = tile;
        if (sp.Item != null && sp.Item.ListView != null && sp.Item.Index >= 0 && _list.Visible)
            _list.RedrawItems(sp.Item.Index, sp.Item.Index, false);
        _list.Invalidate();
    }

    private Bitmap ComposeTile(Bitmap? thumb, bool inserted)
    {
        var tile = new Bitmap(TileSize, TileSize, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
        using var g = Graphics.FromImage(tile);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.Clear(Color.Transparent);

        Rectangle box = new Rectangle(2, 2, _thumbSize - 2, _thumbSize - 2);
        if (thumb == null)
        {
            using var b = new SolidBrush(Color.FromArgb(241, 245, 249));
            g.FillRectangle(b, box);
        }
        else
        {
            double s = Math.Min((double)box.Width / thumb.Width, (double)box.Height / thumb.Height);
            int w = Math.Max(1, (int)Math.Round(thumb.Width * s));
            int h = Math.Max(1, (int)Math.Round(thumb.Height * s));
            box = new Rectangle(box.X + (box.Width - w) / 2, box.Y + (box.Height - h) / 2, w, h);
            g.DrawImage(thumb, box);
        }

        using (var pen = new Pen(Color.FromArgb(203, 213, 225), 1f))
            g.DrawRectangle(pen, box.X, box.Y, box.Width - 1, box.Height - 1);

        if (inserted)
        {
            using (var wash = new SolidBrush(Color.FromArgb(90, 255, 255, 255)))
                g.FillRectangle(wash, box);

            const int d = 22;
            var badge = new Rectangle(TileSize - d - 3, 3, d, d);
            using (var green = new SolidBrush(Color.FromArgb(34, 197, 94)))
                g.FillEllipse(green, badge);
            using (var ring = new Pen(Color.White, 1.5f))
                g.DrawEllipse(ring, badge);
            using var f = new Font("Segoe UI", 11f, FontStyle.Bold, GraphicsUnit.Pixel);
            using var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            g.DrawString("\u2713", f, Brushes.White, new RectangleF(badge.X, badge.Y + 1, badge.Width, badge.Height), sf);
        }
        return tile;
    }

    /// <summary>Rebuilds the list + image list from <see cref="_items"/> (after removals), keeping selection.</summary>
    private void RebuildList()
    {
        var selected = new HashSet<StagedPhoto>(_list.SelectedItems.Cast<ListViewItem>().Select(i => (StagedPhoto)i.Tag!));
        _suppressSelection = true;
        _list.BeginUpdate();
        try
        {
            _list.Items.Clear();
            _imageList.Images.Clear();
            _ = _imageList.Handle;
            foreach (var sp in _items)
            {
                sp.ImageIndex = _imageList.Images.Count;
                using (var tile = ComposeTile(sp.RawThumb, sp.IsInserted)) _imageList.Images.Add(tile);
                sp.Item = new ListViewItem(sp.FileName, sp.ImageIndex) { Tag = sp, ToolTipText = sp.FilePath, Selected = selected.Contains(sp) };
                _list.Items.Add(sp.Item);
            }
        }
        finally
        {
            _list.EndUpdate();
            _suppressSelection = false;
        }
        UpdateStageState();
        OnSelectionChangedInternal();
    }

    private void ClearItems(bool onlyInserted)
    {
        if (_busy) return;
        var remove = onlyInserted ? _items.Where(i => i.IsInserted).ToList() : _items.ToList();
        RemoveItems(remove);
    }

    private void RemoveSelected()
    {
        if (_busy) return;
        RemoveItems(SelectedPhotos());
    }

    private void RemoveItems(List<StagedPhoto> remove)
    {
        if (remove.Count == 0) return;
        foreach (var sp in remove)
        {
            _items.Remove(sp);
            _paths.Remove(sp.FilePath);
            sp.RawThumb?.Dispose();
            sp.RawThumb = null;
        }
        RebuildList();
    }

    private void MarkSelectedUninserted()
    {
        foreach (var sp in SelectedPhotos())
        {
            if (!sp.IsInserted) continue;
            sp.IsInserted = false;
            RefreshTile(sp);
        }
        UpdateButtons();
    }

    private List<StagedPhoto> SelectedPhotos() =>
        _list.SelectedItems.Cast<ListViewItem>().Select(i => (StagedPhoto)i.Tag!).ToList();

    // ------------------------------------------------------------------ Selection / preview

    private void OnSelectionChangedInternal()
    {
        if (_suppressSelection) return;
        UpdateButtons();

        StagedPhoto? current = null;
        if (_list.SelectedItems.Count > 0)
        {
            var focused = _list.FocusedItem;
            var li = focused != null && focused.Selected ? focused : _list.SelectedItems[0];
            current = li.Tag as StagedPhoto;
        }
        ShowPreview(current);
    }

    private void ShowPreview(StagedPhoto? sp)
    {
        _previewed = sp;
        int gen = ++_previewGen;
        UpdatePreviewCaption(sp);

        if (sp == null || !_previewPanel.Visible)
        {
            SetPreviewImage(null);
            return;
        }

        string path = sp.FilePath;
        int previewMaxDim = Math.Clamp(Math.Max(_previewBox.Width, _previewBox.Height), 360, 1200);
        Task.Run(() =>
        {
            Bitmap? bmp = null;
            try { bmp = ImageProcessor.CreateThumbnail(path, previewMaxDim); } catch { }
            if (IsDisposed || !IsHandleCreated) { bmp?.Dispose(); return; }
            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (IsDisposed || gen != _previewGen) { bmp?.Dispose(); return; }
                    SetPreviewImage(bmp);
                }));
            }
            catch { bmp?.Dispose(); }
        });
    }

    private void SetPreviewImage(Bitmap? bmp)
    {
        var old = _previewBox.Image;
        _previewBox.Image = bmp;
        old?.Dispose();
    }

    private void UpdatePreviewCaption(StagedPhoto? sp)
    {
        _previewCaption.Text = sp == null
            ? Loc.T("report.dropZone.previewHint")
            : string.IsNullOrEmpty(sp.Timestamp) ? sp.FileName : $"{sp.FileName} \u2022 {sp.Timestamp}";
    }

    private void TogglePreview()
    {
        bool show = !_previewPanel.Visible;
        _previewPanel.Visible = show;
        _previewSplitter.Visible = show;
        _btnPreviewToggle.Text = show ? Loc.T("report.dropZone.btn.preview") + " \u25BE" : Loc.T("report.dropZone.btn.preview") + " \u25B4";
        if (show) OnSelectionChangedInternal();
    }

    private void OpenLightbox()
    {
        var sp = _previewed;
        if (sp == null) return;
        Bitmap? big = null;
        try { big = ImageProcessor.CreateThumbnail(sp.FilePath, 1000); } catch { }
        if (big == null) return;

        using var box = new PictureBox { Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom, Image = big, BackColor = Color.Black, Cursor = Cursors.Hand };
        using var lb = new Form
        {
            Text = sp.FileName,
            StartPosition = FormStartPosition.CenterScreen,
            ClientSize = new Size(Math.Min(1000, Math.Max(400, big.Width)), Math.Min(800, Math.Max(300, big.Height))),
            KeyPreview = true,
            ShowInTaskbar = false
        };
        lb.Controls.Add(box);
        box.Click += (_, _) => lb.Close();
        lb.KeyDown += (_, e) => { if (e.KeyCode == Keys.Escape) lb.Close(); };
        try { lb.ShowDialog(new ExcelWindowOwner()); }
        finally { box.Image = null; big.Dispose(); }
    }

    // ------------------------------------------------------------------ Buttons / insert

    private void UpdateButtons()
    {
        int sel = _list.SelectedItems.Count;
        int remaining = _items.Count(i => !i.IsInserted);
        _btnInsertSelected.Text = sel > 0 ? Loc.T("report.dropZone.btn.insertSelectedN", sel) : Loc.T("report.dropZone.btn.insertSelected");
        _btnInsertSelected.Enabled = sel > 0 && !_busy;
        _btnInsertAll.Enabled = remaining > 0 && !_busy;
        _btnFillEmpty.Enabled = remaining > 0 && !_busy;
        _btnClearInserted.Enabled = _items.Any(i => i.IsInserted) && !_busy;
        _btnClearAll.Enabled = _items.Count > 0 && !_busy;
    }

    private void InsertSelected()
    {
        RunInsert(SelectedPhotos(), InsertMode.Selection, null);
    }

    private void InsertAllRemaining()
    {
        RunInsert(_items.Where(i => !i.IsInserted).ToList(), InsertMode.Selection, null);
    }

    private void FillEmptyCells()
    {
        RunInsert(_items.Where(i => !i.IsInserted).ToList(), InsertMode.EmptyCells, null);
    }

    private void RunInsert(List<StagedPhoto> targets, InsertMode mode, Action? afterDone)
    {
        if (_busy || targets.Count == 0) return;
        _busy = true;
        UpdateButtons();
        var paths = targets.Select(t => t.FilePath).ToList();

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            List<string> ok = new();
            try
            {
                ok = mode == InsertMode.EmptyCells
                    ? PhotoManager.InsertPhotosIntoEmptyPhotoCells(paths)
                    : PhotoManager.InsertPhotosIntoSelectionWithResult(paths);
            }
            catch (Exception ex) { Logger.LogException("DropZoneTaskPaneControl insert", ex); }

            string targetDesc = PhotoManager.DescribeCurrentSelection();

            if (IsDisposed || !IsHandleCreated) return;
            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (IsDisposed) return;
                    var done = new HashSet<string>(ok, StringComparer.OrdinalIgnoreCase);
                    foreach (var sp in _items)
                    {
                        if (!done.Contains(sp.FilePath) || sp.IsInserted) continue;
                        sp.IsInserted = true;
                        RefreshTile(sp);
                    }
                    _busy = false;
                    UpdateButtons();
                    afterDone?.Invoke();
                    _lblTarget.Text = targetDesc;
                }));
            }
            catch { _busy = false; }
        });
    }

    private void InsertOne(StagedPhoto sp)
    {
        RunInsert(new List<StagedPhoto> { sp }, InsertMode.Selection, () =>
        {
            if (!sp.IsInserted) return;
            SelectNextUninserted(sp);
        });
    }

    private void SelectNextUninserted(StagedPhoto from)
    {
        int start = _items.IndexOf(from);
        StagedPhoto? next = null;
        for (int k = 1; k <= _items.Count; k++)
        {
            var cand = _items[(start + k) % _items.Count];
            if (!cand.IsInserted) { next = cand; break; }
        }
        if (next?.Item == null) return;
        _list.SelectedItems.Clear();
        next.Item.Selected = true;
        next.Item.Focused = true;
        next.Item.EnsureVisible();
    }

    private void OnListMouseDoubleClick(object? sender, MouseEventArgs e)
    {
        var hit = _list.GetItemAt(e.X, e.Y);
        if (hit?.Tag is StagedPhoto sp) InsertOne(sp);
    }

    private void OnListKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.KeyCode == Keys.Enter)
        {
            e.Handled = true;
            e.SuppressKeyPress = true;
            var sel = SelectedPhotos();
            if (sel.Count == 1) InsertOne(sel[0]);
            else if (sel.Count > 1) InsertSelected();
        }
        else if (e.KeyCode == Keys.Delete)
        {
            e.Handled = true;
            RemoveSelected();
        }
    }

    // ------------------------------------------------------------------ Drag & drop

    private static List<string> ExtractImages(DragEventArgs e)
    {
        var result = new List<string>();
        if (e.Data?.GetData(DataFormats.FileDrop) is not string[] paths) return result;
        foreach (string p in paths)
        {
            try
            {
                if (Directory.Exists(p))
                {
                    result.AddRange(Directory.EnumerateFiles(p)
                        .Where(ImageProcessor.IsSupportedImage)
                        .OrderBy(f => Path.GetFileName(f), StringComparer.OrdinalIgnoreCase));
                }
                else if (ImageProcessor.IsSupportedImage(p))
                {
                    result.Add(p);
                }
            }
            catch { }
        }
        return result;
    }

    private static bool HasAcceptablePaths(DragEventArgs e)
    {
        if (e.Data?.GetData(DataFormats.FileDrop) is not string[] paths) return false;
        foreach (string p in paths)
        {
            try { if (Directory.Exists(p) || ImageProcessor.IsSupportedImage(p)) return true; } catch { }
        }
        return false;
    }

    private void OnDragEnterInternal(object? sender, DragEventArgs e)
    {
        e.Effect = HasAcceptablePaths(e) ? DragDropEffects.Copy : DragDropEffects.None;
    }

    private void OnDragDropInternal(object? sender, DragEventArgs e)
    {
        var images = ExtractImages(e);
        if (images.Count > 0) AddFiles(images);
    }

    // ------------------------------------------------------------------ Cleanup

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _previewGen++;
            _sizeGen++;
            _resizeDebounceTimer.Stop();
            _resizeDebounceTimer.Dispose();
            foreach (var sp in _items)
            {
                sp.RawThumb?.Dispose();
                sp.RawThumb = null;
            }
            _items.Clear();
            var img = _previewBox.Image;
            _previewBox.Image = null;
            img?.Dispose();
            _imageList.Dispose();
        }
        base.Dispose(disposing);
    }

    #region Modern Folder Picker (IFileDialog COM Interop)

    private static string? ShowModernFolderDialog(IWin32Window owner, string title)
    {
        IFileDialog? dialog = null;
        IShellItem? item = null;
        try
        {
            dialog = (IFileDialog)new FileOpenDialogClass();
            dialog.GetOptions(out uint opts);
            // FOS_PICKFOLDERS (0x20) | FOS_FORCEFILESYSTEM (0x40) | FOS_PATHMUSTEXIST (0x800)
            dialog.SetOptions(opts | 0x20u | 0x40u | 0x800u);
            dialog.SetTitle(title);
            dialog.SetOkButtonLabel(Loc.T("report.dropZone.selectFolder"));

            uint hr = dialog.Show(owner.Handle);
            if (hr == 0) // S_OK
            {
                dialog.GetResult(out item);
                if (item != null)
                {
                    // SIGDN_FILESYSPATH = 0x80058000
                    item.GetDisplayName(0x80058000u, out string path);
                    return path;
                }
            }
            else if (hr == 0x800704C7) // HRESULT_FROM_WIN32(ERROR_CANCELLED)
            {
                return null;
            }
            return null;
        }
        catch (COMException cex) when ((uint)cex.ErrorCode == 0x800704C7)
        {
            // User cancelled via COM exception
            return null;
        }
        catch (Exception ex)
        {
            Logger.LogException("ShowModernFolderDialog failed; falling back to FolderBrowserDialog", ex);
            using var fbd = new FolderBrowserDialog
            {
                Description = title,
                ShowNewFolderButton = false
            };
            return fbd.ShowDialog(owner) == DialogResult.OK ? fbd.SelectedPath : null;
        }
        finally
        {
            if (item != null)
            {
                try { Marshal.FinalReleaseComObject(item); } catch { }
            }
            if (dialog != null)
            {
                try { Marshal.FinalReleaseComObject(dialog); } catch { }
            }
        }
    }

    [ComImport]
    [Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")]
    [ClassInterface(ClassInterfaceType.None)]
    [TypeLibType(TypeLibTypeFlags.FCanCreate)]
    private class FileOpenDialogClass { }

    [ComImport]
    [Guid("42f85136-db7e-439c-85f1-e4075d135fc8")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IFileDialog
    {
        [PreserveSig]
        uint Show([In] IntPtr parent);
        void SetFileTypes([In] uint cFileTypes, [In] IntPtr rgFilterSpec);
        void SetFileTypeIndex([In] uint iFileType);
        void GetFileTypeIndex(out uint piFileType);
        void Advise([In] IntPtr pfde, out uint pdwCookie);
        void Unadvise([In] uint dwCookie);
        void SetOptions([In] uint fos);
        void GetOptions(out uint pfos);
        void SetDefaultFolder([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi);
        void SetFolder([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi);
        void GetFolder([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
        void GetCurrentSelection([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
        void SetFileName([In, MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
        void SetTitle([In, MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
        void SetOkButtonLabel([In, MarshalAs(UnmanagedType.LPWStr)] string pszText);
        void SetFileNameLabel([In, MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
        void GetResult([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
    }

    [ComImport]
    [Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellItem
    {
        void BindToHandler([In] IntPtr pbc, [In] ref Guid bhid, [In] ref Guid riid, out IntPtr ppv);
        void GetParent([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
        void GetDisplayName([In] uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
        void GetAttributes([In] uint sfgaoMask, out uint psfgaoAttribs);
        void Compare([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi, [In] uint hint, out int piOrder);
    }

    #endregion
}
