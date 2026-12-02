namespace SKSB_App.ReportGenerator;

using System;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;

// Worksheet drop overlay

/// <summary>
/// Nearly invisible, topmost drop target laid over Excel's grid while an external file drag is in progress.
/// Excel rejects file drops on the grid itself, so this catches the drop and inserts at the cell underneath.
/// </summary>
public class WorksheetDropOverlayForm : Form
{
    private const int WS_EX_NOACTIVATE = 0x08000000;
    private const int WS_EX_TOOLWINDOW = 0x00000080;

    public WorksheetDropOverlayForm()
    {
        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.Manual;
        BackColor = Color.Black;
        Opacity = 0.01;
        AllowDrop = true;
        TopMost = true;
    }

    protected override bool ShowWithoutActivation => true;

    protected override CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.ExStyle |= WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW;
            return cp;
        }
    }

    private static string[] ExtractImages(DragEventArgs e)
    {
        if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop) && e.Data.GetData(DataFormats.FileDrop) is string[] files)
            return files.Where(ImageProcessor.IsSupportedImage).ToArray();
        return Array.Empty<string>();
    }

    protected override void OnDragEnter(DragEventArgs drgevent)
    {
        base.OnDragEnter(drgevent);
        if (ExtractImages(drgevent).Length > 0) drgevent.Effect = DragDropEffects.Copy;
        else { drgevent.Effect = DragDropEffects.None; Hide(); }
    }

    protected override void OnDragOver(DragEventArgs drgevent)
    {
        base.OnDragOver(drgevent);
        drgevent.Effect = ExtractImages(drgevent).Length > 0 ? DragDropEffects.Copy : DragDropEffects.None;
    }

    protected override void OnDragLeave(EventArgs e)
    {
        base.OnDragLeave(e);
        Hide();
    }

    protected override void OnDragDrop(DragEventArgs drgevent)
    {
        base.OnDragDrop(drgevent);
        var images = ExtractImages(drgevent);
        int dropX = drgevent.X, dropY = drgevent.Y;
        Hide();
        if (images.Length == 0) return;

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic? area = null;
                try
                {
                    dynamic hit = app.ActiveWindow.RangeFromPoint(dropX, dropY);
                    try { area = hit.MergeArea; }                       // Range
                    catch { area = hit.TopLeftCell.MergeArea; }         // Shape
                }
                catch (Exception ex) { Logger.LogException("RangeFromPoint", ex); }
                area ??= app.ActiveCell.MergeArea;

                try { area.Cells.Item(1, 1).Select(); } catch { }
                PhotoManager.InsertPhotosAtArea(area, images);
            }
            catch (Exception ex) { Logger.LogException("WorksheetDropOverlay insert", ex); }
        });
    }
}

/// <summary>Watches for an external (e.g. Explorer) drag entering the worksheet area and raises the overlay.</summary>
public static class WorksheetDropTracker
{
    private static readonly uint CurrentPid = (uint)System.Diagnostics.Process.GetCurrentProcess().Id;

    [StructLayout(LayoutKind.Sequential)] private struct POINT { public int X, Y; }
    [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }

    [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int vKey);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern bool GetCursorPos(out POINT p);
    [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Auto)]
    private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string? cls, string? title);

    private const int VK_LBUTTON = 0x01;
    private const int HideGraceMs = 300; // lets an in-flight OLE drop reach the overlay before it disappears

    private static System.Windows.Forms.Timer? _timer;
    private static WorksheetDropOverlayForm? _overlay;
    private static bool _wasDown;
    private static bool _externalDrag;
    private static DateTime _hideAt = DateTime.MaxValue;
    private static bool _ticking;

    public static void Start()
    {
        if (_timer != null) return;
        _timer = new System.Windows.Forms.Timer { Interval = 150 };
        _timer.Tick += (_, _) => Tick();
        _timer.Start();
    }

    public static void Stop()
    {
        try { _timer?.Stop(); _timer?.Dispose(); } catch { }
        _timer = null;
        try { _overlay?.Hide(); _overlay?.Dispose(); } catch { }
        _overlay = null;
    }

    private static bool TryGetGridRect(out RECT rect)
    {
        rect = default;
        try
        {
            IntPtr xl = (IntPtr)(int)((dynamic)ExcelDnaUtil.Application).Hwnd;
            IntPtr desk = FindWindowEx(xl, IntPtr.Zero, "XLDESK", null);
            if (desk == IntPtr.Zero) return false;
            IntPtr grid = FindWindowEx(desk, IntPtr.Zero, "EXCEL7", null); // topmost = active workbook window
            return grid != IntPtr.Zero && GetWindowRect(grid, out rect);
        }
        catch { return false; }
    }

    private static void Tick()
    {
        if (_ticking) return;
        _ticking = true;
        try
        {
            bool down = (GetAsyncKeyState(VK_LBUTTON) & 0x8000) != 0;

            if (!SettingsManager.AutoFitDroppedImages)
            {
                _wasDown = false; _externalDrag = false;
                if (_overlay is { Visible: true }) _overlay.Hide();
                return;
            }

            if (!down)
            {
                _wasDown = false;
                _externalDrag = false;
                if (_overlay is { Visible: true })
                {
                    if (_hideAt == DateTime.MaxValue) _hideAt = DateTime.UtcNow.AddMilliseconds(HideGraceMs);
                    else if (DateTime.UtcNow >= _hideAt) { _overlay.Hide(); _hideAt = DateTime.MaxValue; }
                }
                return;
            }

            _hideAt = DateTime.MaxValue;
            if (!GetCursorPos(out var pt)) return;
            bool haveRect = TryGetGridRect(out var r);
            bool inside = haveRect && pt.X >= r.Left && pt.X < r.Right && pt.Y >= r.Top && pt.Y < r.Bottom;

            if (!_wasDown)
            {
                // Button just went down: an external drag starts outside the grid with another app in front.
                _wasDown = true;
                GetWindowThreadProcessId(GetForegroundWindow(), out uint pid);
                _externalDrag = !inside && pid != CurrentPid;
                return;
            }

            if (_externalDrag && inside && (_overlay == null || !_overlay.Visible))
            {
                _overlay ??= new WorksheetDropOverlayForm();
                _overlay.Bounds = new Rectangle(r.Left, r.Top, r.Right - r.Left, r.Bottom - r.Top);
                _overlay.Show();
            }
        }
        catch (Exception ex)
        {
            if (ex is not COMException) Logger.LogException("WorksheetDropTracker", ex);
        }
        finally { _ticking = false; }
    }
}
