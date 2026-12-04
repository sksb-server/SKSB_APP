namespace SKSB_App.Portal;

using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.InteropServices;

/// <summary>Renders the unresolved-notification count as a taskbar overlay icon (ITaskbarList3).</summary>
internal sealed class TaskbarBadgeService : IDisposable
{
    [ComImport, Guid("EA1AFB91-9E28-4B86-90E9-9E9F8A5EEFAF"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ITaskbarList3
    {
        [PreserveSig] int HrInit();
        [PreserveSig] int AddTab(IntPtr hwnd);
        [PreserveSig] int DeleteTab(IntPtr hwnd);
        [PreserveSig] int ActivateTab(IntPtr hwnd);
        [PreserveSig] int SetActiveAlt(IntPtr hwnd);
        [PreserveSig] int MarkFullscreenWindow(IntPtr hwnd, [MarshalAs(UnmanagedType.Bool)] bool fFullscreen);
        [PreserveSig] int SetProgressValue(IntPtr hwnd, ulong ullCompleted, ulong ullTotal);
        [PreserveSig] int SetProgressState(IntPtr hwnd, int tbpFlags);
        [PreserveSig] int RegisterTab(IntPtr hwndTab, IntPtr hwndMDI);
        [PreserveSig] int UnregisterTab(IntPtr hwndTab);
        [PreserveSig] int SetTabOrder(IntPtr hwndTab, IntPtr hwndInsertBefore);
        [PreserveSig] int SetTabActive(IntPtr hwndTab, IntPtr hwndMDI, uint dwReserved);
        [PreserveSig] int ThumbBarAddButtons(IntPtr hwnd, uint cButtons, IntPtr pButtons);
        [PreserveSig] int ThumbBarUpdateButtons(IntPtr hwnd, uint cButtons, IntPtr pButtons);
        [PreserveSig] int ThumbBarSetImageList(IntPtr hwnd, IntPtr himl);
        [PreserveSig] int SetOverlayIcon(IntPtr hwnd, IntPtr hIcon, [MarshalAs(UnmanagedType.LPWStr)] string? pszDescription);
        [PreserveSig] int SetThumbnailTooltip(IntPtr hwnd, [MarshalAs(UnmanagedType.LPWStr)] string? pszTip);
        [PreserveSig] int SetThumbnailClip(IntPtr hwnd, IntPtr prcClip);
    }

    [ComImport, Guid("56FDF344-FD6D-11d0-958A-006097C9A090"), ClassInterface(ClassInterfaceType.None)]
    private sealed class TaskbarList { }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern uint RegisterWindowMessage(string lpString);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool DestroyIcon(IntPtr hIcon);

    private static readonly uint TaskbarButtonCreatedMessage = RegisterWindowMessage("TaskbarButtonCreated");

    private (int DisplayCount, bool HasUrgent)? _lastState;
    private Icon? _currentIcon;
    private string? _currentDescription;
    private ITaskbarList3? _taskbarList;

    public bool IsTaskbarButtonCreatedMessage(int msg)
        => TaskbarButtonCreatedMessage != 0 && (uint)msg == TaskbarButtonCreatedMessage;

    public void Update(IntPtr hwnd, int count, int urgentCount, string? description)
    {
        int displayCount = count <= 0 ? 0 : Math.Min(count, 100);
        bool hasUrgent = urgentCount > 0;

        if (_lastState != (displayCount, hasUrgent))
        {
            _currentIcon?.Dispose();
            _currentIcon = null;
            if (displayCount > 0)
            {
                try { _currentIcon = CreateBadgeIcon(displayCount, hasUrgent); }
                catch { _currentIcon = null; }
            }
        }

        _currentDescription = description;
        _lastState = (displayCount, hasUrgent);

        if (hwnd != IntPtr.Zero) Apply(hwnd);
    }

    public void Reapply(IntPtr hwnd) => Apply(hwnd);

    private void Apply(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return;
        try
        {
            if (_taskbarList == null)
            {
                var list = (ITaskbarList3)(object)new TaskbarList();
                list.HrInit();
                _taskbarList = list;
            }
            _taskbarList.SetOverlayIcon(
                hwnd,
                _currentIcon?.Handle ?? IntPtr.Zero,
                _currentIcon != null ? (_currentDescription ?? string.Empty) : string.Empty);
        }
        catch
        {
            // Taskbar overlay is cosmetic; ignore COM failures.
        }
    }

    private static Icon CreateBadgeIcon(int displayCount, bool hasUrgent)
    {
        using var bmp = new Bitmap(32, 32, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.Clear(Color.Transparent);

            var fill = hasUrgent ? Color.FromArgb(0xDC, 0x26, 0x26) : Color.FromArgb(0x4F, 0x46, 0xE5);
            var circle = new RectangleF(1.5f, 1.5f, 29f, 29f);
            using (var brush = new SolidBrush(fill)) g.FillEllipse(brush, circle);
            using (var pen = new Pen(Color.White, 2f)) g.DrawEllipse(pen, circle);

            string text = displayCount >= 100 ? "99+" : displayCount.ToString();
            float size = text.Length switch { 1 => 19f, 2 => 15.5f, _ => 11.5f };
            using var font = new Font("Segoe UI", size, FontStyle.Bold, GraphicsUnit.Pixel);
            using var sf = new StringFormat
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center,
                FormatFlags = StringFormatFlags.NoWrap | StringFormatFlags.NoClip
            };
            g.DrawString(text, font, Brushes.White, new RectangleF(0f, 0.5f, 32f, 32f), sf);
        }

        IntPtr hIcon = bmp.GetHicon();
        try
        {
            using var temp = Icon.FromHandle(hIcon);
            return (Icon)temp.Clone();
        }
        finally
        {
            DestroyIcon(hIcon);
        }
    }

    public void Dispose()
    {
        _currentIcon?.Dispose();
        _currentIcon = null;
        try
        {
            if (_taskbarList != null) Marshal.ReleaseComObject(_taskbarList);
        }
        catch { }
        _taskbarList = null;
    }
}
