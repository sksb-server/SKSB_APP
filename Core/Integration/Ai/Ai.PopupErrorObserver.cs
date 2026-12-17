namespace SKSB_App.Core.Integration.Ai;

using System.Runtime.InteropServices;
using System.Text;

/// <summary>
/// Always-on (Debug and Release) watcher that records error-like native popups (Excel alerts, MessageBoxes) shown
/// inside this process into <see cref="AiErrorContextBuffer"/> so SKSB AI can explain them. Pure Win32
/// (SetWinEventHook + WM_GETTEXT); never touches Excel COM. Start/Stop are idempotent and never throw.
/// </summary>
public static class AiPopupErrorObserver
{
    // =========================================================================
    // 1. LIFECYCLE
    // =========================================================================
    private const uint EVENT_SYSTEM_DIALOGSTART = 0x0010;
    private const uint EVENT_OBJECT_SHOW = 0x8002;
    private const uint WINEVENT_OUTOFCONTEXT = 0x0000;

    private static readonly object _lock = new();
    private static WinEventDelegate? _proc; // pinned: must outlive the hooks
    private static IntPtr _hookDialogStart;
    private static IntPtr _hookObjectShow;
    private static volatile bool _stopped;

    /// <summary>Process-wide claim marker so several SKSB add-ins (separate load contexts) record a popup once.</summary>
    private const string ClaimProp = "SKSB_AiPopupSeen";
    private const long SeenWindowSeconds = 10;

    public static void Start()
    {
        try
        {
            lock (_lock)
            {
                _stopped = false;
                if (_hookDialogStart != IntPtr.Zero || _hookObjectShow != IntPtr.Zero) return;
                _proc ??= OnWinEvent;
                uint pid = (uint)System.Environment.ProcessId;
                _hookDialogStart = SetWinEventHook(EVENT_SYSTEM_DIALOGSTART, EVENT_SYSTEM_DIALOGSTART, IntPtr.Zero, _proc, pid, 0, WINEVENT_OUTOFCONTEXT);
                _hookObjectShow = SetWinEventHook(EVENT_OBJECT_SHOW, EVENT_OBJECT_SHOW, IntPtr.Zero, _proc, pid, 0, WINEVENT_OUTOFCONTEXT);
            }
        }
        catch { }
    }

    public static void Stop()
    {
        try
        {
            lock (_lock)
            {
                _stopped = true;
                if (_hookDialogStart != IntPtr.Zero) { try { UnhookWinEvent(_hookDialogStart); } catch { } _hookDialogStart = IntPtr.Zero; }
                if (_hookObjectShow != IntPtr.Zero) { try { UnhookWinEvent(_hookObjectShow); } catch { } _hookObjectShow = IntPtr.Zero; }
            }
        }
        catch { }
    }

    // =========================================================================
    // 2. WIN-EVENT CALLBACK (UI thread: keep it cheap)
    // =========================================================================
    private static void OnWinEvent(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime)
    {
        try
        {
            if (_stopped || hwnd == IntPtr.Zero || idObject != 0 || idChild != 0) return;
            if ((GetWindowLongPtr(hwnd, GWL_STYLE).ToInt64() & WS_CHILD) != 0) return;

            string cls = GetClass(hwnd);
            if (cls != "#32770" && cls != "NUIDialog" && cls != "bosa_sdm_XL9") return;

            // Epoch-second claim so a popup is recorded once across add-ins, and a reused HWND can re-trigger later.
            long nowSec = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            long prevSec = GetProp(hwnd, ClaimProp).ToInt64();
            if (prevSec != 0 && Math.Abs(nowSec - prevSec) < SeenWindowSeconds) return;
            SetProp(hwnd, ClaimProp, new IntPtr(Math.Max(1, nowSec)));

            // Control.FromHandle must run on this (UI) thread; skip SKSB's own custom forms.
            try
            {
                if (Control.FromHandle(hwnd) is Control ctl &&
                    (ctl.GetType().Namespace ?? string.Empty).StartsWith("SKSB_App.", StringComparison.Ordinal))
                    return;
            }
            catch { }

            Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(150).ConfigureAwait(false);
                    InspectWindow(hwnd);
                }
                catch { }
            });
        }
        catch { }
    }

    // =========================================================================
    // 3. INSPECTION (thread pool)
    // =========================================================================
    private static readonly string[] IgnoredTitles =
    {
        "Open", "Save As", "Confirm Save As", "Print", "Page Setup", "Find and Replace", "Format Cells", "Go To",
        "Paste Special", "Insert", "Delete", "Sort", "Filter", "Create Table", "Name Manager", "Data Validation",
        "Protect Sheet", "Unprotect Sheet", "Excel Options", "Options", "Font", "Color", "Browse", "Select", "Choose",
        "Report a Bug", "About Microsoft Excel"
    };

    private static readonly string[] ErrorKeywords =
    {
        "error", "fail", "cannot", "can't", "invalid", "missing", "conflict", "blocked", "unable", "denied", "timeout",
        "timed out", "exception", "sql", "firebird", "import", "warning", "advisory", "rejected", "not found", "problem",
        "corrupt", "locked", "crashed"
    };

    private static void InspectWindow(IntPtr hwnd)
    {
        try
        {
            if (_stopped || !IsWindow(hwnd) || !IsWindowVisible(hwnd)) return;

            string title = GetText(hwnd).Trim();
            foreach (string ignored in IgnoredTitles)
                if (title.Equals(ignored, StringComparison.OrdinalIgnoreCase) ||
                    title.StartsWith(ignored + " ", StringComparison.OrdinalIgnoreCase)) return;

            var lines = new List<string>();
            EnumChildWindows(hwnd, (child, _) =>
            {
                try
                {
                    if (lines.Count >= 40 || !IsWindowVisible(child)) return true;
                    string childCls = GetClass(child);
                    if (!IsTextClass(childCls)) return true;
                    foreach (string ln in GetText(child).Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None))
                    {
                        string t = ln.Trim();
                        if (t.Length > 0) lines.Add(t);
                    }
                }
                catch { }
                return true;
            }, IntPtr.Zero);

            string body = string.Join("\n", lines);
            if (title.Length == 0 && body.Length == 0) return;
            if (!ErrorKeywords.Any(k => Has(body, k) || Has(title, k))) return;

            AiErrorContextBuffer.Record("Popup", title.Length > 0 ? title : "Popup", body);
        }
        catch { }
    }

    private static bool IsTextClass(string cls) =>
        cls.Equals("Static", StringComparison.OrdinalIgnoreCase) ||
        cls.Equals("Edit", StringComparison.OrdinalIgnoreCase) ||
        cls.StartsWith("RichEdit", StringComparison.OrdinalIgnoreCase) ||
        cls.Equals("SysLink", StringComparison.OrdinalIgnoreCase);

    private static bool Has(string text, string value) =>
        text.Length > 0 && text.Contains(value, StringComparison.OrdinalIgnoreCase);

    // =========================================================================
    // 4. WIN32 HELPERS & P/INVOKE
    // =========================================================================
    private const int GWL_STYLE = -16;
    private const long WS_CHILD = 0x40000000L;
    private const uint WM_GETTEXT = 0x000D;
    private const uint WM_GETTEXTLENGTH = 0x000E;
    private const uint SMTO_ABORTIFHUNG = 0x0002;
    private const uint TextTimeoutMs = 500;
    private const int MaxTextLength = 8192;

    private static string GetClass(IntPtr hwnd)
    {
        try
        {
            var sb = new StringBuilder(256);
            return GetClassName(hwnd, sb, sb.Capacity) > 0 ? sb.ToString() : string.Empty;
        }
        catch { return string.Empty; }
    }

    /// <summary>WM_GETTEXT with a timeout so a hung UI thread can never block the inspector.</summary>
    private static string GetText(IntPtr hwnd)
    {
        try
        {
            if (SendMessageTimeout(hwnd, WM_GETTEXTLENGTH, IntPtr.Zero, IntPtr.Zero, SMTO_ABORTIFHUNG, TextTimeoutMs, out IntPtr lenPtr) == IntPtr.Zero)
                return string.Empty;
            int len = (int)Math.Min(lenPtr.ToInt64(), MaxTextLength);
            if (len <= 0) return string.Empty;
            var sb = new StringBuilder(len + 1);
            if (SendMessageTimeoutText(hwnd, WM_GETTEXT, new IntPtr(sb.Capacity), sb, SMTO_ABORTIFHUNG, TextTimeoutMs, out _) == IntPtr.Zero)
                return string.Empty;
            return sb.ToString();
        }
        catch { return string.Empty; }
    }

    private static IntPtr GetWindowLongPtr(IntPtr hwnd, int index) =>
        IntPtr.Size == 8 ? GetWindowLongPtr64(hwnd, index) : new IntPtr(GetWindowLong32(hwnd, index));

    private delegate void WinEventDelegate(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime);
    private delegate bool EnumChildProc(IntPtr hwnd, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr hmodWinEventProc, WinEventDelegate lpfnWinEventProc, uint idProcess, uint idThread, uint dwFlags);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool UnhookWinEvent(IntPtr hWinEventHook);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool EnumChildWindows(IntPtr hWndParent, EnumChildProc lpEnumFunc, IntPtr lParam);

    [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")]
    private static extern IntPtr GetWindowLongPtr64(IntPtr hWnd, int nIndex);

    [DllImport("user32.dll", EntryPoint = "GetWindowLongW")]
    private static extern int GetWindowLong32(IntPtr hWnd, int nIndex);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam, uint fuFlags, uint uTimeout, out IntPtr lpdwResult);

    [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", CharSet = CharSet.Unicode)]
    private static extern IntPtr SendMessageTimeoutText(IntPtr hWnd, uint msg, IntPtr wParam, StringBuilder lParam, uint fuFlags, uint uTimeout, out IntPtr lpdwResult);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr GetProp(IntPtr hWnd, string lpString);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetProp(IntPtr hWnd, string lpString, IntPtr hData);
}
