namespace SKSB_App.Core.RuntimeUI.BugReport;

#if !DEBUG
using Accessibility;
using System.Collections.Concurrent;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Text;
#endif

/// <summary>
/// Release-only watcher for native Excel / VBA / Excel-DNA / WinForms error popups shown inside this Excel process.
/// Pure Win32 (SetWinEventHook + WM_GETTEXT + PrintWindow); never touches Excel COM. No-ops in Debug builds.
/// </summary>
internal static class ExcelPopupWatcher
{
#if DEBUG
    public static void Start() { }
    public static void Stop() { }

    private sealed class NoopScope : IDisposable { public void Dispose() { } }
    private static readonly IDisposable _noop = new NoopScope();
    internal static IDisposable Suppress() => _noop;
#else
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

    private static readonly ConcurrentDictionary<nint, DateTime> _seen = new();
    private static readonly TimeSpan SeenWindow = TimeSpan.FromSeconds(10);
    private static DateTime _lastPrune = DateTime.UtcNow;

    /// <summary>Process-wide claim marker so several SKSB add-ins (separate load contexts) report a popup once.</summary>
    private const string ClaimProp = "SKSB_AutoBugReporter_PopupSeen";

    /// <summary>Process-wide suppression counter (env var, PID-scoped) shared by all add-in load contexts.</summary>
    private static readonly string SuppressEnvVar = $"SKSB_POPUP_WATCHER_SUPPRESS_{Environment.ProcessId}";

    private sealed class SuppressScope : IDisposable
    {
        private int _disposed;
        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
            try
            {
                lock (_lock)
                {
                    int.TryParse(Environment.GetEnvironmentVariable(SuppressEnvVar), out int n);
                    n--;
                    Environment.SetEnvironmentVariable(SuppressEnvVar, n > 0 ? n.ToString() : null);
                }
            }
            catch { }
        }
    }

    internal static IDisposable Suppress()
    {
        try
        {
            lock (_lock)
            {
                int.TryParse(Environment.GetEnvironmentVariable(SuppressEnvVar), out int n);
                Environment.SetEnvironmentVariable(SuppressEnvVar, (Math.Max(0, n) + 1).ToString());
            }
        }
        catch { }
        return new SuppressScope();
    }

    private static bool IsSuppressed()
    {
        try { return int.TryParse(Environment.GetEnvironmentVariable(SuppressEnvVar), out int n) && n > 0; }
        catch { return false; }
    }

    public static void Start()
    {
        try
        {
            lock (_lock)
            {
                if (_hookDialogStart != IntPtr.Zero || _hookObjectShow != IntPtr.Zero) return;
                _proc ??= OnWinEvent;
                uint pid = (uint)Environment.ProcessId;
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
                if (_hookDialogStart != IntPtr.Zero) { try { UnhookWinEvent(_hookDialogStart); } catch { } _hookDialogStart = IntPtr.Zero; }
                if (_hookObjectShow != IntPtr.Zero) { try { UnhookWinEvent(_hookObjectShow); } catch { } _hookObjectShow = IntPtr.Zero; }
            }
            _seen.Clear();
        }
        catch { }
    }

    // =========================================================================
    // 2. WIN-EVENT CALLBACK (Excel UI thread: keep it cheap)
    // =========================================================================
    private static void OnWinEvent(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime)
    {
        try
        {
            if (hwnd == IntPtr.Zero || idObject != 0 || idChild != 0 || AutoBugReporter.IsShuttingDown) return;
            if (IsSuppressed()) return;
            if ((GetWindowLongPtr(hwnd, GWL_STYLE).ToInt64() & WS_CHILD) != 0) return;

            string cls = GetClass(hwnd);
            if (!IsCandidateClass(cls)) return;

            DateTime now = DateTime.UtcNow;
            if (now - _lastPrune > TimeSpan.FromSeconds(30))
            {
                _lastPrune = now;
                foreach (var kv in _seen)
                    if (now - kv.Value > SeenWindow) _seen.TryRemove(kv.Key, out _);
            }
            if (_seen.TryGetValue(hwnd, out DateTime last) && now - last < SeenWindow) return;
            _seen[hwnd] = now;

            // All WinEvent callbacks for this process run on this thread, so the claim is race-free across add-ins.
            // The claim stores an epoch-second timestamp so a reused HWND can re-trigger after SeenWindow.
            long nowSec = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            long prevSec = GetProp(hwnd, ClaimProp).ToInt64();
            if (prevSec != 0 && Math.Abs(nowSec - prevSec) < (long)SeenWindow.TotalSeconds) return;
            SetProp(hwnd, ClaimProp, new IntPtr(Math.Max(1, nowSec)));

            // Control.FromHandle must run on this (Excel UI) thread, not the thread pool.
            string? managedCategory = null;
            try
            {
                if (Control.FromHandle(hwnd) is Control ctl)
                {
                    Type t = ctl.GetType();
                    if ((t.Namespace ?? string.Empty).StartsWith("SKSB_App.", StringComparison.Ordinal)) return;
                    if (t.Name == "ThreadExceptionDialog") managedCategory = "WinForms-Popup";
                    else if ((t.FullName ?? string.Empty).Contains("ExcelDna.Logging.LogDisplayForm", StringComparison.Ordinal)) managedCategory = "Excel-DNA-Display";
                }
            }
            catch { }

            Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(150).ConfigureAwait(false);
                    InspectWindow(hwnd, managedCategory);
                }
                catch { }
            });
        }
        catch { }
    }

    private static bool IsCandidateClass(string cls) =>
        cls == "#32770" || cls == "NUIDialog" || cls == "bosa_sdm_XL9" ||
        cls.StartsWith("WindowsForms10.Window", StringComparison.Ordinal);

    private static bool IsNativeExcelClass(string cls) =>
        cls == "#32770" || cls == "NUIDialog" || cls == "bosa_sdm_XL9";

    // =========================================================================
    // 3. INSPECTION & CLASSIFICATION (thread pool)
    // =========================================================================
    private static readonly string[] IgnoredTitles =
    {
        "Open", "Save As", "Confirm Save As", "Print", "Page Setup", "Find and Replace", "Format Cells", "Go To",
        "Paste Special", "Insert", "Delete", "Sort", "Filter", "Create Table", "Name Manager", "Data Validation",
        "Protect Sheet", "Unprotect Sheet", "Excel Options", "Options", "Publish", "Export", "About Microsoft Excel",
        "Font", "Color", "Browse", "Select", "Choose", "Report a Bug", "How to Use ", "Invalid date",
        "Formula Cell", "Locked Calculated Column", "Read-Only Column", "Add-ins", "COM Add-ins"
    };

    private static readonly string[] IgnoredBodyPhrases =
    {
        "want to save your changes", "do you want to save", "already exists. do you want to replace",
        "doesn't match the data validation restrictions", "data validation restrictions defined for this cell",
        "couldn't find what you were looking for", "we couldn't find any data to replace", "no cells were found",
        "replace the contents of the destination cells",
        "validation issues panel at the bottom of excel", "saving to the server is blocked until all errors are resolved",
        "saving is blocked until all errors are resolved", "critical validation errors were found",
        "concurrent edit conflict(s) were detected", "you have a local draft with unfixed errors",
        "row deletion is disabled for", "categorized as an additive / transaction log table",
        "individual rows cannot be deleted", "preserves historical records",
        "enter a valid date", "or pick one from the dropdown arrow",
        "generated through formula", "cannot be edited manually"
    };

    private static readonly string[] IgnoredTitlePhrases =
    {
        "— Save Blocked", "— Validation Warnings", "— Concurrent Edit Conflict", "- Data Integrity Check", "Upload Rejected", "— Discard Local Draft",
        "Deletion Blocked", "Save Blocked", "Edit Blocked", "Action Blocked", "Access Denied", "Permission Denied", "Read-Only"
    };

    private static readonly string[] ErrorKeywords =
    {
        "cannot run the macro", "macro may not be available", "problem with some content", "problem with this formula",
        "out of memory", "available resources", "not enough memory", "ole action", "corrupt", "repair", "stopped working",
        "unexpected", "exception", "0x80", "cannot complete", "can't complete", "automation", "server threw",
        "reference isn't valid", "circular reference", "not responding", "failed", "error", "unable to", "could not",
        "couldn't", "disabled", "add-in", ".xll", "unreadable content"
    };

    private static readonly HashSet<string> AlertButtons = new(StringComparer.OrdinalIgnoreCase) { "OK", "Help", "Cancel" };

    private static void InspectWindow(IntPtr hwnd, string? managedCategory)
    {
        try
        {
            if (AutoBugReporter.IsShuttingDown) return;
            if (!IsWindow(hwnd) || !IsWindowVisible(hwnd)) return;
            if (!GetWindowRect(hwnd, out RECT rect)) return;
            int width = rect.Right - rect.Left, height = rect.Bottom - rect.Top;
            if (width < 120 || height < 60) return;

            string cls = GetClass(hwnd);
            string title = GetText(hwnd).Trim();
            var bodyLines = new List<string>();
            var buttons = new List<string>();
            bool hasIcon = false;

            EnumChildWindows(hwnd, (child, _) =>
            {
                try
                {
                    if (!IsWindowVisible(child)) return true;
                    string childCls = GetClass(child);
                    long style = GetWindowLongPtr(child, GWL_STYLE).ToInt64();

                    if (childCls.Equals("Static", StringComparison.OrdinalIgnoreCase) && (style & 0x1F) == SS_ICON)
                    {
                        hasIcon = true;
                        return true;
                    }

                    if (childCls.Equals("Button", StringComparison.OrdinalIgnoreCase))
                    {
                        string cap = GetText(child).Replace("&", string.Empty).Trim();
                        if (cap.Length > 0) buttons.Add(cap);
                        return true;
                    }

                    if (IsTextClass(childCls))
                    {
                        string text = GetText(child);
                        foreach (string ln in text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None))
                        {
                            string t = ln.Trim();
                            if (t.Length > 0) bodyLines.Add(t);
                        }
                    }
                }
                catch { }
                return true;
            }, IntPtr.Zero);

            if (bodyLines.Count == 0 && cls == "NUIDialog")
                bodyLines.AddRange(ExtractAccessibleText(hwnd, title));

            string body =string.Join(Environment.NewLine, bodyLines);
            string? category = Classify(cls, title, body, buttons, hasIcon, managedCategory);
            if (category == null) return;

            byte[]? png = CaptureScreenshot(hwnd, rect);

            string summary = bodyLines.FirstOrDefault() ?? string.Empty;
            if (summary.Length == 0) summary = title.Length > 0 ? title : $"{cls} popup";

            var details = new StringBuilder();
            details.AppendLine($"Window Title: {title}");
            details.AppendLine($"Class: {cls}");
            details.AppendLine($"Buttons: {(buttons.Count > 0 ? string.Join(", ", buttons) : "(none)")}");
            details.AppendLine($"Has Icon: {hasIcon}");
            details.AppendLine($"Size: {width}x{height}");
            details.AppendLine();
            details.AppendLine("Body Text:");
            details.AppendLine(body.Length > 0 ? body : "(no Win32-readable text; see screenshot)");

            AutoBugReporter.ReportNativePopup(category, summary, details.ToString(), png);
        }
        catch { }
    }

    // MSAA fallback for Office DirectUI (NUIDialog) windows that expose no Win32 child text. Bounded and never throws.
    private const int OBJID_CLIENT = -4;
    private const int AccMaxDepth = 8, AccMaxNodes = 64;
    private static readonly Guid IID_IAccessible = new("618736E0-3C3D-11CF-810C-00AA00389B71");
    private static readonly HashSet<string> AccSkipLabels = new(StringComparer.OrdinalIgnoreCase)
    {
        "OK", "OK to All", "Cancel", "Close", "Help"
    };

    private static List<string> ExtractAccessibleText(IntPtr hwnd, string title)
    {
        var result = new List<string>();
        try
        {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            Guid iid = IID_IAccessible;
            if (AccessibleObjectFromWindow(hwnd, unchecked((uint)OBJID_CLIENT), ref iid, out IAccessible? root) != 0 || root == null)
                return result;
            int nodes = 0;
            WalkAccessible(root, 0, ref nodes, title, seen, result);
        }
        catch { }
        return result;
    }

    private static void AddAccText(string? s, string title, HashSet<string> seen, List<string> result)
    {
        string t = (s ?? string.Empty).Trim();
        if (t.Length == 0 || t.Equals(title, StringComparison.Ordinal) || AccSkipLabels.Contains(t)) return;
        if (seen.Add(t)) result.Add(t);
    }

    private static void WalkAccessible(IAccessible acc, int depth, ref int nodes, string title, HashSet<string> seen, List<string> result)
    {
        if (depth > AccMaxDepth || nodes >= AccMaxNodes) return;
        nodes++;
        try
        {
            object self = 0; // CHILDID_SELF
            try { AddAccText(acc.get_accName(self), title, seen, result); } catch { }
            try { AddAccText(acc.get_accValue(self), title, seen, result); } catch { }

            int count;
            try { count = acc.accChildCount; } catch { return; }
            if (count <= 0) return;
            count = Math.Min(count, AccMaxNodes - nodes);
            if (count <= 0) return;

            var kids = new object[count];
            if (AccessibleChildren(acc, 0, count, kids, out int got) != 0) return;
            for (int i = 0; i < got && nodes < AccMaxNodes; i++)
            {
                object? k = kids[i];
                if (k is IAccessible child)
                {
                    WalkAccessible(child, depth + 1, ref nodes, title, seen, result);
                }
                else if (k is int id)
                {
                    nodes++;
                    try { AddAccText(acc.get_accName(id), title, seen, result); } catch { }
                    try { AddAccText(acc.get_accValue(id), title, seen, result); } catch { }
                }
            }
        }
        catch { }
    }

    private static bool IsTextClass(string cls) =>
        cls.Equals("Static", StringComparison.OrdinalIgnoreCase) ||
        cls.Equals("Edit", StringComparison.OrdinalIgnoreCase) ||
        cls.StartsWith("RichEdit", StringComparison.OrdinalIgnoreCase) ||
        cls.StartsWith("RICHEDIT", StringComparison.OrdinalIgnoreCase) ||
        cls.Equals("SysLink", StringComparison.OrdinalIgnoreCase) ||
        cls.StartsWith("WindowsForms10.STATIC", StringComparison.OrdinalIgnoreCase) ||
        cls.StartsWith("WindowsForms10.EDIT", StringComparison.OrdinalIgnoreCase) ||
        cls.StartsWith("WindowsForms10.RichEdit", StringComparison.OrdinalIgnoreCase);

    private static string? Classify(string cls, string title, string body, List<string> buttons, bool hasIcon, string? managedCategory)
    {
        // a) Managed WinForms windows resolved on the UI thread (own dialogs were already ignored).
        if (managedCategory != null) return managedCategory;

        // a2) Non-critical ribbon icon errors (bad imageMso / unknown built-in control ID) are noise.
        if (Has(title, "Custom UI Runtime Error") && (Has(body, "Unknown Office control ID") || Has(body, "imageMso"))) return null;

        // a3) Excel's trust prompt for a third-party XLL (not under an SKSB_ folder) is a user security choice, not our error.
        if (Has(title, "Security Notice") && Has(body, ".xll") && !Has(body, "SKSB_")) return null;

        // b) Explicit error popups by title/body.
        if (Has(title, "Diagnostic Display") || Has(title, "Excel-DNA")) return "Excel-DNA-Display";
        if (Has(title, "Unhandled exception") || Has(body, "Unhandled exception has occurred")) return "WinForms-Popup";
        if (Has(title, "Microsoft Visual Basic") || Has(body, "Run-time error")) return "Excel-VBA-Error";

        // c) Ordinary Excel/Windows dialogs and user prompts.
        // File-save pickers with custom captions (e.g. "Save Error List As") are not errors.
        if (!hasIcon && title.StartsWith("Save ", StringComparison.OrdinalIgnoreCase) && title.EndsWith(" As", StringComparison.OrdinalIgnoreCase) &&
            buttons.Contains("Save", StringComparer.OrdinalIgnoreCase)) return null;
        foreach (string ignored in IgnoredTitles)
            if (title.StartsWith(ignored, StringComparison.OrdinalIgnoreCase)) return null;
        foreach (string phrase in IgnoredTitlePhrases)
            if (Has(title, phrase)) return null;
        foreach (string phrase in IgnoredBodyPhrases)
            if (Has(body, phrase)) return null;

        // d) Native Excel dialogs: keyword match or icon-bearing "Microsoft Excel" alert.
        if (!IsNativeExcelClass(cls)) return null;

        foreach (string kw in ErrorKeywords)
            if (Has(body, kw) || Has(title, kw)) return "Excel-Popup";

        bool excelTitle = title.Equals("Microsoft Excel", StringComparison.OrdinalIgnoreCase) ||
                          title.Equals("Excel", StringComparison.OrdinalIgnoreCase);
        bool alertButtons = buttons.Count > 0 &&
                            buttons.Any(b => b.Equals("OK", StringComparison.OrdinalIgnoreCase)) &&
                            buttons.All(AlertButtons.Contains);
        if (excelTitle && hasIcon && alertButtons && body.Length > 0) return "Excel-Popup";

        return null;
    }

    private static bool Has(string text, string value) =>
        text.Length > 0 && text.Contains(value, StringComparison.OrdinalIgnoreCase);

    // =========================================================================
    // 4. SCREENSHOT (PrintWindow -> CopyFromScreen fallback; never throws)
    // =========================================================================
    private const uint PW_RENDERFULLCONTENT = 0x2;
    private const int MaxWidth = 3840, MaxHeight = 2160;
    private const int MaxPngBytes = 5 * 1024 * 1024;

    private static byte[]? CaptureScreenshot(IntPtr hwnd, RECT rect)
    {
        try
        {
            int w = rect.Right - rect.Left, h = rect.Bottom - rect.Top;
            if (w <= 0 || h <= 0 || w > MaxWidth || h > MaxHeight) return null;

            using var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            bool ok = false;
            try
            {
                using var g = Graphics.FromImage(bmp);
                IntPtr hdc = g.GetHdc();
                try { ok = PrintWindow(hwnd, hdc, PW_RENDERFULLCONTENT); }
                finally { g.ReleaseHdc(hdc); }
            }
            catch { ok = false; }

            if (!ok || IsBlank(bmp))
            {
                Rectangle src = Rectangle.Intersect(new Rectangle(rect.Left, rect.Top, w, h), new Rectangle(GetSystemMetrics(SM_XVIRTUALSCREEN), GetSystemMetrics(SM_YVIRTUALSCREEN), GetSystemMetrics(SM_CXVIRTUALSCREEN), GetSystemMetrics(SM_CYVIRTUALSCREEN)));
                if (src.Width <= 0 || src.Height <= 0) return null;
                using var screen = new Bitmap(src.Width, src.Height, PixelFormat.Format32bppArgb);
                using (var g = Graphics.FromImage(screen))
                    g.CopyFromScreen(src.Left, src.Top, 0, 0, src.Size, CopyPixelOperation.SourceCopy);
                if (IsBlank(screen)) return null;
                return Encode(screen);
            }

            return Encode(bmp);
        }
        catch { return null; }
    }

    private static byte[]? Encode(Bitmap bmp)
    {
        try
        {
            using var ms = new MemoryStream();
            bmp.Save(ms, ImageFormat.Png);
            return ms.Length is > 0 and <= MaxPngBytes ? ms.ToArray() : null;
        }
        catch { return null; }
    }

    /// <summary>True when a sampled grid is uniform (all black / transparent / single colour).</summary>
    private static bool IsBlank(Bitmap bmp)
    {
        try
        {
            const int steps = 16;
            int first = bmp.GetPixel(0, 0).ToArgb();
            for (int yi = 0; yi < steps; yi++)
            {
                int y = Math.Min(bmp.Height - 1, yi * bmp.Height / steps + bmp.Height / (2 * steps));
                for (int xi = 0; xi < steps; xi++)
                {
                    int x = Math.Min(bmp.Width - 1, xi * bmp.Width / steps + bmp.Width / (2 * steps));
                    if (bmp.GetPixel(x, y).ToArgb() != first) return false;
                }
            }
            return true;
        }
        catch { return true; }
    }

    // =========================================================================
    // 5. WIN32 HELPERS & P/INVOKE
    // =========================================================================
    private const int GWL_STYLE = -16;
    private const long WS_CHILD = 0x40000000L;
    private const long SS_ICON = 0x00000003L;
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

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT { public int Left, Top, Right, Bottom; }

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
    private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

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

    private const int SM_XVIRTUALSCREEN = 76, SM_YVIRTUALSCREEN = 77, SM_CXVIRTUALSCREEN = 78, SM_CYVIRTUALSCREEN = 79;

    [DllImport("user32.dll")]
    private static extern int GetSystemMetrics(int nIndex);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PrintWindow(IntPtr hwnd, IntPtr hdcBlt, uint nFlags);

    [DllImport("oleacc.dll")]
    private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint dwId, ref Guid riid,
        [MarshalAs(UnmanagedType.Interface)] out IAccessible? ppvObject);

    [DllImport("oleacc.dll")]
    private static extern int AccessibleChildren(IAccessible paccContainer, int iChildStart, int cChildren,
        [Out, MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.Struct)] object[] rgvarChildren, out int pcObtained);
#endif
}
