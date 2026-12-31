namespace SKSB_App.Core.RuntimeUI.Guide;

using System.Diagnostics;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Text;
using SKSB_App.Core.RuntimeUI.Progress;

/// <summary>
/// Hosts the startup <see cref="WorkflowGuideDialog"/> (with its slim loading strip) on a dedicated STA thread.
/// Never touches Excel COM; only a raw HWND is used for positioning.
/// </summary>
public sealed class StartupGuideSession
{
    [DllImport("user32.dll")]
    private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr dpiContext);
    private static readonly IntPtr DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = new(-4);

    [DllImport("user32.dll")]
    internal static extern bool EnableWindow(IntPtr hWnd, bool bEnable);
    [DllImport("user32.dll")]
    internal static extern bool IsWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    internal static extern bool SetForegroundWindow(IntPtr hWnd);

    private readonly object _gate = new();
    private WorkflowGuideDialog? _dlg;
    private volatile bool _closed;
    private bool _topMostWanted = true;
    private bool _completed;
    private readonly TaskCompletionSource<bool> _closedTcs = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private IntPtr _lockedExcelHwnd;
    private bool _excelLocked;
    private bool _suspended;
    private bool _processExitHooked;
    private readonly System.Threading.Channels.Channel<(IntPtr Hwnd, bool Enable, bool RestoreFocus)> _lockQueue =
        System.Threading.Channels.Channel.CreateUnbounded<(IntPtr, bool, bool)>(
            new System.Threading.Channels.UnboundedChannelOptions { SingleReader = true });

    public StartupGuideSession()
    {
        _ = Task.Run(LockWorkerAsync);
    }

    public Task ClosedTask => _closedTcs.Task;

    // Last-resort safety net: process is exiting, so a synchronous call is acceptable.
    private void OnProcessExit(object? sender, EventArgs e)
    {
        IntPtr hwnd;
        lock (_gate)
        {
            hwnd = _lockedExcelHwnd;
            _lockedExcelHwnd = IntPtr.Zero;
            _excelLocked = false;
        }
        if (hwnd == IntPtr.Zero) return;
        try { if (IsWindow(hwnd)) EnableWindow(hwnd, true); } catch { }
    }

    private void QueueLock(IntPtr hwnd, bool enable, bool restoreFocus)
    {
        if (hwnd == IntPtr.Zero) return;
        _lockQueue.Writer.TryWrite((hwnd, enable, restoreFocus));
    }

    /// <summary>Serialized worker: cross-process EnableWindow never runs on the pipe reader / guide UI thread or under _gate.</summary>
    private async Task LockWorkerAsync()
    {
        try
        {
            await foreach (var (hwnd, enable, restoreFocus) in _lockQueue.Reader.ReadAllAsync().ConfigureAwait(false))
            {
                try
                {
                    if (enable)
                    {
                        if (!IsWindow(hwnd)) continue;
                        EnableWindow(hwnd, true);
                        if (restoreFocus) SetForegroundWindow(hwnd);
                    }
                    else
                    {
                        bool allowed;
                        lock (_gate) allowed = !_closed && !_completed && !_suspended && _lockedExcelHwnd == hwnd;
                        if (allowed && IsWindow(hwnd)) EnableWindow(hwnd, false);
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    /// <summary>Locks Excel input until the guide closes (thread-safe; no Excel COM).</summary>
    public void SetLockTargetHwnd(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return;
        bool newlyLocked = false;
        IntPtr release = IntPtr.Zero;
        try
        {
            lock (_gate)
            {
                if (_closed || _completed || _dlg == null) return;
                if (_lockedExcelHwnd == hwnd && (_excelLocked || _suspended)) return;
                if (_lockedExcelHwnd != IntPtr.Zero && _lockedExcelHwnd != hwnd && _excelLocked)
                    release = _lockedExcelHwnd;
                _lockedExcelHwnd = hwnd;
                if (!_processExitHooked)
                {
                    AppDomain.CurrentDomain.ProcessExit += OnProcessExit;
                    _processExitHooked = true;
                }
                if (!_suspended && IsWindow(hwnd))
                {
                    _excelLocked = true;
                    newlyLocked = true;
                }
            }
            if (release != IntPtr.Zero) QueueLock(release, true, false);
            if (newlyLocked) QueueLock(hwnd, false, false);
        }
        catch { }
        if (newlyLocked) BringToFront();
    }

    private void UnlockExcel(bool restoreFocus)
    {
        IntPtr hwnd;
        lock (_gate)
        {
            hwnd = _lockedExcelHwnd;
            _lockedExcelHwnd = IntPtr.Zero;
            _excelLocked = false;
            if (_processExitHooked)
            {
                try { AppDomain.CurrentDomain.ProcessExit -= OnProcessExit; } catch { }
                _processExitHooked = false;
            }
        }
        QueueLock(hwnd, true, restoreFocus);
    }

    public bool IsOpen
    {
        get
        {
            if (_closed) return false;
            lock (_gate) return _dlg is { IsDisposed: false };
        }
    }

    public static StartupGuideSession? Start(WorkflowGuideSpec spec, string? initialStatus, IntPtr targetHwnd, bool initialTopMost = true)
    {
        var session = new StartupGuideSession();
        session._topMostWanted = initialTopMost;
        using var created = new ManualResetEventSlim(false);
        var thread = new Thread(() =>
        {
            WorkflowGuideDialog? dlg = null;
            try
            {
                try { SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2); } catch { }
                dlg = new WorkflowGuideDialog(spec, showStartupLoader: true, initialStatus: initialStatus)
                {
                    TopMost = initialTopMost,
                    ShowInTaskbar = true
                };
                if (targetHwnd != IntPtr.Zero)
                {
                    try
                    {
                        var wa = Screen.FromHandle(targetHwnd).WorkingArea;
                        dlg.StartPosition = FormStartPosition.Manual;
                        dlg.Location = new Point(
                            Math.Max(wa.Left, wa.Left + (wa.Width - dlg.Width) / 2),
                            Math.Max(wa.Top, wa.Top + (wa.Height - dlg.Height) / 2));
                    }
                    catch { }
                }
                dlg.FormClosed += (_, _) => session.UnlockExcel(restoreFocus: true);
                lock (session._gate) session._dlg = dlg;
                _ = dlg.Handle; // create handle so cross-thread BeginInvoke works
                created.Set();
                Application.Run(dlg);
            }
            catch
            {
                created.Set();
            }
            finally
            {
                session._closed = true;
                lock (session._gate) session._dlg = null;
                try { dlg?.Dispose(); } catch { }
                session.UnlockExcel(restoreFocus: true);
                session._lockQueue.Writer.TryComplete();
                session._closedTcs.TrySetResult(true);
            }
        })
        {
            IsBackground = true,
            Name = "SKSB StartupGuide UI"
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        if (!created.Wait(3000)) return null;
        return session.IsOpen ? session : null;
    }

    private void With(Action<WorkflowGuideDialog> action)
    {
        WorkflowGuideDialog? d;
        lock (_gate) d = _dlg;
        if (d == null || d.IsDisposed) return;
        try { action(d); } catch { }
    }

    private void OnUi(Action<WorkflowGuideDialog> action) => With(d =>
    {
        if (!d.IsHandleCreated) return;
        d.BeginInvoke(new Action(() =>
        {
            if (!d.IsDisposed) { try { action(d); } catch { } }
        }));
    });

    public void UpdateProgress(string step, string? detail = null, double? estimateLocalMs = null, double? estimateServerMs = null)
        => With(d => d.UpdateLoadingProgress(step, detail, estimateLocalMs, estimateServerMs));

    public void SetSuspended(bool suspended)
    {
        IntPtr hwnd;
        lock (_gate)
        {
            if (_completed) return;
            _topMostWanted = !suspended;
            _suspended = suspended;
            hwnd = _lockedExcelHwnd;
            if (hwnd != IntPtr.Zero) _excelLocked = !suspended;
        }
        QueueLock(hwnd, suspended, false);
        With(d => d.SetLoadingSuspended(suspended));
        if (!suspended) BringToFront();
    }

    public void Complete(string? readyText = null)
    {
        lock (_gate)
        {
            _completed = true;
            _topMostWanted = false;
        }
        UnlockExcel(restoreFocus: false);
        With(d => d.MarkLoadingComplete(readyText));
    }

    public void Dismiss() => With(d => d.DismissSilently());

    public void SetTopMost(bool topMost)
    {
        lock (_gate)
        {
            if (_completed) return;
            _topMostWanted = topMost;
        }
        OnUi(d => d.TopMost = topMost);
    }

    public void BringToFront()
    {
        bool topMost;
        lock (_gate) topMost = _topMostWanted && !_completed;
        OnUi(d =>
        {
            if (topMost)
            {
                d.BringToFrontTopMost();
                return;
            }
            if (d.WindowState == FormWindowState.Minimized) d.WindowState = FormWindowState.Normal;
            d.BringToFront();
            d.Activate();
        });
    }
}

/// <summary>Portal-side pipe host + shared constants for the startup guide cross-process channel.</summary>
public static class StartupGuideIpc
{
    public const string PipeEnvVar = "SKSB_STARTUP_GUIDE_PIPE";
    public const string ClosedEventEnvVar = "SKSB_STARTUP_GUIDE_CLOSED_EVENT";

    /// <summary>Runs <paramref name="callback"/> once the startup guide has closed (or immediately if none).</summary>
    public static void RunWhenStartupGuideClosed(StartupGuideSession? inProcessSession, Action callback)
    {
        if (inProcessSession is { IsOpen: true })
        {
            _ = inProcessSession.ClosedTask.ContinueWith(_ => callback(), TaskScheduler.Default);
            return;
        }

        string? name = null;
        try
        {
            name = Environment.GetEnvironmentVariable(ClosedEventEnvVar);
            if (!string.IsNullOrWhiteSpace(name)) Environment.SetEnvironmentVariable(ClosedEventEnvVar, null);
        }
        catch { }

        if (string.IsNullOrWhiteSpace(name)) { callback(); return; }

        _ = Task.Run(() =>
        {
            try
            {
                using var ev = EventWaitHandle.OpenExisting(name!);
                ev.WaitOne(TimeSpan.FromMinutes(10));
            }
            catch { }
            callback();
        });
    }

    /// <summary>
    /// Opens the startup guide immediately in Portal (while Excel is still booting) and relays
    /// progress lines sent by the Excel add-in over a named pipe.
    /// </summary>
    public static StartupGuideSession? StartPortalPipeHost(string managerKey, string pipeName, Process excelProcess, IntPtr ownerHwnd, string? closedEventName = null)
    {
        var spec = WorkflowGuideCatalog.GetByManagerKey(managerKey);
        if (spec == null || string.IsNullOrWhiteSpace(pipeName)) return null;

        var session = StartupGuideSession.Start(spec, "Starting Excel…", ownerHwnd, initialTopMost: false);
        if (session == null) return null;

        if (!string.IsNullOrWhiteSpace(closedEventName))
        {
            try
            {
                var closedEvent = new EventWaitHandle(false, EventResetMode.ManualReset, closedEventName);
                _ = session.ClosedTask.ContinueWith(_ =>
                {
                    try { closedEvent.Set(); } catch { }
                    try { closedEvent.Dispose(); } catch { }
                }, TaskScheduler.Default);
            }
            catch { }
        }

        _ = Task.Run(async () =>
        {
            bool connected = false;
            bool finished = false;
            try
            {
                using var server = new NamedPipeServerStream(pipeName, PipeDirection.In, 1,
                    PipeTransmissionMode.Byte, PipeOptions.Asynchronous,
                    inBufferSize: 16384, outBufferSize: 4096);

                using var cts = new CancellationTokenSource();
                var connectTask = server.WaitForConnectionAsync(cts.Token);
                // Do not lock Excel's main window while waiting: native startup/recovery dialogs
                // could be trapped behind the TopMost guide before the add-in connects.
                var deadline = DateTime.UtcNow.AddSeconds(45);
                while (!connectTask.IsCompleted)
                {
                    if (!session.IsOpen || HasExited(excelProcess)) { cts.Cancel(); break; }
                    if (DateTime.UtcNow >= deadline)
                    {
                        cts.Cancel();
                        if (!HasExited(excelProcess) && session.IsOpen)
                            session.Complete("Excel is taking longer than expected — you can close this guide.");
                        else if (HasExited(excelProcess))
                            session.Dismiss();
                        finished = true;
                        return;
                    }
                    await Task.WhenAny(connectTask, Task.Delay(100)).ConfigureAwait(false);
                }
                if (!connectTask.IsCompletedSuccessfully)
                {
                    if (HasExited(excelProcess)) session.Dismiss();
                    return;
                }
                connected = true;
                session.SetTopMost(true);

                // Add-in is now inside LoadingOverlay.BeginScope and will send SUSPEND/RESUME/DONE/DISMISS.
                try
                {
                    excelProcess.Refresh();
                    var mainHwnd = excelProcess.MainWindowHandle;
                    if (mainHwnd != IntPtr.Zero) session.SetLockTargetHwnd(mainHwnd);
                    else session.BringToFront();
                }
                catch { }

                using var reader = new StreamReader(server, new UTF8Encoding(false));
                while (true)
                {
                    var readTask = reader.ReadLineAsync();
                    while (!readTask.IsCompleted)
                    {
                        await Task.WhenAny(readTask, Task.Delay(500)).ConfigureAwait(false);
                        if (!session.IsOpen) return;
                        if (!readTask.IsCompleted && HasExited(excelProcess))
                        {
                            session.Dismiss();
                            finished = true;
                            return;
                        }
                    }
                    string? line = await readTask.ConfigureAwait(false);
                    if (line == null) break; // pipe closed
                    if (Dispatch(session, line, out bool terminal) && terminal)
                    {
                        finished = true;
                        return;
                    }
                }
            }
            catch
            {
            }
            finally
            {
                try
                {
                    if (!finished && session.IsOpen)
                    {
                        if (HasExited(excelProcess)) session.Dismiss();
                        else session.Complete();
                    }
                }
                catch { }
            }
        });

        return session;
    }

    private static bool HasExited(Process p)
    {
        try { return p.HasExited; } catch { return true; }
    }

    private static bool Dispatch(StartupGuideSession session, string line, out bool terminal)
    {
        terminal = false;
        if (string.IsNullOrEmpty(line)) return false;
        var parts = line.Split('\t');
        switch (parts[0])
        {
            case "STEP":
                session.UpdateProgress(
                    parts.Length > 1 ? parts[1] : string.Empty,
                    parts.Length > 2 && parts[2].Length > 0 ? parts[2] : null,
                    ParseMs(parts, 3), ParseMs(parts, 4));
                return true;
            case "HWND":
                if (parts.Length > 1 && long.TryParse(parts[1], out long h) && h != 0)
                    session.SetLockTargetHwnd(new IntPtr(h));
                return true;
            case "SUSPEND": session.SetSuspended(true); return true;
            case "RESUME": session.SetSuspended(false); return true;
            case "DISMISS": session.Dismiss(); terminal = true; return true;
            case "DONE":
                session.Complete(parts.Length > 1 && parts[1].Length > 0 ? parts[1] : null);
                terminal = true;
                return true;
        }
        return false;
    }

    private static double? ParseMs(string[] parts, int i)
        => parts.Length > i && double.TryParse(parts[i], System.Globalization.NumberStyles.Float,
            System.Globalization.CultureInfo.InvariantCulture, out double v) && v > 0 ? v : null;
}

/// <summary>Excel-side one-shot pipe client; every send is exception-safe.</summary>
internal sealed class StartupGuidePipeClient : IDisposable
{
    private System.Threading.Channels.Channel<string>? _queue;
    private volatile bool _connected;
    private int _disposed;
    private readonly object _gate = new();

    public bool IsConnected => _connected && Volatile.Read(ref _disposed) == 0;

    public bool TryConnectFromEnvironment()
    {
        try
        {
            string? name = Environment.GetEnvironmentVariable(StartupGuideIpc.PipeEnvVar);
            if (string.IsNullOrWhiteSpace(name)) return false;
            Environment.SetEnvironmentVariable(StartupGuideIpc.PipeEnvVar, null); // one-shot

            var pipe = new NamedPipeClientStream(".", name, PipeDirection.Out);
            try { pipe.Connect(1500); }
            catch { pipe.Dispose(); return false; }
            var queue = System.Threading.Channels.Channel.CreateUnbounded<string>(
                new System.Threading.Channels.UnboundedChannelOptions { SingleReader = true });
            lock (_gate)
            {
                if (Volatile.Read(ref _disposed) != 0) { pipe.Dispose(); return false; }
                _queue = queue;
                _connected = true;
            }
            _ = Task.Run(() => DrainAsync(pipe, queue));
            return true;
        }
        catch
        {
            return false;
        }
    }

    private async Task DrainAsync(NamedPipeClientStream pipe, System.Threading.Channels.Channel<string> queue)
    {
        StreamWriter? writer = null;
        try
        {
            writer = new StreamWriter(pipe, new UTF8Encoding(false)) { AutoFlush = true, NewLine = "\n" };
            await foreach (var line in queue.Reader.ReadAllAsync().ConfigureAwait(false))
                writer.WriteLine(line);
        }
        catch
        {
        }
        finally
        {
            _connected = false;
            queue.Writer.TryComplete();
            try { writer?.Dispose(); } catch { }
            try { pipe.Dispose(); } catch { }
        }
    }

    private static string Clean(string? s)
        => string.IsNullOrEmpty(s) ? string.Empty : s.Replace("\r", " ").Replace("\n", " ").Replace("\t", " ");

    private void Send(string line)
    {
        try
        {
            if (!_connected) return;
            _queue?.Writer.TryWrite(line);
        }
        catch { }
    }

    public void SendStep(string step, string? detail, LoadingEstimate estimate)
    {
        var inv = System.Globalization.CultureInfo.InvariantCulture;
        string local = estimate.LocalMs is > 0 ? estimate.LocalMs.Value.ToString("0", inv) : string.Empty;
        string server = estimate.ServerAvgMs is > 0 ? estimate.ServerAvgMs.Value.ToString("0", inv) : string.Empty;
        Send($"STEP\t{Clean(step)}\t{Clean(detail)}\t{local}\t{server}");
    }

    public void SendHwnd(IntPtr hwnd) { if (hwnd != IntPtr.Zero) Send($"HWND\t{hwnd.ToInt64()}"); }
    public void SendSuspend() => Send("SUSPEND");
    public void SendResume() => Send("RESUME");
    public void SendDismiss() => Send("DISMISS");
    public void SendDone(string? readyText) => Send($"DONE\t{Clean(readyText)}");

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
        try { lock (_gate) _queue?.Writer.TryComplete(); } catch { }
    }
}
