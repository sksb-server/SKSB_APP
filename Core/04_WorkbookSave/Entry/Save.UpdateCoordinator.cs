namespace SKSB_App.Core.WorkbookSave.Entry;

using System.Diagnostics;
using System.Runtime.InteropServices;
using SKSB_App.Core.Diagnostics;

public enum UpdateSaveOutcome { Ok, Blocked }

public enum SaveCloseReason { Update, AutoLogout }

public sealed record UpdateSaveBatchResult(bool AllSucceeded, int SavedCount, string? FailureMessage);

/// <summary>
/// Cross-process handshake between the updater (<c>Launcher</c>) and every open SKSB manager Excel process:
/// the updater signals a per-PID request event, the manager saves + closes its workbook on the Excel macro thread,
/// then writes <c>OK</c> / <c>BLOCKED|message</c> to a per-PID status file and sets the per-PID ack event.
/// </summary>
public static class UpdateSaveCoordinator
{
    private const int SW_RESTORE = 9;
    private static readonly TimeSpan AckTimeout = TimeSpan.FromSeconds(120);
    private static readonly TimeSpan FocusAfter = TimeSpan.FromSeconds(4);
    private static readonly TimeSpan ExitTimeout = TimeSpan.FromSeconds(10);
    private const string BlockedPrefix = "BLOCKED|";

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsIconic(IntPtr hWnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetForegroundWindow(IntPtr hWnd);

    // =========================================================================
    // 1. NAMING
    // =========================================================================
    private static string RequestEventName(int pid) => $"Local\\SKSB_UpdateSave_Req_{pid}";
    private static string AckEventName(int pid) => $"Local\\SKSB_UpdateSave_Ack_{pid}";
    private static string StatusFilePath(int pid) => Path.Combine(Path.GetTempPath(), $"SKSB_UpdateSave_{pid}.status");
    private static string ReasonFilePath(int pid) => Path.Combine(Path.GetTempPath(), $"SKSB_UpdateSave_{pid}.reason");

    private static void TryDeleteFile(string path)
    {
        try { if (File.Exists(path)) File.Delete(path); } catch { }
    }

    // =========================================================================
    // 2. MANAGER SIDE (inside Excel)
    // =========================================================================
    /// <summary>
    /// Listens for update-save requests addressed to this Excel process. <paramref name="onSaveRequested"/> runs on a
    /// thread-pool thread and must marshal to the Excel macro thread itself; it receives the ack callback.
    /// Returns null (never throws) when the events cannot be created.
    /// </summary>
    public static IDisposable? RegisterManager(Action<SaveCloseReason, Action<UpdateSaveOutcome, string?>> onSaveRequested)
    {
        EventWaitHandle? reqEvent = null;
        EventWaitHandle? ackEvent = null;
        try
        {
            int pid = Environment.ProcessId;
            string statusPath = StatusFilePath(pid);
            reqEvent = new EventWaitHandle(false, EventResetMode.AutoReset, RequestEventName(pid));
            ackEvent = new EventWaitHandle(false, EventResetMode.ManualReset, AckEventName(pid));
            var ack = ackEvent;

            void Ack(UpdateSaveOutcome outcome, string? message)
            {
                try
                {
                    string content = outcome == UpdateSaveOutcome.Ok ? "OK" : BlockedPrefix + (message ?? string.Empty);
                    File.WriteAllText(statusPath, content);
                }
                catch (Exception ex) { AppLogger.Warn($"[UpdateSave] Could not write status file: {ex.Message}"); }
                try { ack.Set(); } catch { }
            }

            var waitHandle = ThreadPool.RegisterWaitForSingleObject(
                reqEvent,
                (_, _) =>
                {
                    try
                    {
                        TryDeleteFile(statusPath);
                        try { ack.Reset(); } catch { }
                        AppLogger.Info("[UpdateSave] Updater requested save-and-close.");
                        var reason = SaveCloseReason.Update;
                        string reasonPath = ReasonFilePath(pid);
                        try
                        {
                            if (File.Exists(reasonPath)
                                && string.Equals(File.ReadAllText(reasonPath).Trim(), "autologout", StringComparison.OrdinalIgnoreCase))
                                reason = SaveCloseReason.AutoLogout;
                        }
                        catch { }
                        TryDeleteFile(reasonPath);
                        onSaveRequested(reason, Ack);
                    }
                    catch (Exception ex)
                    {
                        AppLogger.Warn($"[UpdateSave] Save request handler failed: {ex.Message}");
                        Ack(UpdateSaveOutcome.Blocked, ex.Message);
                    }
                },
                null,
                Timeout.Infinite,
                executeOnlyOnce: false);

            return new Registration(waitHandle, reqEvent, ackEvent, statusPath);
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[UpdateSave] Could not register update-save listener: {ex.Message}");
            try { reqEvent?.Dispose(); } catch { }
            try { ackEvent?.Dispose(); } catch { }
            return null;
        }
    }

    private sealed class Registration : IDisposable
    {
        private RegisteredWaitHandle? _wait;
        private EventWaitHandle? _req;
        private EventWaitHandle? _ack;
        private readonly string _statusPath;

        public Registration(RegisteredWaitHandle wait, EventWaitHandle req, EventWaitHandle ack, string statusPath)
        {
            _wait = wait;
            _req = req;
            _ack = ack;
            _statusPath = statusPath;
        }

        public void Dispose()
        {
            try { _wait?.Unregister(null); } catch { }
            _wait = null;
            try { _req?.Dispose(); } catch { }
            _req = null;
            try { _ack?.Dispose(); } catch { }
            _ack = null;
            TryDeleteFile(_statusPath);
            TryDeleteFile(ReasonFilePath(Environment.ProcessId));
        }
    }

    /// <summary>Restores (if minimized) and brings a window to the foreground. Best-effort.</summary>
    public static void FocusWindow(IntPtr hWnd)
    {
        if (hWnd == IntPtr.Zero) return;
        try { if (IsIconic(hWnd)) ShowWindow(hWnd, SW_RESTORE); } catch { }
        try { SetForegroundWindow(hWnd); } catch { }
    }

    // =========================================================================
    // 3. UPDATER SIDE (Launcher)
    // =========================================================================
    /// <summary>
    /// Asks every Excel process hosting an SKSB manager to save and close, one at a time. Stops at the first
    /// manager that blocks, times out, or fails to exit.
    /// </summary>
    public static async Task<UpdateSaveBatchResult> SaveAndCloseAllManagersAsync(
        Action<string>? onStatus = null,
        Action<string>? onLog = null,
        CancellationToken ct = default,
        SaveCloseReason reason = SaveCloseReason.Update)
    {
        var targets = new List<(Process Proc, EventWaitHandle Req)>();
        int savedCount = 0;
        bool bestEffort = reason == SaveCloseReason.AutoLogout;
        TimeSpan ackTimeout = bestEffort ? TimeSpan.FromSeconds(30) : AckTimeout;
        string? firstFailure = null;
        try
        {
            foreach (var proc in Process.GetProcessesByName("excel"))
            {
                bool matched = false;
                try
                {
                    if (EventWaitHandle.TryOpenExisting(RequestEventName(proc.Id), out var req))
                    {
                        targets.Add((proc, req));
                        matched = true;
                    }
                }
                catch { }
                if (!matched) proc.Dispose();
            }

            if (targets.Count == 0) return new UpdateSaveBatchResult(true, 0, null);

            onLog?.Invoke($"Found {targets.Count} open SKSB manager(s) — saving and closing before update...");

            for (int i = 0; i < targets.Count; i++)
            {
                ct.ThrowIfCancellationRequested();
                var (proc, req) = targets[i];
                int pid = proc.Id;

                if (HasExited(proc))
                {
                    savedCount++;
                    continue;
                }

                EventWaitHandle? ack = null;
                try
                {
                    EventWaitHandle.TryOpenExisting(AckEventName(pid), out ack);
                    string statusPath = StatusFilePath(pid);
                    TryDeleteFile(statusPath);
                    try { ack?.Reset(); } catch { }

                    string reasonPath = ReasonFilePath(pid);
                    if (bestEffort)
                    {
                        try { File.WriteAllText(reasonPath, "autologout"); } catch { }
                    }
                    else TryDeleteFile(reasonPath);

                    onStatus?.Invoke($"Saving open SKSB manager ({i + 1}/{targets.Count})...");
                    req.Set();

                    var sw = Stopwatch.StartNew();
                    bool focused = false;
                    bool acked = false;
                    while (sw.Elapsed < ackTimeout)
                    {
                        bool gotAck = false;
                        try { gotAck = ack != null && ack.WaitOne(0); } catch { }
                        if (gotAck || HasExited(proc))
                        {
                            acked = true;
                            break;
                        }
                        if (!bestEffort && !focused && sw.Elapsed >= FocusAfter)
                        {
                            focused = true;
                            FocusWindow(SafeMainWindow(proc));
                            onStatus?.Invoke("Waiting for Excel to finish saving (check any open prompt or cell edit)...");
                        }
                        await Task.Delay(150, ct).ConfigureAwait(false);
                    }

                    if (!acked)
                    {
                        if (bestEffort)
                        {
                            TryDeleteFile(reasonPath);
                            firstFailure ??= $"Timed out waiting for SKSB manager (PID {pid}) to save for auto-logout.";
                            continue;
                        }
                        FocusWindow(SafeMainWindow(proc));
                        return new UpdateSaveBatchResult(false, savedCount,
                            $"Timed out waiting for SKSB manager (PID {pid}) to save. Please finish any open cell edit or dialog in Excel and try updating again.");
                    }

                    string status = string.Empty;
                    try { if (File.Exists(statusPath)) status = File.ReadAllText(statusPath).Trim(); } catch { }
                    TryDeleteFile(statusPath);

                    if (status.StartsWith(BlockedPrefix, StringComparison.Ordinal))
                    {
                        string detail = status.Substring(BlockedPrefix.Length);
                        if (bestEffort)
                        {
                            firstFailure ??= detail;
                            continue;
                        }
                        FocusWindow(SafeMainWindow(proc));
                        return new UpdateSaveBatchResult(false, savedCount, detail);
                    }

                    // OK (or exited without BLOCKED): wait for the process to exit so .xll locks are released.
                    var exitSw = Stopwatch.StartNew();
                    while (!HasExited(proc) && exitSw.Elapsed < ExitTimeout)
                    {
                        await Task.Delay(100, ct).ConfigureAwait(false);
                    }
                    if (!HasExited(proc))
                    {
                        string msg = $"SKSB manager (PID {pid}) saved but did not close cleanly. Please close Excel and try updating again.";
                        if (bestEffort)
                        {
                            firstFailure ??= msg;
                            continue;
                        }
                        return new UpdateSaveBatchResult(false, savedCount, msg);
                    }
                    savedCount++;
                }
                finally
                {
                    try { ack?.Dispose(); } catch { }
                }
            }

            return new UpdateSaveBatchResult(firstFailure == null, savedCount, firstFailure);
        }
        finally
        {
            foreach (var (proc, req) in targets)
            {
                try { req.Dispose(); } catch { }
                try { proc.Dispose(); } catch { }
            }
        }
    }

    private static bool HasExited(Process proc)
    {
        try { return proc.HasExited; } catch { return true; }
    }

    private static IntPtr SafeMainWindow(Process proc)
    {
        try { proc.Refresh(); return proc.MainWindowHandle; } catch { return IntPtr.Zero; }
    }
}
