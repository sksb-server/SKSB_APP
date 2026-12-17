namespace SKSB_App.Core.RuntimeUI.BugReport;

#if !DEBUG
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using ExcelDna.Integration;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
#endif

/// <summary>
/// Release-only automatic bug reporter. Captures Excel-DNA runtime errors and unhandled .NET/WinForms
/// exceptions and submits them to <c>public.bug_reports</c>. All methods are no-ops in Debug builds.
/// Never touches Excel COM, so it is safe from any thread, during SyncMacro errors and at shutdown.
/// </summary>
public static class AutoBugReporter
{
    // =========================================================================
    // 1. PUBLIC API
    // =========================================================================
    /// <summary>
    /// Suppresses <c>ExcelPopupWatcher</c> process-wide (across all loaded SKSB add-ins) while an expected
    /// SKSB <c>MessageBox.Show</c> dialog is displayed. Dispose to resume watching.
    /// </summary>
    public static IDisposable SuppressPopupWatcher() => ExcelPopupWatcher.Suppress();

    public static void InstallForExcelAddIn(string? sourceModule = null)
    {
#if !DEBUG
        try
        {
            if (!string.IsNullOrWhiteSpace(sourceModule)) _sourceModule = sourceModule!;

            try { Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException); } catch { }

            lock (_lock)
            {
                if (!_udfHandlerRegistered)
                {
                    try
                    {
                        ExcelIntegration.RegisterUnhandledExceptionHandler(arg =>
                        {
                            try
                            {
                                if (arg is Exception ex)
                                    ReportException("Excel-DNA-UDF", ex);
                                else
                                    SubmitAutoReport("Excel-DNA-UDF", arg?.ToString() ?? "Unknown UDF error", arg?.ToString() ?? string.Empty, waitBriefly: false);
                            }
                            catch { }
                            return ExcelError.ExcelErrorValue;
                        });
                        _udfHandlerRegistered = true;
                    }
                    catch (Exception ex)
                    {
                        AppLogger.Warn($"[AutoBugReporter] UDF handler registration failed: {ex.Message}");
                    }
                }

                if (_listener == null)
                {
                    try
                    {
                        var listener = new ExcelDnaErrorTraceListener();
                        var listeners = GetIntegrationTraceSource()?.Listeners;
                        if (listeners != null)
                        {
                            listeners.Add(listener);
                            _listener = listener;
                        }
                    }
                    catch (Exception ex)
                    {
                        AppLogger.Warn($"[AutoBugReporter] Trace listener install failed: {ex.Message}");
                    }
                }
            }

            InstallGlobalHooks();
            ExcelPopupWatcher.Start();
        }
        catch { }
#endif
    }

    public static void UninstallForExcelAddIn()
    {
#if !DEBUG
        try { ExcelPopupWatcher.Stop(); } catch { }
        lock (_lock)
        {
            try
            {
                if (_listener != null)
                {
                    GetIntegrationTraceSource()?.Listeners.Remove(_listener);
                    _listener = null;
                }
            }
            catch { }
        }
#endif
    }

    /// <summary>Call right before Excel quits: suppresses any further auto-reports (shutdown-time errors are noise).</summary>
    public static void MarkShuttingDown()
    {
        try { SKSB_App.Core.Integration.Ai.AiPopupErrorObserver.Stop(); } catch { }
#if !DEBUG
        Volatile.Write(ref _isShuttingDown, true);
        try { Environment.SetEnvironmentVariable(ShuttingDownEnvVar, "1"); } catch { }
        UninstallForExcelAddIn();
#endif
    }

    public static void InstallForPortal()
    {
#if !DEBUG
        try
        {
            _sourceModule = "Portal";
            try { Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException); } catch { }
            InstallGlobalHooks();
        }
        catch { }
#endif
    }

    public static void InstallForLauncher()
    {
#if !DEBUG
        try
        {
            _sourceModule = "Launcher";
            try { Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException); } catch { }
            InstallGlobalHooks();
        }
        catch { }
#endif
    }

    /// <summary>True once Excel/the process is shutting down; popup and error capture must stop.</summary>
    internal static bool IsShuttingDown
    {
        get
        {
#if !DEBUG
            if (Volatile.Read(ref _isShuttingDown) || Environment.HasShutdownStarted) return true;
            try { return Environment.GetEnvironmentVariable(ShuttingDownEnvVar) == "1"; } catch { return false; }
#else
            return false;
#endif
        }
    }

    /// <summary>Submits a captured native popup (text + optional PNG screenshot). Never throws.</summary>
    internal static void ReportNativePopup(string category, string summary, string details, byte[]? screenshotPng)
    {
#if !DEBUG
        try
        {
            IReadOnlyList<BugReportAttachmentInput>? attachments = null;
            if (screenshotPng is { Length: > 0 })
            {
                attachments = new[]
                {
                    new BugReportAttachmentInput
                    {
                        FileName = $"excel_popup_{DateTime.Now:yyyyMMdd_HHmmss}.png",
                        ContentType = "image/png",
                        Data = screenshotPng
                    }
                };
            }
            SubmitAutoReport(category, summary, details, waitBriefly: false, attachments: attachments);
        }
        catch { }
#endif
    }

    public static void ReportException(string category, Exception ex, string? extraContext = null, bool waitBriefly = false)
    {
#if !DEBUG
        try
        {
            if (ex == null) return;
            if (ShouldIgnoreException(ex) || !TryMarkExceptionReported(ex)) return;
            var sb = new StringBuilder();
            if (!string.IsNullOrWhiteSpace(extraContext)) sb.AppendLine(extraContext).AppendLine();
            sb.AppendLine(ex.ToString());
            for (var inner = ex.InnerException; inner != null; inner = inner.InnerException)
                sb.AppendLine().AppendLine($"--- Inner: {inner.GetType().FullName}: {inner.Message}");
            SubmitAutoReport(category, $"{ex.GetType().Name}: {ex.Message}", sb.ToString(), waitBriefly);
        }
        catch { }
#endif
    }

    /// <summary>Forwards <c>AppLogger.Error</c> calls to the auto-reporter (Release only; never throws).</summary>
    public static void ReportLoggedError(string message, Exception? ex, string member, string file, int line)
    {
#if !DEBUG
        try
        {
            if (IsShuttingDown || _isReporting || ServerEnvironment.IsOffline) return;

            string shortFile = string.IsNullOrEmpty(file) ? string.Empty : Path.GetFileName(file);
            if (shortFile.StartsWith("BugReport.", StringComparison.OrdinalIgnoreCase)) return;

            if (ex != null)
            {
                if (ShouldIgnoreException(ex) || !TryMarkExceptionReported(ex)) return;

                string category, summary, extra;
                if (ex is PostgresException pgEx)
                {
                    category = "PostgreSQL";
                    summary = $"{pgEx.SqlState}: {pgEx.MessageText}";
                    extra = $"Location: {shortFile}:{line} {member}{Environment.NewLine}Table: {pgEx.TableName}{Environment.NewLine}Column: {pgEx.ColumnName}{Environment.NewLine}Constraint: {pgEx.ConstraintName}{Environment.NewLine}Message: {message}";
                }
                else if (ex is COMException comEx)
                {
                    category = "Excel-COM";
                    summary = $"0x{comEx.HResult:X8}: {comEx.Message}";
                    extra = $"Location: {shortFile}:{line} {member}{Environment.NewLine}Message: {message}";
                }
                else
                {
                    category = "RuntimeError";
                    summary = $"{ex.GetType().Name}: {ex.Message}";
                    extra = $"Location: {shortFile}:{line} {member}{Environment.NewLine}Message: {message}";
                }

                var sb = new StringBuilder();
                sb.AppendLine(extra).AppendLine();
                sb.AppendLine(ex.ToString());
                for (var inner = ex.InnerException; inner != null; inner = inner.InnerException)
                    sb.AppendLine().AppendLine($"--- Inner: {inner.GetType().FullName}: {inner.Message}");
                SubmitAutoReport(category, summary, sb.ToString(), waitBriefly: false);
            }
            else
            {
                if (string.IsNullOrWhiteSpace(message) || message.Contains("[inner]:", StringComparison.Ordinal)) return;
                string trimmed = message.Trim();
                int nl = trimmed.IndexOfAny(new[] { '\r', '\n' });
                string firstLine = nl >= 0 ? trimmed[..nl] : trimmed;
                string details = $"Location: {shortFile}:{line} {member}{Environment.NewLine}{Environment.NewLine}{message}";
                SubmitAutoReport("AppError", firstLine, details, waitBriefly: false);
            }
        }
        catch { }
#endif
    }

#if !DEBUG
    // =========================================================================
    // 2. STATE
    // =========================================================================
    private static readonly object _lock = new();
    private static string _sourceModule = "Core";
    private static ExcelDnaErrorTraceListener? _listener;
    private static bool _globalHooksInstalled;
    private static bool _isShuttingDown;
    private static readonly string ShuttingDownEnvVar = $"SKSB_SHUTTING_DOWN_{Environment.ProcessId}";
    private static bool _udfHandlerRegistered;

    private static readonly ConcurrentDictionary<string, DateTime> _recent = new();
    private static readonly TimeSpan Cooldown = TimeSpan.FromMinutes(5);
    private const int MaxReportsPerSession = 10;
    private static int _reportCount;

    [ThreadStatic] private static bool _isReporting;

    private static readonly ConditionalWeakTable<Exception, object> _reportedExceptions = new();
    private static readonly object _reportedExLock = new();

    /// <summary>True the first time an exception instance is seen; false for repeats logged at other stack layers.</summary>
    private static bool TryMarkExceptionReported(Exception ex)
    {
        lock (_reportedExLock)
        {
            if (_reportedExceptions.TryGetValue(ex, out _)) return false;
            _reportedExceptions.Add(ex, new object());
            return true;
        }
    }

    private static bool ShouldIgnoreException(Exception ex) =>
        ServerEnvironment.IsConnectionException(ex) ||
        ex is OperationCanceledException ||
        ex is ConcurrencyConflictException;

    private static string? _cachedVersion;
    private static string CachedVersion
    {
        get
        {
            if (_cachedVersion != null) return _cachedVersion;
            try { _cachedVersion = BugReportRepository.ResolveAppVersion(); }
            catch { _cachedVersion = string.Empty; }
            return _cachedVersion;
        }
    }

    // =========================================================================
    // 3. GLOBAL .NET HOOKS
    // =========================================================================
    private static void InstallGlobalHooks()
    {
        lock (_lock)
        {
            if (_globalHooksInstalled) return;
            _globalHooksInstalled = true;
        }

        try
        {
            AppDomain.CurrentDomain.UnhandledException += (_, e) =>
            {
                if (e.ExceptionObject is Exception ex)
                    ReportException("UnhandledException", ex, $"IsTerminating={e.IsTerminating}", waitBriefly: e.IsTerminating);
                else
                    SubmitAutoReport("UnhandledException", "Non-Exception object thrown",
                        $"IsTerminating={e.IsTerminating}{Environment.NewLine}{e.ExceptionObject}", e.IsTerminating);
            };
        }
        catch { }

        try
        {
            TaskScheduler.UnobservedTaskException += (_, e) =>
                ReportException("UnobservedTaskException", e.Exception, waitBriefly: false);
        }
        catch { }

        try
        {
            Application.ThreadException += (_, e) =>
                ReportException("UIThreadException", e.Exception, waitBriefly: false);
        }
        catch { }
    }

    // =========================================================================
    // 4. SUBMISSION
    // =========================================================================
    private static void SubmitAutoReport(string category, string summary, string details, bool waitBriefly,
        IReadOnlyList<BugReportAttachmentInput>? attachments = null)
    {
        if (IsShuttingDown) return;
        if (_isReporting) return;
        _isReporting = true;
        try
        {
            summary ??= string.Empty;
            details ??= string.Empty;

            if (Mentions(summary) || Mentions(details)) return;
            if (ServerEnvironment.IsOffline) return;

            string singleLine = summary.Replace('\r', ' ').Replace('\n', ' ').Trim();
            string normalized = singleLine.Length > 120 ? singleLine[..120] : singleLine;
            string key = $"{category}|{normalized}";
            DateTime now = DateTime.UtcNow;

            if (_recent.TryGetValue(key, out DateTime last) && now - last < Cooldown) return;
            if (Volatile.Read(ref _reportCount) >= MaxReportsPerSession) return;

            _recent[key] = now;
            if (Interlocked.Increment(ref _reportCount) > MaxReportsPerSession) return;

            var ctx = new BugReportContext
            {
                SourceModule = _sourceModule,
                ActiveSheet = string.Empty,
                AppVersion = CachedVersion,
                IsOffline = false,
                RuntimeLogTail = SafeLogTail()
            };

            string title = $"[Auto] {category}: {singleLine}".Trim();
            if (title.Length > 200) title = title[..200];

            var desc = new StringBuilder();
            desc.AppendLine($"Automatic report at {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            desc.AppendLine($"Category: {category}");
            desc.AppendLine($"Process: {Environment.ProcessId}");
            try { desc.AppendLine($"XLL: {ExcelDnaUtil.XllPath}"); } catch { }
            desc.AppendLine().AppendLine(details);

            string description = desc.ToString();
            var files = attachments ?? Array.Empty<BugReportAttachmentInput>();
            var task = Task.Run(() =>
            {
                try
                {
                    BugReportRepository.SubmitBugReport(title, description, ctx, files);
                }
                catch (Exception ex)
                {
                    try { AppLogger.Warn($"[AutoBugReporter] Submit failed: {ex.Message}"); } catch { }
                }
            });

            if (waitBriefly)
            {
                try { task.Wait(TimeSpan.FromSeconds(3)); } catch { }
            }
        }
        catch (Exception ex)
        {
            try { AppLogger.Warn($"[AutoBugReporter] Report failed: {ex.Message}"); } catch { }
        }
        finally
        {
            _isReporting = false;
        }
    }

    private static bool Mentions(string text) =>
        text.Contains("BugReportRepository", StringComparison.Ordinal) ||
        text.Contains("AutoBugReporter", StringComparison.Ordinal);

    /// <summary>Resolved by reflection: the accessor is not part of the public ExcelDna 1.9.0 surface.</summary>
    private static TraceSource? GetIntegrationTraceSource()
    {
        const System.Reflection.BindingFlags flags =
            System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.NonPublic |
            System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.DeclaredOnly;
        Type[] types;
        try { types = typeof(ExcelDnaUtil).Assembly.GetTypes(); }
        catch (System.Reflection.ReflectionTypeLoadException rtle) { types = rtle.Types.Where(t => t != null).ToArray()!; }

        foreach (Type t in types)
        {
            var m = t.GetMethod("GetIntegrationTraceSource", flags, null, Type.EmptyTypes, null);
            if (m != null && m.Invoke(null, null) is TraceSource ts) return ts;
        }
        return null;
    }

    private static string SafeLogTail()
    {
        try { return BugReportRepository.CaptureRuntimeLogTail(200); }
        catch { return string.Empty; }
    }

    // =========================================================================
    // 5. EXCEL-DNA TRACE LISTENER
    // =========================================================================
    private sealed class ExcelDnaErrorTraceListener : TraceListener
    {
        public override void TraceEvent(TraceEventCache? eventCache, string source, TraceEventType eventType, int id, string? message)
        {
            if (eventType is not (TraceEventType.Error or TraceEventType.Critical)) return;
            Handle(source, eventType, message ?? string.Empty);
        }

        public override void TraceEvent(TraceEventCache? eventCache, string source, TraceEventType eventType, int id, string? format, params object?[]? args)
        {
            if (eventType is not (TraceEventType.Error or TraceEventType.Critical)) return;
            string text;
            try { text = args != null && args.Length > 0 && format != null ? string.Format(format, args) : format ?? string.Empty; }
            catch { text = format ?? string.Empty; }
            Handle(source, eventType, text);
        }

        public override void Write(string? message) { }
        public override void WriteLine(string? message) { }

        private static void Handle(string source, TraceEventType eventType, string text)
        {
            try
            {
                string trimmed = text.Trim();
                int nl = trimmed.IndexOfAny(new[] { '\r', '\n' });
                string firstLine = nl >= 0 ? trimmed[..nl] : trimmed;
                string details = $"Source: {source}{Environment.NewLine}Level: {eventType}{Environment.NewLine}{Environment.NewLine}{trimmed}";
                SubmitAutoReport("Excel-DNA", firstLine, details, waitBriefly: false);
            }
            catch { }
        }
    }
#endif
}
