namespace SKSB_App.Portal;

using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Reflection;
using System.Text.Json;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.AiSearch;
using SKSB_App.Core.RuntimeUI.Auth;
using SKSB_App.Core.RuntimeUI.BugReport;
using SKSB_App.Core.RuntimeUI.Dictionary;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Notifications;
using SKSB_App.Core.RuntimeUI.Progress;

public class PortalForm : Form
{
    private const int ModuleButtonBaseWidth = 256;
    private const int ModuleButtonBaseHeight = 56;
    private const int ModuleGridColGap = 8;
    private const int SearchBarBaseHeight = 36;
    private bool _dpiRefitPending;
    private bool _isFittingLayout;

    private readonly string _currentVersion;
#if !DEBUG
    private readonly bool _isNewVersion;
    private readonly string? _releaseNotesText;
    private ToolTip? _newBadgeToolTip;
    private Label? _lblNewBadge;
#endif
    private TableLayoutPanel _layout = null!;
    private Label _lblHeader = null!;
    private Label _lblSubheader = null!;
    private PortalSearchBar _searchBar = null!;
    private PortalSearchDropdown? _searchDropdown;
    private PortalSearchWindow? _searchWindow;
    private System.Windows.Forms.Timer? _searchDebounceTimer;
    private CancellationTokenSource? _searchCts;
    private int _searchVersion;
    private List<DeterministicSearchHit> _localSearchHits = new();
    private Label _lblLanguage = null!;
    private ComboBox _cmbLanguage = null!;
    private Button _btnReportBug = null!;
    private Button _btnTools = null!;
    private ContextMenuStrip _toolsMenu = null!;
    private ToolStripMenuItem _miDictionary = null!;
    private ToolStripMenuItem _miEditTemplate = null!;
    private TableLayoutPanel _modulesHost = null!;
    private Label _lblFooter = null!;
    private readonly List<ModuleCardBinding> _moduleCards = new();
    private bool _editTemplateMode;
    private readonly HashSet<string> _launchingManagerKeys = new(StringComparer.OrdinalIgnoreCase);
    private HashSet<string> _openManagerKeys = new(StringComparer.OrdinalIgnoreCase);
    private System.Windows.Forms.Timer? _openManagersTimer;
    private int _activeLaunchCount;
    private bool _suppressLanguageEvent;
    private bool _languageRefreshPending;

    // Auth UI
    private FlowLayoutPanel _userPanel = null!;
    private Button _btnProfileAvatar = null!;
    private ToolTip _avatarToolTip = null!;

    // Notifications (bell, flyout, hybrid LISTEN/NOTIFY + polling delivery)
    private Button _btnNotifications = null!;
    private ToolTip _bellToolTip = new();
    private bool _bellHovered;
    private NotificationSnapshot _notificationSnapshot = new();
    private NotificationFlyoutForm? _notificationFlyout;
    private DateTime _flyoutClosedUtc = DateTime.MinValue;
    private NotificationListener? _notificationListener;
    private System.Windows.Forms.Timer? _notificationPollTimer;
    private NotifyIcon? _trayNotifyIcon;
    private int _notificationUserId;
    private UserNotificationPreferences _notificationPrefs = new();
    private Panel _pnlLeaveNudge = null!;
    private Label _lblLeaveNudge = null!;
    private Button _btnDelegateDuty = null!;
    private UncoveredLeaveSummary? _uncoveredLeave;
    private int _leaveNudgeVersion;
    private int _notificationPollTick;
    private string? _lastSilentUpdateLaunchVersion;
    private DateTime _lastSilentUpdateLaunchUtc;
    private int _notificationRefreshBusy;
    private DateTime _lastNotificationRefreshUtc = DateTime.MinValue;
#if !DEBUG
    private volatile VersionCheckResult? _versionCheckResult;
#endif
    private Image? _avatarImage;
    private bool _avatarHovered;
    private readonly PortalInitialAuth _initialAuth;
    private Panel _pnlNoAccess = null!;
    private Label _lblNoAccess = null!;
    private string? _defaultBoundUsername;
    private bool _isOnlineSession = true;

    // Pinned static delegate (CLAUDE.md Rule 4); unhooked in OnFormClosed.
    private static Action? _languageChangedHandler;

#if !DEBUG
    private ToolStripMenuItem? _miResetTemplates;
#endif
#if DEBUG
    private ToolStripMenuItem? _miBugInbox;
    private ToolStripMenuItem? _miOfficeManager;
    private OfficeManagerDialog? _officeManagerDialog;
    private int _openBugCount;
    private readonly string _debugBranchLabel;
#endif

    /// <summary>Live text source for a painted module card (repaints in the active language on Invalidate).</summary>
    private sealed class ModuleCardBinding
    {
        public ModuleCardBinding(Button button, string managerKey, Func<string> getTitle, Func<string> getSubtitle)
        {
            Button = button;
            ManagerKey = managerKey;
            GetTitle = getTitle;
            GetSubtitle = getSubtitle;
        }

        public Button Button { get; }
        public string ManagerKey { get; }
        public Func<string> GetTitle { get; }
        public Func<string> GetSubtitle { get; }
    }

    private Icon? _windowIcon;

    private static Icon? LoadThemeAwareIcon()
    {
        try
        {
            object? v = Microsoft.Win32.Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "SystemUsesLightTheme", 1);
            string name = v is int i && i == 0 ? "SKSB_Icon_DarkMode.ico" : "SKSB_Icon_LightMode.ico";
            using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(name);
            return stream == null ? null : new Icon(stream);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>Result of the pre-Portal login gate (see <see cref="ResolveInitialSession"/>).</summary>
    public sealed record PortalInitialAuth(AuthSessionSnapshot? Session, bool IsOnline, string? DefaultBoundUsername);

    private readonly bool _startInBackground;
    private readonly EventWaitHandle? _showEvent;
    private bool _hasShownOnce;
    private bool _rootCertPromptChecked;
    private bool _allowExit;
    private bool _dailyLogoutInProgress;
    private bool _servicesInitialized;
    private RegisteredWaitHandle? _showEventRegistration;
    private readonly EventWaitHandle? _shutdownEvent;
    private RegisteredWaitHandle? _shutdownEventRegistration;
#if DEBUG
    private volatile string? _debugLatestReleaseVersion;
#endif
    private ContextMenuStrip? _trayContextMenu;
    private Icon? _trayBadgeIcon;
    private TaskbarBadgeService? _taskbarBadge = new();
    private (bool HasUnread, bool HasUrgent)? _lastTrayBadgeState;

    [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
    private static extern bool DestroyIcon(IntPtr hIcon);

    public PortalForm(PortalInitialAuth initialAuth, bool startInBackground = false, EventWaitHandle? showEvent = null, EventWaitHandle? shutdownEvent = null)
    {
        _startInBackground = startInBackground;
        _showEvent = showEvent;
        _shutdownEvent = shutdownEvent;
        _initialAuth = initialAuth;
        _defaultBoundUsername = initialAuth.DefaultBoundUsername;
        SuspendLayout();
        Loc.ReloadFromPreferences();
        _currentVersion = ResolveAppVersion();
#if !DEBUG
        _isNewVersion = CheckAndMarkNewVersion(_currentVersion, out string? previousVersion);
        if (_isNewVersion) _releaseNotesText = ResolveReleaseNotes(_currentVersion, previousVersion);
#endif
        Loc.WatchPreferences();
#if DEBUG
        _debugBranchLabel = ResolveDebugBranchLabel();
#endif

        Text = BuildWindowTitle();
        _windowIcon = LoadThemeAwareIcon();
        if (_windowIcon != null) Icon = _windowIcon;
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = true;
        BackColor = Color.FromArgb(248, 250, 252);

        Font = new Font("Segoe UI", 9f, FontStyle.Regular);
        Padding = new Padding(24, 20, 24, 20);

        InitializeLayout();
        ApplyLanguage();

        // Enable automated DPI scaling from a 96-DPI design baseline (Designer order: after controls are added).
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        ResumeLayout(false);
        PerformLayout();

        if (_languageChangedHandler != null) Loc.LanguageChanged -= _languageChangedHandler;
        _languageChangedHandler = OnLocLanguageChanged;
        Loc.LanguageChanged += _languageChangedHandler;
    }

    private string BuildWindowTitle()
    {
#if DEBUG
        return string.IsNullOrWhiteSpace(_debugBranchLabel)
            ? Loc.T("portal.titleDebug", _currentVersion)
            : Loc.T("portal.titleDebugBranch", _debugBranchLabel, _currentVersion);
#else
        return Loc.T("portal.title", _currentVersion);
#endif
    }

#if DEBUG
    private static string ResolveDebugBranchLabel()
    {
        string root = FolderRegistry.SKSB_App.GetPath();
        try
        {
            string dotGit = Path.Combine(root, ".git");
            string? headPath = null;
            if (Directory.Exists(dotGit))
            {
                headPath = Path.Combine(dotGit, "HEAD");
            }
            else if (File.Exists(dotGit))
            {
                string firstLine = File.ReadLines(dotGit).FirstOrDefault() ?? string.Empty;
                string gitDir = firstLine.Replace("gitdir:", string.Empty, StringComparison.OrdinalIgnoreCase).Trim();
                if (gitDir.Length > 0)
                {
                    string resolved = Path.IsPathRooted(gitDir) ? gitDir : Path.GetFullPath(Path.Combine(root, gitDir));
                    headPath = Path.Combine(resolved, "HEAD");
                }
            }

            if (headPath != null && File.Exists(headPath))
            {
                string head = (File.ReadLines(headPath).FirstOrDefault() ?? string.Empty).Trim();
                const string prefix = "ref: refs/heads/";
                if (head.StartsWith(prefix, StringComparison.Ordinal)) return head[prefix.Length..];
                if (head.Length > 0) return head.Length > 7 ? head[..7] : head;
            }
        }
        catch { }

        string name = Path.GetFileName(root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
        return string.IsNullOrEmpty(name) ? "Debug" : name;
    }
#endif

    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        EnsureModuleButtonWidths();
        FitClientSizeToLayout();
        CenterToScreen();
        EnsureServicesInitialized();
        RefreshOpenManagers();
    }

    protected override void SetVisibleCore(bool value)
    {
        if (_startInBackground && !_hasShownOnce)
        {
            _hasShownOnce = true;
            if (!IsHandleCreated) CreateHandle();
            ShowInTaskbar = false;
            EnsureServicesInitialized();
            base.SetVisibleCore(false);
            return;
        }
        base.SetVisibleCore(value);
    }

    private void EnsureServicesInitialized()
    {
        if (_servicesInitialized) return;
        _servicesInitialized = true;
        _openManagersTimer = new System.Windows.Forms.Timer { Interval = 1500 };
        _openManagersTimer.Tick += (_, _) =>
        {
            if (!IsDisposed && Visible && WindowState != FormWindowState.Minimized) RefreshOpenManagers();
            if (!IsDisposed) CheckPendingAiLaunchRequest();
        };
        _openManagersTimer.Start();
        CollectiveDictionaryRepository.SyncFromServerInBackground();
        ApplySession(_initialAuth.Session, _initialAuth.IsOnline);
        StartNotificationPolling();
        WindowsToastService.Initialize(OnWindowsToastActivated);
        if (_showEvent != null)
        {
            try
            {
                _showEventRegistration = ThreadPool.RegisterWaitForSingleObject(
                    _showEvent, OnWakeSignal, null, Timeout.Infinite, executeOnlyOnce: false);
            }
            catch { }
        }
        if (_shutdownEvent != null)
        {
            try
            {
                _shutdownEventRegistration = ThreadPool.RegisterWaitForSingleObject(
                    _shutdownEvent, OnShutdownSignal, null, Timeout.Infinite, executeOnlyOnce: false);
            }
            catch { }
        }
#if !DEBUG
        LoadingTimeEstimator.ReportClientDeviceSafe("Portal");
#endif
#if DEBUG
        _ = RefreshBugInboxCountAsync();
#endif
        RegisterPortalAiCommands();
    }

    private void RegisterPortalAiCommands()
    {
        void RunOnUi(Action action)
        {
            if (IsDisposed) return;
            void Gated() { if (EnsureFullLogin()) action(); }
            if (InvokeRequired) BeginInvoke((Action)Gated);
            else Gated();
        }

        AiCommandSpec Cmd(string id, Func<string> label, AiCommandTier tier, string desc, Action run, bool requireOnline = false, bool adminOnly = false)
            => new(id, label, "portal", tier, () => desc, ManagerAccessLevel.None, _ => RunOnUi(run), requireOnline, adminOnly);

        var specs = new List<AiCommandSpec>
        {
            Cmd("portal.report_bug", () => Loc.T("portal.reportBug"), AiCommandTier.Confirm, "Open the bug report form.", OpenBugReportDialog),
            Cmd("portal.dictionary", () => Loc.T("portal.dictionary"), AiCommandTier.Safe, "Open the collective dictionary to correct or improve app wording and translations.", OpenCollectiveDictionaryDialog),
            new AiCommandSpec("portal.switch_language", () => Loc.T("language.screentip"), "portal", AiCommandTier.Safe,
                () => "Switch the app display language. args: lang=en|ms|zh|id|ms-en", ManagerAccessLevel.None,
                args =>
                {
                    if (args == null || !args.TryGetValue("lang", out string? code)) return;
                    string normalized = code.Trim().ToLowerInvariant();
                    if (!AppLanguageInfo.All.Any(l => AppLanguageInfo.ToCode(l) == normalized)) return;
                    RunOnUi(() => { Loc.SetLanguage(AppLanguageInfo.FromCode(normalized)); ApplyLanguage(); });
                }),
            new AiCommandSpec("portal.open_onedrive", () => "Open in OneDrive", "portal", AiCommandTier.Safe,
                () => "Open a source file or folder in OneDrive. args: path=<optional relative path>", ManagerAccessLevel.None,
                args => AiManagerDisplayDispatcher.OpenOneDrivePath(args), RequireOnline: true),
            Cmd("portal.upload_file", () => Loc.T("aiSearch.uploadToManager"), AiCommandTier.Confirm, "Pick a file to upload to a Manager.", () => _searchBar.ShowFilePicker(), requireOnline: true),
            Cmd("portal.edit_template", () => Loc.T("portal.editTemplate"), AiCommandTier.Confirm, "Toggle Edit Template mode on the Portal.", () => { _editTemplateMode = !_editTemplateMode; UpdateEditTemplateVisuals(); }),
        };
#if DEBUG
        specs.Add(Cmd("portal.bug_inbox", () => "Bug Inbox", AiCommandTier.Safe, "Open the Debug Bug Inbox.", () => { _ = OpenBugInboxFromPortalAsync(); }, requireOnline: true, adminOnly: true));
        specs.Add(Cmd("portal.office_manager", () => "Office Manager", AiCommandTier.Safe, "Open the Office Manager dialog.", ShowOfficeManagerDialog, adminOnly: true));
#endif
        AiCommandRegistry.RegisterRange(specs);
    }

    private bool IsPortalFocused()
    {
        if (!Visible || WindowState == FormWindowState.Minimized) return false;
        if (ContainsFocus) return true;
        if (_searchWindow != null && !_searchWindow.IsDisposed && _searchWindow.ContainsFocus) return true;
        if (_searchDropdown != null && !_searchDropdown.IsDisposed && _searchDropdown.Visible) return true;
        if (_notificationFlyout != null && !_notificationFlyout.IsDisposed && _notificationFlyout.Visible && _notificationFlyout.ContainsFocus)
            return true;
        return false;
    }

    private void OnWindowsToastActivated(ToastActivationInfo info)
    {
        try
        {
            if (IsDisposed || !IsHandleCreated) return;
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed) return;
                // Any toast interaction (incl. dismiss) requires a full login; cancel keeps the quiet tray state.
                int uidBefore = AuthContext.CurrentSession?.UserId ?? 0;
                if (!EnsureFullLogin()) return;
                bool sameUser = (AuthContext.CurrentSession?.UserId ?? 0) == uidBefore;
                var item = info.NotificationId != 0 && sameUser
                    ? _notificationSnapshot.Items.FirstOrDefault(i => i.NotificationId == info.NotificationId)
                    : null;
                if (!sameUser)
                {
                    RestoreFromTray();
                    return;
                }
                if (info.Action == "dismiss")
                {
                    if (item != null) DismissNotification(item);
                    else if (info.NotificationId > 0 && AuthContext.CurrentSession is { } session)
                    {
                        int uid = session.UserId;
                        long id = info.NotificationId;
                        _ = Task.Run(() =>
                        {
                            try { NotificationsRepository.Dismiss(id, uid); } catch { }
                            try { if (!IsDisposed && IsHandleCreated) BeginInvoke(new Action(() => { _lastNotificationRefreshUtc = DateTime.MinValue; RefreshNotificationsInBackground(); })); } catch { }
                        });
                    }
                    return;
                }
                if (!RestoreFromTray()) return;
                if (info.Action == "open_portal") return;
                if ((info.Action == "activate" || info.Action == "open") && item != null && item.ActionType != NotificationActions.None)
                    HandleNotificationActivate(item);
                else
                    ToggleNotificationFlyout(forceOpen: true);
            }));
        }
        catch { }
    }

    private void OnShutdownSignal(object? state, bool timedOut)
    {
        try
        {
            if (!IsDisposed && IsHandleCreated)
                BeginInvoke(new Action(() => { _allowExit = true; Close(); }));
        }
        catch { }
    }

    private void OnWakeSignal(object? state, bool timedOut)
    {
        try
        {
            if (!IsDisposed && IsHandleCreated) BeginInvoke(new Action(() => RestoreFromTray()));
        }
        catch { }
    }

    /// <summary>True when Portal should exit and relaunch the login dialog after the daily auto-logout.</summary>
    public bool RelaunchLoginOnExit { get; private set; }

    private bool _loginPromptOpen;

    private static bool IsSessionExpiredForToday(AuthSessionSnapshot? session)
        => session is { IsSoftLogin: false } && (session.IssuedAtUtc == default || session.IssuedAtUtc.ToLocalTime().Date < DateTime.Today);

    private void TriggerDailyAutoLogout(bool portalWasOpen)
    {
        if (_dailyLogoutInProgress || IsDisposed) return;
        var prev = AuthContext.CurrentSession;
        if (prev == null || prev.IsSoftLogin) return;
        _dailyLogoutInProgress = true;
        AuthSessionStore.ClearDailyPasswordAuth();
        string username = prev.Username;

        bool hasOpenManagers = false;
        try { hasOpenManagers = PortalRouter.GetOpenManagerKeys(false).Count > 0 || PortalRouter.GetOpenManagerKeys(true).Count > 0; }
        catch { }
        bool hasActiveWorkflow = portalWasOpen || Visible || hasOpenManagers;

        if (hasActiveWorkflow)
        {
            // Prompt BEFORE closing anything so someone working across midnight keeps their workflow.
            var fresh = PromptFullLogin(username, out bool online);
            if (fresh != null)
            {
                if (fresh.UserId == prev.UserId)
                {
                    ApplySession(fresh, online);
                    _dailyLogoutInProgress = false;
                    return;
                }
                _ = FinishDailyLogoutAsync(username, fresh, online);
                return;
            }
        }
        _ = FinishDailyLogoutAsync(username, null, false);
    }

    /// <summary>Saves/closes managers, then applies <paramref name="fresh"/> (different user) or downgrades in place to Soft Login / tray idle.</summary>
    private async Task FinishDailyLogoutAsync(string username, AuthSessionSnapshot? fresh, bool freshOnline)
    {
        try
        {
            if (fresh == null)
            {
                try { _notificationFlyout?.Close(); } catch { }
                try { HideSearchDropdown(); } catch { }
                try { _searchWindow?.Close(); } catch { }
#if DEBUG
                try { _officeManagerDialog?.Close(); } catch { }
#endif
                try { WindowsToastService.ClearAll(); } catch { }
                try { Hide(); ShowInTaskbar = false; } catch { }
            }
            try
            {
                await Task.Run(async () => await SKSB_App.Core.WorkbookSave.Entry.UpdateSaveCoordinator.SaveAndCloseAllManagersAsync(
                    reason: SKSB_App.Core.WorkbookSave.Entry.SaveCloseReason.AutoLogout));
            }
            catch { }
            if (IsDisposed) return;
            if (fresh != null)
            {
                ApplySession(fresh, freshOnline);
                return;
            }

            AuthSessionSnapshot? soft = null;
            bool online = false;
            string machine = MachineIdentity.GetMachineGuid();
            await Task.Run(() =>
            {
                try
                {
                    online = ServerEnvironment.PingServer(out _);
                    if (online) soft = AuthRepository.TryResolveSoftLoginForCurrentMachine();
                }
                catch { online = false; }
            });
            if (!online)
            {
                soft = AuthSessionStore.LoadOfflineCache(machine);
                if (soft != null) soft.IsSoftLogin = true;
            }
            if (!string.IsNullOrWhiteSpace(username))
            {
                try { AuthRepository.LogAuditEvent("daily_auto_logout", username, false, null); } catch { }
            }
            if (!IsDisposed) ApplySession(soft, online);
        }
        finally { _dailyLogoutInProgress = false; }
    }

    /// <summary>
    /// Ensures a full (password-backed, today) session before an explicit action. Shows the login dialog centered on
    /// screen without showing Portal. Returns false (state untouched) when cancelled/unavailable.
    /// </summary>
    private bool EnsureFullLogin()
    {
        if (IsDisposed) return false;
        var cur = AuthContext.CurrentSession;
        if (cur is { IsSoftLogin: false })
        {
            if (!IsSessionExpiredForToday(cur)) return true;
            TriggerDailyAutoLogout(portalWasOpen: Visible);
            return false;
        }
        if (_loginPromptOpen || _dailyLogoutInProgress) return false;
        _loginPromptOpen = true;
        try
        {
            var session = PromptFullLogin(cur?.Username, out bool online);
            if (session == null) return false;
            ApplySession(session, online);
            return true;
        }
        finally { _loginPromptOpen = false; }
    }

    private AuthSessionSnapshot? PromptFullLogin(string? initialUsername, out bool online)
    {
        online = ServerEnvironment.PingServer(out _);
        string machine = MachineIdentity.GetMachineGuid();
        if (online)
        {
            try
            {
                var auto = AuthRepository.TryAutoLoginForCurrentMachine();
                if (auto != null)
                    return AuthRepository.NeedsPasswordChange(auto.UserId) && !ShowForcedPasswordChange(auto.UserId) ? null : auto;
                bool unbound = AuthRepository.GetDeviceBinding(machine) == null;
                var session = ShowGateLogin(unbound, out bool mustChange,
                    initialUsername: initialUsername ?? _defaultBoundUsername ?? AuthSessionStore.LoadLastUsername());
                if (session == null) return null;
                if (mustChange && !ShowForcedPasswordChange(session.UserId)) return null;
                return session;
            }
            catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
            {
                online = false;
            }
        }
        var cached = AuthSessionStore.LoadOfflineCache(machine);
        if (cached == null || !AuthSessionStore.HasValidDailyPasswordAuth(machine, cached.UserId))
        {
            MessageBox.Show(Loc.T("portal.user.noAccessOffline"), Loc.T("portal.header"),
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return null;
        }
        return cached;
    }

    private bool RestoreFromTray()
    {
        if (IsDisposed) return false;
        if (!EnsureFullLogin()) return false;
        ShowInTaskbar = true;
        if (!Visible) Show();
        if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
        _taskbarBadge?.Reapply(Handle);
        EnsureModuleButtonWidths();
        FitClientSizeToLayout();
        Activate();
        PortalRouter.FocusWindow(Handle);
        RefreshOpenManagers();
        return true;
    }

    private void RefreshOpenManagers()
    {
        if (IsDisposed) return;
        HashSet<string> next;
        try { next = PortalRouter.GetOpenManagerKeys(_editTemplateMode); }
        catch { return; }
        if (_openManagerKeys.SetEquals(next)) return;
        var changed = new HashSet<string>(_openManagerKeys, StringComparer.OrdinalIgnoreCase);
        changed.SymmetricExceptWith(next);
        _openManagerKeys = next;
        foreach (var card in _moduleCards)
            if (changed.Contains(card.ManagerKey) && !card.Button.IsDisposed) card.Button.Invalidate();
    }

    private void MinimizeToTray(bool showFirstTimeTip)
    {
        try { _notificationFlyout?.Close(); } catch { }
        HideSearchDropdown();
        Hide();
        ShowInTaskbar = false;
        if (!showFirstTimeTip) return;
        try
        {
            var prefs = UserPreferences.Load();
            if (!prefs.TrayCloseTipShown)
            {
                prefs.TrayCloseTipShown = true;
                UserPreferences.Save(prefs);
                WindowsToastService.ShowSimple(Loc.T("portal.tray.stillRunningTitle"), Loc.T("portal.tray.stillRunningBody"),
                    isUrgent: false, silentAudio: true, tag: "tray_running", _trayNotifyIcon);
            }
        }
        catch { }
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if (!_allowExit && e.CloseReason == CloseReason.UserClosing)
        {
            e.Cancel = true;
            MinimizeToTray(showFirstTimeTip: true);
            return;
        }
        base.OnFormClosing(e);
    }

    protected override void OnActivated(EventArgs e)
    {
        base.OnActivated(e);
        RefreshOpenManagers();
        if (_languageRefreshPending)
        {
            _languageRefreshPending = false;
            ApplyLanguage();
        }
        if ((DateTime.UtcNow - _lastNotificationRefreshUtc).TotalSeconds > 3)
            RefreshNotificationsInBackground();
    }

    protected override void OnDeactivate(EventArgs e)
    {
        base.OnDeactivate(e);
        // Dropdown is a non-activating owned window; hide only when focus left Portal and the dropdown.
        if (_searchDropdown is { Visible: true } && !ContainsFocus && !_searchDropdown.ContainsFocus
            && !(_searchWindow != null && !_searchWindow.IsDisposed && _searchWindow.ContainsFocus))
            HideSearchDropdown();
    }

    protected override void OnMove(EventArgs e)
    {
        base.OnMove(e);
        HideSearchDropdown();
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        DisposeSearchUi();
        WindowsToastService.Shutdown();
        _openManagersTimer?.Stop();
        _openManagersTimer?.Dispose();
        _openManagersTimer = null;
        _notificationPollTimer?.Stop();
        _notificationPollTimer?.Dispose();
        _notificationPollTimer = null;
        DisposeNotificationListener();
        try { _notificationFlyout?.Close(); _notificationFlyout?.Dispose(); } catch { }
        _notificationFlyout = null;
#if DEBUG
        try { _officeManagerDialog?.Close(); } catch { }
        _officeManagerDialog = null;
#endif
        try { _showEventRegistration?.Unregister(null); } catch { }
        _showEventRegistration = null;
        try { _shutdownEventRegistration?.Unregister(null); } catch { }
        _shutdownEventRegistration = null;
        if (_trayNotifyIcon != null)
        {
            _trayNotifyIcon.Visible = false;
            _trayNotifyIcon.ContextMenuStrip = null;
        }
        _trayContextMenu?.Dispose();
        _trayContextMenu = null;
        _trayNotifyIcon?.Dispose();
        _trayNotifyIcon = null;
        _trayBadgeIcon?.Dispose();
        _trayBadgeIcon = null;
        _taskbarBadge?.Dispose();
        _taskbarBadge = null;
        _bellToolTip.Dispose();
        _toolsMenu?.Dispose();
        _toolsMenu = null!;
        _avatarToolTip?.Dispose();
        _avatarToolTip = null!;
        _avatarImage?.Dispose();
        _avatarImage = null;
        if (_languageChangedHandler != null)
        {
            Loc.LanguageChanged -= _languageChangedHandler;
            _languageChangedHandler = null;
        }
#if !DEBUG
        _newBadgeToolTip?.Dispose();
        _newBadgeToolTip = null;
#endif
        _windowIcon?.Dispose();
        _windowIcon = null;
        base.OnFormClosed(e);
    }

    protected override void OnDpiChanged(DpiChangedEventArgs e)
    {
        base.OnDpiChanged(e);
        foreach (var card in _moduleCards) card.Button.Invalidate();

        if (!IsHandleCreated || IsDisposed || _dpiRefitPending) return;
        _dpiRefitPending = true;
        BeginInvoke(() =>
        {
            _dpiRefitPending = false;
            if (IsDisposed || !IsHandleCreated) return;
            EnsureModuleButtonWidths();
            FitClientSizeToLayout();
        });
    }

    private void FitClientSizeToLayout()
    {
        if (_layout == null || !IsHandleCreated || WindowState == FormWindowState.Minimized || _isFittingLayout) return;
        _isFittingLayout = true;
        try
        {
            MinimumSize = Size.Empty;
            _layout.PerformLayout();
            Size pref = _layout.GetPreferredSize(Size.Empty);
            var desiredClient = new Size(pref.Width + Padding.Horizontal, pref.Height + Padding.Vertical);

            Rectangle workArea = Screen.FromControl(this).WorkingArea;
            if (workArea.Width > 0 && workArea.Height > 0)
            {
                int maxClientW = Math.Max(200, workArea.Width - (Width - ClientSize.Width));
                int maxClientH = Math.Max(200, workArea.Height - (Height - ClientSize.Height));
                desiredClient.Width = Math.Min(desiredClient.Width, maxClientW);
                desiredClient.Height = Math.Min(desiredClient.Height, maxClientH);
            }

            if (ClientSize != desiredClient) ClientSize = desiredClient;
            MinimumSize = Size;

            if (Visible && WindowState == FormWindowState.Normal && workArea.Width > 0 && workArea.Height > 0
                && !workArea.Contains(Bounds))
            {
                int x = Math.Max(workArea.Left, Math.Min(Left, workArea.Right - Width));
                int y = Math.Max(workArea.Top, Math.Min(Top, workArea.Bottom - Height));
                if (x != Left || y != Top) Location = new Point(x, y);
            }
        }
        finally { _isFittingLayout = false; }
    }

    private void InitializeLayout()
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0),
            Padding = new Padding(0)
        };
        _layout = layout;
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        // Header row: [Title + Version Badge] ............ [Language: ComboBox]
        var headerRow = new TableLayoutPanel
        {
            ColumnCount = 2,
            RowCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 0, 4),
            Padding = new Padding(0)
        };
        headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        var headerPanel = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0)
        };

        _lblHeader = new Label
        {
            Font = new Font("Segoe UI", 16f, FontStyle.Bold),
            ForeColor = Color.FromArgb(15, 23, 42),
            AutoSize = true,
            Margin = new Padding(0, 0, 8, 0)
        };

        var lblVersion = new Label
        {
#if DEBUG
            Text = "DEBUG",
            Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
            ForeColor = Color.FromArgb(180, 83, 9),
            BackColor = Color.FromArgb(254, 243, 199),
#else
            Text = $"v{_currentVersion}",
            Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
            ForeColor = Color.FromArgb(79, 70, 229),
            BackColor = Color.FromArgb(238, 242, 255),
#endif
            Padding = new Padding(6, 2, 6, 2),
            AutoSize = true,
            Margin = new Padding(0, 6, 0, 0)
        };

        headerPanel.Controls.Add(_lblHeader);
        headerPanel.Controls.Add(lblVersion);

#if !DEBUG
        if (_isNewVersion)
        {
            _lblNewBadge = new Label
            {
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(4, 120, 87),
                BackColor = Color.FromArgb(209, 250, 229),
                Padding = new Padding(6, 2, 6, 2),
                AutoSize = true,
                Margin = new Padding(6, 6, 0, 0),
                Cursor = Cursors.Help
            };
            _newBadgeToolTip = new ToolTip
            {
                AutoPopDelay = 30000,
                InitialDelay = 200,
                ReshowDelay = 100,
                ShowAlways = true,
                ToolTipIcon = ToolTipIcon.Info
            };
            headerPanel.Controls.Add(_lblNewBadge);
        }
#endif

        var languagePanel = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(16, 6, 0, 0)
        };

        _lblLanguage = new Label
        {
            Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
            ForeColor = Color.FromArgb(100, 116, 139),
            AutoSize = true,
            Margin = new Padding(0, 4, 6, 0)
        };

        _cmbLanguage = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
            Width = 150,
            Margin = new Padding(0)
        };
        foreach (var language in AppLanguageInfo.All)
            _cmbLanguage.Items.Add(AppLanguageInfo.GetDisplayName(language));
        SyncLanguageComboSelection();
        _cmbLanguage.SelectedIndexChanged += (s, e) => OnLanguageComboChanged();

        languagePanel.Controls.Add(_lblLanguage);
        languagePanel.Controls.Add(_cmbLanguage);

        headerRow.Controls.Add(headerPanel, 0, 0);

        // User identity panel (top-right): [user chip] [Switch User]
        _userPanel = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Anchor = AnchorStyles.Top | AnchorStyles.Right,
            Margin = new Padding(16, 2, 0, 0)
        };
        // Circular profile picture (form AutoScaleMode.Dpi scales this 38px base size per monitor DPI).
        _btnProfileAvatar = new Button
        {
            FlatStyle = FlatStyle.Flat,
            Size = new Size(38, 38),
            BackColor = BackColor,
            Margin = new Padding(0),
            TabStop = false,
            Cursor = Cursors.Hand,
            UseVisualStyleBackColor = false
        };
        _btnProfileAvatar.FlatAppearance.BorderSize = 0;
        _btnProfileAvatar.FlatAppearance.BorderColor = BackColor;
        _btnProfileAvatar.FlatAppearance.MouseOverBackColor = BackColor;
        _btnProfileAvatar.FlatAppearance.MouseDownBackColor = BackColor;
        _btnProfileAvatar.Paint += OnProfileAvatarPaint;
        _btnProfileAvatar.MouseEnter += (s, e) => { _avatarHovered = true; _btnProfileAvatar.Invalidate(); };
        _btnProfileAvatar.MouseLeave += (s, e) => { _avatarHovered = false; _btnProfileAvatar.Invalidate(); };
        _btnProfileAvatar.Click += (s, e) => ShowUserMenu();
        _avatarToolTip = new ToolTip();

        _btnNotifications = new Button
        {
            FlatStyle = FlatStyle.Flat,
            Size = new Size(38, 38),
            BackColor = BackColor,
            Margin = new Padding(0, 0, 8, 0),
            TabStop = false,
            Cursor = Cursors.Hand,
            UseVisualStyleBackColor = false
        };
        _btnNotifications.FlatAppearance.BorderSize = 0;
        _btnNotifications.FlatAppearance.BorderColor = BackColor;
        _btnNotifications.FlatAppearance.MouseOverBackColor = BackColor;
        _btnNotifications.FlatAppearance.MouseDownBackColor = BackColor;
        _btnNotifications.Paint += OnBellPaint;
        _btnNotifications.MouseEnter += (s, e) => { _bellHovered = true; _btnNotifications.Invalidate(); };
        _btnNotifications.MouseLeave += (s, e) => { _bellHovered = false; _btnNotifications.Invalidate(); };
        _btnNotifications.Click += (s, e) => ToggleNotificationFlyout();
        _trayNotifyIcon = new NotifyIcon { Icon = _windowIcon ?? SystemIcons.Application, Text = "SKSB App", Visible = true };
        _trayNotifyIcon.MouseClick += (s, e) =>
        {
            if (e.Button == MouseButtons.Left) RestoreFromTray();
        };
        _trayNotifyIcon.BalloonTipClicked += (s, e) =>
        {
            if (IsDisposed) return;
            if (RestoreFromTray()) ToggleNotificationFlyout(forceOpen: true);
        };
        _trayContextMenu = new ContextMenuStrip();
        _trayContextMenu.Opening += (s, e) => RebuildTrayMenu();
        _trayNotifyIcon.ContextMenuStrip = _trayContextMenu;
        _userPanel.Controls.Add(_btnNotifications);
        _userPanel.Controls.Add(_btnProfileAvatar);
        headerRow.Controls.Add(_userPanel, 1, 0);

        _pnlNoAccess = new Panel
        {
            Height = 72,
            Dock = DockStyle.Top,
            BackColor = Color.FromArgb(241, 245, 249),
            Margin = new Padding(0, 0, 0, 10),
            Visible = false
        };
        _lblNoAccess = new Label
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(12, 8, 12, 8),
            ForeColor = Color.FromArgb(71, 85, 105),
            TextAlign = ContentAlignment.MiddleLeft
        };
        _pnlNoAccess.Controls.Add(_lblNoAccess);

        _pnlLeaveNudge = new Panel
        {
            Height = 64,
            Dock = DockStyle.Top,
            BackColor = Color.FromArgb(255, 251, 235),
            Margin = new Padding(0, 0, 0, 10),
            Visible = false
        };
        _pnlLeaveNudge.Paint += (s, e) =>
        {
            using var pen = new Pen(Color.FromArgb(253, 230, 138));
            e.Graphics.DrawRectangle(pen, 0, 0, _pnlLeaveNudge.Width - 1, _pnlLeaveNudge.Height - 1);
        };
        _btnDelegateDuty = new Button
        {
            Dock = DockStyle.Right,
            Width = 140,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(217, 119, 6),
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            Cursor = Cursors.Hand,
            UseVisualStyleBackColor = false,
            Text = Loc.T("portal.leaveNudge.action")
        };
        _btnDelegateDuty.FlatAppearance.BorderSize = 0;
        _btnDelegateDuty.Click += (s, e) => OnDelegateDutyClicked();
        _lblLeaveNudge = new Label
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(12, 6, 8, 6),
            ForeColor = Color.FromArgb(146, 64, 14),
            TextAlign = ContentAlignment.MiddleLeft
        };
        _pnlLeaveNudge.Controls.Add(_lblLeaveNudge);
        _pnlLeaveNudge.Controls.Add(_btnDelegateDuty);

        _lblSubheader = new Label
        {
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular),
            ForeColor = Color.FromArgb(100, 116, 139),
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 16)
        };

        // Module Buttons wired to ModuleRegistry with Office Paper theme manager accents
        var btnScheduler = CreateModuleButton(
            () => Loc.T("module.schedule.name"),
            () => Loc.T("module.schedule.desc"),
            Color.FromArgb(0xF3, 0xA4, 0x47), // Paper Accent 2 - Warm Amber
            () => LaunchModule(ModuleRegistry.ScheduleManager, ManagerKeys.Schedule), ManagerKeys.Schedule);

        var btnProject = CreateModuleButton(
            () => Loc.T("module.project.name"),
            () => Loc.T("module.project.desc"),
            Color.FromArgb(0xA5, 0xB5, 0x92), // Paper Accent 1 - Sage Green
            () => LaunchModule(ModuleRegistry.ProjectManager, ManagerKeys.Project), ManagerKeys.Project);

        var btnStaff = CreateModuleButton(
            () => Loc.T("module.staff.name"),
            () => Loc.T("module.staff.desc"),
            Color.FromArgb(0x80, 0x9E, 0xC2), // Paper Accent 6 - Steel Blue
            () => LaunchModule(ModuleRegistry.StaffManager, ManagerKeys.Staff), ManagerKeys.Staff);

        var btnVehicle = CreateModuleButton(
            () => Loc.T("module.vehicle.name"),
            () => Loc.T("module.vehicle.desc"),
            Color.FromArgb(0xE7, 0xBC, 0x29), // Paper Accent 3 - Mustard Gold
            () => LaunchModule(ModuleRegistry.VehicleManager, ManagerKeys.Vehicle), ManagerKeys.Vehicle);

        var btnCompany = CreateModuleButton(
            () => Loc.T("module.company.name"),
            () => Loc.T("module.company.desc"),
            Color.FromArgb(0x6F, 0xB3, 0xA8), // Teal accent
            () => LaunchModule(ModuleRegistry.CompanyManager, ManagerKeys.Company), ManagerKeys.Company);

        var btnClaim = CreateModuleButton(
            () => Loc.T("module.claim.name"),
            () => Loc.T("module.claim.desc"),
            Color.FromArgb(156, 133, 192), // Paper Accent 5 - Muted Lavender (#9C85C0)
            () => LaunchModule(ModuleRegistry.ClaimManager, ManagerKeys.Claim), ManagerKeys.Claim);

        var btnInventory = CreateModuleButton(
            () => Loc.T("module.inventory.name"),
            () => Loc.T("module.inventory.desc"),
            Color.FromArgb(0x8A, 0x99, 0x5B), // Paper Dark 2 - Dark Olive
            () => LaunchModule(ModuleRegistry.InventoryManager, ManagerKeys.Inventory), ManagerKeys.Inventory);

        // Preview-only shells for the future accounting managers (not in ModuleRegistry/Router yet).
        var btnFinance = CreateModuleButton(
            () => Loc.T("module.finance.name"),
            () => Loc.T("module.finance.desc"),
            Color.FromArgb(0x6E, 0x9E, 0x8F), // Muted sage-teal
            () => LaunchPreviewModule(ModuleRegistry.FinanceManager, "portal.preview.finance.body", "module.finance.name"), PreviewFinanceKey);

        var btnLedger = CreateModuleButton(
            () => Loc.T("module.ledger.name"),
            () => Loc.T("module.ledger.desc"),
            Color.FromArgb(0x7A, 0x88, 0xA8), // Muted slate-blue
            () => LaunchPreviewModule(ModuleRegistry.LedgerManager, "portal.preview.ledger.body", "module.ledger.name"), PreviewLedgerKey);

        // Utility action row: bug reporting (+ Debug-only inbox)
        var actionRow = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 4, 0, 0)
        };

        _btnReportBug = CreateUtilityButton(string.Empty);
        _btnReportBug.Click += (s, e) => OpenBugReportDialog();
        actionRow.Controls.Add(_btnReportBug);

        _toolsMenu = new ContextMenuStrip { ShowImageMargin = false, Font = new Font("Segoe UI", 9f, FontStyle.Regular) };
        _miDictionary = new ToolStripMenuItem();
        _miDictionary.Click += (s, e) => OpenCollectiveDictionaryDialog();
        _toolsMenu.Items.Add(_miDictionary);

        _miEditTemplate = new ToolStripMenuItem();
        _miEditTemplate.Click += (s, e) =>
        {
            _editTemplateMode = !_editTemplateMode;
            UpdateEditTemplateVisuals();
        };
        _toolsMenu.Items.Add(_miEditTemplate);

#if !DEBUG
        _miResetTemplates = new ToolStripMenuItem { Enabled = PortalRouter.HasAnyCustomTemplates() };
        _miResetTemplates.Click += (s, e) => ResetTemplatesClicked();
        _toolsMenu.Items.Add(_miResetTemplates);
#endif
#if DEBUG
        _toolsMenu.Items.Add(new ToolStripSeparator());
        _miBugInbox = new ToolStripMenuItem();
        _miBugInbox.Click += async (s, e) =>
        {
            if (!EnsureDebugAdmin()) return;
            using (var inbox = new BugReportInboxDialog())
            {
                inbox.ShowDialog(this);
            }
            await RefreshBugInboxCountAsync();
        };
        _toolsMenu.Items.Add(_miBugInbox);

        _miOfficeManager = new ToolStripMenuItem("Office Manager");
        _miOfficeManager.Click += (s, e) => ShowOfficeManagerDialog();
        _toolsMenu.Items.Add(_miOfficeManager);
#endif

        _btnTools = CreateUtilityButton(string.Empty);
        _btnTools.Margin = new Padding(8, 0, 0, 0);
        _btnTools.Click += (s, e) => _toolsMenu.Show(_btnTools, new Point(0, _btnTools.Height));
        actionRow.Controls.Add(_btnTools);

        // Footer: Runtime Status
        _lblFooter = new Label
        {
            Font = new Font("Segoe UI", 7.5f, FontStyle.Regular),
            ForeColor = Color.FromArgb(148, 163, 184),
            AutoSize = true,
            Margin = new Padding(0, 10, 0, 0)
        };

        layout.Controls.Add(headerRow);
        layout.Controls.Add(_lblSubheader);

        _searchBar = new PortalSearchBar { Margin = new Padding(0, 0, 0, 12) };
        WireSearchBar();
        layout.Controls.Add(_searchBar);
        layout.Controls.Add(_pnlNoAccess);
        layout.Controls.Add(_pnlLeaveNudge);
        _modulesHost = new TableLayoutPanel
        {
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0),
            Padding = new Padding(0)
        };
        _modulesHost.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.Controls.Add(_modulesHost);
        layout.Controls.Add(actionRow);

        // Footer row: [runtime status] ............ [Language: ComboBox]
        var footerRow = new TableLayoutPanel
        {
            ColumnCount = 2,
            RowCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
            Padding = new Padding(0)
        };
        footerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footerRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _lblFooter.Anchor = AnchorStyles.Left;
        footerRow.Controls.Add(_lblFooter, 0, 0);
        footerRow.Controls.Add(languagePanel, 1, 0);
        layout.Controls.Add(footerRow);

        Controls.Add(layout);
    }

    // =========================================================================
    // LANGUAGE
    // =========================================================================
    private void OnLanguageComboChanged()
    {
        if (_suppressLanguageEvent) return;
        int index = _cmbLanguage.SelectedIndex;
        if (index < 0 || index >= AppLanguageInfo.All.Count) return;

        Loc.SetLanguage(AppLanguageInfo.All[index]);
        ApplyLanguage();
    }

    /// <summary>Language changed by another process / add-in (raised on a thread-pool thread by the prefs watcher).</summary>
    private void OnLocLanguageChanged()
    {
        try
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (InvokeRequired) BeginInvoke(new Action(OnExternalLanguageChanged));
            // Same-thread changes come from the ComboBox, which already calls ApplyLanguage().
        }
        catch { }
    }

    private void OnExternalLanguageChanged()
    {
        if (IsDisposed) return;
        if (Form.ActiveForm == this)
        {
            ApplyLanguage();
        }
        else
        {
            // Defer resizing/re-layout until Portal is focused again;
            // touching MinimumSize/ClientSize on a background WinForms window triggers Windows focus-steal.
            _languageRefreshPending = true;
        }
    }

    private void SyncLanguageComboSelection()
    {
        int index = AppLanguageInfo.IndexOf(Loc.CurrentLanguage);
        if (_cmbLanguage.SelectedIndex == index) return;
        _suppressLanguageEvent = true;
        try { _cmbLanguage.SelectedIndex = index; }
        finally { _suppressLanguageEvent = false; }
    }

    private void ApplyLanguage()
    {
        if (IsDisposed) return;
        _languageRefreshPending = false;
        SuspendLayout();
        try
        {
            Text = BuildWindowTitle();
            _lblHeader.Text = Loc.T("portal.header");
            _lblHeader.Tag = "ui::portal.header";
#if !DEBUG
            if (_lblNewBadge != null) _lblNewBadge.Text = Loc.T("portal.versionNew");
            if (_lblNewBadge != null && _newBadgeToolTip != null)
            {
                _newBadgeToolTip.ToolTipTitle = Loc.T("portal.versionNew.tooltipTitle", _currentVersion);
                string details = string.IsNullOrWhiteSpace(_releaseNotesText)
                    ? Loc.T("portal.versionNew.tooltipEmpty", _currentVersion)
                    : _releaseNotesText;
                _newBadgeToolTip.SetToolTip(_lblNewBadge, details);
            }
#endif
            _lblLanguage.Text = Loc.T("language.label");
            _lblLanguage.Tag = "ui::language.label";
            SyncLanguageComboSelection();
            ApplyLeaveNudgeText();

            _btnReportBug.Text = Loc.T("portal.reportBug");
            _btnReportBug.Tag = "ui::portal.reportBug";
            _btnTools.Text = Loc.T("portal.tools") + " ▾";
            _btnTools.Tag = "ui::portal.tools";
            _miDictionary.Text = Loc.T("portal.dictionary");
            _searchBar?.ApplyLanguage();
            if (_searchDropdown is { Visible: true } && _searchBar != null) RefreshSearchDropdownLanguage();
#if DEBUG
            UpdateBugInboxText();
#else
            if (_miResetTemplates != null)
                _miResetTemplates.Text = Loc.T("portal.resetTemplates");
#endif
            _lblFooter.Text = Loc.T("portal.footer", Environment.Version.Major, FolderRegistry.SKSB_App.GetPath());

            foreach (var card in _moduleCards) card.Button.Invalidate();
            UpdateBellVisuals();
            RefreshAuthUi(fit: false);
        }
        finally
        {
            ResumeLayout(true);
        }

        // Updates _lblSubheader + _btnEditTemplate and refits the window when the handle exists.
        UpdateEditTemplateVisuals();
        if (IsHandleCreated) EnsureModuleButtonWidths();
        if (_layout != null && IsHandleCreated) FitClientSizeToLayout();
    }

    /// <summary>Widens the painted module cards so longer translated titles / subtitles never clip.</summary>
    private void EnsureModuleButtonWidths()
    {
        if (_moduleCards.Count == 0 || !IsHandleCreated) return;
        try
        {
            float scale = DeviceDpi / 96f;
            int baseHeight = (int)Math.Round(ModuleButtonBaseHeight * scale);
            int required = (int)Math.Round(ModuleButtonBaseWidth * scale);

            using var g = CreateGraphics();
            using var titleFont = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            using var subFont = new Font("Segoe UI", 8.5f, FontStyle.Regular);
            foreach (var card in _moduleCards)
            {
                if (!card.Button.Visible) continue;
                int barWidth = Math.Max(4, (int)Math.Round(6f * scale));
                float textX = barWidth + (12f * scale);
                float titleW = g.MeasureString(card.GetTitle(), titleFont).Width;
                float subW = g.MeasureString(card.GetSubtitle(), subFont).Width;
                float badgeW = 0f;
                var badges = GetCardBadges(card.ManagerKey, AuthContext.GetAccess(card.ManagerKey), includeTierBadge: false);
                using var badgeFont = new Font("Segoe UI", 7.5f, FontStyle.Bold);
                float launchW = g.MeasureString(Loc.T("portal.launchingBadge"), badgeFont).Width + (12f * scale);
                float openW = g.MeasureString(Loc.T("portal.openBadge"), badgeFont).Width + (12f * scale) + (10f * scale);
                badgeW = Math.Max(launchW, openW) + (20f * scale);
                foreach (var b in badges) badgeW += g.MeasureString(b.Text, badgeFont).Width + (12f * scale) + (6f * scale);
                int needed = (int)Math.Ceiling(textX + Math.Max(titleW, subW) + (16f * scale) + badgeW);
                required = Math.Max(required, needed);
            }

            foreach (var card in _moduleCards)
            {
                if (card.Button.Width != required) card.Button.Width = required;
                if (card.Button.Height != baseHeight) card.Button.Height = baseHeight;
            }
            if (_searchBar != null)
            {
                int gridW = (required * 2) + (int)Math.Round(ModuleGridColGap * scale);
                if (_searchBar.Width != gridW) _searchBar.Width = gridW;
                int searchH = (int)Math.Round(SearchBarBaseHeight * scale);
                if (_searchBar.Height != searchH) _searchBar.Height = searchH;
            }
        }
        catch { }
    }

    // =========================================================================
    // AUTHENTICATION
    // =========================================================================
    /// <summary>
    /// Pre-Portal login gate: resolves an accepted session (auto-login, offline cache, or login dialog) BEFORE
    /// <see cref="PortalForm"/> is created/shown. Returns null when Portal must exit without appearing.
    /// </summary>
    public static PortalInitialAuth? ResolveInitialSession(bool isBackground = false)
    {
        Loc.ReloadFromPreferences();
        AuthSessionSnapshot? session = null;
        bool online = ServerEnvironment.PingServer(out _);
        if (isBackground)
        {
            // Silent startup: never show dialogs or exit. Full session if daily auth is valid, else Soft Login,
            // else Unauthenticated Tray Idle (session == null).
            string bgMachine = MachineIdentity.GetMachineGuid();
            if (online)
            {
                try
                {
                    session = AuthRepository.TryAutoLoginForCurrentMachine();
                    if (session != null && AuthRepository.NeedsPasswordChange(session.UserId)) session = null;
                    session ??= AuthRepository.TryResolveSoftLoginForCurrentMachine();
                    string? bgBound = null;
                    try
                    {
                        var binding = AuthRepository.GetDeviceBinding(bgMachine);
                        if (binding != null) bgBound = AuthRepository.GetUserById(binding.DefaultUserId)?.Username;
                    }
                    catch { }
                    return new PortalInitialAuth(session, true, bgBound);
                }
                catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
                {
                    online = false;
                    session = null;
                }
            }
            session = AuthSessionStore.LoadOfflineCache(bgMachine);
            if (session != null) session.IsSoftLogin = true;
            return new PortalInitialAuth(session, false, null);
        }
        if (!online && ServerEnvironment.IsUpdateRequired)
        {
            bool launched = ClientVersionGuard.ShowUpdateDialog(ClientVersionGuard.GetLocalVersion(), ServerEnvironment.RequiredVersion, isRequired: true, fromManualCheck: false);
            if (launched) return null;
        }
        string machine = MachineIdentity.GetMachineGuid();
        string? defaultBound = null;

        if (online)
        {
            try
            {
                session = AuthRepository.TryAutoLoginForCurrentMachine();
                if (session != null && AuthRepository.NeedsPasswordChange(session.UserId)
                    && !ShowForcedPasswordChange(session.UserId)) return null;
                var binding = AuthRepository.GetDeviceBinding(machine);
                if (binding != null)
                    defaultBound = AuthRepository.GetUserById(binding.DefaultUserId)?.Username;
                if (session == null)
                {
                    bool unbound = binding == null;
                    session = ShowGateLogin(unbound, out bool mustChange,
                        initialUsername: defaultBound ?? AuthSessionStore.LoadLastUsername());
                    if (session == null) return null;
                    if (mustChange && !ShowForcedPasswordChange(session.UserId)) return null;
                    if (unbound && !session.IsAdmin)
                        defaultBound = AuthRepository.GetDeviceBinding(machine) != null ? session.Username : null;
                }
            }
            catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex))
            {
                online = false;
                session = null;
            }
        }

        if (!online)
        {
            session = AuthSessionStore.LoadOfflineCache(machine);
            if (session == null)
            {
                if (ServerEnvironment.SimulateOffline)
                {
                    MessageBox.Show(Loc.T("portal.user.noAccessOffline"), Loc.T("portal.header"),
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                else
                {
                    var (diagTitle, diagBody) = NetworkDiagnostics.FormatLocalized();
                    MessageBox.Show($"{diagBody}\n\n{Loc.T("portal.user.noAccessOfflineNote")}", diagTitle,
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return null;
            }
        }
        return new PortalInitialAuth(session!, online, defaultBound);
    }

    /// <summary>Shows the ownerless login dialog; returns the authenticated session or null if cancelled.</summary>
    private static AuthSessionSnapshot? ShowGateLogin(bool canRemember, out bool mustChangePassword, string? initialUsername = null)
    {
        using var dlg = new AuthLoginDialog(canRememberOnThisPc: canRemember, initialUsername: initialUsername)
        {
            StartPosition = FormStartPosition.CenterScreen,
            ShowInTaskbar = true,
            TopMost = true
        };
        mustChangePassword = false;
        if (dlg.ShowDialog() != DialogResult.OK || dlg.AuthenticatedSession == null) return null;
        mustChangePassword = dlg.MustChangePassword;
        return dlg.AuthenticatedSession;
    }

    private static bool ShowForcedPasswordChange(int userId)
    {
        using var dlg = new ChangePasswordDialog(userId, forced: true)
        {
            StartPosition = FormStartPosition.CenterScreen,
            ShowInTaskbar = true,
            TopMost = true
        };
        return dlg.ShowDialog() == DialogResult.OK;
    }

    private void ApplySession(AuthSessionSnapshot? session, bool isOnline)
    {
        _isOnlineSession = isOnline;
        if (session != null && !isOnline) session.IsOfflineSession = true;
        bool soft = session is { IsSoftLogin: true };
        // Soft Login is never persisted (SetCurrentSession also wipes auth_session.dat); null clears it too.
        AuthContext.SetCurrentSession(session, persistToDisk: !soft);
#if DEBUG
        if (!AuthContext.IsAdmin)
        {
            try { _officeManagerDialog?.Close(); } catch { }
        }
#endif

        if (isOnline && session != null && !soft && !session.IsAdmin && !session.IsSwitchedUser)
        {
            try { AuthSessionStore.SaveOfflineCache(session); } catch { }
        }
        ReplaceAvatarImage(session != null && !soft ? AvatarHelper.LoadLocalAvatar(session.Username) : null);
        if (isOnline && session != null && !soft)
        {
            int uid = session.UserId;
            string uname = session.Username;
            StartReferenceSelfieSync(session);
            _ = Task.Run(() =>
            {
                try { TemplateSyncService.SyncDownForUser(uid, uname); } catch { }
            }).ContinueWith(_ =>
            {
#if !DEBUG
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                        BeginInvoke(new Action(() =>
                        {
                            if (_miResetTemplates != null) _miResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
                        }));
                }
                catch { }
#endif
            });
        }
#if !DEBUG
        if (_miResetTemplates != null) _miResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
#endif
        SwitchNotificationUser(session, isOnline);
        RefreshAuthUi();
        RefreshLeaveNudgeAsync();
        UpdateTrayVisuals();
        RebuildTrayMenu();
    }

    // =========================================================================
    // LEAVE DELEGATION NUDGE
    // =========================================================================
    private void ApplyLeaveNudgeText()
    {
        if (_pnlLeaveNudge == null) return;
        _btnDelegateDuty.Text = Loc.T("portal.leaveNudge.action");
        var leave = _uncoveredLeave;
        if (leave == null) return;
        string Fmt(DateOnly d) => d.ToDateTime(TimeOnly.MinValue).ToString("ddd d MMM", System.Globalization.CultureInfo.CurrentCulture);
        string range = leave.StartDate == leave.EndDate ? Fmt(leave.StartDate) : $"{Fmt(leave.StartDate)} – {Fmt(leave.EndDate)}";
        _lblLeaveNudge.Text = Loc.T("portal.leaveNudge.banner", range);
    }

    private void SetLeaveNudge(UncoveredLeaveSummary? leave)
    {
        _uncoveredLeave = leave;
        bool show = leave != null;
        bool changed = _pnlLeaveNudge.Visible != show;
        if (show) ApplyLeaveNudgeText();
        _pnlLeaveNudge.Visible = show;
        if (changed && IsHandleCreated) FitClientSizeToLayout();
    }

    private void RefreshLeaveNudgeAsync()
    {
        var session = AuthContext.CurrentSession;
        if (IsDisposed || _pnlLeaveNudge == null) return;
        int version = Interlocked.Increment(ref _leaveNudgeVersion);
        if (!_isOnlineSession || session == null || session.IsOfflineSession || session.IsSoftLogin || session.StaffId == null)
        {
            SetLeaveNudge(null);
            return;
        }
        int uid = session.UserId;
        long staffId = session.StaffId.Value;
        _ = Task.Run(() =>
        {
            UncoveredLeaveSummary? result = null;
            try { result = AuthRepository.GetUncoveredLeaveSummary(uid, staffId); } catch { }
            try
            {
                if (!IsDisposed && IsHandleCreated)
                    BeginInvoke(new Action(() =>
                    {
                        if (IsDisposed || version != _leaveNudgeVersion || AuthContext.CurrentSession?.UserId != uid) return;
                        SetLeaveNudge(result);
                    }));
            }
            catch { }
        });
    }

    private void OnDelegateDutyClicked()
    {
        var cur = AuthContext.CurrentSession;
        var leave = _uncoveredLeave;
        if (cur == null || leave == null || !_isOnlineSession || cur.IsOfflineSession) return;
        string reason = string.IsNullOrWhiteSpace(leave.PrimaryLeaveType) ? "Leave coverage" : $"{leave.PrimaryLeaveType} coverage";
        using (var dlg = new SelfDelegationDialog(cur, leave.StartDate, leave.EndDate, reason))
            dlg.ShowDialog(this);
        RefreshLeaveNudgeAsync();
    }

    // =========================================================================
    // NOTIFICATION PREFERENCES
    // =========================================================================
    private void LoadNotificationPrefsAsync(int uid)
    {
        _ = Task.Run(() =>
        {
            UserNotificationPreferences prefs;
            try { prefs = NotificationsRepository.GetPreferences(uid); }
            catch { return; }
            try
            {
                if (!IsDisposed && IsHandleCreated)
                    BeginInvoke(new Action(() =>
                    {
                        if (IsDisposed || _notificationUserId != uid) return;
                        _notificationPrefs = prefs;
                        NotificationAudio.SetMuted(!prefs.SoundEnabled);
                    }));
            }
            catch { }
        });
    }

    private void SaveNotificationPrefsAsync(UserNotificationPreferences prefs, bool showError)
    {
        _ = Task.Run(() =>
        {
            try { NotificationsRepository.SavePreferences(prefs); }
            catch
            {
                if (!showError) return;
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                        BeginInvoke(new Action(() =>
                        {
                            if (IsDisposed) return;
                            MessageBox.Show(this, Loc.T("notifications.settings.saveFailed"), Loc.T("notifications.settings.title"),
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }));
                }
                catch { }
            }
        });
    }

    private void OpenNotificationSettings()
    {
        var cur = AuthContext.CurrentSession;
        if (cur == null || !_isOnlineSession || cur.IsOfflineSession) return;
        var current = _notificationPrefs.Clone();
        current.UserId = cur.UserId;
        using var dlg = new NotificationSettingsDialog(current);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var result = dlg.Result;
        result.UserId = cur.UserId;
        _notificationPrefs = result;
        NotificationAudio.SetMuted(!result.SoundEnabled);
        SaveNotificationPrefsAsync(result, showError: true);
    }

    private void ToggleNotificationSound(bool muted)
    {
        NotificationAudio.SetMuted(muted);
        var cur = AuthContext.CurrentSession;
        if (cur == null || !_isOnlineSession || cur.IsOfflineSession) return;
        _notificationPrefs.UserId = cur.UserId;
        _notificationPrefs.SoundEnabled = !muted;
        SaveNotificationPrefsAsync(_notificationPrefs.Clone(), showError: false);
    }

    // =========================================================================
    // NOTIFICATIONS
    // =========================================================================
    private void SwitchNotificationUser(AuthSessionSnapshot? session, bool isOnline)
    {
        int uid = session?.UserId ?? 0;
        if (uid != _notificationUserId)
        {
            DisposeNotificationListener();
            _notificationUserId = uid;
            _notificationSnapshot = new NotificationSnapshot();
            _notificationPrefs = new UserNotificationPreferences(); // UserId stays 0 until loaded from the server
            try { _notificationFlyout?.Close(); } catch { }
            UpdateBellVisuals();
            if (uid > 0 && isOnline) LoadNotificationPrefsAsync(uid);
        }
        else if (uid > 0 && isOnline && _notificationPrefs.UserId != uid) LoadNotificationPrefsAsync(uid);
        if (uid > 0 && isOnline && _notificationListener == null)
        {
            var listener = new NotificationListener(uid);
            listener.SignalReceived += OnNotificationSignal;
            _notificationListener = listener;
            listener.Start();
        }
        else if (!isOnline) DisposeNotificationListener();
        if (uid > 0 && IsHandleCreated) RefreshNotificationsInBackground();
    }

    private void DisposeNotificationListener()
    {
        var l = _notificationListener;
        _notificationListener = null;
        if (l == null) return;
        l.SignalReceived -= OnNotificationSignal;
        l.Dispose();
    }

    private void OnNotificationSignal()
    {
        try
        {
            if (!IsDisposed && IsHandleCreated) BeginInvoke(new Action(RefreshNotificationsInBackground));
        }
        catch { }
    }

    private void StartNotificationPolling()
    {
        if (_notificationPollTimer != null) return;
        _notificationPollTimer = new System.Windows.Forms.Timer { Interval = 45000 };
        _notificationPollTimer.Tick += (s, e) =>
        {
            _notificationPollTick++;
            RefreshNotificationsInBackground();
        };
        _notificationPollTimer.Start();
        RefreshNotificationsInBackground();
    }

    private void RefreshNotificationsInBackground()
    {
        var session = AuthContext.CurrentSession;
        if (IsSessionExpiredForToday(session))
        {
            TriggerDailyAutoLogout(portalWasOpen: Visible);
            return;
        }
        if (IsDisposed || !IsHandleCreated) return;
        if (Interlocked.Exchange(ref _notificationRefreshBusy, 1) != 0) return;
        _lastNotificationRefreshUtc = DateTime.UtcNow;
        int uid = session?.UserId ?? 0; // 0 = Unauthenticated Tray Idle: update checks only
        bool online = _isOnlineSession;
        bool canReplaceSession = session == null || session.IsSoftLogin;
        bool visibleNow = Visible;
#if !DEBUG
        bool checkVersion = online && (_versionCheckResult == null || _versionCheckResult.LatestVersion == null || _notificationPollTick % 6 == 0);
        const bool includeDebug = false;
#else
        bool fetchLatestVersion = online && (_debugLatestReleaseVersion == null || _notificationPollTick % 10 == 0);
        const bool includeDebug = true;
#endif
        _ = Task.Run(() =>
        {
            NotificationSnapshot snap;
            AuthSessionSnapshot? refreshedSession = null;
            List<UserNotification> pushable = new();
#if DEBUG
            int? openBugCount = null;
#endif
            if (!online)
            {
                // Booted offline: try to reconnect and upgrade to an online session.
                try
                {
                    if (ServerEnvironment.PingServer(out _))
                    {
                        var reconnected = AuthRepository.TryAutoLoginForCurrentMachine();
                        if (reconnected != null && AuthRepository.NeedsPasswordChange(reconnected.UserId)) reconnected = null;
                        if (reconnected == null && (canReplaceSession || !visibleNow))
                            reconnected = AuthRepository.TryResolveSoftLoginForCurrentMachine();
                        if (reconnected != null || canReplaceSession)
                        {
                            try
                            {
                                if (!IsDisposed && IsHandleCreated)
                                {
                                    BeginInvoke(new Action(() =>
                                    {
                                        Interlocked.Exchange(ref _notificationRefreshBusy, 0);
                                        if (IsDisposed) return;
                                        if (reconnected != null) ApplySession(reconnected, isOnline: true);
                                        else _isOnlineSession = true; // still unauthenticated: let update checks run
                                    }));
                                    return;
                                }
                            }
                            catch { }
                        }
                    }
                }
                catch { }
            }
            try
            {
                if (online && uid <= 0) snap = new NotificationSnapshot();
                else if (online)
                {
                    if (session is { IsSoftLogin: false, IsOfflineSession: false })
                    {
                        try
                        {
                            var refreshed = AuthRepository.RefreshSessionAccess(session);
                            if (refreshed != null && AuthRepository.HasSessionAccessChanged(session, refreshed))
                                refreshedSession = refreshed;
                        }
                        catch { }
                    }
                    string? latestVer = null;
#if DEBUG
                    if (fetchLatestVersion)
                    {
                        try { _debugLatestReleaseVersion = ClientVersionGuard.FetchRemoteLatestVersion() ?? _debugLatestReleaseVersion ?? ""; } catch { }
                    }
                    latestVer = _debugLatestReleaseVersion;
#endif
                    // Server throttles to once per 15 min (and once per new day) across all clients.
                    try
                    {
                        NotificationsRepository.EvaluateServerNotifications(scope: "all", force: false, minIntervalSeconds: 900,
                            includeDebug: includeDebug, latestReleaseVersion: latestVer);
                    }
                    catch { }
                    try { NotificationsRepository.EvaluateClaimErpSyncNotification(); } catch { }
                    try { NotificationsRepository.EvaluateWorkerRequestsNotification(); } catch { }
                    try { NotificationsRepository.EvaluateScheduleMissingNotification(); } catch { }
                    snap = NotificationsRepository.FetchUnresolved(uid);
                    if (!snap.IsOffline)
                    {
                        pushable = snap.Items.Where(i => !i.IsLocalVirtual && i.ShouldPush).ToList();
                        // Persist push state before showing anything so a crash/restart never re-pushes today.
                        if (pushable.Count > 0)
                        {
                            try { NotificationsRepository.MarkPushed(uid, pushable.Select(i => i.NotificationId)); } catch { }
                        }
                    }
#if DEBUG
                    try { openBugCount = BugReportRepository.GetOpenBugCount(); } catch { }
#endif
                }
                else snap = new NotificationSnapshot { IsOffline = true };
            }
            catch (Exception ex)
            {
                snap = new NotificationSnapshot { IsOffline = true, ErrorMessage = ex.Message };
            }
#if !DEBUG
            if (checkVersion)
            {
                try
                {
                    var vr = ClientVersionGuard.CheckForOnlineTransition();
                    _versionCheckResult = vr;
                    if (vr.Status != VersionGateStatus.UpToDate)
                    {
                        string target = vr.LatestVersion ?? vr.MinCompatibleVersion ?? "";
                        if (ClientVersionGuard.IsAutoUpdateSilentlyEnabled() && !ClientVersionGuard.HasVisibleExcelWindows())
                        {
                            bool recent = string.Equals(_lastSilentUpdateLaunchVersion, target, StringComparison.OrdinalIgnoreCase)
                                && DateTime.UtcNow - _lastSilentUpdateLaunchUtc < TimeSpan.FromMinutes(10);
                            if (!recent)
                            {
                                _lastSilentUpdateLaunchVersion = target;
                                _lastSilentUpdateLaunchUtc = DateTime.UtcNow;
                                ClientVersionGuard.TryLaunchUpdater(out _, silent: true);
                            }
                        }
                        else if (!IsDisposed && IsHandleCreated)
                        {
                            BeginInvoke(new Action(() =>
                            {
                                if (!IsDisposed) ShowUpdateAvailablePrompt(vr, fromManualCheck: false);
                            }));
                        }
                    }
                }
                catch { }
            }
#endif
            try
            {
                if (!IsDisposed && IsHandleCreated)
                    BeginInvoke(new Action(() =>
                    {
                        Interlocked.Exchange(ref _notificationRefreshBusy, 0);
#if DEBUG
                        if (openBugCount.HasValue && !IsDisposed)
                        {
                            _openBugCount = openBugCount.Value;
                            UpdateBugInboxText();
                        }
#endif
                        if (!IsDisposed && refreshedSession != null && AuthContext.CurrentSession?.UserId == uid)
                        {
                            AuthContext.SetCurrentSession(refreshedSession, persistToDisk: true);
                            if (!refreshedSession.IsAdmin && !refreshedSession.IsSwitchedUser)
                            {
                                try { AuthSessionStore.SaveOfflineCache(refreshedSession); } catch { }
                            }
                            RefreshAuthUi(fit: false);
                        }
                        ApplyNotificationSnapshot(uid, snap, pushable);
                    }));
                else Interlocked.Exchange(ref _notificationRefreshBusy, 0);
            }
            catch { Interlocked.Exchange(ref _notificationRefreshBusy, 0); }
        });
    }

    /// <summary>Applies a fetched snapshot; <paramref name="pushable"/> (server-computed <c>should_push</c>, already marked pushed) drives sound + toast.</summary>
    private void ApplyNotificationSnapshot(int uid, NotificationSnapshot snap, List<UserNotification> pushable)
    {
        if (IsDisposed || AuthContext.CurrentSession?.UserId != uid) return;

        if (!snap.IsOffline)
        {
            var db = snap.Items.Where(i => !i.IsLocalVirtual).ToList();
            foreach (var prev in _notificationSnapshot.Items.Where(p => !p.IsLocalVirtual && p.NotificationId > 0).ToList())
            {
                if (!db.Any(d => d.NotificationId == prev.NotificationId))
                    WindowsToastService.RemoveNotification(prev.NotificationId);
            }
            // Bell count / flyout items are never filtered; only sound + toast respect preferences.
            var eligible = pushable.Where(i => !_notificationPrefs.IsCategoryMuted(i.Category)).ToList();
            bool inQuiet = _notificationPrefs.QuietHoursEnabled && _notificationPrefs.IsInQuietHours(DateTime.Now.TimeOfDay);
            if (eligible.Count > 0 && !inQuiet)
            {
                if (_notificationPrefs.SoundEnabled)
                    NotificationAudio.Play(eligible.Any(i => i.IsUrgent));
                if (_notificationPrefs.ToastEnabled && !IsPortalFocused())
                {
                    var newest = eligible
                        .OrderBy(i => i.IsUrgent ? 0 : 1)
                        .ThenByDescending(i => i.UpdatedAt)
                        .First();
                    WindowsToastService.ShowNotification(newest, extraCount: eligible.Count - 1, _trayNotifyIcon);
                }
            }
        }

        MergeLocalUpdateNotification(snap);
        _notificationSnapshot = snap;
        UpdateBellVisuals();
        _notificationFlyout?.UpdateItems(snap);
    }

#if DEBUG
    /// <summary>Forces a server-side Debug evaluation (bugs / dictionary / outdated PCs) then refreshes, so resolved items disappear immediately.</summary>
    private void ForceDebugNotificationEvaluation()
    {
        string? latest = _debugLatestReleaseVersion;
        _ = Task.Run(() =>
        {
            try
            {
                NotificationsRepository.EvaluateServerNotifications(scope: "debug", force: true, includeDebug: true,
                    latestReleaseVersion: latest);
            }
            catch { }
            try
            {
                if (!IsDisposed && IsHandleCreated)
                    BeginInvoke(new Action(() => { _lastNotificationRefreshUtc = DateTime.MinValue; RefreshNotificationsInBackground(); }));
            }
            catch { }
        });
    }

    private async Task OpenBugInboxFromPortalAsync()
    {
        if (!RestoreFromTray()) return;
        if (!EnsureDebugAdmin()) return;
        using (var inbox = new BugReportInboxDialog()) inbox.ShowDialog(this);
        ForceDebugNotificationEvaluation();
        await RefreshBugInboxCountAsync();
    }

    private void OpenOfficeManagerFromPortal()
    {
        if (!RestoreFromTray()) return;
        ShowOfficeManagerDialog();
    }

    private void ShowOfficeManagerDialog()
    {
        if (!EnsureDebugAdmin()) return;
        if (_officeManagerDialog != null && !_officeManagerDialog.IsDisposed)
        {
            if (_officeManagerDialog.WindowState == FormWindowState.Minimized)
                _officeManagerDialog.WindowState = FormWindowState.Normal;
            _officeManagerDialog.BringToFront();
            _officeManagerDialog.Activate();
            PortalRouter.FocusWindow(_officeManagerDialog.Handle);
            return;
        }

        var dlg = new OfficeManagerDialog();
        if (_windowIcon != null) dlg.Icon = _windowIcon;
        dlg.FormClosed += (_, _) =>
        {
            if (ReferenceEquals(_officeManagerDialog, dlg)) _officeManagerDialog = null;
            if (!IsDisposed) ForceDebugNotificationEvaluation();
        };
        _officeManagerDialog = dlg;
        dlg.Show();
    }
#endif

    private void MergeLocalUpdateNotification(NotificationSnapshot snap)
    {
#if !DEBUG
        var r = _versionCheckResult;
        if (r == null || r.Status == VersionGateStatus.UpToDate) return;
        string latest = r.LatestVersion ?? r.MinCompatibleVersion ?? "latest";
        bool required = r.Status == VersionGateStatus.UpdateRequired;
        if (!required)
        {
            try { if (UserPreferences.Load().DismissedUpdateVersion == latest) return; } catch { }
        }
        var virt = new UserNotification
        {
            NotificationId = -1,
            UserId = AuthContext.CurrentSession?.UserId ?? 0,
            Category = NotificationCategories.AppUpdate,
            Priority = required ? NotificationPriority.Urgent : NotificationPriority.Normal,
            Cadence = required ? NotificationCadence.StickyUrgent : NotificationCadence.Daily,
            Title = Loc.T(required ? "notifications.update.requiredTitle" : "notifications.update.availableTitle", latest),
            Body = Loc.T(required ? "notifications.update.requiredBody" : "notifications.update.availableBody"),
            ActionType = NotificationActions.OpenUpdater,
            ActionPayload = latest,
            CreatedAt = DateTime.Now,
            UpdatedAt = DateTime.Now,
            IsLocalVirtual = true
        };
        snap.Items.Insert(0, virt);
        snap.UnresolvedCount++;
        if (required) snap.UrgentCount++;
#endif
    }

    private void ToggleNotificationFlyout(bool forceOpen = false)
    {
        if (IsDisposed) return;
        if (_notificationFlyout != null && !_notificationFlyout.IsDisposed)
        {
            _notificationFlyout.Close();
            if (!forceOpen) return;
        }
        // The flyout closes itself on Deactivate; ignore the click that deactivated it.
        if (!forceOpen && (DateTime.UtcNow - _flyoutClosedUtc).TotalMilliseconds < 250) return;

        Action<bool>? debugTest = null;
#if DEBUG
        debugTest = isUrgent =>
        {
            var s = AuthContext.CurrentSession;
            if (s == null) return;
            int uid = s.UserId;
            _ = Task.Run(() =>
            {
                try
                {
                    NotificationsRepository.CreateNotification(uid, NotificationCategories.General,
                        isUrgent ? NotificationPriority.Urgent : NotificationPriority.Normal,
                        isUrgent ? "Test Urgent Notification" : "Test Notification",
                        "Triggered from Portal Debug panel to verify badge, sound, LISTEN/NOTIFY, and toast.",
                        actionType: NotificationActions.None, cadence: NotificationCadence.Event);
                }
                catch { }
            });
        };
#endif
        var flyout = new NotificationFlyoutForm(_notificationSnapshot, HandleNotificationActivate,
            DismissNotification, ClearAllNotifications, debugTest,
            onOpenSettings: OpenNotificationSettings,
            isSoundMutedOverride: () => !_notificationPrefs.SoundEnabled || NotificationAudio.IsMuted,
            onToggleMute: ToggleNotificationSound);
        flyout.FormClosed += (s, e) =>
        {
            _flyoutClosedUtc = DateTime.UtcNow;
            if (ReferenceEquals(_notificationFlyout, s)) _notificationFlyout = null;
            (s as Form)?.Dispose();
        };
        _notificationFlyout = flyout;
        flyout.ShowAt(_btnNotifications.RectangleToScreen(_btnNotifications.ClientRectangle), this);
        RefreshNotificationsInBackground();
    }

    private void DismissNotification(UserNotification item)
    {
        // Sticky-urgent items stay until resolved at the source.
        if (item.IsSticky) return;
        if (!item.IsLocalVirtual && item.NotificationId > 0)
            WindowsToastService.RemoveNotification(item.NotificationId);
        if (item.IsLocalVirtual)
        {
            try
            {
                var prefs = UserPreferences.Load();
                prefs.DismissedUpdateVersion = item.ActionPayload;
                UserPreferences.Save(prefs);
            }
            catch { }
        }
        else
        {
            var session = AuthContext.CurrentSession;
            if (session != null)
            {
                int uid = session.UserId;
                long id = item.NotificationId;
                _ = Task.Run(() =>
                {
                    try { NotificationsRepository.Dismiss(id, uid); } catch { }
                    try { if (!IsDisposed && IsHandleCreated) BeginInvoke(new Action(() => { _lastNotificationRefreshUtc = DateTime.MinValue; RefreshNotificationsInBackground(); })); } catch { }
                });
            }
        }
        if (_notificationSnapshot.Items.Remove(item))
        {
            _notificationSnapshot.UnresolvedCount = Math.Max(0, _notificationSnapshot.UnresolvedCount - 1);
            if (item.IsUrgent) _notificationSnapshot.UrgentCount = Math.Max(0, _notificationSnapshot.UrgentCount - 1);
        }
        UpdateBellVisuals();
    }

    private void ClearAllNotifications()
    {
        var session = AuthContext.CurrentSession;
        if (session == null) return;
        int uid = session.UserId;
        WindowsToastService.ClearAll();
        foreach (var v in _notificationSnapshot.Items.Where(i => i.IsLocalVirtual && !i.IsSticky).ToList())
            DismissNotification(v);
        // Sticky-urgent items (DB or local) remain until resolved at the source.
        _notificationSnapshot = new NotificationSnapshot { Items = _notificationSnapshot.Items.Where(i => i.IsSticky).ToList() };
        _notificationSnapshot.UnresolvedCount = _notificationSnapshot.Items.Count;
        _notificationSnapshot.UrgentCount = _notificationSnapshot.Items.Count(i => i.IsUrgent);
        UpdateBellVisuals();
        _ = Task.Run(() =>
        {
            try { NotificationsRepository.MarkAllResolved(uid); } catch { }
            try { if (!IsDisposed && IsHandleCreated) BeginInvoke(new Action(() => { _lastNotificationRefreshUtc = DateTime.MinValue; RefreshNotificationsInBackground(); })); } catch { }
        });
    }

    private void HandleNotificationActivate(UserNotification item)
    {
        if (item.ActionType == NotificationActions.UpdateOraclePassword)
        {
            // Not dismissed upfront: the server resolves it once the password is saved.
            using var dlg = new OraclePasswordDialog(item.ActionPayload);
            if (dlg.ShowDialog(this) == DialogResult.OK)
                RefreshNotificationsInBackground();
            return;
        }
        if (!item.IsSticky) DismissNotification(item);
        if (item.ActionType == NotificationActions.OpenManager)
        {
            (TemplateAddInPair Pair, string Key)? target = (item.ActionPayload ?? string.Empty).Trim().ToLowerInvariant() switch
            {
                "schedule" => (ModuleRegistry.ScheduleManager, ManagerKeys.Schedule),
                "project" => (ModuleRegistry.ProjectManager, ManagerKeys.Project),
                "staff" => (ModuleRegistry.StaffManager, ManagerKeys.Staff),
                "vehicle" => (ModuleRegistry.VehicleManager, ManagerKeys.Vehicle),
                "claim" => (ModuleRegistry.ClaimManager, ManagerKeys.Claim),
                "company" => (ModuleRegistry.CompanyManager, ManagerKeys.Company),
                "inventory" => (ModuleRegistry.InventoryManager, ManagerKeys.Inventory),
                _ => null
            };
            if (target != null) LaunchModule(target.Value.Pair, target.Value.Key);
        }
        else if (item.ActionType == NotificationActions.OpenUpdater)
        {
            if (!ClientVersionGuard.TryLaunchUpdater(out _))
                MessageBox.Show(this, Loc.T("update.err.launcherNotFound"), Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
#if DEBUG
        else if (item.ActionType == NotificationActions.OpenBugInbox)
        {
            _ = OpenBugInboxFromPortalAsync();
        }
        else if (item.ActionType == NotificationActions.OpenOfficeManager)
        {
            OpenOfficeManagerFromPortal();
        }
        else if (item.ActionType == NotificationActions.OpenDictionary)
        {
            if (RestoreFromTray()) OpenCollectiveDictionaryDialog();
        }
#endif
    }

    private void UpdateBellVisuals()
    {
        if (_btnNotifications == null || IsDisposed) return;
        int n = _notificationSnapshot.UnresolvedCount;
        int u = _notificationSnapshot.UrgentCount;
        string tip = n <= 0 ? Loc.T("notifications.tooltip.none")
            : u > 0 ? Loc.T("notifications.tooltip.countUrgent", n, u)
            : Loc.T("notifications.tooltip.count", n);
        _bellToolTip.SetToolTip(_btnNotifications, tip);
        _btnNotifications.Invalidate();
        UpdateTrayVisuals();
        UpdateTaskbarBadge(tip);
    }

    private void UpdateTaskbarBadge(string? description = null)
    {
        if (IsDisposed || _taskbarBadge == null) return;
        IntPtr hwnd = IsHandleCreated && ShowInTaskbar ? Handle : IntPtr.Zero;
        _taskbarBadge.Update(hwnd, _notificationSnapshot.UnresolvedCount, _notificationSnapshot.UrgentCount, description);
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        RefreshOpenManagers();
        if (IsHandleCreated && ShowInTaskbar) _taskbarBadge?.Reapply(Handle);
        if (!_rootCertPromptChecked) BeginInvoke(new Action(MaybePromptRootCertTrust));
    }

    private void MaybePromptRootCertTrust()
    {
        _rootCertPromptChecked = true;
        try
        {
            if (IsDisposed || Disposing || Environment.GetEnvironmentVariable("SKSB_DISABLE_HTTPS") == "1") return;
            if (RootCertInstaller.IsTrustedOnThisPc()) return;

            using var cert = RootCertInstaller.LoadBundledCertificate();
            string thumbprint = cert.Thumbprint;
            var prefs = UserPreferences.Load();
            if (string.Equals(prefs.DismissedRootCertThumbprint, thumbprint, StringComparison.OrdinalIgnoreCase)) return;

            var answer = MessageBox.Show(this,
                "SKSB App needs to trust the office server security certificate to enable encrypted connections.\n\nWindows will ask you to confirm — click Yes to install it once for your account.",
                "Enable Secure Connection", MessageBoxButtons.YesNo, MessageBoxIcon.Information);

            if (answer == DialogResult.No)
            {
                prefs.DismissedRootCertThumbprint = thumbprint;
                UserPreferences.Save(prefs);
                return;
            }
            if (answer != DialogResult.Yes) return;

            if (RootCertInstaller.TryInstallForCurrentUser(out string? err))
            {
                MessageBox.Show(this, "Security certificate installed. Encrypted connections to the SKSB server are now enabled.",
                    "Secure Connection Enabled", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show(this, $"The security certificate was not installed ({err ?? "cancelled"}).\n\nSKSB App will continue using the legacy connection for now and ask again next time.",
                    "Certificate Not Installed", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        catch
        {
        }
    }

    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (_taskbarBadge != null && _taskbarBadge.IsTaskbarButtonCreatedMessage(m.Msg) && IsHandleCreated && ShowInTaskbar)
            _taskbarBadge.Reapply(Handle);
    }

    private void UpdateTrayVisuals()
    {
        if (_trayNotifyIcon == null || IsDisposed) return;
        int n = _notificationSnapshot.UnresolvedCount;
        int u = _notificationSnapshot.UrgentCount;
        try
        {
            var cur = AuthContext.CurrentSession;
            string text = cur == null ? Loc.T("portal.tray.tooltipSignedOut")
                : cur.IsSoftLogin && n <= 0 ? Loc.T("portal.tray.tooltipLocked", cur.Username)
                : n <= 0 ? Loc.T("portal.tray.tooltipNone")
                : u > 0 ? Loc.T("portal.tray.tooltipUrgent", n, u)
                : Loc.T("portal.tray.tooltipCount", n);
#if DEBUG
            text = n <= 0 ? "SKSB App (Debug)"
                : u > 0 ? $"SKSB App (Debug) - {n} unread ({u} urgent)"
                : $"SKSB App (Debug) - {n} unread";
#endif
            if (text.Length > 63) text = text[..63];
            _trayNotifyIcon.Text = text;
        }
        catch { }

        var state = (HasUnread: n > 0, HasUrgent: u > 0);
        if (_lastTrayBadgeState == state) return;
        try
        {
            Icon baseIcon = _windowIcon ?? SystemIcons.Application;
            if (!state.HasUnread)
            {
                _trayNotifyIcon.Icon = baseIcon;
                _trayBadgeIcon?.Dispose();
                _trayBadgeIcon = null;
            }
            else
            {
                Icon? newIcon = null;
                using (var bmp = new Bitmap(32, 32))
                {
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.DrawIcon(baseIcon, new Rectangle(0, 0, 32, 32));
                        var dot = new Rectangle(19, 1, 12, 12);
                        using var fill = new SolidBrush(state.HasUrgent ? ColorTranslator.FromHtml("#DC2626") : ColorTranslator.FromHtml("#4F46E5"));
                        using var outline = new Pen(Color.White, 1.5f);
                        g.FillEllipse(fill, dot);
                        g.DrawEllipse(outline, dot);
                    }
                    IntPtr hIcon = bmp.GetHicon();
                    try
                    {
                        using var temp = Icon.FromHandle(hIcon);
                        newIcon = (Icon)temp.Clone();
                    }
                    finally { DestroyIcon(hIcon); }
                }
                _trayNotifyIcon.Icon = newIcon;
                _trayBadgeIcon?.Dispose();
                _trayBadgeIcon = newIcon;
            }
            _lastTrayBadgeState = state;
        }
        catch { }
    }

    private void RebuildTrayMenu()
    {
        if (_trayContextMenu == null) return;
        try
        {
            foreach (ToolStripItem old in _trayContextMenu.Items.Cast<ToolStripItem>().ToList()) old.Dispose();
            _trayContextMenu.Items.Clear();

            int n = _notificationSnapshot.UnresolvedCount;
            var open = new ToolStripMenuItem(AuthContext.IsAuthenticated ? Loc.T("portal.tray.open") : Loc.T("portal.tray.signInAndOpen"));
            open.Font = new Font(open.Font, FontStyle.Bold);
            open.Click += (s, e) => RestoreFromTray();
            _trayContextMenu.Items.Add(open);

            var notif = new ToolStripMenuItem(n > 0 ? Loc.T("portal.tray.notificationsCount", n) : Loc.T("portal.tray.notifications"));
            notif.Click += (s, e) => { if (RestoreFromTray()) ToggleNotificationFlyout(forceOpen: true); };
            _trayContextMenu.Items.Add(notif);

            var managers = new (string Key, TemplateAddInPair Pair)[]
            {
                (ManagerKeys.Schedule, ModuleRegistry.ScheduleManager),
                (ManagerKeys.Project, ModuleRegistry.ProjectManager),
                (ManagerKeys.Staff, ModuleRegistry.StaffManager),
                (ManagerKeys.Vehicle, ModuleRegistry.VehicleManager),
                (ManagerKeys.Claim, ModuleRegistry.ClaimManager),
                (ManagerKeys.Inventory, ModuleRegistry.InventoryManager),
                (ManagerKeys.Company, ModuleRegistry.CompanyManager)
            };
            var quick = new ToolStripMenuItem(Loc.T("portal.tray.quickLaunch"));
            foreach (var (key, pair) in managers)
            {
                if (AuthContext.GetAccess(key) == ManagerAccessLevel.None) continue;
                var item = new ToolStripMenuItem(Loc.T($"module.{ModuleKeyToLocId(key)}.name"));
                var p = pair; var k = key;
                item.Click += (s, e) => LaunchModule(p, k);
                quick.DropDownItems.Add(item);
            }
            if (quick.DropDownItems.Count > 0) _trayContextMenu.Items.Add(quick);
            else quick.Dispose();

            var bug = new ToolStripMenuItem(Loc.T("portal.reportBug"));
            bug.Click += (s, e) => { if (RestoreFromTray()) OpenBugReportDialog(); };
            _trayContextMenu.Items.Add(bug);
#if DEBUG
            var bugInbox = new ToolStripMenuItem(_openBugCount > 0 ? Loc.T("portal.bugInboxCount", _openBugCount) : Loc.T("portal.bugInbox"));
            bugInbox.Click += (s, e) => { _ = OpenBugInboxFromPortalAsync(); };
            _trayContextMenu.Items.Add(bugInbox);
            var officeMgr = new ToolStripMenuItem("Office Manager");
            officeMgr.Click += (s, e) => OpenOfficeManagerFromPortal();
            _trayContextMenu.Items.Add(officeMgr);
#endif

            _trayContextMenu.Items.Add(new ToolStripSeparator());

            var mute = new ToolStripMenuItem(Loc.T("portal.tray.muteNotifications")) { Checked = NotificationAudio.IsMuted };
            mute.Click += (s, e) => NotificationAudio.SetMuted(!NotificationAudio.IsMuted);
            _trayContextMenu.Items.Add(mute);

            var update = new ToolStripMenuItem(Loc.T("portal.tray.checkUpdates"));
            update.Click += (s, e) => CheckForUpdatesFromTrayAsync();
            _trayContextMenu.Items.Add(update);

            var autoUpdate = new ToolStripMenuItem(Loc.T("portal.tray.autoUpdateSilently")) { Checked = ClientVersionGuard.IsAutoUpdateSilentlyEnabled() };
            autoUpdate.Click += (s, e) => ClientVersionGuard.SetAutoUpdateSilentlyEnabled(!ClientVersionGuard.IsAutoUpdateSilentlyEnabled());
            _trayContextMenu.Items.Add(autoUpdate);

            _trayContextMenu.Items.Add(new ToolStripSeparator());

            var quit = new ToolStripMenuItem(Loc.T("portal.tray.quit"));
            quit.Click += (s, e) => { _allowExit = true; Close(); };
            _trayContextMenu.Items.Add(quit);
        }
        catch { }
    }

    private bool _updatePromptOpen;

    private void ShowUpdateAvailablePrompt(VersionCheckResult res, bool fromManualCheck)
    {
        if (_updatePromptOpen || IsDisposed) return;
        string latest = (res.LatestVersion ?? res.MinCompatibleVersion ?? "").Trim().TrimStart('v', 'V');
        if (latest.Length == 0) return;
        bool required = res.Status == VersionGateStatus.UpdateRequired;

#if DEBUG
        if (!fromManualCheck) return;
#endif
        _updatePromptOpen = true;
        try
        {
            // No login required for updates: when hidden or not fully signed in, show standalone and keep Portal in the tray.
            ClientVersionGuard.ShowUpdateDialog(res.LocalVersion, latest, required, fromManualCheck,
                owner: (Visible && AuthContext.IsAuthenticated) ? this : null);
        }
        finally { _updatePromptOpen = false; }
    }

    private async void CheckForUpdatesFromTrayAsync()
    {
#if DEBUG
        try
        {
            _trayNotifyIcon?.ShowBalloonTip(4000, Loc.T("portal.tray.upToDateTitle"),
                Loc.T("portal.tray.upToDateBody", _currentVersion), ToolTipIcon.Info);
        }
        catch { }
        await Task.CompletedTask;
#else
        try
        {
            var res = await Task.Run(() => ClientVersionGuard.CheckForOnlineTransition());
            if (IsDisposed) return;
            _versionCheckResult = res;
            RefreshNotificationsInBackground();
            if (res.Status == VersionGateStatus.UpToDate)
            {
                _trayNotifyIcon?.ShowBalloonTip(4000, Loc.T("portal.tray.upToDateTitle"),
                    Loc.T("portal.tray.upToDateBody", _currentVersion), ToolTipIcon.Info);
            }
            else
            {
                ShowUpdateAvailablePrompt(res, fromManualCheck: true);
            }
        }
        catch
        {
            try
            {
                _trayNotifyIcon?.ShowBalloonTip(4000, Loc.T("portal.tray.checkUpdates"),
                    Loc.T("portal.tray.updateCheckFailed"), ToolTipIcon.Warning);
            }
            catch { }
        }
#endif
    }

    private void OnBellPaint(object? sender, PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
        float s = _btnNotifications.Width / 38f;
        g.ScaleTransform(s, s);

        if (_bellHovered)
        {
            using var hover = new SolidBrush(Color.FromArgb(0xE2, 0xE8, 0xF0));
            g.FillEllipse(hover, 1, 1, 36, 36);
        }

        var slate = Color.FromArgb(0x33, 0x41, 0x55);
        using (var bell = new GraphicsPath())
        {
            bell.AddArc(11f, 9f, 16f, 16f, 180f, 180f);
            bell.AddLine(27f, 17f, 27f, 22f);
            bell.AddLine(27f, 22f, 30f, 26f);
            bell.AddLine(30f, 26f, 8f, 26f);
            bell.AddLine(8f, 26f, 11f, 22f);
            bell.AddLine(11f, 22f, 11f, 17f);
            bell.CloseFigure();
            using var fill = new SolidBrush(slate);
            g.FillPath(fill, bell);
            g.FillEllipse(fill, 16f, 27.5f, 6f, 4f);
            g.FillEllipse(fill, 17.5f, 6f, 3f, 3.5f);
        }

        int count = _notificationSnapshot.UnresolvedCount;
        if (count > 0)
        {
            g.ResetTransform();
            string text = count > 99 ? "99+" : count.ToString();
            using var font = new Font("Segoe UI", 7f, FontStyle.Bold, GraphicsUnit.Point);
            var size = TextRenderer.MeasureText(g, text, font, Size.Empty, TextFormatFlags.NoPadding);
            int h = (int)Math.Round(16 * s);
            int w = Math.Max(h, size.Width + (int)Math.Round(8 * s));
            var rect = new Rectangle(_btnNotifications.Width - w - 1, 0, w, h);
            using var path = RoundedRect(rect, h / 2f);
            using var badge = new SolidBrush(_notificationSnapshot.UrgentCount > 0 ? Color.FromArgb(0xDC, 0x26, 0x26) : Color.FromArgb(0x4F, 0x46, 0xE5));
            g.FillPath(badge, path);
            TextRenderer.DrawText(g, text, font, rect, Color.White,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }

    private static Color DesaturateColor(Color c)
    {
        int gray = (c.R + c.G + c.B) / 3;
        return Color.FromArgb((c.R + gray * 2) / 3, (c.G + gray * 2) / 3, (c.B + gray * 2) / 3);
    }

    private static GraphicsPath RoundedRect(RectangleF r, float radius)
    {
        float d = Math.Max(1f, radius * 2f);
        var path = new GraphicsPath();
        path.AddArc(r.X, r.Y, d, d, 180, 90);
        path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
    }

    private static List<(string Text, Color Fill, Color Fore)> GetCardBadges(string managerKey, ManagerAccessLevel level, bool includeTierBadge = true)
    {
        var list = new List<(string Text, Color Fill, Color Fore)>();
        if (AuthContext.IsApproveOnly(managerKey))
        {
            if (includeTierBadge) list.Add((Loc.T("portal.user.badgeApproveOnly"), Color.FromArgb(254, 243, 199), Color.FromArgb(146, 64, 14)));
        }
        else if (AuthContext.IsReadOnly(managerKey))
        {
            if (includeTierBadge) list.Add((Loc.T("portal.user.badgeReadOnly"), Color.FromArgb(226, 232, 240), Color.FromArgb(71, 85, 105)));
        }
        else if (level >= ManagerAccessLevel.Edit)
        {
            if (AuthContext.CurrentSession?.CoverageGrants.ContainsKey(managerKey) == true)
                list.Add((Loc.T("portal.user.badgeCoverage"), Color.FromArgb(209, 250, 229), Color.FromArgb(4, 120, 87)));
            if (includeTierBadge && AuthContext.CanApprove(managerKey))
                list.Add((Loc.T("portal.user.badgeApprover"), Color.FromArgb(224, 231, 255), Color.FromArgb(55, 48, 163)));
        }
        return list;
    }

    // Domain order inside each access section. Add future modules (e.g. ManagerKeys.Forecast) here.
    private static readonly string[] ModuleDisplayOrder =
    {
        // Operations
        ManagerKeys.Schedule, ManagerKeys.Project, /* forecast */
        // Resources
        ManagerKeys.Staff, ManagerKeys.Vehicle, ManagerKeys.Inventory,
        // Finance & Admin
        ManagerKeys.Claim, ManagerKeys.Company,
        // Preview shells
        PreviewFinanceKey, PreviewLedgerKey
    };

    private const string PreviewFinanceKey = "Preview.Finance";
    private const string PreviewLedgerKey = "Preview.Ledger";
    private static bool IsPreviewKey(string key) =>
        string.Equals(key, PreviewFinanceKey, StringComparison.OrdinalIgnoreCase)
        || string.Equals(key, PreviewLedgerKey, StringComparison.OrdinalIgnoreCase);

    /// <summary>Re-buckets visible cards into Edit &amp; Approve / Approve Only / Editor / View Only sections of a 2-column grid.</summary>
    private void RebuildModuleSections()
    {
        if (_modulesHost == null || _modulesHost.IsDisposed) return;
        var editApprove = new List<ModuleCardBinding>();
        var approveOnly = new List<ModuleCardBinding>();
        var editor = new List<ModuleCardBinding>();
        var viewOnly = new List<ModuleCardBinding>();
        int Rank(ModuleCardBinding c)
        {
            int i = Array.FindIndex(ModuleDisplayOrder, k => string.Equals(k, c.ManagerKey, StringComparison.OrdinalIgnoreCase));
            return i < 0 ? int.MaxValue : i;
        }
        foreach (var card in _moduleCards.OrderBy(Rank))
        {
            if (IsPreviewKey(card.ManagerKey)) { viewOnly.Add(card); continue; }
            var level = AuthContext.GetAccess(card.ManagerKey);
            if (level == ManagerAccessLevel.None) continue;
            if (AuthContext.CanApprove(card.ManagerKey))
            {
                if (AuthContext.IsApproveOnly(card.ManagerKey)) approveOnly.Add(card);
                else editApprove.Add(card);
            }
            else if (level >= ManagerAccessLevel.Edit) editor.Add(card);
            else if (AuthContext.IsReadOnly(card.ManagerKey)) viewOnly.Add(card);
        }

        _modulesHost.SuspendLayout();
        try
        {
            var old = _modulesHost.Controls.Cast<Control>().ToList();
            foreach (var card in _moduleCards) if (card.Button.Parent != null) card.Button.Parent.Controls.Remove(card.Button);
            _modulesHost.Controls.Clear();
            _modulesHost.RowStyles.Clear();
            foreach (var c in old) c.Dispose();

            AddSection(Loc.T("portal.section.editApprove"), editApprove, Color.FromArgb(55, 48, 163));
            AddSection(Loc.T("portal.section.approveOnly"), approveOnly, Color.FromArgb(146, 64, 14));
            AddSection(Loc.T("portal.section.editor"), editor, Color.FromArgb(15, 118, 110));
            AddSection(Loc.T("portal.section.viewOnly"), viewOnly, Color.FromArgb(100, 116, 139));
        }
        finally { _modulesHost.ResumeLayout(true); }
    }

    private void AddSection(string title, List<ModuleCardBinding> cards, Color headerColor)
    {
        if (cards.Count == 0) return;
        var header = new Label
        {
            Text = $"{title.ToUpperInvariant()} ({cards.Count})",
            Font = new Font("Segoe UI", 8f, FontStyle.Bold),
            ForeColor = headerColor,
            AutoSize = true,
            Margin = new Padding(0, 4, 0, 6)
        };
        var grid = new TableLayoutPanel
        {
            ColumnCount = 2,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 0, 0, 4),
            Padding = new Padding(0)
        };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        for (int i = 0; i < cards.Count; i++)
        {
            var btn = cards[i].Button;
            btn.Margin = new Padding(0, 0, i % 2 == 0 ? ModuleGridColGap : 0, 8);
            grid.Controls.Add(btn, i % 2, i / 2);
        }
        _modulesHost.Controls.Add(header);
        _modulesHost.Controls.Add(grid);
    }

    private void RefreshAuthUi(bool fit = true)
    {
        if (_btnProfileAvatar == null || IsDisposed) return;
        var session = AuthContext.CurrentSession;
        _avatarToolTip.SetToolTip(_btnProfileAvatar, session == null ? Loc.T("portal.user.signIn") : GetIdentityText(session));
        _btnProfileAvatar.Invalidate();

        // Manager cards
        int visible = 0;
        foreach (var card in _moduleCards)
        {
            var level = AuthContext.GetAccess(card.ManagerKey);
            var btn = card.Button;
            if (IsPreviewKey(card.ManagerKey)) { btn.Visible = true; btn.BackColor = Color.FromArgb(241, 245, 249); btn.Invalidate(); continue; }
            if (level == ManagerAccessLevel.None) { btn.Visible = false; continue; }
            visible++;
            btn.Visible = true;
            bool ro = AuthContext.IsReadOnly(card.ManagerKey) && !AuthContext.CanApprove(card.ManagerKey);
            btn.BackColor = ro ? Color.FromArgb(241, 245, 249) : Color.White;
            btn.FlatAppearance.BorderColor = ro ? Color.FromArgb(203, 213, 225) : Color.FromArgb(226, 232, 240);
            btn.Invalidate();
        }

        RebuildModuleSections();

        _pnlNoAccess.Visible = visible == 0;
        if (visible == 0)
        {
            _lblNoAccess.Text = session == null
                ? (_isOnlineSession ? Loc.T("portal.user.notSignedIn") : Loc.T("portal.user.noAccessOffline"))
                : Loc.T("portal.user.noAccessOnline");
        }
        if (_miEditTemplate != null) _miEditTemplate.Enabled = visible > 0;
        if (visible == 0 && _editTemplateMode) { _editTemplateMode = false; UpdateEditTemplateVisuals(); }

        if (IsHandleCreated)
        {
            EnsureModuleButtonWidths();
            if (fit) FitClientSizeToLayout();
        }
    }

    private void ReplaceAvatarImage(Image? img)
    {
        var old = _avatarImage;
        _avatarImage = img;
        _btnProfileAvatar?.Invalidate();
        old?.Dispose();
    }

    private static string GetDisplayOrUsername(AuthSessionSnapshot s) => string.IsNullOrWhiteSpace(s.DisplayName) ? s.Username : s.DisplayName;

    private string GetStatusText(AuthSessionSnapshot s)
    {
        var tags = new List<string>();
        if (s.IsAdmin) tags.Add(
#if DEBUG
            "Admin (Debug)"
#else
            "Admin"
#endif
        );
        if (s.IsSwitchedUser) tags.Add(Loc.T("portal.user.badgeSwitched"));
        if (!_isOnlineSession || s.IsOfflineSession) tags.Add(Loc.T("portal.user.badgeOffline"));
        return string.Join(" · ", tags);
    }

    private string GetIdentityText(AuthSessionSnapshot s)
    {
        string text = $"{GetDisplayOrUsername(s)} (@{s.Username})";
        string status = GetStatusText(s);
        return status.Length > 0 ? text + "\n" + status : text;
    }

    private void OnProfileAvatarPaint(object? sender, PaintEventArgs e)
    {
        var session = AuthContext.CurrentSession;
        Color ring;
        if (session != null && (!_isOnlineSession || session.IsOfflineSession)) ring = ColorTranslator.FromHtml("#94A3B8");
        else if (session?.IsAdmin == true) ring = ColorTranslator.FromHtml("#4F46E5");
        else if (session?.IsSwitchedUser == true) ring = ColorTranslator.FromHtml("#D97706");
        else ring = _avatarHovered ? ColorTranslator.FromHtml("#4F46E5") : ColorTranslator.FromHtml("#CBD5E1");
        e.Graphics.Clear(BackColor);
        AvatarHelper.RenderCircularAvatar(e.Graphics, _btnProfileAvatar.ClientRectangle, _avatarImage,
            session == null ? "?" : GetDisplayOrUsername(session), ring, _avatarHovered);
    }

    /// <summary>
    /// Portal avatar = Telegram Reference Selfie (<c>staff_telegram_links.reference_photo_key</c>).
    /// Re-downloads only when the cached stamp differs; clears to initials when no selfie (or no linked staff).
    /// </summary>
    private void StartReferenceSelfieSync(AuthSessionSnapshot session)
    {
        if (!_isOnlineSession || session.IsOfflineSession) return;
        int uid = session.UserId;
        string uname = session.Username;
        long? staffId = session.StaffId;
        _ = Task.Run(async () =>
        {
            bool hasAvatar;
            long? resolvedSid = null;
            try
            {
                resolvedSid = AuthRepository.ResolveStaffIdForUser(uid, staffId);
                if (resolvedSid is long sid && sid > 0)
                {
                    var link = AuthRepository.GetTelegramLinkByStaffId(sid);
                    hasAvatar = await AvatarHelper.SyncReferenceSelfieAsync(uname, link?.ReferencePhotoKey).ConfigureAwait(false);
                }
                else
                {
                    AvatarHelper.ClearLocalAvatar(uname);
                    hasAvatar = false;
                }
            }
            catch
            {
                hasAvatar = AvatarHelper.HasLocalAvatar(uname); // server/vault unreachable: keep the cached picture
            }
            try
            {
                if (!IsDisposed && IsHandleCreated)
                    BeginInvoke(new Action(() =>
                    {
                        if (AuthContext.CurrentSession?.UserId != uid) return;
                        if (resolvedSid is long rsid && rsid > 0 && AuthContext.CurrentSession.StaffId != rsid)
                            AuthContext.CurrentSession.StaffId = rsid;
                        ReplaceAvatarImage(hasAvatar ? AvatarHelper.LoadLocalAvatar(uname) : null);
                    }));
            }
            catch { }
        });
    }

    private void OnMyProfileClicked()
    {
        var cur = AuthContext.CurrentSession;
        if (cur == null || !_isOnlineSession || cur.IsOfflineSession) return;
        DialogResult result;
        bool avatarChanged;
        string? savedLang;
        using (var dlg = new MyProfileDialog(cur))
        {
            result = dlg.ShowDialog(this);
            avatarChanged = dlg.AvatarChanged;
            savedLang = dlg.SavedLanguageCode;
        }
        bool accessChanged = false;
        AuthSessionSnapshot? refreshedAccess = null;
        try
        {
            refreshedAccess = AuthRepository.RefreshSessionAccess(cur);
            if (refreshedAccess != null && AuthRepository.HasSessionAccessChanged(cur, refreshedAccess))
            {
                accessChanged = true;
                if (result != DialogResult.OK)
                {
                    AuthContext.SetCurrentSession(refreshedAccess, persistToDisk: true);
                    if (!refreshedAccess.IsAdmin && !refreshedAccess.IsSwitchedUser)
                    {
                        try { AuthSessionStore.SaveOfflineCache(refreshedAccess); } catch { }
                    }
                    cur = refreshedAccess;
                }
            }
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex)) { }
        if (result != DialogResult.OK && !avatarChanged && !accessChanged) return;

        if (result == DialogResult.OK)
        {
            if (refreshedAccess != null)
            {
                AuthContext.SetCurrentSession(refreshedAccess, persistToDisk: true);
                if (!refreshedAccess.IsAdmin && !refreshedAccess.IsSwitchedUser)
                {
                    try { AuthSessionStore.SaveOfflineCache(refreshedAccess); } catch { }
                }
                cur = refreshedAccess;
            }
            else
            try
            {
                var u = AuthRepository.GetUserById(cur.UserId);
                if (u != null)
                {
                    cur.StaffId = u.StaffId;
                    cur.DisplayName = string.IsNullOrWhiteSpace(u.DisplayName) ? u.Username : u.DisplayName;
                    cur.Email = u.Email;
                    cur.PreferredLanguage = u.PreferredLanguage;
                    AuthContext.SetCurrentSession(cur, persistToDisk: true);
                    if (!cur.IsAdmin && !cur.IsSwitchedUser)
                    {
                        try { AuthSessionStore.SaveOfflineCache(cur); } catch { }
                    }
                }
            }
            catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex)) { }

            if (!string.IsNullOrEmpty(savedLang)
                && !string.Equals(AppLanguageInfo.ToCode(Loc.CurrentLanguage), savedLang, StringComparison.OrdinalIgnoreCase))
            {
                Loc.SetLanguage(AppLanguageInfo.FromCode(savedLang));
                ApplyLanguage();
            }
        }
        if (avatarChanged) ReplaceAvatarImage(AvatarHelper.LoadLocalAvatar(cur.Username));
        RefreshAuthUi(fit: false);
    }

    private void OnSignOutClicked()
    {
        if (!_isOnlineSession) return;
        if (!ConfirmAndCloseManagers()) return;
        string? previousUsername = AuthContext.CurrentSession?.Username;
        AuthContext.SetCurrentSession(null, persistToDisk: true);
        try { AuthSessionStore.SaveActiveSession(null); } catch { }
        AuthSessionStore.ClearDailyPasswordAuth();
        Hide();
        var session = ShowGateLogin(canRemember: false, out bool mustChange,
            initialUsername: previousUsername ?? AuthSessionStore.LoadLastUsername());
        if (session == null || (mustChange && !ShowForcedPasswordChange(session.UserId)))
        {
            _allowExit = true;
            Close();
            return;
        }
        ApplySession(session, isOnline: true);
        Show();
        Activate();
    }

    private void ShowUserMenu()
    {
        var session = AuthContext.CurrentSession;
        var menu = new ContextMenuStrip();
        if (session != null)
        {
            string role = session.IsAdmin ? "Admin" : (session.IsSwitchedUser ? Loc.T("portal.user.badgeSwitched") : "User");
            if (!_isOnlineSession || session.IsOfflineSession) role += " · " + Loc.T("portal.user.badgeOffline");
            var header = menu.Items.Add($"{GetDisplayOrUsername(session)} (@{session.Username}) — {role}");
            header.Enabled = false;
            header.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(Loc.T("portal.user.myProfile"), null, (s, e) => OnMyProfileClicked())
                .Enabled = _isOnlineSession && !session.IsOfflineSession;
        }
        menu.Items.Add(Loc.T("portal.user.switchUser"), null, (s, e) => OnSwitchUserClicked()).Enabled = _isOnlineSession;
        if (session?.IsSwitchedUser == true && !string.IsNullOrWhiteSpace(session.DefaultUsername))
            menu.Items.Add(Loc.T("portal.user.returnToDefault", session.DefaultUsername), null, (s, e) => OnReturnToDefaultClicked());
        var cp = menu.Items.Add(Loc.T("portal.user.changePassword"), null, (s, e) =>
        {
            var cur = AuthContext.CurrentSession;
            if (cur != null) ShowChangePassword(cur.UserId, forced: false);
        });
        cp.Enabled = session != null && _isOnlineSession;
        var miDelegateAccess = menu.Items.Add(Loc.T("portal.user.delegateAccess"), null, (s, e) =>
        {
            var cur = AuthContext.CurrentSession;
            if (cur == null || !_isOnlineSession || cur.IsOfflineSession) return;
            using (var dlg = new SelfDelegationDialog(cur))
                dlg.ShowDialog(this);
            RefreshLeaveNudgeAsync();
        });
        miDelegateAccess.Enabled = session != null && _isOnlineSession && !session.IsOfflineSession;
#if DEBUG
        if (!AuthContext.IsAdmin)
            menu.Items.Add(Loc.T("portal.user.unlockAdmin"), null, (s, e) => { EnsureDebugAdmin(); });
        menu.Items.Add("Test Daily Auto-Logout (12 AM)", null, (s, e) => TriggerDailyAutoLogout(portalWasOpen: true));
#endif
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(Loc.T("portal.user.signOut"), null, (s, e) => OnSignOutClicked()).Enabled = _isOnlineSession;
        menu.Closed += (s, e) => BeginInvoke(new Action(menu.Dispose));
        menu.Show(_btnProfileAvatar, new Point(_btnProfileAvatar.Width - menu.GetPreferredSize(Size.Empty).Width, _btnProfileAvatar.Height));
    }

    private void ShowChangePassword(int userId, bool forced)
    {
        using var dlg = new ChangePasswordDialog(userId, forced);
        dlg.ShowDialog(this);
    }

    /// <summary>Closes open managers (after confirmation) so a privilege change can't leave stale sessions. Returns false to abort.</summary>
    private bool ConfirmAndCloseManagers()
    {
        var open = PortalRouter.GetOpenSksbManagerNames();
        if (open.Count == 0) return true;
        string list = string.Join("\n", open.Select(n => "• " + n));
        var ans = MessageBox.Show(this, Loc.T("auth.switch.warnBody", list), Loc.T("auth.switch.warnTitle"),
            MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (ans != DialogResult.Yes) return false;
        if (!PortalRouter.CloseAllOpenManagers(out var failed))
        {
            MessageBox.Show(this, Loc.T("auth.switch.closeFailed", string.Join("\n", failed.Select(n => "• " + n))),
                Loc.T("auth.switch.warnTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error);
            return false;
        }
        RefreshOpenManagers();
        return true;
    }

    private void OnSwitchUserClicked()
    {
        if (!_isOnlineSession) return;
        if (!ConfirmAndCloseManagers()) return;
        using var dlg = new AuthLoginDialog(isSwitchUser: true, defaultUsername: _defaultBoundUsername, canRememberOnThisPc: false,
            initialUsername: _defaultBoundUsername ?? AuthSessionStore.LoadLastUsername());
        if (dlg.ShowDialog(this) != DialogResult.OK || dlg.AuthenticatedSession == null) return;
        if (dlg.MustChangePassword && !ShowForcedPasswordChange(dlg.AuthenticatedSession.UserId)) return;
        ApplySession(dlg.AuthenticatedSession, isOnline: true);
    }

    private void OnReturnToDefaultClicked()
    {
        if (!ConfirmAndCloseManagers()) return;
        try
        {
            var session = AuthRepository.TryAutoLoginForCurrentMachine();
            if (session != null)
            {
                if (AuthRepository.NeedsPasswordChange(session.UserId) && !ShowForcedPasswordChange(session.UserId)) return;
                ApplySession(session, isOnline: true);
                return;
            }
        }
        catch (Exception ex) when (ServerEnvironment.IsConnectionException(ex)) { return; }
        OnSwitchUserClicked();
    }

#if DEBUG
    /// <summary>Debug tools gate: requires an Admin session; prompts for admin credentials when needed.</summary>
    private bool EnsureDebugAdmin()
    {
        if (AuthContext.IsAdmin) return true;
        if (!ConfirmAndCloseManagers()) return false;
        using var dlg = new AuthLoginDialog(requireAdmin: true, headerNote: "Admin password required to access Debug tools.",
            initialUsername: "He");
        if (dlg.ShowDialog(this) != DialogResult.OK || dlg.AuthenticatedSession == null) return false;
        ApplySession(dlg.AuthenticatedSession, isOnline: true);
        return AuthContext.IsAdmin;
    }
#endif

    // =========================================================================
    // ACTIONS
    // =========================================================================
    // =========================================================================
    // AI SEARCH (read-only): Tier 1 deterministic hits + Tier 2 AI answer + "Open in Manager" handoff
    // =========================================================================
    private void CheckPendingAiLaunchRequest()
    {
        if (AiManagerDisplayDispatcher.TryConsumePendingLaunchRequest(out var key) && !string.IsNullOrWhiteSpace(key))
        {
            try { TryLaunchManagerByKey(key); }
            catch (Exception ex) { AppLogger.Warn($"[Portal] AI launch request for '{key}' failed: {ex.Message}"); }
        }
    }

    private bool TryLaunchManagerByKey(string? managerKey)
    {
        (TemplateAddInPair Pair, string Key)? target = (managerKey ?? string.Empty).Trim().ToLowerInvariant() switch
        {
            "company" => (ModuleRegistry.CompanyManager, ManagerKeys.Company),
            "schedule" => (ModuleRegistry.ScheduleManager, ManagerKeys.Schedule),
            "project" => (ModuleRegistry.ProjectManager, ManagerKeys.Project),
            "staff" => (ModuleRegistry.StaffManager, ManagerKeys.Staff),
            "vehicle" => (ModuleRegistry.VehicleManager, ManagerKeys.Vehicle),
            "claim" => (ModuleRegistry.ClaimManager, ManagerKeys.Claim),
            "inventory" => (ModuleRegistry.InventoryManager, ManagerKeys.Inventory),
            _ => null
        };
        if (target == null) return false;
        if (!EnsureFullLogin()) return false;
        if (AuthContext.GetAccess(target.Value.Key) == ManagerAccessLevel.None) return false;
        LaunchModule(target.Value.Pair, target.Value.Key);
        return true;
    }

    // =========================================================================
    // PORTAL SEARCH BAR (live dropdown + AI window)
    // =========================================================================
    private void WireSearchBar()
    {
        _searchDebounceTimer = new System.Windows.Forms.Timer { Interval = 220 };
        _searchDebounceTimer.Tick += async (s, e) =>
        {
            _searchDebounceTimer?.Stop();
            await RunDataSearchAsync();
        };

        _searchBar.HasSelectedResult = () => _searchDropdown is { Visible: true, SelectedHit: not null };
        _searchBar.QueryChanged += (s, e) => OnSearchQueryChanged();
        _searchBar.NavigateResultsRequested += delta =>
        {
            if (_searchDropdown is { Visible: true }) _searchDropdown.MoveSelection(delta);
        };
        _searchBar.ActivateSelectedResultRequested += (s, e) =>
        {
            var hit = _searchDropdown?.SelectedHit;
            HideSearchDropdown();
            if (hit != null) ActivateSearchHit(hit);
        };
        _searchBar.DismissRequested += (s, e) => HideSearchDropdown();
        _searchBar.AskAiRequested += q =>
        {
            HideSearchDropdown();
            EnsureSearchWindow()?.StartAiSearch(q);
        };
        _searchBar.FilesUploadRequested += files =>
        {
            if (files.Length == 0) return;
            HideSearchDropdown();
            EnsureSearchWindow()?.StartFileUpload(files[0]);
        };
    }

    private void OnSearchQueryChanged()
    {
        CancelPendingSearch();
        string query = _searchBar.QueryText;
        if (query.Length == 0)
        {
            HideSearchDropdown();
            return;
        }

        _localSearchHits = BuildLocalSearchHits(query);
        bool searching = (AuthContext.CurrentSession?.UserId ?? 0) > 0 && ServerEnvironment.IsOnline;
        ShowSearchDropdown(_localSearchHits, searching);
        if (searching) _searchDebounceTimer?.Start();
    }

    private void CancelPendingSearch()
    {
        _searchDebounceTimer?.Stop();
        try { _searchCts?.Cancel(); _searchCts?.Dispose(); } catch { }
        _searchCts = null;
        _searchVersion++;
    }

    private async Task RunDataSearchAsync()
    {
        string query = _searchBar.QueryText;
        int userId = AuthContext.CurrentSession?.UserId ?? 0;
        if (query.Length == 0 || userId <= 0 || IsDisposed) return;

        int version = ++_searchVersion;
        var cts = new CancellationTokenSource();
        try { _searchCts?.Dispose(); } catch { }
        _searchCts = cts;
        try
        {
            var data = await DeterministicIndex.SearchDataAsync(userId, query, 10, cts.Token);
            if (IsDisposed || version != _searchVersion || cts.IsCancellationRequested) return;
            var combined = new List<DeterministicSearchHit>(_localSearchHits);
            combined.AddRange(data);
            ShowSearchDropdown(combined, searching: false);
        }
        catch (OperationCanceledException) { }
        catch
        {
            if (!IsDisposed && version == _searchVersion) ShowSearchDropdown(_localSearchHits, searching: false);
        }
    }

    private List<DeterministicSearchHit> BuildLocalSearchHits(string query)
    {
        var hits = new List<DeterministicSearchHit>();

        // Tier 1a: accessible module cards.
        foreach (var c in _moduleCards)
        {
            if (AuthContext.GetAccess(c.ManagerKey) == ManagerAccessLevel.None) continue;
            string title = c.GetTitle(), sub = c.GetSubtitle();
            if (!title.Contains(query, StringComparison.OrdinalIgnoreCase)
                && !sub.Contains(query, StringComparison.OrdinalIgnoreCase)
                && !c.ManagerKey.Contains(query, StringComparison.OrdinalIgnoreCase)) continue;
            string key = c.ManagerKey;
            hits.Add(new DeterministicSearchHit(SearchHitKind.Button, "portal:" + key, title, sub,
                ManagerKey: key, Invoke: () => TryLaunchManagerByKey(key)));
        }

        // Tier 1a: Portal utility actions.
        var actions = new List<DeterministicSearchHit>
        {
            new(SearchHitKind.Button, "action:reportBug", Loc.T("portal.reportBug"), string.Empty, Invoke: OpenBugReportDialog),
            new(SearchHitKind.Button, "action:dictionary", Loc.T("portal.dictionary"), string.Empty, Invoke: OpenCollectiveDictionaryDialog),
            new(SearchHitKind.Button, "action:editTemplate", Loc.T("portal.editTemplate"), string.Empty,
                Invoke: () => { _editTemplateMode = !_editTemplateMode; UpdateEditTemplateVisuals(); }),
            new(SearchHitKind.Button, "action:upload", Loc.T("aiSearch.uploadToManager"), Loc.T("aiSearch.uploadTooltip"),
                Invoke: () => _searchBar.ShowFilePicker()),
        };
#if DEBUG
        actions.Add(new(SearchHitKind.Button, "action:bugInbox", "Bug Inbox", string.Empty,
            Invoke: () => _miBugInbox?.PerformClick()));
        actions.Add(new(SearchHitKind.Button, "action:officeManager", "Office Manager", string.Empty,
            Invoke: ShowOfficeManagerDialog));
#endif
        hits.AddRange(DeterministicIndex.SearchButtons(query, actions, max: 6));
        return hits;
    }

    private void ShowSearchDropdown(IReadOnlyList<DeterministicSearchHit> hits, bool searching)
    {
        if (IsDisposed || !Visible || _searchBar == null) return;
        if (_searchDropdown == null || _searchDropdown.IsDisposed)
        {
            _searchDropdown = new PortalSearchDropdown();
            _searchDropdown.ItemActivated += (s, hit) => ActivateSearchHit(hit);
        }
        _searchDropdown.SetResults(hits, searching);
        _searchDropdown.ShowBelow(_searchBar, this);
    }

    private void RefreshSearchDropdownLanguage()
    {
        if (_searchBar.QueryText.Length == 0) return;
        _localSearchHits = BuildLocalSearchHits(_searchBar.QueryText);
        ShowSearchDropdown(_localSearchHits, searching: false);
    }

    private void HideSearchDropdown()
    {
        try { if (_searchDropdown != null && !_searchDropdown.IsDisposed) _searchDropdown.Hide(); } catch { }
    }

    private void ActivateSearchHit(DeterministicSearchHit hit)
    {
        HideSearchDropdown();
        if (hit.Kind == SearchHitKind.Button)
        {
            hit.Invoke?.Invoke();
        }
        else if (hit.Kind == SearchHitKind.Data && !string.IsNullOrWhiteSpace(hit.ManagerKey))
        {
            if (AuthContext.GetAccess(hit.ManagerKey!) == ManagerAccessLevel.None) return;
            var ids = string.IsNullOrWhiteSpace(hit.Id) ? new List<string>() : new List<string> { hit.Id };
            try { AiManagerDisplayDispatcher.WritePendingIntent(new AiDisplayAction(hit.ManagerKey!, ids, hit.TargetDate, hit.Id)); } catch { }
            TryLaunchManagerByKey(hit.ManagerKey);
        }
    }

    private PortalSearchWindow? EnsureSearchWindow()
    {
        if (!EnsureFullLogin()) return null;
        if (_searchWindow != null && !_searchWindow.IsDisposed)
        {
            if (_searchWindow.WindowState == FormWindowState.Minimized) _searchWindow.WindowState = FormWindowState.Normal;
            _searchWindow.Activate();
            _searchWindow.BringToFront();
            return _searchWindow;
        }
        var win = new PortalSearchWindow(AuthContext.CurrentSession?.UserId ?? 0, key => TryLaunchManagerByKey(key), Icon, AuthContext.CurrentSession?.Username);
        win.FormClosed += (s, e) => { if (ReferenceEquals(_searchWindow, win)) _searchWindow = null; };
        _searchWindow = win;
        win.Show(this);
        return win;
    }

    private void DisposeSearchUi()
    {
        CancelPendingSearch();
        _searchDebounceTimer?.Dispose();
        _searchDebounceTimer = null;
        try { _searchDropdown?.Close(); _searchDropdown?.Dispose(); } catch { }
        _searchDropdown = null;
        try { _searchWindow?.Close(); _searchWindow?.Dispose(); } catch { }
        _searchWindow = null;
    }

    private void LaunchPreviewModule(TemplateAddInPair pair, string bodyKey, string nameKey)
    {
        try
        {
            PortalRouter.Launch(pair, editTemplate: false);
        }
        catch
        {
            MessageBox.Show(this, Loc.T(bodyKey), Loc.T("portal.preview.title", Loc.T(nameKey)),
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }

    private void LaunchModule(TemplateAddInPair pair, string managerKey)
    {
        if (!EnsureFullLogin()) return;
        if (AuthContext.GetAccess(managerKey) == ManagerAccessLevel.None) return;
        var card = _moduleCards.Find(c => string.Equals(c.ManagerKey, managerKey, StringComparison.OrdinalIgnoreCase));
        if (card != null) LaunchModuleAsync(pair, card.Button, managerKey);
        else PortalRouter.Launch(pair, editTemplate: _editTemplateMode);
    }

    private async void LaunchModuleAsync(TemplateAddInPair pair, Button btn, string managerKey)
    {
        if (_launchingManagerKeys.Contains(managerKey)) return;

        _launchingManagerKeys.Add(managerKey);
        _activeLaunchCount++;
        btn.Enabled = false;
        btn.Cursor = Cursors.AppStarting;
        Cursor = Cursors.AppStarting;
        btn.Invalidate();

        bool edit = _editTemplateMode;
        string handoffEventName = $"Local\\SKSB_OverlayHandoff_{Guid.NewGuid():N}";
        try
        {
            using var handoffEvent = new EventWaitHandle(false, EventResetMode.ManualReset, handoffEventName);
            string? guidePipeName = edit ? null : $"SKSB_StartupGuide_{Guid.NewGuid():N}";
            string? guideClosedEventName = edit ? null : $"Local\\SKSB_StartupGuideClosed_{Guid.NewGuid():N}";
            var result = await Task.Run(() => PortalRouter.LaunchWithTracking(pair, editTemplate: edit, handoffEventName: handoffEventName, startupGuidePipeName: guidePipeName, startupGuideClosedEventName: guideClosedEventName));
            if (result.Outcome == PortalRouter.LaunchOutcome.Started && result.Process != null)
            {
                if (!edit && guidePipeName != null)
                {
                    try { StartupGuideIpc.StartPortalPipeHost(managerKey, guidePipeName, result.Process, Handle, guideClosedEventName); }
                    catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"[Portal] Startup guide failed: {ex.Message}"); }
                }
                await Task.Run(() => WaitForExcelHandoff(result.Process, handoffEvent));
            }
        }
        catch (Exception ex)
        {
            System.Diagnostics.Debug.WriteLine($"[Portal] Launch failed for {managerKey}: {ex.Message}");
        }
        finally
        {
            _launchingManagerKeys.Remove(managerKey);
            _activeLaunchCount = Math.Max(0, _activeLaunchCount - 1);
            RefreshOpenManagers();
            if (!IsDisposed)
            {
                if (_activeLaunchCount == 0) Cursor = Cursors.Default;
                if (!btn.IsDisposed)
                {
                    btn.Enabled = true;
                    btn.Cursor = Cursors.Hand;
                    btn.Invalidate();
                }
#if !DEBUG
                if (edit && _miResetTemplates != null)
                    _miResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
#endif
            }
        }
    }

    private static string ModuleKeyToLocId(string managerKey)
    {
        if (string.Equals(managerKey, ManagerKeys.Schedule, StringComparison.OrdinalIgnoreCase)) return "schedule";
        if (string.Equals(managerKey, ManagerKeys.Project, StringComparison.OrdinalIgnoreCase)) return "project";
        if (string.Equals(managerKey, ManagerKeys.Staff, StringComparison.OrdinalIgnoreCase)) return "staff";
        if (string.Equals(managerKey, ManagerKeys.Vehicle, StringComparison.OrdinalIgnoreCase)) return "vehicle";
        if (string.Equals(managerKey, ManagerKeys.Company, StringComparison.OrdinalIgnoreCase)) return "company";
        if (string.Equals(managerKey, ManagerKeys.Inventory, StringComparison.OrdinalIgnoreCase)) return "inventory";
        return "claim";
    }

    /// <summary>Background poll (Portal shows no overlay; the button's "Starting..." badge covers it): ends when Excel's own overlay signals handoff, Excel exits, or 25 s elapse. Touches no COM.</summary>
    private static void WaitForExcelHandoff(System.Diagnostics.Process process, EventWaitHandle handoffEvent)
    {
        var deadline = DateTime.UtcNow.AddSeconds(25);
        while (DateTime.UtcNow < deadline)
        {
            if (handoffEvent.WaitOne(80)) break;
            try { if (process.HasExited) break; } catch { break; }
        }
    }

    private void UpdateEditTemplateVisuals()
    {
        RefreshOpenManagers();
        if (_btnTools == null || _miEditTemplate == null || _lblSubheader == null) return;
        if (_editTemplateMode)
        {
            _miEditTemplate.Text = Loc.T("portal.editTemplateOn");
            _miEditTemplate.Checked = true;
            _btnTools.BackColor = Color.FromArgb(254, 243, 199);
            _btnTools.ForeColor = Color.FromArgb(180, 83, 9);
            _btnTools.FlatAppearance.BorderColor = Color.FromArgb(245, 158, 11);
            _btnTools.FlatAppearance.MouseOverBackColor = Color.FromArgb(253, 230, 138);
#if DEBUG
            _lblSubheader.Text = Loc.T("portal.subheader.editDebug");
            _lblSubheader.Tag = "ui::portal.subheader.editDebug";
#else
            _lblSubheader.Text = Loc.T("portal.subheader.edit");
            _lblSubheader.Tag = "ui::portal.subheader.edit";
#endif
            _lblSubheader.ForeColor = Color.FromArgb(180, 83, 9);
        }
        else
        {
            _miEditTemplate.Text = Loc.T("portal.editTemplate");
            _miEditTemplate.Checked = false;
            _btnTools.BackColor = Color.White;
            _btnTools.ForeColor = Color.FromArgb(79, 70, 229);
            _btnTools.FlatAppearance.BorderColor = Color.FromArgb(226, 232, 240);
            _btnTools.FlatAppearance.MouseOverBackColor = Color.FromArgb(238, 242, 255);
            _lblSubheader.Text = Loc.T("portal.subheader");
            _lblSubheader.Tag = "ui::portal.subheader";
            _lblSubheader.ForeColor = Color.FromArgb(100, 116, 139);
        }
        if (_layout != null && IsHandleCreated) FitClientSizeToLayout();
    }

#if !DEBUG
    private void ResetTemplatesClicked()
    {
        string title = Loc.T("portal.resetTemplates");
        var confirm = MessageBox.Show(this,
            Loc.T("portal.resetTemplates.confirm"),
            title, MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (confirm == DialogResult.Yes)
        {
            int count = PortalRouter.ResetCustomTemplates(out string? err);
            if (err != null)
                MessageBox.Show(this, err, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            else
                MessageBox.Show(this, Loc.T("portal.resetTemplates.done", count), title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        if (_miResetTemplates != null) _miResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
    }
#endif

    private static Button CreateUtilityButton(string text)
    {
        var btn = new Button
        {
            Text = text,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            MinimumSize = new Size(0, 30),
            Padding = new Padding(8, 0, 8, 0),
            BackColor = Color.White,
            ForeColor = Color.FromArgb(79, 70, 229),
            FlatStyle = FlatStyle.Flat,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            Cursor = Cursors.Hand,
            Margin = new Padding(0)
        };
        btn.FlatAppearance.BorderColor = Color.FromArgb(226, 232, 240);
        btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(238, 242, 255);
        return btn;
    }

    private void OpenBugReportDialog()
    {
        if (!EnsureFullLogin()) return;
        try
        {
            // Capture the portal as the user currently sees it, before the dialog covers it.
            byte[]? screenshot = BugReportRepository.CaptureScreenPng();
            var context = new BugReportContext
            {
                SourceModule = "Portal",
                AppVersion = _currentVersion,
                IsOffline = ServerEnvironment.IsOffline,
                InitialScreenshotPng = screenshot
            };
            using var dialog = new BugReportSubmitDialog(context);
            dialog.ShowDialog(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, Loc.T("common.bugReport.openFailed", ex.Message), Loc.T("portal.reportBug"),
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
#if DEBUG
        _ = RefreshBugInboxCountAsync();
#endif
    }

    private void OpenCollectiveDictionaryDialog()
    {
        try
        {
            DictionaryLauncher.Show(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, Loc.T("dict.openFailed", ex.Message), Loc.T("portal.dictionary"),
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
#if DEBUG
        ForceDebugNotificationEvaluation();
#endif
    }

#if DEBUG
    private async Task RefreshBugInboxCountAsync()
    {
        if (_miBugInbox == null) return;
        try
        {
            int count = await Task.Run(BugReportRepository.GetOpenBugCount);
            if (_miBugInbox.IsDisposed) return;
            _openBugCount = count;
            UpdateBugInboxText();
        }
        catch { /* never block or crash the portal over the inbox badge */ }
    }

    private void UpdateBugInboxText()
    {
        if (_miBugInbox == null || _miBugInbox.IsDisposed) return;
        _miBugInbox.Text = _openBugCount > 0 ? Loc.T("portal.bugInboxCount", _openBugCount) : Loc.T("portal.bugInbox");
    }
#endif

    private Button CreateModuleButton(Func<string> getTitle, Func<string> getSubtitle, Color accentColor, Action onClick, string managerKey)
    {
        var btn = new Button
        {
            Width = ModuleButtonBaseWidth,
            Height = ModuleButtonBaseHeight,
            Anchor = AnchorStyles.Left | AnchorStyles.Top,
            BackColor = Color.White,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 0, 0, 8)
        };
        btn.FlatAppearance.BorderColor = Color.FromArgb(226, 232, 240);
        btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(241, 245, 249);

        var binding = new ModuleCardBinding(btn, managerKey, getTitle, getSubtitle);
        _moduleCards.Add(binding);
        btn.AccessibleName = getTitle();

        btn.Paint += (s, e) =>
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            e.Graphics.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;

            // Read live so a language switch + Invalidate() repaints translated text immediately.
            string title = binding.GetTitle();
            string subtitle = binding.GetSubtitle();
            btn.AccessibleName = title;

            float scale = btn.DeviceDpi / 96f;
            int barWidth = Math.Max(4, (int)Math.Round(6f * scale));
            var access = AuthContext.GetAccess(binding.ManagerKey);
            bool readOnly = AuthContext.IsReadOnly(binding.ManagerKey) && !AuthContext.CanApprove(binding.ManagerKey);
            Color bar = readOnly ? DesaturateColor(accentColor) : accentColor;
            using (var accentBrush = new SolidBrush(bar))
            {
                e.Graphics.FillRectangle(accentBrush, 1, 1, barWidth, Math.Max(0, btn.ClientSize.Height - 2));
            }
            if (readOnly)
            {
                using var dash = new Pen(Color.FromArgb(203, 213, 225)) { DashStyle = DashStyle.Dash };
                e.Graphics.DrawRectangle(dash, barWidth + 3, 3, Math.Max(0, btn.ClientSize.Width - barWidth - 7), Math.Max(0, btn.ClientSize.Height - 7));
            }
            bool launching = _launchingManagerKeys.Contains(binding.ManagerKey);
            bool isOpen = !launching && _openManagerKeys.Contains(binding.ManagerKey);
            var accessBadges = GetCardBadges(binding.ManagerKey, access, includeTierBadge: false);
            using var badgeFont = new Font("Segoe UI", 7.5f, FontStyle.Bold);
            float right = btn.ClientSize.Width - (10f * scale);
            float gap = 6f * scale;
            void DrawPill(string text, Color fill, Color fore, bool dot)
            {
                SizeF ts = e.Graphics.MeasureString(text, badgeFont);
                float dotW = dot ? 10f * scale : 0f;
                float bw = ts.Width + (12f * scale) + dotW, bh = ts.Height + (2f * scale);
                float bx = right - bw, by = (btn.ClientSize.Height - bh) / 2f;
                using var path = RoundedRect(new RectangleF(bx, by, bw, bh), bh / 2f);
                using var fillBrush = new SolidBrush(fill);
                using var textBrush = new SolidBrush(fore);
                e.Graphics.FillPath(fillBrush, path);
                if (dot)
                {
                    using var dotBrush = new SolidBrush(Color.FromArgb(34, 197, 94));
                    float d = 6f * scale;
                    e.Graphics.FillEllipse(dotBrush, bx + (6f * scale), by + (bh - d) / 2f, d, d);
                }
                e.Graphics.DrawString(text, badgeFont, textBrush, bx + (6f * scale) + dotW, by + (1f * scale));
                right = bx - gap;
            }
            if (launching)
                DrawPill(Loc.T("portal.launchingBadge"), Color.FromArgb(224, 242, 254), Color.FromArgb(3, 105, 161), false);
            else if (isOpen)
                DrawPill(Loc.T("portal.openBadge"), Color.FromArgb(220, 252, 231), Color.FromArgb(21, 128, 61), true);
            foreach (var b in accessBadges)
                DrawPill(b.Text, b.Fill, b.Fore, false);

            float x = barWidth + (12f * scale);
            float titleY = 8f * scale;
            float subY;

            using (var titleFont = new Font("Segoe UI", 10.5f, FontStyle.Bold))
            using (var titleBrush = new SolidBrush(Color.FromArgb(30, 41, 59)))
            {
                e.Graphics.DrawString(title, titleFont, titleBrush, x, titleY);
                // Place subtitle below the measured title so they never overlap at any DPI.
                float titleH = e.Graphics.MeasureString(title, titleFont).Height;
                subY = Math.Max(32f * scale, titleY + titleH + (2f * scale));
            }

            using (var subFont = new Font("Segoe UI", 8.5f, FontStyle.Regular))
            using (var subBrush = new SolidBrush(Color.FromArgb(100, 116, 139)))
            {
                e.Graphics.DrawString(subtitle, subFont, subBrush, x, subY);
            }
        };
        btn.Click += (s, e) =>
        {
            if (!btn.Enabled) return;
            onClick();
        };
        return btn;
    }

#if !DEBUG
    private sealed record ReleaseEntry(string Version, string Date, List<string> Notes);

    private static ReleaseEntry? ParseReleaseEntry(JsonElement el)
    {
        if (el.ValueKind != JsonValueKind.Object) return null;

        string version = el.TryGetProperty("version", out var v) && v.ValueKind == JsonValueKind.String
            ? (v.GetString() ?? "").Trim().TrimStart('v', 'V')
            : "";
        string date = el.TryGetProperty("date", out var d) && d.ValueKind == JsonValueKind.String
            ? (d.GetString() ?? "").Trim()
            : "";

        var notes = new List<string>();
        if (el.TryGetProperty("notes", out var n))
        {
            if (n.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in n.EnumerateArray())
                {
                    if (item.ValueKind != JsonValueKind.String) continue;
                    string? s = item.GetString();
                    if (!string.IsNullOrWhiteSpace(s)) notes.Add(s.Trim());
                }
            }
            else if (n.ValueKind == JsonValueKind.String)
            {
                string s = (n.GetString() ?? "").Trim();
                if (s.Length > 0) notes.Add(s);
            }
        }
        return new ReleaseEntry(version, date, notes);
    }

    private static string? ResolveReleaseNotes(string currentVersion, string? previousVersion)
    {
        try
        {
            string[] candidates =
            {
                Path.Combine(FolderRegistry.SKSB_App.GetPath(), "release_notes.json"),
                Path.Combine(AppContext.BaseDirectory, "release_notes.json")
            };
            foreach (string path in candidates)
            {
                if (!File.Exists(path)) continue;

                using var doc = JsonDocument.Parse(File.ReadAllText(path));
                var root = doc.RootElement;
                if (root.ValueKind != JsonValueKind.Object) return null;

                var entries = new List<ReleaseEntry>();
                if (root.TryGetProperty("releases", out var releasesProp))
                {
                    if (releasesProp.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var el in releasesProp.EnumerateArray())
                        {
                            var e = ParseReleaseEntry(el);
                            if (e != null) entries.Add(e);
                        }
                    }
                    else if (releasesProp.ValueKind == JsonValueKind.Object)
                    {
                        var e = ParseReleaseEntry(releasesProp);
                        if (e != null) entries.Add(e);
                    }
                }
                else
                {
                    var e = ParseReleaseEntry(root);
                    if (e != null) entries.Add(e);
                }

                string curStr = currentVersion.Trim().TrimStart('v', 'V');
                string prevStr = (previousVersion ?? "").Trim().TrimStart('v', 'V');

                var selected = new List<ReleaseEntry>();
                if (!string.IsNullOrEmpty(prevStr)
                    && Version.TryParse(prevStr, out var prevVer)
                    && Version.TryParse(curStr, out var curVer)
                    && curVer > prevVer)
                {
                    selected = entries
                        .Where(e => e.Notes.Count > 0 && Version.TryParse(e.Version, out var ev) && ev > prevVer && ev <= curVer)
                        .OrderByDescending(e => Version.Parse(e.Version))
                        .ToList();
                }
                if (selected.Count == 0)
                {
                    var match = entries.FirstOrDefault(e =>
                        e.Notes.Count > 0 && string.Equals(e.Version, curStr, StringComparison.OrdinalIgnoreCase));
                    if (match != null) selected.Add(match);
                }

                if (selected.Count == 0) return null;
                if (selected.Count == 1)
                    return string.Join(Environment.NewLine, selected[0].Notes.Select(s => "• " + s));

                var blocks = selected.Select(e =>
                {
                    string header = e.Date.Length > 0 ? $"v{e.Version} ({e.Date})" : $"v{e.Version}";
                    return header + Environment.NewLine + string.Join(Environment.NewLine, e.Notes.Select(s => "• " + s));
                });
                return string.Join(Environment.NewLine + Environment.NewLine, blocks);
            }
        }
        catch
        {
            // Never throw from release-notes resolution.
        }
        return null;
    }

#endif

    private static string ResolveAppVersion()
    {
        try
        {
            // 1. Check version.json in FolderRegistry.SKSB_App
            string versionFile = Path.Combine(FolderRegistry.SKSB_App.GetPath(), "version.json");
            if (File.Exists(versionFile))
            {
                string json = File.ReadAllText(versionFile);
                using var doc = JsonDocument.Parse(json);
                if (doc.RootElement.TryGetProperty("version", out var prop))
                {
                    string? ver = prop.GetString();
                    if (!string.IsNullOrWhiteSpace(ver)) return ver.Trim().TrimStart('v');
                }
            }

            // 2. Check version.json adjacent to Portal.exe
            string localVersionFile = Path.Combine(AppContext.BaseDirectory, "version.json");
            if (File.Exists(localVersionFile))
            {
                string json = File.ReadAllText(localVersionFile);
                using var doc = JsonDocument.Parse(json);
                if (doc.RootElement.TryGetProperty("version", out var prop))
                {
                    string? ver = prop.GetString();
                    if (!string.IsNullOrWhiteSpace(ver)) return ver.Trim().TrimStart('v');
                }
            }
        }
        catch { }

        // 3. Fallback to Assembly Version
        try
        {
            var asm = Assembly.GetEntryAssembly() ?? Assembly.GetExecutingAssembly();
            var ver = asm.GetName().Version;
            if (ver != null) return $"{ver.Major}.{ver.Minor}.{ver.Build}";
        }
        catch { }

        return "1.0.0";
    }

#if !DEBUG
    private static bool CheckAndMarkNewVersion(string currentVersion, out string? previousVersion)
    {
        string normalized = currentVersion.Trim().TrimStart('v');

        var prefs = UserPreferences.Load();
        string? lastSeen = prefs.LastSeenVersion?.Trim().TrimStart('v');
        previousVersion = string.IsNullOrEmpty(lastSeen) ? null : lastSeen;

        if (string.IsNullOrEmpty(normalized)) return false;
        if (string.Equals(lastSeen, normalized, StringComparison.OrdinalIgnoreCase)) return false;

        prefs.LastSeenVersion = normalized;
        UserPreferences.Save(prefs);
        return true;
    }
#endif
}
