namespace SKSB_App.Portal;

using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Reflection;
using System.Text.Json;
using SKSB_App.Core.Bootstrap.Storage;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Auth;
using SKSB_App.Core.RuntimeUI.BugReport;
using SKSB_App.Core.RuntimeUI.Dictionary;
using SKSB_App.Core.RuntimeUI.Notifications;
using SKSB_App.Core.RuntimeUI.Progress;

public class PortalForm : Form
{
    private const int ModuleButtonBaseWidth = 360;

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
    private Label _lblLanguage = null!;
    private ComboBox _cmbLanguage = null!;
    private Button _btnReportBug = null!;
    private Button _btnDictionary = null!;
    private Button _btnEditTemplate = null!;
    private Label _lblFooter = null!;
    private readonly List<ModuleCardBinding> _moduleCards = new();
    private bool _editTemplateMode;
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
    private int _notificationPollTick;
    private int _notificationRefreshBusy;
    private DateTime _lastNotificationRefreshUtc = DateTime.MinValue;
    private bool _initialNotificationSyncDone;
    private long _lastMaxNotificationId;
    private DateTime _lastMaxUpdatedAtUtc = DateTime.MinValue;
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
    private Button? _btnResetTemplates;
#endif
#if DEBUG
    private Button? _btnBugInbox;
    private Button? _btnOfficeManager;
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
    public sealed record PortalInitialAuth(AuthSessionSnapshot Session, bool IsOnline, string? DefaultBoundUsername);

    public PortalForm(PortalInitialAuth initialAuth)
    {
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
        CollectiveDictionaryRepository.SyncFromServerInBackground();
        ApplySession(_initialAuth.Session, _initialAuth.IsOnline);
        StartNotificationPolling();
#if !DEBUG
        LoadingTimeEstimator.ReportClientDeviceSafe("Portal");
#endif
#if DEBUG
        _ = RefreshBugInboxCountAsync();
#endif
    }

    protected override void OnActivated(EventArgs e)
    {
        base.OnActivated(e);
        if (_languageRefreshPending)
        {
            _languageRefreshPending = false;
            ApplyLanguage();
        }
        if ((DateTime.UtcNow - _lastNotificationRefreshUtc).TotalSeconds > 3)
            RefreshNotificationsInBackground();
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _notificationPollTimer?.Stop();
        _notificationPollTimer?.Dispose();
        _notificationPollTimer = null;
        DisposeNotificationListener();
        try { _notificationFlyout?.Close(); _notificationFlyout?.Dispose(); } catch { }
        _notificationFlyout = null;
        if (_trayNotifyIcon != null)
        {
            _trayNotifyIcon.Visible = false;
            _trayNotifyIcon.Dispose();
            _trayNotifyIcon = null;
        }
        _bellToolTip.Dispose();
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
        EnsureModuleButtonWidths();
        FitClientSizeToLayout();
    }

    private void FitClientSizeToLayout()
    {
        MinimumSize = Size.Empty;
        _layout.PerformLayout();
        Size pref = _layout.GetPreferredSize(Size.Empty);
        ClientSize = new Size(pref.Width + Padding.Horizontal, pref.Height + Padding.Vertical);
        MinimumSize = Size;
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
        _btnNotifications.FlatAppearance.MouseOverBackColor = BackColor;
        _btnNotifications.FlatAppearance.MouseDownBackColor = BackColor;
        _btnNotifications.Paint += OnBellPaint;
        _btnNotifications.MouseEnter += (s, e) => { _bellHovered = true; _btnNotifications.Invalidate(); };
        _btnNotifications.MouseLeave += (s, e) => { _bellHovered = false; _btnNotifications.Invalidate(); };
        _btnNotifications.Click += (s, e) => ToggleNotificationFlyout();
        _trayNotifyIcon = new NotifyIcon { Icon = _windowIcon ?? SystemIcons.Application, Text = "SKSB App", Visible = true };
        _trayNotifyIcon.BalloonTipClicked += (s, e) =>
        {
            if (IsDisposed) return;
            if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
            Show();
            Activate();
            ToggleNotificationFlyout(forceOpen: true);
        };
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
            () => LaunchModule(ModuleRegistry.ScheduleManager), ManagerKeys.Schedule);

        var btnProject = CreateModuleButton(
            () => Loc.T("module.project.name"),
            () => Loc.T("module.project.desc"),
            Color.FromArgb(0xA5, 0xB5, 0x92), // Paper Accent 1 - Sage Green
            () => LaunchModule(ModuleRegistry.ProjectManager), ManagerKeys.Project);

        var btnStaff = CreateModuleButton(
            () => Loc.T("module.staff.name"),
            () => Loc.T("module.staff.desc"),
            Color.FromArgb(0x80, 0x9E, 0xC2), // Paper Accent 6 - Steel Blue
            () => LaunchModule(ModuleRegistry.StaffManager), ManagerKeys.Staff);

        var btnVehicle = CreateModuleButton(
            () => Loc.T("module.vehicle.name"),
            () => Loc.T("module.vehicle.desc"),
            Color.FromArgb(0xE7, 0xBC, 0x29), // Paper Accent 3 - Mustard Gold
            () => LaunchModule(ModuleRegistry.VehicleManager), ManagerKeys.Vehicle);

        var btnClaim = CreateModuleButton(
            () => Loc.T("module.claim.name"),
            () => Loc.T("module.claim.desc"),
            Color.FromArgb(156, 133, 192), // Paper Accent 5 - Muted Lavender (#9C85C0)
            () => LaunchModule(ModuleRegistry.ClaimManager), ManagerKeys.Claim);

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

        _btnDictionary = CreateUtilityButton(string.Empty);
        _btnDictionary.Margin = new Padding(8, 0, 0, 0);
        _btnDictionary.Click += (s, e) => OpenCollectiveDictionaryDialog();
        actionRow.Controls.Add(_btnDictionary);

#if DEBUG
        _btnBugInbox = CreateUtilityButton(string.Empty);
        _btnBugInbox.Margin = new Padding(8, 0, 0, 0);
        _btnBugInbox.Click += async (s, e) =>
        {
            if (!EnsureDebugAdmin()) return;
            using (var inbox = new BugReportInboxDialog())
            {
                inbox.ShowDialog(this);
            }
            await RefreshBugInboxCountAsync();
        };
        actionRow.Controls.Add(_btnBugInbox);

        _btnOfficeManager = CreateUtilityButton("Office Manager");
        _btnOfficeManager.Margin = new Padding(8, 0, 0, 0);
        _btnOfficeManager.Click += (s, e) =>
        {
            if (!EnsureDebugAdmin()) return;
            using var dlg = new OfficeManagerDialog();
            dlg.ShowDialog(this);
        };
        actionRow.Controls.Add(_btnOfficeManager);
#endif

        _btnEditTemplate = CreateUtilityButton(string.Empty);
        _btnEditTemplate.Margin = new Padding(8, 0, 0, 0);
        _btnEditTemplate.Click += (s, e) =>
        {
            _editTemplateMode = !_editTemplateMode;
            UpdateEditTemplateVisuals();
        };
        actionRow.Controls.Add(_btnEditTemplate);

#if !DEBUG
        _btnResetTemplates = CreateUtilityButton(string.Empty);
        _btnResetTemplates.Margin = new Padding(8, 0, 0, 0);
        _btnResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
        _btnResetTemplates.Click += (s, e) => ResetTemplatesClicked();
        actionRow.Controls.Add(_btnResetTemplates);
#endif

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
        layout.Controls.Add(_pnlNoAccess);
        layout.Controls.Add(btnScheduler);
        layout.Controls.Add(btnProject);
        layout.Controls.Add(btnStaff);
        layout.Controls.Add(btnVehicle);
        layout.Controls.Add(btnClaim);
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

            _btnReportBug.Text = Loc.T("portal.reportBug");
            _btnReportBug.Tag = "ui::portal.reportBug";
            _btnDictionary.Text = Loc.T("portal.dictionary");
            _btnDictionary.Tag = "ui::portal.dictionary";
#if DEBUG
            UpdateBugInboxText();
#else
            if (_btnResetTemplates != null)
            {
                _btnResetTemplates.Text = Loc.T("portal.resetTemplates");
                _btnResetTemplates.Tag = "ui::portal.resetTemplates";
            }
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
        if (_moduleCards.Count == 0) return;
        try
        {
            float scale = DeviceDpi / 96f;
            int required = (int)Math.Round(ModuleButtonBaseWidth * scale);

            using var g = _moduleCards[0].Button.CreateGraphics();
            using var titleFont = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            using var subFont = new Font("Segoe UI", 8.5f, FontStyle.Regular);
            foreach (var card in _moduleCards)
            {
                int barWidth = Math.Max(4, (int)Math.Round(6f * scale));
                float textX = barWidth + (12f * scale);
                float titleW = g.MeasureString(card.GetTitle(), titleFont).Width;
                float subW = g.MeasureString(card.GetSubtitle(), subFont).Width;
                float badgeW = 0f;
                string? badge = GetCardBadgeText(card.ManagerKey, AuthContext.GetAccess(card.ManagerKey));
                if (badge != null)
                {
                    using var badgeFont = new Font("Segoe UI", 7.5f, FontStyle.Bold);
                    badgeW = g.MeasureString(badge, badgeFont).Width + (32f * scale);
                }
                int needed = (int)Math.Ceiling(textX + Math.Max(titleW, subW) + (16f * scale) + badgeW);
                required = Math.Max(required, needed);
            }

            foreach (var card in _moduleCards)
            {
                if (card.Button.Width != required) card.Button.Width = required;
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
    public static PortalInitialAuth? ResolveInitialSession()
    {
        Loc.ReloadFromPreferences();
        AuthSessionSnapshot? session = null;
        bool online = ServerEnvironment.PingServer(out _);
        if (!online && ServerEnvironment.IsUpdateRequired)
        {
            bool launched = ClientVersionGuard.ShowUpdateRequiredDialog(
                Loc.T("portal.update.title"),
                Loc.T("portal.update.heading", ServerEnvironment.RequiredVersion),
                Loc.T("portal.update.body", ClientVersionGuard.GetLocalVersion(), ServerEnvironment.RequiredVersion),
                allowStayOffline: true);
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
                MessageBox.Show(Loc.T("portal.user.noAccessOffline"), Loc.T("portal.header"),
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
        AuthContext.SetCurrentSession(session, persistToDisk: true);

        if (isOnline && session != null && !session.IsAdmin && !session.IsSwitchedUser)
        {
            try { AuthSessionStore.SaveOfflineCache(session); } catch { }
        }
        ReplaceAvatarImage(session != null ? AvatarHelper.LoadLocalAvatar(session.Username) : null);
        if (isOnline && session != null)
        {
            int uid = session.UserId;
            string uname = session.Username;
            _ = Task.Run(() =>
            {
                try
                {
                    byte[]? png = AuthRepository.EnsureUserAvatarPopulated(uid, uname);
                    if (png == null) return;
                    if (!IsDisposed && IsHandleCreated)
                        BeginInvoke(new Action(() =>
                        {
                            if (AuthContext.CurrentSession?.UserId == uid)
                                ReplaceAvatarImage(AvatarHelper.LoadLocalAvatar(uname));
                        }));
                }
                catch { }
            });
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
                            if (_btnResetTemplates != null) _btnResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
                        }));
                }
                catch { }
#endif
            });
        }
#if !DEBUG
        if (_btnResetTemplates != null) _btnResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
#endif
        SwitchNotificationUser(session, isOnline);
        RefreshAuthUi();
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
            _initialNotificationSyncDone = false;
            _lastMaxNotificationId = 0;
            _lastMaxUpdatedAtUtc = DateTime.MinValue;
            _notificationSnapshot = new NotificationSnapshot();
            try { _notificationFlyout?.Close(); } catch { }
            UpdateBellVisuals();
        }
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
        if (session == null || IsDisposed || !IsHandleCreated) return;
        if (Interlocked.Exchange(ref _notificationRefreshBusy, 1) != 0) return;
        _lastNotificationRefreshUtc = DateTime.UtcNow;
        int uid = session.UserId;
        bool online = _isOnlineSession;
#if !DEBUG
        bool checkVersion = online && (_versionCheckResult == null || _notificationPollTick % 6 == 0);
#endif
        _ = Task.Run(() =>
        {
            NotificationSnapshot snap;
            try
            {
                snap = online ? NotificationsRepository.FetchUnresolved(uid) : new NotificationSnapshot { IsOffline = true };
            }
            catch (Exception ex)
            {
                snap = new NotificationSnapshot { IsOffline = true, ErrorMessage = ex.Message };
            }
#if !DEBUG
            if (checkVersion)
            {
                try { _versionCheckResult = ClientVersionGuard.CheckForOnlineTransition(); } catch { }
            }
#endif
            try
            {
                if (!IsDisposed && IsHandleCreated)
                    BeginInvoke(new Action(() =>
                    {
                        Interlocked.Exchange(ref _notificationRefreshBusy, 0);
                        ApplyNotificationSnapshot(uid, snap);
                    }));
                else Interlocked.Exchange(ref _notificationRefreshBusy, 0);
            }
            catch { Interlocked.Exchange(ref _notificationRefreshBusy, 0); }
        });
    }

    private void ApplyNotificationSnapshot(int uid, NotificationSnapshot snap)
    {
        if (IsDisposed || AuthContext.CurrentSession?.UserId != uid) return;

        if (!snap.IsOffline)
        {
            var db = snap.Items.Where(i => !i.IsLocalVirtual).ToList();
            long maxId = db.Count == 0 ? 0 : db.Max(i => i.NotificationId);
            DateTime maxUpd = db.Count == 0 ? DateTime.MinValue : db.Max(i => i.UpdatedAt);
            if (!_initialNotificationSyncDone)
            {
                _initialNotificationSyncDone = true;
            }
            else
            {
                var fresh = db.Where(i => i.NotificationId > _lastMaxNotificationId || i.UpdatedAt > _lastMaxUpdatedAtUtc).ToList();
                if (fresh.Count > 0)
                {
                    NotificationAudio.Play(fresh.Any(i => i.IsUrgent));
                    if ((WindowState == FormWindowState.Minimized || !ContainsFocus) && _trayNotifyIcon != null)
                    {
                        var newest = fresh.OrderByDescending(i => i.UpdatedAt).First();
                        try
                        {
                            _trayNotifyIcon.ShowBalloonTip(5000, newest.Title, newest.Body,
                                newest.IsUrgent ? ToolTipIcon.Warning : ToolTipIcon.Info);
                        }
                        catch { }
                    }
                }
            }
            _lastMaxNotificationId = Math.Max(_lastMaxNotificationId, maxId);
            if (maxUpd > _lastMaxUpdatedAtUtc) _lastMaxUpdatedAtUtc = maxUpd;
        }

        MergeLocalUpdateNotification(snap);
        _notificationSnapshot = snap;
        UpdateBellVisuals();
        _notificationFlyout?.UpdateItems(snap);
    }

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
                        actionType: NotificationActions.None);
                }
                catch { }
            });
        };
#endif
        var flyout = new NotificationFlyoutForm(_notificationSnapshot, HandleNotificationActivate,
            DismissNotification, ClearAllNotifications, debugTest);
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
        if (item.IsLocalVirtual)
        {
            if (!item.IsUrgent)
            {
                try
                {
                    var prefs = UserPreferences.Load();
                    prefs.DismissedUpdateVersion = item.ActionPayload;
                    UserPreferences.Save(prefs);
                }
                catch { }
            }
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
        foreach (var v in _notificationSnapshot.Items.Where(i => i.IsLocalVirtual && !i.IsUrgent).ToList())
            DismissNotification(v);
        _notificationSnapshot = new NotificationSnapshot { Items = _notificationSnapshot.Items.Where(i => i.IsLocalVirtual).ToList() };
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
        DismissNotification(item);
        if (item.ActionType == NotificationActions.OpenManager)
        {
            TemplateAddInPair? pair = (item.ActionPayload ?? string.Empty).Trim().ToLowerInvariant() switch
            {
                "schedule" => ModuleRegistry.ScheduleManager,
                "project" => ModuleRegistry.ProjectManager,
                "staff" => ModuleRegistry.StaffManager,
                "vehicle" => ModuleRegistry.VehicleManager,
                "claim" => ModuleRegistry.ClaimManager,
                _ => null
            };
            if (pair != null) LaunchModule(pair);
        }
        else if (item.ActionType == NotificationActions.OpenUpdater)
        {
            if (!ClientVersionGuard.TryLaunchUpdater(out _))
                MessageBox.Show(this, Loc.T("update.err.launcherNotFound"), Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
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
            using var font = new Font("Segoe UI", 7f * s, FontStyle.Bold, GraphicsUnit.Point);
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

    private static string? GetCardBadgeText(string managerKey, ManagerAccessLevel level)
    {
        if (level == ManagerAccessLevel.ReadOnly) return Loc.T("portal.user.badgeReadOnly");
        if (level == ManagerAccessLevel.Edit
            && AuthContext.CurrentSession?.CoverageGrants.ContainsKey(managerKey) == true)
            return Loc.T("portal.user.badgeCoverage");
        return null;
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
            if (level == ManagerAccessLevel.None) { btn.Visible = false; continue; }
            visible++;
            btn.Visible = true;
            bool ro = level == ManagerAccessLevel.ReadOnly;
            btn.BackColor = ro ? Color.FromArgb(241, 245, 249) : Color.White;
            btn.FlatAppearance.BorderColor = ro ? Color.FromArgb(203, 213, 225) : Color.FromArgb(226, 232, 240);
            btn.Invalidate();
        }

        _pnlNoAccess.Visible = visible == 0;
        if (visible == 0)
        {
            _lblNoAccess.Text = session == null
                ? (_isOnlineSession ? Loc.T("portal.user.notSignedIn") : Loc.T("portal.user.noAccessOffline"))
                : Loc.T("portal.user.noAccessOnline");
        }
        _btnEditTemplate.Enabled = visible > 0;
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

    private void OnChangeAvatarClicked()
    {
        var cur = AuthContext.CurrentSession;
        if (cur == null || !_isOnlineSession) return;
        using var ofd = new OpenFileDialog
        {
            Title = Loc.T("portal.user.changeAvatar"),
            Filter = "Images (*.png;*.jpg;*.jpeg;*.bmp)|*.png;*.jpg;*.jpeg;*.bmp",
            CheckFileExists = true
        };
        if (ofd.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            byte[] png = AvatarHelper.NormalizeImageFileToAvatarPng(ofd.FileName);
            AuthRepository.SetUserAvatarPng(cur.UserId, png);
            AvatarHelper.SaveLocalAvatar(cur.Username, png);
            ReplaceAvatarImage(AvatarHelper.LoadLocalAvatar(cur.Username));
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, Loc.T("portal.header"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void OnSignOutClicked()
    {
        if (!_isOnlineSession) return;
        if (!ConfirmAndCloseManagers()) return;
        string? previousUsername = AuthContext.CurrentSession?.Username;
        AuthContext.SetCurrentSession(null, persistToDisk: true);
        try { AuthSessionStore.SaveActiveSession(null); } catch { }
        Hide();
        var session = ShowGateLogin(canRemember: false, out bool mustChange,
            initialUsername: previousUsername ?? AuthSessionStore.LoadLastUsername());
        if (session == null || (mustChange && !ShowForcedPasswordChange(session.UserId)))
        {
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
            using var dlg = new SelfDelegationDialog(cur);
            dlg.ShowDialog(this);
        });
        miDelegateAccess.Enabled = session != null && _isOnlineSession && !session.IsOfflineSession;
        menu.Items.Add(Loc.T("portal.user.changeAvatar"), null, (s, e) => OnChangeAvatarClicked())
            .Enabled = session != null && _isOnlineSession && !session.IsOfflineSession;
#if DEBUG
        if (!AuthContext.IsAdmin)
            menu.Items.Add(Loc.T("portal.user.unlockAdmin"), null, (s, e) => { EnsureDebugAdmin(); });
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
        return true;
    }

    private void OnSwitchUserClicked()
    {
        if (!_isOnlineSession) return;
        if (!ConfirmAndCloseManagers()) return;
        using var dlg = new AuthLoginDialog(isSwitchUser: true, defaultUsername: _defaultBoundUsername, canRememberOnThisPc: false,
            initialUsername: _defaultBoundUsername ?? AuthSessionStore.LoadLastUsername());
        if (dlg.ShowDialog(this) != DialogResult.OK || dlg.AuthenticatedSession == null) return;
        if (dlg.MustChangePassword) ShowChangePassword(dlg.AuthenticatedSession.UserId, forced: true);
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
                if (AuthRepository.NeedsPasswordChange(session.UserId)) ShowChangePassword(session.UserId, forced: true);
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
    private void LaunchModule(TemplateAddInPair pair)
    {
        bool edit = _editTemplateMode;
        PortalRouter.Launch(pair, editTemplate: edit);
#if !DEBUG
        if (edit && _btnResetTemplates != null)
            _btnResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
#endif
    }

    private void UpdateEditTemplateVisuals()
    {
        if (_editTemplateMode)
        {
            _btnEditTemplate.Text = Loc.T("portal.editTemplateOn");
            _btnEditTemplate.Tag = "ui::portal.editTemplateOn";
            _btnEditTemplate.BackColor = Color.FromArgb(254, 243, 199);
            _btnEditTemplate.ForeColor = Color.FromArgb(180, 83, 9);
            _btnEditTemplate.FlatAppearance.BorderColor = Color.FromArgb(245, 158, 11);
            _btnEditTemplate.FlatAppearance.MouseOverBackColor = Color.FromArgb(253, 230, 138);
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
            _btnEditTemplate.Text = Loc.T("portal.editTemplate");
            _btnEditTemplate.Tag = "ui::portal.editTemplate";
            _btnEditTemplate.BackColor = Color.White;
            _btnEditTemplate.ForeColor = Color.FromArgb(79, 70, 229);
            _btnEditTemplate.FlatAppearance.BorderColor = Color.FromArgb(226, 232, 240);
            _btnEditTemplate.FlatAppearance.MouseOverBackColor = Color.FromArgb(238, 242, 255);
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
        if (_btnResetTemplates != null) _btnResetTemplates.Enabled = PortalRouter.HasAnyCustomTemplates();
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
    }

#if DEBUG
    private async Task RefreshBugInboxCountAsync()
    {
        if (_btnBugInbox == null) return;
        try
        {
            int count = await Task.Run(BugReportRepository.GetOpenBugCount);
            if (_btnBugInbox.IsDisposed) return;
            _openBugCount = count;
            UpdateBugInboxText();
        }
        catch { /* never block or crash the portal over the inbox badge */ }
    }

    private void UpdateBugInboxText()
    {
        if (_btnBugInbox == null || _btnBugInbox.IsDisposed) return;
        _btnBugInbox.Text = _openBugCount > 0 ? Loc.T("portal.bugInboxCount", _openBugCount) : Loc.T("portal.bugInbox");
    }
#endif

    private Button CreateModuleButton(Func<string> getTitle, Func<string> getSubtitle, Color accentColor, Action onClick, string managerKey)
    {
        var btn = new Button
        {
            Width = ModuleButtonBaseWidth,
            Height = 64,
            Anchor = AnchorStyles.Left | AnchorStyles.Right,
            BackColor = Color.White,
            FlatStyle = FlatStyle.Flat,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 0, 0, 10)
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
            bool readOnly = access == ManagerAccessLevel.ReadOnly;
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
            string? badge = GetCardBadgeText(binding.ManagerKey, access);
            if (badge != null)
            {
                using var badgeFont = new Font("Segoe UI", 7.5f, FontStyle.Bold);
                SizeF ts = e.Graphics.MeasureString(badge, badgeFont);
                float bw = ts.Width + (12f * scale), bh = ts.Height + (2f * scale);
                float bx = btn.ClientSize.Width - bw - (10f * scale), by = (btn.ClientSize.Height - bh) / 2f;
                Color fill = readOnly ? Color.FromArgb(226, 232, 240) : Color.FromArgb(209, 250, 229);
                Color fore = readOnly ? Color.FromArgb(71, 85, 105) : Color.FromArgb(4, 120, 87);
                using var path = RoundedRect(new RectangleF(bx, by, bw, bh), bh / 2f);
                using var fillBrush = new SolidBrush(fill);
                using var textBrush = new SolidBrush(fore);
                e.Graphics.FillPath(fillBrush, path);
                e.Graphics.DrawString(badge, badgeFont, textBrush, bx + (6f * scale), by + (1f * scale));
            }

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
            btn.Enabled = false;

            var reenableTimer = new System.Windows.Forms.Timer { Interval = 1500 };
            reenableTimer.Tick += (ts, te) =>
            {
                reenableTimer.Stop();
                reenableTimer.Dispose();
                if (!btn.IsDisposed) btn.Enabled = true;
            };
            reenableTimer.Start();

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
