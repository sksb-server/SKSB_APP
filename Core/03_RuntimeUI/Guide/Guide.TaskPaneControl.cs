namespace SKSB_App.Core.RuntimeUI.Guide;

using System.Runtime.InteropServices;
using System.Text;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.History;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.TableRowManager;
using SKSB_App.Core.Types.Attributes;

[ComVisible(true)]
[Guid("D4A8F1B3-6C2E-4F7A-9B3D-8E1C5A2F7B94")]
public interface IGuideTaskPaneControl { }

/// <summary>
/// Content of the floating / dockable "Cell Guide" Custom Task Pane. Pure WinForms: it only renders
/// <see cref="CellGuideSnapshot"/> DTOs and never touches Excel COM. Must stay public, [ComVisible(true)]
/// and keep a parameterless constructor (required by <c>CustomTaskPaneFactory.CreateCustomTaskPane</c>).
/// </summary>
[ComVisible(true)]
[Guid("E9C2B5D7-4A1F-48E3-B6C8-2D9A7F4E1C35")]
[ProgId("SKSB_App.GuideTaskPaneControl")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IGuideTaskPaneControl))]
public class GuideTaskPaneControl : UserControl, IGuideTaskPaneControl
{
    // =========================================================================
    // 1. THEME
    // =========================================================================
    private static readonly Color PaneBack = Color.FromArgb(248, 250, 252);
    private static readonly Color CardBack = Color.White;
    private static readonly Color CardBorder = Color.FromArgb(222, 226, 232);
    private static readonly Color TextPrimary = Color.FromArgb(15, 23, 42);
    private static readonly Color TextMuted = Color.FromArgb(95, 99, 104);
    private static readonly Color Accent = Color.FromArgb(26, 115, 232);
    private static readonly Color TipCardBack = Color.FromArgb(254, 249, 231);
    private static readonly Color TipCardBorder = Color.FromArgb(245, 224, 163);
    private static readonly Color TipCardAccent = Color.FromArgb(146, 94, 0);

    private static readonly (Color Back, Color Fore) BadgeRequired = (Color.FromArgb(0xF6, 0xE9, 0xED), Color.FromArgb(0x7C, 0x35, 0x4D));
    private static readonly (Color Back, Color Fore) BadgeWarning = (Color.FromArgb(0xFD, 0xED, 0xDA), Color.FromArgb(0x93, 0x54, 0x0A));
    private static readonly (Color Back, Color Fore) BadgeOptional = (Color.FromArgb(0xF2, 0xF2, 0xF2), Color.FromArgb(0x66, 0x66, 0x66));
    private static readonly (Color Back, Color Fore) BadgeLocked = (Color.FromArgb(0xE6, 0xE6, 0xE6), Color.FromArgb(0x33, 0x33, 0x33));
    private static readonly (Color Back, Color Fore) BadgeDropdown = (Color.FromArgb(0xE6, 0xEC, 0xF3), Color.FromArgb(0x34, 0x4E, 0x6D));
    private static readonly (Color Back, Color Fore) BadgeSync = (Color.FromArgb(0xED, 0xF0, 0xE9), Color.FromArgb(0x53, 0x61, 0x42));
    private static readonly (Color Back, Color Fore) BadgeAutoDefault = (Color.FromArgb(0xE6, 0xEC, 0xF3), Color.FromArgb(0x34, 0x4E, 0x6D));
    private static readonly (Color Back, Color Fore) BadgeDraft = (Color.FromArgb(0xF1, 0xEA, 0xF7), Color.FromArgb(0x5B, 0x35, 0x7A));
    private static readonly (Color Back, Color Fore) BadgeApproved = (Color.FromArgb(0xE8, 0xF3, 0xEA), Color.FromArgb(0x2E, 0x62, 0x39));
    private readonly ToolTip _provenanceTip = new();
    private static readonly (Color Back, Color Fore) BadgeType = (Color.FromArgb(0xEF, 0xF2, 0xE5), Color.FromArgb(0x33, 0x3A, 0x1C));

    private static readonly string[] GeneralTipIds =
    [
        "ctrl_s", "insert_top", "trim_empty", "dedupe", "total_row", "dropdown", "language", "dock_pane",
        "dictionary", "template_portal", "validate", "report_bug", "header_sort", "reload_data",
        "total_row_filter", "insert_row", "delete_row", "offline_safe", "cell_guide_toggle", "date_filter", "auto_defaults", "multi_select",
        "sheet_tab_colours", "header_source_colours",
        "sheet_tab_hover", "manager_comments", "readonly_mode", "portal_switch_user", "portal_whats_new",
        "dictionary_picker", "report_generator", "auto_update_safe"
    ];

    // Manager-scoped rotating tips (guide.spotlight.mgr.<manager>.<id>): only rotate inside their own manager.
    private static readonly Dictionary<string, string[]> ManagerTipIds = new(StringComparer.OrdinalIgnoreCase)
    {
        ["project"] = ["dynamic_cost", "close_project", "companies_master", "summary_view", "ai_pdf_import", "file_vault", "category_migration", "summary_claims", "onedrive_sync"],
        ["schedule"] = ["attendance_vs_entries", "entries_date_filter", "entries_add_row", "board_date_switch", "project_times", "ot_and_icons", "no_time_labels"],
        ["staff"] = ["deactivate_staff", "payroll_sync", "terminal_push", "license_history", "summary_view", "email_and_access"],
        ["vehicle"] = ["retire_vehicle", "fuel_import", "sort_odometers", "service_history", "summary_view", "services_schedule"],
        ["claim"] = ["import_receipts", "receipt_file", "sync_types", "export_pv", "summary_view"],
        ["inventory"] = ["bin_location", "checkin_checkout", "brkt_scan", "claim_files", "summary_view"]
    };

    private static readonly HashSet<string> InventoryTables = new(StringComparer.OrdinalIgnoreCase)
    {
        "ItemsTable", "LocationsTable", "ToolsTable", "CheckInsTable", "CheckOutsTable", "StockSummaryTable"
    };

    private static readonly HashSet<string> InventorySheets = new(StringComparer.OrdinalIgnoreCase)
    {
        "Items", "Locations", "Tools", "Check In", "Check Out", "Stock Summary"
    };

    private static readonly HashSet<string> ClaimTables = new(StringComparer.OrdinalIgnoreCase)
    {
        "ClaimsOutTable", "ClaimsInTable", "ClaimsTable", "ClaimSummaryTable", "ClaimTypesTable"
    };

    private static readonly HashSet<string> ClaimSheets = new(StringComparer.OrdinalIgnoreCase)
    {
        "Claims", "Claim Summary", "Claim Types"
    };

    private static readonly HashSet<string> ScheduleTables = new(StringComparer.OrdinalIgnoreCase)
    {
        "DailyAttendanceTable", "AttendanceEntriesTable", "WorkerPreferencesTable", "TeamTable", "SkillsTable", "ProjectRequirementsTable"
    };

    private static readonly HashSet<string> ScheduleSheets = new(StringComparer.OrdinalIgnoreCase)
    {
        "Project Schedule", "Project_Schedule", "Duty Schedule", "Duty_Schedule", "Daily Schedule", "Daily_Schedule", "Schedule", "Daily Attendances", "Attendance Entries"
    };

    private static readonly HashSet<string> ProjectTables = new(StringComparer.OrdinalIgnoreCase)
    {
        "CompaniesTable", "AllCompaniesTable", "ProjectSummaryTable"
    };

    private static readonly HashSet<string> StaffTables = new(StringComparer.OrdinalIgnoreCase)
    {
        "AllStaffsTable", "VehicleLicensesTable", "SkillLicensesTable", "StaffSummaryTable"
    };

    private static readonly HashSet<string> VehicleTables = new(StringComparer.OrdinalIgnoreCase)
    {
        "AllVehiclesTable", "MaintenancesTable", "InsurancesTable", "InsuranceClaimsTable",
        "PermitsTable", "RoadTaxesTable", "InspectionsTable", "OdometersTable", "VehicleSummaryTable"
    };

    // =========================================================================
    // 2. LAYOUT & IDLE FLOATING TRANSPARENCY (Win32 P/Invoke — never touches XLMAIN)
    // =========================================================================
    private const uint GA_ROOT = 2;
    private const int GWL_EXSTYLE = -20;
    private const int WS_EX_LAYERED = 0x00080000;
    private const uint LWA_ALPHA = 0x2;

    private const double IdleFadeDelaySeconds = 8.0;
    private const byte InactiveAlpha = 125;
    private const byte ActiveAlpha = 255;
    private const byte FadeStep = 26;

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern int GetWindowLong(IntPtr hWnd, int nIndex);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetLayeredWindowAttributes(IntPtr hwnd, uint crKey, byte bAlpha, uint dwFlags);

    private readonly Panel _scrollHost;
    private readonly Panel _tipHost;
    private int _lastTipWidth = -1;
    private readonly TableLayoutPanel _content;
    private readonly System.Windows.Forms.Timer _fadeTimer;
    private CellGuideSnapshot _snapshot = CellGuideSnapshot.Empty();
    private int _lastRenderWidth = -1;
    private int _tipIndex = Random.Shared.Next(GeneralTipIds.Length);
    private bool _tipDismissed;
    private bool _preferGeneralTipForCurrentCell;
    private bool _showDetailedInspect; // session-scoped: survives cell switches
    private string _moduleId = string.Empty;

    private IntPtr _excelMainHwnd;
    private bool _isFloating = true;
    private IntPtr _lastFloatingRootHwnd;
    private DateTime _lastActivityUtc = DateTime.UtcNow;
    private byte _currentAlpha = ActiveAlpha;

    public GuideTaskPaneControl()
    {
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
        BackColor = PaneBack;
        DoubleBuffered = true;

        _scrollHost = new Panel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            BackColor = PaneBack,
            Padding = new Padding(10, 8, 10, 10)
        };

        _content = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            BackColor = PaneBack,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };
        _content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

        _scrollHost.Controls.Add(_content);
        Controls.Add(_scrollHost);
        BuildTabBar(); // added after Fill => docks above it

        _tipHost = new Panel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = PaneBack,
            Padding = new Padding(10, 8, 10, 4),
            Margin = Padding.Empty
        };
        Controls.Add(_tipHost); // added last => very top, above the tab bar

        _scrollHost.Resize += OnHostResize;
        _scrollHost.MouseEnter += OnScrollHostMouseEnter;

        _fadeTimer = new System.Windows.Forms.Timer { Interval = 250 };
        _fadeTimer.Tick += OnFadeTimerTick;
        _fadeTimer.Start();

        Render();
    }

    // =========================================================================
    // 2b. DETAILS | HISTORY TABS
    // =========================================================================
    private Panel? _tabBar;
    private enum GuideTab { Details, Source, History }
    private Button? _tabDetails;
    private Button? _tabSource;
    private Button? _tabHistory;
    private Font? _tabFontActive;
    private Font? _tabFontInactive;
    private HistoryTaskPaneControl? _historyControl;
    private GuideTab _activeTab = GuideTab.Details;
    private bool _historyActive => _activeTab == GuideTab.History;
    private string _fullModuleName = string.Empty;

    private float DpiScale => (DeviceDpi > 0 ? DeviceDpi : 96f) / 96f;
    private int S(int px) => Math.Max(1, (int)Math.Round(px * DpiScale));

    private void BuildTabBar()
    {
        _tabFontActive = new Font("Segoe UI Semibold", 9F, FontStyle.Regular, GraphicsUnit.Point);
        _tabFontInactive = new Font("Segoe UI", 9F, FontStyle.Regular, GraphicsUnit.Point);

        _tabBar = new Panel { Dock = DockStyle.Top, Height = S(32), BackColor = Color.White, Margin = Padding.Empty };
        _tabBar.Paint += (_, e) =>
        {
            using var pen = new Pen(CardBorder);
            e.Graphics.DrawLine(pen, 0, _tabBar!.Height - 1, _tabBar.Width, _tabBar.Height - 1);
        };

        _tabDetails = MakeTabButton(Loc.T("guide.tab.details"));
        _tabSource = MakeTabButton(Loc.T("guide.tab.source"));
        _tabHistory = MakeTabButton(Loc.T("ribbon.support.history.label"));
        _tabDetails.Click += (_, _) => SelectTab(GuideTab.Details);
        _tabSource.Click += (_, _) => SelectTab(GuideTab.Source);
        _tabHistory.Click += (_, _) => SelectTab(GuideTab.History);

        void LayoutTabs()
        {
            int w = _tabBar.ClientSize.Width;
            if (w <= 0 || _tabBar.Height <= 1) return;
            int third = w / 3;
            _tabDetails.SetBounds(0, 0, third, _tabBar.Height - 1);
            _tabSource.SetBounds(third, 0, third, _tabBar.Height - 1);
            _tabHistory.SetBounds(third * 2, 0, w - third * 2, _tabBar.Height - 1);
        }
        _tabBar.Resize += (_, _) => LayoutTabs();
        _tabBar.Controls.Add(_tabDetails);
        _tabBar.Controls.Add(_tabSource);
        _tabBar.Controls.Add(_tabHistory);
        Controls.Add(_tabBar);
        LayoutTabs();
        UpdateTabStyles();
    }

    private Button MakeTabButton(string text)
    {
        var b = new Button
        {
            Text = text,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.White,
            UseVisualStyleBackColor = false,
            TabStop = false,
            Cursor = Cursors.Hand
        };
        b.FlatAppearance.BorderSize = 0;
        b.FlatAppearance.MouseOverBackColor = Color.FromArgb(243, 244, 246);
        b.FlatAppearance.MouseDownBackColor = Color.FromArgb(235, 238, 242);
        b.MouseEnter += (_, _) => MarkActive();
        b.Paint += (s, e) =>
        {
            if (s is not Button btn) return;
            bool active = ReferenceEquals(btn, TabButton(_activeTab));
            if (!active) return;
            using var bar = new SolidBrush(Accent);
            int h = S(2);
            if (btn.Width <= 0 || btn.Height <= h) return;
            e.Graphics.FillRectangle(bar, 0, btn.Height - h, btn.Width, h);
        };
        return b;
    }

    private void UpdateTabStyles()
    {
        if (_tabDetails == null || _tabSource == null || _tabHistory == null) return;
        foreach (var (tab, btn) in new[] { (GuideTab.Details, _tabDetails), (GuideTab.Source, _tabSource), (GuideTab.History, _tabHistory) })
        {
            bool on = _activeTab == tab;
            btn.ForeColor = on ? Accent : TextMuted;
            btn.Font = (on ? _tabFontActive : _tabFontInactive)!;
            btn.Invalidate();
        }
    }

    private Button? TabButton(GuideTab tab) => tab switch
    {
        GuideTab.Source => _tabSource,
        GuideTab.History => _tabHistory,
        _ => _tabDetails
    };

    private void SelectTab(GuideTab tab)
    {
        if (IsDisposed) return;
        try
        {
            _activeTab = tab;
            if (tab == GuideTab.History)
            {
                if (_historyControl == null)
                {
                    _historyControl = new HistoryTaskPaneControl { Dock = DockStyle.Fill, Visible = false };
                    _historyControl.SetEmbeddedMode(true);
                    Controls.Add(_historyControl);
                    Controls.SetChildIndex(_historyControl, 0); // index 0 => docked last (Fill), below tip host + tab bar
                }
                RenderTipHost(TipHostWidth);
                _scrollHost.Visible = false;
                _historyControl.Visible = true;
                PushCellContextToHistory();
            }
            else
            {
                if (_historyControl != null) _historyControl.Visible = false;
                _scrollHost.Visible = true;
                Render();
            }
            UpdateTabStyles();
            MarkActive();
        }
        catch (Exception ex) { AppLogger.Warn($"[GuideTaskPane] SelectTab({tab}) failed: {ex.Message}"); }
    }

    /// <summary>Configures the Excel main window guard handle and initial floating state. Safe to call from any thread.</summary>
    public void ConfigureHostWindow(IntPtr excelMainHwnd, bool isFloating)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(() => ConfigureHostWindow(excelMainHwnd, isFloating))); } catch { }
            return;
        }
        _excelMainHwnd = excelMainHwnd;
        ApplyFloatingState(isFloating);
    }

    /// <summary>Sets the owning manager (e.g. "Schedule Manager") so manager-scoped tips rotate. Safe to call from any thread.</summary>
    public void SetModuleName(string? moduleName)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(() => SetModuleName(moduleName))); } catch { }
            return;
        }
        string full = moduleName ?? string.Empty;
        bool fullChanged = !string.Equals(full, _fullModuleName, StringComparison.Ordinal);
        _fullModuleName = full;
        if (fullChanged && _historyActive && _historyControl != null)
        {
            try { PushCellContextToHistory(); } catch { }
        }
        string normalized = NormalizeModuleId(moduleName);
        if (string.Equals(normalized, _moduleId, StringComparison.Ordinal)) return;
        _moduleId = normalized;
        Render();
    }

    private static string NormalizeModuleId(string? moduleName)
    {
        string squashed = new string((moduleName ?? string.Empty).Where(char.IsLetterOrDigit).ToArray()).ToLowerInvariant();
        if (squashed.Length == 0) return string.Empty;
        if (squashed.EndsWith("manager", StringComparison.Ordinal))
            squashed = squashed[..^"manager".Length];
        return squashed is "schedule" or "project" or "staff" or "vehicle" or "claim" or "inventory" ? squashed : string.Empty;
    }

    /// <summary>
    /// Owning manager id ("schedule", "project", "staff", "vehicle"). Uses the module set via
    /// <see cref="SetModuleName"/>, falling back to the snapshot's table / sheet when unset.
    /// </summary>
    private GuideManagerPalette CurrentPalette => GuideManagerPalette.ForManager(ResolveActiveManagerId());

    private static readonly HashSet<string> ProjectSheets = new(StringComparer.OrdinalIgnoreCase)
    {
        "General Projects", "Internal Projects", "Project Summary", "Companies"
    };

    private static readonly HashSet<string> StaffSheets = new(StringComparer.OrdinalIgnoreCase)
    {
        "All Staffs", "Staff Salaries", "Staff Leaves", "Staff Summary", "Vehicle Licenses", "Skill Licenses", "Skill License Types"
    };

    private static readonly HashSet<string> VehicleSheets = new(StringComparer.OrdinalIgnoreCase)
    {
        "All Vehicles", "Vehicle Summary", "Odometers", "Services", "Maintenances", "Permits", "Road Taxes", "Inspections",
        "Insurances", "Insurance Claims", "Workshops", "Fuel Cards", "Fuel Company Names", "Insurance Companies"
    };

    private string ResolveActiveManagerId()
    {
        if (!string.IsNullOrEmpty(_moduleId)) return _moduleId;

        string table = _snapshot.TableName ?? string.Empty;
        string sheet = _snapshot.SheetName ?? string.Empty;

        if (ScheduleTables.Contains(table) || ScheduleSheets.Contains(sheet)) return "schedule";
        if (table.EndsWith("ProjectsTable", StringComparison.OrdinalIgnoreCase) || ProjectTables.Contains(table)) return "project";
        if (StaffTables.Contains(table)) return "staff";
        if (VehicleTables.Contains(table)) return "vehicle";
        if (ClaimTables.Contains(table) || ClaimSheets.Contains(sheet)) return "claim";
        if (InventoryTables.Contains(table) || InventorySheets.Contains(sheet)) return "inventory";
        if (ProjectSheets.Contains(sheet)) return "project";
        if (StaffSheets.Contains(sheet)) return "staff";
        if (VehicleSheets.Contains(sheet)) return "vehicle";
        return string.Empty;
    }

    private IReadOnlyList<string> GetRotatingTipKeys()
    {
        string managerId = ResolveActiveManagerId();
        ManagerTipIds.TryGetValue(managerId, out var mgrIds);
        return Loc.GetAllGeneralTipKeys(GeneralTipIds, managerId, mgrIds);
    }

    /// <summary>Updates whether the hosting Custom Task Pane is floating or docked. Safe to call from any thread.</summary>
    public void SetFloatingState(bool isFloating)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(() => SetFloatingState(isFloating))); } catch { }
            return;
        }
        ApplyFloatingState(isFloating);
    }

    private void ApplyFloatingState(bool isFloating)
    {
        _isFloating = isFloating;
        if (!isFloating)
        {
            RestoreOpacity();
            _lastFloatingRootHwnd = IntPtr.Zero;
        }
        else
        {
            _lastActivityUtc = DateTime.UtcNow;
            RestoreOpacity();
        }
    }

    private void MarkActive()
    {
        _lastActivityUtc = DateTime.UtcNow;
        if (_currentAlpha != ActiveAlpha)
        {
            RestoreOpacity();
        }
    }

    private void OnScrollHostMouseEnter(object? sender, EventArgs e)
    {
        MarkActive();
    }

    private void OnFadeTimerTick(object? sender, EventArgs e)
    {
        if (IsDisposed || !IsHandleCreated || !Visible || !_isFloating)
        {
            if (_currentAlpha != ActiveAlpha) RestoreOpacity();
            return;
        }

        IntPtr rootHwnd = TryGetSafeFloatingRootHwnd();
        if (rootHwnd == IntPtr.Zero) return;

        if (GetWindowRect(rootHwnd, out RECT rect))
        {
            Point cursor = Control.MousePosition;
            if (cursor.X >= rect.Left && cursor.X <= rect.Right && cursor.Y >= rect.Top && cursor.Y <= rect.Bottom)
            {
                MarkActive();
                return;
            }
        }

        if ((DateTime.UtcNow - _lastActivityUtc).TotalSeconds >= IdleFadeDelaySeconds)
        {
            if (_currentAlpha > InactiveAlpha)
            {
                byte next = (byte)Math.Max(InactiveAlpha, _currentAlpha - FadeStep);
                ApplyFloatingAlpha(rootHwnd, next);
            }
        }
    }

    private IntPtr TryGetSafeFloatingRootHwnd()
    {
        if (!_isFloating || IsDisposed || !IsHandleCreated) return IntPtr.Zero;
        IntPtr rootHwnd = GetAncestor(Handle, GA_ROOT);
        return IsSafeFloatingHwnd(rootHwnd) ? rootHwnd : IntPtr.Zero;
    }

    private bool IsSafeFloatingHwnd(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return false;
        if (_excelMainHwnd != IntPtr.Zero && hwnd == _excelMainHwnd) return false;
        var sb = new StringBuilder(64);
        int len = GetClassName(hwnd, sb, sb.Capacity);
        if (len <= 0) return false;
        if (string.Equals(sb.ToString(), "XLMAIN", StringComparison.OrdinalIgnoreCase)) return false;
        return true;
    }

    private void ApplyFloatingAlpha(IntPtr rootHwnd, byte alpha)
    {
        if (!IsSafeFloatingHwnd(rootHwnd)) return;
        try
        {
            int exStyle = GetWindowLong(rootHwnd, GWL_EXSTYLE);
            if ((exStyle & WS_EX_LAYERED) == 0)
            {
                SetWindowLong(rootHwnd, GWL_EXSTYLE, exStyle | WS_EX_LAYERED);
            }
            if (SetLayeredWindowAttributes(rootHwnd, 0, alpha, LWA_ALPHA))
            {
                _currentAlpha = alpha;
                _lastFloatingRootHwnd = rootHwnd;
            }
        }
        catch { }
    }

    private void RestoreOpacity()
    {
        IntPtr target = _lastFloatingRootHwnd;
        if (target == IntPtr.Zero && _isFloating && !IsDisposed && IsHandleCreated)
        {
            target = TryGetSafeFloatingRootHwnd();
        }
        if (target != IntPtr.Zero && IsSafeFloatingHwnd(target))
        {
            try
            {
                int exStyle = GetWindowLong(target, GWL_EXSTYLE);
                if ((exStyle & WS_EX_LAYERED) != 0)
                {
                    SetLayeredWindowAttributes(target, 0, ActiveAlpha, LWA_ALPHA);
                }
            }
            catch { }
        }
        _currentAlpha = ActiveAlpha;
    }

    /// <summary>Re-renders the panel for <paramref name="snapshot"/>. Safe to call from any thread.</summary>
    public void UpdateContext(CellGuideSnapshot snapshot)
    {
        if (IsDisposed) return;
        var next = snapshot ?? CellGuideSnapshot.Empty();
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(() => UpdateContext(next))); } catch { }
            return;
        }
        _snapshot = next;
        _preferGeneralTipForCurrentCell = false;
        MarkActive();
        Render();
        if (_historyActive && _historyControl != null)
        {
            try { PushCellContextToHistory(); } catch { }
        }
    }

    private static string? LocalizeOriginKind(string? kind) => kind switch
    {
        "Manual" => Loc.Tip("guide.prov.tag.manual"),
        "Derived" => Loc.Tip("guide.prov.tag.calculated"),
        "Default" => Loc.Tip("guide.prov.tag.default"),
        "FromFile" => Loc.Tip("guide.prov.tag.file"),
        "ExternalSystem" => Loc.Tip("guide.prov.tag.external"),
        "FileSlot" => Loc.Tip("guide.prov.tag.rule.fileSlot"),
        "SystemId" => Loc.Tip("guide.prov.tag.rule.systemId"),
        _ => kind
    };

    /// <summary>Passes the selected data cell (table/row key/field) to the embedded History control.</summary>
    private void PushCellContextToHistory()
    {
        if (_historyControl == null) return;
        bool data = _snapshot.Zone == CellZone.Data;
        static string? First(params string?[] v) => v.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x));
        string? approved = null;
        if (data && _snapshot.IsRowApproved && !string.IsNullOrWhiteSpace(_snapshot.RowApprovedBy))
        {
            approved = string.IsNullOrWhiteSpace(_snapshot.RowApprovedAt)
                ? string.Format(Loc.T("history.label.approvedBy"), _snapshot.RowApprovedBy)
                : $"{string.Format(Loc.T("history.label.approvedBy"), _snapshot.RowApprovedBy)} · {_snapshot.RowApprovedAt}";
        }
        _historyControl.SetSourceInfo(
            data ? First(_snapshot.OriginDisplayName, _snapshot.LiveOriginKind, _snapshot.LiveRowSource, LocalizeOriginKind(_snapshot.StaticOriginKind)) : null,
            data ? First(_snapshot.SourceSummaryNote, _snapshot.ProvenanceHeadline, _snapshot.ProvenanceRuleLine) : null,
            data ? (_snapshot.LinkedFile?.DisplayName ?? _snapshot.OriginalSourceFile?.DisplayName ?? _snapshot.RowFileSlotText) : null,
            data ? _snapshot.RowProvenanceLine : null,
            approved);
        _historyControl.SetCellContext(
            _fullModuleName,
            data ? (_snapshot.TableNameForApproval ?? _snapshot.TableName) : null,
            data ? _snapshot.RowKeyForApproval : null,
            data ? _snapshot.ColumnHeader : null,
            data && !string.IsNullOrWhiteSpace(_snapshot.ColumnHeader) ? _snapshot.ColumnHeader : null);
    }

    /// <summary>Re-renders the current snapshot in the newly active language.</summary>
    public void RefreshLanguage()
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(RefreshLanguage)); } catch { }
            return;
        }
        MarkActive();
        Render();
        _historyControl?.RefreshLanguage();
    }

    /// <summary>Advances to the next general workflow tip. Safe to call from any thread.</summary>
    public void AdvanceTip()
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(AdvanceTip)); } catch { }
            return;
        }
        var allTipKeys = GetRotatingTipKeys();
        if (allTipKeys.Count > 0)
            _tipIndex = (_tipIndex + 1) % allTipKeys.Count;
        _preferGeneralTipForCurrentCell = false;
        MarkActive();
        if (!_tipDismissed) { RenderTipHost(TipHostWidth); Render(); }
    }

    private void OnHostResize(object? sender, EventArgs e)
    {
        int width = ContentWidth;
        if (Math.Abs(width - _lastRenderWidth) > 4) Render();
    }

    protected override void OnResize(EventArgs e)
    {
        base.OnResize(e);
        if (_tipHost == null || IsDisposed) return;
        int w = TipHostWidth;
        if (Math.Abs(w - _lastTipWidth) > 4) RenderTipHost(w);
    }

    private int TipHostWidth => Math.Max(160, ClientSize.Width - 20);

    /// <summary>Renders the Daily Tip card / Show-tip link pinned above the tab bar.</summary>
    private void RenderTipHost(int width)
    {
        if (IsDisposed || _tipHost == null) return;
        _lastTipWidth = width;
        _tipHost.SuspendLayout();
        try
        {
            var old = _tipHost.Controls.Cast<Control>().ToList();
            _tipHost.Controls.Clear();
            foreach (var c in old) c.Dispose();
            Control next;
            if (!_tipDismissed) next = BuildSpotlightTipCard(width);
            else { CurrentSpotlightTipKey = null; next = BuildShowTipLink(width); }
            next.Dock = DockStyle.Top;
            _tipHost.Controls.Add(next);
        }
        catch (Exception ex) { AppLogger.Warn($"[GuideTaskPane] RenderTipHost failed: {ex.Message}"); }
        finally { _tipHost.ResumeLayout(true); }
    }

    private int ContentWidth
    {
        get
        {
            int w = _scrollHost.ClientSize.Width - _scrollHost.Padding.Horizontal - SystemInformation.VerticalScrollBarWidth;
            return Math.Max(160, w);
        }
    }

    // =========================================================================
    // 3. RENDERING
    // =========================================================================
    private void Render()
    {
        if (IsDisposed) return;
        int width = ContentWidth;
        _lastRenderWidth = width;
        RenderTipHost(_historyActive ? TipHostWidth : width);

        _content.SuspendLayout();
        try
        {
            var old = _content.Controls.Cast<Control>().ToList();
            _content.Controls.Clear();
            _content.RowStyles.Clear();
            foreach (var c in old) c.Dispose();

            var s = _snapshot;
            if (_activeTab == GuideTab.Source)
            {
                BuildSourceTab(s, width);
                return;
            }
            switch (s.Zone)
            {
                case CellZone.None:
                    AddRow(BuildBannerCard("guide.banner.noSelection", width));
                    break;
                case CellZone.OutsideTable:
                    AddRow(BuildBannerCard("guide.banner.outside", width));
                    break;
                default:
                    BuildTableSections(s, width);
                    break;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[GuideTaskPane] Render failed: {ex.Message}");
        }
        finally
        {
            _content.ResumeLayout(true);
        }
    }

    // =========================================================================
    // 3b. SOURCE TAB (Data Source | Source Files | Verification & Approval)
    // =========================================================================
    private static readonly Color WarnBack = Color.FromArgb(255, 247, 224);
    private static readonly Color WarnFore = Color.FromArgb(146, 94, 0);

    private Button MakeActionButton(string text, bool enabled, Action onClick)
    {
        var b = new Button
        {
            Text = text,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.White,
            ForeColor = enabled ? Accent : TextMuted,
            UseVisualStyleBackColor = false,
            Enabled = enabled,
            Cursor = enabled ? Cursors.Hand : Cursors.Default,
            Margin = new Padding(0, 2, 0, 4),
            Padding = new Padding(S(6), S(1), S(6), S(1)),
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point)
        };
        b.FlatAppearance.BorderColor = enabled ? Accent : CardBorder;
        b.Click += (_, _) => { MarkActive(); try { onClick(); } catch { } };
        return b;
    }

    private void BuildSourceTab(CellGuideSnapshot s, int width)
    {
        if (s.Zone == CellZone.None) { AddRow(BuildBannerCard("guide.banner.noSelection", width)); return; }
        if (s.Zone != CellZone.Data) { AddRow(BuildBannerCard("guide.banner.outside", width)); return; }
        int inner = CardInner(width);

        // ---- 1. Data Source ----
        var ds = NewCard(width);
        ds.Controls.Add(MakeSectionHeader(Loc.T("guide.source.card.dataSource"), inner));
        if (!string.IsNullOrWhiteSpace(s.OriginDisplayName))
        {
            ds.Controls.Add(MakeLabel(s.OriginDisplayName!, inner, TextPrimary, bold: true));
            if (!string.IsNullOrWhiteSpace(s.SourceSummaryNote))
                ds.Controls.Add(MakeLabel(s.SourceSummaryNote!, inner, TextMuted));
        }
        else if (!string.IsNullOrWhiteSpace(s.SourceSummaryNote))
            ds.Controls.Add(MakeLabel(s.SourceSummaryNote!, inner, TextMuted));
        bool hasLive = !string.IsNullOrWhiteSpace(s.LiveOriginKind);
        bool hasRowSrc = !hasLive && !string.IsNullOrWhiteSpace(s.LiveRowSource);
        bool hasFile = !hasLive && !hasRowSrc && s.SupportsAiOrFileInput
            && (s.LinkedFile != null || !string.IsNullOrWhiteSpace(s.RowFileSlotText) || s.OriginalSourceFile != null);
        if (hasLive)
        {
            if (s.ProvenanceTags.Count > 0)
                ds.Controls.Add(BuildTagPanel(s.ProvenanceTags, inner));
            else
                ds.Controls.Add(MakeLabel(s.LiveOriginKind!, inner, TextPrimary, bold: true));
            if (!string.IsNullOrWhiteSpace(s.ProvenanceHeadline))
                ds.Controls.Add(MakeLabel(s.ProvenanceHeadline!, inner, TextMuted));
        }
        else if (hasRowSrc)
        {
            ds.Controls.Add(MakeLabel(s.LiveRowSource!, inner, TextPrimary, bold: true));
            if (!string.IsNullOrWhiteSpace(s.ProvenanceHeadline))
                ds.Controls.Add(MakeLabel(s.ProvenanceHeadline!, inner, TextMuted));
        }
        else if (hasFile)
        {
            var tags = new List<ProvenanceTag> { new(Loc.Tip("guide.input.tag.file"), ProvenanceTagTone.File) };
            string? ex = s.FileExtractorName;
            if (string.Equals(ex, SKSB_App.Core.Types.Attributes.FileExtractors.LetterIJob, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(ex, SKSB_App.Core.Types.Attributes.FileExtractors.ClaimImport, StringComparison.OrdinalIgnoreCase))
                tags.Add(new(Loc.Tip("guide.input.tag.ai"), ProvenanceTagTone.File));
            ds.Controls.Add(BuildTagPanel(tags, inner));
            string fname = s.LinkedFile?.DisplayName ?? s.OriginalSourceFile?.DisplayName ?? s.RowFileSlotText ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(fname))
                ds.Controls.Add(MakeLabel(StripUnsuitableGlyphs(fname), inner, TextMuted));
        }
        else
        {
            if (!string.IsNullOrWhiteSpace(s.StaticOriginKind))
                ds.Controls.Add(MakeLabel(s.StaticOriginKind, inner, TextPrimary, bold: true));
            if (!string.IsNullOrWhiteSpace(s.ProvenanceRuleLine))
                ds.Controls.Add(MakeLabel(s.ProvenanceRuleLine!, inner, TextMuted));
        }
        if (s.SourceJumps.Count == 0 && !hasLive && !hasRowSrc && !hasFile
            && string.IsNullOrWhiteSpace(s.OriginDisplayName) && string.IsNullOrWhiteSpace(s.SourceSummaryNote))
            ds.Controls.Add(MakeLabel(Loc.T("guide.source.noSources"), inner, TextMuted, italic: true));
        if (!s.ShowSourceFilesCard && !string.IsNullOrWhiteSpace(s.SourceFilesHiddenReason))
            ds.Controls.Add(MakeLabel(s.SourceFilesHiddenReason!, inner, TextMuted, size: 8F, italic: true));
        foreach (var j in s.SourceJumps)
        {
            string text = string.IsNullOrWhiteSpace(j.ValuePreview) ? j.Label : $"{j.Label} = {j.ValuePreview}";
            ds.Controls.Add(MakeLabel(text, inner, TextPrimary));
            if (j.CustomAction != null)
            {
                var action = j.CustomAction;
                ds.Controls.Add(MakeActionButton(j.ActionLabel ?? Loc.T("guide.source.btn.jump"), true, () => action()));
            }
            else if (!string.IsNullOrWhiteSpace(j.TargetColumnHeader))
            {
                var item = j;
                int rowIdx = s.RowIndexInTable;
                ds.Controls.Add(MakeActionButton(Loc.T("guide.source.btn.jump"), true, () => JumpTo(item, rowIdx, item.TargetSheetRow)));
            }
        }
        AddRow(ds);

        // ---- 1b. Change History (append-only old → new) ----
        if (s.HistoryEntries.Count > 0)
        {
            var hc = NewCard(width);
            hc.Controls.Add(MakeSectionHeader("Change History", inner));
            foreach (var h in s.HistoryEntries)
            {
                string when = DateTimeOffset.TryParse(h.ChangedAt, System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.AssumeUniversal, out var dto)
                    ? dto.ToLocalTime().ToString("yyyy-MM-dd HH:mm", System.Globalization.CultureInfo.InvariantCulture)
                    : "?";
                string by = string.IsNullOrWhiteSpace(h.ChangedBy) ? "?" : h.ChangedBy;
                hc.Controls.Add(MakeLabel($"{h.OldValue ?? "(new)"} → {h.NewValue ?? "—"}  ·  {by}  ·  {when}", inner, TextPrimary));
            }
            AddRow(hc);
        }

        // ---- 2. Linked file / original source ----
        if (s.ShowSourceFilesCard)
        {
        var fc = NewCard(width);
        fc.Controls.Add(MakeSectionHeader(Loc.T("guide.source.card.files"), inner));
        if (!string.IsNullOrWhiteSpace(s.EditedFromSummary))
        {
            var warn = MakeLabel($"{Loc.T("guide.source.editedBanner")}\n{s.EditedFromSummary}", inner, WarnFore);
            warn.BackColor = WarnBack;
            warn.Padding = new Padding(4, 2, 4, 2);
            fc.Controls.Add(warn);
        }
        if (s.OriginalSourceFile != null)
            fc.Controls.Add(MakeLabel(StripUnsuitableGlyphs(s.OriginalSourceFile.DisplayName), inner, TextPrimary, bold: true));
        string linkedRaw = s.LinkedFile?.DisplayName ?? s.RowFileSlotText ?? string.Empty;
        string linkedClean = StripUnsuitableGlyphs(linkedRaw);
        string linkedText = !string.IsNullOrWhiteSpace(linkedClean) ? linkedClean
            : s.LinkedFile != null ? linkedRaw : Loc.T("guide.source.noFile");
        fc.Controls.Add(MakeLabel(linkedText, inner, s.LinkedFile != null ? TextPrimary : TextMuted, bold: s.LinkedFile != null, italic: s.LinkedFile == null));
        string? entityId = s.EntityIdForFileTree;
        string? fileNameHint = null;
        if (!string.IsNullOrWhiteSpace(s.LinkedFile?.RelativePath)) fileNameHint = s.LinkedFile!.RelativePath.Trim();
        else
        {
            string dn = (StripUnsuitableGlyphs(s.LinkedFile?.DisplayName) ?? string.Empty).Trim();
            if (dn.Length > 0 && !dn.StartsWith("File #", StringComparison.OrdinalIgnoreCase)) fileNameHint = dn;
        }
        fc.Controls.Add(MakeActionButton(Loc.T("guide.source.btn.openFile"), !string.IsNullOrWhiteSpace(entityId) || !string.IsNullOrWhiteSpace(fileNameHint), () =>
        {
            string id = entityId ?? string.Empty;
            AppLogger.Info($"[GuideTaskPane] Show in Server Files clicked: entityId='{id}', fileHint='{fileNameHint}', table='{s.TableNameForApproval}'");
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { ManagerRibbonBase.FocusFileTreeEntity(id, subfolderHint: null, focusTree: true, refreshIfVisible: false, fileNameHint: fileNameHint); }
                catch (Exception ex) { AppLogger.Warn($"[GuideTaskPane] Show in Server Files failed: {ex.Message}"); }
            });
        }));
        fc.Controls.Add(MakeLabel(Loc.T("guide.source.serverFilesHint"), inner, TextMuted, size: 8F, italic: true));
        AddRow(fc);
        }

        // ---- 3. Approval ----
        if (s.SupportsRowApproval)
        {
            var ap = NewCard(width);
            ap.Controls.Add(MakeSectionHeader(Loc.T("guide.source.card.approval"), inner));
            bool hasBy = !string.IsNullOrWhiteSpace(s.RowApprovedBy);
            bool hasAt = !string.IsNullOrWhiteSpace(s.RowApprovedAt);
            string statusText = s.IsRowApproved
                ? (hasBy && hasAt ? Loc.Tip("guide.prov.approved", s.RowApprovedBy!, s.RowApprovedAt!)
                    : hasBy ? string.Format(Loc.T("history.label.approvedBy"), s.RowApprovedBy!) + "."
                    : hasAt ? string.Format(Loc.T("guide.source.approvedAtNoWho"), s.RowApprovedAt!)
                    : Loc.T("guide.source.approvedNoWho"))
                : s.RowHasRequiredFile ? Loc.T("guide.source.pendingApproval") : Loc.T("guide.source.draftNoFile");
            ap.Controls.Add(MakeLabel(statusText, inner, s.IsRowApproved ? TextPrimary : TextMuted));
            if (!string.IsNullOrWhiteSpace(s.CellTextColorState) && !string.IsNullOrWhiteSpace(s.CellTextColorReason))
            {
                Color tc = s.CellTextColorState switch
                {
                    "Amber" => ColorTranslator.FromOle(SKSB_App.Core.WorkbookSave.Provenance.ProvenanceApprovalStyler.UnapprovedFileAmberOle),
                    "Purple" => ColorTranslator.FromOle(SKSB_App.Core.WorkbookSave.Provenance.ProvenanceApprovalStyler.DraftNoFilePurpleOle),
                    "Grey" => ColorTranslator.FromOle(SKSB_App.Core.WorkbookSave.Provenance.ProvenanceApprovalStyler.RejectedGreyOle),
                    "Blue" => ColorTranslator.FromOle(SKSB_App.Core.WorkbookSave.Provenance.ProvenanceApprovalStyler.DefaultBlueOle),
                    _ => TextPrimary
                };
                ap.Controls.Add(MakeLabel(Loc.T("guide.source.color.label." + s.CellTextColorState!.ToLowerInvariant()), inner, tc, size: 8.25F, bold: true));
                ap.Controls.Add(MakeLabel(s.CellTextColorReason!, inner, TextMuted, size: 8.25F));
            }
            bool approved = s.IsRowApproved;
            var snapCopy = s;
            ap.Controls.Add(MakeActionButton(Loc.T(approved ? "guide.source.btn.unapprove" : "guide.source.btn.approve"), s.CanApproveRow,
                () => ToggleApproval(snapCopy, !approved)));
            ap.Controls.Add(MakeLabel(Loc.T("guide.source.saveNote"), inner, TextMuted, size: 8F, italic: true));
            AddRow(ap);
        }
    }

    /// <summary>Removes surrogate pairs (emoji), variation selectors and ZWJ that render as boxes in WinForms labels.</summary>
    private static string StripUnsuitableGlyphs(string? s)
    {
        if (string.IsNullOrEmpty(s)) return string.Empty;
        var sb = new StringBuilder(s.Length);
        foreach (char ch in s)
        {
            if (char.IsSurrogate(ch) || ch == '️' || ch == '‍' || ch == '⃣') continue;
            if (ch >= '←' && ch <= '⯿') continue; // arrows, symbols, dingbats, geometric shapes
            sb.Append(ch);
        }
        return sb.ToString().Trim();
    }

    /// <summary>Selects the target column on the same table row. Marshalled onto Excel's macro thread.</summary>
    private static void JumpTo(SourceJumpItem item, int rowIndex, int? targetSheetRow = null)
    {
        string? sheetName = item.TargetSheet, tableName = item.TargetTable, header = item.TargetColumnHeader;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic ws = !string.IsNullOrWhiteSpace(sheetName) ? app.Worksheets[sheetName] : app.ActiveSheet;
                if (!string.IsNullOrWhiteSpace(sheetName)) ws.Activate();
                dynamic? lo = null;
                foreach (dynamic t in ws.ListObjects)
                    if (string.Equals((string)t.Name, tableName, StringComparison.OrdinalIgnoreCase)) { lo = t; break; }
                if (lo == null) return;
                int col = 0, i = 0;
                foreach (dynamic c in lo.HeaderRowRange.Cells)
                {
                    i++;
                    if (string.Equals(Convert.ToString(c.Value2)?.Trim(), header, StringComparison.OrdinalIgnoreCase)) { col = i; break; }
                }
                if (col < 1) return;
                dynamic target;
                if (targetSheetRow.HasValue)
                {
                    int sheetCol = (int)lo.Range.Column + col - 1;
                    target = ws.Cells[targetSheetRow.Value, sheetCol];
                }
                else
                {
                    int r = Math.Max(1, rowIndex);
                    target = lo.DataBodyRange.Cells[r, col];
                }
                target.Select();
            }
            catch { }
        });
    }

    private void ToggleApproval(CellGuideSnapshot s, bool approve)
    {
        string? tableName = s.TableNameForApproval, rowKey = s.RowKeyForApproval, sheetName = s.SheetNameForApproval;
        int rowIdx = s.RowIndexInTable;
        if (string.IsNullOrWhiteSpace(tableName) || string.IsNullOrWhiteSpace(rowKey)) return;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic app = ExcelDnaUtil.Application;
                bool cellWritten = false;
                try
                {
                    dynamic ws = app.ActiveSheet;
                    if (!string.IsNullOrWhiteSpace(sheetName))
                    {
                        try { ws = app.Worksheets[sheetName]; } catch { ws = app.ActiveSheet; }
                    }
                    foreach (dynamic lo in ws.ListObjects)
                    {
                        if (!string.Equals((string)lo.Name, tableName, StringComparison.OrdinalIgnoreCase)) continue;
                        int reviewCol = 0, boolCol = 0, i = 0;
                        foreach (dynamic c in lo.HeaderRowRange.Cells)
                        {
                            i++;
                            string h = Convert.ToString(c.Value2)?.Trim() ?? string.Empty;
                            if (h.Equals("Review Status", StringComparison.OrdinalIgnoreCase)) reviewCol = i;
                            else if (boolCol == 0 && (h.Equals("Is Approved", StringComparison.OrdinalIgnoreCase) || h.Equals("Approved", StringComparison.OrdinalIgnoreCase))) boolCol = i;
                        }
                        // Edit hook (Provenance.Hooks) performs the file guard + ApproveRow/UnapproveRow + recolour.
                        if (reviewCol > 0)
                        {
                            lo.DataBodyRange.Cells[Math.Max(1, rowIdx), reviewCol].Value2 = approve ? "Approved" : "Pending_Review";
                            cellWritten = true;
                        }
                        else if (boolCol > 0)
                        {
                            lo.DataBodyRange.Cells[Math.Max(1, rowIdx), boolCol].Value2 = approve;
                            cellWritten = true;
                        }
                        break;
                    }
                }
                catch (Exception ex) { AppLogger.Warn($"[GuideTaskPane] ToggleApproval cell write failed: {ex.Message}"); }

                if (!cellWritten)
                {
                    string user = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
                    string? via = SKSB_App.Core.Integration.Auth.AuthContext.GetAccessSignature();
                    if (approve) SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.ApproveRow(tableName!, rowKey!, user, DateTime.UtcNow, via);
                    else SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.UnapproveRow(tableName!, rowKey!, user, DateTime.UtcNow, via);
                }

                var fresh = CellContextInspector.Inspect(app.ActiveSheet, app.Selection);
                UpdateContext(fresh);
            }
            catch (Exception ex) { AppLogger.Warn($"[GuideTaskPane] ToggleApproval failed: {ex.Message}"); }
        });
    }

    private void BuildTableSections(CellGuideSnapshot s, int width)
    {
        if (s.SelectedCellCount > 1)
            AddRow(MakeLabel(Loc.Tip("guide.banner.multi", s.SelectedCellCount, s.CellAddress), width, TextMuted, italic: true));

        int inner = CardInner(width, striped: true);

        // ---- Row workflow guidance (module-provided, e.g. Claim Manager Money Flow) ----
        if (s.Zone == CellZone.Data && !string.IsNullOrWhiteSpace(s.WorkflowGuidanceBody))
        {
            var wf = NewCard(width, showAccentStripe: true);
            if (!string.IsNullOrWhiteSpace(s.WorkflowGuidanceTitle))
                wf.Controls.Add(MakeLabel(s.WorkflowGuidanceTitle!, inner, TextPrimary, size: 11.5F, bold: true));
            wf.Controls.Add(MakeLabel(s.WorkflowGuidanceBody!, inner, TextPrimary));
            AddRow(wf);
        }
        var (displayName, description) = Loc.ResolveColumnGuide(s.TableName, s.ColumnHeader);
        string header = string.IsNullOrWhiteSpace(s.ColumnHeader) ? Loc.Tip("guide.label.unnamedColumn") : s.ColumnHeader!;
        string title = displayName ?? header;

        if ((s.Zone == CellZone.Header || s.Zone == CellZone.Data) &&
            (s.ProvenanceTags.Count > 0 || s.RowProvenanceTags.Count > 0
                || !string.IsNullOrWhiteSpace(s.ProvenanceHeadline) || !string.IsNullOrWhiteSpace(s.ProvenanceRuleLine)))
            AddRow(BuildProvenanceCard(s, width));

        // ---- Main field card (friendly, actionable) ----
        var card = NewCard(width, showAccentStripe: true);

        var headerRow = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = CardBack,
            Margin = new Padding(0, 0, 0, 2),
            Padding = Padding.Empty,
            MaximumSize = new Size(inner, 0)
        };

        var titleLabel = MakeLabel(title, inner, TextPrimary, size: 12.5F, bold: true);
        titleLabel.Margin = new Padding(0, 0, 8, 2);
        if (ResolveColumnLocKey(s.TableName, s.ColumnHeader, "name") is { } nameKey)
            titleLabel.Tag = TooltipTag(nameKey);
        headerRow.Controls.Add(titleLabel);

        if (s.Zone == CellZone.Data || s.Zone == CellZone.Total)
        {
            var pill = BuildRolePill(s);
            pill.Margin = new Padding(0, 4, 0, 2);
            headerRow.Controls.Add(pill);
        }
        card.Controls.Add(headerRow);

        if (!string.IsNullOrWhiteSpace(description))
        {
            var descLabel = MakeLabel(description!, inner, TextMuted);
            if (ResolveColumnLocKey(s.TableName, s.ColumnHeader, "desc") is { } descKey)
                descLabel.Tag = TooltipTag(descKey);
            card.Controls.Add(descLabel);
        }

        if (s.Zone == CellZone.Header)
            card.Controls.Add(MakeBannerLine("guide.banner.header", inner));
        else if (s.Zone == CellZone.Total)
            card.Controls.Add(MakeBannerLine("guide.banner.total", inner));
        else if (s.Zone == CellZone.Data)
            AddFriendlyGuidance(card, s, inner);

        card.Controls.Add(BuildInspectToggle(inner, CardBack, topMargin: 6));
        AddRow(card);

        if (_showDetailedInspect)
            BuildDetailSections(s, width, header, title);
    }

    /// <summary>Where-this-value-comes-from card (pure managed strings from the snapshot; zero COM calls).</summary>
    private Control BuildProvenanceCard(CellGuideSnapshot s, int width)
    {
        int inner = CardInner(width, striped: true);
        var card = NewCard(width, showAccentStripe: true);
        card.Controls.Add(MakeLabel(Loc.Tip("guide.prov.card.title"), inner, TextPrimary, size: 11.5F, bold: true));

        string kind = s.StaticOriginKind;
        string fileHint = string.IsNullOrWhiteSpace(s.RequiredFileHeader) ? string.Empty : s.RequiredFileHeader!;
        var origins = new List<ProvenanceTag>();
        void Add(string text, ProvenanceTagTone tone, string? tip = null) =>
            origins.Add(new ProvenanceTag(text, tone, tip));
        string Lock() => Loc.Tip("guide.prov.tag.locked");
        string Over() => Loc.Tip("guide.prov.tag.overridable");

        if (kind == "Derived")
        {
            Add(Loc.Tip(s.HasExcelFormula ? "guide.prov.tag.calculated" : "guide.prov.tag.lookup"), ProvenanceTagTone.Derived);
            Add(Lock(), ProvenanceTagTone.Locked);
        }
        else if (kind == "SystemId")
        {
            Add(Loc.Tip("guide.input.tag.systemId"), ProvenanceTagTone.Auto);
            Add(Lock(), ProvenanceTagTone.Locked);
        }
        else if (kind == "FileSlot")
            Add(Loc.Tip("guide.input.tag.fileAttachment"), ProvenanceTagTone.File);
        else if (kind == "ExternalSystem")
        {
            Add(Loc.Tip("guide.prov.tag.external"), ProvenanceTagTone.External, s.ProvenanceRuleLine);
            Add(s.AllowManualOverride ? Over() : Lock(), s.AllowManualOverride ? ProvenanceTagTone.Overridable : ProvenanceTagTone.Locked);
        }
        else if (s.SupportsAiOrFileInput)
        {
            if (kind == "FromFile")
            {
                Add(Loc.Tip("guide.input.tag.file"), ProvenanceTagTone.File, fileHint);
                string? ex = s.FileExtractorName;
                if (string.Equals(ex, SKSB_App.Core.Types.Attributes.FileExtractors.LetterIJob, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(ex, SKSB_App.Core.Types.Attributes.FileExtractors.ClaimImport, StringComparison.OrdinalIgnoreCase))
                    Add(Loc.Tip("guide.input.tag.ai"), ProvenanceTagTone.File, fileHint);
                Add(s.AllowManualOverride ? Over() : Lock(), s.AllowManualOverride ? ProvenanceTagTone.Overridable : ProvenanceTagTone.Locked);
            }
            else
            {
                if (kind == "Default") Add(Loc.Tip("guide.prov.tag.default"), ProvenanceTagTone.Default);
                else Add(Loc.Tip("guide.input.tag.manual"), ProvenanceTagTone.Manual);
                Add(Loc.Tip("guide.input.tag.file"), ProvenanceTagTone.File, fileHint);
            }
        }
        else if (kind == "Default")
        {
            Add(Loc.Tip("guide.prov.tag.default"), ProvenanceTagTone.Default);
            Add(s.AllowManualOverride ? Over() : Lock(), s.AllowManualOverride ? ProvenanceTagTone.Overridable : ProvenanceTagTone.Locked);
        }
        else
            Add(Loc.Tip("guide.input.tag.manual"), ProvenanceTagTone.Manual);

        card.Controls.Add(BuildTagPanel(origins, inner));
        if (kind == "Derived" && !string.IsNullOrWhiteSpace(s.ProvenanceRuleLine))
            card.Controls.Add(MakeLabel(s.ProvenanceRuleLine!, inner, TextMuted));

        if (!s.IsLocked && kind != "Derived" && kind != "SystemId" && kind != "FileSlot")
        {
            var fields = new List<ProvenanceTag>();
            if (s.IsMultiSelect) fields.Add(new ProvenanceTag(Loc.Tip("guide.input.type.multiSelect"), ProvenanceTagTone.Manual));
            else if (s.HasDropdown) fields.Add(new ProvenanceTag(Loc.Tip("guide.input.type.dropdown"), ProvenanceTagTone.Manual));
            fields.Add(new ProvenanceTag(
                Loc.Tip(s.IsDateColumn ? "guide.input.type.date" : s.IsNumericColumn ? "guide.input.type.number" : "guide.input.type.text"),
                ProvenanceTagTone.Overridable));
            fields.Add(new ProvenanceTag(
                Loc.Tip(s.IsRequired ? "guide.input.req.required" : s.IsWarningOnly ? "guide.input.req.warning" : "guide.input.req.optional"),
                s.IsRequired || s.IsWarningOnly ? ProvenanceTagTone.Pending : ProvenanceTagTone.Overridable));
            if (!string.IsNullOrWhiteSpace(s.ExcelNumberFormat) && !string.Equals(s.ExcelNumberFormat, "General", StringComparison.OrdinalIgnoreCase))
                fields.Add(new ProvenanceTag(s.ExcelNumberFormat!, ProvenanceTagTone.Overridable));
            if (s.HasDefaultValue && !string.IsNullOrWhiteSpace(s.DefaultKindDescription))
                fields.Add(new ProvenanceTag(s.DefaultKindDescription!, ProvenanceTagTone.Default));
            card.Controls.Add(BuildTagPanel(fields, inner));
        }
        return card;
    }

    private Control BuildTagPanel(List<ProvenanceTag> tags, int width)
    {
        var panel = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = CardBack,
            Margin = new Padding(0, 4, 0, 0),
            MaximumSize = new Size(width, 0)
        };
        foreach (var tag in tags)
        {
            if (string.IsNullOrWhiteSpace(tag.Text)) continue;
            var badge = MakeBadge(tag.Text, ToneColors(tag.Tone));
            if (!string.IsNullOrWhiteSpace(tag.TooltipText))
            {
                try { _provenanceTip.SetToolTip(badge, tag.TooltipText); } catch { }
            }
            panel.Controls.Add(badge);
        }
        return panel;
    }

    private static (Color Back, Color Fore) ToneColors(ProvenanceTagTone tone) => tone switch
    {
        ProvenanceTagTone.Manual => BadgeDropdown,
        ProvenanceTagTone.Auto => BadgeSync,
        ProvenanceTagTone.File => BadgeType,
        ProvenanceTagTone.External => BadgeWarning,
        ProvenanceTagTone.Derived => BadgeSync,
        ProvenanceTagTone.Approved => BadgeApproved,
        ProvenanceTagTone.Pending => BadgeWarning,
        ProvenanceTagTone.Draft => BadgeDraft,
        ProvenanceTagTone.Default => BadgeAutoDefault,
        ProvenanceTagTone.Locked => BadgeLocked,
        ProvenanceTagTone.Overridable => BadgeOptional,
        _ => BadgeOptional
    };

    /// <summary>Concise "How it's calculated / filled / to enter" + "What it affects" lines for a data cell.</summary>
    private static void AddFriendlyGuidance(FlowLayoutPanel card, CellGuideSnapshot s, int inner)
    {
        bool isOutput = s.IsLocked || s.HasExcelFormula || s.SyncedFromSources.Count > 0;
        if (isOutput)
        {
            if (ResolveColumnLocKey(s.TableName, s.ColumnHeader, "source") is { } sourceKey &&
                Loc.TryTip(sourceKey, out string evalSource) && !string.IsNullOrWhiteSpace(evalSource))
            {
                string headingKey = IsStaffIdentityColumn(s.ColumnHeader) ? "guide.friendly.howFilled" : "guide.friendly.howCalculated";
                card.Controls.Add(MakeMiniHeading(Loc.Tip(headingKey), inner, headingKey));
                var sourceLabel = MakeLabel(evalSource, inner, TextPrimary);
                sourceLabel.Tag = TooltipTag(sourceKey);
                card.Controls.Add(sourceLabel);
                return;
            }

            bool isCalculated = s.IsStrictlyCalculated || s.HasExcelFormula ||
                                s.CalculatedFromSources.Count > 0 || s.RollupDescriptions.Count > 0;

            string line;
            string lineKey;
            if (s.CalculatedFromSources.Count > 0)
            {
                lineKey = "guide.friendly.calcFrom";
                line = Loc.Tip(lineKey, JoinHeaders(s.TableName, s.CalculatedFromSources));
            }
            else if (s.RollupDescriptions.Count > 0)
            {
                lineKey = "guide.friendly.rollupFrom";
                line = Loc.Tip(lineKey, string.Join(", ", s.RollupDescriptions.Select(FriendlyRollupName).Distinct(StringComparer.OrdinalIgnoreCase)));
            }
            else if (s.SyncedFromSources.Count > 0)
            {
                lineKey = "guide.friendly.syncedFrom";
                line = Loc.Tip(lineKey, JoinHeaders(s.TableName, s.SyncedFromSources));
            }
            else if (!string.IsNullOrWhiteSpace(s.FormulaHint))
            {
                lineKey = "guide.friendly.formula";
                line = Loc.Tip(lineKey, s.FormulaHint!);
            }
            else
            {
                lineKey = "guide.friendly.autoManaged";
                line = Loc.Tip(lineKey);
            }

            string outHeadingKey = isCalculated ? "guide.friendly.howCalculated" : "guide.friendly.howFilled";
            card.Controls.Add(MakeMiniHeading(Loc.Tip(outHeadingKey), inner, outHeadingKey));
            card.Controls.Add(MakeTaggedLabel(line, inner, TextPrimary, lineKey));
            return;
        }

        card.Controls.Add(MakeMiniHeading(Loc.Tip("guide.friendly.howToEnter"), inner, "guide.friendly.howToEnter"));
        card.Controls.Add(MakeLabel(BuildEnterLine(s), inner, TextPrimary));

        if (s.AffectedColumns.Count > 0)
        {
            card.Controls.Add(MakeMiniHeading(Loc.Tip("guide.friendly.whatAffects"), inner, "guide.friendly.whatAffects"));
            card.Controls.Add(MakeTaggedLabel(Loc.Tip("guide.friendly.affects", JoinHeaders(s.TableName, s.AffectedColumns)), inner, TextPrimary, "guide.friendly.affects"));
        }
    }

    /// <summary>One friendly line: how to fill the cell, an optional date rule, then default / required / optional.</summary>
    private static string BuildEnterLine(CellGuideSnapshot s)
    {
        var parts = new List<string>(3);

        if (s.IsMultiSelect) parts.Add(Loc.Tip("guide.friendly.enter.multiselect"));
        else if (s.HasDropdown) parts.Add(Loc.Tip("guide.friendly.enter.dropdown"));
        else if (FormatExample(s) is { } example) parts.Add(Loc.Tip("guide.friendly.enter.example", example));

        if (!string.IsNullOrWhiteSpace(s.DateMustBeGreaterThanHeader))
        {
            string refName = ColumnName(s.TableName, s.DateMustBeGreaterThanHeader!);
            parts.Add(Loc.Tip(s.DateMustBeGreaterThanAllowEqual ? "guide.friendly.enter.dateOnOrAfter" : "guide.friendly.enter.dateAfter", refName));
        }

        if (s.HasDefaultValue) parts.Add(Loc.Tip("guide.friendly.enter.autoDefault"));
        else if (s.IsRequired) parts.Add(Loc.Tip("guide.friendly.enter.required"));
        else if (s.HasRule) parts.Add(Loc.Tip("guide.friendly.enter.optional"));

        if (parts.Count == 0) parts.Add(Loc.Tip("guide.friendly.enter.free"));
        return string.Join(" ", parts.Take(3));
    }

    /// <summary>"Maintenances (Cost, Parts)" -> translated table display name when one exists, else the raw collection name.</summary>
    private static string FriendlyRollupName(string description)
    {
        int paren = description.IndexOf(" (", StringComparison.Ordinal);
        string baseName = (paren > 0 ? description[..paren] : description).Trim();
        if (baseName.Length == 0) return description;

        string display = Loc.TableDisplayName(baseName);
        if (!string.Equals(display, baseName, StringComparison.Ordinal)) return display;

        if (!baseName.EndsWith("Table", StringComparison.OrdinalIgnoreCase))
        {
            string asTable = baseName + "Table";
            string tableDisplay = Loc.TableDisplayName(asTable);
            if (!string.Equals(tableDisplay, asTable, StringComparison.Ordinal)) return tableDisplay;
        }
        return baseName;
    }

    /// <summary>Full technical properties shown under "Inspect cell details".</summary>
    private void BuildDetailSections(CellGuideSnapshot s, int width, string header, string title)
    {
        int inner = CardInner(width);

        // ---- Location strip ----
        string? originalHeader = !string.Equals(title, header, StringComparison.OrdinalIgnoreCase) ? header : null;
        AddRow(BuildContextStrip(s, width, originalHeader));

        // ---- Status badges + field tips + current value ----
        if (s.Zone == CellZone.Data || s.Zone == CellZone.Total || s.Zone == CellZone.Header)
        {
            var status = NewCard(width);
            var statusHeader = MakeSectionHeader(Loc.Tip("guide.inspect.status"), inner);
            statusHeader.Tag = TooltipTag("guide.inspect.status");
            status.Controls.Add(statusHeader);
            if (s.Zone == CellZone.Data || s.Zone == CellZone.Total)
                status.Controls.Add(BuildBadges(s, inner));
            foreach (string tip in BuildFieldTips(s))
                status.Controls.Add(MakeLabel("• " + tip, inner, TextPrimary));
            if (s.Zone == CellZone.Data)
            {
                string value = string.IsNullOrEmpty(s.CurrentValuePreview) ? Loc.Tip("guide.label.empty") : s.CurrentValuePreview!;
                status.Controls.Add(MakeLabel(Loc.Tip("guide.label.currentValue", value), inner, TextMuted));
            }
            if (status.Controls.Count > 1) AddRow(status);
            else status.Dispose();
        }

        // ---- Rules & format ----
        if (s.Zone == CellZone.Data)
        {
            var rules = BuildRuleLines(s);
            if (rules.Count > 0)
            {
                var card = NewCard(width);
                var rulesHeader = MakeSectionHeader(Loc.Tip("guide.section.rules"), inner);
                rulesHeader.Tag = TooltipTag("guide.section.rules");
                card.Controls.Add(rulesHeader);
                foreach (string line in rules)
                    card.Controls.Add(MakeLabel("• " + line, inner, TextPrimary));
                AddRow(card);
            }
        }

        // ---- Table nature ----
        if (s.TableNature.HasValue)
        {
            var card = NewCard(width);
            var tableHeader = MakeSectionHeader(Loc.Tip("guide.section.table"), inner);
            tableHeader.Tag = TooltipTag("guide.section.table");
            card.Controls.Add(tableHeader);
            string natureKey = s.TableNature.Value == TableNature.Additive ? "additive" : "absolute";
            card.Controls.Add(MakeTaggedLabel(Loc.Tip($"guide.nature.{natureKey}.desc"), inner, TextPrimary, $"guide.nature.{natureKey}.desc"));
            if (s.IsHistoryPreservingTable)
                card.Controls.Add(MakeTaggedLabel(Loc.Tip("guide.nature.history.desc"), inner, TextMuted, "guide.nature.history.desc"));
            AddRow(card);
        }

        // ---- Bottom convenience collapse link ----
        AddRow(BuildInspectToggle(width, PaneBack, topMargin: 0));
    }

    private Label BuildRolePill(CellGuideSnapshot s)
    {
        string key;
        (Color Back, Color Fore) colors;
        if (s.IsStrictlyCalculated || s.IsReadOnly || s.HasExcelFormula) { key = "guide.role.readonly"; colors = BadgeLocked; }
        else if (s.IsRequired) { key = "guide.role.required"; colors = BadgeRequired; }
        else { key = "guide.role.input"; var pal = CurrentPalette; colors = (pal.Tint80, pal.Dark50); }

        var pill = MakeBadge(Loc.Tip(key), colors);
        pill.Tag = TooltipTag(key);
        return pill;
    }

    private LinkLabel BuildInspectToggle(int width, Color back, int topMargin)
    {
        var link = new LinkLabel
        {
            Text = Loc.Tip(_showDetailedInspect ? "guide.inspect.hide" : "guide.inspect.show"),
            AutoSize = true,
            MaximumSize = new Size(width, 0),
            BackColor = back,
            LinkColor = CurrentPalette.Dark50,
            ActiveLinkColor = CurrentPalette.Dark50,
            LinkBehavior = LinkBehavior.HoverUnderline,
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point),
            Margin = new Padding(0, topMargin, 0, 4),
            UseMnemonic = false,
            Tag = TooltipTag(_showDetailedInspect ? "guide.inspect.hide" : "guide.inspect.show")
        };
        link.LinkClicked += OnInspectToggleClicked;
        return link;
    }

    private void OnInspectToggleClicked(object? sender, LinkLabelLinkClickedEventArgs e)
    {
        _showDetailedInspect = !_showDetailedInspect;
        MarkActive();
        try { BeginInvoke(new Action(Render)); } catch { }
    }

    // =========================================================================
    // 3b. SCREEN-PICKER LOCALIZATION TAGS ("tooltips::<key>")
    // =========================================================================
    private const string TooltipTagPrefix = "tooltips::";

    /// <summary>Marks a logical card so the screen picker scopes proximity to it (matches Dictionary.ScreenPicker).</summary>
    private const string PickerCardTag = "picker::card";

    private static string TooltipTag(string key) => TooltipTagPrefix + key;

    /// <summary>Snapshot currently rendered by the pane (pure managed data).</summary>
    public CellGuideSnapshot CurrentSnapshot => _snapshot;

    /// <summary>Spotlight tip key currently shown, or null when the tip is hidden.</summary>
    public string? CurrentSpotlightTipKey { get; private set; }

    /// <summary>
    /// Resolves the dictionary key that supplies a column's name / desc: <c>col.&lt;table&gt;.&lt;col&gt;.&lt;suffix&gt;</c>
    /// when it exists, else <c>col.&lt;col&gt;.&lt;suffix&gt;</c>. Null when the column header is blank.
    /// </summary>
    private static string? ResolveColumnLocKey(string? tableName, string? columnHeader, string suffix)
    {
        string normCol = NormalizeLocKeyPart(columnHeader);
        if (normCol.Length == 0) return null;
        string normTable = NormalizeLocKeyPart(tableName);
        if (normTable.Length > 0)
        {
            string tableKey = $"col.{normTable}.{normCol}.{suffix}";
            if (Loc.TryTip(tableKey, out _)) return tableKey;
        }
        return $"col.{normCol}.{suffix}";
    }

    private static bool IsStaffIdentityColumn(string? columnHeader) =>
        NormalizeLocKeyPart(columnHeader) is "staffid" or "staffname";

    /// <summary>Mirrors Loc's key normalization: lower-case ASCII letters and digits only ("Staff ID" -> "staffid").</summary>
    private static string NormalizeLocKeyPart(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var sb = new StringBuilder(raw.Length);
        foreach (char ch in raw)
        {
            if ((ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9')) sb.Append(ch);
            else if (ch >= 'A' && ch <= 'Z') sb.Append(char.ToLowerInvariant(ch));
        }
        return sb.ToString();
    }

    // =========================================================================
    // 4. CONTENT SYNTHESIS (plain-language guidance from rule metadata)
    // =========================================================================
    private static List<string> BuildFieldTips(CellGuideSnapshot s)
    {
        var tips = new List<string>();
        if (s.Zone == CellZone.Header)
        {
            tips.Add(Loc.Tip("guide.tip.header.sort"));
            return tips;
        }
        if (s.Zone != CellZone.Data) return tips;

        if (s.IsStrictlyCalculated || s.IsReadOnly) tips.Add(Loc.Tip("guide.tip.readonly"));
        else if (s.HasRule)
        {
            if (s.IsRequired) tips.Add(Loc.Tip("guide.tip.required"));
            else if (s.IsWarningOnly) tips.Add(Loc.Tip("guide.tip.warningOnly"));
            else tips.Add(Loc.Tip("guide.tip.optional"));
        }

        if (!s.IsLocked && s.HasDropdown) tips.Add(Loc.Tip("guide.tip.dropdown"));
        if (!s.IsLocked && s.IsMultiSelect) tips.Add(Loc.Tip("guide.tip.multiselect"));
        if (s.SyncedFromSources.Count > 0) tips.Add(Loc.Tip("guide.tip.syncTarget", JoinHeaders(s.TableName, s.SyncedFromSources)));
        if (s.SyncTargets.Count > 0) tips.Add(Loc.Tip("guide.tip.syncSource", JoinHeaders(s.TableName, s.SyncTargets)));
        if (s.HasExcelFormula && !s.IsStrictlyCalculated) tips.Add(Loc.Tip("guide.tip.excelFormula"));
        return tips;
    }

    private static List<string> BuildRuleLines(CellGuideSnapshot s)
    {
        var lines = new List<string>();

        string? format = FormatDescription(s);
        if (format != null) lines.Add(Loc.Tip("guide.label.format", format));
        string? example = FormatExample(s);
        if (example != null && !s.IsLocked) lines.Add(Loc.Tip("guide.label.example", example));

        if (!string.IsNullOrWhiteSpace(s.DateMustBeGreaterThanHeader))
        {
            string refName = ColumnName(s.TableName, s.DateMustBeGreaterThanHeader!);
            lines.Add(Loc.Tip(s.DateMustBeGreaterThanAllowEqual ? "guide.tip.dateRuleEqual" : "guide.tip.dateRule", refName));
        }

        if (s.DefaultKindDescription is { } def && !s.IsLocked) lines.Add(def);
        if (!string.IsNullOrWhiteSpace(s.FormulaHint)) lines.Add(Loc.Tip("guide.label.formula", s.FormulaHint!));

        if (!string.IsNullOrWhiteSpace(s.ExcelValidationMessage))
        {
            string text = string.IsNullOrWhiteSpace(s.ExcelValidationTitle)
                ? s.ExcelValidationMessage!
                : $"{s.ExcelValidationTitle}: {s.ExcelValidationMessage}";
            lines.Add(Loc.Tip("guide.label.excelNote", text));
        }
        return lines;
    }

    private static string? FormatDescription(CellGuideSnapshot s)
    {
        string? key = FormatDescriptionKey(s);
        return key == null ? null : Loc.Tip(key);
    }

    /// <summary>Dictionary key (<c>guide.format.*</c>) of the format description for a column, or null.</summary>
    internal static string? FormatDescriptionKey(CellGuideSnapshot s)
    {
        string? key = s.FormatKind switch
        {
            ColumnFormatKind.Text => "guide.format.text",
            ColumnFormatKind.Integer => "guide.format.integer",
            ColumnFormatKind.Id => "guide.format.id",
            ColumnFormatKind.Decimal => "guide.format.decimal",
            ColumnFormatKind.Currency => "guide.format.currency",
            ColumnFormatKind.PricePerLiter => "guide.format.pricePerLiter",
            ColumnFormatKind.Liters => "guide.format.liters",
            ColumnFormatKind.Kilometers => "guide.format.kilometers",
            ColumnFormatKind.Hours => "guide.format.hours",
            ColumnFormatKind.Shifts => "guide.format.shifts",
            ColumnFormatKind.Years => "guide.format.years",
            ColumnFormatKind.Days => "guide.format.days",
            ColumnFormatKind.OdometerDynamic => "guide.format.odometer",
            ColumnFormatKind.CurrencyPerHour => "guide.format.currencyPerHour",
            ColumnFormatKind.WageDynamic => "guide.format.wage",
            ColumnFormatKind.Date => "guide.format.date",
            ColumnFormatKind.Time => "guide.format.time",
            _ => null
        };
        if (key == null && s.IsDateColumn) key = "guide.format.date";
        if (key == null && s.IsNumericColumn) key = "guide.format.number";
        return key;
    }

    private static string? FormatExample(CellGuideSnapshot s)
    {
        string? key = FormatExampleKey(s);
        return key == null ? null : Loc.Tip(key);
    }

    /// <summary>Dictionary key (<c>guide.example.*</c>) of the example value for a column, or null.</summary>
    internal static string? FormatExampleKey(CellGuideSnapshot s)
    {
        string? key = s.FormatKind switch
        {
            ColumnFormatKind.Integer or ColumnFormatKind.Years or ColumnFormatKind.Days => "guide.example.integer",
            ColumnFormatKind.Decimal or ColumnFormatKind.Liters or ColumnFormatKind.Hours
                or ColumnFormatKind.Kilometers or ColumnFormatKind.Shifts => "guide.example.decimal",
            ColumnFormatKind.Currency or ColumnFormatKind.PricePerLiter
                or ColumnFormatKind.CurrencyPerHour or ColumnFormatKind.WageDynamic => "guide.example.currency",
            ColumnFormatKind.Date => "guide.example.date",
            ColumnFormatKind.Time => "guide.example.time",
            _ => null
        };
        if (key == null && s.IsDateColumn) key = "guide.example.date";
        return key;
    }

    private static string ColumnName(string? tableName, string header)
        => Loc.ResolveColumnGuide(tableName, header).DisplayName ?? header;

    private static string JoinHeaders(string? tableName, IEnumerable<string> headers)
        => string.Join(", ", headers.Select(h => ColumnName(tableName, h)));

    // =========================================================================
    // 5. BUILDING BLOCKS
    // =========================================================================
    private void AddRow(Control control)
    {
        _content.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _content.Controls.Add(control, 0, _content.RowStyles.Count - 1);
    }

    private static int CardInner(int width, bool striped = false) => Math.Max(120, width - (striped ? 29 : 26));

    private FlowLayoutPanel NewCard(int width, bool showAccentStripe = false)
    {
        var palette = CurrentPalette;
        var card = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = CardBack,
            Padding = showAccentStripe ? new Padding(13, 8, 10, 8) : new Padding(10, 8, 10, 8),
            Margin = new Padding(0, 0, 0, 8),
            MinimumSize = new Size(width, 0),
            MaximumSize = new Size(width, 0),
            Tag = PickerCardTag
        };
        if (showAccentStripe)
        {
            card.Paint += (_, e) =>
            {
                using var bar = new SolidBrush(palette.Base);
                e.Graphics.FillRectangle(bar, 0, 0, 4, card.Height);
            };
        }
        card.Paint += PaintCardBorder;
        return card;
    }

    private static void PaintCardBorder(object? sender, PaintEventArgs e)
    {
        if (sender is not Control c) return;
        using var pen = new Pen(CardBorder);
        e.Graphics.DrawRectangle(pen, 0, 0, c.Width - 1, c.Height - 1);
    }

    private static void PaintAccentCard(Control c, PaintEventArgs e, GuideManagerPalette palette)
    {
        using (var bar = new SolidBrush(palette.Base))
            e.Graphics.FillRectangle(bar, 0, 0, 4, c.Height);
        using var pen = new Pen(palette.SubTopic40);
        e.Graphics.DrawRectangle(pen, 0, 0, c.Width - 1, c.Height - 1);
    }

    private static bool TryParseCellRow(string? address, out int row)
    {
        row = 0;
        if (string.IsNullOrWhiteSpace(address)) return false;
        int end = address.Length;
        int colon = address.IndexOf(':');
        if (colon >= 0) end = colon;

        int i = end - 1;
        while (i >= 0 && char.IsDigit(address[i])) i--;
        int start = i + 1;
        if (start >= end) return false;
        return int.TryParse(address.AsSpan(start, end - start), out row);
    }

    private (string TipKey, bool IsContextual) ResolveSpotlightTip()
    {
        if (!_preferGeneralTipForCurrentCell)
        {
            string? trigger = null;
            string? builtInKey = null;

            if (ServerEnvironment.IsOffline)
            {
                trigger = "offline";
                builtInKey = "guide.spotlight.ctx.offline";
            }
            else if (string.Equals(_snapshot.TableName, "DailyAttendanceTable", StringComparison.OrdinalIgnoreCase))
            {
                trigger = "daily_attendance";
                builtInKey = "guide.spotlight.ctx.daily_attendance";
            }
            else if (string.Equals(_snapshot.TableName, "StaffSummaryTable", StringComparison.OrdinalIgnoreCase))
            {
                trigger = "staff_summary";
                builtInKey = "guide.spotlight.ctx.staff_summary";
            }
            else if (string.Equals(_snapshot.TableName, "VehicleSummaryTable", StringComparison.OrdinalIgnoreCase))
            {
                trigger = "vehicle_summary";
                builtInKey = "guide.spotlight.ctx.vehicle_summary";
            }
            else if (string.Equals(_snapshot.TableName, "ProjectSummaryTable", StringComparison.OrdinalIgnoreCase))
            {
                trigger = "project_summary";
                builtInKey = "guide.spotlight.ctx.project_summary";
            }
            else if (string.Equals(_snapshot.TableName, "ClaimSummaryTable", StringComparison.OrdinalIgnoreCase))
            {
                trigger = "claim_summary";
                builtInKey = "guide.spotlight.ctx.claim_summary";
            }
            else if (string.Equals(_snapshot.TableName, "ClaimTypesTable", StringComparison.OrdinalIgnoreCase))
            {
                trigger = "claim_types";
                builtInKey = "guide.spotlight.ctx.claim_types";
            }
            else if (string.Equals(_snapshot.TableName, "AttendanceEntriesTable", StringComparison.OrdinalIgnoreCase)
                && (_snapshot.Zone == CellZone.Data
                    || (_snapshot.Zone == CellZone.Header
                        && string.Equals(_snapshot.ColumnHeader, "Date", StringComparison.OrdinalIgnoreCase))))
            {
                // Date header / Date cells explain the auto date filter; other data cells explain adding punches.
                trigger = "attendance_entries";
                builtInKey = string.Equals(_snapshot.ColumnHeader, "Date", StringComparison.OrdinalIgnoreCase)
                    ? "guide.spotlight.ctx.attendance_entries_filter"
                    : "guide.spotlight.ctx.attendance_entries_add";
            }
            else if (_snapshot.Zone == CellZone.OutsideTable
                && (string.Equals(_snapshot.SheetName, "Project Schedule", StringComparison.OrdinalIgnoreCase) || string.Equals(_snapshot.SheetName, "Daily Schedule", StringComparison.OrdinalIgnoreCase) ||string.Equals(_snapshot.SheetName, "Duty Schedule", StringComparison.OrdinalIgnoreCase)))
            {
                trigger = "schedule_board";
                builtInKey = "guide.spotlight.ctx.schedule_board";
            }
            else if (_snapshot.Zone == CellZone.Total)
            {
                trigger = "total";
                builtInKey = "guide.spotlight.gen.total_row_filter";
            }
            else if (_snapshot.Zone == CellZone.Header)
            {
                trigger = "header";
                builtInKey = "guide.spotlight.gen.header_sort";
            }
            else if (_snapshot.Zone == CellZone.OutsideTable
                && TryParseCellRow(_snapshot.CellAddress, out int outsideRow)
                && outsideRow is >= 1 and <= 6)
            {
                trigger = "date_filter";
                builtInKey = "guide.spotlight.gen.date_filter";
            }
            else if (_snapshot.Zone == CellZone.Data)
            {
                if (string.Equals(_snapshot.ColumnHeader, "Actual Project Cost", StringComparison.OrdinalIgnoreCase)
                    && (string.Equals(_snapshot.TableName, "GeneralProjectsTable", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(_snapshot.TableName, "InternalProjectsTable", StringComparison.OrdinalIgnoreCase)))
                {
                    return ("guide.spotlight.ctx.dynamic_cost", true);
                }
                else if ((string.Equals(_snapshot.TableName, "ClaimsOutTable", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(_snapshot.TableName, "ClaimsInTable", StringComparison.OrdinalIgnoreCase))
                    && (string.Equals(_snapshot.ColumnHeader, "Source", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(_snapshot.ColumnHeader, "Claim Files", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(_snapshot.ColumnHeader, "Receipt File", StringComparison.OrdinalIgnoreCase)))
                {
                    trigger = "receipt_file";
                    builtInKey = "guide.spotlight.ctx.receipt_file";
                }
                else if ((string.Equals(_snapshot.TableName, "GeneralProjectsTable", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(_snapshot.TableName, "InternalProjectsTable", StringComparison.OrdinalIgnoreCase))
                    && (string.Equals(_snapshot.ColumnHeader, "Source", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(_snapshot.ColumnHeader, "Files", StringComparison.OrdinalIgnoreCase)))
                {
                    trigger = "project_file_vault";
                    builtInKey = "guide.spotlight.ctx.project_file_vault";
                }
                else if (_snapshot.IsMultiSelect && !_snapshot.IsLocked)
                {
                    trigger = "multiselect";
                    builtInKey = "guide.spotlight.ctx.multiselect";
                }
                else if (_snapshot.SyncedFromSources.Count > 0)
                {
                    trigger = "autosync";
                    builtInKey = "guide.spotlight.ctx.autosync";
                }
                else if (_snapshot.HasDropdown && !_snapshot.IsLocked)
                {
                    trigger = "dropdown";
                    builtInKey = "guide.spotlight.gen.dropdown";
                }
                else if (_snapshot.HasDefaultValue && !_snapshot.IsLocked && string.IsNullOrEmpty(_snapshot.CurrentValuePreview))
                {
                    trigger = "auto_defaults";
                    builtInKey = "guide.spotlight.gen.auto_defaults";
                }
                else if (_snapshot.IsHistoryPreservingTable)
                {
                    trigger = "history";
                    builtInKey = "guide.spotlight.ctx.history";
                }
                else if (_snapshot.FormatKind is ColumnFormatKind.Currency or ColumnFormatKind.CurrencyPerHour or ColumnFormatKind.WageDynamic)
                {
                    trigger = "currency";
                    builtInKey = "guide.spotlight.gen.total_row";
                }
                else if (_snapshot.IsLocked)
                {
                    trigger = "readonly";
                    builtInKey = null;
                }
                else if (_snapshot.IsRequired && string.IsNullOrEmpty(_snapshot.CurrentValuePreview))
                {
                    trigger = "required";
                    builtInKey = null;
                }
            }

            if (trigger != null)
            {
                var candidates = new List<string>(Loc.GetCustomContextTipKeys(trigger));
                if (builtInKey != null) candidates.Add(builtInKey);
                if (candidates.Count > 0)
                    return (candidates[Math.Abs(_tipIndex) % candidates.Count], true);
            }
        }

        var allTipKeys = GetRotatingTipKeys();
        string generalKey = allTipKeys.Count > 0
            ? allTipKeys[Math.Abs(_tipIndex) % allTipKeys.Count]
            : $"guide.spotlight.gen.{GeneralTipIds[0]}";
        return (generalKey, false);
    }

    private Control BuildSpotlightTipCard(int width)
    {
        var (tipKey, isContextual) = ResolveSpotlightTip();
        CurrentSpotlightTipKey = tipKey;
        var palette = CurrentPalette;

        var card = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = palette.Tint80,
            Padding = new Padding(13, 7, 10, 7),
            Margin = new Padding(0, 0, 0, 8),
            MinimumSize = new Size(width, 0),
            MaximumSize = new Size(width, 0),
            Tag = PickerCardTag
        };
        card.Paint += (_, e) => PaintAccentCard(card, e, palette);

        string headerKey = isContextual ? "guide.spotlight.headerContext" : "guide.spotlight.headerTip";
        var header = MakeLabel(Loc.Tip(headerKey).ToUpperInvariant(),
            CardInner(width, striped: true), palette.Dark50, size: 8F, bold: true);
        header.Margin = new Padding(0, 0, 0, 3);
        header.Tag = TooltipTag(headerKey);
        card.Controls.Add(header);

        var tipBody = MakeLabel(Loc.Tip(tipKey), CardInner(width, striped: true), TextPrimary);
        tipBody.Tag = TooltipTag(tipKey);
        card.Controls.Add(tipBody);

        var footer = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = palette.Tint80,
            Margin = new Padding(0, 2, 0, 0),
            Padding = Padding.Empty
        };

        var nextLink = new LinkLabel
        {
            Text = Loc.Tip("guide.spotlight.next"),
            AutoSize = true,
            LinkColor = palette.Dark50,
            ActiveLinkColor = palette.Dark50,
            LinkBehavior = LinkBehavior.HoverUnderline,
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point),
            Margin = Padding.Empty,
            UseMnemonic = false,
            Tag = TooltipTag("guide.spotlight.next")
        };
        nextLink.LinkClicked += OnNextTipClicked;
        footer.Controls.Add(nextLink);

        var hideLink = new LinkLabel
        {
            Text = Loc.Tip("guide.spotlight.hide"),
            AutoSize = true,
            LinkColor = TextMuted,
            ActiveLinkColor = TextMuted,
            LinkBehavior = LinkBehavior.HoverUnderline,
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point),
            Margin = new Padding(10, 0, 0, 0),
            UseMnemonic = false,
            Tag = TooltipTag("guide.spotlight.hide")
        };
        hideLink.LinkClicked += OnHideTipClicked;
        footer.Controls.Add(hideLink);

        card.Controls.Add(footer);
        return card;
    }

    private Control BuildShowTipLink(int width)
    {
        var showTip = new LinkLabel
        {
            Text = Loc.Tip("guide.spotlight.show"),
            AutoSize = true,
            MaximumSize = new Size(width, 0),
            LinkColor = CurrentPalette.Dark50,
            ActiveLinkColor = CurrentPalette.Dark50,
            LinkBehavior = LinkBehavior.HoverUnderline,
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular, GraphicsUnit.Point),
            Margin = new Padding(0, 0, 0, 6),
            UseMnemonic = false,
            Tag = TooltipTag("guide.spotlight.show")
        };
        showTip.LinkClicked += OnShowTipClicked;
        return showTip;
    }

    private void OnNextTipClicked(object? sender, LinkLabelLinkClickedEventArgs e)
    {
        MarkActive();
        _preferGeneralTipForCurrentCell = true;
        var allTipKeys = GetRotatingTipKeys();
        if (allTipKeys.Count > 0)
            _tipIndex = (_tipIndex + 1) % allTipKeys.Count;
        try { BeginInvoke(new Action(Render)); } catch { }
    }

    private void OnHideTipClicked(object? sender, LinkLabelLinkClickedEventArgs e)
    {
        MarkActive();
        _tipDismissed = true;
        try { BeginInvoke(new Action(Render)); } catch { }
    }

    private void OnShowTipClicked(object? sender, LinkLabelLinkClickedEventArgs e)
    {
        MarkActive();
        _tipDismissed = false;
        try { BeginInvoke(new Action(Render)); } catch { }
    }

    private static Label MakeLabel(string text, int width, Color color, float size = 9F, bool bold = false, bool italic = false)
    {
        var style = (bold ? FontStyle.Bold : FontStyle.Regular) | (italic ? FontStyle.Italic : FontStyle.Regular);
        return new Label
        {
            Text = text,
            AutoSize = true,
            MaximumSize = new Size(width, 0),
            ForeColor = color,
            Font = new Font("Segoe UI", size, style, GraphicsUnit.Point),
            Margin = new Padding(0, 1, 0, 3),
            UseMnemonic = false
        };
    }

    private Label MakeSectionHeader(string text, int width)
    {
        var label = MakeLabel(text.ToUpperInvariant(), width, CurrentPalette.Dark50, size: 8F, bold: true);
        label.Margin = new Padding(0, 0, 0, 4);
        return label;
    }

    private Control BuildBannerCard(string bannerKey, int width)
    {
        var palette = CurrentPalette;
        var card = NewCard(width);
        card.BackColor = palette.Tint80;
        card.Paint += (_, e) => PaintAccentCard(card, e, palette);
        var label = MakeLabel(Loc.Tip(bannerKey), CardInner(width), palette.Dark50);
        label.BackColor = palette.Tint80;
        label.Tag = TooltipTag(bannerKey);
        card.Controls.Add(label);
        return card;
    }

    /// <summary>Tinted in-card banner line (header / total zones inside the main field card).</summary>
    private Label MakeBannerLine(string bannerKey, int width)
    {
        var palette = CurrentPalette;
        var label = MakeLabel(Loc.Tip(bannerKey), width, palette.Dark50);
        label.BackColor = palette.Tint80;
        label.Padding = new Padding(6, 4, 6, 4);
        label.Margin = new Padding(0, 6, 0, 2);
        label.Tag = TooltipTag(bannerKey);
        return label;
    }

    private static Label MakeMiniHeading(string text, int width, string? tagKey = null)
    {
        var label = MakeLabel(text, width, TextPrimary, bold: true);
        label.Margin = new Padding(0, 6, 0, 0);
        if (tagKey != null) label.Tag = TooltipTag(tagKey);
        return label;
    }

    private static Label MakeTaggedLabel(string text, int width, Color color, string tagKey, bool italic = false)
    {
        var label = MakeLabel(text, width, color, italic: italic);
        label.Tag = TooltipTag(tagKey);
        return label;
    }

    private Control BuildContextStrip(CellGuideSnapshot s, int width, string? originalHeader = null)
    {
        var strip = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = PaneBack,
            Margin = new Padding(0, 0, 0, 6),
            MaximumSize = new Size(width, 0),
            Tag = PickerCardTag
        };

        var parts = new List<string>();
        if (!string.IsNullOrWhiteSpace(s.SheetName)) parts.Add(s.SheetName);
        if (!string.IsNullOrWhiteSpace(s.TableName)) parts.Add(Loc.TableDisplayName(s.TableName));
        if (!string.IsNullOrWhiteSpace(s.CellAddress)) parts.Add(s.CellAddress);
        string text = parts.Count == 0 ? Loc.Tip("guide.pane.title") : string.Join("  •  ", parts);
        strip.Controls.Add(MakeLabel(text, width, TextMuted, bold: true));

        if (s.TableNature.HasValue && s.Zone != CellZone.OutsideTable && s.Zone != CellZone.None)
        {
            string natureKey = s.TableNature.Value == TableNature.Additive ? "additive" : "absolute";
            var colors = s.TableNature.Value == TableNature.Additive ? BadgeSync : BadgeDropdown;
            var natureBadge = MakeBadge(Loc.Tip($"guide.nature.{natureKey}.name"), colors);
            natureBadge.Tag = TooltipTag($"guide.nature.{natureKey}.name");
            strip.Controls.Add(natureBadge);
        }

        if (!string.IsNullOrWhiteSpace(originalHeader))
        {
            strip.SetFlowBreak(strip.Controls[strip.Controls.Count - 1], true);
            strip.Controls.Add(MakeLabel(Loc.Tip("guide.label.originalHeader", originalHeader!), width, TextMuted));
        }
        return strip;
    }

    private static Control BuildBadges(CellGuideSnapshot s, int width)
    {
        var panel = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = CardBack,
            Margin = new Padding(0, 4, 0, 0),
            MaximumSize = new Size(width, 0)
        };

        void AddBadge(string key, (Color Back, Color Fore) colors)
        {
            var badge = MakeBadge(Loc.Tip(key), colors);
            badge.Tag = TooltipTag(key);
            panel.Controls.Add(badge);
        }

        if (s.IsStrictlyCalculated || s.IsReadOnly) AddBadge("guide.badge.readonly", BadgeLocked);
        else if (s.HasRule)
        {
            if (s.IsRequired) AddBadge("guide.badge.required", BadgeRequired);
            else if (s.IsWarningOnly) AddBadge("guide.badge.warning", BadgeWarning);
            else AddBadge("guide.badge.optional", BadgeOptional);
        }

        if (!s.IsLocked && s.IsMultiSelect) AddBadge("guide.badge.multiselect", BadgeDropdown);
        else if (!s.IsLocked && s.HasDropdown) AddBadge("guide.badge.dropdown", BadgeDropdown);
        if (s.SyncedFromSources.Count > 0) AddBadge("guide.badge.autosync", BadgeSync);
        if (s.HasDefaultValue && !s.IsLocked) AddBadge("guide.badge.default", BadgeAutoDefault);
        if (s.IsDateColumn) AddBadge("guide.badge.date", BadgeType);
        else if (s.IsNumericColumn) AddBadge("guide.badge.number", BadgeType);

        return panel;
    }

    private static Label MakeBadge(string text, (Color Back, Color Fore) colors)
    {
        return new Label
        {
            Text = text,
            AutoSize = true,
            BackColor = colors.Back,
            ForeColor = colors.Fore,
            Font = new Font("Segoe UI", 8F, FontStyle.Bold, GraphicsUnit.Point),
            Padding = new Padding(6, 2, 6, 2),
            Margin = new Padding(0, 0, 4, 4),
            UseMnemonic = false
        };
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            try
            {
                _fadeTimer.Stop();
                _fadeTimer.Tick -= OnFadeTimerTick;
                _fadeTimer.Dispose();
            }
            catch { }
            try { _provenanceTip.Dispose(); } catch { }
            try { _scrollHost.Resize -= OnHostResize; } catch { }
            try { _scrollHost.MouseEnter -= OnScrollHostMouseEnter; } catch { }
            try { _tabFontActive?.Dispose(); } catch { }
            try { _tabFontInactive?.Dispose(); } catch { }
            try { RestoreOpacity(); } catch { }
            _lastFloatingRootHwnd = IntPtr.Zero;
        }
        base.Dispose(disposing);
    }
}
