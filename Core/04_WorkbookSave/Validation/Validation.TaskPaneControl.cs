namespace SKSB_App.Core.WorkbookSave.Validation;

using System.Runtime.InteropServices;
using SKSB_App.Core.Localization;

/// <summary>
/// Explicit COM default interface for <see cref="ValidationTaskPaneControl"/>. On .NET 8 + Excel-DNA,
/// <c>[ComVisible(true)]</c> alone does not produce a usable class interface, so the Custom Task Pane
/// ActiveX host fails ("Unable to create specified ActiveX control") without this.
/// </summary>
[ComVisible(true)]
[Guid("A3F6E2C1-8B4D-4E9A-9C1F-5D7B2E8A4C61")]
public interface IValidationTaskPaneControl { }

/// <summary>
/// Content of the docked "Validation Issues" Excel Custom Task Pane. Pure WinForms: it never touches Excel COM.
/// Every callback handed to <see cref="SetIssues"/> / <see cref="IssueSelected"/> is expected to be pre-wrapped
/// in <c>ExcelAsyncUtil.QueueAsMacro</c> by <see cref="ValidationTaskPaneManager"/>.
/// </summary>
[ComVisible(true)]
[Guid("B7D9C4A2-3E5F-4A8B-8D2E-6F1C9A3B5E72")]
[ProgId("SKSB_App.ValidationTaskPaneControl")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IValidationTaskPaneControl))]
public class ValidationTaskPaneControl : UserControl, IValidationTaskPaneControl
{
    // =========================================================================
    // 1. PALETTE & STATE
    // =========================================================================
    private static readonly Color ToolbarBack = ColorTranslator.FromHtml("#F8FAFC");
    private static readonly Color Divider = ColorTranslator.FromHtml("#E2E8F0");
    private static readonly Color TextPrimary = ColorTranslator.FromHtml("#1E293B");
    private static readonly Color TextMuted = ColorTranslator.FromHtml("#64748B");
    private static readonly Color ErrorFore = ColorTranslator.FromHtml("#B91C1C");
    private static readonly Color ErrorBack = ColorTranslator.FromHtml("#FEE2E2");
    private static readonly Color WarningFore = ColorTranslator.FromHtml("#B45309");
    private static readonly Color WarningBack = ColorTranslator.FromHtml("#FEF3C7");
    private static readonly Color SuccessFore = ColorTranslator.FromHtml("#15803D");
    private static readonly Color AccentBack = ColorTranslator.FromHtml("#DBEAFE");
    private static readonly Color AccentBorder = ColorTranslator.FromHtml("#3B82F6");
    private static readonly Color AltRowBack = ColorTranslator.FromHtml("#F8FAFC");
    private static readonly Color SelectionBack = ColorTranslator.FromHtml("#E0ECFF");

    private static readonly Font RegularFont = new("Segoe UI", 9f, FontStyle.Regular, GraphicsUnit.Point);
    private static readonly Font BoldFont = new("Segoe UI", 9f, FontStyle.Bold, GraphicsUnit.Point);
    private static readonly Font PillFont = new("Segoe UI Semibold", 8.5f, FontStyle.Bold, GraphicsUnit.Point);

    private enum IssueFilter { All, Errors, Warnings }

    private sealed record GroupHeaderTag(string GroupKey, ValidationSeverity Severity, ValidationIssueCategory Category, int Count, bool IsExpanded);

    private const int AutoExpandThreshold = 8;
    private readonly HashSet<string> _expandedGroups = new();
    private readonly Button _btnToggleAll;

    private readonly Panel _toolbar;
    private readonly Label _summaryLabel;
    private readonly Button _btnAll;
    private readonly Button _btnErrors;
    private readonly Button _btnWarnings;
    private readonly Button _btnRevalidate;
    private readonly Button _btnProceed;
    private readonly Button _btnDebugQuit;
    private readonly Button _btnRevertHistory;
    private readonly Button _btnCloneHistory;
    private readonly Button _btnKeepServer;
    private readonly Button _btnSaveDraftClose;
    private readonly Button _btnDiscardDraft;
    private readonly Button _btnAskAi;
    private readonly DataGridView _grid;

    private static readonly Color ProceedBack = ColorTranslator.FromHtml("#16A34A");
    private static readonly Color ProceedBorder = ColorTranslator.FromHtml("#15803D");
    private static readonly Color DangerBack = ColorTranslator.FromHtml("#DC2626");
    private static readonly Color DangerBorder = ColorTranslator.FromHtml("#B91C1C");
    private static readonly Color DraftBack = ColorTranslator.FromHtml("#4F46E5");
    private static readonly Color DraftBorder = ColorTranslator.FromHtml("#4338CA");
    private static readonly Color DiscardBack = ColorTranslator.FromHtml("#FEF2F2");
    private static readonly Color DiscardBorder = ColorTranslator.FromHtml("#FCA5A5");

    private List<ValidationIssue> _errors = new();
    private List<ValidationIssue> _warnings = new();
    private IssueFilter _filter = IssueFilter.All;
    private Action? _onRevalidate;
    private Action? _onProceedWithSave;
    private Action? _onDebugQuitAnyway;
    private Action? _onRevertHistoryEdits;
    private Action? _onCloneHistoryAsNewRows;
    private Action? _onKeepServerValues;
    private Action? _onSaveDraftAndClose;
    private Action? _onDiscardDraftAndReload;
    private Action? _onAskAi;
    private bool _isClosing;
    private bool _isConflictMode;
    private bool _hasValidationRun;

    /// <summary>Raised when the user clicks / double-clicks an issue row.</summary>
    public Action<ValidationIssue>? IssueSelected { get; set; }

    // =========================================================================
    // 2. CONSTRUCTION & LAYOUT
    // =========================================================================
    public ValidationTaskPaneControl()
    {
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9f, FontStyle.Regular, GraphicsUnit.Point);
        DoubleBuffered = true;

        SuspendLayout();

        _toolbar = new Panel
        {
            Dock = DockStyle.Top,
            Height = 40,
            BackColor = ToolbarBack,
            Padding = new Padding(8, 0, 8, 0)
        };
        _toolbar.Paint += (_, e) =>
        {
            using var pen = new Pen(Divider);
            e.Graphics.DrawLine(pen, 0, _toolbar.Height - 1, _toolbar.Width, _toolbar.Height - 1);
        };

        var leftFlow = new FlowLayoutPanel
        {
            Dock = DockStyle.Left,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            FlowDirection = FlowDirection.LeftToRight,
            BackColor = Color.Transparent,
            Padding = new Padding(0, 6, 0, 0)
        };

        _summaryLabel = new Label
        {
            AutoSize = true,
            Font = new Font("Segoe UI Semibold", 9.5f, FontStyle.Bold, GraphicsUnit.Point),
            ForeColor = TextPrimary,
            Margin = new Padding(0, 6, 14, 0),
            Text = Loc.T("valPane.noRun")
        };

        _btnAll = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.filter.all", 0)));
        _btnErrors = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.filter.errors", 0)));
        _btnWarnings = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.filter.warnings", 0)));
        _btnAll.Click += (_, _) => ApplyFilter(IssueFilter.All);
        _btnErrors.Click += (_, _) => ApplyFilter(IssueFilter.Errors);
        _btnWarnings.Click += (_, _) => ApplyFilter(IssueFilter.Warnings);

        leftFlow.Controls.Add(_summaryLabel);
        leftFlow.Controls.Add(_btnAll);
        leftFlow.Controls.Add(_btnErrors);
        leftFlow.Controls.Add(_btnWarnings);

        _btnToggleAll = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.expandAll")));
        _btnToggleAll.Visible = false;
        _btnToggleAll.Click += (_, _) => ToggleAllGroups();
        leftFlow.Controls.Add(_btnToggleAll);

        var rightFlow = new FlowLayoutPanel
        {
            Dock = DockStyle.Right,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            FlowDirection = FlowDirection.RightToLeft,
            BackColor = Color.Transparent,
            Padding = new Padding(0, 6, 0, 0)
        };

        _btnProceed = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.proceed")));
        _btnProceed.BackColor = ProceedBack;
        _btnProceed.ForeColor = Color.White;
        _btnProceed.FlatAppearance.BorderColor = ProceedBorder;
        _btnProceed.Visible = false;
        _btnProceed.Click += (_, _) =>
        {
            if (_isConflictMode) InvokeConflictAction(_onProceedWithSave);
            else _onProceedWithSave?.Invoke();
        };

        _btnKeepServer = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.keepServer")));
        _btnKeepServer.BackColor = AccentBack;
        _btnKeepServer.ForeColor = ColorTranslator.FromHtml("#1D4ED8");
        _btnKeepServer.FlatAppearance.BorderColor = AccentBorder;
        _btnKeepServer.Visible = false;
        _btnKeepServer.Click += (_, _) => InvokeConflictAction(_onKeepServerValues);

        _btnRevalidate = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.revalidate")));
        _btnRevalidate.Click += (_, _) => _onRevalidate?.Invoke();

        _btnDebugQuit = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.debugQuit")));
        _btnDebugQuit.ForeColor = ErrorFore;
        _btnDebugQuit.Visible = false;
        _btnDebugQuit.Click += (_, _) => _onDebugQuitAnyway?.Invoke();

        _btnRevertHistory = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.revertHistory")));
        _btnRevertHistory.BackColor = WarningBack;
        _btnRevertHistory.ForeColor = WarningFore;
        _btnRevertHistory.FlatAppearance.BorderColor = WarningFore;
        _btnRevertHistory.Visible = false;
        _btnRevertHistory.Click += (_, _) => InvokeHistoryAction(_onRevertHistoryEdits);

        _btnCloneHistory = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.cloneHistory")));
        _btnCloneHistory.BackColor = AccentBack;
        _btnCloneHistory.ForeColor = ColorTranslator.FromHtml("#1D4ED8");
        _btnCloneHistory.FlatAppearance.BorderColor = AccentBorder;
        _btnCloneHistory.Visible = false;
        _btnCloneHistory.Click += (_, _) => InvokeHistoryAction(_onCloneHistoryAsNewRows);

        _btnSaveDraftClose = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.saveDraftClose")));
        _btnSaveDraftClose.BackColor = DraftBack;
        _btnSaveDraftClose.ForeColor = Color.White;
        _btnSaveDraftClose.FlatAppearance.BorderColor = DraftBorder;
        _btnSaveDraftClose.Visible = false;
        _btnSaveDraftClose.Click += (_, _) => InvokeDraftAction(_onSaveDraftAndClose);

        _btnDiscardDraft = CreateToolbarButton(EscapeMnemonic(Loc.T("valPane.btn.discardDraft")));
        _btnDiscardDraft.BackColor = DiscardBack;
        _btnDiscardDraft.ForeColor = ErrorFore;
        _btnDiscardDraft.FlatAppearance.BorderColor = DiscardBorder;
        _btnDiscardDraft.Visible = false;
        _btnDiscardDraft.Click += (_, _) => InvokeDraftAction(_onDiscardDraftAndReload);

        _btnAskAi = CreateToolbarButton(EscapeMnemonic(Loc.T("aiSearch.askAiToFix")));
        _btnAskAi.BackColor = AccentBack;
        _btnAskAi.ForeColor = ColorTranslator.FromHtml("#1D4ED8");
        _btnAskAi.FlatAppearance.BorderColor = AccentBorder;
        _btnAskAi.Visible = false;
        _btnAskAi.Click += (_, _) => _onAskAi?.Invoke();

        // RightToLeft flow: first added sits at the far right.
        rightFlow.Controls.Add(_btnProceed);
        rightFlow.Controls.Add(_btnSaveDraftClose);
        rightFlow.Controls.Add(_btnKeepServer);
        rightFlow.Controls.Add(_btnRevalidate);
        rightFlow.Controls.Add(_btnCloneHistory);
        rightFlow.Controls.Add(_btnRevertHistory);
        rightFlow.Controls.Add(_btnDiscardDraft);
        rightFlow.Controls.Add(_btnDebugQuit);
        rightFlow.Controls.Add(_btnAskAi);

        _toolbar.Controls.Add(rightFlow);
        _toolbar.Controls.Add(leftFlow);

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            RowHeadersVisible = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            AllowUserToOrderColumns = false,
            AutoGenerateColumns = false,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.None,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            GridColor = Divider,
            EnableHeadersVisualStyles = false,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            ColumnHeadersHeight = 28,
            ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single,
            StandardTab = true
        };
        _grid.RowTemplate.Height = 24;
        _grid.ColumnHeadersDefaultCellStyle.BackColor = ToolbarBack;
        _grid.ColumnHeadersDefaultCellStyle.ForeColor = TextMuted;
        _grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = ToolbarBack;
        _grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9f, FontStyle.Bold, GraphicsUnit.Point);
        _grid.DefaultCellStyle.ForeColor = TextPrimary;
        _grid.DefaultCellStyle.SelectionBackColor = SelectionBack;
        _grid.DefaultCellStyle.SelectionForeColor = TextPrimary;
        _grid.DefaultCellStyle.Padding = new Padding(4, 0, 4, 0);

        _grid.Columns.Add(CreateColumn("colType", Loc.T("valPane.col.type"), 78));
        _grid.Columns.Add(CreateColumn("colSheet", Loc.T("valPane.col.sheet"), 140));
        _grid.Columns.Add(CreateColumn("colCell", Loc.T("valPane.col.cell"), 70));
        _grid.Columns.Add(CreateColumn("colColumn", Loc.T("valPane.col.column"), 150));
        var details = CreateColumn("colDetails", Loc.T("valPane.col.details"), 300);
        details.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        details.DefaultCellStyle.WrapMode = DataGridViewTriState.False;
        _grid.Columns.Add(details);

        _grid.CellFormatting += OnGridCellFormatting;
        _grid.CellPainting += OnGridCellPainting;
        _grid.CellClick += OnGridCellActivated;
        _grid.CellDoubleClick += OnGridCellDoubleClick;
        _grid.KeyDown += OnGridKeyDown;

        Controls.Add(_grid);
        Controls.Add(_toolbar);

        ResumeLayout(performLayout: true);
        RefreshToolbar();
    }

    private static Button CreateToolbarButton(string text)
    {
        var btn = new Button
        {
            Text = text,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.White,
            ForeColor = TextPrimary,
            Height = 26,
            Margin = new Padding(0, 0, 6, 0),
            Padding = new Padding(6, 0, 6, 0),
            Cursor = Cursors.Hand,
            UseVisualStyleBackColor = false
        };
        btn.FlatAppearance.BorderColor = Divider;
        btn.FlatAppearance.BorderSize = 1;
        return btn;
    }

    private static DataGridViewTextBoxColumn CreateColumn(string name, string header, int width) => new()
    {
        Name = name,
        HeaderText = header,
        Width = width,
        SortMode = DataGridViewColumnSortMode.NotSortable,
        ReadOnly = true
    };

    // =========================================================================
    // 3. PUBLIC API
    // =========================================================================
    public void SetIssues(
        List<ValidationIssue> errors,
        List<ValidationIssue> warnings,
        Action? onRevalidate,
        Action? onProceedWithSave,
        bool isClosing,
        Action? onDebugQuitAnyway,
        Action? onRevertHistoryEdits = null,
        Action? onCloneHistoryAsNewRows = null,
        Action? onKeepServerValues = null,
        Action? onSaveDraftAndClose = null,
        Action? onDiscardDraftAndReload = null,
        Action? onAskAi = null)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try
            {
                BeginInvoke(new Action(() => SetIssues(errors, warnings, onRevalidate, onProceedWithSave, isClosing, onDebugQuitAnyway,
                    onRevertHistoryEdits, onCloneHistoryAsNewRows, onKeepServerValues, onSaveDraftAndClose, onDiscardDraftAndReload, onAskAi)));
            }
            catch { }
            return;
        }

        _errors = errors ?? new List<ValidationIssue>();
        _warnings = warnings ?? new List<ValidationIssue>();
        _hasValidationRun = true;
        _onRevalidate = onRevalidate;
        _onProceedWithSave = onProceedWithSave;
        _onRevertHistoryEdits = onRevertHistoryEdits;
        _onCloneHistoryAsNewRows = onCloneHistoryAsNewRows;
        _onKeepServerValues = onKeepServerValues;
        _onSaveDraftAndClose = onSaveDraftAndClose;
        _onDiscardDraftAndReload = onDiscardDraftAndReload;
        _onAskAi = onAskAi;
        _isClosing = isClosing;
#if DEBUG
        _onDebugQuitAnyway = isClosing ? onDebugQuitAnyway : null;
#else
        _onDebugQuitAnyway = null;
#endif

        // Keep the current filter unless it would now show nothing while other issues exist.
        if (_filter == IssueFilter.Errors && _errors.Count == 0) _filter = IssueFilter.All;
        if (_filter == IssueFilter.Warnings && _warnings.Count == 0) _filter = IssueFilter.All;

        // Few issues: show everything expanded. Many issues: calm collapsed overview.
        _expandedGroups.Clear();
        if (_errors.Count + _warnings.Count <= AutoExpandThreshold)
        {
            foreach (var i in _errors.Concat(_warnings)) _expandedGroups.Add(GroupKey(i.Severity, i.Category));
        }

        RefreshToolbar();
        RebuildRows();
    }

    /// <summary>Restores button enabled states (e.g. after the user cancelled a confirmation prompt).</summary>
    public void ReenableActions()
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(ReenableActions)); } catch { }
            return;
        }
        RefreshToolbar();
    }

    /// <summary>Re-applies all localized labels, column headers, and row severity pills for the active language.</summary>
    public void RefreshLanguage()
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            try { BeginInvoke(new Action(RefreshLanguage)); } catch { }
            return;
        }

        if (_grid.Columns["colType"] is { } cType) cType.HeaderText = Loc.T("valPane.col.type");
        if (_grid.Columns["colSheet"] is { } cSheet) cSheet.HeaderText = Loc.T("valPane.col.sheet");
        if (_grid.Columns["colCell"] is { } cCell) cCell.HeaderText = Loc.T("valPane.col.cell");
        if (_grid.Columns["colColumn"] is { } cCol) cCol.HeaderText = Loc.T("valPane.col.column");
        if (_grid.Columns["colDetails"] is { } cDet) cDet.HeaderText = Loc.T("valPane.col.details");

        RefreshToolbar();
        RebuildRows();
    }

    private static string EscapeMnemonic(string text) => (text ?? string.Empty).Replace("&", "&&");

    // =========================================================================
    // 4. RENDERING
    // =========================================================================
    private void ApplyFilter(IssueFilter filter)
    {
        _filter = filter;
        RefreshToolbar();
        RebuildRows();
    }

    private void RefreshToolbar()
    {
        int e = _errors.Count;
        int w = _warnings.Count;

        // Conflict Mode: the save was rolled back by optimistic concurrency; only the two resolutions are offered.
        bool hasConflicts = e == 0 && _warnings.Any(x => x.IsConcurrencyConflict);
        _isConflictMode = hasConflicts;

        if (!_hasValidationRun)
        {
            _summaryLabel.Text = Loc.T("valPane.noRun");
            _summaryLabel.ForeColor = TextPrimary;
        }
        else if (hasConflicts)
        {
            _summaryLabel.Text = Loc.T("valPane.summary.conflicts", w);
            _summaryLabel.ForeColor = WarningFore;
        }
        else if (e == 0 && w == 0)
        {
            _summaryLabel.Text = Loc.T("valPane.summary.passed");
            _summaryLabel.ForeColor = SuccessFore;
        }
        else
        {
            _summaryLabel.Text = e > 0 && w > 0
                ? Loc.T("valPane.summary.errorsWarnings", e, w)
                : e > 0
                    ? Loc.T("valPane.summary.errors", e)
                    : Loc.T("valPane.summary.warnings", w);
            _summaryLabel.ForeColor = e > 0 ? ErrorFore : WarningFore;
        }

        _btnAll.Text = EscapeMnemonic(Loc.T("valPane.filter.all", e + w));
        _btnErrors.Text = EscapeMnemonic(Loc.T("valPane.filter.errors", e));
        _btnWarnings.Text = EscapeMnemonic(Loc.T("valPane.filter.warnings", w));
        StyleFilterButton(_btnAll, _filter == IssueFilter.All);
        StyleFilterButton(_btnErrors, _filter == IssueFilter.Errors);
        StyleFilterButton(_btnWarnings, _filter == IssueFilter.Warnings);

        var groups = BuildGroups();
        bool allExpanded = groups.Count > 0 && groups.All(g => _expandedGroups.Contains(GroupKey(g.Key.Severity, g.Key.Category)));
        _btnToggleAll.Text = EscapeMnemonic(Loc.T(allExpanded ? "valPane.btn.collapseAll" : "valPane.btn.expandAll"));
        _btnToggleAll.Visible = _hasValidationRun && groups.Count > 0;
        _btnToggleAll.Enabled = _btnToggleAll.Visible;

        _btnKeepServer.Text = EscapeMnemonic(Loc.T("valPane.btn.keepServer"));
        _btnRevalidate.Text = EscapeMnemonic(Loc.T("valPane.btn.revalidate"));
        _btnDebugQuit.Text = EscapeMnemonic(Loc.T("valPane.btn.debugQuit"));
        _btnRevertHistory.Text = EscapeMnemonic(Loc.T("valPane.btn.revertHistory"));
        _btnCloneHistory.Text = EscapeMnemonic(Loc.T("valPane.btn.cloneHistory"));
        _btnSaveDraftClose.Text = EscapeMnemonic(Loc.T("valPane.btn.saveDraftClose"));
        _btnDiscardDraft.Text = EscapeMnemonic(Loc.T("valPane.btn.discardDraft"));
        _btnAskAi.Text = EscapeMnemonic(Loc.T("aiSearch.askAiToFix"));
        _btnAskAi.Visible = (e > 0 || w > 0) && _onAskAi != null;
        _btnAskAi.Enabled = _btnAskAi.Visible;

        if (hasConflicts)
        {
            // Red so the destructive overwrite is never clicked by habit; blue "Keep Server Values" is the safe path.
            _btnProceed.Text = EscapeMnemonic(_isClosing ? Loc.T("valPane.btn.overwriteClose") : Loc.T("valPane.btn.overwriteSave"));
            _btnProceed.BackColor = DangerBack;
            _btnProceed.ForeColor = Color.White;
            _btnProceed.FlatAppearance.BorderColor = DangerBorder;
            _btnProceed.Visible = _onProceedWithSave != null;
            _btnProceed.Enabled = _btnProceed.Visible;

            _btnKeepServer.Visible = _onKeepServerValues != null;
            _btnKeepServer.Enabled = _btnKeepServer.Visible;

            _btnRevalidate.Visible = false;
            _btnRevertHistory.Visible = false;
            _btnCloneHistory.Visible = false;
            _btnSaveDraftClose.Visible = false;
            _btnDiscardDraft.Visible = false;
        }
        else
        {
            _btnProceed.Text = EscapeMnemonic(_isClosing ? Loc.T("valPane.btn.saveClose") : Loc.T("valPane.btn.proceed"));
            _btnProceed.BackColor = ProceedBack;
            _btnProceed.ForeColor = Color.White;
            _btnProceed.FlatAppearance.BorderColor = ProceedBorder;
            _btnKeepServer.Visible = false;

            _btnRevalidate.Visible = _onRevalidate != null;
            bool canProceed = e == 0 && _onProceedWithSave != null;
            _btnProceed.Visible = canProceed;
            _btnProceed.Enabled = canProceed;

            bool hasStacked = _warnings.Any(i => i.IsStackedHistoryEdit);
            _btnRevertHistory.Visible = hasStacked && _onRevertHistoryEdits != null;
            _btnRevertHistory.Enabled = _btnRevertHistory.Visible;
            _btnCloneHistory.Visible = hasStacked && _onCloneHistoryAsNewRows != null;
            _btnCloneHistory.Enabled = _btnCloneHistory.Visible;

            // Draft actions: "Save Draft & Close" only while closing with errors; "Discard Draft" whenever a draft exists.
            bool canSaveDraft = _isClosing && e > 0 && _onSaveDraftAndClose != null;
            _btnSaveDraftClose.Visible = canSaveDraft;
            _btnSaveDraftClose.Enabled = canSaveDraft;
            bool canDiscardDraft = _onDiscardDraftAndReload != null;
            _btnDiscardDraft.Visible = canDiscardDraft;
            _btnDiscardDraft.Enabled = canDiscardDraft;
        }
#if DEBUG
        _btnDebugQuit.Visible = _onDebugQuitAnyway != null;
#else
        _btnDebugQuit.Visible = false;
#endif
    }

    /// <summary>
    /// Disables both history buttons until the next <see cref="SetIssues"/> (the action re-validates), so a double
    /// click can never queue the same revert / clone twice.
    /// </summary>
    private void InvokeHistoryAction(Action? action)
    {
        if (action == null) return;
        _btnRevertHistory.Enabled = false;
        _btnCloneHistory.Enabled = false;
        action();
    }

    /// <summary>Same double-click guard for the Conflict Mode buttons (re-enabled by the next <see cref="SetIssues"/>).</summary>
    private void InvokeConflictAction(Action? action)
    {
        if (action == null) return;
        _btnKeepServer.Enabled = false;
        _btnProceed.Enabled = false;
        action();
    }

    /// <summary>Same double-click guard for the draft buttons (re-enabled by the next <see cref="SetIssues"/>).</summary>
    private void InvokeDraftAction(Action? action)
    {
        if (action == null) return;
        _btnSaveDraftClose.Enabled = false;
        _btnDiscardDraft.Enabled = false;
        action();
    }

    private static void StyleFilterButton(Button btn, bool active)
    {
        btn.BackColor = active ? AccentBack : Color.White;
        btn.FlatAppearance.BorderColor = active ? AccentBorder : Divider;
        btn.Font = active ? BoldFont : RegularFont;
    }

    private static string GroupKey(ValidationSeverity severity, ValidationIssueCategory category) => $"{(int)severity}:{(int)category}";

    private static string PillText(ValidationSeverity severity, ValidationIssueCategory category) =>
        severity == ValidationSeverity.Error ? Loc.T("valPane.pill.error")
            : category == ValidationIssueCategory.ConcurrencyConflict ? Loc.T("valPane.pill.conflict")
            : Loc.T("valPane.pill.warning");

    /// <summary>Groups the filtered issues by (severity, category): errors first, then category order; items sorted by location.</summary>
    private List<IGrouping<(ValidationSeverity Severity, ValidationIssueCategory Category), ValidationIssue>> BuildGroups()
    {
        IEnumerable<ValidationIssue> source = _filter switch
        {
            IssueFilter.Errors => _errors,
            IssueFilter.Warnings => _warnings,
            _ => _errors.Concat(_warnings)
        };
        return source
            .GroupBy(i => (i.Severity, i.Category))
            .OrderBy(g => g.Key.Severity)
            .ThenBy(g => ValidationIssue.CategorySortOrder(g.Key.Category))
            .ToList();
    }

    private void RebuildRows()
    {
        var groups = BuildGroups();

        _grid.SuspendLayout();
        try
        {
            _grid.Rows.Clear();
            foreach (var group in groups)
            {
                string key = GroupKey(group.Key.Severity, group.Key.Category);
                bool expanded = _expandedGroups.Contains(key);
                int count = group.Count();
                int hIdx = _grid.Rows.Add(
                    PillText(group.Key.Severity, group.Key.Category),
                    $"{(expanded ? "▾" : "▸")} {Loc.T(ValidationIssue.CategoryLocKey(group.Key.Category))}",
                    string.Empty, string.Empty, $"{count}");
                _grid.Rows[hIdx].Tag = new GroupHeaderTag(key, group.Key.Severity, group.Key.Category, count, expanded);

                if (!expanded) continue;
                foreach (var issue in group
                    .OrderBy(i => i.SheetName, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(i => i.ExcelRow)
                    .ThenBy(i => i.ExcelCol)
                    .ThenBy(i => i.Message, StringComparer.Ordinal))
                {
                    int idx = _grid.Rows.Add(
                        PillText(issue.Severity, issue.Category),
                        issue.SheetName,
                        issue.CellAddress,
                        issue.ColumnHeader,
                        issue.Message);
                    var row = _grid.Rows[idx];
                    row.Tag = issue;
                    row.Cells[4].ToolTipText = issue.Message;
                }
            }
            _grid.ClearSelection();
        }
        finally
        {
            _grid.ResumeLayout();
        }
    }

    private void ToggleGroup(string key)
    {
        if (!_expandedGroups.Remove(key)) _expandedGroups.Add(key);
        RebuildRows();
        RefreshToolbar();
        // Keep keyboard focus on the toggled header.
        foreach (DataGridViewRow r in _grid.Rows)
        {
            if (r.Tag is GroupHeaderTag h && h.GroupKey == key)
            {
                try { _grid.CurrentCell = r.Cells[0]; } catch { }
                break;
            }
        }
    }

    private void ToggleAllGroups()
    {
        var keys = BuildGroups().Select(g => GroupKey(g.Key.Severity, g.Key.Category)).ToList();
        if (keys.Count == 0) return;
        if (keys.All(_expandedGroups.Contains)) foreach (var k in keys) _expandedGroups.Remove(k);
        else foreach (var k in keys) _expandedGroups.Add(k);
        RebuildRows();
        RefreshToolbar();
    }

    private void OnGridCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || e.CellStyle == null) return;
        var tag = _grid.Rows[e.RowIndex].Tag;
        if (tag is GroupHeaderTag h)
        {
            if (e.ColumnIndex != 0) return;
            bool err = h.Severity == ValidationSeverity.Error;
            e.CellStyle.BackColor = err ? ErrorBack : WarningBack;
            e.CellStyle.ForeColor = err ? ErrorFore : WarningFore;
            e.CellStyle.SelectionBackColor = e.CellStyle.BackColor;
            e.CellStyle.SelectionForeColor = e.CellStyle.ForeColor;
            e.CellStyle.Font = PillFont;
            e.CellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            return;
        }
        if (tag is not ValidationIssue issue || e.ColumnIndex != 0) return;

        bool isError = issue.Severity == ValidationSeverity.Error;
        e.CellStyle.BackColor = isError ? ErrorBack : WarningBack;
        e.CellStyle.ForeColor = isError ? ErrorFore : WarningFore;
        e.CellStyle.SelectionBackColor = isError ? ErrorBack : WarningBack;
        e.CellStyle.SelectionForeColor = isError ? ErrorFore : WarningFore;
        e.CellStyle.Font = PillFont;
        e.CellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
    }

    /// <summary>Paints group header rows as one banner: tint + divider + chevron/title spanning columns 1-4 + count badge.</summary>
    private void OnGridCellPainting(object? sender, DataGridViewCellPaintingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 1 || e.Graphics == null) return;
        if (_grid.Rows[e.RowIndex].Tag is not GroupHeaderTag h) return;

        bool err = h.Severity == ValidationSeverity.Error;
        var tint = err ? ErrorBack : WarningBack;
        var fore = err ? ErrorFore : WarningFore;
        var g = e.Graphics;
        var cell = e.CellBounds;
        using (var back = new SolidBrush(tint)) g.FillRectangle(back, cell);
        using (var pen = new Pen(Divider)) g.DrawLine(pen, cell.Left, cell.Bottom - 1, cell.Right, cell.Bottom - 1);

        var firstCol = _grid.GetColumnDisplayRectangle(1, false);
        var lastCol = _grid.GetColumnDisplayRectangle(_grid.Columns.Count - 1, false);
        int textLeft = firstCol.Left + 4;
        int right = lastCol.Right - 8;

        using var oldClip = g.Clip;
        g.SetClip(cell);
        string badge = h.Count.ToString();
        var badgeSize = TextRenderer.MeasureText(g, badge, BoldFont);
        var badgeRect = new Rectangle(right - badgeSize.Width, cell.Top, badgeSize.Width, cell.Height);
        string title = $"{(h.IsExpanded ? "▾" : "▸")} {Loc.T(ValidationIssue.CategoryLocKey(h.Category))}";
        var titleRect = new Rectangle(textLeft, cell.Top, Math.Max(0, badgeRect.Left - textLeft - 6), cell.Height);
        const TextFormatFlags fl = TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
        TextRenderer.DrawText(g, title, BoldFont, titleRect, fore, fl | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
        TextRenderer.DrawText(g, badge, BoldFont, badgeRect, TextMuted, fl | TextFormatFlags.Right);
        g.Clip = oldClip;
        e.Handled = true;
    }

    // =========================================================================
    // 5. NAVIGATION
    // =========================================================================
    private void OnGridCellActivated(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.RowIndex >= _grid.Rows.Count) return;
        var row = _grid.Rows[e.RowIndex];
        if (row.Tag is GroupHeaderTag header) ToggleGroup(header.GroupKey);
        else RaiseIssueSelected(row);
    }

    /// <summary>Group headers toggle on single click only; double-click must not toggle twice.</summary>
    private void OnGridCellDoubleClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.RowIndex >= _grid.Rows.Count) return;
        var row = _grid.Rows[e.RowIndex];
        if (row.Tag is GroupHeaderTag) return;
        RaiseIssueSelected(row);
    }

    private void OnGridKeyDown(object? sender, KeyEventArgs e)
    {
        if (_grid.CurrentRow == null) return;
        if (_grid.CurrentRow.Tag is GroupHeaderTag header)
        {
            if (e.KeyCode != Keys.Enter && e.KeyCode != Keys.Space) return;
            e.Handled = true;
            ToggleGroup(header.GroupKey);
            return;
        }
        if (e.KeyCode != Keys.Enter) return;
        e.Handled = true;
        RaiseIssueSelected(_grid.CurrentRow);
    }

    private void RaiseIssueSelected(DataGridViewRow row)
    {
        if (row.Tag is ValidationIssue issue) IssueSelected?.Invoke(issue);
    }
}
