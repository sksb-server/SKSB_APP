namespace SKSB_App.Core.RuntimeUI.Ribbon;

using System.Collections.Concurrent;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Comments;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.Auth;
using SKSB_App.Core.RuntimeUI.BugReport;
using SKSB_App.Core.RuntimeUI.Comments;
using SKSB_App.Core.RuntimeUI.Dictionary;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.FileTree;
using SKSB_App.Core.RuntimeUI.AiSearch;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.RuntimeUI.TableRowManager;
using SKSB_App.Core.RuntimeUI.TableSort;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.Entry;
using SKSB_App.Core.WorkbookSave.Validation;

/// <summary>
/// Shared Ribbon for every Manager module, split into a module-specific Manager tab (Load / Save,
/// custom groups, Comments; auto-activated) and a shared "SKSB App" tab (server status, Row Management,
/// Support), plus the Debug tab. Holds the tab/group XML assembly and the callbacks. Modules override the descriptor properties, add their own
/// groups through <see cref="GetCustomGroupsXml"/> and declare only domain-specific button handlers.
///
/// IMPORTANT: this class is deliberately NOT generic. Excel resolves Ribbon callbacks by name through
/// the object's COM class interface (IDispatch), and the CLR refuses to expose a class interface for
/// any type that has a generic class anywhere in its inheritance chain - every callback (including
/// ones declared on the derived controller) would silently stop firing. The module's typed
/// <see cref="SaveContract{T}"/> is therefore consumed through the non-generic <see cref="ISaveContract"/>.
/// </summary>
[ComVisible(true)]
public abstract class ManagerRibbonBase : ExcelRibbon
{
    protected static IRibbonUI? RibbonUi { get; private set; }
    private static string? _activeTabId;

    private static bool _statusHooked;
    private static Action? _statusChangedHandler; // pinned static delegate (CLAUDE.md Rule 4)
    private static ISaveContract? _statusContract;

    /// <summary>Module name of the active Manager add-in (e.g. "Schedule Manager"); null when none (Portal).</summary>
    public static string? ActiveModuleName => _statusContract?.ModuleName;

    private static bool _languageHooked;
    private static Action? _languageChangedHandler; // pinned static delegate (CLAUDE.md Rule 4)

    // =========================================================================
    // 1. MODULE DESCRIPTOR & CUSTOMIZATION HOOKS
    // =========================================================================
    protected abstract ISaveContract Contract { get; }
    protected abstract string TabId { get; }
    protected abstract string TabLabel { get; }

    /// <summary>The Load / Save group, normally produced by <see cref="BuildPersistenceGroupXml"/>.</summary>
    protected abstract string PersistenceGroupXml { get; }

    /// <summary>Extra module-specific groups, inserted between the persistence and row management groups.</summary>
    protected virtual string GetCustomGroupsXml() => string.Empty;

    /// <summary>Optional workflow guide; when non-null a "Workflow Guide" button group appears on the Manager tab.</summary>
    protected virtual WorkflowGuideSpec? WorkflowGuide => null;

    protected virtual bool ShowRowManagementGroup => true;

    /// <summary>When false, an empty fetch result shows <see cref="EmptyLoadMessage"/> instead of populating.</summary>
    protected virtual bool PopulateWhenEmpty => false;
    protected virtual bool ShowEmptyLoadDialog => true;
    protected virtual string EmptyLoadMessage => Loc.T("ribbon.load.emptyBody", Loc.ModuleDisplayName(Contract.ModuleName));

    /// <summary>Decides which columns get a SUM when the Total Row is switched on.</summary>
    protected virtual bool ShouldSumColumnInTotalRow(string header) =>
        header.IndexOf("Cost", StringComparison.OrdinalIgnoreCase) >= 0 ||
        header.IndexOf("Amount", StringComparison.OrdinalIgnoreCase) >= 0;

    // =========================================================================
    // 2. RIBBON XML ASSEMBLY
    // =========================================================================
    public override string GetCustomUI(string ribbonId)
    {
        return $@"
        <customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbonLoad'>
          <ribbon>
            <tabs>
              <tab id='{TabId}' getLabel='GetTabLabel'>
                {PersistenceGroupXml}
                {GetCustomGroupsXml()}
                {BuildSortGroupXml()}
                {(WorkflowGuide != null ? BuildWorkflowGuideGroupXml() : string.Empty)}
                {BuildCommentsGroupXml()}
              </tab>
              <tab id='tabSksbApp' getLabel='GetAppTabLabel'>
                {BuildServerStatusGroupXml()}
                {(ShowRowManagementGroup ? BuildRowManagementGroupXml() : string.Empty)}
                {BuildSupportGroupXml()}
              </tab>
              {BuildDebugTabXml()}
            </tabs>
          </ribbon>
        </customUI>";
    }

    protected static string BuildPersistenceGroupXml(
        string groupId,
        string groupLabel,
        string loadId,
        string loadScreentip,
        string loadSupertip,
        string saveId,
        string saveScreentip,
        string saveSupertip,
        string extraControlsXml = "")
    {
        // The module-supplied English text is the fallback when no "ribbon.<controlId>.<kind>" key exists.
        _persistenceFallbackText[$"{groupId}.label"] = groupLabel;
        _persistenceFallbackText[$"{loadId}.screentip"] = loadScreentip;
        _persistenceFallbackText[$"{loadId}.supertip"] = loadSupertip;
        _persistenceFallbackText[$"{saveId}.screentip"] = saveScreentip;
        _persistenceFallbackText[$"{saveId}.supertip"] = saveSupertip;

        return $@"
                <group id='{groupId}' getLabel='GetPersistenceGroupLabel'>
                  <button id='{loadId}'
                          getLabel='GetLoadButtonLabel'
                          size='large'
                          imageMso='Refresh'
                          getScreentip='GetLoadButtonScreentip'
                          getSupertip='GetLoadButtonSupertip'
                          onAction='OnLoadClicked' />
                  <button id='{saveId}'
                          getLabel='GetSaveButtonLabel'
                          size='large'
                          imageMso='FileSave'
                          getEnabled='GetSaveActionEnabled'
                          getScreentip='GetSaveButtonScreentip'
                          getSupertip='GetSaveButtonSupertip'
                          onAction='OnSaveClicked' />
                  <button id='btnValidateWorkbook'
                          getLabel='GetValidateButtonLabel'
                          size='large'
                          imageMso='Spelling'
                          getScreentip='GetValidateButtonScreentip'
                          getSupertip='GetValidateButtonSupertip'
                          onAction='OnValidateClicked' />
                  {extraControlsXml}
                </group>";
    }

    /// <summary>Online/Offline status display plus the Ping Server (go online) button.</summary>
    protected static string BuildServerStatusGroupXml()
    {
        return @"
                <group id='grpServerStatus' getLabel='GetServerStatusGroupLabel'>
                  <box id='boxServerStatus' boxStyle='vertical'>
                    <labelControl id='lblServerMode' getLabel='GetServerModeLabel' />
                    <labelControl id='lblServerSource' getLabel='GetServerSourceLabel' />
                    <labelControl id='lblServerPending' getLabel='GetServerPendingLabel' />
                  </box>
                  <button id='btnPingServer'
                          size='large'
                          getLabel='GetPingServerButtonLabel'
                          getImage='GetPingServerImage'
                          getScreentip='GetLocalizedScreentip'
                          getSupertip='GetLocalizedSupertip'
                          onAction='OnPingServerClicked' />
                </group>";
    }

    protected static string BuildRowManagementGroupXml()
    {
        return @"
                <group id='grpRowDirection' getLabel='GetLocalizedLabel'>
                  <button id='btnInsertTableRow'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetLocalizedLabel'
                          size='large'
                          imageMso='TableInsertRowsBelow'
                          getScreentip='GetLocalizedScreentip'
                          getSupertip='GetLocalizedSupertip'
                          onAction='OnInsertTableRowClicked' />
                  <toggleButton id='btnToggleInsertTop'
                                getEnabled='GetEditActionEnabled'
                                getLabel='GetLocalizedLabel'
                                size='large'
                                imageMso='TableInsertRowsAbove'
                                getScreentip='GetLocalizedScreentip'
                                getSupertip='GetLocalizedSupertip'
                                getPressed='GetInsertAtTopPressed'
                                onAction='OnToggleInsertAtTopClicked' />
                  <button id='btnCleanEmptyRows'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetLocalizedLabel'
                          size='large'
                          imageMso='TableDeleteRows'
                          getScreentip='GetLocalizedScreentip'
                          getSupertip='GetLocalizedSupertip'
                          onAction='OnCleanEmptyRowsClicked' />
                  <button id='btnCleanDuplicateRows'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetLocalizedLabel'
                          size='large'
                          imageMso='RemoveDuplicates'
                          getScreentip='GetLocalizedScreentip'
                          getSupertip='GetLocalizedSupertip'
                          onAction='OnCleanDuplicateRowsClicked' />
                  <button id='btnDeleteTableRow'
                          getEnabled='GetEditActionEnabled'
                          getLabel='GetLocalizedLabel'
                          size='large'
                          imageMso='TableRowsDelete'
                          getScreentip='GetLocalizedScreentip'
                          getSupertip='GetLocalizedSupertip'
                          onAction='OnDeleteTableRowClicked' />
                  <toggleButton id='btnToggleTotalRow'
                                getEnabled='GetEditActionEnabled'
                                getLabel='GetLocalizedLabel'
                                size='large'
                                imageMso='AutoSum'
                                getScreentip='GetLocalizedScreentip'
                                getSupertip='GetLocalizedSupertip'
                                getPressed='GetTotalRowPressed'
                                onAction='OnToggleTotalRowClicked' />
                </group>";
    }

    protected static string BuildWorkflowGuideGroupXml()
    {
        return @"
                <group id='grpWorkflowHelp' getLabel='GetLocalizedLabel'>
                  <button id='btnWorkflowGuide'
                          getLabel='GetLocalizedLabel'
                          size='large'
                          imageMso='Info'
                          getScreentip='GetWorkflowGuideScreentip'
                          getSupertip='GetWorkflowGuideSupertip'
                          onAction='OnWorkflowGuideClicked' />
                </group>";
    }

    protected static string BuildCommentsGroupXml()
    {
        return @"
                <group id='grpComments' getLabel='GetLocalizedLabel'>
                  <toggleButton id='btnToggleCommentsPanel'
                                getLabel='GetCommentsPanelLabel'
                                size='large'
                                imageMso='ReviewShowAllComments'
                                getScreentip='GetCommentsPanelScreentip'
                                getSupertip='GetCommentsPanelSupertip'
                                getPressed='GetCommentsPanelPressed'
                                onAction='OnToggleCommentsPanelClicked' />
                </group>";
    }

    protected static string BuildSupportGroupXml()
    {
        return @"
                <group id='grpSupport' getLabel='GetLocalizedLabel'>
                  <button id='btnReportBug'
                          getLabel='GetLocalizedLabel'
                          size='large'
                          imageMso='ReviewNewComment'
                          getScreentip='GetLocalizedScreentip'
                          getSupertip='GetLocalizedSupertip'
                          onAction='OnReportBugClicked' />
                  <toggleButton id='btnToggleGuidePanel'
                                getLabel='GetLocalizedLabel'
                                size='large'
                                imageMso='Help'
                                getScreentip='GetLocalizedScreentip'
                                getSupertip='GetLocalizedSupertip'
                                getPressed='GetGuidePanelPressed'
                                onAction='OnToggleGuidePanelClicked' />
                  <toggleButton id='btnAiSearch'
                                getLabel='GetAiSearchLabel'
                                size='large'
                                imageMso='FindDialog'
                                getPressed='GetAiSearchPressed'
                                onAction='OnToggleAiSearchPanelClicked' />
                  <button id='btnCollectiveDictionary'
                          getLabel='GetLocalizedLabel'
                          size='large'
                          imageMso='TranslateDocument'
                          getScreentip='GetLocalizedScreentip'
                          getSupertip='GetLocalizedSupertip'
                          onAction='OnCollectiveDictionaryClicked' />
                  <dropDown id='ddLanguage'
                            getLabel='GetLanguageDropdownLabel'
                            getItemCount='GetLanguageItemCount'
                            getItemID='GetLanguageItemId'
                            getItemLabel='GetLanguageItemLabel'
                            getSelectedItemIndex='GetLanguageSelectedIndex'
                            getScreentip='GetLanguageScreentip'
                            getSupertip='GetLanguageSupertip'
                            onAction='OnLanguageSelected' />
                </group>";
    }

    /// <summary>Ribbon control id -> localization key prefix for the shared (non-module) controls.</summary>
    private static readonly Dictionary<string, string> _sharedControlKeys = new(StringComparer.Ordinal)
    {
        ["btnPingServer"] = "ribbon.ping",
        ["grpRowDirection"] = "ribbon.rows.group",
        ["btnInsertTableRow"] = "ribbon.rows.insert",
        ["btnToggleInsertTop"] = "ribbon.rows.insertTop",
        ["btnCleanEmptyRows"] = "ribbon.rows.trim",
        ["btnCleanDuplicateRows"] = "ribbon.rows.dedupe",
        ["btnDeleteTableRow"] = "ribbon.rows.delete",
        ["btnToggleTotalRow"] = "ribbon.rows.total",
        ["grpSupport"] = "ribbon.support.group",
        ["grpComments"] = "ribbon.support.comments.label",
        ["btnReportBug"] = "ribbon.support.bug",
        ["btnToggleGuidePanel"] = "ribbon.support.guide",
        ["btnCollectiveDictionary"] = "ribbon.support.dictionary",
        ["grpWorkflowHelp"] = "ribbon.workflowGuide.group",
        ["btnWorkflowGuide"] = "ribbon.workflowGuide",
        ["grpTableSort"] = "ribbon.sort.group",
        ["btnTableSort"] = "ribbon.sort",
        ["btnClearTableSort"] = "ribbon.sort.clear",
        ["btnShowAllRows"] = "ribbon.sort.showAll",
    };

    /// <summary>English text supplied by derived controllers through <see cref="BuildPersistenceGroupXml"/>.</summary>
    private static readonly ConcurrentDictionary<string, string> _persistenceFallbackText = new(StringComparer.Ordinal);

    protected static string BuildDebugTabXml()
    {
#if DEBUG
        return @"
              <tab id='tabSksbDebug' label='Debug'>
                <group id='grpDebugServer' label='Server &amp; Database'>
                  <toggleButton id='btnToggleOffline'
                                getEnabled='GetDebugAdminEnabled'
                                label='Simulate Server Offline'
                                size='large'
                                imageMso='HighImportance'
                                getPressed='GetSimulateOfflinePressed'
                                onAction='OnToggleOfflineClicked' />
                  <button id='btnMirrorReleaseData'
                          getEnabled='GetDebugAdminEnabled'
                          label='Mirror Data from Release'
                          size='large'
                          imageMso='DatabaseCopyDatabaseFile'
                          screentip='Mirror Release Data to Debug Server'
                          supertip='Resets the Debug database (debug.*) from Release, mirrors the Debug server folder (/srv/SKSB_Files_Debug, excluding 06_Site_Photos), starts a background OneDrive mirror (SKSB_Debug_Data), and reloads this workbook.'
                          onAction='OnMirrorReleaseDataClicked' />
                </group>
                <group id='grpDebugAccess' label='Access Simulation'>
                  <toggleButton id='btnToggleSimulateReadOnly'
                                getEnabled='GetDebugAdminEnabled'
                                label='Simulate Read-Only'
                                size='large'
                                imageMso='Lock'
                                screentip='Simulate Read-Only Mode'
                                supertip='Downgrades your Edit permission on this manager to Read-Only to test Read-Only UI, edit blocking, banner, and non-moderator commenting.'
                                getPressed='GetSimulateReadOnlyPressed'
                                onAction='OnToggleSimulateReadOnlyClicked' />
                </group>
                <group id='grpDebugTemplate' label='Template Tools'>
                  <button id='btnPurgeSheetData'
                          getEnabled='GetDebugAdminEnabled'
                          label='Purge Sheet Data'
                          size='large'
                          imageMso='ClearAll'
                          screentip='Purge All Sheet Data'
                          supertip='Clears all operational table rows, top-bar parameter values, and extra Daily Schedule board slots while preserving headers, formulas, formatting, and Lookups/Data sheets.'
                          onAction='OnPurgeSheetDataClicked' />
                </group>
              </tab>";
#else
        return string.Empty;
#endif
    }

    // =========================================================================
    // 3. PERSISTENCE CALLBACKS
    // =========================================================================
    private static ManagerRibbonBase? _activeRibbon;

    public void OnRibbonLoad(IRibbonUI ribbon)
    {
        RibbonUi = ribbon;
        _activeRibbon = this;
        _activeTabId = TabId;
        _statusContract = Contract;
        CommentsTaskPaneManager.RibbonInvalidator = InvalidateCommentsControl;
        HookLanguageChanged();
        RegisterAiCommands();
        if (_statusHooked) return;
        _statusHooked = true;
        _statusChangedHandler = () =>
        {
            try { RibbonUi?.Invalidate(); } catch { }
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { _statusContract?.UpdateWindowCaption(); } catch { }
            });
        };
        ServerEnvironment.StatusChanged += _statusChangedHandler;
    }

    // =========================================================================
    // 2b. SKSB_AI COMMANDS (permission-gated; Debug-only destructive buttons are never registered)
    // =========================================================================
    /// <summary>Registers manager-specific commands with <see cref="AiCommandRegistry"/> (ManagerKey = the manager's own key).</summary>
    protected virtual void RegisterCustomAiCommands() { }

    /// <summary>Helper for <see cref="RegisterCustomAiCommands"/> overrides.</summary>
    protected static AiCommandSpec AiCommand(
        string id, string label, string managerKey, AiCommandTier tier, string description,
        ManagerAccessLevel access, Action execute, bool requireOnline = false)
        => new(id, () => label, managerKey, tier, () => description, access, _ => execute(), requireOnline);

    private sealed class AiRibbonControl : IRibbonControl
    {
        public AiRibbonControl(string id) => Id = id;
        public string Id { get; }
        public object Context => null!;
        public string Tag => string.Empty;
    }

    private void RegisterAiCommands()
    {
        const string current = "current";
        var ctl = new AiRibbonControl("ai");
        AiCommandSpec Cmd(string id, string label, AiCommandTier tier, string desc, ManagerAccessLevel access, Action run, bool online = false)
            => AiCommand(id, label, current, tier, desc, access, run, online);

        var specs = new List<AiCommandSpec>
        {
            Cmd("ribbon.validate", "Validate Sheet", AiCommandTier.Safe, "Validate the active sheet against the manager's rules.", ManagerAccessLevel.ReadOnly, () => OnValidateClicked(ctl)),
            Cmd("ribbon.show_all_rows", "Show All Rows (Clear Filters)", AiCommandTier.Safe, "Clear filters so every row is visible.", ManagerAccessLevel.ReadOnly, () => OnShowAllRowsClicked(ctl)),
            Cmd("ribbon.clear_sort", "Clear Table Sort", AiCommandTier.Safe, "Remove the sort on the active table.", ManagerAccessLevel.ReadOnly, () => OnClearTableSortClicked(ctl)),
            Cmd("ribbon.table_sort", "Open Table Sort Dialog", AiCommandTier.Safe, "Open the table sort dialog.", ManagerAccessLevel.ReadOnly, () => OnTableSortClicked(ctl)),
            Cmd("ribbon.ping_server", "Ping / Reconnect Server", AiCommandTier.Safe, "Check the server connection and reconnect.", ManagerAccessLevel.ReadOnly, () => OnPingServerClicked(ctl)),
            Cmd("ribbon.workflow_guide", "Open Workflow Guide", AiCommandTier.Safe, "Open the workflow guide for this manager.", ManagerAccessLevel.ReadOnly, () => OnWorkflowGuideClicked(ctl)),
            Cmd("ribbon.toggle_guide", "Toggle Cell Guide Panel", AiCommandTier.Safe, "Show or hide the cell guide panel.", ManagerAccessLevel.ReadOnly,
                () => ExcelAsyncUtil.QueueAsMacro(() => OnToggleGuidePanelClicked(ctl, !GuideTaskPaneManager.IsVisibleForActiveWorkbook()))),
            Cmd("ribbon.toggle_comments", "Toggle Comments Panel", AiCommandTier.Safe, "Show or hide the comments panel.", ManagerAccessLevel.ReadOnly,
                () => ExcelAsyncUtil.QueueAsMacro(() => OnToggleCommentsPanelClicked(ctl, !CommentsTaskPaneManager.IsVisibleForActiveWorkbook())), online: true),
            Cmd("ribbon.collective_dictionary", "Open Collective Dictionary", AiCommandTier.Safe, "Open the collective dictionary editor.", ManagerAccessLevel.ReadOnly, () => OnCollectiveDictionaryClicked(ctl)),
            Cmd("ribbon.load", "Load from System", AiCommandTier.Confirm, "Reload this manager's data from the system.", ManagerAccessLevel.ReadOnly, () => OnLoadClicked(ctl), online: true),
            Cmd("ribbon.report_bug", "Report Bug", AiCommandTier.Confirm, "Open the bug report form.", ManagerAccessLevel.ReadOnly, () => OnReportBugClicked(ctl)),
            Cmd("ribbon.save", "Save to System", AiCommandTier.HighImpact, "Save the workbook changes to the system.", ManagerAccessLevel.Edit, () => OnSaveClicked(ctl)),
        };

        specs.Add(new AiCommandSpec(
            "ribbon.switch_language", () => "Switch Language", current, AiCommandTier.Safe,
            () => "args: lang=en|ms|zh|id|ms-en", ManagerAccessLevel.ReadOnly,
            args =>
            {
                if (args == null || !args.TryGetValue("lang", out string? code)) return;
                string normalized = code.Trim().ToLowerInvariant();
                if (!AppLanguageInfo.All.Any(l => AppLanguageInfo.ToCode(l) == normalized)) return;
                Loc.SetLanguage(AppLanguageInfo.FromCode(normalized));
                try { RibbonUi?.Invalidate(); } catch { }
            }));

        if (!string.IsNullOrEmpty(FileTreeManagerKey))
            specs.Add(Cmd("ribbon.toggle_file_tree", "Toggle Server File Pane", AiCommandTier.Safe, "Show or hide the server file pane.", ManagerAccessLevel.ReadOnly,
                () => ExcelAsyncUtil.QueueAsMacro(() => OnToggleFileTreePanelClicked(ctl, !FileTreeTaskPaneManager.IsVisibleForActiveWorkbook())), online: true));

        if (ShowRowManagementGroup)
        {
            specs.Add(Cmd("ribbon.insert_row", "Insert Table Row", AiCommandTier.Confirm, "Insert a row into the active table.", ManagerAccessLevel.Edit, () => OnInsertTableRowClicked(ctl)));
            specs.Add(Cmd("ribbon.delete_row", "Delete Selected Table Row", AiCommandTier.Confirm, "Delete the selected table row.", ManagerAccessLevel.Edit, () => OnDeleteTableRowClicked(ctl)));
            specs.Add(Cmd("ribbon.clean_empty_rows", "Clean Empty Rows", AiCommandTier.Confirm, "Remove empty rows from the table.", ManagerAccessLevel.Edit, () => OnCleanEmptyRowsClicked(ctl)));
            specs.Add(Cmd("ribbon.clean_duplicate_rows", "Clean Duplicate Rows", AiCommandTier.Confirm, "Remove duplicate rows from the table.", ManagerAccessLevel.Edit, () => OnCleanDuplicateRowsClicked(ctl)));
            specs.Add(Cmd("ribbon.toggle_insert_at_top", "Toggle Insert at Top", AiCommandTier.Confirm, "Switch new rows between top and bottom insertion.", ManagerAccessLevel.Edit,
                () => ExcelAsyncUtil.QueueAsMacro(() => OnToggleInsertAtTopClicked(ctl, !TableRowManager.IsInsertAtTopEnabled))));
            specs.Add(Cmd("ribbon.toggle_total_row", "Toggle Total Row", AiCommandTier.Confirm, "Show or hide the total row of the active table.", ManagerAccessLevel.ReadOnly,
                () => ExcelAsyncUtil.QueueAsMacro(() => OnToggleTotalRowClicked(ctl, !GetTotalRowPressed(ctl)))));
        }

        specs.Add(new AiCommandSpec(
            "current.open_onedrive", () => "Open in OneDrive", current, AiCommandTier.Safe,
            () => "Open a source file or folder in OneDrive. args: path=<optional relative path>", ManagerAccessLevel.ReadOnly,
            args => AiManagerDisplayDispatcher.OpenOneDrivePath(args), RequireOnline: true));

        AiCommandRegistry.RegisterRange(specs);
        RegisterCustomAiCommands();
    }

    /// <summary>Activates this module's custom Manager tab on the Excel Ribbon.</summary>
    public static void ActivateManagerTab()
    {
        try
        {
            if (RibbonUi != null && !string.IsNullOrWhiteSpace(_activeTabId))
            {
                RibbonUi.ActivateTab(_activeTabId);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ManagerRibbonBase] Could not activate tab '{_activeTabId}': {ex.Message}");
        }
    }

    // =========================================================================
    // 3a. LOCALIZATION CALLBACKS
    // =========================================================================
    private static void HookLanguageChanged()
    {
        Loc.ReloadFromPreferences();
        Loc.WatchPreferences();
        if (_languageHooked) return;
        _languageHooked = true;
        CollectiveDictionaryRepository.SyncFromServerInBackground();
        // May fire on a thread-pool thread (prefs file watcher): marshal the Ribbon refresh to Excel's macro thread.
        _languageChangedHandler = () =>
        {
            try
            {
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { RibbonUi?.Invalidate(); } catch { }
                    try
                    {
                        dynamic xlApp = ExcelDnaUtil.Application;
                        RuleRegistry.RefreshWorkbookHeaderNotes(xlApp.ActiveWorkbook);
                    }
                    catch { }
                });
            }
            catch { }
        };
        Loc.LanguageChanged += _languageChangedHandler;
    }

    /// <summary>Module display name in the active language ("Staff Manager" -> "Pengurus Kakitangan").</summary>
    protected string ModuleDisplayName => Loc.ModuleDisplayName(Contract.ModuleName);

    private static string ResolveSharedControlText(IRibbonControl control, string kind)
    {
        string id = control?.Id ?? string.Empty;
        if (!_sharedControlKeys.TryGetValue(id, out string? prefix)) return string.Empty;
        // Group entries already map to their full label key.
        string key = id.StartsWith("grp", StringComparison.Ordinal) ? prefix : $"{prefix}.{kind}";
        return Loc.T(key);
    }

    private static string ResolvePersistenceText(IRibbonControl control, string kind)
    {
        string id = control?.Id ?? string.Empty;
        if (Loc.TryT($"ribbon.{id}.{kind}", out string text)) return text;
        return _persistenceFallbackText.TryGetValue($"{id}.{kind}", out string? fallback) ? fallback : string.Empty;
    }

    public string GetLocalizedLabel(IRibbonControl control) =>
        (ResolveSharedControlText(control, "label") ?? string.Empty).Replace("&&", "&").Replace("&", "&&");
    public string GetLocalizedScreentip(IRibbonControl control) => ResolveSharedControlText(control, "screentip");
    public string GetLocalizedSupertip(IRibbonControl control) => ResolveSharedControlText(control, "supertip");

    protected virtual string ResolveCustomControlText(IRibbonControl control, string kind)
    {
        string id = control?.Id ?? string.Empty;
        if (string.IsNullOrEmpty(id)) return string.Empty;
        if (!string.IsNullOrEmpty(FileTreeManagerKey) && Loc.TryT($"ribbon.custom.{FileTreeManagerKey}.{id}.{kind}", out string scoped))
            return scoped;
        return Loc.T($"ribbon.custom.{id}.{kind}");
    }

    public string GetCustomLabel(IRibbonControl control) => ResolveCustomControlText(control, "label");
    public string GetCustomScreentip(IRibbonControl control) => ResolveCustomControlText(control, "screentip");
    public string GetCustomSupertip(IRibbonControl control) => ResolveCustomControlText(control, "supertip");

    public string GetPersistenceGroupLabel(IRibbonControl control) => ResolvePersistenceText(control, "label");
    public string GetLoadButtonLabel(IRibbonControl control) => Loc.T("ribbon.load.label");
    public string GetLoadButtonScreentip(IRibbonControl control) => ResolvePersistenceText(control, "screentip");
    public string GetLoadButtonSupertip(IRibbonControl control) => ResolvePersistenceText(control, "supertip");
    public string GetSaveButtonLabel(IRibbonControl control) => Loc.T("ribbon.save.label");
    public string GetSaveButtonScreentip(IRibbonControl control) => ResolvePersistenceText(control, "screentip");
    public string GetSaveButtonSupertip(IRibbonControl control) => ResolvePersistenceText(control, "supertip");
    public string GetValidateButtonLabel(IRibbonControl control) => Loc.T("ribbon.validate.label");
    public string GetValidateButtonScreentip(IRibbonControl control) => Loc.T("ribbon.validate.screentip");
    public string GetValidateButtonSupertip(IRibbonControl control) => Loc.T("ribbon.validate.supertip");

    public string GetLanguageDropdownLabel(IRibbonControl control) => Loc.T("language.label");
    public string GetLanguageScreentip(IRibbonControl control) => Loc.T("language.screentip");
    public string GetLanguageSupertip(IRibbonControl control) => Loc.T("language.supertip");

    public int GetLanguageItemCount(IRibbonControl control) => AppLanguageInfo.All.Count;

    public string GetLanguageItemId(IRibbonControl control, int index)
        => index >= 0 && index < AppLanguageInfo.All.Count
            ? "lang_" + AppLanguageInfo.ToCode(AppLanguageInfo.All[index]).Replace('-', '_')
            : $"lang_{index}";

    public string GetLanguageItemLabel(IRibbonControl control, int index)
        => index >= 0 && index < AppLanguageInfo.All.Count
            ? AppLanguageInfo.GetDisplayName(AppLanguageInfo.All[index])
            : string.Empty;

    public int GetLanguageSelectedIndex(IRibbonControl control)
        => AppLanguageInfo.IndexOf(Loc.CurrentLanguage);

    public void OnLanguageSelected(IRibbonControl control, string selectedId, int selectedIndex)
    {
        try
        {
            if (selectedIndex < 0 || selectedIndex >= AppLanguageInfo.All.Count) return;
            var language = AppLanguageInfo.All[selectedIndex];
            if (language == Loc.CurrentLanguage) return;
            Loc.SetLanguage(language); // raises LanguageChanged -> queued RibbonUi.Invalidate()
            try { RibbonUi?.Invalidate(); } catch { }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ManagerRibbonBase] Language switch failed: {ex.Message}");
        }
    }

    // =========================================================================
    // 3a-2. WORKFLOW GUIDE CALLBACKS
    // =========================================================================
    public string GetWorkflowGuideScreentip(IRibbonControl control) => WorkflowGuide?.WindowTitle ?? string.Empty;
    public string GetWorkflowGuideSupertip(IRibbonControl control) => WorkflowGuide?.Subtitle ?? string.Empty;

    public void OnWorkflowGuideClicked(IRibbonControl control)
    {
        var spec = WorkflowGuide;
        if (spec == null) return;
        if (_activeStartupGuide is { IsOpen: true })
        {
            BringStartupGuideToFront();
            return;
        }
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            WorkflowGuideDialog? existing;
            lock (_workflowGuideGate) existing = _openWorkflowGuide;
            if (existing is { IsDisposed: false })
            {
                try
                {
                    if (existing.WindowState == FormWindowState.Minimized) existing.WindowState = FormWindowState.Normal;
                    existing.BringToFront();
                    existing.Activate();
                    return;
                }
                catch { }
            }

            WorkflowGuideDialog? dlg = null;
            try
            {
                dlg = new WorkflowGuideDialog(spec, showStartupLoader: false)
                {
                    ShowInTaskbar = true,
                    TopMost = false
                };
                var created = dlg;
                created.FormClosed += (_, _) =>
                {
                    lock (_workflowGuideGate)
                    {
                        if (ReferenceEquals(_openWorkflowGuide, created)) _openWorkflowGuide = null;
                    }
                    try { created.Dispose(); } catch { }
                };
                lock (_workflowGuideGate) _openWorkflowGuide = created;
                created.Show(); // modeless, no owner: never blocks Excel
            }
            catch
            {
                var failed = dlg;
                if (failed != null)
                {
                    lock (_workflowGuideGate)
                    {
                        if (ReferenceEquals(_openWorkflowGuide, failed)) _openWorkflowGuide = null;
                    }
                    try { failed.Dispose(); } catch { }
                }
            }
        });
    }

    private static WorkflowGuideDialog? _openWorkflowGuide;

    /// <summary>Starts the startup guide (with loader strip) inside this Excel process. Excel COM is never touched on the guide thread.</summary>
    public static StartupGuideSession? StartInProcessStartupGuide(string managerKey, IntPtr excelHwnd)
    {
        if (string.IsNullOrWhiteSpace(managerKey)) return null;
        var spec = _activeRibbon?.WorkflowGuide ?? WorkflowGuideCatalog.GetByManagerKey(managerKey);
        if (spec == null) return null;
        try
        {
            lock (_workflowGuideGate)
            {
                if (_activeStartupGuide is { IsOpen: true }) _activeStartupGuide.Dismiss();
                _activeStartupGuide = StartupGuideSession.Start(spec, null, excelHwnd);
                return _activeStartupGuide;
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"Startup workflow guide failed: {ex.Message}");
            return null;
        }
    }

    public static void BringStartupGuideToFront()
    {
        StartupGuideSession? session;
        lock (_workflowGuideGate) session = _activeStartupGuide;
        if (session is { IsOpen: true })
        {
            try { session.BringToFront(); } catch { }
        }
    }

    private static readonly object _workflowGuideGate = new();
    private static StartupGuideSession? _activeStartupGuide;

    [DllImport("user32.dll")]
    private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr dpiContext);
    private static readonly IntPtr DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = new(-4);

    // =========================================================================
    // 3b. CELL GUIDE PANEL CALLBACKS
    // =========================================================================
    public bool GetGuidePanelPressed(IRibbonControl control)
    {
        try { return GuideTaskPaneManager.IsVisibleForActiveWorkbook(); }
        catch { return false; }
    }

    public void OnToggleGuidePanelClicked(IRibbonControl control, bool isPressed)
    {
        string moduleName = Contract.ModuleName;
        // Ribbon callback: create / show the Custom Task Pane on Excel's macro thread.
        ExcelAsyncUtil.QueueAsMacro(() => GuideTaskPaneManager.SetVisible(moduleName, isPressed));
    }

    public string GetAiSearchLabel(IRibbonControl control) => Loc.T("aiSearch.ribbonLabel");

    public bool GetAiSearchPressed(IRibbonControl control)
    {
        try { return AiSearchTaskPaneManager.IsVisibleForActiveWorkbook(); }
        catch { return false; }
    }

    public void OnToggleAiSearchPanelClicked(IRibbonControl control, bool isPressed)
    {
        string moduleName = Contract.ModuleName;
        ExcelAsyncUtil.QueueAsMacro(() => AiSearchTaskPaneManager.SetVisible(moduleName, isPressed));
    }

    public static void InvalidateAiSearchToggleControl()
    {
        try { RibbonUi?.InvalidateControl("btnAiSearch"); } catch { }
    }

    /// <summary>Refreshes the Help Guide toggle (pane shown / closed with its X button / window switch).</summary>
    public static void InvalidateGuideToggleControl()
    {
        try { RibbonUi?.InvalidateControl("btnToggleGuidePanel"); } catch { }
    }

    // =========================================================================
    // 3b-2. COMMENTS PANEL CALLBACKS
    // =========================================================================
    private string ResolveManagerKey() =>
        !string.IsNullOrEmpty(AuthContext.ActiveModuleKey) ? AuthContext.ActiveModuleKey : ManagerKeys.FromModuleName(Contract.ModuleName);

    public string GetCommentsPanelLabel(IRibbonControl control)
    {
        string baseLabel = Loc.TryT("ribbon.support.comments.label", out var lbl) ? lbl : "Comments";
        int open = CommentsRepository.GetCachedCounts(ResolveManagerKey()).OpenCount;
        return open > 0 ? $"{baseLabel} ({open})" : baseLabel;
    }

    public string GetCommentsPanelScreentip(IRibbonControl control)
    {
        string baseTip = Loc.TryT("ribbon.support.comments.screentip", out var tip) ? tip : "Manager Comments";
        var counts = CommentsRepository.GetCachedCounts(ResolveManagerKey());
        if (counts.OpenCount > 0 || counts.UnreadCount > 0)
        {
            return Loc.TryT("ribbon.support.comments.screentipCounts", out var fmt)
                ? string.Format(fmt, counts.OpenCount, counts.UnreadCount)
                : $"{baseTip} — {counts.OpenCount} open, {counts.UnreadCount} unread";
        }
        return baseTip;
    }

    public string GetCommentsPanelSupertip(IRibbonControl control) =>
        Loc.TryT("ribbon.support.comments.supertip", out var s)
            ? s
            : "View and post timestamped comments on records, sheets, or this manager. Both Read-Only and Edit users can comment.";

    public bool GetCommentsPanelPressed(IRibbonControl control)
    {
        try { return CommentsTaskPaneManager.IsVisibleForActiveWorkbook(); }
        catch { return false; }
    }

    public void OnToggleCommentsPanelClicked(IRibbonControl control, bool isPressed)
    {
        string moduleName = Contract.ModuleName;
        ExcelAsyncUtil.QueueAsMacro(() => CommentsTaskPaneManager.SetVisible(moduleName, isPressed));
    }

    public static void InvalidateCommentsControl()
    {
        try { RibbonUi?.InvalidateControl("btnToggleCommentsPanel"); } catch { }
    }

    // =========================================================================
    // 3b-3. SERVER FILE TREE PANEL CALLBACKS
    // =========================================================================
    protected virtual string FileTreeManagerKey => string.Empty;

    protected virtual void OnFileTreeNavigateToEntity(string entityId) { }

    public bool GetFileTreePanelPressed(IRibbonControl control)
    {
        try { return FileTreeTaskPaneManager.IsVisibleForActiveWorkbook(); }
        catch { return false; }
    }

    /// <summary>Opens the left-docked Server File Tree pane by default on startup when the active manager enables it.</summary>
    public static void OpenDefaultFileTreeIfSupported()
    {
        var ribbon = _activeRibbon;
        if (ribbon == null || string.IsNullOrWhiteSpace(ribbon.FileTreeManagerKey)) return;
        if (FileTreeTaskPaneManager.IsVisibleForActiveWorkbook()) return;
        FileTreeTaskPaneManager.SetVisible(
            ribbon.FileTreeManagerKey,
            ribbon.Contract.ModuleName,
            visible: true,
            ribbon.OnFileTreeNavigateToEntity,
            () => ribbon.OnLoadClicked(null!));
    }

    /// <summary>Opens the Server Files pane (if needed) and focuses the folder for <paramref name="entityId"/>.</summary>
    public static void FocusFileTreeEntity(string entityId, string? subfolderHint = null, bool focusTree = false, bool refreshIfVisible = false, string? fileNameHint = null)
    {
        var ribbon = _activeRibbon;
        if (ribbon == null || string.IsNullOrWhiteSpace(ribbon.FileTreeManagerKey)) return;
        FileTreeTaskPaneManager.FocusEntity(
            ribbon.FileTreeManagerKey,
            ribbon.Contract.ModuleName,
            entityId,
            subfolderHint,
            ribbon.OnFileTreeNavigateToEntity,
            () => ribbon.OnLoadClicked(null!),
            focusTree,
            refreshIfVisible,
            fileNameHint);
    }

    /// <summary>Navigates the active manager to <paramref name="entityId"/> (no-op when blank or no active ribbon).</summary>
    protected virtual bool OnAiNavigateToDate(DateOnly targetDate) => false;

    public static bool NavigateToDate(DateOnly targetDate)
    {
        try { return _activeRibbon?.OnAiNavigateToDate(targetDate) ?? false; }
        catch (Exception ex) { AppLogger.Warn($"[ManagerRibbon] NavigateToDate failed: {ex.Message}"); return false; }
    }

    public static void NavigateToEntity(string entityId)
    {
        if (string.IsNullOrWhiteSpace(entityId)) return;
        try { _activeRibbon?.OnFileTreeNavigateToEntity(entityId); }
        catch (Exception ex) { AppLogger.Warn($"[ManagerRibbon] NavigateToEntity failed: {ex.Message}"); }
    }

    public void OnToggleFileTreePanelClicked(IRibbonControl control, bool isPressed)
    {
        string moduleName = Contract.ModuleName;
        string managerKey = FileTreeManagerKey;
        ExcelAsyncUtil.QueueAsMacro(() => FileTreeTaskPaneManager.SetVisible(
            managerKey, moduleName, isPressed, OnFileTreeNavigateToEntity, () => OnLoadClicked(control)));
    }

    public static void InvalidateFileTreeToggleControl()
    {
        try { RibbonUi?.InvalidateControl("btnToggleFileTree"); } catch { }
    }

    // =========================================================================
    // 3c. SERVER STATUS CALLBACKS
    // =========================================================================
    public string GetTabLabel(IRibbonControl control)
    {
        string name = Loc.ModuleDisplayName(TabLabel);
        return ServerEnvironment.IsOffline ? Loc.T("ribbon.tab.offline", name) : name;
    }

    public string GetAppTabLabel(IRibbonControl control) => Loc.TryT("ribbon.appTab.label", out string lbl) ? lbl : "SKSB App";

    public string GetServerStatusGroupLabel(IRibbonControl control)
        => ServerEnvironment.IsOffline ? Loc.T("ribbon.status.groupOffline") : Loc.T("ribbon.status.group");

    public string GetServerModeLabel(IRibbonControl control)
        => ServerEnvironment.IsUpdateRequired ? Loc.T("ribbon.status.modeUpdateRequired")
         : ServerEnvironment.IsOffline ? Loc.T("ribbon.status.modeOffline") : Loc.T("ribbon.status.modeOnline");

    public string GetServerSourceLabel(IRibbonControl control)
#if DEBUG
        => ServerEnvironment.IsOffline ? Loc.T("ribbon.status.sourceOffline") : Loc.T("ribbon.status.sourceDebug");
#else
        => ServerEnvironment.IsOffline ? Loc.T("ribbon.status.sourceOffline") : Loc.T("ribbon.status.sourceServer");
#endif

    public string GetServerPendingLabel(IRibbonControl control)
    {
        if (AuthContext.IsCurrentWorkbookApproveOnly) return "Access: APPROVE-ONLY";
        if (AuthContext.IsCurrentWorkbookReadOnly) return "Access: READ-ONLY";
        bool hasLocalDraft = Contract.HasLocalDraft;
        int draftCount = 0;
        try { draftCount = Contract.UnsavedDraftCount; } catch { }
        if (hasLocalDraft)
            return draftCount > 0 ? Loc.T("ribbon.status.localDraftCount", draftCount) : Loc.T("ribbon.status.localDraft");
        if (draftCount > 0) return Loc.T("ribbon.status.draftCount", draftCount);
        return Contract.HasPendingUpload ? Loc.T("ribbon.status.pendingYes") : Loc.T("ribbon.status.pendingNone");
    }

    public static void InvalidateAll()
    {
        try { RibbonUi?.Invalidate(); } catch { }
    }

    /// <summary>False for Read-Only users (also in template edit mode) so DB / import / push / upload actions stay disabled.</summary>
    public bool GetEditActionEnabled(IRibbonControl control) => !AuthContext.IsCurrentWorkbookReadOnly;

    /// <summary>True for Edit users and Approve-Only users (pending approvals must be saveable).</summary>
    public bool GetSaveActionEnabled(IRibbonControl control) => AuthContext.CanCurrentWorkbookSave;

#if DEBUG
    public bool GetDebugAdminEnabled(IRibbonControl control) => AuthContext.IsAdmin;
#endif

    /// <summary>Re-queries every Ribbon callback (status labels, draft / pending indicators).</summary>
    public static void InvalidateRibbon()
    {
        try { RibbonUi?.Invalidate(); } catch { }
    }

    public string GetPingServerButtonLabel(IRibbonControl control)
        => ServerEnvironment.IsUpdateRequired ? Loc.T("ribbon.ping.labelUpdateRequired", ServerEnvironment.RequiredVersion)
         : ServerEnvironment.IsOffline ? Loc.T("ribbon.ping.labelOffline") : Loc.T("ribbon.ping.labelOnline");

    public object? GetPingServerImage(IRibbonControl control)
    {
        try
        {
            string mso = ServerEnvironment.IsOffline ? "HighImportance" : "Refresh";
            dynamic xlApp = ExcelDnaUtil.Application;
            return xlApp.CommandBars.GetImageMso(mso, 32, 32);
        }
        catch
        {
            return null;
        }
    }

    public void OnPingServerClicked(IRibbonControl control)
    {
        try
        {
#if DEBUG
            if (ServerEnvironment.SimulateOffline)
            {
                var answer = MessageBox.Show(
                    Loc.T("ribbon.ping.simulatedBody"),
                    Loc.T("ribbon.ping.simulatedTitle"), MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (answer == DialogResult.Yes) ServerEnvironment.SimulateOffline = false;
            }
#endif
            bool online = ServerEnvironment.PingServer(out string err);
            RibbonUi?.Invalidate();

            if (!online && ServerEnvironment.IsUpdateRequired)
            {
                ClientVersionGuard.ShowUpdateDialog(ClientVersionGuard.GetLocalVersion(), ServerEnvironment.RequiredVersion, isRequired: true, fromManualCheck: true);
                return;
            }

            if (!online)
            {
                if (ServerEnvironment.SimulateOffline)
                {
                    MessageBox.Show(
                        Loc.T("ribbon.ping.unreachableBody", err),
                        Loc.T("ribbon.ping.unreachableTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                else
                {
                    var (diagTitle, diagBody) = NetworkDiagnostics.FormatLocalized();
                    MessageBox.Show(
                        Loc.T("ribbon.ping.unreachableBody", diagBody),
                        diagTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return;
            }

            // Ribbon callback: defer all worksheet / dialog work to the macro thread.
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    Contract.UpdateWindowCaption();
                    try { _ = CommentsTaskPaneManager.RefreshBadgeCountsAsync(ResolveManagerKey()); } catch { }
                    SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.ping.backOnlineStatus", ModuleDisplayName));

                    var choice = MessageBox.Show(
                        Loc.T("ribbon.ping.backOnlineBody"),
                        Loc.T("ribbon.ping.backOnlineTitle", ModuleDisplayName),
                        MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);

                    if (choice == DialogResult.Yes)
                    {
                        Contract.Save();
                    }
                    else if (choice == DialogResult.No)
                    {
                        Contract.ClearPendingUpload();
                        Contract.ClearLocalDraft();
                        OnLoadClicked(control);
                    }
                    RibbonUi?.Invalidate();
                }
                catch (Exception ex)
                {
                    AppLogger.Error($"[{Contract.ModuleName}] Post-ping handling failed", ex);
                }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{Contract.ModuleName}] Ping server failed", ex);
        }
    }

    public virtual void OnLoadClicked(IRibbonControl control)
    {
        if (Contract.HasDraftReconciliation)
        {
            // Draft-aware modules never prompt / auto-discard upfront: the module compares drafts with the server copy.
            ExcelAsyncUtil.QueueAsMacro(RunReconciledLoad);
            return;
        }

        try
        {
            if (Contract.HasLocalDraft)
            {
                DialogResult discard;
                using (AutoBugReporter.SuppressPopupWatcher())
                {
                    discard = MessageBox.Show(
                        Loc.T("ribbon.load.discardDraftBody"),
                        Loc.T("ribbon.load.discardDraftTitle", ModuleDisplayName),
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Warning);
                }
                if (discard != DialogResult.Yes) return;

                Contract.ClearLocalDraft();
                ValidationTaskPaneManager.HideForActiveWorkbook();
                RibbonUi?.Invalidate();
            }

            bool isEmpty;
            Action? populate;
            // Stable English operation key keeps LoadingTimeEstimator history independent of the UI language.
            string loadOperationKey = $"{Contract.ModuleName} — Loading from System";
            using (LoadingOverlay.BeginScope(Loc.T("ribbon.load.overlayTitle", ModuleDisplayName), Loc.T("ribbon.load.fetching"), operationKey: loadOperationKey))
            {
                (isEmpty, populate) = Contract.FetchForPopulate();
            }

            if (populate == null || (isEmpty && !PopulateWhenEmpty))
            {
                // Queued via QueueAsMacro (outside a synchronous scope) so lookup lists still refresh.
                Contract.SyncLookups?.Invoke(false);
                if (ShowEmptyLoadDialog)
                {
                    MessageBox.Show(EmptyLoadMessage, Loc.T("ribbon.load.emptyTitle", ModuleDisplayName), MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                return;
            }

            // Worksheet mutation must run on Excel's macro thread, never inside the Ribbon callback.
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    using (LoadingOverlay.BeginScope(Loc.T("ribbon.load.overlayTitle", ModuleDisplayName), Loc.T("ribbon.load.syncLookups"), operationKey: loadOperationKey))
                    using (SyncHelper.BeginSynchronousScope())
                    {
                        using (SheetOperations.Freeze())
                        {
                            LoadingOverlay.Report(Loc.T("ribbon.load.syncLookups"));
                            Contract.SyncLookups?.Invoke(false);

                            LoadingOverlay.Report(Loc.T("ribbon.load.populating"));
                            populate();
                            TableSortEngine.ReapplySavedSortsForWorkbook();
                        }
                    }
                    Contract.UpdateWindowCaption();
                    SheetOperations.ShowStatusConfirmation(ServerEnvironment.IsOffline
                        ? Loc.T("ribbon.load.doneOffline", ModuleDisplayName)
                        : Loc.T("ribbon.load.doneOnline", ModuleDisplayName));
                    RibbonUi?.Invalidate();
                    try { _ = CommentsTaskPaneManager.RefreshBadgeCountsAsync(ResolveManagerKey()); } catch { }

                    // Overlay scope has ended and Excel state is restored: safe to show advisory dialogs.
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { Contract.NotifyAfterLoad(); }
                        catch (Exception hookEx) { AppLogger.Warn($"[{Contract.ModuleName}] OnAfterLoad hook failed: {hookEx.Message}"); }
                    });
                }
                catch (Exception ex)
                {
                    AppLogger.Error($"[{Contract.ModuleName}] Populate after load failed", ex);
                }
            });
        }
        catch (Exception ex)
        {
            MessageBox.Show(Loc.T("ribbon.load.errorBody", ModuleDisplayName, ex.Message), Loc.T("ribbon.load.errorTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    /// <summary>Macro thread: draft-reconciled "Load from System" (fetch + compare + optional dialog, then populate).</summary>
    private void RunReconciledLoad()
    {
        string loadOperationKey = $"{Contract.ModuleName} — Loading from System";
        try
        {
            ReconciledLoadResult result;
            using (LoadingOverlay.BeginScope(Loc.T("ribbon.load.overlayTitle", ModuleDisplayName), Loc.T("ribbon.load.fetching"), operationKey: loadOperationKey))
            {
                result = Contract.FetchForReconciledLoad();
            }

            // Cancelled: leave every draft, sheet and local file exactly as it was.
            if (result.Cancelled) return;

            if (result.Populate == null || (result.IsEmpty && !PopulateWhenEmpty))
            {
                Contract.SyncLookups?.Invoke(false);
                if (ShowEmptyLoadDialog)
                    MessageBox.Show(EmptyLoadMessage, Loc.T("ribbon.load.emptyTitle", ModuleDisplayName), MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (LoadingOverlay.BeginScope(Loc.T("ribbon.load.overlayTitle", ModuleDisplayName), Loc.T("ribbon.load.syncLookups"), operationKey: loadOperationKey))
            using (SyncHelper.BeginSynchronousScope())
            {
                using (SheetOperations.Freeze())
                {
                    LoadingOverlay.Report(Loc.T("ribbon.load.syncLookups"));
                    Contract.SyncLookups?.Invoke(false);

                    LoadingOverlay.Report(Loc.T("ribbon.load.populating"));
                    result.Populate();
                    TableSortEngine.ReapplySavedSortsForWorkbook();
                }
            }
            Contract.UpdateWindowCaption();
            SheetOperations.ShowStatusConfirmation(!string.IsNullOrWhiteSpace(result.PostLoadStatusMessage)
                ? result.PostLoadStatusMessage!
                : ServerEnvironment.IsOffline
                    ? Loc.T("ribbon.load.doneOffline", ModuleDisplayName)
                    : Loc.T("ribbon.load.doneOnline", ModuleDisplayName));
            RibbonUi?.Invalidate();
            try { _ = CommentsTaskPaneManager.RefreshBadgeCountsAsync(ResolveManagerKey()); } catch { }

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { Contract.NotifyAfterLoad(); }
                catch (Exception hookEx) { AppLogger.Warn($"[{Contract.ModuleName}] OnAfterLoad hook failed: {hookEx.Message}"); }
            });
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{Contract.ModuleName}] Reconciled load failed", ex);
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(Loc.T("ribbon.load.errorBody", ModuleDisplayName, ex.Message), Loc.T("ribbon.load.errorTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public virtual void OnSaveClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() => Contract.Save());
    }

    public virtual void OnValidateClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() => Contract.Validate());
    }

    // =========================================================================
    // 4. ROW MANAGEMENT CALLBACKS
    // =========================================================================
    public bool GetInsertAtTopPressed(IRibbonControl control)
        => TableRowManager.IsInsertAtTopEnabled;

    /// <summary>Refreshes the per-table toggle buttons (sheet switch / table selection change).</summary>
    public static void InvalidateTableToggleControls()
    {
        try { RibbonUi?.InvalidateControl("btnToggleInsertTop"); } catch { }
        try { RibbonUi?.InvalidateControl("btnToggleTotalRow"); } catch { }
        try { RibbonUi?.InvalidateControl("btnToggleGuidePanel"); } catch { }
        try { RibbonUi?.InvalidateControl("btnToggleCommentsPanel"); } catch { }
        try { RibbonUi?.InvalidateControl("btnAiSearch"); } catch { }
        try { AiSearchTaskPaneManager.RefreshActiveWorkbookContext(); } catch { }
        InvalidateSortControls();
    }

    // =========================================================================
    // 4a. TABLE SORT (available in Read-Only mode: sorting is a view operation)
    // =========================================================================
    public static void InvalidateSortControls()
    {
        foreach (string id in new[] { "btnTableSort", "lblSortTable", "lblSortStatus", "btnClearTableSort", "btnShowAllRows" })
        {
            try { RibbonUi?.InvalidateControl(id); } catch { }
        }
    }

    protected static string BuildSortGroupXml() => @"
                <group id='grpTableSort' getLabel='GetLocalizedLabel'>
                  <button id='btnTableSort'
                          size='large'
                          imageMso='SortDialog'
                          getLabel='GetLocalizedLabel'
                          getEnabled='GetTableSortEnabled'
                          getScreentip='GetLocalizedScreentip'
                          getSupertip='GetTableSortSupertip'
                          onAction='OnTableSortClicked' />
                  <box id='boxSortStatus' boxStyle='vertical'>
                    <labelControl id='lblSortTable' getLabel='GetSortTableLabel' />
                    <labelControl id='lblSortStatus' getLabel='GetSortStatusLabel' />
                    <box id='boxSortActions' boxStyle='horizontal'>
                      <button id='btnClearTableSort'
                              imageMso='SortClear'
                              getLabel='GetLocalizedLabel'
                              getEnabled='GetClearTableSortEnabled'
                              getScreentip='GetLocalizedScreentip'
                              getSupertip='GetLocalizedSupertip'
                              onAction='OnClearTableSortClicked' />
                      <button id='btnShowAllRows'
                              imageMso='FilterClearAllFilters'
                              getLabel='GetLocalizedLabel'
                              getEnabled='GetShowAllRowsEnabled'
                              getScreentip='GetLocalizedScreentip'
                              getSupertip='GetLocalizedSupertip'
                              onAction='OnShowAllRowsClicked' />
                    </box>
                  </box>
                </group>";

    public bool GetTableSortEnabled(IRibbonControl control)
    {
        try { return ExcelDnaUtil.Application != null; } catch { return false; }
    }

    public string GetTableSortSupertip(IRibbonControl control)
    {
        var state = TableSortEngine.GetActiveTableSortState();
        string baseTip = Loc.T("ribbon.sort.supertip");
        return state.HasTable && state.Criteria.Count > 0
            ? $"{baseTip}\n{Loc.T("ribbon.sort.statusLabel", TableSortEngine.FormatSortSummary(state.Criteria, 5))}"
            : baseTip;
    }

    public string GetSortTableLabel(IRibbonControl control)
    {
        var state = TableSortEngine.GetActiveTableSortState();
        return state.HasTable ? Loc.T("ribbon.sort.tableLabel", state.TableName ?? string.Empty) : Loc.T("ribbon.sort.noTable");
    }

    public string GetSortStatusLabel(IRibbonControl control)
    {
        var state = TableSortEngine.GetActiveTableSortState();
        if (!state.HasTable) return Loc.T("ribbon.sort.statusDefault");
        dynamic? activeTable = TableSortEngine.ResolveActiveTable();
        bool filtered = TableSortEngine.IsTableFiltered(activeTable);
        int hiddenCount = TableSortEngine.GetHiddenColumns(activeTable).Count;
        string hiddenSuffix = hiddenCount > 0 ? $" • {Loc.T("ribbon.sort.hiddenCount", hiddenCount)}" : string.Empty;
        if (state.Criteria.Count == 0)
        {
            if (!filtered) return Loc.T("ribbon.sort.statusDefault") + hiddenSuffix;
            return (TableSortEngine.HasDefaultFilter(state.TableName)
                ? Loc.T("ribbon.sort.focusActive")
                : Loc.T("ribbon.sort.filterActive", FilterSummaryOrDots(state.TableName))) + hiddenSuffix;
        }
        string sortText = TableSortEngine.FormatSortSummary(state.Criteria);
        return (filtered ? $"{sortText} • {Loc.T("ribbon.sort.filterActive", FilterSummaryOrDots(state.TableName))}" : sortText) + hiddenSuffix;
    }

    private static string FilterSummaryOrDots(string? tableName)
    {
        try
        {
            TableFilterSpec? f = TableSortEngine.GetActiveFilter(TableSortEngine.ResolveActiveTable());
            string s = TableSortEngine.FormatFilterSummary(f, 30);
            return s.Length > 0 ? s : "…";
        }
        catch { return "…"; }
    }

    public bool GetClearTableSortEnabled(IRibbonControl control)
    {
        var state = TableSortEngine.GetActiveTableSortState();
        if (!state.HasTable) return false;
        if (state.Criteria.Count > 0 || (!string.IsNullOrWhiteSpace(state.TableName) && TableSortPreferences.HasSavedView(state.TableName)))
            return true;
        if (TableSortEngine.GetHiddenColumns(TableSortEngine.ResolveActiveTable()).Count > 0)
            return true;
        // Default Project Focus not currently applied (user showed all) => Reset can restore it.
        return TableSortEngine.HasDefaultFilter(state.TableName)
            && !TableSortEngine.IsTableFiltered(TableSortEngine.ResolveActiveTable());
    }

    public bool GetShowAllRowsEnabled(IRibbonControl control)
    {
        try
        {
            dynamic? table = TableSortEngine.ResolveActiveTable();
            if (table == null) return false;
            if (AuthContext.IsProjectFocusHardGated && TableSortEngine.HasDefaultFilter(Convert.ToString(table.Name))) return false;
            return TableSortEngine.IsTableFiltered(table);
        }
        catch { return false; }
    }

    public void OnShowAllRowsClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic? table = TableSortEngine.ResolveActiveTable();
                if (table == null) return;
                string name = Convert.ToString(table.Name) ?? string.Empty;
                if (AuthContext.IsProjectFocusHardGated && TableSortEngine.HasDefaultFilter(name)) return;
                TableSortEngine.ClearFilter(table, persist: true);
                SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.sort.showAllDone", name));
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{Contract.ModuleName}] Show all rows failed: {ex.Message}");
            }
        });
    }

    public void OnTableSortClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                var tables = TableSortEngine.GetSheetTables();
                if (tables.Count == 0)
                {
                    SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.sort.noTable"));
                    return;
                }

                var active = TableSortEngine.GetActiveTableSortState();
                using (AutoBugReporter.SuppressPopupWatcher())
                using (var dlg = new TableSortDialog(tables, active.TableName, name =>
                {
                    try { return TableSortEngine.GetCurrentSort(FindTableOnActiveSheet(name)); }
                    catch { return new List<TableSortCriterion>(); }
                }, name =>
                {
                    try
                    {
                        dynamic? t = FindTableOnActiveSheet(name);
                        if (t == null) return null;
                        TableFilterSpec? activeFilter = TableSortEngine.GetActiveFilter(t);
                        if (activeFilter is { IsEmpty: false }) return activeFilter;
                        if (TableSortEngine.IsTableFiltered(t)) return null;
                        var view = TableSortPreferences.GetSavedView(name);
                        return view?.FilterOverridden == true ? view.Filter : TableSortEngine.GetDefaultFilter(name);
                    }
                    catch { return null; }
                }, name => TableSortEngine.IsTableFiltered(FindTableOnActiveSheet(name)),
                name =>
                {
                    try { return TableSortEngine.GetColumnDistinctValues(FindTableOnActiveSheet(name)); }
                    catch { return new Dictionary<string, List<string>>(); }
                },
                name =>
                {
                    try { return TableSortEngine.GetHiddenColumns(FindTableOnActiveSheet(name)); }
                    catch { return new List<string>(); }
                }))
                {
                    var owner = ExcelOwnerWindow.TryCreate();
                    DialogResult dr = owner != null ? dlg.ShowDialog(owner) : dlg.ShowDialog();
                    if (dr != DialogResult.OK) return;

                    if (dlg.IsShowAllRequested)
                    {
                        dynamic? target = dlg.SelectedTableName != null ? FindTableOnActiveSheet(dlg.SelectedTableName) : null;
                        if (target != null) TableSortEngine.ClearFilter(target, persist: true);
                        SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.sort.showAllDone", dlg.SelectedTableName ?? string.Empty));
                        return;
                    }

                    if (dlg.IsResetRequested)
                    {
                        dynamic? target = dlg.SelectedTableName != null ? FindTableOnActiveSheet(dlg.SelectedTableName) : null;
                        if (target != null) TableSortEngine.ResetToDefault(target);
                        SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.sort.resetDone", dlg.SelectedTableName ?? string.Empty));
                        return;
                    }

                    dynamic? viewTarget = dlg.SelectedTableName != null ? FindTableOnActiveSheet(dlg.SelectedTableName) : null;
                    if (viewTarget == null)
                    {
                        SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.sort.noTable"));
                        return;
                    }
                    TableSortResult result = TableSortEngine.ApplyView(viewTarget, dlg.SelectedCriteria, dlg.SelectedFilter, persist: true, hiddenColumns: dlg.SelectedHiddenColumns);
                    SheetOperations.ShowStatusConfirmation(result.Success
                        ? Loc.T("ribbon.sort.viewApplied", result.TableName ?? string.Empty, TableSortEngine.FormatSortSummary(result.AppliedCriteria, 5))
                        : (result.ErrorMessage ?? Loc.T("ribbon.sort.noColumns")));
                }
                InvalidateSortControls();
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{Contract.ModuleName}] Table sort failed: {ex.Message}");
            }
        });
    }

    private static dynamic? FindTableOnActiveSheet(string tableName)
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            return app.ActiveWorkbook.ActiveSheet.ListObjects[tableName];
        }
        catch { return null; }
    }

    public void OnClearTableSortClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic? table = TableSortEngine.ResolveActiveTable();
                if (table == null) return;
                string name = Convert.ToString(table.Name) ?? string.Empty;
                TableSortEngine.ResetToDefault(table);
                SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.sort.resetDone", name));
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{Contract.ModuleName}] Clear table sort failed: {ex.Message}");
            }
        });
    }

    public void OnToggleInsertAtTopClicked(IRibbonControl control, bool isPressed)
    {
        dynamic? activeTable = TableRowManager.ResolveActiveTable();
        string? activeTableName = null;
        try { activeTableName = activeTable?.Name?.ToString(); } catch { }

        if (!string.IsNullOrWhiteSpace(activeTableName))
            TableRowManager.SetInsertAtTopForTable(activeTableName, isPressed);
        else
            TableRowManager.IsInsertAtTopEnabled = isPressed;

        try { RibbonUi?.InvalidateControl(control.Id); } catch { }

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic? table = TableRowManager.ResolveActiveTable();
                if (table != null)
                {
                    TableRowManager.CleanSingleTableEmptyRows(table);
                }
                else
                {
                    dynamic xlApp = ExcelDnaUtil.Application;
                    dynamic? ws = xlApp.ActiveWorkbook?.ActiveSheet;
                    if (ws != null) TableRowManager.CleanActiveSheetTables(ws);
                }
            }
            catch { }

            bool hasTable = !string.IsNullOrWhiteSpace(activeTableName);
            string message = isPressed
                ? (hasTable ? Loc.T("ribbon.rows.insertTopOnTable", activeTableName!) : Loc.T("ribbon.rows.insertTopOn"))
                : (hasTable ? Loc.T("ribbon.rows.insertBottomOnTable", activeTableName!) : Loc.T("ribbon.rows.insertBottomOn"));
            SheetOperations.ShowStatusConfirmation(message);
        });
    }

    public void OnCleanEmptyRowsClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                dynamic? ws = xlApp.ActiveWorkbook?.ActiveSheet;
                if (ws == null) return;

                int tablesCleaned;
                using (LoadingOverlay.BeginScope(Loc.T("ribbon.rows.trimOverlay", ModuleDisplayName), Loc.T("ribbon.rows.trimStep"),
                           operationKey: $"{Contract.ModuleName} — Trimming Empty Rows"))
                {
                    tablesCleaned = TableRowManager.CleanActiveSheetTables(ws);
                }
                SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.rows.trimDone", tablesCleaned));
            }
            catch (Exception ex)
            {
                MessageBox.Show(Loc.T("ribbon.rows.trimErrorBody", ex.Message), Loc.T("ribbon.rows.trimErrorTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        });
    }

    /// <summary>Called on the macro thread after duplicate rows were removed (COM flags already restored).</summary>
    protected virtual void OnAfterDuplicateRowsCleaned(int removedCount) { }

    public void OnCleanDuplicateRowsClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                dynamic? ws = xlApp.ActiveWorkbook?.ActiveSheet;
                if (ws == null) return;

                int totalDuplicatesRemoved = 0;
                var warnings = new List<string>();

                // Excel state is restored (scope disposed) before any modal dialog is shown below.
                using (SheetOperations.Freeze((object)xlApp))
                using (LoadingOverlay.BeginScope(Loc.T("ribbon.rows.dedupeOverlay", ModuleDisplayName), Loc.T("ribbon.rows.dedupeStep"),
                           operationKey: $"{Contract.ModuleName} — Removing Duplicates"))
                {
                    foreach (dynamic table in ws.ListObjects)
                    {
                        totalDuplicatesRemoved += TableRowManager.CleanTableDuplicateRows(table, warnings);
                    }
                }

                if (totalDuplicatesRemoved > 0)
                {
                    try { OnAfterDuplicateRowsCleaned(totalDuplicatesRemoved); }
                    catch (Exception hookEx) { AppLogger.Warn($"[ManagerRibbonBase] OnAfterDuplicateRowsCleaned failed: {hookEx.Message}"); }
                    SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.rows.dedupeStatus", totalDuplicatesRemoved));
                    MessageBox.Show(
                        Loc.T("ribbon.rows.dedupeBody", totalDuplicatesRemoved) + "\n\n" +
                        string.Join("\n", warnings),
                        Loc.T("ribbon.rows.dedupeTitle"),
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                }
                else
                {
                    SheetOperations.ShowStatusConfirmation(Loc.T("ribbon.rows.dedupeNoneStatus"));
                    MessageBox.Show(
                        Loc.T("ribbon.rows.dedupeNoneBody"),
                        Loc.T("ribbon.rows.dedupeNoneTitle"),
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(Loc.T("ribbon.rows.dedupeErrorBody", ex.Message), Loc.T("ribbon.rows.dedupeErrorTitle"), MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        });
    }

    public void OnInsertTableRowClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(TableRowManager.InsertRowCommand);
    }

    public void OnDeleteTableRowClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(TableRowManager.DeleteSelectedRowCommand);
    }

    public bool GetTotalRowPressed(IRibbonControl control)
    {
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? table = xlApp.ActiveCell?.ListObject;
            if (table != null)
            {
                return (bool)table.ShowTotals;
            }
        }
        catch { }
        return false;
    }

    public void OnToggleTotalRowClicked(IRibbonControl control, bool isPressed)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;
                dynamic? ws = xlApp.ActiveWorkbook?.ActiveSheet;
                if (ws == null) return;

                dynamic? table = xlApp.ActiveCell?.ListObject;
                if (table == null && ws.ListObjects.Count > 0)
                {
                    table = ws.ListObjects[1]; // Fallback to first table on sheet
                }
                if (table == null) return;

                table.ShowTotals = isPressed;

                if (isPressed)
                {
                    // Configure default calculation for summable columns
                    int colCount = (int)table.ListColumns.Count;
                    for (int c = 1; c <= colCount; c++)
                    {
                        dynamic col = table.ListColumns[c];
                        string header = col.Name?.ToString() ?? string.Empty;

                        if (ShouldSumColumnInTotalRow(header))
                        {
                            col.TotalsCalculation = 1; // xlTotalsCalculationSum
                            try { col.Total.NumberFormat = "#,##0.00"; } catch { }
                        }
                    }
                }

                RibbonUi?.InvalidateControl(control.Id);
                SheetOperations.ShowStatusConfirmation(isPressed ? Loc.T("ribbon.rows.totalOn") : Loc.T("ribbon.rows.totalOff"));
            }
            catch (Exception ex)
            {
                AppLogger.Error("Failed toggling Total Row", ex);
            }
        });
    }

    // =========================================================================
    // 5. SUPPORT CALLBACKS
    // =========================================================================
    public void OnReportBugClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;

                string activeSheet = string.Empty;
                try { activeSheet = Convert.ToString(xlApp.ActiveSheet?.Name) ?? string.Empty; } catch { }

                // Capture while the workbook is still unobstructed by the dialog.
                byte[]? screenshot = BugReportRepository.CaptureScreenPng();

                // Modal dialog exception (CLAUDE.md Rule 5.2): Excel must repaint & respond while the dialog is open.
                SheetOperations.UnfreezeForModal((object)xlApp);

                var context = new BugReportContext
                {
                    SourceModule = Contract.ModuleName,
                    ActiveSheet = activeSheet,
                    AppVersion = BugReportRepository.ResolveAppVersion(),
                    IsOffline = ServerEnvironment.IsOffline,
                    InitialScreenshotPng = screenshot
                };

                using var dialog = new BugReportSubmitDialog(context);
                dialog.ShowDialog(new ExcelOwnerWindow(ExcelDnaUtil.WindowHandle));
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[{Contract.ModuleName}] Report Bug dialog failed", ex);
                MessageBox.Show(Loc.T("common.bugReport.openFailed", ex.Message), Loc.T("ribbon.support.bug.label"), MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        });
    }

    public void OnCollectiveDictionaryClicked(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                dynamic xlApp = ExcelDnaUtil.Application;

                // Modal dialog exception (CLAUDE.md Rule 5.2): Excel must repaint & respond while the dialog is open.
                SheetOperations.UnfreezeForModal((object)xlApp);

                DictionaryLauncher.Show(new ExcelOwnerWindow(ExcelDnaUtil.WindowHandle), ResolveExcelCellAtPoint);
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[{Contract.ModuleName}] Collective Dictionary dialog failed", ex);
                MessageBox.Show(Loc.T("dict.openFailed", ex.Message), Loc.T("ribbon.support.dictionary.label"), MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        });
    }

    /// <summary>
    /// Resolves the worksheet cell under a screen point (pixels) into a Cell Guide snapshot for the
    /// "Pick Text on Screen" tool. Runs synchronously inside the QueueAsMacro callback that hosts the dialog loop.
    /// </summary>
    private static CellGuideSnapshot? ResolveExcelCellAtPoint(Point pt)
    {
        CellGuideSnapshot? result = null;
        try
        {
            dynamic xlApp = ExcelDnaUtil.Application;
            dynamic? win = xlApp?.ActiveWindow;
            if (win == null) return null;

            // Nudged probes: AutoFilter button sits at the right of a header; top border of a header sits above the cell.
            dynamic? obj = TryRangeFromPoint(win, pt.X, pt.Y)
                ?? TryRangeFromPoint(win, pt.X - 18, pt.Y)
                ?? TryRangeFromPoint(win, pt.X, pt.Y + 10);

            if (obj == null)
            {
                try
                {
                    foreach (dynamic other in xlApp!.Windows)
                    {
                        try
                        {
                            if (!(bool)other.Visible) continue;
                            obj = TryRangeFromPoint(other, pt.X, pt.Y);
                            if (obj != null) break;
                        }
                        catch { }
                    }
                }
                catch { }
            }

            if (obj != null)
            {
                dynamic? ws = null;
                try { ws = obj.Worksheet; } catch { ws = null; }

                if (ws != null)
                {
                    result = (CellGuideSnapshot)CellContextInspector.Inspect(ws, obj);
                }
                else
                {
                    // Shape: Header Note / Comment popup or AutoFilter button.
                    dynamic? parentWs = null;
                    try { parentWs = obj.Parent; } catch { }

                    dynamic? ownerRange = TryResolveCommentOwnerCell(parentWs, obj);
                    if (ownerRange == null)
                    {
                        try { ownerRange = obj.TopLeftCell; } catch { ownerRange = null; }
                    }

                    if (ownerRange != null)
                    {
                        dynamic? rangeWs = null;
                        try { rangeWs = ownerRange.Worksheet; } catch { }
                        dynamic? inspectWs = rangeWs ?? parentWs;
                        if (inspectWs != null)
                            result = (CellGuideSnapshot)CellContextInspector.Inspect(inspectWs, ownerRange);
                    }
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Info($"[Dictionary] ResolveExcelCellAtPoint failed: {ex.Message}");
            return null;
        }

        if (result == null)
            AppLogger.Info($"[Dictionary] ResolveExcelCellAtPoint: no cell/shape resolved at ({pt.X},{pt.Y}).");
        return result;
    }

    private static dynamic? TryRangeFromPoint(dynamic win, int x, int y)
    {
        try { return win.RangeFromPoint(x, y); }
        catch { return null; }
    }

    /// <summary>Finds the Range owning the Note/Comment whose popup Shape is <paramref name="shape"/>.</summary>
    private static dynamic? TryResolveCommentOwnerCell(dynamic? parentWs, dynamic shape)
    {
        if (parentWs == null) return null;
        try
        {
            string? shapeName = null;
            int shapeId = -1;
            try { shapeName = (string)shape.Name; } catch { }
            try { shapeId = (int)shape.ID; } catch { }

            dynamic comments = parentWs.Comments;
            int count = (int)comments.Count;
            for (int i = 1; i <= count; i++)
            {
                try
                {
                    dynamic c = comments[i];
                    dynamic cs = c.Shape;
                    bool match = false;
                    try { if (shapeId >= 0 && (int)cs.ID == shapeId) match = true; } catch { }
                    if (!match)
                    {
                        try
                        {
                            match = shapeName != null
                                && string.Equals((string)cs.Name, shapeName, StringComparison.OrdinalIgnoreCase);
                        }
                        catch { }
                    }
                    if (match) return c.Parent;
                }
                catch { }
            }
        }
        catch { }
        return null;
    }

    // =========================================================================
    // 6. DEBUG CALLBACKS
    // =========================================================================
    protected virtual void OnAfterPurgeSheetData() { }

#if DEBUG
    public bool GetSimulateOfflinePressed(IRibbonControl control)
        => ServerEnvironment.SimulateOffline;

    public void OnToggleOfflineClicked(IRibbonControl control, bool pressed)
        => ServerEnvironment.ToggleSimulatedOffline(RibbonUi, control.Id, pressed);

    public bool GetSimulateReadOnlyPressed(IRibbonControl control) => AuthContext.SimulateReadOnly;

    public void OnToggleSimulateReadOnlyClicked(IRibbonControl control, bool pressed)
    {
        AuthContext.SimulateReadOnly = pressed;
        RibbonUi?.Invalidate();
        AppLogger.Warn($"[Debug] Simulated Read-Only mode {(pressed ? "ENABLED" : "DISABLED")}.");

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                Contract.UpdateWindowCaption();
                if (AuthContext.IsCurrentWorkbookReadOnly)
                {
                    Arrow.HideAll();
                    ReadOnlyBannerManager.ShowForActiveWorkbook(Contract.ModuleName, AuthContext.ResolvedUsername);
                }
                else
                {
                    ReadOnlyBannerManager.CloseAll();
                }
                CommentsTaskPaneManager.RefreshAccessForAllPanes();
                SheetOperations.ShowStatusConfirmation(pressed ? "[DEBUG] Simulated Read-Only Mode ENABLED." : "[DEBUG] Simulated Read-Only Mode DISABLED.");
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[Debug] Simulate Read-Only refresh failed: {ex.Message}");
            }
        });
    }

    private static int _mirrorInProgress;

    public void OnMirrorReleaseDataClicked(IRibbonControl control)
    {
        if (ServerEnvironment.IsOffline)
        {
            MessageBox.Show("The server is offline. Disable 'Simulate Server Offline' or Ping Server first.",
                "Mirror Data from Release", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var answer = MessageBox.Show(
            "Mirror live Release data into Debug?\n\n1. Reset the Debug database (debug.*) from Release (excluding 06_Site_Photos rows)\n2. Mirror the Debug server folder (/srv/SKSB_Files_Debug, excluding 06_Site_Photos files)\n3. Start a background OneDrive mirror (SKSB_Debug_Data)\n\nAll current Debug-only changes will be overwritten, and this workbook will reload.",
            "Mirror Data from Release", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (answer != DialogResult.Yes) return;

        if (Interlocked.CompareExchange(ref _mirrorInProgress, 1, 0) != 0) return;

        IntPtr mirrorExcelHwnd = IntPtr.Zero;
        try { mirrorExcelHwnd = Arrow.GetExcelHwnd(ExcelDnaUtil.Application); } catch { }

        Task.Run(async () =>
        {
            try
            {
                int tables = 0, rows = 0;
                string err = "";
                bool ok;
                string fileNote;
                string? fileWarning = null;

                using (LoadingOverlay.BeginScope("Mirror Data from Release", "Step 1/2 — Mirroring database (public → debug)...", excelHwnd: mirrorExcelHwnd))
                {
                    ok = ServerEnvironment.MirrorReleaseToDebug(out tables, out rows, out err);
                    if (ok)
                    {
                        AppLogger.Info($"[Debug Server] Mirrored {tables} tables ({rows} total rows) from 'public' to 'debug'.");
                        LoadingOverlay.Report("Step 2/2 — Mirroring server folder (/srv/SKSB_Files → Debug)...");
                        try
                        {
                            var fileRes = await FileTreeClient.MirrorReleaseToDebugAsync().ConfigureAwait(false);
                            AppLogger.Info($"[Debug Server] Mirrored {fileRes.Files} files ({fileRes.Directories} folders) to /srv/SKSB_Files_Debug in {fileRes.DurationMs} ms (OneDrive background sync started: {fileRes.OneDriveSyncStarted}).");
                            fileNote = $"{fileRes.Files} file(s) mirrored; OneDrive sync running in background.";
                        }
                        catch (Exception ex)
                        {
                            AppLogger.Warn($"[Debug Server] Server folder / OneDrive mirror failed: {ex.Message}");
                            fileWarning = ex.Message;
                            fileNote = "file mirror failed.";
                        }
                    }
                    else
                    {
                        fileNote = "";
                    }
                }

                if (!ok)
                {
                    var failMsg = err;
                    ExcelAsyncUtil.QueueAsMacro(() =>
                        MessageBox.Show($"Failed to mirror Release database:\n\n{failMsg}", "Mirror Failed", MessageBoxButtons.OK, MessageBoxIcon.Error));
                    return;
                }

                int t = tables, r = rows;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    if (fileWarning != null)
                    {
                        MessageBox.Show($"The Debug database was mirrored, but server folder / OneDrive mirroring failed:\n\n{fileWarning}",
                            "Mirror Data from Release", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }

                    Contract.ClearPendingUpload();
                    OnLoadClicked(control);
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { SheetOperations.ShowStatusConfirmation($"[DEBUG SERVER] Mirrored {r} row(s) across {t} table(s) from Release and reloaded {Contract.ModuleName}; {fileNote}"); }
                        catch { }
                    });
                });
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[Debug Server] Mirror failed unexpectedly: {ex.Message}");
            }
            finally
            {
                Interlocked.Exchange(ref _mirrorInProgress, 0);
            }
        });
    }

    public void OnPurgeSheetDataClicked(IRibbonControl control)
    {
        var answer = MessageBox.Show(
            "Purge all sheet data?\n\nCLEARED: table rows (reduced to 1 clean row), top-bar parameter values, and extra Daily Schedule board slots.\nPRESERVED: headers, labels, formulas, formatting, validations, and the Lookups/Data sheets.",
            "Purge Sheet Data", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (answer != DialogResult.Yes) return;

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            SheetOperations.PurgeAllSheetsData();
            OnAfterPurgeSheetData();
            SheetOperations.ShowStatusConfirmation("Purged all sheet data (tables, top bars, and schedule board reset to clean template state).");
        });
    }
#endif
}
