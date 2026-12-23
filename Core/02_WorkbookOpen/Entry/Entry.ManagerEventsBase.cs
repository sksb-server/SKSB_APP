namespace SKSB_App.Core.WorkbookOpen.Entry;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.AiSearch;
using SKSB_App.Core.RuntimeUI.Auth;
using SKSB_App.Core.RuntimeUI.BugReport;
using SKSB_App.Core.RuntimeUI.Comments;
using SKSB_App.Core.RuntimeUI.FileTree;
using SKSB_App.Core.RuntimeUI.Guide;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.RuntimeUI.TableSort;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookOpen.Sync;
using SKSB_App.Core.WorkbookSave.Entry;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// COM event signatures. Declared at namespace level (not nested in the generic base) so the
// delegate types themselves stay non-generic for late-bound COM event subscription.
public delegate void WorkbookBeforeCloseDelegate(dynamic wb, ref bool cancel);
public delegate void WorkbookBeforeSaveDelegate(dynamic wb, bool saveAsUi, ref bool cancel);
public delegate void AppWindowActivateDelegate(dynamic wb, dynamic wn);

/// <summary>
/// Shared add-in lifecycle for every Manager module: Core event chaining, pinned COM event hooks,
/// Ctrl+S interception, delayed startup load and lookup synchronisation.
/// A module supplies its <see cref="SaveContract{T}"/> and (optionally) <see cref="SyncCustomLookups"/>,
/// plus two thin [ExcelCommand] entry points that delegate to <see cref="ExecuteHotKeySave"/> and
/// <see cref="ExecuteDelayedAutoLoad"/> (Excel-DNA only registers commands declared on non-generic types).
/// </summary>
public abstract class ManagerEventsBase<T> : IExcelAddIn
{
    // Static state is per closed generic type, i.e. one set per Manager module.
    private static dynamic? _xlAppRoot;
    private static bool _isExiting = false;
    private static bool _isInternalSaving = false;
    private static bool _delayedAutoLoadRan;
    private static ManagerEventsBase<T>? _instance;

    private static readonly EventsAutoOpen _coreEvents = new();

    // Pinned so the GC can never collect a delegate Excel still holds.
    private static WorkbookBeforeCloseDelegate? _beforeCloseHandler;
    private static WorkbookBeforeSaveDelegate? _beforeSaveHandler;
    private static AppWindowActivateDelegate? _windowActivateHandler;

    // Updater save-and-close handshake (per-PID named events, see UpdateSaveCoordinator).
    private static IDisposable? _updateSaveRegistration;
    private static bool _isUpdateSaving;

    // =========================================================================
    // 1. MODULE CUSTOMIZATION HOOKS
    // =========================================================================
    protected abstract SaveContract<T> Contract { get; }

    /// <summary>Registered name of the module's Ctrl+S [ExcelCommand].</summary>
    protected virtual string HotKeySaveMacroName => "OnHotKeySave";

    /// <summary>Registered name of the module's delayed startup [ExcelCommand].</summary>
    protected virtual string DelayedAutoLoadMacroName => "DelayedAutoLoadMacro";

    /// <summary>Module-specific DataList / auxiliary table syncs. Runs on the Excel macro thread.</summary>
    protected virtual void SyncCustomLookups(bool isInteractive) { }

    protected ManagerEventsBase()
    {
        _instance = this;
        Contract.SyncLookups ??= SyncLookups;
    }

    // =========================================================================
    // 2. ADD-IN LIFECYCLE
    // =========================================================================
    public virtual void AutoOpen()
    {
        AutoBugReporter.InstallForExcelAddIn(Contract.ModuleName);
        try { AiPopupErrorObserver.Start(); } catch { }

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                _coreEvents.AutoOpen();

                HookApplicationEvents();

                XlCall.Excel(XlCall.xlcOnKey, "^s", HotKeySaveMacroName);
                XlCall.Excel(XlCall.xlcOnKey, "^+s", HotKeySaveMacroName);

                if (SheetOperations.IsModuleWorkbook(null, Contract))
                {
                    ExcelAsyncUtil.QueueAsMacro(ExecuteDelayedAutoLoad);
                }
                else
                {
                    double nowSerial = Convert.ToDouble(XlCall.Excel(XlCall.xlfNow));
                    XlCall.Excel(XlCall.xlcOnTime, nowSerial + (1.0 / 86400.0), DelayedAutoLoadMacroName);
                }
            }
            catch (Exception ex)
            {
                AppLogger.Error($"[{Contract.ModuleName}] AutoOpen queued macro failed", ex);
            }
        });
    }

    public virtual void AutoClose()
    {
        // Runs synchronously: SynchronizationManager is torn down right after AutoClose returns,
        // so queuing a macro here would fire SyncMacro against a closing host.
        try { _coreEvents.AutoClose(); } catch { }
        try { FileTreeTaskPaneManager.CloseAll(); } catch { }
        _delayedAutoLoadRan = false;
        UnhookApplicationEvents();
        DisposeUpdateSaveRegistration();
        try { XlCall.Excel(XlCall.xlcOnKey, "^s"); } catch { }
        try { XlCall.Excel(XlCall.xlcOnKey, "^+s"); } catch { }
        try { CommentsTaskPaneManager.CloseAll(); } catch { }
        try { ReadOnlyBannerManager.CloseAll(); } catch { }
    }

    // =========================================================================
    // 3. LOOKUP SYNCHRONISATION
    // =========================================================================
    public virtual void SyncLookups(bool isInteractive)
    {
        void Execute()
        {
            try
            {
                Type[] enums = Contract.EnumsToSync?.Distinct().ToArray() ?? Array.Empty<Type>();
                if (enums.Length > 0) EnumList.Sync(enums);

                SyncCustomLookups(isInteractive);
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{Contract.ModuleName}] SyncLookups warning: {ex.Message}");
            }
        }

        if (SyncHelper.IsSynchronousScope) Execute();
        else ExcelAsyncUtil.QueueAsMacro(Execute);
    }

    // =========================================================================
    // 4. APPLICATION EVENT HOOKS
    // =========================================================================
    protected static void HookApplicationEvents()
    {
        try
        {
            if (_xlAppRoot != null) return;
            _xlAppRoot = ExcelDnaUtil.Application;

            _beforeCloseHandler = new WorkbookBeforeCloseDelegate(OnWorkbookBeforeClose);
            _xlAppRoot.WorkbookBeforeClose += _beforeCloseHandler;

            _beforeSaveHandler = new WorkbookBeforeSaveDelegate(OnWorkbookBeforeSave);
            _xlAppRoot.WorkbookBeforeSave += _beforeSaveHandler;

            _windowActivateHandler = new AppWindowActivateDelegate(OnWindowActivate);
            _xlAppRoot.WindowActivate += _windowActivateHandler;

            if (_updateSaveRegistration == null)
                _updateSaveRegistration = UpdateSaveCoordinator.RegisterManager(OnUpdateSaveRequested);
        }
        catch (Exception ex)
        {
            AppLogger.Error("ManagerEventsBase.HookApplicationEvents failed", ex);
        }
    }

    protected static void UnhookApplicationEvents()
    {
        DisposeUpdateSaveRegistration();
        try
        {
            if (_xlAppRoot != null)
            {
                if (_beforeCloseHandler != null) _xlAppRoot.WorkbookBeforeClose -= _beforeCloseHandler;
                if (_beforeSaveHandler != null) _xlAppRoot.WorkbookBeforeSave -= _beforeSaveHandler;
                if (_windowActivateHandler != null) _xlAppRoot.WindowActivate -= _windowActivateHandler;
                _beforeCloseHandler = null;
                _beforeSaveHandler = null;
                _windowActivateHandler = null;
                _xlAppRoot = null;
            }
        }
        catch { }
    }

    /// <summary>Applies a pending Portal display intent when an already-open manager workbook is re-activated.</summary>
    private static void OnWindowActivate(dynamic wb, dynamic wn)
    {
        try
        {
            var contract = _instance?.Contract;
            if (contract == null || !_delayedAutoLoadRan || _isExiting) return;
            if (!SheetOperations.IsModuleWorkbook((object?)wb, contract)) return;
            string key = ManagerKeys.FromModuleName(contract.ModuleName);
            ExcelAsyncUtil.QueueAsMacro(() => ConsumeAndApplyPendingDisplayIntent(key));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ManagerEventsBase] WindowActivate failed: {ex.Message}");
        }
    }

    private static void ConsumeAndApplyPendingDisplayIntent(string managerKey)
    {
        try
        {
            var intent = AiManagerDisplayDispatcher.TryConsumePendingIntent(managerKey);
            if (intent == null) return;

            AiManagerDisplayDispatcher.ApplyDisplayActionInExcel(intent);

            string? treeTarget = !string.IsNullOrWhiteSpace(intent.SearchTerm) ? intent.SearchTerm : intent.ProjectIds.FirstOrDefault();
            if (!string.IsNullOrWhiteSpace(treeTarget))
            {
                // Reloads an already-visible pane and focuses the new file once the fresh tree arrives.
                ManagerRibbonBase.FocusFileTreeEntity(treeTarget, subfolderHint: null, focusTree: false, refreshIfVisible: true);
            }

            if (intent.ChatHandoff is { Turns.Count: > 0 } chatHandoff)
            {
                AiSearchTaskPaneManager.ImportChatInActiveWorkbook(_instance?.Contract?.ModuleName, chatHandoff);
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ManagerEventsBase] Pending display intent failed: {ex.Message}");
        }
    }

    private static void DisposeUpdateSaveRegistration()
    {
        try { _updateSaveRegistration?.Dispose(); } catch { }
        _updateSaveRegistration = null;
    }

    // =========================================================================
    // 4b. UPDATER SAVE-AND-CLOSE
    // =========================================================================
    /// <summary>Thread-pool callback from the updater's request event; marshals onto the Excel macro thread.</summary>
    private static void OnUpdateSaveRequested(SaveCloseReason reason, Action<UpdateSaveOutcome, string?> ack)
    {
        try
        {
            ExcelAsyncUtil.QueueAsMacro(() => ExecuteSaveAndCloseForUpdate(reason, ack));
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[UpdateSave] Could not queue save-and-close macro: {ex.Message}");
            ack(UpdateSaveOutcome.Blocked, "Excel could not accept the save request.");
        }
    }

    private static void ExecuteSaveAndCloseForUpdate(SaveCloseReason reason, Action<UpdateSaveOutcome, string?> ack)
    {
        bool autoLogout = reason == SaveCloseReason.AutoLogout;
        if (_isExiting) { ack(UpdateSaveOutcome.Ok, null); return; }
        if (_isUpdateSaving) return;
        _isUpdateSaving = true;
        try
        {
            var contract = _instance?.Contract;
            if (contract == null) { ack(UpdateSaveOutcome.Ok, null); return; }

            dynamic xlApp = ExcelDnaUtil.Application;
            object? wbObj = null;
            try
            {
                object? active = xlApp.ActiveWorkbook;
                if (active != null && SheetOperations.IsModuleWorkbook(active, contract)) wbObj = active;
            }
            catch { }
            if (wbObj == null)
            {
                try
                {
                    foreach (dynamic wb in xlApp.Workbooks)
                    {
                        if (SheetOperations.IsModuleWorkbook((object?)wb, contract)) { wbObj = (object)wb; break; }
                    }
                }
                catch { }
            }
            if (wbObj == null) { ack(UpdateSaveOutcome.Ok, null); return; }

            // Save/close helpers operate on ActiveWorkbook, so bring the module workbook forward first.
            try { ((dynamic)wbObj).Activate(); } catch { }

            if (SheetOperations.IsMasterTemplateFile() || SheetOperations.IsTemplateEditMode)
            {
                if (!autoLogout) UpdateSaveCoordinator.FocusWindow(ExcelDnaUtil.WindowHandle);
                ack(UpdateSaveOutcome.Blocked, $"{contract.ModuleName} is open in Template Edit mode. Please save and close it manually before updating.");
                return;
            }

            if (!AuthContext.CanCurrentWorkbookSave)
            {
                ack(UpdateSaveOutcome.Ok, null);
                ForceCloseWorkbook(wbObj);
                return;
            }

            bool saved = autoLogout ? SaveEntry.TrySaveForAutoLogout(contract) : SaveEntry.TrySaveForUpdate(contract);
            if (saved)
            {
                AppLogger.Info($"[{contract.ModuleName}] {(autoLogout ? "Auto-logout" : "Update")} shutdown: saved, closing workbook.");
                ack(UpdateSaveOutcome.Ok, null);
                ForceCloseWorkbook(wbObj);
            }
            else
            {
                if (!autoLogout) UpdateSaveCoordinator.FocusWindow(ExcelDnaUtil.WindowHandle);
                ack(UpdateSaveOutcome.Blocked, $"{contract.ModuleName} could not be saved automatically. Please review any validation errors, conflicts, or prompts in Excel.");
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error("[UpdateSave] Save-and-close for update failed", ex);
            if (!autoLogout) { try { UpdateSaveCoordinator.FocusWindow(ExcelDnaUtil.WindowHandle); } catch { } }
            ack(UpdateSaveOutcome.Blocked, $"{_instance?.Contract.ModuleName ?? "Manager"}: {ex.Message}");
        }
        finally
        {
            _isUpdateSaving = false;
        }
    }

    private static void OnWorkbookBeforeClose(dynamic wb, ref bool cancel)
    {
        var contract = _instance?.Contract;
        if (contract == null) return;

        // Workbooks that do not belong to this module are left entirely to Excel.
        if (!SheetOperations.IsModuleWorkbook((object?)wb, contract)) return;

        object wbObj = (object)wb;
        SaveEntry.InterceptClose(
            wbObj,
            ref cancel,
            contract,
            ref _isExiting,
            new Action(UnhookApplicationEvents),
            onForceClose: () => ForceCloseWorkbook(wbObj)
        );
        if (!cancel)
        {
            GuideTaskPaneManager.BeginShutdown();
        }
    }

    /// <summary>
    /// Closes the module workbook without re-running the close interception (used by the Validation Task Pane's
    /// "Save &amp; Close" / DEBUG "Quit Anyway"). Runs on the macro thread.
    /// </summary>
    private static void ForceCloseWorkbook(object wbObj)
    {
        _isExiting = true;
        UnhookApplicationEvents();
        GuideTaskPaneManager.BeginShutdown();
        try { CommentsTaskPaneManager.CloseAll(); } catch { }
        try { ReadOnlyBannerManager.CloseAll(); } catch { }
        SaveEntry.ForceCloseAndQuit(wbObj, "ManagerEventsBase");
    }

    private static void OnWorkbookBeforeSave(dynamic wb, bool saveAsUi, ref bool cancel)
    {
        var contract = _instance?.Contract;
        if (contract == null) return;

        if (!SheetOperations.IsModuleWorkbook((object?)wb, contract)) return;
        if (_isInternalSaving || SheetOperations.IsMasterTemplateFile() || SheetOperations.IsTemplateEditMode) return;

        if (AuthContext.IsCurrentWorkbookReadOnly)
        {
            cancel = true;
            SheetOperations.ShowStatusConfirmation("Read-Only mode: saving is disabled.");
            return;
        }

        // Cancel the native save and re-run it as a queued macro once this COM event has returned.
        cancel = true;
        ExcelAsyncUtil.QueueAsMacro(() => SaveEntry.Save(contract));
    }

    // =========================================================================
    // 5. COMMAND BODIES (called by each module's [ExcelCommand] entry points)
    // =========================================================================
    protected static void ExecuteHotKeySave()
    {
        var contract = _instance?.Contract;

        // Templates, design mode and foreign workbooks get Excel's native save.
        if (contract == null ||
            SheetOperations.IsMasterTemplateFile() ||
            SheetOperations.IsTemplateEditMode ||
            !SheetOperations.IsModuleWorkbook(null, contract))
        {
            _isInternalSaving = true;
            try { XlCall.Excel(XlCall.xlcSave); } finally { _isInternalSaving = false; }
            return;
        }

        if (AuthContext.IsCurrentWorkbookReadOnly)
        {
            SheetOperations.ShowStatusConfirmation("Read-Only mode: saving is disabled.");
            return;
        }

        SaveEntry.Save(contract);
    }

    protected static void ExecuteDelayedAutoLoad()
    {
        var contract = _instance?.Contract;
        if (contract == null) return;
        if (!SheetOperations.IsModuleWorkbook(null, contract)) return;

        if (_delayedAutoLoadRan) return;
        _delayedAutoLoadRan = true;

        dynamic xlApp = ExcelDnaUtil.Application;
        string managerKey = ManagerKeys.FromModuleName(contract.ModuleName);

        void ResolveSession()
        {
            AuthContext.ActiveModuleKey = managerKey;
            if (AuthContext.CurrentSession is { IsSoftLogin: false, IsOfflineSession: false } existing)
            {
                try
                {
                    var refreshed = AuthRepository.RefreshSessionAccess(existing);
                    if (refreshed != null && AuthRepository.HasSessionAccessChanged(existing, refreshed))
                    {
                        AuthContext.SetCurrentSession(refreshed, persistToDisk: true);
                        if (!refreshed.IsAdmin && !refreshed.IsSwitchedUser)
                        {
                            try { AuthSessionStore.SaveOfflineCache(refreshed); } catch { }
                        }
                    }
                }
                catch (Exception ex) { AppLogger.Warn($"[{contract.ModuleName}] Session access refresh failed: {ex.Message}"); }
                return;
            }
            if (AuthContext.CurrentSession is { IsSoftLogin: false }) return;
            AuthSessionSnapshot? resolved = null;
            try { resolved = AuthRepository.TryAutoLoginForCurrentMachine(); }
            catch (Exception ex) { AppLogger.Warn($"[{contract.ModuleName}] Auto-login failed: {ex.Message}"); }
            if (resolved == null && !SKSB_App.Core.Integration.Database.ServerEnvironment.PingServer(out _))
            {
                try { resolved = AuthSessionStore.LoadOfflineCache(MachineIdentity.GetMachineGuid()); } catch { }
            }
            if (resolved != null) AuthContext.SetCurrentSession(resolved, persistToDisk: false);
        }

        bool isTemplateMode = SheetOperations.IsMasterTemplateFile() || SheetOperations.IsTemplateEditMode;
        if (isTemplateMode)
        {
            ResolveSession();
            OfflineSave.HandleStartup(contract);
            EventsAutoOpen.DelayedTemplateCheckMacro();
            LoadingOverlay.SignalExternalHandoff(); // safety net if no overlay signalled
            return;
        }

        object? wbObj = null;
        StartupResult startupResult = default!;
        bool accessDenied = false;
        // Overlay is the outermost scope: Freeze is disposed first (recalc/repaint restored) while the overlay is still up.
        IDisposable? progress = LoadingOverlay.BeginScope(
            Loc.T("startup.overlay.title", Loc.ModuleDisplayName(contract.ModuleName)),
            Loc.T("startup.overlay.verifyingSession"),
            operationKey: $"{contract.ModuleName} — Starting Up",
            startupManagerKey: managerKey);
        bool progressHandedOff = false;
        try
        {
        {
        using var cfDefer = WorkbookMapper.DeferCfRefreshScope();
        using (var freeze = SheetOperations.Freeze((object)xlApp))
        using (var syncScope = SyncHelper.BeginSynchronousScope())
        {
            ResolveSession();
            if (AuthContext.GetAccess(managerKey) == ManagerAccessLevel.None)
            {
                accessDenied = true;
                LoadingOverlay.DismissStartupGuide();
            }
            else
            {
                try
                {
                    if (xlApp.ActiveWorkbook != null && !string.IsNullOrWhiteSpace(contract.WindowCaption))
                        contract.UpdateWindowCaption();
                }
                catch { }

                LoadingOverlay.Report(Loc.T("startup.overlay.checkingConnection"));
                startupResult = OfflineSave.HandleStartup(contract, deferPostLoadUi: true);

                wbObj = xlApp.ActiveWorkbook;
                if (wbObj == null || SheetOperations.IsTemplateEditMode) return;

                LoadingOverlay.Report(Loc.T("startup.overlay.applyingRules"));
                EventsAutoOpen.DelayedTemplateCheckMacro();

                SheetOperations.SetAuxiliarySheetsVisibility(visible: false, synchronous: true);
                TableSortEngine.ReapplySavedSortsForWorkbook(wbObj);
            }
        }

        if (!accessDenied && wbObj != null && !SheetOperations.IsTemplateEditMode)
        {
            WorkbookMapper.FlushPendingCfRefresh((object)xlApp);
            AppLogger.Info($"[{contract.ModuleName}] Auth check: user='{AuthContext.CurrentSession?.Username}', isAdmin={AuthContext.IsAdmin}, switched={AuthContext.IsSwitchedUser}, offline={AuthContext.IsOfflineSession}, activeKey='{AuthContext.ActiveModuleKey}', access={AuthContext.GetAccess(managerKey)}, simReadOnly={AuthContext.SimulateReadOnly}");
            if (AuthContext.IsCurrentWorkbookReadOnly)
            {
                try
                {
                    string caption = Convert.ToString(xlApp.ActiveWindow.Caption) ?? string.Empty;
                    if (!caption.EndsWith(" — [READ-ONLY]", StringComparison.Ordinal))
                        xlApp.ActiveWindow.Caption = caption + " — [READ-ONLY]";
                }
                catch { }
                ReadOnlyBannerManager.ShowForActiveWorkbook(contract.ModuleName, AuthContext.ResolvedUsername);
            }
            ManagerRibbonBase.InvalidateAll();
            try { _ = CommentsTaskPaneManager.RefreshBadgeCountsAsync(managerKey); } catch { }
            if (!string.IsNullOrEmpty(managerKey) && AuthContext.CurrentSession is { UserId: > 0 } currentSession)
            {
                int uid = currentSession.UserId;
                _ = Task.Run(() =>
                {
                    try { NotificationsRepository.ResolveManagerEditedNotifications(uid, managerKey); }
                    catch (Exception ex) { AppLogger.Warn($"[{contract.ModuleName}] Auto-resolve manager edit notifications failed: {ex.Message}"); }
                });
            }
            ManagerRibbonBase.ActivateManagerTab();
            try
            {
                if (UserPreferences.Load().ShowGuideOnStartup)
                {
                    GuideTaskPaneManager.SetVisible(contract.ModuleName, true, persistPreference: false);
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{contract.ModuleName}] Auto-open Cell Guide failed: {ex.Message}");
            }

            try
            {
                ManagerRibbonBase.OpenDefaultFileTreeIfSupported();
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"[{contract.ModuleName}] Auto-open File Tree failed: {ex.Message}");
            }

            ConsumeAndApplyPendingDisplayIntent(managerKey);
        }
        }

        if (accessDenied)
        {
            progress?.Dispose();
            progress = null;
            MessageBox.Show(
                "You do not have access to " + contract.ModuleName + ". Please sign in through Portal or contact an administrator.",
                "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            ForceCloseWorkbook((object)xlApp.ActiveWorkbook);
            return;
        }

        if (wbObj != null && !SheetOperations.IsTemplateEditMode)
        {
            bool showDraftIssues = startupResult.ShowDraftIssues;

            var postLoadDialogs = startupResult.PostLoadDialogs;
            bool hasDialogs = postLoadDialogs != null && postLoadDialogs.Count > 0;
            bool runHook = !startupResult.ShowDraftIssues && startupResult.LoadedData;
            {
                // Hand the overlay to the deferred callback so it stays up until Excel's post-load repaint burst has run.
                var deferredProgress = progress;
                progressHandedOff = true;
                try
                {
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            if (runHook) OfflineSave.RunAfterLoadHook(contract);
                            try { ManagerRibbonBase.BringStartupGuideToFront(); }
                            catch (Exception ex) { AppLogger.Warn($"[{contract.ModuleName}] Bring workflow guide to front failed: {ex.Message}"); }
                        }
                        finally
                        {
                            deferredProgress?.Dispose();
                        }
                    });
                }
                catch
                {
                    // QueueAsMacro threw synchronously, so the lambda never runs: dispose here to avoid a leak.
                    deferredProgress?.Dispose();
                    throw;
                }
            }

            if (showDraftIssues || hasDialogs)
            {
                // Modal post-load dialogs wait until the Startup Workflow Guide closes and Excel unlocks.
                LoadingOverlay.RunAfterStartupGuideClosed(() => ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    if (showDraftIssues)
                    {
                        try { SaveEntry.ShowDraftIssues(contract); }
                        catch (Exception ex) { AppLogger.Warn($"[{contract.ModuleName}] Draft issues dialog failed: {ex.Message}"); }
                    }
                    if (postLoadDialogs != null)
                    {
                        foreach (var show in postLoadDialogs)
                        {
                            try
                            {
                                SheetOperations.UnfreezeForModal();
                                show();
                            }
                            catch (Exception ex)
                            {
                                AppLogger.Warn($"[{contract.ModuleName}] Post-load dialog failed: {ex.Message}");
                            }
                        }
                    }
                }));
            }
        }
        }
        finally
        {
            if (!progressHandedOff) progress?.Dispose();
        }
    }
}
