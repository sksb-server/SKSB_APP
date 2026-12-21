namespace SKSB_App.Core.WorkbookOpen.Sync;

using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.BugReport;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Entry;
using SKSB_App.Core.WorkbookSave.Storage;
using SKSB_App.Core.WorkbookSave.Validation;

/// <summary>Outcome of <see cref="OfflineSave.HandleStartup{T}"/> so callers can run post-load UI after unfreezing.</summary>
public readonly record struct StartupResult(bool LoadedData, bool ShowDraftIssues, IReadOnlyList<Action>? PostLoadDialogs = null);

public static class OfflineSave
{
    public static StartupResult HandleStartup<T>(SaveContract<T> contract, bool deferPostLoadUi = false)
    {
        using var _ = AppLogger.Scope($"OfflineSave.HandleStartup<{typeof(T).Name}>({contract.ModuleName})");
        try
        {
            if (SheetOperations.IsMasterTemplateFile() || SheetOperations.IsTemplateEditMode)
            {
                AppLogger.Info("Design Mode / Master Template File detected: Auto-load bypassed.");
                SheetOperations.ShowStatusConfirmation("Design Mode: Auto-load bypassed.");
                return new StartupResult(false, false);
            }

            using var progress = LoadingOverlay.BeginScope($"{contract.ModuleName} — Starting Up", "Checking PostgreSQL server connection...");

            dynamic xlApp = ExcelDnaUtil.Application;
            List<Action>? deferredDialogs = deferPostLoadUi ? new List<Action>() : null;
            void ShowOrDeferModal(Action showAction)
            {
                if (deferredDialogs != null) { deferredDialogs.Add(showAction); return; }
                using (SheetOperations.SuspendFreezeForModal((object)xlApp)) { showAction(); }
            }
            dynamic? wb = xlApp.ActiveWorkbook;
            dynamic? activeSheetBefore = null;
            try { activeSheetBefore = xlApp.ActiveSheet; } catch { }

            // Make Online/Offline authoritative BEFORE any lookup sync or fetch decides where to read from.
            bool online = ServerEnvironment.PingServer(out string pingError);
            AppLogger.Info($"Startup ping: {(online ? "ONLINE" : $"OFFLINE ({pingError})")}");
            contract.UpdateWindowCaption();

            AppLogger.Info("Calling contract.SyncLookups...");
            LoadingOverlay.Report("Synchronizing lookup lists & dropdowns...");
            contract.SyncLookups?.Invoke(false);

            // Local draft ("Save Draft & Close"): restore it onto the fresh template and let the user finish fixing
            // errors. NEVER auto-upload a draft and NEVER overwrite it with server data.
            if (WorkbookDraft.HasDraft<T>())
            {
                var draft = WorkbookDraft.Load<T>();
                if (draft == null)
                {
                    AppLogger.Warn($"Local draft for {typeof(T).Name} is unreadable; discarding it and continuing normal startup.");
                    WorkbookDraft.Clear<T>();
                }
                else
                {
                    AppLogger.Info($"Restoring local draft saved {draft.SavedUtc.ToLocalTime():yyyy-MM-dd HH:mm:ss} ({draft.ErrorCount} error(s)).");
                    LoadingOverlay.Report("Restoring local draft...");
                    WorkbookDraft.Restore<T>((object?)wb, draft);
                    if (activeSheetBefore != null)
                    {
                        try { activeSheetBefore.Activate(); } catch { }
                    }
                    contract.UpdateWindowCaption();
                    ManagerRibbonBase.InvalidateRibbon();
                    SheetOperations.ShowStatusConfirmation(
                        $"[LOCAL DRAFT] {contract.ModuleName} restored local draft ({draft.ErrorCount} error(s) to fix before saving to server).");

                    if (!deferPostLoadUi)
                    {
                        progress.Dispose(); // end the overlay before the task pane opens
                        SaveEntry.ShowDraftIssues(contract);
                    }
                    return new StartupResult(false, true);
                }
            }

            bool hasPending = OfflineSnapshot.HasPendingSnapshot<T>();
            AppLogger.Info($"HasPendingSnapshot<{typeof(T).Name}> = {hasPending}");

            // Offline Mode: never try to upload; the pending file stays queued until the server is reachable.
            if (ServerEnvironment.IsOffline)
            {
                LoadOfflineSnapshotIntoWorkbook(contract, xlApp, activeSheetBefore, hasPending, deferPostLoadUi);
                if (!online && ServerEnvironment.IsUpdateRequired)
                {
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            ClientVersionGuard.ShowUpdateRequiredDialog(
                                Loc.T("ribbon.ping.updateRequiredTitle"),
                                Loc.T("ribbon.ping.updateRequiredHeading", ServerEnvironment.RequiredVersion),
                                Loc.T("ribbon.ping.updateRequiredBody", ClientVersionGuard.GetLocalVersion(), ServerEnvironment.RequiredVersion),
                                allowStayOffline: true);
                        }
                        catch (Exception ex) { AppLogger.Warn($"Update-required dialog failed: {ex.Message}"); }
                    });
                }
                return new StartupResult(true, false, deferredDialogs);
            }

            if (hasPending)
            {
                string pendingFilePath = OfflineSnapshot.GetPendingUploadPath<T>();
                var pendingData = OfflineSnapshot.LoadPendingSnapshot<T>();
                bool isValid = pendingData != null && (contract.ValidateOfflinePayload?.Invoke(pendingData) ?? true);
                AppLogger.Info($"Pending snapshot loaded. Valid = {isValid}");

                if (!isValid)
                {
                    AppLogger.Warn("Found a corrupt or invalid offline pending file. Aborting upload.");
                    ShowOrDeferModal(() =>
                    {
                        const string msg = "Found a corrupt or invalid offline pending file. The upload has been aborted to protect the database.";
                        IWin32Window? owner = ExcelOwnerWindow.TryCreate();
                        using (AutoBugReporter.SuppressPopupWatcher())
                        {
                            if (owner != null) MessageBox.Show(owner, msg, "Upload Rejected", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            else MessageBox.Show(msg, "Upload Rejected", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    });
                    OfflineSnapshot.ClearPendingSnapshot<T>();
                }
                else
                {
                    DateTime localOfflineUtc = File.GetLastWriteTimeUtc(pendingFilePath);
                    DateTime? serverLastUpdateRaw = string.IsNullOrEmpty(contract.ServerTableName)
                        ? null
                        : OfflineSnapshot.GetServerLatestTimestamp(contract.ServerTableName);

                    DateTime? serverLastUpdateUtc = serverLastUpdateRaw.HasValue
                        ? (serverLastUpdateRaw.Value.Kind == DateTimeKind.Utc
                            ? serverLastUpdateRaw.Value
                            : serverLastUpdateRaw.Value.ToUniversalTime())
                        : null;

                    AppLogger.Info($"LocalPendingUtc={localOfflineUtc:yyyy-MM-dd HH:mm:ss}, ServerLatestUtc={serverLastUpdateUtc:yyyy-MM-dd HH:mm:ss}");

                    bool canCommit = true;
                    if (serverLastUpdateUtc.HasValue && serverLastUpdateUtc.Value > localOfflineUtc)
                    {
                        var serverData = contract.FetchFromServer != null ? contract.FetchFromServer() : default;
                        string diffMessage = contract.FormatConflictSummary != null && serverData != null
                            ? contract.FormatConflictSummary(pendingData!, serverData)
                            : $"  Your Offline Save: {localOfflineUtc.ToLocalTime():yyyy-MM-dd HH:mm:ss}\n  Current Server:     {serverLastUpdateUtc.Value.ToLocalTime():yyyy-MM-dd HH:mm:ss}\n";

                        DialogResult dialogChoice;
                        using (SheetOperations.SuspendFreezeForModal((object)xlApp))
                        {
                            dialogChoice = MessageBox.Show(
                                $"=== DATA VERSION CONFLICT DETECTED ===\n" +
                                $"The server was modified after your last offline save.\n\n" +
                                $"{diffMessage}\n\n" +
                                $"Would you like to OVERWRITE the server with your local offline version?\n" +
                                $"  Yes: Overwrite server database with your local offline records.\n" +
                                $"  No:  Discard your offline file and load the latest server copy.",
                                "Synchronization Conflict",
                                MessageBoxButtons.YesNo,
                                MessageBoxIcon.Question
                            );
                        }

                        canCommit = (dialogChoice == DialogResult.Yes);
                        AppLogger.Info($"Offline sync conflict decision: {(canCommit ? "overwrite server with local offline save" : "discard offline save")}.");
                        if (!canCommit) OfflineSnapshot.ClearPendingSnapshot<T>();
                    }
                    if (canCommit)
                    {
                        AppLogger.Info("Committing offline pending save to server...");
                        LoadingOverlay.Report("Uploading pending offline changes to server...");
                        var (success, dbError) = contract.SaveToServer(pendingData!);
                        if (success)
                        {
                            contract.FlushProvenance();
                            OfflineSnapshot.ClearPendingSnapshot<T>();
                            AppLogger.Info("Committed pending snapshot to server successfully. Calling PopulateWorksheet...");

                            // FREEZE SCREEN DURING POPULATION
                            RunPopulateFrozen((object)xlApp, (object?)activeSheetBefore, () =>
                            {
                                LoadingOverlay.Report($"Fetching {contract.ModuleName} records from server...");
                                var authoritative = contract.FetchFromServer != null ? contract.FetchFromServer() : default;
                                LoadingOverlay.Report($"Populating {contract.ModuleName} worksheets...");
                                contract.PopulateWorksheet?.Invoke(authoritative ?? pendingData!);
                            });

                            ShowOrDeferModal(() =>
                                SaveNotificationDialog.ShowSuccess(
                                    contract.ModuleName,
                                    "Offline changes uploaded successfully!\n\n  Committed records to PostgreSQL server.\n  Local pending upload stash has been cleared."
                                ));
                            if (!deferPostLoadUi) RunAfterLoadHook(contract);
                            return new StartupResult(true, false, deferredDialogs);
                        }
                        else
                        {
                            AppLogger.Error($"Could not commit offline file to database: {dbError}");
                            ShowOrDeferModal(() =>
                            {
                                string msg = $"Could not commit offline file to database:\n\n{dbError}\n\nThe offline file has been retained.";
                                IWin32Window? owner = ExcelOwnerWindow.TryCreate();
                                if (owner != null) MessageBox.Show(owner, msg, "Server Upload Failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                else MessageBox.Show(msg, "Server Upload Failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            });
                        }
                    }
                }
            }

            if (contract.FetchFromServer != null)
            {
                LoadingOverlay.Report($"Fetching {contract.ModuleName} records from server...");
                AppLogger.Info("Calling contract.FetchFromServer()...");
                var serverData = contract.FetchFromServer();
                bool isEmpty = contract.IsDatasetEmpty(serverData);
                AppLogger.Info($"FetchFromServer returned: DataIsNull={serverData == null}, IsEmpty={isEmpty}");

                if (serverData != null && (!isEmpty || contract.PopulateStartupWhenEmpty))
                {
                    AppLogger.Info("Calling contract.PopulateWorksheet with server records...");

                    // TOP-LEVEL FREEZE FOR THE ENTIRE POPULATE PASS
                    RunPopulateFrozen((object)xlApp, (object?)activeSheetBefore, () =>
                    {
                        LoadingOverlay.Report($"Populating {contract.ModuleName} worksheets...");
                        contract.PopulateWorksheet?.Invoke(serverData);
                    });

                    SheetOperations.ShowStatusConfirmation(ServerEnvironment.IsOffline
                        ? $"[OFFLINE MODE] {contract.ModuleName} loaded from local offline snapshot (server became unreachable)."
                        : $"{contract.ModuleName} records loaded from server.");
                    contract.UpdateWindowCaption();
                    if (!deferPostLoadUi) RunAfterLoadHook(contract);
                    return new StartupResult(true, false, deferredDialogs);
                }
            }

            return new StartupResult(false, false, deferredDialogs);
        }
        catch (Exception ex)
        {
            AppLogger.Error("OfflineSave.HandleStartup failed", ex);
        }
        return new StartupResult(false, false);
    }

    /// <summary>
    /// "Discard Draft &amp; Load Server": deletes the local draft, hides the issue pane and repopulates the workbook
    /// from the server (or the offline snapshot while offline). Must run on the macro thread.
    /// </summary>
    public static void DiscardDraftAndReload<T>(SaveContract<T> contract)
    {
        WorkbookDraft.Clear<T>();
        ValidationTaskPaneManager.HideForActiveWorkbook();
        contract.UpdateWindowCaption();
        ManagerRibbonBase.InvalidateRibbon();

        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic? activeSheetBefore = null;
        try { activeSheetBefore = xlApp.ActiveSheet; } catch { }

        bool loaded = false;
        try
        {
            using (LoadingOverlay.BeginScope($"{contract.ModuleName} — Loading from System", "Fetching records..."))
            {
                LoadingOverlay.Report(ServerEnvironment.IsOffline
                    ? "Loading local offline snapshot..."
                    : $"Fetching {contract.ModuleName} records from server...");
                T? data = contract.FetchFromServer != null
                    ? contract.FetchFromServer()
                    : (ServerEnvironment.IsOffline ? OfflineSnapshot.Load<T>() : default);

                if (data != null && contract.PopulateWorksheet != null)
                {
                    RunPopulateFrozen((object)xlApp, (object?)activeSheetBefore, () =>
                    {
                        LoadingOverlay.Report($"Populating {contract.ModuleName} worksheets...");
                        contract.PopulateWorksheet(data);
                        loaded = true;
                    });
                }
            }
        }
        catch (Exception ex)
        {
            AppLogger.Error($"[{contract.ModuleName}] Discard draft & reload failed", ex);
        }

        contract.UpdateWindowCaption();
        ManagerRibbonBase.InvalidateRibbon();
        SheetOperations.ShowStatusConfirmation(!loaded
            ? $"{contract.ModuleName}: local draft discarded (no records were available to reload)."
            : ServerEnvironment.IsOffline
                ? $"[OFFLINE MODE] {contract.ModuleName}: local draft discarded, reloaded from local offline snapshot."
                : $"{contract.ModuleName}: local draft discarded, records reloaded from server.");
        if (loaded) ExcelAsyncUtil.QueueAsMacro(() => RunAfterLoadHook(contract));
    }

    /// <summary>Offline Mode startup: loads the local snapshot (and auxiliary snapshots) into the workbook.</summary>
    private static void LoadOfflineSnapshotIntoWorkbook<T>(SaveContract<T> contract, dynamic xlApp, dynamic? activeSheetBefore, bool hasPending, bool deferPostLoadUi = false)
    {
        AppLogger.Info("OFFLINE MODE: loading local offline snapshot (no upload attempted).");
        LoadingOverlay.Report("Loading local offline snapshot...");
        var data = contract.FetchFromServer != null ? contract.FetchFromServer() : OfflineSnapshot.Load<T>();
        bool isEmpty = contract.IsDatasetEmpty(data);

        if (data != null && (!isEmpty || contract.PopulateStartupWhenEmpty))
        {
            RunPopulateFrozen((object)xlApp, (object?)activeSheetBefore, () =>
            {
                LoadingOverlay.Report("Populating worksheets from offline snapshot...");
                contract.PopulateWorksheet?.Invoke(data);
            });
        }

        SheetOperations.ShowStatusConfirmation(hasPending
            ? $"[OFFLINE MODE] {contract.ModuleName} loaded from local offline snapshot (pending upload queued)."
            : $"[OFFLINE MODE] {contract.ModuleName} loaded from local offline snapshot.");
        if (!deferPostLoadUi) RunAfterLoadHook(contract);
    }

    /// <summary>Runs a populate pass with Excel frozen, then restores the user's original active sheet.</summary>
    private static void RunPopulateFrozen(object xlApp, dynamic? activeSheetBefore, Action body)
    {
        using (SheetOperations.Freeze(xlApp))
        {
            body();
            if (activeSheetBefore != null)
            {
                try { activeSheetBefore.Activate(); } catch { }
            }
        }
    }

    /// <summary>
    /// Runs <see cref="SaveContract{T}.OnAfterLoad"/> once population finished and Excel state was restored. The
    /// loading overlay is suspended so any modal dialog the hook shows sits cleanly above Excel.
    /// </summary>
    internal static void RunAfterLoadHook<T>(SaveContract<T> contract)
    {
        if (contract.OnAfterLoad == null) return;
        try
        {
            using (LoadingOverlay.Suspend())
            {
                contract.OnAfterLoad.Invoke();
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{contract.ModuleName}] OnAfterLoad hook failed: {ex.Message}");
        }
    }
}