namespace SKSB_App.ReportGenerator;

using System;
using System.Runtime.InteropServices;
using System.Security;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.BugReport;

// Ribbon

[ComVisible(true)]
public class RibbonController : ExcelRibbon
{
    private static IRibbonUI? _ribbonUi;
    public static bool IsAnnotationMode { get; private set; } = false;

    private static string L(string key) => SecurityElement.Escape(Loc.T(key)) ?? string.Empty;

    public override string GetCustomUI(string ribbonId)
    {
        if (AddIn.IsSuppressedByManagerSession() || !AddIn.IsPrimaryInstance()) return string.Empty;

        Loc.ReloadFromPreferences();

        return $@"
        <customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbonLoaded'>
          <ribbon>
            <tabs>
              <tab id='tabPhotoReport' label='{L("report.ribbon.tab")}'>
                <group id='grpTemplates' label='{L("report.ribbon.grpTemplates")}'>
                  <button id='btnNewIJobReport'
                          label='{L("report.ribbon.btnNewIJobReport")}'
                          size='large'
                          imageMso='FileNew'
                          screentip='Create a new workbook from the legacy iJob Report template'
                          onAction='OnNewIJobReportClicked' />
                  <button id='btnFillFromBrkt'
                          label='Fill from BRKT'
                          size='large'
                          imageMso='ImportSharePointList'
                          screentip='Auto-fill case ID, team, date, times, and address from a submitted Telegram BRKT form'
                          onAction='OnFillFromBrktClicked' />
                  <button id='btnNewBrktForm'
                          label='New BRKT Form'
                          size='large'
                          imageMso='DocumentProperties'
                          screentip='Open the BRKT form to submit directly into the database and optionally fill the active sheet'
                          onAction='OnNewBrktFormClicked' />
                </group>
                <group id='grpPhoto' label='{L("report.ribbon.grpPhoto")}'>
                  <toggleButton id='btnDropPanel'
                                label='{L("report.ribbon.btnDropPanel")}'
                                size='large'
                                imageMso='PasteSpecialDialog'
                                screentip='Open the photo staging &amp; bulk insert panel'
                                getPressed='GetDropPanelPressed'
                                onAction='OnToggleDropPanel' />
                  <button id='btnInsertPhoto'
                          label='{L("report.ribbon.btnInsertPhoto")}'
                          size='large'
                          imageMso='PictureInsertFromFile'
                          screentip='Insert photo(s) into the selected cell(s)'
                          onAction='OnInsertPhotoClicked' />
                  <button id='btnClearPhoto'
                          label='{L("report.ribbon.btnClearPhoto")}'
                          size='large'
                          imageMso='Delete'
                          screentip='Remove the photo in the selected cell(s) only'
                          onAction='OnClearPhotoClicked' />
                </group>
                <group id='grpPhotoCells' label='Photo Cells'>
                  <button id='btnMakePhotoCell'
                          label='{L("report.ribbon.btnMakePhotoCell")}'
                          imageMso='TableInsert'
                          screentip='Apply the Photo style to the selected cell(s) and add a + insert button'
                          onAction='OnMakePhotoCellClicked' />
                  <button id='btnMakeDetailPhotoCell'
                          label='{L("report.ribbon.btnMakeDetailPhotoCell")}'
                          imageMso='TableInsert'
                          screentip='Apply the DetailPhoto style (supports up to 2 stacked photos)'
                          onAction='OnMakeDetailPhotoCellClicked' />
                  <button id='btnRemovePhotoCell'
                          label='{L("report.ribbon.btnRemovePhotoCell")}'
                          imageMso='TableDelete'
                          screentip='Reset the selected Photo cell(s) to Normal and remove their + button'
                          onAction='OnRemovePhotoCellClicked' />
                </group>
                <group id='grpOptions' label='Options'>
                  <toggleButton id='btnAutoFit'
                                label='{L("report.ribbon.btnAutoFit")}'
                                imageMso='PictureReset'
                                screentip='Snap images dropped straight onto the worksheet into the cell'
                                getPressed='GetAutoFitPressed'
                                onAction='OnToggleAutoFit' />
                  <toggleButton id='btnTimestamp'
                                label='{L("report.ribbon.btnTimestamp")}'
                                imageMso='DateAndTimeInsert'
                                getPressed='GetTimestampPressed'
                                onAction='OnToggleTimestamp' />
                  <toggleButton id='btnLocation'
                                label='{L("report.ribbon.btnLocation")}'
                                imageMso='HyperlinkInsert'
                                getPressed='GetLocationPressed'
                                onAction='OnToggleLocation' />
                </group>
                <group id='grpAnnotations' label='{L("report.ribbon.grpAnnotations")}'>
                  <toggleButton id='btnAnnotationMode'
                                label='{L("report.ribbon.btnAnnotationMode")}'
                                size='large'
                                imageMso='Callout'
                                getPressed='GetAnnotationModePressed'
                                onAction='OnToggleAnnotationMode' />
                  <button id='btnClearAnnotations'
                          label='{L("report.ribbon.btnClearAnnotations")}'
                          size='large'
                          imageMso='Clear'
                          screentip='Remove annotations on the selected cell(s) only'
                          onAction='OnClearAnnotationsClicked' />
                </group>
                <group id='grpHistory' label='{L("report.ribbon.grpHistory")}'>
                  <button id='btnUndo'
                          label='{L("report.ribbon.btnUndo")}'
                          size='large'
                          imageMso='Undo'
                          getEnabled='GetUndoEnabled'
                          getScreentip='GetUndoScreentip'
                          onAction='OnUndoClicked' />
                  <button id='btnRedo'
                          label='{L("report.ribbon.btnRedo")}'
                          size='large'
                          imageMso='Redo'
                          getEnabled='GetRedoEnabled'
                          getScreentip='GetRedoScreentip'
                          onAction='OnRedoClicked' />
                </group>
                <group id='grpDiag' getLabel='GetDiagnosticsLabel'>
                  <button id='btnViewLogs'
                          label='{L("report.ribbon.btnViewLogs")}'
                          imageMso='FileOpen'
                          onAction='OnViewLogsClicked' />
                  <button id='btnReportBug'
                          label='{L("report.ribbon.btnReportBug")}'
                          imageMso='ReviewNewComment'
                          screentip='Report a bug with screenshots and logs to the SKSB bug tracker'
                          onAction='OnReportBugClicked' />
                </group>
              </tab>
            </tabs>
          </ribbon>
        </customUI>";
    }

    public void OnRibbonLoaded(IRibbonUI ribbon) => _ribbonUi = ribbon;

    // ---- Photo actions
    public void OnInsertPhotoClicked(IRibbonControl control) => PhotoManager.PromptAndInsertPhotos();
    public void OnFillFromBrktClicked(IRibbonControl control) => BrktAutoFiller.PromptAndFillFromBrkt();
    public void OnNewBrktFormClicked(IRibbonControl control) => BrktFormEntryDialog.ShowEntryDialog();
    public void OnClearPhotoClicked(IRibbonControl control) => PhotoManager.ClearSelectedCellPhoto();
    public void OnMakePhotoCellClicked(IRibbonControl control) => PhotoManager.MakeSelectionPhotoCells();
    public void OnMakeDetailPhotoCellClicked(IRibbonControl control) => PhotoManager.MakeSelectionDetailPhotoCells();
    public void OnRemovePhotoCellClicked(IRibbonControl control) => PhotoManager.RemovePhotoCellStyleFromSelection();

    // ---- History (Undo / Redo)
    public bool GetUndoEnabled(IRibbonControl control) => UndoManager.CanUndo;
    public string GetUndoScreentip(IRibbonControl control) =>
        UndoManager.CanUndo ? $"Undo {UndoManager.NextUndoDescription} (Ctrl+Z)" : "Nothing to undo";
    public void OnUndoClicked(IRibbonControl control) => UndoManager.Undo();

    public bool GetRedoEnabled(IRibbonControl control) => UndoManager.CanRedo;
    public string GetRedoScreentip(IRibbonControl control) =>
        UndoManager.CanRedo ? $"Redo {UndoManager.NextRedoDescription} (Ctrl+Y)" : "Nothing to redo";
    public void OnRedoClicked(IRibbonControl control) => UndoManager.Redo();

    public static void RefreshUndoRedo()
    {
        _ribbonUi?.InvalidateControl("btnUndo");
        _ribbonUi?.InvalidateControl("btnRedo");
    }

    // ---- Templates
    public void OnNewIJobReportClicked(IRibbonControl control) => PhotoManager.OpenLegacyIJobTemplate();

    public static bool IsDropPanelVisible => DropZoneTaskPaneManager.IsVisible;

    public static void NotifySelectionChanged(string targetText) => DropZoneTaskPaneManager.UpdateTargetLabel(targetText);

    public static void InvalidateDropPanel() => _ribbonUi?.InvalidateControl("btnDropPanel");

    public bool GetDropPanelPressed(IRibbonControl control) => DropZoneTaskPaneManager.IsVisible;

    public void OnToggleDropPanel(IRibbonControl control, bool isPressed)
    {
        try
        {
            DropZoneTaskPaneManager.SetVisible(isPressed);
            if (isPressed) DropZoneTaskPaneManager.UpdateTargetLabel(PhotoManager.DescribeCurrentSelection());
        }
        catch (Exception ex)
        {
            Logger.LogException("OnToggleDropPanel", ex);
        }
        _ribbonUi?.InvalidateControl("btnDropPanel");
    }

    /// <summary>Refreshes the metadata toggle buttons (called when the drop form changes them).</summary>
    public static void RefreshMetadataToggles()
    {
        _ribbonUi?.InvalidateControl("btnTimestamp");
        _ribbonUi?.InvalidateControl("btnLocation");
    }

    public bool GetAutoFitPressed(IRibbonControl control) => SettingsManager.AutoFitDroppedImages;
    public void OnToggleAutoFit(IRibbonControl control, bool isPressed) => SettingsManager.AutoFitDroppedImages = isPressed;

    // ---- Metadata
    public bool GetTimestampPressed(IRibbonControl control) => SettingsManager.IncludeTimestamp;
    public void OnToggleTimestamp(IRibbonControl control, bool isPressed) { SettingsManager.IncludeTimestamp = isPressed; DropZoneTaskPaneManager.SyncCheckboxes(); }
    public bool GetLocationPressed(IRibbonControl control) => SettingsManager.IncludeLocation;
    public void OnToggleLocation(IRibbonControl control, bool isPressed) { SettingsManager.IncludeLocation = isPressed; DropZoneTaskPaneManager.SyncCheckboxes(); }

    // ---- Annotations
    public bool GetAnnotationModePressed(IRibbonControl control) => IsAnnotationMode;

    public void OnToggleAnnotationMode(IRibbonControl control, bool isPressed)
    {
        IsAnnotationMode = isPressed;

        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic ws = app.ActiveSheet;

            if (IsAnnotationMode)
            {
                app.StatusBar = "ANNOTATION MODE ON: Click on any photo to drop an annotation pointer.";
                if (ws != null) AnnotationManager.EnableAnnotationOverlays(ws);
            }
            else
            {
                app.StatusBar = false;
                if (ws != null) AnnotationManager.ClearAnnotationOverlays(ws);
            }
            if (ws != null) AddIn.SyncSweeperCount(ws);
        }
        catch { }

        _ribbonUi?.InvalidateControl("btnAnnotationMode");
    }

    public void OnClearAnnotationsClicked(IRibbonControl control) => AnnotationManager.ClearSelectedCellAnnotations();

    // ---- Diagnostics
    public string GetDiagnosticsLabel(IRibbonControl control) => Loc.T("report.ribbon.grpDiag", ReportSessionContext.ResolveVersion());

    public void OnViewLogsClicked(IRibbonControl control) => Logger.OpenLog();

    public void OnReportBugClicked(IRibbonControl control)
    {
        try
        {
            string activeSheet = string.Empty;
            try
            {
                activeSheet = (string)((dynamic)ExcelDnaUtil.Application).ActiveSheet.Name;
            }
            catch { }

            byte[]? screenshot = BugReportRepository.CaptureScreenPng();
            var ctx = new BugReportContext
            {
                SourceModule = "ReportGenerator",
                ActiveSheet = activeSheet,
                AppVersion = ReportSessionContext.ResolveVersion(),
                InitialScreenshotPng = screenshot
            };

            using var dlg = new BugReportSubmitDialog(ctx);
            dlg.ShowDialog(new ExcelWindowOwner());
        }
        catch (Exception ex)
        {
            Logger.LogException("OnReportBugClicked", ex);
        }
    }
}
