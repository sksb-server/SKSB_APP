namespace SKSB_App.ReportGenerator;

using System;
using System.Runtime.InteropServices;

// COM event sink

[ComImport]
[Guid("00024413-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IExcelAppEvents
{
    [DispId(0x0000061d)] void NewWorkbook(object wb);
    [DispId(0x00000616)] void SheetSelectionChange(object sh, object target);
    [DispId(0x00000619)] void SheetActivate(object sh);
    [DispId(0x0000061f)] void WorkbookOpen(object wb);
    [DispId(0x00000622)] void WorkbookActivate(object wb);
    [DispId(0x00000623)] void WorkbookBeforeSave(object wb, bool saveAsUI, ref bool cancel);
}

[ComVisible(true)]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IExcelAppEvents))]
public class ExcelAppEventsSink : IExcelAppEvents
{
    public Action<object, object>? SelectionChanged;
    public Action<object>? WorkbookOpenedOrActivated;
    public Action<object>? SheetActivated;
    public Action<object, bool>? WorkbookBeforeSaveAction;

    public void WorkbookBeforeSave(object wb, bool saveAsUI, ref bool cancel)
    {
        Logger.Log($"[EVENT] WorkbookBeforeSave fired (saveAsUI={saveAsUI}, cancel={cancel}).");
        if (!cancel) WorkbookBeforeSaveAction?.Invoke(wb, saveAsUI);
    }

    public void SheetSelectionChange(object sh, object target)
    {
        Logger.Log("[EVENT] SheetSelectionChange fired.");
        SelectionChanged?.Invoke(sh, target);
    }

    public void WorkbookOpen(object wb)
    {
        Logger.Log("[EVENT] WorkbookOpen fired.");
        WorkbookOpenedOrActivated?.Invoke(wb);
    }

    public void NewWorkbook(object wb)
    {
        Logger.Log("[EVENT] NewWorkbook fired.");
        WorkbookOpenedOrActivated?.Invoke(wb);
    }

    public void WorkbookActivate(object wb)
    {
        Logger.Log("[EVENT] WorkbookActivate fired.");
        WorkbookOpenedOrActivated?.Invoke(wb);
    }

    public void SheetActivate(object sh)
    {
        Logger.Log("[EVENT] SheetActivate fired.");
        SheetActivated?.Invoke(sh);
    }
}