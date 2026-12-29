namespace SKSB_App.VehicleManager;

using SKSB_App.Core.Localization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.Ribbon;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// OdometersTable[Source File] CELLS -> SELECT IN SERVER FILE TREE
// =========================================================================
internal static class OdometerFileActionOverlay
{
    private static readonly FileActionOverlayHost OverlayHost = new("OdometerFiles", TryMatchDoubleClick, OnSelectionChange)
    {
        WorkbookGuard = sh => SheetOperations.IsModuleWorkbook((object)sh.Parent, Events.VehicleSyncDescriptor)
    };

    public static void Register() => OverlayHost.Register();

    public static void Unregister() => OverlayHost.Unregister();

    /// <summary>Resolved 'Source File' cell: target table, row identity and (for unsaved rows) the signature inputs.</summary>
    private sealed record CellContext(string ExcelTable, ComplianceTableInfo? Compliance, long RowId, string Plate, DateOnly Date, string TypeKey, int Row, int Col, string SheetName);

    private static void OnSelectionChange(dynamic sh, dynamic target)
    {
        if (TryResolveCell(target, out CellContext ctx))
            OpenInTree(ctx, focusTree: false);
    }

    private static Action? TryMatchDoubleClick(dynamic sh, dynamic target)
        => TryResolveCell(target, out CellContext ctx) ? () => OpenInTree(ctx, focusTree: true) : null;

    private static DateOnly ToDateOnly(object? raw)
    {
        if (raw is double d) return DateOnly.FromDateTime(DateTime.FromOADate(d));
        if (raw is DateTime dt) return DateOnly.FromDateTime(dt);
        return DateTime.TryParse(raw?.ToString(), out var p) ? DateOnly.FromDateTime(p) : DateOnly.FromDateTime(DateTime.Today);
    }

    private static bool TryResolveCell(dynamic target, out CellContext ctx)
    {
        ctx = null!;
        string sourceHeader = TableMapper.NormalizeHeader(OdometerFilesCoordinator.SourceFileHeader);
        if (!TableMapper.TryResolveDataCell((object)target,
                name => string.Equals(name, "OdometersTable", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(name, ComplianceFilesCoordinator.MasterTable, StringComparison.OrdinalIgnoreCase)
                        || ComplianceFilesCoordinator.FindByExcelTable(name) != null,
                h => string.Equals(h, sourceHeader, StringComparison.OrdinalIgnoreCase), out ResolvedTableCell cell))
            return false;

        string tableName = cell.TableName;
        bool isOdo = string.Equals(tableName, "OdometersTable", StringComparison.OrdinalIgnoreCase);
        bool isMaster = string.Equals(tableName, ComplianceFilesCoordinator.MasterTable, StringComparison.OrdinalIgnoreCase);
        var comp = isOdo || isMaster ? null : ComplianceFilesCoordinator.FindByExcelTable(tableName);

        var read = cell.ReadRow();
        string plate = read("Vehicle Plate")?.ToString() ?? string.Empty;
        if (isMaster)
        {
            ctx = new CellContext(tableName, null, 0, plate, DateOnly.FromDateTime(DateTime.Today), string.Empty, cell.Row, cell.Col, cell.SheetName);
            return true;
        }
        string idHeader = isOdo ? "Fuel Transaction ID" : comp!.IdHeader;
        long rowId = TableMapper.ConvertValue(read(idHeader), typeof(long)) is long l ? l : 0;
        DateOnly date = ToDateOnly(read(isOdo ? "Date" : comp!.DateHeader));
        string typeKey = comp != null && comp.TypeHeader.Length > 0 ? read(comp.TypeHeader)?.ToString() ?? string.Empty : string.Empty;
        ctx = new CellContext(tableName, comp, rowId, plate, date, typeKey, cell.Row, cell.Col, cell.SheetName);
        return true;
    }

    private static bool IsMaster(CellContext c)
        => string.Equals(c.ExcelTable, ComplianceFilesCoordinator.MasterTable, StringComparison.OrdinalIgnoreCase);

    private static (long? FileId, string FileName) GetServerFile(CellContext c)
        => IsMaster(c) ? ComplianceFilesCoordinator.GetMasterServerFile(c.Plate)
            : c.RowId <= 0 ? (null, string.Empty)
            : c.Compliance == null ? OdometerFilesCoordinator.GetServerFile(c.RowId)
            : ComplianceFilesCoordinator.GetServerFile(c.Compliance.DbTable, c.RowId);

    private static bool HasPending(CellContext c)
        => IsMaster(c) ? ComplianceFilesCoordinator.HasPendingMaster(c.Plate)
            : c.Compliance == null
            ? c.RowId > 0 && OdometerFilesCoordinator.IsSavedOdometer(c.RowId) && OdometerFilesCoordinator.HasPendingFor(c.RowId, string.Empty)
            : ComplianceFilesCoordinator.HasPendingFor(c.Compliance.DbTable, c.RowId,
                ComplianceFilesCoordinator.BuildSignature(c.Compliance.DbTable, c.Plate, c.Date, c.TypeKey));

    // Always on the Excel macro thread (queued by FileActionOverlayHost).
    // View/Tree: a linked file focuses it in the File Tree (double-click also focuses the pane).
    // Attach: double-click on an unlinked, non-pending cell picks a local file (upload+link when saved & online, else queued).
    private static void OpenInTree(CellContext c, bool focusTree)
    {
        try
        {
            var (fileId, _) = GetServerFile(c);
            if (fileId is > 0) ManagerRibbonBase.FocusFileTreeEntity(fileId.Value.ToString(), focusTree: focusTree);
            else if (focusTree && !HasPending(c) && !string.IsNullOrWhiteSpace(c.Plate)) AttachFile(c);
            else ManagerRibbonBase.OpenDefaultFileTreeIfSupported();
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[OdometerFiles] Open in file tree failed for {c.ExcelTable} row {c.RowId}: {ex.Message}");
        }
    }

    private static void AttachFile(CellContext c)
    {
        if (AuthContext.IsCurrentWorkbookReadOnly) return;
        bool master = IsMaster(c);
        bool saved = master ? ComplianceFilesCoordinator.IsSavedMaster(c.Plate)
            : c.Compliance == null ? OdometerFilesCoordinator.IsSavedOdometer(c.RowId)
            : ComplianceFilesCoordinator.IsSavedRow(c.Compliance.DbTable, c.RowId);
        if (c.Compliance == null && !master && !saved)
        {
            // Unsaved fuel rows queue the file against their fuel signature (flushed once the row is saved), so a
            // file-less fuel transaction kept as a local Draft can still gain proof and reach the server.
            var draftLog = ReadOdometerRow(c);
            if (draftLog == null)
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(Loc.T("vehicle.files.saveFirst"), Loc.T("vehicle.files.sourceFileTitle"),
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string? draftPath = FileShellHelper.PickSingleFile(Loc.T("vehicle.files.selectSource"), OdometerFilesCoordinator.SourceFileFilter);
            if (draftPath == null) return;
            OdometerFilesCoordinator.QueueForNewOdometer(draftLog, draftPath, OdometerFilesCoordinator.SourceManual);
            WriteCellLabel(c, FileButtonCellStyler.PendingLabel);
            return;
        }

        string? path = FileShellHelper.PickSingleFile(Loc.T("vehicle.files.selectSource"), OdometerFilesCoordinator.SourceFileFilter);
        if (path == null) return;

        string label;
        if (saved && !ServerEnvironment.IsOffline)
        {
            string err;
            bool ok = master
                ? ComplianceFilesCoordinator.TryUploadAndLinkMaster(c.Plate, path, OdometerFilesCoordinator.SourceManual, null, out err)
                : c.Compliance == null
                ? OdometerFilesCoordinator.TryUploadAndLinkSingle(c.RowId, c.Plate, c.Date, path, OdometerFilesCoordinator.SourceManual, null, out err)
                : ComplianceFilesCoordinator.TryUploadAndLinkSingle(c.Compliance.DbTable, c.RowId, c.Plate, c.Date, path,
                    OdometerFilesCoordinator.SourceManual, null, out err);
            if (!ok)
            {
                MessageBox.Show(Loc.T("vehicle.files.attachFailed", err), Loc.T("vehicle.files.sourceFileTitle"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var (fileId, name) = GetServerFile(c);
            label = "▸ " + (string.IsNullOrWhiteSpace(name) ? Loc.T("vehicle.files.fileNum", fileId) : name);
        }
        else
        {
            if (master) ComplianceFilesCoordinator.QueueForMaster(c.Plate, path, OdometerFilesCoordinator.SourceManual);
            else if (c.Compliance == null) OdometerFilesCoordinator.QueueForSavedOdometer(c.RowId, path, OdometerFilesCoordinator.SourceManual);
            else if (saved) ComplianceFilesCoordinator.QueueForSavedRow(c.Compliance.DbTable, c.RowId, path, OdometerFilesCoordinator.SourceManual);
            else ComplianceFilesCoordinator.QueueForNewRow(c.Compliance.DbTable, c.Plate, c.Date, c.TypeKey, path, OdometerFilesCoordinator.SourceManual);
            label = FileButtonCellStyler.PendingLabel;
        }

        WriteCellLabel(c, label);
    }

    private static void WriteCellLabel(CellContext c, string label)
    {
        dynamic xlApp = ExcelDnaUtil.Application;
        dynamic ws;
        try { ws = xlApp.ActiveWorkbook.Worksheets[c.SheetName]; }
        catch { ws = xlApp.ActiveSheet; }
        FileButtonCellStyler.WriteAndStyleCell((object)ws, c.Row, c.Col, label, new Func<string, FileButtonState>(OdometerFilesCoordinator.ClassifyCellLabel));
        try { ComplianceFilesCoordinator.StyleSourceFileColumn(ws, c.ExcelTable); } catch { }
    }

    /// <summary>Reads one OdometersTable row (single bulk 2D read) into an OdometerLog carrying the fuel-signature fields.</summary>
    private static OdometerLog? ReadOdometerRow(CellContext c)
    {
        try
        {
            dynamic ws = ((dynamic)ExcelDnaUtil.Application).ActiveWorkbook.Worksheets[c.SheetName];
            dynamic lo = ws.ListObjects[c.ExcelTable];
            dynamic range = lo.Range;
            int firstCol = (int)range.Column, colCount = (int)range.Columns.Count;
            object[,] hdr = TableMapper.GetRange2DValues((object)lo.HeaderRowRange, 1, colCount);
            object[,] vals = TableMapper.GetRange2DValues((object)ws.Range[ws.Cells[c.Row, firstCol], ws.Cells[c.Row, firstCol + colCount - 1]], 1, colCount);
            var map = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            for (int i = 1; i <= colCount; i++) map.TryAdd(TableMapper.NormalizeHeader(hdr[1, i]?.ToString() ?? string.Empty), vals[1, i]);

            object? Get(string h) => map.TryGetValue(TableMapper.NormalizeHeader(h), out var v) ? v : null;
            string Str(string h, bool time = false) => TableMapper.ConvertValue(Get(h), typeof(string), time) as string ?? string.Empty;
            decimal Dec(string h) => TableMapper.ConvertValue(Get(h), typeof(decimal)) is decimal d ? d : 0m;

            return new OdometerLog
            {
                OdometerID = c.RowId,
                VehiclePlate = c.Plate,
                Date = c.Date,
                Time = Str("Time", time: true),
                ReceiptNumber = Str("Receipt Number"),
                FuelCardNumber = Str("Fuel Card Number"),
                Amount = Dec("Transaction Amount"),
                FuelAmount = Dec("Fuel Amount"),
                PriceAtFueling = Dec("Price at Fueling")
            };
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[OdometerFiles] Could not read fuel row {c.Row} for a draft attach: {ex.Message}");
            return null;
        }
    }
}
