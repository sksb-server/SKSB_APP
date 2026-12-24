namespace SKSB_App.Core.RuntimeUI.Comments;

using SKSB_App.Core.Integration.Comments;
using SKSB_App.Core.WorkbookSave.SheetMapper;
using System.Globalization;

/// <summary>
/// Declarative anchor spec for a table: PrimaryKeyHeaders (first header present in the table wins),
/// else FallbackCompositeHeaders (all present headers joined with '|'). LabelHeaders build the display label.
/// </summary>
public sealed record TableAnchorSpec(
    string[] PrimaryKeyHeaders,
    string[] FallbackCompositeHeaders,
    string[] LabelHeaders,
    string LabelPrefix = "");

/// <summary>
/// Resolves an Excel selection into a stable <see cref="CommentAnchor"/> and navigates back to it.
/// MACRO-THREAD ONLY: every member touches Excel COM; every COM read is individually guarded so
/// protected / chart / blank sheets degrade gracefully.
/// </summary>
public static class CommentAnchorResolver
{
    // =========================================================================
    // 1. TABLE KEY REGISTRY
    // =========================================================================
    private const string BoardTable = "DailyScheduleBoard";
    private static readonly string[] None = Array.Empty<string>();
    private static readonly string[] BoardSheets = { "Project Schedule", "Project_Schedule", "Duty Schedule", "Duty_Schedule", "Daily Schedule", "Daily_Schedule", "Schedule" };

    private static TableAnchorSpec P(string[] key, string[] labels, string prefix = "") => new(key, None, labels, prefix);
    private static TableAnchorSpec F(string[] primary, string[] composite, string[] labels, string prefix = "") => new(primary, composite, labels, prefix);

    private static readonly Dictionary<string, TableAnchorSpec> Registry = new(StringComparer.OrdinalIgnoreCase)
    {
        // Staff
        ["AllStaffsTable"] = P(new[] { "Staff ID" }, new[] { "Staff ID", "Short Name", "Full Name" }),
        ["VehicleLicensesTable"] = F(new[] { "License ID" }, new[] { "Staff ID", "License Class" }, new[] { "Staff ID", "Staff Name", "License Class" }),
        ["SkillLicensesTable"] = F(new[] { "Skill License ID", "License ID" }, new[] { "Staff ID", "Skill Type" }, new[] { "Staff ID", "Staff Name", "Skill Type" }),
        ["StaffSalaryTable"] = F(new[] { "Salary ID" }, new[] { "Staff ID", "Effective Date" }, new[] { "Staff ID", "Effective Date" }),
        ["StaffLeavesTable"] = F(new[] { "Leave ID", "DocKey" }, new[] { "Staff ID", "Date From", "Start Date" }, new[] { "Staff ID", "Date From", "Start Date" }),
        // Vehicle
        ["AllVehiclesTable"] = P(new[] { "Vehicle Plate" }, new[] { "Vehicle Plate", "Vehicle Model", "Vehicle Type" }),
        ["MaintenancesTable"] = P(new[] { "Maintenance ID" }, new[] { "Maintenance ID", "Vehicle Plate" }, "Maintenance #"),
        ["ServicesTable"] = P(new[] { "Service ID" }, new[] { "Service ID", "Vehicle Plate" }, "Service #"),
        ["WorkshopsTable"] = P(new[] { "Workshop ID" }, new[] { "Workshop ID", "Workshop Name" }, "Workshop #"),
        ["InsurancesTable"] = P(new[] { "Insurance Renewal ID" }, new[] { "Insurance Renewal ID", "Vehicle Plate" }, "Insurance #"),
        ["InsuranceCompaniesTable"] = P(new[] { "Insurance Company" }, new[] { "Insurance Company" }),
        ["InsuranceClaimsTable"] = P(new[] { "Insurance Claim ID" }, new[] { "Insurance Claim ID", "Vehicle Plate" }, "Ins. Claim #"),
        ["PermitsTable"] = P(new[] { "Permit ID" }, new[] { "Permit ID", "Vehicle Plate" }, "Permit #"),
        ["RoadTaxesTable"] = P(new[] { "Road Tax ID" }, new[] { "Road Tax ID", "Vehicle Plate" }, "Road Tax #"),
        ["InspectionsTable"] = P(new[] { "Inspection ID" }, new[] { "Inspection ID", "Vehicle Plate" }, "Inspection #"),
        ["OdometersTable"] = P(new[] { "Fuel Transaction ID" }, new[] { "Fuel Transaction ID", "Vehicle Plate" }, "Fuel #"),
        ["FuelCardsTable"] = P(new[] { "Fuel Card Number" }, new[] { "Fuel Card Number", "Vehicle Plate" }),
        ["FuelCompanyNamesTable"] = P(new[] { "Fuel Company Names" }, new[] { "Fuel Company Names" }),
        // Project
        ["GeneralProjectsTable"] = P(new[] { "Project Code" }, new[] { "Project Code", "Project Name" }),
        ["InternalProjectsTable"] = P(new[] { "Project Code" }, new[] { "Project Code", "Project Name" }),
        ["AllProjectsTable"] = P(new[] { "Project Code" }, new[] { "Project Code", "Project Name" }),
        ["CompaniesTable"] = P(new[] { "Company ID" }, new[] { "Company ID", "Company Name" }, "Company #"),
        ["AllCompaniesTable"] = P(new[] { "Company ID" }, new[] { "Company ID", "Company Name" }, "Company #"),
        ["InternalCompaniesTable"] = P(new[] { "Company ID" }, new[] { "Company ID", "Legal Company Name" }, "Company #"),
        ["CompanyBankAccountsTable"] = P(new[] { "Account No" }, new[] { "Company ID", "Account No" }),
        // Claim
        ["ClaimsOutTable"] = P(new[] { "Claim ID" }, new[] { "Claim ID", "Project ID", "Amount (Ex-Tax)" }, "Claim #"),
        ["ClaimsInTable"] = P(new[] { "Claim ID" }, new[] { "Claim ID", "Vendor / Merchant", "Amount (Ex-Tax)" }, "Claim #"),
        ["ClaimsTable"] = P(new[] { "Claim ID" }, new[] { "Claim ID", "Project ID", "Amount (Ex-Tax)" }, "Claim #"), // legacy single-sheet workbooks
        ["ClaimTypesTable"] = P(new[] { "GL Code" }, new[] { "GL Code", "Description" }),
        // Schedule
        ["DailyAttendanceTable"] = new(None, new[] { "Date", "Staff ID" }, new[] { "Staff ID", "Staff Name" }),
        ["AttendanceEntriesTable"] = new(None, new[] { "Date", "Staff ID", "Punch Time", "Time" }, new[] { "Staff ID", "Staff Name", "Date" }),
        ["WorkerPreferencesTable"] = P(new[] { "Staff ID" }, new[] { "Staff ID", "Staff Name" }),
        ["TeamTable"] = P(new[] { "Team Name", "Team ID" }, new[] { "Team Name" }),
        ["SkillsTable"] = P(new[] { "Skill Name", "Skill" }, new[] { "Skill Name", "Skill" }),
        ["ProjectRequirementsTable"] = P(new[] { "Project Type" }, new[] { "Project Type" }),
    };

    // =========================================================================
    // 2. KEY NORMALIZATION (deterministic: shared by Resolve and TryNavigateToComment)
    // =========================================================================
    public static string NormalizeKey(string header, object? rawValue)
    {
        if (rawValue == null) return string.Empty;
        string h = (header ?? string.Empty).Trim();

        if (rawValue is DateTime dt) return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

        if (rawValue is double d)
        {
            if (h.Equals("Staff ID", StringComparison.OrdinalIgnoreCase) && d >= 0 && d == Math.Floor(d))
                return ((long)d).ToString("D4", CultureInfo.InvariantCulture);
            if (h.Contains("Date", StringComparison.OrdinalIgnoreCase) && d > 1)
            {
                try { return DateTime.FromOADate(d).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture); } catch { }
            }
            if (h.Contains("Time", StringComparison.OrdinalIgnoreCase) && d >= 0 && d < 1)
            {
                try { return DateTime.FromOADate(d).ToString("HH:mm", CultureInfo.InvariantCulture); } catch { }
            }
            return d.ToString("0.###############", CultureInfo.InvariantCulture);
        }

        string s = (Convert.ToString(rawValue, CultureInfo.InvariantCulture) ?? string.Empty).Trim();
        if (s.Length == 0) return s;

        if (h.Equals("Staff ID", StringComparison.OrdinalIgnoreCase) && long.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out long id))
            return id.ToString("D4", CultureInfo.InvariantCulture);
        if (h.Equals("Vehicle Plate", StringComparison.OrdinalIgnoreCase) ||
            h.Equals("Project Code", StringComparison.OrdinalIgnoreCase) ||
            h.Equals("Project ID", StringComparison.OrdinalIgnoreCase) ||
            h.Equals("GL Code", StringComparison.OrdinalIgnoreCase))
            return s.ToUpperInvariant();
        return s;
    }

    private static string NormalizeDate(object? raw)
    {
        if (raw == null) return string.Empty;
        if (raw is DateTime dt) return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        if (raw is double d)
        {
            try { return DateTime.FromOADate(d).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture); } catch { return string.Empty; }
        }
        string s = (Convert.ToString(raw, CultureInfo.InvariantCulture) ?? string.Empty).Trim();
        if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var p) ||
            DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, out p))
            return p.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        return s;
    }

    private static string CellText(object? v) => v == null ? string.Empty : (Convert.ToString(v, CultureInfo.InvariantCulture) ?? string.Empty).Trim();

    private static int IndexOfHeader(string[] headers, string name)
    {
        for (int i = 0; i < headers.Length; i++)
            if (string.Equals(headers[i], name, StringComparison.OrdinalIgnoreCase)) return i;
        return -1;
    }

    /// <summary>Computes (key,label) for one row. <paramref name="row"/> is aligned to <paramref name="headers"/> (0-based).</summary>
    private static (string Key, string Label) ComputeKey(string tableName, string[] headers, object?[] row, string sheetDate)
    {
        string key = string.Empty;

        if (Registry.TryGetValue(tableName, out var spec))
        {
            foreach (var pk in spec.PrimaryKeyHeaders)
            {
                int i = IndexOfHeader(headers, pk);
                if (i < 0) continue;
                key = NormalizeKey(pk, row[i]);
                break;
            }

            if (key.Length == 0 && spec.PrimaryKeyHeaders.All(pk => IndexOfHeader(headers, pk) < 0) && spec.FallbackCompositeHeaders.Length > 0)
            {
                var parts = new List<string>();
                bool hasDateCol = false;
                foreach (var ch in spec.FallbackCompositeHeaders)
                {
                    int i = IndexOfHeader(headers, ch);
                    if (i < 0) continue;
                    if (ch.Equals("Date", StringComparison.OrdinalIgnoreCase)) hasDateCol = true;
                    parts.Add(NormalizeKey(ch, row[i]));
                }
                if (!hasDateCol && sheetDate.Length > 0 &&
                    spec.FallbackCompositeHeaders.Contains("Date", StringComparer.OrdinalIgnoreCase))
                    parts.Insert(0, sheetDate);

                if (parts.Any(p => p.Length > 0)) key = string.Join("|", parts);
            }

            if (key.Length == 0) return (string.Empty, string.Empty);

            var labelParts = new List<string>();
            foreach (var lh in spec.LabelHeaders)
            {
                int i = IndexOfHeader(headers, lh);
                if (i < 0) continue;
                string v = NormalizeKey(lh, row[i]);
                if (v.Length > 0 && !labelParts.Contains(v)) labelParts.Add(v);
            }
            string label = labelParts.Count > 0 ? string.Join(" · ", labelParts) : key;
            return (key, spec.LabelPrefix + label);
        }

        // Unknown table: first non-empty cell in the row.
        for (int i = 0; i < headers.Length && i < row.Length; i++)
        {
            string v = NormalizeKey(headers[i], row[i]);
            if (v.Length > 0) return (v, v);
        }
        return (string.Empty, string.Empty);
    }

    private static string[] ReadHeaders(object[,] grid, int count)
    {
        var h = new string[count];
        for (int c = 0; c < count; c++)
        {
            int col = grid.GetLowerBound(1) + c;
            h[c] = col <= grid.GetUpperBound(1) ? CellText(grid[grid.GetLowerBound(0), col]) : string.Empty;
        }
        return h;
    }

    private static object?[] ReadRow(object[,] grid, int rowIndex, int count)
    {
        var r = new object?[count];
        int row = grid.GetLowerBound(0) + rowIndex;
        for (int c = 0; c < count; c++)
        {
            int col = grid.GetLowerBound(1) + c;
            r[c] = col <= grid.GetUpperBound(1) ? grid[row, col] : null;
        }
        return r;
    }

    private static string ReadSheetDate(dynamic sheet)
    {
        try { return NormalizeDate(sheet.Range["A2"].Value2 as object); } catch { return string.Empty; }
    }

    private static string SheetNameOf(dynamic? sheet)
    {
        try { return Convert.ToString(sheet!.Name) ?? string.Empty; } catch { return string.Empty; }
    }

    private static bool IsBoardSheet(string name) => BoardSheets.Any(n => n.Equals(name, StringComparison.OrdinalIgnoreCase));

    private static CommentAnchor SheetAnchor(string sheetName, string cellAddress = "") => new()
    {
        ScopeType = CommentScopes.Sheet,
        SheetName = sheetName,
        CellAddress = cellAddress
    };

    // =========================================================================
    // 3. RESOLVE
    // =========================================================================
    public static CommentAnchor Resolve(dynamic? sheet, dynamic? targetRange)
    {
        if (sheet == null) return new CommentAnchor();
        string sheetName = SheetNameOf(sheet);
        if (targetRange == null) return SheetAnchor(sheetName);

        dynamic? cell = null;
        try { cell = targetRange!.Cells[1, 1]; } catch { }
        if (cell == null) return SheetAnchor(sheetName);

        string cellAddress = string.Empty;
        try { cellAddress = (Convert.ToString(cell.Address) ?? string.Empty).Replace("$", string.Empty); } catch { }

        int row = 0, col = 0;
        try { row = Convert.ToInt32(cell.Row); col = Convert.ToInt32(cell.Column); } catch { }

        // Case A: inside a ListObject
        dynamic? table = null;
        try { table = cell.ListObject; } catch { }
        if (table != null)
        {
            var anchor = ResolveTableCell(sheet, table, sheetName, cellAddress, row, col);
            return anchor ?? SheetAnchor(sheetName, cellAddress);
        }

        // Case B: Daily Schedule board
        if (IsBoardSheet(sheetName))
        {
            var anchor = ResolveBoardCell(sheet, sheetName, cellAddress, row, col);
            if (anchor != null) return anchor;
        }

        // Case C
        return SheetAnchor(sheetName, cellAddress);
    }

    private static CommentAnchor? ResolveTableCell(dynamic sheet, dynamic table, string sheetName, string cellAddress, int row, int col)
    {
        try
        {
            string tableName = string.Empty;
            try { tableName = Convert.ToString(table.Name) ?? string.Empty; } catch { }

            dynamic? body = null;
            try { body = table.DataBodyRange; } catch { }
            if (body == null) return null;

            int bodyFirstRow = Convert.ToInt32(body.Row);
            int bodyRows = Convert.ToInt32(body.Rows.Count);
            if (row < bodyFirstRow || row >= bodyFirstRow + bodyRows) return null; // header / totals

            dynamic headerRange = table.HeaderRowRange;
            int firstCol = Convert.ToInt32(headerRange.Column);
            int colCount = Convert.ToInt32(headerRange.Columns.Count);
            int offset = col - firstCol;
            if (offset < 0 || offset >= colCount) return null;

            object[,] headerGrid = TableMapper.GetRange2DValues(headerRange, 1, colCount);
            dynamic rowRange = sheet.Range[sheet.Cells[row, firstCol], sheet.Cells[row, firstCol + colCount - 1]];
            object[,] rowGrid = TableMapper.GetRange2DValues(rowRange, 1, colCount);

            string[] headers = ReadHeaders(headerGrid, colCount);
            object?[] values = ReadRow(rowGrid, 0, colCount);

            string boardDate = ReadSheetDate(sheet);
            (string key, string label) = ComputeKey(tableName, headers, values, boardDate);
            if (key.Length == 0) return null;

            return new CommentAnchor
            {
                ScopeType = CommentScopes.Record,
                SheetName = sheetName,
                TableName = tableName,
                RecordKey = key,
                RecordLabel = label,
                ColumnHeader = headers[offset],
                CellAddress = cellAddress
            };
        }
        catch { return null; }
    }

    private static string ProjectCodeFromHeader(object? raw)
    {
        string s = CellText(raw);
        if (s.Length == 0) return string.Empty;
        int start = 0;
        while (start < s.Length && !char.IsLetterOrDigit(s[start])) start++;
        // skip surrogate pairs / emoji / flag characters left over
        s = s.Substring(start).Trim();
        if (s.Length == 0) return string.Empty;
        string token = s.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? string.Empty;
        token = token.ToUpperInvariant();
        return token.Equals("PROJECT", StringComparison.Ordinal) && s.StartsWith("Project Code", StringComparison.OrdinalIgnoreCase)
            ? string.Empty
            : token;
    }

    private static CommentAnchor? ResolveBoardCell(dynamic sheet, string sheetName, string cellAddress, int row, int col)
    {
        string dateStr = ReadSheetDate(sheet);

        if (col >= 2 && ((row >= 4 && row <= 18) || (row >= 20 && row <= 34)))
        {
            int slotStartCol = 2 + ((col - 2) / 4) * 4;
            int bandRow = row <= 18 ? 4 : 20;
            string band = row <= 18 ? "Day" : "Night";

            string projectCode = string.Empty;
            try { projectCode = ProjectCodeFromHeader(sheet.Cells[bandRow, slotStartCol].Value2 as object); } catch { }

            if (projectCode.Length > 0 && dateStr.Length > 0)
                return new CommentAnchor
                {
                    ScopeType = CommentScopes.Record,
                    SheetName = sheetName,
                    TableName = BoardTable,
                    RecordKey = $"{dateStr}|{band}|{projectCode}",
                    RecordLabel = $"{dateStr} ({band}) — {projectCode}",
                    ColumnHeader = band,
                    CellAddress = cellAddress
                };

            if (dateStr.Length > 0)
                return new CommentAnchor
                {
                    ScopeType = CommentScopes.Record,
                    SheetName = sheetName,
                    TableName = BoardTable,
                    RecordKey = dateStr,
                    RecordLabel = $"Project Schedule —{dateStr}",
                    CellAddress = cellAddress
                };
        }
        return null;
    }

    public static CommentAnchor ResolveActiveSelection(dynamic xlApp)
    {
        dynamic? sheet = null;
        try { sheet = xlApp.ActiveSheet; } catch { }
        if (sheet == null) return new CommentAnchor();

        dynamic? selection = null;
        try
        {
            selection = xlApp.Selection;
            // Shapes / charts: Cells throws or Selection is not a Range.
            dynamic probe = selection.Cells[1, 1];
            if (probe == null) selection = null;
        }
        catch { selection = null; }

        return Resolve(sheet, selection);
    }

    // =========================================================================
    // 4. JUMP-TO-CELL
    // =========================================================================
    public static bool TryNavigateToComment(dynamic xlApp, ManagerComment comment, out string statusMessage)
    {
        statusMessage = string.Empty;
        if (comment == null) { statusMessage = "No comment."; return false; }
        if (comment.ScopeType == CommentScopes.Manager || string.IsNullOrWhiteSpace(comment.SheetName))
        {
            statusMessage = "This comment is not attached to a sheet.";
            return false;
        }

        dynamic? ws = null;
        try
        {
            foreach (dynamic candidate in xlApp.ActiveWorkbook.Worksheets)
            {
                if (string.Equals(SheetNameOf(candidate), comment.SheetName, StringComparison.OrdinalIgnoreCase))
                {
                    ws = candidate;
                    break;
                }
            }
        }
        catch { }

        if (ws == null)
        {
            statusMessage = $"Sheet '{comment.SheetName}' was not found in this workbook.";
            return false;
        }

        try { ws.Activate(); }
        catch { statusMessage = $"Could not activate sheet '{comment.SheetName}'."; return false; }

        if (comment.ScopeType == CommentScopes.Sheet)
        {
            SelectAddress(xlApp, ws, string.IsNullOrWhiteSpace(comment.CellAddress) ? "A1" : comment.CellAddress);
            return true;
        }

        if (string.Equals(comment.TableName, BoardTable, StringComparison.OrdinalIgnoreCase))
            return NavigateBoard(xlApp, ws, comment, out statusMessage);

        dynamic? table = null;
        try { table = ws.ListObjects[comment.TableName]; } catch { }
        if (table == null)
        {
            if (!string.IsNullOrWhiteSpace(comment.CellAddress))
            {
                SelectAddress(xlApp, ws, comment.CellAddress);
                statusMessage = $"Table '{comment.TableName}' was not found; jumped to the last known cell.";
                return true;
            }
            statusMessage = $"Table '{comment.TableName}' was not found on '{comment.SheetName}'.";
            return false;
        }

        return NavigateTable(xlApp, ws, table, comment, out statusMessage);
    }

    private static bool NavigateTable(dynamic xlApp, dynamic ws, dynamic table, ManagerComment comment, out string statusMessage)
    {
        statusMessage = string.Empty;
        try
        {
            dynamic? body = null;
            try { body = table.DataBodyRange; } catch { }
            if (body == null)
            {
                statusMessage = "The table has no rows.";
                return false;
            }

            dynamic headerRange = table.HeaderRowRange;
            int colCount = Convert.ToInt32(headerRange.Columns.Count);
            int rowCount = Convert.ToInt32(body.Rows.Count);
            int firstCol = Convert.ToInt32(headerRange.Column);
            int firstRow = Convert.ToInt32(body.Row);

            object[,] headerGrid = TableMapper.GetRange2DValues(headerRange, 1, colCount);
            object[,] bodyGrid = TableMapper.GetRange2DValues(body, rowCount, colCount);
            string[] headers = ReadHeaders(headerGrid, colCount);
            string sheetDate = ReadSheetDate(ws);
            string tableName = comment.TableName;

            int targetRow = -1;
            for (int r = 0; r < rowCount; r++)
            {
                var (key, _) = ComputeKey(tableName, headers, ReadRow(bodyGrid, r, colCount), sheetDate);
                if (key.Length > 0 && string.Equals(key, comment.RecordKey, StringComparison.OrdinalIgnoreCase))
                {
                    targetRow = r;
                    break;
                }
            }

            if (targetRow < 0)
            {
                statusMessage = $"Record '{(string.IsNullOrWhiteSpace(comment.RecordLabel) ? comment.RecordKey : comment.RecordLabel)}' was not found in {comment.TableName} (it may be filtered out, deleted, or a different date is loaded).";
                return false;
            }

            int targetColIdx = string.IsNullOrWhiteSpace(comment.ColumnHeader) ? -1 : IndexOfHeader(headers, comment.ColumnHeader);
            if (targetColIdx < 0)
            {
                targetColIdx = 0;
                if (Registry.TryGetValue(tableName, out var spec))
                {
                    foreach (var pk in spec.PrimaryKeyHeaders.Concat(spec.FallbackCompositeHeaders))
                    {
                        int i = IndexOfHeader(headers, pk);
                        if (i >= 0) { targetColIdx = i; break; }
                    }
                }
            }

            dynamic targetCell = ws.Cells[firstRow + targetRow, firstCol + targetColIdx];
            SelectCell(xlApp, targetCell);
            return true;
        }
        catch (Exception ex)
        {
            statusMessage = "Could not jump to the cell: " + ex.Message;
            return false;
        }
    }

    private static bool NavigateBoard(dynamic xlApp, dynamic ws, ManagerComment comment, out string statusMessage)
    {
        statusMessage = string.Empty;
        string[] parts = (comment.RecordKey ?? string.Empty).Split('|');
        string commentDate = parts.Length > 0 ? parts[0].Trim() : string.Empty;
        string loaded = ReadSheetDate(ws);

        if (commentDate.Length > 0 && !string.Equals(loaded, commentDate, StringComparison.OrdinalIgnoreCase))
        {
            statusMessage = $"Project Schedule is currently showing {(loaded.Length > 0 ? loaded : "another date")}, comment is for {commentDate}.";
            return true;
        }

        if (parts.Length >= 3)
        {
            string band = parts[1].Trim();
            string code = parts[2].Trim().ToUpperInvariant();
            int bandRow = band.Equals("Night", StringComparison.OrdinalIgnoreCase) ? 20 : 4;
            const int maxCols = 120;
            try
            {
                dynamic headerRow = ws.Range[ws.Cells[bandRow, 2], ws.Cells[bandRow, 1 + maxCols]];
                object[,] grid = TableMapper.GetRange2DValues(headerRow, 1, maxCols);
                int lb0 = grid.GetLowerBound(0), lb1 = grid.GetLowerBound(1), ub1 = grid.GetUpperBound(1);
                for (int c = lb1; c <= ub1; c += 4)
                {
                    if (ProjectCodeFromHeader(grid[lb0, c]) != code) continue;
                    int slotCol = 2 + (c - lb1);
                    if (!string.IsNullOrWhiteSpace(comment.CellAddress))
                        SelectAddress(xlApp, ws, comment.CellAddress);
                    else
                        SelectCell(xlApp, ws.Cells[bandRow, slotCol]);
                    return true;
                }
            }
            catch { }
            statusMessage = $"Project {code} is not on the {band} board for {commentDate}.";
        }

        if (!string.IsNullOrWhiteSpace(comment.CellAddress))
            SelectAddress(xlApp, ws, comment.CellAddress);
        return true;
    }

    private static void SelectAddress(dynamic xlApp, dynamic ws, string address)
    {
        try { SelectCell(xlApp, ws.Range[address]); }
        catch { }
    }

    private static void SelectCell(dynamic xlApp, dynamic cell)
    {
        try { xlApp.Goto(cell, false); }
        catch
        {
            try { cell.Select(); } catch { }
        }
    }
}
