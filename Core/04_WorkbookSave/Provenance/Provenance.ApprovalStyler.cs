namespace SKSB_App.Core.WorkbookSave.Provenance;

using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.RuntimeUI.RuleEngine;
using SKSB_App.Core.Types;
using SKSB_App.Core.Types.Attributes;
using SKSB_App.Core.WorkbookOpen.Sheet;

// =========================================================================
// FILE-BACKED ROW APPROVAL: 4-STATE FONT COLOURS + END-OF-ROW "Is Approved" COLUMN
// Blue = unconfirmed default | Amber = unapproved from-file / has file awaiting approval
// Purple = draft without file | Black (automatic) = approved / verified
// =========================================================================
public enum CellTextColorState { None, Black, Amber, Purple, Blue, Grey }

public static class ProvenanceApprovalStyler
{
    public static readonly int DefaultBlueOle = RuleEvaluator.AutoDefaultFontOle;
    public static readonly int UnapprovedFileAmberOle = ColorTranslator.ToOle(Color.FromArgb(0xB4, 0x53, 0x09));
    public static readonly int DraftNoFilePurpleOle = ColorTranslator.ToOle(Color.FromArgb(0x6D, 0x28, 0xD9));
    public const int XlColorIndexAutomatic = -4105;

    private const int Skip = int.MinValue;
    private const int MaxAddressChars = 240;
    private const int XlCenter = -4108;
    private const string ApprovalHeader = "Is Approved";
    private const string ReviewStatusHeader = "Review Status";
    public static readonly int RejectedGreyOle = ColorTranslator.ToOle(Color.FromArgb(0x9C, 0xA3, 0xAF));
    private static readonly string[] FallbackFileHeaders = { "Claim Files", "Photo / Proof", "Files", "Source File" };

    private static string User => AuthContext.ResolvedUsername;

    public static bool RequiresRowApproval(string? tableName) => RuleRegistry.RequiresRowApproval(tableName);

    // =========================================================================
    // CONTEXT
    // =========================================================================

    private sealed class Ctx
    {
        public string TableName = string.Empty;
        public int HeaderRow, StartCol, ColCount, PkRel, FileRel, ApprovalRel;
        public bool ApprovalIsReview;   // ApprovalRel points at a "Review Status" string column (never write booleans into it)
        public int TypeRel, LeaveTypeRel, SourceRel, StatusRel, ApprovedByRel;
        public string[] Headers = Array.Empty<string>();           // 1-based
        public PropertyRuleDescriptor?[] Rules = Array.Empty<PropertyRuleDescriptor?>(); // 1-based
    }

    private static bool IsReviewStatusHeader(string? h) =>
        string.Equals(h?.Trim(), ReviewStatusHeader, StringComparison.OrdinalIgnoreCase);

    private static bool IsApprovalHeader(string? h) =>
        IsReviewStatusHeader(h) ||
        string.Equals(h?.Trim(), ApprovalHeader, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(h?.Trim(), "Approved", StringComparison.OrdinalIgnoreCase);

    private static Ctx? BuildCtx(dynamic table)
    {
        if (table == null) return null;
        string name = table.Name?.ToString() ?? string.Empty;
        if (!RequiresRowApproval(name)) return null;
        dynamic hdr = table.HeaderRowRange;
        int n = (int)hdr.Columns.Count;
        var headers = new string[n + 1];
        object? raw = hdr.Value2;
        if (raw is object[,] m)
        {
            int lb = m.GetLowerBound(1);
            for (int i = 1; i <= n; i++) headers[i] = m[m.GetLowerBound(0), lb + i - 1]?.ToString()?.Trim() ?? string.Empty;
        }
        else if (n >= 1) headers[1] = raw?.ToString()?.Trim() ?? string.Empty;
        return BuildCtxCore(name, headers, n, (int)hdr.Row, (int)hdr.Column);
    }

    private static Ctx BuildCtxCore(string name, string[] headers, int n, int headerRow, int startCol)
    {
        var policy = RuleRegistry.GetTablePolicy(name);
        var rules = new PropertyRuleDescriptor?[n + 1];
        string? fileHeader = policy?.RequiredFileHeader;
        int approvalRel = 0, reviewRel = 0;
        for (int i = 1; i <= n; i++)
        {
            rules[i] = RuleRegistry.GetRule(name, headers[i]);
            if (IsReviewStatusHeader(headers[i])) reviewRel = i;
            else if (IsApprovalHeader(headers[i])) approvalRel = i;
            if (fileHeader == null && rules[i]?.Origin is { Kind: DataOriginKind.FromFile, SourceFileHeader: { Length: > 0 } sf }) fileHeader = sf;
        }
        bool approvalIsReview = reviewRel > 0;
        if (approvalIsReview) approvalRel = reviewRel; // "Review Status" wins over legacy "Is Approved"/"Approved"
        int fileRel = string.IsNullOrWhiteSpace(fileHeader) ? 0 : RuleEvaluator.FindColumnByHeader(headers, fileHeader!);
        if (fileRel < 1)
            foreach (var fh in FallbackFileHeaders)
            {
                fileRel = RuleEvaluator.FindColumnByHeader(headers, fh);
                if (fileRel >= 1) break;
            }
        int pkRel = string.IsNullOrWhiteSpace(policy?.PrimaryKeyHeader) ? 0 : RuleEvaluator.FindColumnByHeader(headers, policy!.PrimaryKeyHeader!);
        return new Ctx
        {
            TableName = name, HeaderRow = headerRow, StartCol = startCol, ColCount = n,
            Headers = headers, Rules = rules, PkRel = Math.Max(pkRel, 0), FileRel = Math.Max(fileRel, 0), ApprovalRel = approvalRel, ApprovalIsReview = approvalIsReview,
            TypeRel = Math.Max(RuleEvaluator.FindColumnByHeader(headers, "Type"), 0),
            LeaveTypeRel = Math.Max(RuleEvaluator.FindColumnByHeader(headers, "Leave Type"), 0),
            SourceRel = Math.Max(RuleEvaluator.FindColumnByHeader(headers, "Source"), 0),
            StatusRel = Math.Max(RuleEvaluator.FindColumnByHeader(headers, "Status"), 0),
            ApprovedByRel = Math.Max(RuleEvaluator.FindColumnByHeader(headers, "Approved By"), 0)
        };
    }

    private static bool IsLeaveTable(string? t) => string.Equals(t, "StaffLeavesTable", StringComparison.OrdinalIgnoreCase);
    private static bool IsAttendanceTable(string? t) => string.Equals(t, "AttendanceEntriesTable", StringComparison.OrdinalIgnoreCase);

    private static bool IsInternalOrAllProjectsTable(string? t) =>
        string.Equals(t, "InternalProjectsTable", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(t, "AllProjectsTable", StringComparison.OrdinalIgnoreCase);

    private static bool IsAutoApprovedProject(string? tableName, string? projectCode, string? projectTypeText) =>
        IsInternalOrAllProjectsTable(tableName) &&
        (SKSB_App.Core.Types.ProjectStatusRules.IsVehicleInternalProject(projectCode, projectTypeText) ||
         (projectCode?.Trim().StartsWith("DUTY-", StringComparison.OrdinalIgnoreCase) ?? false));

    private static bool IsExemptCore(string? tableName, string? leaveType, string? source, string? projectCode = null, string? projectTypeText = null)
    {
        if (IsLeaveTable(tableName)) return SKSB_App.Core.Types.StaffLeave.IsFileExemptLeaveType(leaveType?.Trim());
        if (IsAttendanceTable(tableName))
        {
            string s = (source ?? string.Empty).Trim();
            return !(s.Equals("Telegram", StringComparison.OrdinalIgnoreCase) || s.Equals("WhatsApp", StringComparison.OrdinalIgnoreCase));
        }
        if (IsInternalOrAllProjectsTable(tableName)) return IsAutoApprovedProject(tableName, projectCode, projectTypeText);
        return false;
    }

    private static bool IsAutoApprovedCore(string? tableName, string? source, string? projectCode, string? projectTypeText)
    {
        if (IsInternalOrAllProjectsTable(tableName)) return IsAutoApprovedProject(tableName, projectCode, projectTypeText);
        if (IsAttendanceTable(tableName))
        {
            string s = (source ?? string.Empty).Trim();
            return s.Equals("Thumbprint", StringComparison.OrdinalIgnoreCase) ||
                   s.Equals("SKSB_App", StringComparison.OrdinalIgnoreCase) ||
                   s.Equals("Admin", StringComparison.OrdinalIgnoreCase);
        }
        return false;
    }

    /// <summary>True when the row (1-based <paramref name="v"/> index r) does not require a source file.</summary>
    private static bool IsRowFileExempt(Ctx ctx, object?[,] v, int r) =>
        IsExemptCore(ctx.TableName,
            ctx.LeaveTypeRel >= 1 ? v[r, ctx.LeaveTypeRel]?.ToString() : null,
            ctx.SourceRel >= 1 ? v[r, ctx.SourceRel]?.ToString() : null,
            ctx.PkRel >= 1 ? v[r, ctx.PkRel]?.ToString() : null,
            ctx.TypeRel >= 1 ? v[r, ctx.TypeRel]?.ToString() : null);

    private static bool IsRowAutoApproved(Ctx ctx, object?[,] v, int r) =>
        IsAutoApprovedCore(ctx.TableName,
            ctx.SourceRel >= 1 ? v[r, ctx.SourceRel]?.ToString() : null,
            ctx.PkRel >= 1 ? v[r, ctx.PkRel]?.ToString() : null,
            ctx.TypeRel >= 1 ? v[r, ctx.TypeRel]?.ToString() : null);

    private static object?[,] To2D(object? raw, int rows, int cols)
    {
        var res = new object?[rows + 1, cols + 1];
        if (raw is object[,] m)
        {
            int lr = m.GetLowerBound(0), lc = m.GetLowerBound(1);
            for (int r = 1; r <= rows; r++)
                for (int c = 1; c <= cols; c++) res[r, c] = m[lr + r - 1, lc + c - 1];
        }
        else if (rows >= 1 && cols >= 1) res[1, 1] = raw;
        return res;
    }

    private static string RowKey(Ctx ctx, object?[,] v, int r, int excelRow) =>
        (ctx.PkRel >= 1 ? ProvenanceTracker.NormalizeRowKey(v[r, ctx.PkRel]) : null)
        ?? ProvenanceTracker.NewKeyPrefix + excelRow.ToString(CultureInfo.InvariantCulture);

    /// <summary>True when the file cell text denotes an attached (or queued) file rather than an empty/attach placeholder.</summary>
    public static bool IsFileAttachedText(string? text)
    {
        string t = (text ?? string.Empty).Trim();
        if (t.Length == 0 || t is "—" or "-") return false;
        if (t.StartsWith("↑", StringComparison.Ordinal) || t.Contains("Attach", StringComparison.OrdinalIgnoreCase)) return false;
        return !FileButtonCellStyler.IsDraftLabel(t);
    }

    /// <summary>Cell Guide helper: does the row (1-based headers/values) have its required file attached?</summary>
    public static bool RowHasFile(string tableName, string[] headers1, object?[] values1)
    {
        try
        {
            if (IsLeaveTable(tableName) || IsAttendanceTable(tableName) || IsInternalOrAllProjectsTable(tableName))
            {
                int ltRel = RuleEvaluator.FindColumnByHeader(headers1, "Leave Type");
                int srcRel = RuleEvaluator.FindColumnByHeader(headers1, "Source");
                int pcRel = RuleEvaluator.FindColumnByHeader(headers1, "Project Code");
                int tyRel = RuleEvaluator.FindColumnByHeader(headers1, "Type");
                string? lt = ltRel >= 1 && ltRel < values1.Length ? values1[ltRel]?.ToString() : null;
                string? src = srcRel >= 1 && srcRel < values1.Length ? values1[srcRel]?.ToString() : null;
                string? pc = pcRel >= 1 && pcRel < values1.Length ? values1[pcRel]?.ToString() : null;
                string? ty = tyRel >= 1 && tyRel < values1.Length ? values1[tyRel]?.ToString() : null;
                if (IsExemptCore(tableName, lt, src, pc, ty)) return true;
            }
            var policy = RuleRegistry.GetTablePolicy(tableName);
            int fileRel = string.IsNullOrWhiteSpace(policy?.RequiredFileHeader) ? 0 : RuleEvaluator.FindColumnByHeader(headers1, policy!.RequiredFileHeader!);
            if (fileRel < 1)
                foreach (var fh in FallbackFileHeaders) { fileRel = RuleEvaluator.FindColumnByHeader(headers1, fh); if (fileRel >= 1) break; }
            if (fileRel < 1 || fileRel >= values1.Length) return true; // no file column => nothing required
            return IsFileAttachedText(values1[fileRel]?.ToString());
        }
        catch { return true; }
    }

    private static bool IsTrue(object? v) => v switch
    {
        bool b => b,
        string s => s.Trim().Equals("TRUE", StringComparison.OrdinalIgnoreCase) || s.Trim() == "1" || s.Trim().Equals("Yes", StringComparison.OrdinalIgnoreCase),
        double d => d != 0,
        _ => false
    };

    // =========================================================================
    // "Is Approved" COLUMN
    // =========================================================================

    public static void EnsureAndPopulateApprovalColumn(dynamic worksheet, dynamic table)
    {
        try
        {
            if (table == null) return;
            string name = table.Name?.ToString() ?? string.Empty;
            if (!RequiresRowApproval(name) || RuleRegistry.UsesWorkflowStatusApproval(name)) return;

            var ctx = BuildCtx(table);
            if (ctx == null) return;

            if (ctx.ApprovalRel < 1)
            {
                int rightCol = ctx.StartCol + ctx.ColCount;
                if (rightCol > 16384) return;
                bool blank = string.IsNullOrWhiteSpace((worksheet.Cells[ctx.HeaderRow, rightCol].Value2)?.ToString());
                if (blank)
                {
                    try { blank = (int)table.ListRows.Count == 0 || string.IsNullOrWhiteSpace((worksheet.Cells[ctx.HeaderRow + 1, rightCol].Value2)?.ToString()); } catch { }
                }
                if (!blank) return;
                using (ProvenanceTracker.SuppressScope(true))
                {
                    SheetOperations.RunFrozen(() =>
                    {
                        dynamic added = table.ListColumns.Add();
                        added.Name = ApprovalHeader;
                        try { added.DataBodyRange.HorizontalAlignment = XlCenter; } catch { }
                    });
                }
                ctx = BuildCtx(table);
                if (ctx == null || ctx.ApprovalRel < 1) return;
            }

            var rule = ctx.Rules[ctx.ApprovalRel];
            dynamic? body = table.DataBodyRange;
            if (body == null) return;
            int rows = (int)body.Rows.Count;
            try { table.ListColumns[ctx.ApprovalRel].DataBodyRange.HorizontalAlignment = XlCenter; } catch { }
            if (ctx.ApprovalIsReview) { PopulateBlankReviewStatus(table, ctx, body, rows); return; }
            if (!RuleRegistry.IsSyntheticApprovalRule(rule)) return; // domain-backed column is populated by the mapper

            var vals = To2D(body.Value2, rows, ctx.ColCount);
            int firstRow = (int)body.Row;
            var outArr = new object?[rows, 1];
            for (int r = 1; r <= rows; r++)
            {
                string rk = RowKey(ctx, vals, r, firstRow + r - 1);
                bool approved = IsRowAutoApproved(ctx, vals, r) || (ProvenanceTracker.TryGetRow(name, rk, out var rp) && !string.IsNullOrWhiteSpace(rp.ApprovedBy));
                outArr[r - 1, 0] = approved;
            }
            using (ProvenanceTracker.SuppressScope(true))
            using (SheetOperations.FreezeEventsOnly())
            {
                table.ListColumns[ctx.ApprovalRel].DataBodyRange.Value2 = outArr;
            }
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceApprovalStyler] EnsureAndPopulateApprovalColumn: {ex.Message}"); }
    }

    /// <summary>Fills only blank "Review Status" cells (Approved when auto/provenance-approved, else Pending_Review); user-set values stay intact.</summary>
    private static void PopulateBlankReviewStatus(dynamic table, Ctx ctx, dynamic body, int rows)
    {
        var vals = To2D(body.Value2, rows, ctx.ColCount);
        int firstRow = (int)body.Row;
        var outArr = new object?[rows, 1];
        bool any = false;
        for (int r = 1; r <= rows; r++)
        {
            string cur = vals[r, ctx.ApprovalRel]?.ToString()?.Trim() ?? string.Empty;
            if (cur.Length > 0) { outArr[r - 1, 0] = vals[r, ctx.ApprovalRel]; continue; }
            string rk = RowKey(ctx, vals, r, firstRow + r - 1);
            bool approved = IsRowAutoApproved(ctx, vals, r) || (ProvenanceTracker.TryGetRow(ctx.TableName, rk, out var rp) && !string.IsNullOrWhiteSpace(rp.ApprovedBy));
            outArr[r - 1, 0] = (approved ? ReviewStatus.Approved : ReviewStatus.Pending_Review).ToString();
            any = true;
        }
        if (!any) return;
        using (ProvenanceTracker.SuppressScope(true))
        using (SheetOperations.FreezeEventsOnly())
        {
            table.ListColumns[ctx.ApprovalRel].DataBodyRange.Value2 = outArr;
        }
    }

    /// <summary>Parses a "Review Status" cell; blank/unknown text is treated as Pending_Review.</summary>
    private static ReviewStatus ParseReviewStatus(object? v)
    {
        string t = v?.ToString()?.Trim() ?? string.Empty;
        var requested = Enum.TryParse<ReviewStatus>(t.Replace(' ', '_'), true, out var parsed) ? parsed : ReviewStatus.Pending_Review;
        return ReviewPolicy.Normalize(requested, ReviewMode.ApprovableRejectable, false);
    }

    // =========================================================================
    // 4-STATE FONT COLOURS
    // =========================================================================

    public static void ApplyTableColors(dynamic worksheet, dynamic table)
    {
        try
        {
            var ctx = BuildCtx(table);
            if (ctx == null) return;
            dynamic? body = table.DataBodyRange;
            if (body == null) return;
            Apply(worksheet, ctx, (int)body.Row, (int)body.Rows.Count, body.Value2);
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceApprovalStyler] ApplyTableColors: {ex.Message}"); }
    }

    public static void ApplyRowColors(dynamic worksheet, dynamic table, int excelRow)
    {
        try
        {
            var ctx = BuildCtx(table);
            if (ctx == null || excelRow <= ctx.HeaderRow) return;
            object? raw = worksheet.Range[worksheet.Cells[excelRow, ctx.StartCol], worksheet.Cells[excelRow, ctx.StartCol + ctx.ColCount - 1]].Value2;
            Apply(worksheet, ctx, excelRow, 1, raw);
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceApprovalStyler] ApplyRowColors: {ex.Message}"); }
    }

    /// <summary>Re-styles one row after a file attach/upload (cell inside a table row on <paramref name="ws"/>).</summary>
    public static void RefreshRowForSheet(object? ws, string tableName, int excelRow)
    {
        try
        {
            if (ws == null || !RequiresRowApproval(tableName)) return;
            dynamic sheet = ws;
            dynamic table = sheet.ListObjects[tableName];
            ApplyRowColors(sheet, table, excelRow);
        }
        catch { }
    }

    /// <summary>Cell-based variant for <see cref="FileButtonCellStyler"/> (no-op outside file-approval tables).</summary>
    public static void RefreshRowForCell(dynamic cell)
    {
        try
        {
            dynamic? table = null;
            try { table = cell.ListObject; } catch { }
            if (table == null) return;
            string name = table.Name?.ToString() ?? string.Empty;
            if (!RequiresRowApproval(name)) return;
            ApplyRowColors(cell.Worksheet, table, (int)cell.Row);
        }
        catch { }
    }

    private static void Apply(dynamic ws, Ctx ctx, int firstExcelRow, int rows, object? rawBody)
    {
        if (rows < 1) return;
        var v = To2D(rawBody, rows, ctx.ColCount);
        var colors = new int[rows + 1, ctx.ColCount + 1];
        bool fileRequired = ctx.FileRel >= 1;
        bool workflowApproval = RuleRegistry.UsesWorkflowStatusApproval(ctx.TableName);

        for (int r = 1; r <= rows; r++)
        {
            int excelRow = firstExcelRow + r - 1;
            string rk = RowKey(ctx, v, r, excelRow);
            RowProvenanceRecord? rowProv = null;
            ProvenanceTracker.TryGetRow(ctx.TableName, rk, out rowProv);

            RowState(ctx, v, r, rowProv, workflowApproval, out bool rowNeedsFile, out bool rowHasFile, out bool rowRejected, out bool rowApproved);

            for (int c = 1; c <= ctx.ColCount; c++)
            {
                var rule = ctx.Rules[c];
                bool skipCol = c == ctx.ApprovalRel || c == ctx.FileRel;
                FieldProvenanceEntry? entry = null;
                rowProv?.Fields.TryGetValue(ctx.Headers[c], out entry);
                var d = DecideCell(rule, skipCol, ctx.Headers[c], v[r, c]?.ToString() ?? string.Empty, rowRejected, rowApproved, rowNeedsFile, rowHasFile,
                    fileRequired && IsRowFileExempt(ctx, v, r), IsRowAutoApproved(ctx, v, r), entry);
                colors[r, c] = d.Color;
            }
        }
        WriteColors(ws, ctx, firstExcelRow, rows, colors);
    }

    /// <summary>Shared per-row approval state used by <see cref="Apply"/> and <see cref="DescribeCellColor"/>.</summary>
    private static void RowState(Ctx ctx, object?[,] v, int r, RowProvenanceRecord? rowProv, bool workflowApproval,
        out bool rowNeedsFile, out bool rowHasFile, out bool rowRejected, out bool rowApproved)
    {
        rowNeedsFile = ctx.FileRel >= 1 && !IsRowFileExempt(ctx, v, r);
        rowHasFile = !rowNeedsFile || IsFileAttachedText(v[r, ctx.FileRel]?.ToString());
        bool sheetApproved;
        rowRejected = false;
        if (workflowApproval)
            sheetApproved =
                (ctx.StatusRel >= 1 && string.Equals(v[r, ctx.StatusRel]?.ToString()?.Trim(), "Approved", StringComparison.OrdinalIgnoreCase)) ||
                (ctx.ApprovedByRel >= 1 && !string.IsNullOrWhiteSpace(v[r, ctx.ApprovedByRel]?.ToString()));
        else if (ctx.ApprovalIsReview)
        {
            var review = ParseReviewStatus(v[r, ctx.ApprovalRel]);
            sheetApproved = review == ReviewStatus.Approved;
            rowRejected = review == ReviewStatus.Rejected;
        }
        else
            sheetApproved = ctx.ApprovalRel >= 1 && IsTrue(v[r, ctx.ApprovalRel]);
        rowApproved = IsRowAutoApproved(ctx, v, r) || !string.IsNullOrWhiteSpace(rowProv?.ApprovedBy) || (sheetApproved && rowHasFile);
    }

    /// <summary>Shared per-cell colour decision. Color == Skip means "leave the cell font untouched" (State None).</summary>
    private static (int Color, CellTextColorState State, string ReasonKey) DecideCell(PropertyRuleDescriptor? rule, bool skipCol, string header, string text,
        bool rowRejected, bool rowApproved, bool rowNeedsFile, bool rowHasFile, bool rowExempt, bool rowAutoApproved, FieldProvenanceEntry? entry)
    {
        const string none = "";
        if (rule == null || skipCol || IsApprovalHeader(header)) return (Skip, CellTextColorState.None, none);
        if (rule.IsLocked || rule.Origin.Kind is DataOriginKind.FileSlot or DataOriginKind.Derived or DataOriginKind.SystemId or DataOriginKind.Unspecified) return (Skip, CellTextColorState.None, none);
        if (RuleRegistry.IsSyntheticApprovalRule(rule)) return (Skip, CellTextColorState.None, none);
        if (string.IsNullOrWhiteSpace(text)) return (XlColorIndexAutomatic, CellTextColorState.None, none);
        if (rowRejected) return (RejectedGreyOle, CellTextColorState.Grey, "guide.source.color.grey.rejected"); // rejected rows stay visible but muted

        bool entryApproved = !string.IsNullOrWhiteSpace(entry?.ApprovedBy);
        (int, CellTextColorState, string) Black() =>
            (XlColorIndexAutomatic, CellTextColorState.Black,
                entryApproved ? "guide.source.color.black.fieldApproved"
                : rowAutoApproved ? "guide.source.color.black.autoApproved"
                : rowExempt ? "guide.source.color.black.exempt"
                : "guide.source.color.black.approved");

        switch (entry?.Origin)
        {
            case FieldProvenanceEntry.Default:
                return !entryApproved && !rowApproved ? (DefaultBlueOle, CellTextColorState.Blue, "guide.source.color.blue.default") : Black();
            case FieldProvenanceEntry.File:
                return entryApproved || (rowApproved && rowHasFile) ? Black() : (UnapprovedFileAmberOle, CellTextColorState.Amber, "guide.source.color.amber.file");
            case FieldProvenanceEntry.Manual:
                if (rowNeedsFile && !rowHasFile) return (DraftNoFilePurpleOle, CellTextColorState.Purple, "guide.source.color.purple.manualNoFile");
                if (rowNeedsFile && !rowApproved && !entryApproved) return (UnapprovedFileAmberOle, CellTextColorState.Amber, "guide.source.color.amber.manualWithFile");
                return Black();
            case null:
                // Legacy/pre-provenance row: keep evaluator-applied Blue on default columns, otherwise Black unless proof is missing.
                if (rowNeedsFile && !rowHasFile) return (DraftNoFilePurpleOle, CellTextColorState.Purple, "guide.source.color.purple.legacyNoFile");
                if (rule.Origin.Kind == DataOriginKind.Default) return (Skip, CellTextColorState.None, none);
                return Black();
            default:
                return Black();
        }
    }

    /// <summary>Cell Guide helper: explains why a cell's text has its colour, using the exact rules of <see cref="Apply"/>. headers/values are 1-based.</summary>
    public static (CellTextColorState State, string ReasonKey) DescribeCellColor(string tableName, PropertyRuleDescriptor? rule, string[] headers, object?[] values,
        string headerName, string? cellText, RowProvenanceRecord? rowProv, FieldProvenanceEntry? entry)
    {
        try
        {
            if (!RequiresRowApproval(tableName)) return (CellTextColorState.None, string.Empty);
            int n = headers.Length - 1;
            if (n < 1) return (CellTextColorState.None, string.Empty);
            var ctx = BuildCtxCore(tableName, headers, n, 0, 0);
            int c = RuleEvaluator.FindColumnByHeader(headers, headerName);
            if (c < 1 || c > n) return (CellTextColorState.None, string.Empty);
            var v = new object?[2, n + 1];
            for (int i = 1; i <= n && i < values.Length; i++) v[1, i] = values[i];
            RowState(ctx, v, 1, rowProv, RuleRegistry.UsesWorkflowStatusApproval(tableName), out bool needsFile, out bool hasFile, out bool rejected, out bool approved);
            var d = DecideCell(rule ?? ctx.Rules[c], c == ctx.ApprovalRel || c == ctx.FileRel, headers[c], cellText ?? v[1, c]?.ToString() ?? string.Empty,
                rejected, approved, needsFile, hasFile, ctx.FileRel >= 1 && IsRowFileExempt(ctx, v, 1), IsRowAutoApproved(ctx, v, 1), entry);
            return (d.State, d.ReasonKey);
        }
        catch { return (CellTextColorState.None, string.Empty); }
    }

    private static string ColLetter(int c)
    {
        string s = string.Empty;
        while (c > 0) { c--; s = (char)('A' + c % 26) + s; c /= 26; }
        return s;
    }

    private static void WriteColors(dynamic ws, Ctx ctx, int firstExcelRow, int rows, int[,] colors)
    {
        var groups = new Dictionary<int, List<string>>();
        for (int c = 1; c <= ctx.ColCount; c++)
        {
            string L = ColLetter(ctx.StartCol + c - 1);
            int r = 1;
            while (r <= rows)
            {
                int col = colors[r, c];
                if (col == Skip) { r++; continue; }
                int end = r;
                while (end + 1 <= rows && colors[end + 1, c] == col) end++;
                if (!groups.TryGetValue(col, out var list)) groups[col] = list = new List<string>();
                int a = firstExcelRow + r - 1, b = firstExcelRow + end - 1;
                list.Add(a == b ? $"{L}{a}" : $"{L}{a}:{L}{b}");
                r = end + 1;
            }
        }
        foreach (var (color, addrs) in groups)
        {
            var sb = new System.Text.StringBuilder();
            void Flush()
            {
                if (sb.Length == 0) return;
                try
                {
                    dynamic rng = ws.Range[sb.ToString()];
                    if (color == XlColorIndexAutomatic) rng.Font.ColorIndex = XlColorIndexAutomatic;
                    else rng.Font.Color = color;
                }
                catch (Exception ex) { AppLogger.Warn($"[ProvenanceApprovalStyler] Font write failed: {ex.Message}"); }
                sb.Clear();
            }
            foreach (var a in addrs)
            {
                if (sb.Length > 0 && sb.Length + a.Length + 1 > MaxAddressChars) Flush();
                if (sb.Length > 0) sb.Append(',');
                sb.Append(a);
            }
            Flush();
        }
    }

    // =========================================================================
    // APPROVAL TOGGLE (Change event / dropdown / double-click)
    // =========================================================================

    private static void ShowWarning(string message, string caption)
    {
        try
        {
            SheetOperations.UnfreezeForModal();
            MessageBox.Show(message, caption, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch { }
    }

    private static void WriteApprovalCell(dynamic cell, bool value)
    {
        using (ProvenanceTracker.SuppressScope(true))
        using (SheetOperations.FreezeEventsOnly())
        {
            cell.Value2 = value;
        }
    }

    /// <summary>
    /// Handles an edit/toggle of the "Is Approved"/"Approved" cell: file guard, ApproveRow/UnapproveRow, recolour.
    /// Returns true when the cell belongs to an approval column of a file-approval table.
    /// </summary>
    public static bool OnApprovalCellEdited(dynamic sheet, dynamic table, dynamic cell, bool? forcedValue = null)
    {
        try
        {
            var ctx = BuildCtx(table);
            if (ctx == null || ctx.ApprovalRel < 1 || ctx.ApprovalIsReview) return false; // "Review Status" is a string column: never toggled as a boolean
            int row = (int)cell.Row;
            if (row <= ctx.HeaderRow || (int)cell.Column - ctx.StartCol + 1 != ctx.ApprovalRel) return false;

            bool want = forcedValue ?? IsTrue((object?)cell.Value2);
            object?[,] v = To2D(sheet.Range[sheet.Cells[row, ctx.StartCol], sheet.Cells[row, ctx.StartCol + ctx.ColCount - 1]].Value2, 1, ctx.ColCount);
            string rk = RowKey(ctx, v, 1, row);

            if (want)
            {
                bool hasFile = ctx.FileRel < 1 || IsRowFileExempt(ctx, v, 1) || IsFileAttachedText(v[1, ctx.FileRel]?.ToString());
                if (!hasFile)
                {
                    WriteApprovalCell(cell, false);
                    ShowWarning("Attach the required Source File to this row before marking it Approved.", "Source File Required");
                    ApplyRowColors(sheet, table, row);
                    return true;
                }
                var (rowErrors, _) = SKSB_App.Core.WorkbookSave.Validation.RulesExtractor.ValidateSingleRow((object)sheet, (object)table, row);
                rowErrors = rowErrors.Where(e => !string.Equals(e.ColumnHeader, ApprovalHeader, StringComparison.OrdinalIgnoreCase)).ToList();
                if (rowErrors.Count > 0)
                {
                    WriteApprovalCell(cell, false);
                    string summary = string.Join("\n", rowErrors.Take(8).Select(e => $"• {e.ColumnHeader}: {e.Message}"));
                    if (rowErrors.Count > 8) summary += $"\n...and {rowErrors.Count - 8} more.";
                    ShowWarning("Fix the validation errors on this row before marking it Approved:\n\n" + summary, "Row Validation Required");
                    ApplyRowColors(sheet, table, row);
                    return true;
                }
                if (forcedValue.HasValue) WriteApprovalCell(cell, true);
                ProvenanceTracker.ApproveRow(ctx.TableName, rk, User, DateTime.UtcNow, AuthContext.GetAccessSignature());
            }
            else
            {
                if (forcedValue.HasValue) WriteApprovalCell(cell, false);
                ProvenanceTracker.UnapproveRow(ctx.TableName, rk, User, DateTime.UtcNow, AuthContext.GetAccessSignature());
            }
            ApplyRowColors(sheet, table, row);
            return true;
        }
        catch (Exception ex) { AppLogger.Warn($"[ProvenanceApprovalStyler] OnApprovalCellEdited: {ex.Message}"); return false; }
    }

    /// <summary>Double-click on an approval cell toggles FALSE &lt;-&gt; TRUE. Returns true when handled (caller sets Cancel).</summary>
    public static bool TryToggleOnDoubleClick(dynamic sheet, dynamic target)
    {
        try
        {
            if (Convert.ToInt64((object)target.CountLarge) != 1) return false;
            dynamic? table = null;
            try { table = target.ListObject; } catch { }
            if (table == null) return false;
            var ctx = BuildCtx(table);
            if (ctx == null || ctx.ApprovalRel < 1 || ctx.ApprovalIsReview) return false;
            if ((int)target.Row <= ctx.HeaderRow || (int)target.Column - ctx.StartCol + 1 != ctx.ApprovalRel) return false;
            bool current = IsTrue((object?)target.Value2);
            return OnApprovalCellEdited(sheet, table, target, !current);
        }
        catch { return false; }
    }

    /// <summary>A data cell was edited: the row's auto-provisioned "Is Approved" flag drops back to FALSE.</summary>
    public static void OnDataEdited(dynamic sheet, dynamic table, int excelRow)
    {
        try
        {
            var ctx = BuildCtx(table);
            if (ctx == null || excelRow <= ctx.HeaderRow) return;
            if (ctx.ApprovalRel >= 1 && RuleRegistry.IsSyntheticApprovalRule(ctx.Rules[ctx.ApprovalRel]))
            {
                dynamic ac = sheet.Cells[excelRow, ctx.StartCol + ctx.ApprovalRel - 1];
                if (IsTrue((object?)ac.Value2)) WriteApprovalCell(ac, false);
            }
        }
        catch { }
    }
}
