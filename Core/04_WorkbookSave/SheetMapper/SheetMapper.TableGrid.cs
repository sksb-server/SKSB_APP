namespace SKSB_App.Core.WorkbookSave.SheetMapper;

// =========================================================================
// BULK 2D GRID OVER A LISTOBJECT (one read, one write per dirty column span)
// =========================================================================

public sealed class SheetTableGrid
{
    private readonly dynamic _body;
    private readonly object?[,] _data;
    private readonly Dictionary<int, (int Min, int Max)> _dirty = new();

    /// <summary>Normalized (<see cref="TableMapper.NormalizeHeader"/>) headers, 0-based.</summary>
    public string[] Headers { get; }
    public int FirstRow { get; }
    public int FirstCol { get; }
    public int RowCount { get; }
    public int ColCount { get; }

    /// <summary>Excel row of the first data row (alias of <see cref="FirstRow"/>).</summary>
    public int BodyRow => FirstRow;

    private SheetTableGrid(object body, object?[,] data, string[] headers, int firstRow, int firstCol, int rows, int cols)
    {
        _body = body; _data = data; Headers = headers;
        FirstRow = firstRow; FirstCol = firstCol; RowCount = rows; ColCount = cols;
    }

    /// <summary>Reads the table's header + body via bulk 2D reads; null when the table has no data rows.</summary>
    public static SheetTableGrid? Read(object tableObj)
    {
        dynamic table = tableObj;
        object? bodyObj = table.DataBodyRange;
        if (bodyObj == null) return null;
        dynamic body = bodyObj;
        int cols = Convert.ToInt32((object)table.ListColumns.Count);
        int rows = Convert.ToInt32((object)body.Rows.Count);
        if (rows == 0 || cols == 0) return null;
        int firstRow = Convert.ToInt32((object)body.Row);
        int firstCol = Convert.ToInt32((object)body.Column);

        object headerRange = table.HeaderRowRange;
        object[,] hdr = TableMapper.GetRange2DValues(headerRange, 1, cols);
        var headers = new string[cols];
        for (int c = 1; c <= cols; c++) headers[c - 1] = TableMapper.NormalizeHeader(hdr[1, c]?.ToString() ?? string.Empty);
        object[,] data = TableMapper.GetRange2DValues(bodyObj, rows, cols);
        return new SheetTableGrid(bodyObj, data, headers, firstRow, firstCol, rows, cols);
    }

    /// <summary>Finds the first <paramref name="tableNames"/> ListObject on the worksheet and reads it; null when absent / empty.</summary>
    public static SheetTableGrid? Read(object wsObj, params string[] tableNames)
    {
        dynamic ws = wsObj;
        foreach (var name in tableNames)
        {
            object? table = null;
            try { table = ws.ListObjects[name]; } catch { }
            if (table != null) return Read(table);
        }
        return null;
    }

    /// <summary>1-based column index of <paramref name="header"/>; 0 when absent.</summary>
    public int Col(string header)
    {
        string key = TableMapper.NormalizeHeader(header);
        for (int i = 0; i < Headers.Length; i++)
            if (string.Equals(Headers[i], key, StringComparison.OrdinalIgnoreCase)) return i + 1;
        return 0;
    }

    /// <summary>First 1-based column matching any alias; 0 when none match.</summary>
    public int ColOf(params string[] aliases)
    {
        foreach (var a in aliases)
        {
            int c = Col(a);
            if (c > 0) return c;
        }
        return 0;
    }

    /// <summary>1-based row whose <paramref name="col"/> text equals <paramref name="key"/> (ordinal-ignore-case); 0 when absent.</summary>
    public int FindRow(int col, string key)
    {
        if (col <= 0) return 0;
        for (int r = 1; r <= RowCount; r++)
            if (string.Equals(Text(r, col), key, StringComparison.OrdinalIgnoreCase)) return r;
        return 0;
    }

    public object? Raw(int r, int c) => c > 0 ? _data[r, c] : null;

    /// <summary>COM cell of the data body at 1-based grid coordinates.</summary>
    public object Cell(int r, int c) => _body.Cells[r, c];

    public string Text(int r, int c) => SheetMapperHelper.CleanString(Raw(r, c));

    public long Long(int r, int c) => TableMapper.ParseLong(Raw(r, c));

    public decimal Decimal(int r, int c) =>
        TableMapper.ConvertValue(Raw(r, c), typeof(decimal)) is decimal d ? d : 0m;

    public void Set(int r, int c, object? value)
    {
        if (c <= 0) return;
        object? current = _data[r, c];
        bool same = value is double dv
            ? current is double cv && Math.Abs(cv - dv) < 0.0000001
            : string.Equals(current?.ToString() ?? string.Empty, value?.ToString() ?? string.Empty, StringComparison.Ordinal);
        if (same) return;

        _data[r, c] = value;
        _dirty[c] = _dirty.TryGetValue(c, out var span) ? (Math.Min(span.Min, r), Math.Max(span.Max, r)) : (r, r);
    }

    public void WriteDirtyColumns(object wsObj)
    {
        dynamic ws = wsObj;
        foreach (var (c, (min, max)) in _dirty)
        {
            var block = new object?[max - min + 1, 1];
            for (int r = min; r <= max; r++) block[r - min, 0] = _data[r, c];
            dynamic range = ws.Range[_body.Cells[min, c], _body.Cells[max, c]];
            range.Value2 = block;
        }
        _dirty.Clear();
    }
}
