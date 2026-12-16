namespace SKSB_App.ScheduleManager;

using SKSB_App.Core.Types;

/// <summary>Review grid for parsed manual schedule sheets; OK = merge the checked rows into the Daily Schedule Board.</summary>
internal sealed class ScheduleImportDialog : Form
{
    private readonly DataGridView _grid = new();
    private readonly List<ParsedScheduleSlot> _slots;

    public ScheduleImportDialog(DateOnly date, IReadOnlyList<string> uploadedPaths, List<ParsedScheduleSlot> slots)
    {
        _slots = slots;
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "Schedule Manager — Upload Schedule Sheet";
        ClientSize = new Size(860, 540);
        MinimumSize = new Size(720, 420);
        StartPosition = FormStartPosition.CenterScreen;
        ShowInTaskbar = false;

        string archive = $"ScheduleSheets/{date:yyyy}/{date:yyyy-MM}/{date:yyyy-MM-dd}";
        string uploaded = uploadedPaths.Count == 0 ? "No file was uploaded (offline)." : $"Uploaded {uploadedPaths.Count} file(s).";
        var header = new Label
        {
            Dock = DockStyle.Top,
            AutoSize = false,
            Height = 84,
            Padding = new Padding(10, 8, 10, 4),
            Text = $"Working date: {date:yyyy-MM-dd}\nArchive folder: {archive}  —  {uploaded}\n" +
                   "Daily Schedule Board remains the primary staging board. Selected rows below will be merged into open board slots."
        };

        _grid.Dock = DockStyle.Fill;
        _grid.AllowUserToAddRows = true;
        _grid.AllowUserToDeleteRows = true;
        _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        _grid.RowHeadersVisible = false;
        _grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Apply", HeaderText = "Apply", FillWeight = 8 });
        var shift = new DataGridViewComboBoxColumn { Name = "Shift", HeaderText = "Shift", FillWeight = 10, FlatStyle = FlatStyle.Flat };
        shift.Items.AddRange("Day", "Night");
        _grid.Columns.Add(shift);
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Project", HeaderText = "Project ID", FillWeight = 16 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Workers", HeaderText = "Workers (comma-separated)", FillWeight = 30 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Vehicles", HeaderText = "Vehicles (comma-separated)", FillWeight = 18 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Remarks", HeaderText = "Remarks", FillWeight = 20 });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Source", HeaderText = "Source File", FillWeight = 20, ReadOnly = true });

        foreach (var s in slots)
            _grid.Rows.Add(s.Included, s.Shift == Shifts.Night ? "Night" : "Day", s.ProjectID,
                string.Join(", ", s.Workers), string.Join(", ", s.Vehicles), s.Remarks, s.SourceFile);

        var apply = new Button { Text = "Apply to Schedule Board", AutoSize = true, DialogResult = DialogResult.OK, Enabled = true };
        var close = new Button { Text = "Close", AutoSize = true, DialogResult = DialogResult.Cancel };
        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Height = 46, Padding = new Padding(8)
        };
        buttons.Controls.Add(close);
        buttons.Controls.Add(apply);
        AcceptButton = apply;
        CancelButton = close;

        Controls.Add(_grid);
        Controls.Add(header);
        Controls.Add(buttons);
        apply.Click += (_, _) => Collect();
    }

    /// <summary>Slots to merge (checked rows with a project) after OK.</summary>
    public List<ParsedScheduleSlot> Result { get; private set; } = new();

    private void Collect()
    {
        _grid.EndEdit();
        var result = new List<ParsedScheduleSlot>();
        foreach (DataGridViewRow row in _grid.Rows)
        {
            if (row.IsNewRow) continue;
            bool apply = row.Cells["Apply"].Value is true;
            string project = (row.Cells["Project"].Value?.ToString() ?? string.Empty).Trim().ToUpperInvariant();
            if (!apply || project.Length == 0) continue;
            result.Add(new ParsedScheduleSlot
            {
                Shift = string.Equals(row.Cells["Shift"].Value?.ToString(), "Night", StringComparison.OrdinalIgnoreCase) ? Shifts.Night : Shifts.Morning,
                ProjectID = project,
                Workers = Split(row.Cells["Workers"].Value?.ToString(), upper: false),
                Vehicles = Split(row.Cells["Vehicles"].Value?.ToString(), upper: true),
                Remarks = (row.Cells["Remarks"].Value?.ToString() ?? string.Empty).Trim(),
                SourceFile = row.Cells["Source"].Value?.ToString() ?? string.Empty,
                Included = true
            });
        }
        Result = result;
    }

    private static List<string> Split(string? text, bool upper) =>
        (text ?? string.Empty).Split(new[] { ',', ';', '\n' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(x => upper ? x.ToUpperInvariant() : x)
            .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
}
