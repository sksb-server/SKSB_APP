namespace SKSB_App.ProjectManager;

using System.Globalization;
using SKSB_App.Core.Types;

/// <summary>Read-only preview of an AI-extracted project; OK = insert, Cancel = discard.</summary>
internal sealed class ProjectPdfImportDialog : Form
{
    private static readonly Color Slate900 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate600 = Color.FromArgb(71, 85, 105);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color Border = Color.FromArgb(226, 232, 240);
    private static readonly Color AmberText = Color.FromArgb(146, 64, 14);
    private static readonly Color AmberBack = Color.FromArgb(254, 243, 199);

    private const int ContentWidth = 560;

    public ProjectPdfImportDialog(ProjectPdfImportResult result)
    {
        SuspendLayout();
        Text = "Import Project (PDF)";
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(24, 20, 24, 20);
        BackColor = Color.White;

        var record = result.Record;
        var d = record.ProjectDetails;
        bool isInternal = result.IsInternal;
        string targetSheet = result.TargetSheetName;

        var stack = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = Padding.Empty
        };

        // ---- Title / subtitle ----
        stack.Controls.Add(new Label
        {
            Text = "Confirm Imported Project",
            Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4)
        });

        string docType = string.IsNullOrWhiteSpace(result.DocumentType) ? "Unknown document" : result.DocumentType;
        stack.Controls.Add(new Label
        {
            Text = $"{result.FileName}  •  {docType}  •  Target: {targetSheet}",
            Font = new Font("Segoe UI", 9f),
            ForeColor = Slate500,
            AutoSize = true,
            MaximumSize = new Size(ContentWidth, 0),
            Margin = new Padding(0, 0, 0, 12)
        });

        // ---- Warnings ----
        if (result.Warnings.Count > 0)
        {
            stack.Controls.Add(new Label
            {
                Text = "Please review:\n" + string.Join("\n", result.Warnings.Select(w => "•  " + w)),
                Font = new Font("Segoe UI", 9f),
                ForeColor = AmberText,
                BackColor = AmberBack,
                BorderStyle = BorderStyle.FixedSingle,
                AutoSize = true,
                MinimumSize = new Size(ContentWidth, 0),
                MaximumSize = new Size(ContentWidth, 0),
                Padding = new Padding(10, 8, 10, 8),
                Margin = new Padding(0, 0, 0, 12)
            });
        }

        // ---- Key/value summary ----
        var rows = new List<(string Label, string Value)>
        {
            ("Project Code", record.ProjectCode),
            ("Category", record.Category.ToString()),
            ("Project Name", d.ProjectName),
            ("Reference No", d.ReferenceNo),
            ("Type", string.Join(", ", d.ProjectType)),
            ("Priority", d.Priority.ToString()),
            ("Status", d.Status.ToString())
        };
        if (!isInternal)
        {
            rows.Add(("Company", d.CompanyID > 0 ? $"{d.CompanyName} (ID {d.CompanyID})" : string.Empty));
            rows.Add(("SQL Account Project", d.SqlAccountProjectCode));
        }
        rows.Add(("PIC", d.StaffID is > 0 ? $"{d.PIC} (ID {d.StaffID})" : d.PIC));
        rows.Add(("District", d.District == ProjectDistrict.None ? string.Empty : d.District.ToString()));
        rows.Add(("Address", d.Address));
        rows.Add(("Start Date", d.StartDate.ToString("dd MMM yyyy", CultureInfo.InvariantCulture)));
        rows.Add(("Target End Date", d.TargetEndDate.ToString("dd MMM yyyy", CultureInfo.InvariantCulture)));
        if (!isInternal) rows.Add(("Promised Return", Money(d.PromisedReturn)));
        rows.Add(("Estimated Cost", Money(d.EstimatedCost)));
        rows.Add(("Remarks", d.Remarks));

        var grid = new TableLayoutPanel
        {
            ColumnCount = 2,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = new Padding(0, 0, 0, 12),
            Padding = new Padding(1),
            BackColor = Color.White,
            CellBorderStyle = TableLayoutPanelCellBorderStyle.Single
        };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160f));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, ContentWidth - 166f));

        for (int i = 0; i < rows.Count; i++)
        {
            var (label, value) = rows[i];
            bool empty = string.IsNullOrWhiteSpace(value);
            grid.Controls.Add(new Label
            {
                Text = label,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Slate600,
                BackColor = Color.FromArgb(248, 250, 252),
                AutoSize = true,
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 5, 8, 5),
                Margin = Padding.Empty
            }, 0, i);
            grid.Controls.Add(new Label
            {
                Text = empty ? "—" : value,
                Font = new Font("Segoe UI", 9f),
                ForeColor = empty ? Slate500 : Slate900,
                AutoSize = true,
                MaximumSize = new Size(ContentWidth - 170, 0),
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 5, 8, 5),
                Margin = Padding.Empty
            }, 1, i);
        }
        stack.Controls.Add(grid);

        // ---- Footer hint ----
        stack.Controls.Add(new Label
        {
            Text = $"Click 'Insert Project' to add this row to '{targetSheet}'. You can edit any cell directly in Excel after insertion.",
            Font = new Font("Segoe UI", 9f),
            ForeColor = Slate600,
            AutoSize = true,
            MaximumSize = new Size(ContentWidth, 0),
            Margin = new Padding(0, 0, 0, 16)
        });

        // ---- Buttons ----
        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            MinimumSize = new Size(ContentWidth, 0),
            Margin = Padding.Empty
        };

        var btnCancel = new Button
        {
            Text = "Cancel",
            Font = new Font("Segoe UI", 9f),
            AutoSize = true,
            Padding = new Padding(16, 6, 16, 6),
            BackColor = Color.FromArgb(241, 245, 249),
            FlatStyle = FlatStyle.Flat,
            DialogResult = DialogResult.Cancel
        };
        btnCancel.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);

        var btnInsert = new Button
        {
            Text = "Insert Project",
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            AutoSize = true,
            Padding = new Padding(16, 6, 16, 6),
            ForeColor = Color.White,
            BackColor = Color.FromArgb(16, 149, 193),
            FlatStyle = FlatStyle.Flat,
            DialogResult = DialogResult.OK,
            Margin = new Padding(8, 3, 0, 3)
        };
        btnInsert.FlatAppearance.BorderColor = Color.FromArgb(3, 105, 161);

        buttons.Controls.Add(btnCancel);
        buttons.Controls.Add(btnInsert);
        stack.Controls.Add(buttons);

        AcceptButton = btnInsert;
        CancelButton = btnCancel;

        Controls.Add(stack);
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        ResumeLayout(false);
        PerformLayout();
    }

    private static string Money(decimal value) =>
        value == 0m ? string.Empty : "RM " + value.ToString("N2", CultureInfo.InvariantCulture);
}

/// <summary>Review grid for a multi-PDF batch; OK = insert the checked (succeeded) rows, Cancel = discard all.</summary>
internal sealed class ProjectPdfBulkImportDialog : Form
{
    private static readonly Color Slate900 = Color.FromArgb(30, 41, 59);
    private static readonly Color Slate600 = Color.FromArgb(71, 85, 105);
    private static readonly Color Slate500 = Color.FromArgb(100, 116, 139);
    private static readonly Color GreenText = Color.FromArgb(21, 128, 61);
    private static readonly Color AmberText = Color.FromArgb(180, 83, 9);
    private static readonly Color RedText = Color.FromArgb(185, 28, 28);
    private static readonly Color RowAlt = Color.FromArgb(248, 250, 252);
    private static readonly Color FailedBack = Color.FromArgb(254, 242, 242);

    private const string ColImport = "colImport";

    private readonly IReadOnlyList<ProjectPdfBatchItem> _items;
    private readonly DataGridView _grid;
    private readonly TextBox _details;
    private readonly Button _btnInsert;

    public ProjectPdfBulkImportDialog(IReadOnlyList<ProjectPdfBatchItem> items)
    {
        _items = items;

        SuspendLayout();
        Text = "Bulk Import Projects (PDF)";
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = true;
        MinimizeBox = false;
        ShowInTaskbar = false;
        BackColor = Color.White;
        Font = new Font("Segoe UI", 9f);
        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        MinimumSize = new Size(860, 560);
        Size = new Size(960, 640);
        Padding = new Padding(16, 12, 16, 12);

        int okCount = items.Count(i => i.Succeeded);
        int failCount = items.Count - okCount;

        // ---- Header ----
        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 2,
            Margin = Padding.Empty,
            Padding = new Padding(0, 0, 0, 8)
        };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        header.Controls.Add(new Label
        {
            Text = "Review Imported Projects",
            Font = new Font("Segoe UI", 11.5f, FontStyle.Bold),
            ForeColor = Slate900,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 2)
        }, 0, 0);

        string summary = $"{items.Count} project(s) extracted — {okCount} ready to insert";
        if (failCount > 0) summary += $", {failCount} failed";
        header.Controls.Add(new Label
        {
            Text = summary,
            ForeColor = failCount > 0 ? AmberText : Slate500,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 0)
        }, 0, 1);

        var toggles = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.LeftToRight,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right | AnchorStyles.Bottom,
            Margin = Padding.Empty
        };
        var btnSelectAll = MakeSecondaryButton("Select All");
        var btnDeselectAll = MakeSecondaryButton("Deselect All");
        btnSelectAll.Enabled = btnDeselectAll.Enabled = okCount > 0;
        btnSelectAll.Click += (_, _) => SetAllChecked(true);
        btnDeselectAll.Click += (_, _) => SetAllChecked(false);
        toggles.Controls.Add(btnSelectAll);
        toggles.Controls.Add(btnDeselectAll);
        header.Controls.Add(toggles, 1, 0);
        header.SetRowSpan(toggles, 2);

        // ---- Grid ----
        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            EnableHeadersVisualStyles = false,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            EditMode = DataGridViewEditMode.EditOnEnter
        };
        _grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
        _grid.ColumnHeadersDefaultCellStyle.ForeColor = Slate600;
        _grid.ColumnHeadersDefaultCellStyle.BackColor = RowAlt;
        _grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(224, 242, 254);
        _grid.DefaultCellStyle.SelectionForeColor = Slate900;
        _grid.AlternatingRowsDefaultCellStyle.BackColor = RowAlt;

        _grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = ColImport, HeaderText = "Import", FillWeight = 45, MinimumWidth = 50 });
        AddTextColumn("colFile", "File", 140);
        AddTextColumn("colCode", "Project Code", 85);
        AddTextColumn("colCategory", "Category", 65);
        AddTextColumn("colName", "Project Name", 200);
        AddTextColumn("colRef", "Reference No", 100);
        AddTextColumn("colCompany", "Company", 100);
        AddTextColumn("colStatus", "Status", 95);

        foreach (var item in items)
        {
            var r = item.Result;
            var d = r?.Record.ProjectDetails;
            int rowIndex = _grid.Rows.Add(
                item.Succeeded,
                item.FileName,
                r?.Record.ProjectCode ?? string.Empty,
                r?.Record.Category.ToString() ?? string.Empty,
                d?.ProjectName ?? string.Empty,
                d?.ReferenceNo ?? string.Empty,
                d == null || r!.IsInternal ? string.Empty : d.CompanyName,
                StatusText(item));

            var row = _grid.Rows[rowIndex];
            var statusCell = row.Cells["colStatus"];
            statusCell.Style.ForeColor = !item.Succeeded ? RedText : r!.Warnings.Count > 0 ? AmberText : GreenText;
            statusCell.Style.SelectionForeColor = statusCell.Style.ForeColor;
            statusCell.Style.Font = new Font("Segoe UI", 9f, FontStyle.Bold);

            if (!item.Succeeded)
            {
                row.Cells[ColImport].ReadOnly = true;
                row.DefaultCellStyle.BackColor = FailedBack;
                row.DefaultCellStyle.ForeColor = Slate500;
            }
        }

        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            // Commit checkbox toggles immediately so the Insert count updates without leaving the cell.
            if (_grid.IsCurrentCellDirty && _grid.CurrentCell is DataGridViewCheckBoxCell)
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _grid.CellValueChanged += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex == _grid.Columns[ColImport].Index) UpdateInsertButton();
        };
        _grid.SelectionChanged += (_, _) => UpdateDetails();

        // ---- Details ----
        _details = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            WordWrap = true,
            BackColor = RowAlt,
            ForeColor = Slate900,
            BorderStyle = BorderStyle.FixedSingle,
            Font = new Font("Consolas", 9f)
        };

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            BackColor = Color.White,
            SplitterWidth = 6
        };
        split.Panel1.Controls.Add(_grid);
        split.Panel2.Controls.Add(_details);

        // ---- Footer ----
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            Padding = new Padding(0, 10, 0, 0)
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        footer.Controls.Add(new Label
        {
            Text = "Checked projects will be inserted into General Projects / Internal Projects. " +
                   "You can edit any cell directly in Excel afterward.",
            ForeColor = Slate600,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 6, 12, 0)
        }, 0, 0);

        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = Padding.Empty
        };
        var btnCancel = MakeSecondaryButton("Cancel");
        btnCancel.DialogResult = DialogResult.Cancel;

        _btnInsert = new Button
        {
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            AutoSize = true,
            Padding = new Padding(16, 6, 16, 6),
            ForeColor = Color.White,
            BackColor = Color.FromArgb(16, 149, 193),
            FlatStyle = FlatStyle.Flat,
            DialogResult = DialogResult.OK,
            Margin = new Padding(8, 3, 0, 3)
        };
        _btnInsert.FlatAppearance.BorderColor = Color.FromArgb(3, 105, 161);
        _btnInsert.EnabledChanged += (_, _) =>
            _btnInsert.BackColor = _btnInsert.Enabled ? Color.FromArgb(16, 149, 193) : Color.FromArgb(148, 163, 184);

        buttons.Controls.Add(btnCancel);
        buttons.Controls.Add(_btnInsert);
        footer.Controls.Add(buttons, 1, 0);

        AcceptButton = _btnInsert;
        CancelButton = btnCancel;

        // Dock order: Fill first, then edges (last-added docks first).
        Controls.Add(split);
        Controls.Add(footer);
        Controls.Add(header);

        ResumeLayout(false);
        PerformLayout();

        Load += (_, _) =>
        {
            try { split.SplitterDistance = (int)(split.Height * 0.55); } catch (InvalidOperationException) { }
            if (_grid.Rows.Count > 0)
            {
                int first = items.ToList().FindIndex(i => i.Succeeded);
                _grid.CurrentCell = _grid.Rows[Math.Max(first, 0)].Cells["colFile"];
            }
            UpdateDetails();
        };

        UpdateInsertButton();
    }

    /// <summary>Records for all checked, succeeded rows in display order.</summary>
    public List<ProjectPdfBatchItem> SelectedItems
    {
        get
        {
            var list = new List<ProjectPdfBatchItem>();
            for (int i = 0; i < _items.Count && i < _grid.Rows.Count; i++)
            {
                if (_items[i].Succeeded && IsChecked(_grid.Rows[i])) list.Add(_items[i]);
            }
            return list;
        }
    }

    public List<ProjectRecord> SelectedRecords
    {
        get
        {
            var list = new List<ProjectRecord>();
            for (int i = 0; i < _items.Count && i < _grid.Rows.Count; i++)
            {
                if (_items[i].Succeeded && IsChecked(_grid.Rows[i])) list.Add(_items[i].Result!.Record);
            }
            return list;
        }
    }

    // -------------------------------------------------------------------------
    // Helpers
    // -------------------------------------------------------------------------
    private void AddTextColumn(string name, string header, float fillWeight)
    {
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = name,
            HeaderText = header,
            ReadOnly = true,
            FillWeight = fillWeight,
            SortMode = DataGridViewColumnSortMode.NotSortable
        });
    }

    private static Button MakeSecondaryButton(string text)
    {
        var b = new Button
        {
            Text = text,
            Font = new Font("Segoe UI", 9f),
            AutoSize = true,
            Padding = new Padding(12, 4, 12, 4),
            BackColor = Color.FromArgb(241, 245, 249),
            FlatStyle = FlatStyle.Flat,
            Margin = new Padding(6, 3, 0, 3)
        };
        b.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
        return b;
    }

    private static string StatusText(ProjectPdfBatchItem item)
    {
        if (!item.Succeeded) return "✕ Failed";
        int n = item.Result!.Warnings.Count;
        return n == 0 ? "Ready" : $"⚠ {n} warning{(n == 1 ? string.Empty : "s")}";
    }

    private static bool IsChecked(DataGridViewRow row) => row.Cells[ColImport].Value is true;

    private void SetAllChecked(bool value)
    {
        _grid.EndEdit();
        for (int i = 0; i < _items.Count && i < _grid.Rows.Count; i++)
        {
            if (_items[i].Succeeded) _grid.Rows[i].Cells[ColImport].Value = value;
        }
        _grid.RefreshEdit();
        UpdateInsertButton();
    }

    private void UpdateInsertButton()
    {
        int n = SelectedRecords.Count;
        _btnInsert.Text = $"Insert {n} Project{(n == 1 ? string.Empty : "s")}";
        _btnInsert.Enabled = n > 0;
    }

    private void UpdateDetails()
    {
        var row = _grid.CurrentRow;
        if (row == null || row.Index < 0 || row.Index >= _items.Count)
        {
            _details.Text = string.Empty;
            return;
        }
        _details.Text = BuildDetailsText(_items[row.Index]);
        _details.SelectionStart = 0;
        _details.ScrollToCaret();
    }

    private static string BuildDetailsText(ProjectPdfBatchItem item)
    {
        var nl = Environment.NewLine;
        if (!item.Succeeded)
        {
            return $"File:  {item.FileName}{nl}{nl}" +
                   $"EXTRACTION FAILED{nl}{nl}{item.ErrorMessage ?? "Unknown error."}";
        }

        var r = item.Result!;
        var rec = r.Record;
        var d = rec.ProjectDetails;
        bool isInternal = r.IsInternal;

        var lines = new List<(string Label, string Value)>
        {
            ("File", r.FileName),
            ("Document Type", string.IsNullOrWhiteSpace(r.DocumentType) ? "Unknown document" : r.DocumentType),
            ("Target Sheet", r.TargetSheetName),
            ("Project Code", rec.ProjectCode),
            ("Category", rec.Category.ToString()),
            ("Project Name", d.ProjectName),
            ("Reference No", d.ReferenceNo),
            ("Type", string.Join(", ", d.ProjectType)),
            ("Priority", d.Priority.ToString()),
            ("Status", d.Status.ToString())
        };
        if (!isInternal)
        {
            lines.Add(("Company", d.CompanyID > 0 ? $"{d.CompanyName} (ID {d.CompanyID})" : string.Empty));
            lines.Add(("SQL Account Project", d.SqlAccountProjectCode));
        }
        lines.Add(("PIC", d.StaffID is > 0 ? $"{d.PIC} (ID {d.StaffID})" : d.PIC));
        lines.Add(("District", d.District == ProjectDistrict.None ? string.Empty : d.District.ToString()));
        lines.Add(("Address", d.Address));
        lines.Add(("Start Date", d.StartDate.ToString("dd MMM yyyy", CultureInfo.InvariantCulture)));
        lines.Add(("Target End Date", d.TargetEndDate.ToString("dd MMM yyyy", CultureInfo.InvariantCulture)));
        if (!isInternal) lines.Add(("Promised Return", Money(d.PromisedReturn)));
        lines.Add(("Estimated Cost", Money(d.EstimatedCost)));
        lines.Add(("Remarks", d.Remarks));

        int pad = lines.Max(l => l.Label.Length) + 2;
        var sb = new System.Text.StringBuilder();
        foreach (var (label, value) in lines)
            sb.Append((label + ":").PadRight(pad)).Append(string.IsNullOrWhiteSpace(value) ? "—" : value).Append(nl);

        sb.Append(nl);
        if (r.Warnings.Count == 0)
        {
            sb.Append("No warnings.");
        }
        else
        {
            sb.Append($"PLEASE REVIEW ({r.Warnings.Count}):").Append(nl);
            foreach (string w in r.Warnings) sb.Append("  •  ").Append(w).Append(nl);
        }
        return sb.ToString();
    }

    private static string Money(decimal value) =>
        value == 0m ? string.Empty : "RM " + value.ToString("N2", CultureInfo.InvariantCulture);
}
