namespace SKSB_App.Core.RuntimeUI.Ribbon;

using System.Windows.Forms;
using SKSB_App.Core.Integration.Files;

/// <summary>Shared external-portal sync status / trigger dialog used by the Project and Vehicle (Fuel) managers.</summary>
public sealed class PortalSyncDialog : Form
{
    private readonly Action _invalidate;
    private readonly Action<PortalSyncStatusResponse> _cacheUpdate;
    private readonly string? _statusGroup;
    private readonly ListView _list = new() { View = View.Details, FullRowSelect = true, GridLines = true, Dock = DockStyle.Fill };
    private readonly Label _message = new() { Dock = DockStyle.Fill, AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
    private readonly FlowLayoutPanel _buttons = new() { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = true };
    private bool _busy;

    /// <param name="title">Dialog title.</param>
    /// <param name="note">Explanatory note shown above the buttons.</param>
    /// <param name="syncButtons">Trigger buttons as (caption, sync target) pairs.</param>
    /// <param name="statusGroup">Optional group passed to <see cref="PortalSyncClient.GetStatusAsync"/>.</param>
    public PortalSyncDialog(string title, string note, IEnumerable<(string Text, string Target)> syncButtons,
        string? statusGroup, Action invalidate, Action<PortalSyncStatusResponse> cacheUpdate)
    {
        _invalidate = invalidate;
        _cacheUpdate = cacheUpdate;
        _statusGroup = statusGroup;
        Text = title;
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(780, 520);
        MinimizeBox = false; MaximizeBox = false;
        FormBorderStyle = FormBorderStyle.FixedDialog;

        _list.Columns.Add("Portal", 220);
        _list.Columns.Add("State", 90);
        _list.Columns.Add("Last Sync (MYT)", 200);
        _list.Columns.Add("Next Scheduled (MYT)", 200);

        var noteLabel = new Label { Dock = DockStyle.Fill, Text = note };

        foreach (var (text, target) in syncButtons)
            AddButton(text, target);
        var refresh = new Button { Text = "Refresh Status", AutoSize = true };
        refresh.Click += async (_, _) => await RefreshAsync();
        var close = new Button { Text = "Close", AutoSize = true, DialogResult = DialogResult.Cancel };
        _buttons.Controls.Add(refresh);
        _buttons.Controls.Add(close);
        CancelButton = close;

        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(10) };
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 70));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 70));
        layout.Controls.Add(_list, 0, 0);
        layout.Controls.Add(_message, 0, 1);
        layout.Controls.Add(noteLabel, 0, 2);
        layout.Controls.Add(_buttons, 0, 3);
        Controls.Add(layout);

        Shown += async (_, _) => await RefreshAsync();
    }

    private void AddButton(string text, string target)
    {
        var b = new Button { Text = text, AutoSize = true };
        b.Click += async (_, _) => await TriggerAsync(target);
        _buttons.Controls.Add(b);
    }

    private async Task RefreshAsync()
    {
        if (_busy) return;
        _busy = true;
        try
        {
            _message.Text = "Loading status…";
            var s = await Task.Run(() => PortalSyncClient.GetStatusAsync(_statusGroup));
            _cacheUpdate(s);
            _list.Items.Clear();
            foreach (var p in s.Portals)
                _list.Items.Add(new ListViewItem(new[] { p.Name, p.State, p.LastRunAtMyt ?? "never", p.NextRunAtMyt ?? "-" }));
            _message.Text = s.AnySyncing ? "A sync is currently running." : "Status updated.";
            _invalidate();
        }
        catch (Exception ex) { _message.Text = "Status unavailable: " + ex.Message; }
        finally { _busy = false; }
    }

    private async Task TriggerAsync(string target)
    {
        if (_busy) return;
        try
        {
            _message.Text = "Requesting sync…";
            var r = await Task.Run(() => PortalSyncClient.TriggerAsync(target));
            var msg = !string.IsNullOrWhiteSpace(r.Message)
                ? r.Message!
                : $"Triggered: {string.Join(", ", r.Triggered)}"
                  + (r.AlreadyRunning.Count > 0 ? $" | Already running: {string.Join(", ", r.AlreadyRunning)}" : "")
                  + (r.Errors.Count > 0 ? $" | Errors: {string.Join("; ", r.Errors)}" : "");
            _message.Text = msg;
        }
        catch (Exception ex) { _message.Text = "Sync request failed: " + ex.Message; }
        await RefreshAsync();
        _invalidate();
    }
}
