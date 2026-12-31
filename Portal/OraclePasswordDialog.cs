namespace SKSB_App.Portal;

using System.Net.Http;
using System.Text;
using System.Text.Json;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Database;

/// <summary>
/// Lets a user submit a new Oracle Fusion password for a company account via SKSB_Server <c>/api/oracle-accounts</c>.
/// No "X-SKSB-Env" header is sent: Oracle accounts live on the prod server's secrets file.
/// The password is never logged or echoed into messages.
/// </summary>
internal sealed class OraclePasswordDialog : Form
{
    private sealed record AccountItem(string Company, string? Username, bool Enabled)
    {
        public override string ToString() => Enabled ? Company : $"{Company} (disabled)";
    }

    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(20) };
    private static readonly JsonSerializerOptions _json = new() { PropertyNameCaseInsensitive = true };

    private readonly string? _initialCompany;
    private readonly ComboBox _cboCompany = new() { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
    private readonly Label _lblUser = new() { AutoSize = true, Anchor = AnchorStyles.Left, Text = "-" };
    private readonly TextBox _txtPassword = new() { UseSystemPasswordChar = true, MaxLength = 256, Dock = DockStyle.Fill };
    private readonly TextBox _txtConfirm = new() { UseSystemPasswordChar = true, MaxLength = 256, Dock = DockStyle.Fill };
    private readonly CheckBox _chkShow = new() { Text = "Show password", AutoSize = true };
    private readonly Label _lblStatus = new() { AutoSize = true, MaximumSize = new Size(380, 0), ForeColor = Color.Firebrick };
    private readonly Button _btnSave = new() { Text = "Save", AutoSize = true, MinimumSize = new Size(80, 28) };
    private readonly Button _btnCancel = new() { Text = "Cancel", AutoSize = true, MinimumSize = new Size(80, 28), DialogResult = DialogResult.Cancel };
    private readonly CancellationTokenSource _cts = new();
    private bool _busy;

    public OraclePasswordDialog(string? initialCompany)
    {
        _initialCompany = string.IsNullOrWhiteSpace(initialCompany) ? null : initialCompany.Trim();

        Text = "Update Oracle Password";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(420, 250);

        var grid = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 7,
            Padding = new Padding(12)
        };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        void AddRow(string label, Control c)
        {
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 0, 6) });
            grid.Controls.Add(c);
        }

        AddRow("Company", _cboCompany);
        AddRow("Portal email", _lblUser);
        AddRow("New password", _txtPassword);
        AddRow("Confirm password", _txtConfirm);
        grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        grid.Controls.Add(new Label());
        grid.Controls.Add(_chkShow);
        grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        grid.Controls.Add(new Label());
        grid.Controls.Add(_lblStatus);

        var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, AutoSize = true };
        buttons.Controls.Add(_btnCancel);
        buttons.Controls.Add(_btnSave);
        grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        grid.SetColumnSpan(buttons, 2);
        grid.Controls.Add(buttons);

        Controls.Add(grid);
        AcceptButton = _btnSave;
        CancelButton = _btnCancel;

        _cboCompany.SelectedIndexChanged += (_, _) => UpdateUserLabel();
        _chkShow.CheckedChanged += (_, _) =>
        {
            _txtPassword.UseSystemPasswordChar = !_chkShow.Checked;
            _txtConfirm.UseSystemPasswordChar = !_chkShow.Checked;
        };
        _btnSave.Click += async (_, _) => await SaveAsync();
        FormClosing += (_, _) => { try { _cts.Cancel(); } catch (ObjectDisposedException) { } };
        FormClosed += (_, _) => _cts.Dispose();

        // Fall back to the supplied company so the user can still submit when the list can't be loaded.
        if (_initialCompany != null)
            _cboCompany.Items.Add(new AccountItem(_initialCompany, null, true));
        if (_cboCompany.Items.Count > 0) _cboCompany.SelectedIndex = 0;
    }

    protected override async void OnShown(EventArgs e)
    {
        base.OnShown(e);
        await LoadAccountsAsync();
    }

    private void UpdateUserLabel()
        => _lblUser.Text = _cboCompany.SelectedItem is AccountItem { Username: { Length: > 0 } u } ? u : "-";

    private async Task<HttpRequestMessage> BuildRequestAsync(HttpMethod method, string path, CancellationToken ct)
    {
        var req = new HttpRequestMessage(method, InternalEndpoints.SksbServerBaseUrl() + path);
        string? token = await AiGatekeeperClient.TryGetCurrentSignedTokenAsync(ct);
        if (!string.IsNullOrWhiteSpace(token))
            req.Headers.TryAddWithoutValidation("X-User-Signature", token);
        return req;
    }

    private async Task LoadAccountsAsync()
    {
        try
        {
            using var req = await BuildRequestAsync(HttpMethod.Get, "/api/oracle-accounts", _cts.Token);
            using var resp = await _http.SendAsync(req, _cts.Token);
            if (!resp.IsSuccessStatusCode)
            {
                _lblStatus.Text = await ReadErrorAsync(resp, "Could not load Oracle accounts");
                return;
            }
            using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync(_cts.Token));
            if (!doc.RootElement.TryGetProperty("accounts", out var arr) || arr.ValueKind != JsonValueKind.Array) return;

            var items = new List<AccountItem>();
            foreach (var a in arr.EnumerateArray())
            {
                string company = a.TryGetProperty("company", out var c) ? c.GetString() ?? "" : "";
                if (string.IsNullOrWhiteSpace(company)) continue;
                string? user = a.TryGetProperty("username", out var u) ? u.GetString() : null;
                bool enabled = !a.TryGetProperty("enabled", out var en) || en.ValueKind != JsonValueKind.False;
                items.Add(new AccountItem(company.Trim(), user, enabled));
            }
            if (items.Count == 0) return;

            _cboCompany.BeginUpdate();
            _cboCompany.Items.Clear();
            foreach (var it in items) _cboCompany.Items.Add(it);
            int idx = _initialCompany == null ? 0
                : items.FindIndex(i => string.Equals(i.Company, _initialCompany, StringComparison.OrdinalIgnoreCase));
            _cboCompany.SelectedIndex = idx >= 0 ? idx : 0;
            _cboCompany.EndUpdate();
            UpdateUserLabel();
        }
        catch (ObjectDisposedException) { }
        catch (OperationCanceledException) when (IsDisposed || _cts.IsCancellationRequested) { }
        catch (Exception ex)
        {
            if (!IsDisposed) _lblStatus.Text = $"Could not load Oracle accounts: {ex.Message}";
        }
    }

    private async Task SaveAsync()
    {
        if (_busy) return;
        string company = (_cboCompany.SelectedItem as AccountItem)?.Company ?? "";
        string pw = _txtPassword.Text;
        if (string.IsNullOrWhiteSpace(company)) { _lblStatus.Text = "Select a company."; return; }
        if (pw.Length == 0) { _lblStatus.Text = "Password cannot be empty."; return; }
        if (pw.Length > 256) { _lblStatus.Text = "Password must be 256 characters or fewer."; return; }
        if (pw != _txtConfirm.Text) { _lblStatus.Text = "Passwords do not match."; return; }

        SetBusy(true);
        _lblStatus.Text = "";
        try
        {
            using var req = await BuildRequestAsync(HttpMethod.Post, "/api/oracle-accounts/password", _cts.Token);
            req.Content = new StringContent(JsonSerializer.Serialize(new { company, password = pw }), Encoding.UTF8, "application/json");
            using var resp = await _http.SendAsync(req, _cts.Token);
            if (resp.IsSuccessStatusCode)
            {
                MessageBox.Show(this, $"Password updated for {company}. The next scheduled Oracle sync will use it.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DialogResult = DialogResult.OK;
                return;
            }
            _lblStatus.Text = await ReadErrorAsync(resp, "Failed to update password");
        }
        catch (ObjectDisposedException) { return; }
        catch (OperationCanceledException) when (IsDisposed || _cts.IsCancellationRequested) { return; }
        catch (Exception ex)
        {
            if (!IsDisposed) _lblStatus.Text = $"Failed to update password: {ex.Message}";
        }
        finally
        {
            pw = "";
        }
        if (!IsDisposed) SetBusy(false);
    }

    private void SetBusy(bool busy)
    {
        _busy = busy;
        _cboCompany.Enabled = !busy;
        _txtPassword.Enabled = !busy;
        _txtConfirm.Enabled = !busy;
        _chkShow.Enabled = !busy;
        _btnSave.Enabled = !busy;
    }

    private static async Task<string> ReadErrorAsync(HttpResponseMessage resp, string prefix)
    {
        string detail = "";
        try
        {
            string body = await resp.Content.ReadAsStringAsync();
            using var doc = JsonDocument.Parse(body);
            foreach (var key in new[] { "error", "message", "detail" })
                if (doc.RootElement.ValueKind == JsonValueKind.Object && doc.RootElement.TryGetProperty(key, out var v) && v.ValueKind == JsonValueKind.String)
                {
                    detail = v.GetString() ?? "";
                    break;
                }
        }
        catch { }
        string status = $"HTTP {(int)resp.StatusCode}";
        return string.IsNullOrWhiteSpace(detail) ? $"{prefix} ({status})." : $"{prefix} ({status}): {detail}";
    }
}
