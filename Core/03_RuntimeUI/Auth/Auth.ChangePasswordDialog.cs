namespace SKSB_App.Core.RuntimeUI.Auth;

using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Localization;

/// <summary>Lets the signed-in user change their own password (verifies current, min 6 chars).</summary>
public sealed class ChangePasswordDialog : Form
{
    private readonly int _userId;
    private readonly TextBox _txtCurrent = new();
    private readonly TextBox _txtNew = new();
    private readonly TextBox _txtConfirm = new();
    private readonly Label _lblError = new();

    public ChangePasswordDialog(int userId, bool forced = false)
    {
        _userId = userId;
        SuspendLayout();
        Text = Loc.T("auth.changePw.title");
        Font = new Font("Segoe UI", 9f, FontStyle.Regular);
        BackColor = Color.FromArgb(248, 250, 252);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        Padding = new Padding(20, 16, 20, 16);

        var table = new TableLayoutPanel
        {
            ColumnCount = 1,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill
        };
        bool hasExistingPassword = true;
        try { hasExistingPassword = !string.IsNullOrEmpty(AuthRepository.GetUserById(_userId)?.PasswordHash); }
        catch { hasExistingPassword = true; }
        if (!hasExistingPassword)
        {
            Text = Loc.T("auth.changePw.setupTitle");
            table.Controls.Add(new Label
            {
                Text = Loc.T("auth.changePw.setupNote"),
                AutoSize = true,
                MaximumSize = new Size(320, 0),
                ForeColor = Color.FromArgb(100, 116, 139),
                Margin = new Padding(0, 0, 0, 10)
            });
        }
        else
        {
            AddField(table, Loc.T("auth.changePw.current"), _txtCurrent);
        }
        AddField(table, Loc.T("auth.changePw.new"), _txtNew);
        AddField(table, Loc.T("auth.changePw.confirm"), _txtConfirm);

        _lblError.AutoSize = true;
        _lblError.MaximumSize = new Size(320, 0);
        _lblError.ForeColor = Color.FromArgb(220, 38, 38);
        table.Controls.Add(_lblError);

        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 6, 0, 0)
        };
        bool canCancel = !forced || !hasExistingPassword;
        var btnCancel = new Button { Text = Loc.T("auth.login.cancel"), AutoSize = true, DialogResult = DialogResult.Cancel, Enabled = canCancel };
        var btnSave = new Button { Text = Loc.T(hasExistingPassword ? "auth.changePw.save" : "auth.changePw.setupSave"), AutoSize = true };
        btnSave.Click += (s, e) => OnSave();
        buttons.Controls.Add(btnCancel);
        buttons.Controls.Add(btnSave);
        table.Controls.Add(buttons);

        Controls.Add(table);
        AcceptButton = btnSave;
        if (canCancel) CancelButton = btnCancel;
        ControlBox = canCancel;

        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        ResumeLayout(true);
    }

    private static void AddField(TableLayoutPanel table, string label, TextBox box)
    {
        table.Controls.Add(new Label
        {
            Text = label,
            AutoSize = true,
            ForeColor = Color.FromArgb(100, 116, 139),
            Margin = new Padding(0, 0, 0, 2)
        });
        box.Width = 320;
        box.UseSystemPasswordChar = true;
        box.Margin = new Padding(0, 0, 0, 8);
        table.Controls.Add(box);
    }

    private void OnSave()
    {
        _lblError.Text = string.Empty;
        if (_txtNew.Text.Length < 6) { _lblError.Text = Loc.T("auth.changePw.new"); return; }
        if (_txtNew.Text != _txtConfirm.Text) { _lblError.Text = Loc.T("auth.changePw.confirm"); return; }
        try
        {
            UseWaitCursor = true;
            var user = AuthRepository.GetUserById(_userId);
            if (user == null)
            {
                _lblError.Text = Loc.T("auth.changePw.title") + " ✗";
                return;
            }
            if (!string.IsNullOrEmpty(user.PasswordHash) && !PasswordHasher.VerifyPassword(_txtCurrent.Text, user.PasswordHash))
            {
                _lblError.Text = Loc.T("auth.changePw.current") + " ✗";
                return;
            }
            AuthRepository.SetPassword(_userId, _txtNew.Text, mustChangePassword: false);
            DialogResult = DialogResult.OK;
            Close();
        }
        catch (Exception ex)
        {
            _lblError.Text = ex.Message;
        }
        finally
        {
            UseWaitCursor = false;
        }
    }
}
