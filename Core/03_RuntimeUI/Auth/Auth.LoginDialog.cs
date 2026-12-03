namespace SKSB_App.Core.RuntimeUI.Auth;

using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Localization;

/// <summary>Password sign-in dialog (startup, Switch User, and DEBUG admin unlock / first-time admin setup).</summary>
public sealed class AuthLoginDialog : Form
{
    private readonly bool _isSwitchUser;
    private readonly string? _defaultUsername;
    private readonly bool _requireAdmin;
    private readonly bool _showRemember;
    private readonly bool _focusPassword;

    private readonly TextBox _txtUsername = new();
    private readonly TextBox _txtPassword = new();
    private readonly CheckBox _chkRemember = new();
    private readonly Label _lblError = new();
    private readonly Button _btnSignIn = new();
    private readonly Button _btnCancel = new();

    public AuthSessionSnapshot? AuthenticatedSession { get; private set; }
    public bool MustChangePassword { get; private set; }

    public AuthLoginDialog(bool isSwitchUser = false, string? defaultUsername = null, bool canRememberOnThisPc = false,
        bool requireAdmin = false, string? headerNote = null, string? initialUsername = null)
    {
        _isSwitchUser = isSwitchUser;
        _defaultUsername = defaultUsername;
        _requireAdmin = requireAdmin;
        _showRemember = canRememberOnThisPc && !requireAdmin;

        SuspendLayout();
        Text = isSwitchUser ? Loc.T("auth.login.switchTitle") : Loc.T("auth.login.title");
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
            Dock = DockStyle.Fill,
            Margin = new Padding(0)
        };
        table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        if (!string.IsNullOrWhiteSpace(headerNote))
        {
            table.Controls.Add(new Label
            {
                Text = headerNote,
                AutoSize = true,
                MaximumSize = new Size(320, 0),
                ForeColor = Color.FromArgb(180, 83, 9),
                Margin = new Padding(0, 0, 0, 10)
            });
        }

        AddField(table, Loc.T("auth.login.username"), _txtUsername);
        AddField(table, Loc.T("auth.login.password"), _txtPassword);
        _txtPassword.UseSystemPasswordChar = true;

        _chkRemember.Text = Loc.T("auth.login.rememberPc");
        _chkRemember.AutoSize = true;
        _chkRemember.Checked = true;
        _chkRemember.Visible = _showRemember;
        _chkRemember.Margin = new Padding(0, 0, 0, 6);
        table.Controls.Add(_chkRemember);

        _lblError.AutoSize = true;
        _lblError.MaximumSize = new Size(320, 0);
        _lblError.ForeColor = Color.FromArgb(220, 38, 38);
        _lblError.Margin = new Padding(0, 0, 0, 6);
        table.Controls.Add(_lblError);

        var buttons = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 6, 0, 0)
        };
        _btnCancel.Text = Loc.T("auth.login.cancel");
        _btnCancel.DialogResult = DialogResult.Cancel;
        _btnCancel.AutoSize = true;
        _btnSignIn.Text = Loc.T("auth.login.signIn");
        _btnSignIn.AutoSize = true;
        _btnSignIn.Click += (s, e) => OnSubmit();
        buttons.Controls.Add(_btnCancel);
        buttons.Controls.Add(_btnSignIn);

        table.Controls.Add(buttons);

        Controls.Add(table);
        AcceptButton = _btnSignIn;
        CancelButton = _btnCancel;

        if (!string.IsNullOrWhiteSpace(defaultUsername) && !requireAdmin) _txtUsername.Text = defaultUsername;
        if (!string.IsNullOrWhiteSpace(initialUsername))
        {
            _txtUsername.Text = initialUsername.Trim();
            _focusPassword = true;
        }

        AutoScaleDimensions = new SizeF(96f, 96f);
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        ResumeLayout(true);
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (_focusPassword) _txtPassword.Focus();
        else _txtUsername.Focus();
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
        box.Margin = new Padding(0, 0, 0, 8);
        table.Controls.Add(box);
    }

    private void OnSubmit()
    {
        _lblError.Text = string.Empty;
        string username = _txtUsername.Text.Trim();
        string password = _txtPassword.Text;
        if (username.Length == 0 || (_requireAdmin && password.Length == 0))
        {
            _lblError.Text = Loc.T("auth.login.username") + " / " + Loc.T("auth.login.password");
            return;
        }

        try
        {
            UseWaitCursor = true;
            var result = AuthRepository.AuthenticatePassword(username, password, _isSwitchUser, _defaultUsername,
                _showRemember && _chkRemember.Checked);
            if (!result.Success || result.Session == null)
            {
                _lblError.Text = result.ErrorMessage ?? "Sign in failed.";
                return;
            }
            if (_requireAdmin && !result.Session.IsAdmin)
            {
                _lblError.Text = Loc.T("auth.login.adminOnly");
                return;
            }
            AuthenticatedSession = result.Session;
            MustChangePassword = result.MustChangePassword;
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
