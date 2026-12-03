namespace SKSB_App.Core.RuntimeUI.Auth;

using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.RuntimeUI.Comments;

/// <summary>Sleek single-row amber banner shown in the top-docked Read-Only task pane.</summary>
[ComVisible(true)]
public sealed class ReadOnlyBannerControl : UserControl
{
    private static readonly Color Background = ColorTranslator.FromHtml("#FEF3C7");
    private static readonly Color Foreground = ColorTranslator.FromHtml("#92400E");
    private static readonly Color Border = ColorTranslator.FromHtml("#F59E0B");

    private readonly Label _label;
    private readonly Button _commentsButton;
    private string _moduleName = string.Empty;

    public ReadOnlyBannerControl()
    {
        SuspendLayout();
        BackColor = Background;
        Dock = DockStyle.Fill;
        Padding = new Padding(10, 0, 10, 0);

        _commentsButton = new Button
        {
            Text = "Comments",
            Dock = DockStyle.Right,
            Width = 96,
            FlatStyle = FlatStyle.Flat,
            ForeColor = Foreground,
            BackColor = Background,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            Cursor = Cursors.Hand,
            UseVisualStyleBackColor = false
        };
        _commentsButton.FlatAppearance.BorderColor = ColorTranslator.FromHtml("#D97706");
        _commentsButton.FlatAppearance.BorderSize = 1;
        _commentsButton.FlatAppearance.MouseOverBackColor = ColorTranslator.FromHtml("#FDE68A");
        _commentsButton.Click += (_, _) =>
        {
            string module = _moduleName;
            ExcelAsyncUtil.QueueAsMacro(() => CommentsTaskPaneManager.Toggle(module));
        };
        Controls.Add(_commentsButton);

        _label = new Label
        {
            Dock = DockStyle.Fill,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Foreground,
            BackColor = Background,
            Font = new Font("Segoe UI", 9f, FontStyle.Bold),
            Text = BuildText(string.Empty)
        };
        Controls.Add(_label);
        _label.BringToFront(); // Fill must dock last so the right-docked button keeps its width.
        ResumeLayout(false);
    }

    internal static string BuildText(string username) =>
        "READ-ONLY MODE — You can view, sort, filter, and comment. Editing, saving, importing, and uploading are disabled.  |  Signed in as @" + username;

    public void Configure(string moduleName, string username)
    {
        _moduleName = moduleName ?? string.Empty;
        SetUsername(username);
    }

    public void SetUsername(string username)
    {
        if (IsDisposed) return;
        _label.Text = BuildText(username ?? string.Empty);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        using var pen = new Pen(Border, 2f);
        e.Graphics.DrawLine(pen, 0, Height - 1, Width, Height - 1);
    }
}

/// <summary>Owns the top-docked Read-Only banner Custom Task Pane. Call on Excel's macro thread.</summary>
public static class ReadOnlyBannerManager
{
    private const int BannerHeight = 36;

    private static readonly List<CustomTaskPane> _panes = new();
    private static readonly object _gate = new();

    public static void ShowForActiveWorkbook(string moduleName, string username)
    {
        try
        {
            lock (_gate)
            {
                // One banner per session is enough; refresh text if already present.
                foreach (var existing in _panes.ToList())
                {
                    try
                    {
                        if (existing.ContentControl is ReadOnlyBannerControl c && !c.IsDisposed)
                        {
                            c.Configure(moduleName, username);
                            existing.Visible = true;
                            return;
                        }
                    }
                    catch { _panes.Remove(existing); }
                }

                CustomTaskPane pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(ReadOnlyBannerControl), "Read-Only Mode");
                pane.DockPositionRestrict = MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange;
                pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionTop;
                try { pane.Height = BannerHeight; } catch { }
                ((ReadOnlyBannerControl)pane.ContentControl).Configure(moduleName, username);
                pane.Visible = true;
                _panes.Add(pane);
            }
            AppLogger.Info($"[{moduleName}] Read-Only banner shown.");
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[{moduleName}] Could not show Read-Only banner: {ex.Message}");
        }
    }

    public static void CloseAll()
    {
        lock (_gate)
        {
            foreach (var pane in _panes)
            {
                try { pane.Visible = false; } catch { }
                try { pane.Delete(); } catch { }
            }
            _panes.Clear();
        }
    }
}
