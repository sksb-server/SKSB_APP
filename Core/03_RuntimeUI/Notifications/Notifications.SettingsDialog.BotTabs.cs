namespace SKSB_App.Core.RuntimeUI.Notifications;

using System.Globalization;
using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Integration.Notifications;
using SKSB_App.Core.Localization;

/// <summary>Telegram Defaults + Custom Rules tabs. These persist immediately on their own buttons (independent of Desktop Save/Cancel).</summary>
public sealed partial class NotificationSettingsDialog
{
    private static readonly Color AmberBg = Color.FromArgb(0xFF, 0xFB, 0xEB);
    private static readonly Color AmberText = Color.FromArgb(0xB4, 0x53, 0x09);
    private static readonly Color GreenBg = Color.FromArgb(0xDC, 0xFC, 0xE7);
    private static readonly Color GreenText = Color.FromArgb(0x16, 0x65, 0x34);

    private long? _staffId;
    private BotTelegramLinkStatus _link = new();
    private readonly Label _tgBanner = new() { Dock = DockStyle.Top, Height = 30, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(10, 0, 0, 0) };
    private readonly Label _tgStatus = new() { AutoSize = true, ForeColor = Muted };
    private readonly Dictionary<string, (CheckBox En, TextBox Time, TextBox Delay, Label Snooze)> _tgRows = new();
    private Button _btnTgSave = null!, _btnTgReset = null!;

    private readonly Label _ruBanner = new() { Dock = DockStyle.Top, Height = 30, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(10, 0, 0, 0) };
    private readonly Label _ruQuota = new() { AutoSize = true, ForeColor = Muted };
    private readonly DataGridView _grid = new();
    private readonly List<Button> _filterBtns = new();
    private Button _btnNew = null!, _btnEdit = null!, _btnCancelRule = null!, _btnRefresh = null!;
    private string _ruleFilter = "active";
    private List<BotNotificationRule> _rules = new();
    private int _activeCount;

    private static Button Btn(string text, bool primary = false)
    {
        var b = new Button
        {
            Text = text, AutoSize = true, MinimumSize = new Size(84, 28), FlatStyle = FlatStyle.Flat, UseVisualStyleBackColor = false,
            BackColor = primary ? Indigo : Color.White, ForeColor = primary ? Color.White : HeadText, Margin = new Padding(0, 0, 8, 0), Padding = new Padding(6, 0, 6, 0)
        };
        b.FlatAppearance.BorderColor = primary ? Indigo : CardBorder;
        return b;
    }

    private static void Banner(Label l, string text, bool ok)
    {
        l.Text = text;
        l.BackColor = ok ? GreenBg : AmberBg;
        l.ForeColor = ok ? GreenText : AmberText;
    }

    // =========================================================================
    // TELEGRAM DEFAULTS
    // =========================================================================
    private void BuildTelegramTab(TabPage page)
    {
        var grid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 5, Padding = new Padding(8), BackColor = Color.White };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
        string[] heads = { "notifications.telegram.colCategory", "notifications.telegram.colTime", "notifications.telegram.colDelay", "notifications.telegram.colSnooze", "" };
        for (int i = 0; i < 4; i++)
            grid.Controls.Add(new Label { Text = Loc.T(heads[i]), AutoSize = true, ForeColor = Muted, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), Margin = new Padding(3, 0, 3, 6) }, i, 0);
        grid.Controls.Add(new Label { AutoSize = true }, 4, 0);
        int row = 1;
        foreach (var cat in BotRulesRepository.BotPrefCategories)
        {
            var en = new CheckBox { Text = Loc.T("notifications.telegram.cat." + cat), AutoSize = true, Checked = true, Margin = new Padding(3, 6, 3, 6) };
            var time = new TextBox { Width = 70, MaxLength = 5, PlaceholderText = "HH:mm" };
            var delay = new TextBox { Width = 70, MaxLength = 4, PlaceholderText = "min" };
            var snooze = new Label { AutoSize = true, ForeColor = Muted, Margin = new Padding(3, 8, 3, 3) };
            grid.Controls.Add(en, 0, row);
            grid.Controls.Add(time, 1, row);
            grid.Controls.Add(delay, 2, row);
            grid.Controls.Add(snooze, 3, row);
            _tgRows[cat] = (en, time, delay, snooze);
            row++;
        }

        var btns = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 44, Padding = new Padding(0, 8, 0, 0), BackColor = PageBg };
        _btnTgSave = Btn(Loc.T("notifications.telegram.save"), primary: true);
        _btnTgReset = Btn(Loc.T("notifications.telegram.reset"));
        _btnTgSave.Click += (_, _) => SaveTelegramPrefs();
        _btnTgReset.Click += (_, _) => ResetTelegramPrefs();
        btns.Controls.AddRange(new Control[] { _btnTgSave, _btnTgReset, _tgStatus });
        _tgStatus.Margin = new Padding(8, 7, 0, 0);

        page.Controls.Add(btns);
        page.Controls.Add(grid);
        page.Controls.Add(_tgBanner);
        Banner(_tgBanner, Loc.T("notifications.rules.loading"), false);
        SetTelegramEnabled(false);
    }

    private void SetTelegramEnabled(bool on)
    {
        foreach (var r in _tgRows.Values) { r.En.Enabled = on; r.Time.Enabled = on; r.Delay.Enabled = on; }
        _btnTgSave.Enabled = on;
        _btnTgReset.Enabled = on;
    }

    private void ApplyPrefs(List<BotNotificationPref> prefs)
    {
        foreach (var p in prefs)
        {
            if (!_tgRows.TryGetValue(p.Category, out var r)) continue;
            r.En.Checked = p.Enabled;
            r.Time.Text = p.CustomTime;
            r.Delay.Text = p.DelayMinutes?.ToString(CultureInfo.InvariantCulture) ?? "";
            r.Snooze.Text = p.SnoozeUntil is { } s && s > DateTime.Now ? "💤 " + s.ToString("MM-dd HH:mm") : p.SkipDate is { } k ? "⏭ " + k.ToString("yyyy-MM-dd") : "—";
        }
    }

    private void SaveTelegramPrefs()
    {
        if (_staffId is not > 0) return;
        var prefs = new List<BotNotificationPref>();
        foreach (var (cat, r) in _tgRows)
        {
            int? delay = null;
            if (!string.IsNullOrWhiteSpace(r.Delay.Text))
            {
                if (!int.TryParse(r.Delay.Text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var d)) { _tgStatus.ForeColor = Color.Firebrick; _tgStatus.Text = Loc.T("notifications.telegram.errDelay"); return; }
                delay = d;
            }
            prefs.Add(new BotNotificationPref { Category = cat, Enabled = r.En.Checked, CustomTime = r.Time.Text.Trim(), DelayMinutes = delay });
        }
        long sid = _staffId.Value;
        _btnTgSave.Enabled = false;
        Task.Run(() => BotRulesRepository.SavePrefs(sid, prefs)).ContinueWith(t => OnUi(() =>
        {
            _btnTgSave.Enabled = true;
            var (ok, err) = t.IsFaulted ? (false, t.Exception?.GetBaseException().Message ?? "") : t.Result;
            _tgStatus.ForeColor = ok ? GreenText : Color.Firebrick;
            _tgStatus.Text = ok ? Loc.T("notifications.telegram.saved") : Loc.T("notifications.telegram.errSave") + " " + err;
        }));
    }

    private void ResetTelegramPrefs()
    {
        if (_staffId is not > 0) return;
        long sid = _staffId.Value;
        Task.Run(() =>
        {
            var res = BotRulesRepository.ResetPrefs(sid);
            return (res, prefs: res.Ok ? BotRulesRepository.LoadPrefs(sid) : null);
        }).ContinueWith(t => OnUi(() =>
        {
            if (t.IsFaulted || !t.Result.res.Ok) { _tgStatus.ForeColor = Color.Firebrick; _tgStatus.Text = Loc.T("notifications.telegram.errSave"); return; }
            if (t.Result.prefs != null) ApplyPrefs(t.Result.prefs);
            _tgStatus.ForeColor = GreenText;
            _tgStatus.Text = Loc.T("notifications.telegram.resetDone");
        }));
    }

    // =========================================================================
    // CUSTOM RULES
    // =========================================================================
    private void BuildRulesTab(TabPage page)
    {
        _grid.Dock = DockStyle.Fill;
        _grid.ReadOnly = true;
        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToDeleteRows = false;
        _grid.AllowUserToResizeRows = false;
        _grid.RowHeadersVisible = false;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.MultiSelect = false;
        _grid.BackgroundColor = Color.White;
        _grid.BorderStyle = BorderStyle.FixedSingle;
        _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        _grid.EnableHeadersVisualStyles = false;
        _grid.ColumnHeadersDefaultCellStyle.BackColor = PageBg;
        _grid.ColumnHeadersDefaultCellStyle.ForeColor = HeadText;
        _grid.Columns.Add("label", Loc.T("notifications.rules.colLabel"));
        _grid.Columns.Add("type", Loc.T("notifications.rules.colType"));
        _grid.Columns.Add("trigger", Loc.T("notifications.rules.colTrigger"));
        _grid.Columns.Add("expires", Loc.T("notifications.rules.colExpires"));
        _grid.Columns.Add("status", Loc.T("notifications.rules.colStatus"));
        _grid.Columns[0].FillWeight = 30; _grid.Columns[1].FillWeight = 22; _grid.Columns[2].FillWeight = 24; _grid.Columns[3].FillWeight = 14; _grid.Columns[4].FillWeight = 10;
        _grid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0) EditSelectedRule(); };
        _grid.SelectionChanged += (_, _) => UpdateRuleButtons();

        var top = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 36, Padding = new Padding(0, 4, 0, 0), BackColor = PageBg };
        foreach (var (key, textKey) in new[] { ("active", "notifications.rules.filterActive"), ("triggered", "notifications.rules.filterTriggered"), ("all", "notifications.rules.filterAll") })
        {
            var b = Btn(Loc.T(textKey));
            b.MinimumSize = new Size(70, 26);
            b.Tag = key;
            b.Click += (_, _) => { _ruleFilter = key; StyleFilters(); RefreshRulesAsync(); };
            _filterBtns.Add(b);
            top.Controls.Add(b);
        }
        top.Controls.Add(_ruQuota);
        _ruQuota.Margin = new Padding(8, 7, 0, 0);

        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, Padding = new Padding(0, 8, 0, 0), BackColor = PageBg };
        _btnNew = Btn(Loc.T("notifications.rules.btnNew"), primary: true);
        _btnEdit = Btn(Loc.T("notifications.rules.btnEdit"));
        _btnCancelRule = Btn(Loc.T("notifications.rules.btnCancelRule"));
        _btnRefresh = Btn(Loc.T("notifications.rules.btnRefresh"));
        _btnNew.Click += (_, _) => NewRule();
        _btnEdit.Click += (_, _) => EditSelectedRule();
        _btnCancelRule.Click += (_, _) => CancelSelectedRule();
        _btnRefresh.Click += (_, _) => RefreshRulesAsync();
        bottom.Controls.AddRange(new Control[] { _btnNew, _btnEdit, _btnCancelRule, _btnRefresh });

        page.Controls.Add(_grid);
        page.Controls.Add(bottom);
        page.Controls.Add(top);
        page.Controls.Add(_ruBanner);
        Banner(_ruBanner, Loc.T("notifications.rules.loading"), false);
        StyleFilters();
        UpdateRuleButtons();
    }

    private void StyleFilters()
    {
        foreach (var b in _filterBtns)
        {
            bool on = (string?)b.Tag == _ruleFilter;
            b.BackColor = on ? Indigo : Color.White;
            b.ForeColor = on ? Color.White : HeadText;
            b.FlatAppearance.BorderColor = on ? Indigo : CardBorder;
        }
    }

    private BotNotificationRule? Selected => _grid.CurrentRow is { Index: >= 0 } r && r.Index < _rules.Count ? _rules[r.Index] : null;

    private void UpdateRuleButtons()
    {
        bool canUse = _link.HasStaffId;
        _btnNew.Enabled = canUse && _activeCount < BotRulesRepository.MaxActiveRules;
        var sel = Selected;
        bool active = sel?.Status == "active";
        _btnEdit.Enabled = canUse && active;
        _btnCancelRule.Enabled = canUse && active;
        _btnRefresh.Enabled = canUse;
    }

    private void RenderRules()
    {
        _grid.Rows.Clear();
        foreach (var r in _rules)
            _grid.Rows.Add(r.Label, Loc.T("notifications.rules.type." + r.RuleType), r.FormatSummary(),
                r.ExpiresAt?.ToLocalTime().ToString("yyyy-MM-dd") ?? "—", r.Status);
        _ruQuota.Text = Loc.T("notifications.rules.quota", _activeCount, BotRulesRepository.MaxActiveRules);
        UpdateRuleButtons();
    }

    private void OnUi(Action a)
    {
        if (IsDisposed || !IsHandleCreated) return;
        try { BeginInvoke(a); } catch (InvalidOperationException) { }
    }

    private void LoadBotDataAsync()
    {
        _staffId = AuthContext.CurrentSession?.StaffId;
        Task.Run(() =>
        {
            try
            {
                var link = BotRulesRepository.GetLinkStatus(_staffId);
                List<BotNotificationPref>? prefs = null;
                List<BotNotificationRule>? rules = null;
                int active = 0;
                if (link.HasStaffId)
                {
                    prefs = BotRulesRepository.LoadPrefs(link.StaffId!.Value);
                    rules = BotRulesRepository.LoadRules(link.StaffId.Value, _ruleFilter);
                    active = BotRulesRepository.CountActiveRules(link.StaffId.Value);
                }
                return (link, prefs, rules, active, err: (string?)null);
            }
            catch (Exception ex) { return (new BotTelegramLinkStatus(), null, null, 0, ex.Message); }
        }).ContinueWith(t => OnUi(() =>
        {
            var (link, prefs, rules, active, err) = t.IsFaulted ? (new BotTelegramLinkStatus(), null, null, 0, t.Exception?.GetBaseException().Message) : t.Result;
            _link = link;
            _activeCount = active;
            string status = !link.HasStaffId ? Loc.T("notifications.rules.noStaff")
                : link.IsLinked ? Loc.T("notifications.rules.linked") : Loc.T("notifications.rules.notLinked");
            string hint = err != null ? Loc.T("notifications.rules.errLoad")
                : !link.HasStaffId ? Loc.T("notifications.telegram.noStaffHint")
                : link.IsLinked ? Loc.T("notifications.telegram.linkedHint") : Loc.T("notifications.telegram.unlinkedHint");
            Banner(_tgBanner, status + " — " + hint, link.IsLinked && err == null);
            Banner(_ruBanner, status + (link.IsLinked ? "" : " — " + Loc.T("notifications.rules.notLinkedNotice")), link.IsLinked && err == null);
            if (prefs != null) ApplyPrefs(prefs);
            SetTelegramEnabled(link.HasStaffId && err == null);
            if (rules != null) _rules = rules;
            RenderRules();
        }));
    }

    private void RefreshRulesAsync()
    {
        if (_staffId is not > 0) return;
        long sid = _staffId.Value;
        string filter = _ruleFilter;
        Task.Run(() => (BotRulesRepository.LoadRules(sid, filter), BotRulesRepository.CountActiveRules(sid)))
            .ContinueWith(t => OnUi(() =>
            {
                if (t.IsFaulted) { Banner(_ruBanner, Loc.T("notifications.rules.errLoad"), false); return; }
                _rules = t.Result.Item1;
                _activeCount = t.Result.Item2;
                RenderRules();
            }));
    }

    private void NewRule()
    {
        if (_staffId is not > 0) return;
        long sid = _staffId.Value;
        using var dlg = new BotRuleEditorDialog(BotRulesRepository.AllowedRuleTypes(), null, BotRulesRepository.LoadActiveProjects(), BotRulesRepository.LoadStaffNames());
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var res = BotRulesRepository.CreateRule(sid, dlg.RuleType, dlg.RuleLabel, dlg.ParamValues);
        if (!res.Ok) ShowRuleError(res.Error);
        RefreshRulesAsync();
    }

    private void EditSelectedRule()
    {
        var sel = Selected;
        if (_staffId is not > 0 || sel == null || sel.Status != "active") return;
        long sid = _staffId.Value;
        using var dlg = new BotRuleEditorDialog(new[] { sel.RuleType }, sel, BotRulesRepository.LoadActiveProjects(), BotRulesRepository.LoadStaffNames());
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var res = BotRulesRepository.UpdateRule(sid, sel.RuleId, dlg.RuleLabel, dlg.ParamValues);
        if (!res.Ok) ShowRuleError(res.Error);
        RefreshRulesAsync();
    }

    private void CancelSelectedRule()
    {
        var sel = Selected;
        if (_staffId is not > 0 || sel == null || sel.Status != "active") return;
        if (MessageBox.Show(this, Loc.T("notifications.rules.confirmCancel", sel.Label), Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        var res = BotRulesRepository.CancelRule(_staffId.Value, sel.RuleId);
        if (!res.Ok) ShowRuleError(res.Error);
        RefreshRulesAsync();
    }

    private void ShowRuleError(string code)
    {
        string msg = code switch
        {
            "quota" => Loc.T("notifications.rules.errQuota", BotRulesRepository.MaxActiveRules),
            "permission" => Loc.T("notifications.rules.errPermission"),
            "notfound" => Loc.T("notifications.rules.errNotFound"),
            _ => Loc.T("notifications.rules.errSave") + " (" + code + ")"
        };
        MessageBox.Show(this, msg, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }
}
