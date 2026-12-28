namespace SKSB_App.StaffManager;

using System.Text;
using System.Threading;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Localization;
using SKSB_App.Core.RuntimeUI.DropDown;
using SKSB_App.Core.RuntimeUI.Progress;
using SKSB_App.Core.ThumbprintSync;
using SKSB_App.Core.Types;

/// <summary>
/// "Sync Staff Names to Thumbprint": fast deterministic DB-staff-first mapping of Staff IDs to terminal UIDs with a
/// two-tab bidirectional mapping dialog (By Active Staff / All Terminal UIDs). Nothing is hidden by default.
/// Collision-safe 2-phase writes are done by ZkBridge.
/// </summary>
internal static class TerminalSync
{
    // =========================================================================
    // 1. TYPES & HELPERS
    // =========================================================================
    private const int MaxNameLen = 23;

    private sealed record StaffInfo(int Id, string Short, string Full, string Dept, bool Active, string NShort, string NFull, string Target);
    private sealed record ComboItem(int Key, string Text);

    private static string SafeName(string? s)
    {
        if (string.IsNullOrWhiteSpace(s)) return string.Empty;
        var sb = new StringBuilder(s.Length);
        foreach (char c in s) if (c >= 32 && c < 127) sb.Append(c);
        string n = sb.ToString().Trim();
        return n.Length > MaxNameLen ? n[..MaxNameLen].TrimEnd() : n;
    }

    private static string Norm(string? s)
    {
        if (string.IsNullOrEmpty(s)) return string.Empty;
        var sb = new StringBuilder(s.Length);
        foreach (char c in s) if (char.IsLetterOrDigit(c)) sb.Append(char.ToLowerInvariant(c));
        return sb.ToString();
    }

    // =========================================================================
    // 2. ENTRY POINT
    // =========================================================================
    private static int _isRunning;

    public static void Run()
    {
        if (Interlocked.Exchange(ref _isRunning, 1) != 0) return;
        string title = Loc.T("staff.pushTerminal.title");

        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            AppLogger.Info("[TerminalSync] Starting terminal sync...");
            IntPtr excelHwnd = IntPtr.Zero;
            try { excelHwnd = Arrow.GetExcelHwnd(ExcelDnaUtil.Application); } catch { }

            IDisposable? overlay = null;
            try
            {
                overlay = LoadingOverlay.BeginScope(title, "Reading users from thumbprint terminal...", DeviceSyncManager.DefaultIp, ownerHwnd: excelHwnd, recordTiming: false);
            }
            catch (Exception ex) { AppLogger.Warn($"[TerminalSync] Overlay failed: {ex.Message}"); }

            List<StaffInfo> roster;
            try
            {
                var (staffs, _, _) = SheetMapper.ExtractStaffRecordsWithDiagnostics();
                roster = new List<StaffInfo>();
                var seen = new HashSet<int>();
                foreach (var s in staffs ?? new List<StaffRecord>())
                {
                    if (s.StaffID <= 0 || s.StaffID > 899999 || !seen.Add((int)s.StaffID)) continue;
                    string full = (s.StaffDetails?.StaffName ?? string.Empty).Trim();
                    string shortN = (s.StaffDetails?.StaffShortName ?? string.Empty).Trim();
                    string target = SafeName(!string.IsNullOrWhiteSpace(shortN) ? shortN : full);
                    var status = s.StaffDetails?.ContractStatus ?? ContractStatus.Active;
                    roster.Add(new StaffInfo((int)s.StaffID, shortN, full, s.StaffDetails?.Department ?? "",
                        status == ContractStatus.Active, Norm(shortN), Norm(full), target));
                }
            }
            catch (Exception ex)
            {
                AppLogger.Error("Failed to read staff records for terminal push", ex);
                overlay?.Dispose(); overlay = null;
                Interlocked.Exchange(ref _isRunning, 0);
                MessageBox.Show(Loc.T("staff.pushTerminal.readFailed", ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            Task.Run(async () =>
            {
                try
                {
                    var terminalUsers = await DeviceSyncManager.FetchTerminalUsersAsync();

                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        overlay?.Dispose(); overlay = null;
                        try
                        {
                            var updates = ShowMapDialog(title, roster, terminalUsers, excelHwnd);
                            if (updates == null || updates.Count == 0)
                            {
                                Interlocked.Exchange(ref _isRunning, 0);
                                return;
                            }
                            IDisposable? pushOverlay = null;
                            try { pushOverlay = LoadingOverlay.BeginScope(title, "Pushing updates to thumbprint terminal...", $"{updates.Count} user(s)", ownerHwnd: excelHwnd, recordTiming: false); }
                            catch (Exception oex) { AppLogger.Warn($"[TerminalSync] Push overlay failed: {oex.Message}"); }
                            Task.Run(async () =>
                            {
                                try
                                {
                                    int updated = await DeviceSyncManager.ApplyTerminalUsersAsync(updates);
                                    ExcelAsyncUtil.QueueAsMacro(() =>
                                    {
                                        pushOverlay?.Dispose(); pushOverlay = null;
                                        Interlocked.Exchange(ref _isRunning, 0);
                                        MessageBox.Show(Loc.T("staff.pushTerminal.updated", updated), title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    });
                                }
                                catch (Exception ex)
                                {
                                    AppLogger.Error("Terminal push failed", ex);
                                    ExcelAsyncUtil.QueueAsMacro(() =>
                                    {
                                        pushOverlay?.Dispose(); pushOverlay = null;
                                        Interlocked.Exchange(ref _isRunning, 0);
                                        MessageBox.Show(Loc.T("staff.pushTerminal.pushFailed", ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    });
                                }
                            });
                        }
                        catch (Exception ex)
                        {
                            AppLogger.Error("Terminal sync dialog failed", ex);
                            Interlocked.Exchange(ref _isRunning, 0);
                            MessageBox.Show(Loc.T("staff.pushTerminal.pushFailed", ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    });
                }
                catch (Exception ex)
                {
                    AppLogger.Error("Terminal fetch failed", ex);
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        overlay?.Dispose(); overlay = null;
                        Interlocked.Exchange(ref _isRunning, 0);
                        MessageBox.Show(Loc.T("staff.pushTerminal.fetchFailed", ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    });
                }
            });
        });
    }

    private static List<TerminalUserUpdate>? ShowMapDialog(string title, List<StaffInfo> roster, List<TerminalUser> users, IntPtr excelHwnd)
    {
        using var form = new MapForm(title, roster, users);
        DialogResult dr;
        if (excelHwnd != IntPtr.Zero)
        {
            var owner = new NativeWindow();
            owner.AssignHandle(excelHwnd);
            try { dr = form.ShowDialog(owner); }
            finally { owner.ReleaseHandle(); }
        }
        else
        {
            form.TopMost = true;
            dr = form.ShowDialog();
        }
        return dr == DialogResult.OK ? form.Result : null;
    }

    // =========================================================================
    // 3. MAPPING DIALOG (two tabs sharing one 1-to-1 model)
    // =========================================================================
    private enum Kind { None, Synced, UpdateNeeded, IdMismatch }
    private sealed record Eval(Kind Kind, string Now, string Will, bool Changed);

    private sealed class MapForm : Form
    {
        private static readonly Color GreenRow = Color.FromArgb(232, 245, 233);
        private static readonly Color BlueRow = Color.FromArgb(227, 240, 253);
        private static readonly Color GrayRow = Color.FromArgb(240, 240, 240);
        private static readonly Color MutedGreen = Color.FromArgb(90, 130, 95);
        private static readonly Comparer<object> Cmp = Comparer<object>.Create((a, b) =>
            a is int x && b is int y ? x.CompareTo(y) : string.Compare(a?.ToString(), b?.ToString(), StringComparison.CurrentCultureIgnoreCase));

        private readonly List<StaffInfo> _active;
        private readonly Dictionary<int, StaffInfo> _byId = new();
        private readonly List<TerminalUser> _users;
        private readonly Dictionary<int, TerminalUser> _byUid = new();
        private readonly Dictionary<int, int> _staffToUid = new();
        private readonly Dictionary<int, int> _uidToStaff = new();
        private readonly Dictionary<int, bool> _apply = new();
        private readonly HashSet<int> _collide = new();
        private bool _syncingGrids;

        private readonly DataGridView _g1 = new();
        private readonly DataGridView _g2 = new();
        private readonly TextBox _search = new();
        private readonly ComboBox _filter = new();
        private readonly Label _summary = new();
        private readonly Label _queued = new();
        private readonly Button _push = new();
        private int _sort1 = -1, _sort2 = 1;
        private bool _asc1 = true, _asc2 = true;

        public List<TerminalUserUpdate>? Result { get; private set; }

        public MapForm(string title, List<StaffInfo> roster, List<TerminalUser> users)
        {
            foreach (var s in roster) _byId[s.Id] = s;
            _active = roster.Where(s => s.Active).OrderBy(s => s.Id).ToList();
            _users = users.OrderBy(u => u.Uid).ToList();
            foreach (var u in _users) _byUid.TryAdd(u.Uid, u);
            InitialMapping(roster);
            foreach (var uid in _uidToStaff.Keys) _apply[uid] = IsChanged(_byUid[uid], _byId[_uidToStaff[uid]]);

            BuildUi(title);
            Populate1();
            Populate2();
            RefreshAll(false);
        }

        // ---------------------------------------------------------------------
        // 3a. Model
        // ---------------------------------------------------------------------
        private void InitialMapping(List<StaffInfo> roster)
        {
            // Pass 1: exact EnrollNumber == StaffID (Active staff first).
            foreach (var s in roster.OrderBy(x => x.Active ? 0 : 1).ThenBy(x => x.Id))
            {
                var u = _users.FirstOrDefault(t => !_uidToStaff.ContainsKey(t.Uid) && int.TryParse((t.EnrollNumber ?? "").Trim(), out int id) && id == s.Id);
                if (u != null) { _staffToUid[s.Id] = u.Uid; _uidToStaff[u.Uid] = s.Id; }
            }
            // Pass 2: unambiguous normalized name match for remaining Active staff.
            var freeUsers = _users.Where(u => !_uidToStaff.ContainsKey(u.Uid)).Select(u => (u, n: Norm(u.Name))).Where(x => x.n.Length > 0).ToList();
            var freeStaff = _active.Where(s => !_staffToUid.ContainsKey(s.Id)).ToList();
            foreach (var s in freeStaff)
            {
                var cand = freeUsers.Where(x => !_uidToStaff.ContainsKey(x.u.Uid) && (x.n == s.NShort || x.n == s.NFull)).ToList();
                if (cand.Count != 1) continue;
                var u = cand[0].u;
                int rivals = freeStaff.Count(o => !_staffToUid.ContainsKey(o.Id) && (o.NShort == cand[0].n || o.NFull == cand[0].n));
                if (rivals != 1) continue;
                _staffToUid[s.Id] = u.Uid; _uidToStaff[u.Uid] = s.Id;
            }
        }

        private static string NewName(TerminalUser u, StaffInfo s) => s.Target.Length > 0 ? s.Target : (u.Name ?? "").Trim();

        private static bool IsChanged(TerminalUser u, StaffInfo s) =>
            (u.EnrollNumber ?? "").Trim() != s.Id.ToString() || (u.Name ?? "").Trim() != NewName(u, s);

        private Eval Evaluate(TerminalUser? u, StaffInfo? s)
        {
            if (u == null || s == null) return new Eval(Kind.None, "—", "", false);
            string curId = (u.EnrollNumber ?? "").Trim(), curName = (u.Name ?? "").Trim();
            string newId = s.Id.ToString(), newName = NewName(u, s);
            string now = $"ID {curId}  |  {curName}";
            if (curId == newId && curName == newName) return new Eval(Kind.Synced, now, "Already synced", false);
            string will = $"ID: {curId} → {newId}  |  Name: {curName} → {newName}";
            return new Eval(curId != newId ? Kind.IdMismatch : Kind.UpdateNeeded, now, will, true);
        }

        private bool Queued(int uid) =>
            _uidToStaff.TryGetValue(uid, out int sid) && _apply.GetValueOrDefault(uid) && IsChanged(_byUid[uid], _byId[sid]);

        private void SetMapping(int staffId, int uid)
        {
            if (_staffToUid.TryGetValue(staffId, out int old)) { _staffToUid.Remove(staffId); _uidToStaff.Remove(old); _apply.Remove(old); }
            if (uid == 0 || !_byUid.ContainsKey(uid)) return;
            if (_uidToStaff.TryGetValue(uid, out int prev)) _staffToUid.Remove(prev);
            _staffToUid[staffId] = uid;
            _uidToStaff[uid] = staffId;
            _apply[uid] = IsChanged(_byUid[uid], _byId[staffId]);
        }

        private void ComputeCollisions()
        {
            _collide.Clear();
            var final = _users.GroupBy(u => u.Uid).Select(g => g.First())
                .ToDictionary(u => u.Uid, u => Queued(u.Uid) ? _uidToStaff[u.Uid].ToString() : (u.EnrollNumber ?? "").Trim());
            foreach (var g in final.GroupBy(kv => kv.Value).Where(g => g.Count() > 1 && g.Any(kv => Queued(kv.Key))))
                foreach (var kv in g) _collide.Add(kv.Key);
        }

        // ---------------------------------------------------------------------
        // 3b. UI construction
        // ---------------------------------------------------------------------
        private void BuildUi(string title)
        {
            Text = title;
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(1220, 740);
            MinimumSize = new Size(960, 560);
            Font = new Font("Segoe UI", 9f);
            AutoScaleMode = AutoScaleMode.Dpi;
            ShowInTaskbar = false;

            var tabs = new TabControl { Dock = DockStyle.Fill };
            var t1 = new TabPage("By Active Staff (DB)");
            var t2 = new TabPage("All Terminal UIDs (Raw)");
            ConfigGrid(_g1); ConfigGrid(_g2);
            t1.Controls.Add(_g1); t2.Controls.Add(_g2);
            tabs.TabPages.Add(t1); tabs.TabPages.Add(t2);

            _g1.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Apply", FillWeight = 40 });
            _g1.Columns.Add(TextCol("Staff ID", 50));
            _g1.Columns.Add(TextCol("Staff Name (DB)", 150));
            _g1.Columns.Add(TextCol("Dept", 80));
            _g1.Columns.Add(new DataGridViewComboBoxColumn { HeaderText = "Mapped Terminal UID", FillWeight = 190, ValueType = typeof(int), FlatStyle = FlatStyle.Flat });
            _g1.Columns.Add(TextCol("Terminal Now", 120));
            _g1.Columns.Add(TextCol("Will Write", 190));
            _g1.Columns.Add(TextCol("Status", 80));

            _g2.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Apply", FillWeight = 40 });
            _g2.Columns.Add(TextCol("UID", 45));
            _g2.Columns.Add(TextCol("Role", 55));
            _g2.Columns.Add(TextCol("Terminal ID (Now)", 80));
            _g2.Columns.Add(TextCol("Terminal Name (Now)", 130));
            _g2.Columns.Add(new DataGridViewComboBoxColumn { HeaderText = "Assigned Active Staff (DB)", FillWeight = 200, ValueType = typeof(int), FlatStyle = FlatStyle.Flat });
            _g2.Columns.Add(TextCol("Will Write", 190));
            _g2.Columns.Add(TextCol("Status", 80));
            foreach (DataGridViewColumn c in _g1.Columns) { c.SortMode = DataGridViewColumnSortMode.Programmatic; if (c.Index is not (0 or 4)) c.ReadOnly = true; }
            foreach (DataGridViewColumn c in _g2.Columns) { c.SortMode = DataGridViewColumnSortMode.Programmatic; if (c.Index is not (0 or 5)) c.ReadOnly = true; }
            _g1.Columns[2].HeaderText = "Staff Name (DB)";
            _g1.Columns[1].HeaderText = "Staff ID";

            _g1.ColumnHeaderMouseClick += (_, e) =>
            {
                _asc1 = _sort1 == e.ColumnIndex ? !_asc1 : true; _sort1 = e.ColumnIndex;
                SetGlyph(_g1, _sort1, _asc1); Populate1();
            };
            _g2.ColumnHeaderMouseClick += (_, e) =>
            {
                _asc2 = _sort2 == e.ColumnIndex ? !_asc2 : true; _sort2 = e.ColumnIndex;
                SetGlyph(_g2, _sort2, _asc2); Populate2();
            };
            _g1.CellValueChanged += G1_CellValueChanged;
            _g2.CellValueChanged += G2_CellValueChanged;

            // Top: summary, banner, search + filter
            _summary.Dock = DockStyle.Top; _summary.Height = 26; _summary.TextAlign = ContentAlignment.MiddleLeft;
            _summary.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold); _summary.Padding = new Padding(8, 0, 0, 0);
            _summary.BackColor = Color.FromArgb(236, 242, 250);
            var banner = new Label
            {
                Dock = DockStyle.Top, Height = 30, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(8, 0, 0, 0),
                BackColor = Color.FromArgb(255, 243, 205), ForeColor = Color.FromArgb(120, 85, 0),
                Text = "⚠ Sync today's attendance first and run ID changes off-shift, so no open Check-In is split mid-day. Fingerprint templates, cards, PINs and roles are preserved."
            };
            var searchRow = new Panel { Dock = DockStyle.Top, Height = 38, Padding = new Padding(8, 6, 8, 4) };
            var lblSearch = new Label { Text = "Search:", AutoSize = true, Location = new Point(10, 11) };
            _search.SetBounds(65, 8, 300, 24);
            _search.PlaceholderText = "Staff ID, name, dept, UID, terminal ID or name";
            _search.TextChanged += (_, _) => { Populate1(); Populate2(); };
            var lblFilter = new Label { Text = "Filter:", AutoSize = true, Location = new Point(385, 11) };
            _filter.DropDownStyle = ComboBoxStyle.DropDownList;
            _filter.Items.AddRange(new object[] { "All (default)", "Needs update", "Unmapped only", "Already synced" });
            _filter.SelectedIndex = 0;
            _filter.SetBounds(435, 8, 170, 24);
            _filter.SelectedIndexChanged += (_, _) => { Populate1(); Populate2(); };
            searchRow.Controls.AddRange(new Control[] { lblSearch, _search, lblFilter, _filter });

            // Bottom: footer
            var footer = new Panel { Dock = DockStyle.Bottom, Height = 46, Padding = new Padding(8) };
            var btnCheck = new Button { Text = "Check All Changed", AutoSize = true, Location = new Point(10, 8) };
            var btnUncheck = new Button { Text = "Uncheck All", AutoSize = true, Location = new Point(150, 8) };
            _queued.AutoSize = true; _queued.Location = new Point(255, 13);
            var btnCancel = new Button { Text = "Cancel", Size = new Size(90, 30), Anchor = AnchorStyles.Top | AnchorStyles.Right, DialogResult = DialogResult.Cancel };
            _push.Text = "Push to Terminal"; _push.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            _push.Size = new Size(150, 30); _push.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            footer.Resize += (_, _) =>
            {
                btnCancel.Location = new Point(footer.ClientSize.Width - btnCancel.Width - 10, 8);
                _push.Location = new Point(btnCancel.Left - _push.Width - 8, 8);
            };
            btnCheck.Click += (_, _) =>
            {
                foreach (var uid in _uidToStaff.Keys.ToList()) _apply[uid] = IsChanged(_byUid[uid], _byId[_uidToStaff[uid]]);
                RefreshAll(false);
            };
            btnUncheck.Click += (_, _) => { _apply.Clear(); foreach (var uid in _uidToStaff.Keys) _apply[uid] = false; RefreshAll(false); };
            _push.Click += (_, _) => OnPush();
            footer.Controls.AddRange(new Control[] { btnCheck, btnUncheck, _queued, _push, btnCancel });
            CancelButton = btnCancel;

            Controls.Add(tabs);
            Controls.Add(footer);
            Controls.Add(searchRow);
            Controls.Add(banner);
            Controls.Add(_summary);
            footer.PerformLayout();
            footer.Width = ClientSize.Width;
            btnCancel.Location = new Point(ClientSize.Width - btnCancel.Width - 10, 8);
            _push.Location = new Point(btnCancel.Left - _push.Width - 8, 8);
        }

        private static DataGridViewTextBoxColumn TextCol(string header, float weight) =>
            new() { HeaderText = header.Trim(), FillWeight = weight };

        private static void SetGlyph(DataGridView g, int col, bool asc)
        {
            foreach (DataGridViewColumn c in g.Columns) c.HeaderCell.SortGlyphDirection = SortOrder.None;
            if (col >= 0) g.Columns[col].HeaderCell.SortGlyphDirection = asc ? SortOrder.Ascending : SortOrder.Descending;
        }

        private void ConfigGrid(DataGridView g)
        {
            g.Dock = DockStyle.Fill;
            g.AllowUserToAddRows = false; g.AllowUserToDeleteRows = false; g.AllowUserToResizeRows = false;
            g.RowHeadersVisible = false;
            g.BackgroundColor = Color.White; g.BorderStyle = BorderStyle.None;
            g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            g.SelectionMode = DataGridViewSelectionMode.CellSelect;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(220, 230, 245);
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            g.ColumnHeadersHeight = 30;
            g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            g.RowTemplate.Height = 26;
            g.DefaultCellStyle.Font = new Font("Segoe UI", 9f);
            g.DataError += (_, e) => { e.ThrowException = false; e.Cancel = false; };
            g.CurrentCellDirtyStateChanged += (_, _) =>
            {
                if (g.IsCurrentCellDirty) { try { g.CommitEdit(DataGridViewDataErrorContexts.Commit); } catch { } }
            };
        }

        // ---------------------------------------------------------------------
        // 3c. Populate / refresh
        // ---------------------------------------------------------------------
        private string DbName(StaffInfo s)
        {
            if (s.Full.Length == 0) return s.Short;
            return s.Short.Length > 0 && !string.Equals(s.Short, s.Full, StringComparison.OrdinalIgnoreCase) ? $"{s.Full} ({s.Short})" : s.Full;
        }

        private bool PassesFilter(bool mapped, bool changed) => _filter.SelectedIndex switch
        {
            1 => mapped && changed,
            2 => !mapped,
            3 => mapped && !changed,
            _ => true
        };

        private bool PassesSearch(params string?[] fields)
        {
            string q = _search.Text.Trim();
            if (q.Length == 0) return true;
            return fields.Any(f => f != null && f.Contains(q, StringComparison.OrdinalIgnoreCase));
        }

        private object Key1(int col, StaffInfo s)
        {
            _staffToUid.TryGetValue(s.Id, out int uid);
            var ev = Evaluate(uid != 0 ? _byUid[uid] : null, s);
            return col switch
            {
                0 => uid != 0 && _apply.GetValueOrDefault(uid) ? 0 : 1,
                1 => s.Id,
                2 => DbName(s),
                3 => s.Dept,
                4 => uid,
                5 => ev.Now,
                6 => ev.Kind == Kind.None ? "" : ev.Will,
                _ => Status1(ev.Kind)
            };
        }

        private object Key2(int col, TerminalUser u)
        {
            _uidToStaff.TryGetValue(u.Uid, out int sid);
            var ev = Evaluate(u, sid != 0 ? _byId[sid] : null);
            return col switch
            {
                0 => Queued(u.Uid) ? 0 : 1,
                1 => u.Uid,
                2 => u.Role,
                3 => (u.EnrollNumber ?? "").Trim().PadLeft(12, '0'),
                4 => u.Name ?? "",
                5 => sid,
                6 => sid == 0 ? "" : ev.Will,
                _ => Status2(ev.Kind)
            };
        }

        private static string Status1(Kind k) => k switch
        {
            Kind.Synced => "Synced", Kind.UpdateNeeded => "Update needed", Kind.IdMismatch => "ID mismatch", _ => "Not on terminal"
        };

        private static string Status2(Kind k) => k switch
        {
            Kind.Synced => "Synced", Kind.UpdateNeeded => "Update needed", Kind.IdMismatch => "ID mismatch", _ => "Unassigned"
        };

        private void Populate1()
        {
            if (_syncingGrids) return;
            _syncingGrids = true;
            try
            {
                int first = _g1.FirstDisplayedScrollingRowIndex;
                _g1.Rows.Clear();
                IEnumerable<StaffInfo> q = _active;
                if (_sort1 < 0) q = q.OrderBy(s => _staffToUid.ContainsKey(s.Id) ? 0 : 1).ThenBy(s => s.Id);
                else q = (_asc1 ? q.OrderBy(s => Key1(_sort1, s), Cmp) : q.OrderByDescending(s => Key1(_sort1, s), Cmp)).ThenBy(s => s.Id);
                foreach (var s in q)
                {
                    bool mapped = _staffToUid.TryGetValue(s.Id, out int uid);
                    bool changed = mapped && IsChanged(_byUid[uid], s);
                    var t = mapped ? _byUid[uid] : null;
                    if (!PassesFilter(mapped, changed)) continue;
                    if (!PassesSearch(s.Id.ToString(), s.Full, s.Short, s.Dept, mapped ? uid.ToString() : null, t?.EnrollNumber, t?.Name)) continue;
                    int i = _g1.Rows.Add();
                    _g1.Rows[i].Tag = s.Id;
                    Fill1(_g1.Rows[i], true);
                }
                if (first >= 0 && first < _g1.RowCount) { try { _g1.FirstDisplayedScrollingRowIndex = first; } catch { } }
            }
            finally { _syncingGrids = false; }
        }

        private void Populate2()
        {
            if (_syncingGrids) return;
            _syncingGrids = true;
            try
            {
                int first = _g2.FirstDisplayedScrollingRowIndex;
                _g2.Rows.Clear();
                IEnumerable<TerminalUser> q = (_asc2
                    ? _users.OrderBy(x => Key2(_sort2, x), Cmp)
                    : _users.OrderByDescending(x => Key2(_sort2, x), Cmp)).ThenBy(x => x.Uid);
                foreach (var u in q)
                {
                    bool mapped = _uidToStaff.TryGetValue(u.Uid, out int sid);
                    bool changed = mapped && IsChanged(u, _byId[sid]);
                    var s = mapped ? _byId[sid] : null;
                    if (!PassesFilter(mapped, changed)) continue;
                    if (!PassesSearch(u.Uid.ToString(), u.EnrollNumber, u.Name, s?.Id.ToString(), s?.Full, s?.Short, s?.Dept)) continue;
                    int i = _g2.Rows.Add();
                    _g2.Rows[i].Tag = u.Uid;
                    Fill2(_g2.Rows[i], true);
                }
                if (first >= 0 && first < _g2.RowCount) { try { _g2.FirstDisplayedScrollingRowIndex = first; } catch { } }
            }
            finally { _syncingGrids = false; }
        }

        private List<ComboItem> TerminalItems(int staffId)
        {
            var list = new List<ComboItem>(_users.Count + 1) { new(0, "(None — not on terminal)") };
            foreach (var u in _users)
            {
                string t = $"UID {u.Uid}  •  ID {(u.EnrollNumber ?? "").Trim()}  •  {(u.Name ?? "").Trim()}";
                if (_uidToStaff.TryGetValue(u.Uid, out int other) && other != staffId) t += $"  (→ #{other})";
                list.Add(new ComboItem(u.Uid, t));
            }
            return list;
        }

        private List<ComboItem> StaffItems(TerminalUser u)
        {
            var list = new List<ComboItem> { new(0, "(Unassigned — keep as-is)") };
            string enroll = (u.EnrollNumber ?? "").Trim();
            _uidToStaff.TryGetValue(u.Uid, out int cur);
            foreach (var s in _byId.Values.Where(s => s.Active || s.Id.ToString() == enroll || s.Id == cur).OrderBy(s => s.Id))
            {
                string t = $"{s.Id} — {DbName(s)}";
                if (!s.Active) t += "  [inactive]";
                if (_staffToUid.TryGetValue(s.Id, out int ou) && ou != u.Uid) t += $"  (→ UID {ou})";
                list.Add(new ComboItem(s.Id, t));
            }
            return list;
        }

        private static void SetCombo(DataGridViewCell cell, List<ComboItem>? items, int value)
        {
            var cc = (DataGridViewComboBoxCell)cell;
            if (items != null)
            {
                cc.DataSource = null;
                cc.DisplayMember = "Text"; cc.ValueMember = "Key";
                cc.DataSource = items;
            }
            cc.Value = value;
        }

        private void Fill1(DataGridViewRow row, bool rebuildCombo)
        {
            var s = _byId[(int)row.Tag!];
            bool mapped = _staffToUid.TryGetValue(s.Id, out int uid);
            var u = mapped ? _byUid[uid] : null;
            var ev = Evaluate(u, s);
            var c = row.Cells;
            c[0].Value = mapped && _apply.GetValueOrDefault(uid);
            c[0].ReadOnly = !mapped;
            c[1].Value = s.Id; c[2].Value = DbName(s); c[3].Value = s.Dept;
            SetCombo(c[4], rebuildCombo ? TerminalItems(s.Id) : null, mapped ? uid : 0);
            c[5].Value = ev.Now;
            c[6].Value = ev.Kind == Kind.None ? "—" : ev.Will;
            c[7].Value = Status1(ev.Kind);
            Style(row, ev, mapped && _collide.Contains(uid), mapped && Queued(uid));
        }

        private void Fill2(DataGridViewRow row, bool rebuildCombo)
        {
            var u = _byUid[(int)row.Tag!];
            bool mapped = _uidToStaff.TryGetValue(u.Uid, out int sid);
            var s = mapped ? _byId[sid] : null;
            var ev = Evaluate(u, s);
            var c = row.Cells;
            c[0].Value = mapped && _apply.GetValueOrDefault(u.Uid);
            c[0].ReadOnly = !mapped;
            c[1].Value = u.Uid;
            c[2].Value = u.Role == 0 ? "User" : "Admin";
            c[3].Value = (u.EnrollNumber ?? "").Trim();
            c[4].Value = (u.Name ?? "").Trim();
            SetCombo(c[5], rebuildCombo ? StaffItems(u) : null, mapped ? sid : 0);
            c[6].Value = ev.Kind == Kind.None ? "Keep as-is" : ev.Will;
            c[7].Value = Status2(ev.Kind);
            Style(row, ev, _collide.Contains(u.Uid), mapped && Queued(u.Uid));
        }

        private static void Style(DataGridViewRow row, Eval ev, bool collide, bool queued)
        {
            row.DefaultCellStyle.BackColor = ev.Kind switch
            {
                Kind.None => GrayRow,
                Kind.Synced => GreenRow,
                _ => queued ? BlueRow : Color.White
            };
            var will = row.Cells[6].Style;
            will.ForeColor = collide ? Color.Firebrick : ev.Kind == Kind.Synced ? MutedGreen : ev.Kind == Kind.None ? Color.Gray : Color.Black;
            will.Font = collide ? new Font("Segoe UI", 9f, FontStyle.Bold) : null;
            row.Cells[7].Style.ForeColor = collide ? Color.Firebrick : ev.Kind == Kind.Synced ? MutedGreen : ev.Kind == Kind.None ? Color.Gray : Color.Black;
        }

        private void RefreshAll(bool rebuildCombos)
        {
            try { _g1.EndEdit(); _g2.EndEdit(); } catch { }
            ComputeCollisions();
            _syncingGrids = true;
            try
            {
                foreach (DataGridViewRow r in _g1.Rows) Fill1(r, rebuildCombos);
                foreach (DataGridViewRow r in _g2.Rows) Fill2(r, rebuildCombos);
            }
            finally { _syncingGrids = false; }

            int mappedActive = _active.Count(s => _staffToUid.ContainsKey(s.Id));
            _summary.Text = $"Terminal: {DeviceSyncManager.DefaultIp}  |  Terminal UIDs returned: {_users.Count}  |  Active DB staff: {_active.Count}  |  Mapped: {mappedActive}  |  Unmapped staff: {_active.Count - mappedActive}  |  Unassigned UIDs: {_users.Count - _uidToStaff.Count}";
            int queued = _users.Count(u => Queued(u.Uid));
            _queued.Text = $"{queued} update(s) queued";
            _push.Enabled = queued > 0;
        }

        // ---------------------------------------------------------------------
        // 3d. Edits
        // ---------------------------------------------------------------------
        private void G1_CellValueChanged(object? sender, DataGridViewCellEventArgs e)
        {
            if (_syncingGrids || e.RowIndex < 0) return;
            var row = _g1.Rows[e.RowIndex];
            if (row.Tag is not int staffId) return;
            if (e.ColumnIndex == 0)
            {
                if (_staffToUid.TryGetValue(staffId, out int uid)) _apply[uid] = row.Cells[0].Value is true;
            }
            else if (e.ColumnIndex == 4) SetMapping(staffId, Convert.ToInt32(row.Cells[4].Value ?? 0));
            else return;
            bool combos = e.ColumnIndex == 4;
            BeginInvoke(new Action(() => RefreshAll(combos)));
        }

        private void G2_CellValueChanged(object? sender, DataGridViewCellEventArgs e)
        {
            if (_syncingGrids || e.RowIndex < 0) return;
            var row = _g2.Rows[e.RowIndex];
            if (row.Tag is not int uid) return;
            if (e.ColumnIndex == 0)
            {
                if (_uidToStaff.ContainsKey(uid)) _apply[uid] = row.Cells[0].Value is true;
            }
            else if (e.ColumnIndex == 5)
            {
                int sid = Convert.ToInt32(row.Cells[5].Value ?? 0);
                if (sid == 0) { if (_uidToStaff.TryGetValue(uid, out int cur)) SetMapping(cur, 0); }
                else SetMapping(sid, uid);
            }
            else return;
            bool combos = e.ColumnIndex == 5;
            BeginInvoke(new Action(() => RefreshAll(combos)));
        }

        private void OnPush()
        {
            try { _g1.EndEdit(); _g2.EndEdit(); } catch { }
            ComputeCollisions();
            if (_collide.Count > 0)
            {
                RefreshAll(false);
                MessageBox.Show(this, "Some target IDs collide with another terminal user that is not part of this push (shown in red). Check that user too, reassign it, or change the mapping.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var list = new List<TerminalUserUpdate>();
            foreach (var u in _users)
            {
                if (!Queued(u.Uid)) continue;
                var s = _byId[_uidToStaff[u.Uid]];
                list.Add(new TerminalUserUpdate(u.Uid, s.Id.ToString(), s.Target.Length > 0 ? s.Target : null));
            }
            if (list.Count == 0) return;
            Result = list;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
