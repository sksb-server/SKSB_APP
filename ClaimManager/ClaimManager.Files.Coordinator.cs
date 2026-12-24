namespace SKSB_App.ClaimManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.SheetMapper;

/// <summary>
/// Claim files for ClaimsTable (File Vault category <see cref="ProjectFileCategory.ClaimReceipt"/>): caches the server's
/// claim_files links per claim, queues local files for unsaved / offline rows and flushes them after 'Save to System'
/// (upload -> <see cref="ServerSyncCommands.AttachFilesToSavedClaim"/>).
/// </summary>
internal static class ClaimFilesCoordinator
{
    public const string ReceiptHeader = "Source";
    public const string LegacyReceiptHeader = "Receipt File";
    public const string LegacyClaimFilesHeader = "Claim Files";
    public const string PendingLabel = FileButtonCellStyler.PendingLabel;
    public const string AttachLabel = FileButtonCellStyler.AttachLabel;
    public const string SourceImport = "ClaimImport";
    public const string SourceManual = "Manual";

    internal const string ReceiptFileFilter =
        "Claim Files (PDF / Images)|*.pdf;*.jpg;*.jpeg;*.png;*.webp|PDF Files (*.pdf)|*.pdf|Image Files|*.jpg;*.jpeg;*.png;*.webp|All Files (*.*)|*.*";

    /// <summary>True for the "Claim Files" header or the legacy "Receipt File" header.</summary>
    internal static bool IsFileColumnHeader(string? header)
    {
        if (string.IsNullOrWhiteSpace(header)) return false;
        string n = TableMapper.NormalizeHeader(header);
        return string.Equals(n, TableMapper.NormalizeHeader(ReceiptHeader), StringComparison.OrdinalIgnoreCase)
            || string.Equals(n, TableMapper.NormalizeHeader(LegacyClaimFilesHeader), StringComparison.OrdinalIgnoreCase)
            || string.Equals(n, TableMapper.NormalizeHeader(LegacyReceiptHeader), StringComparison.OrdinalIgnoreCase);
    }

    // =========================================================================
    // 1. STATE
    // =========================================================================
    internal sealed record PendingClaimFile(string LocalPath, string DocType, string Source, string Signature, long ClaimId);
    internal sealed record PendingExistingFileLink(long FileId, string FileName, string DocType, string Signature);

    // Saved claims keyed by claim id (server links + pending files); unsaved claims keyed by row signature (pending files).
    private static readonly PendingFileListMap<long, ClaimFileLink, string, PendingClaimFile> _files = new();

    // _sync guards the queued existing-server-link list and the creation-only Source cache.
    private static readonly object _sync = new();
    private static readonly List<PendingExistingFileLink> _pendingExistingLinks = new();
    private static readonly Dictionary<long, string> _submittedVia = new();

    /// <summary>Row identity for a not-yet-saved claim (matched against the saved rows after the server assigns ids).</summary>
    internal static string SignatureOf(ClaimRecord c) => string.Join("|",
        c.ReceiptDate?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty,
        RowDelta.NormUpperKey(c.ProjectId),
        c.StaffId.ToString(CultureInfo.InvariantCulture),
        ServerSyncCommands.ResolveParentGlCode(c).ToUpperInvariant(),
        decimal.Round(c.Amount, 2).ToString("0.00", CultureInfo.InvariantCulture),
        RowDelta.NormUpperKey(c.ReceiptNo));

    // =========================================================================
    // 2. SERVER CACHE (claim file links + creation-only Source per claim id)
    // =========================================================================
    internal static void RememberServerRows(IEnumerable<ClaimRecord> serverRows)
    {
        foreach (var c in serverRows ?? Enumerable.Empty<ClaimRecord>())
        {
            if (c.ClaimId <= 0) continue;
            var files = c.AttachedFiles is { Count: > 0 }
                ? c.AttachedFiles.ToList()
                : c.ReceiptFileId is > 0
                    ? new List<ClaimFileLink> { new(c.ReceiptFileId.Value, c.ReceiptFileName ?? string.Empty) }
                    : new List<ClaimFileLink>();
            _files.RememberSavedRow(c.ClaimId, files);
            lock (_sync) _submittedVia[c.ClaimId] = ServerDispatcher.NormalizeClaimSource(c.SubmittedVia);
        }
    }

    /// <summary>Server-linked files of a saved claim (empty when none).</summary>
    internal static IReadOnlyList<ClaimFileLink> GetServerFiles(long claimId)
        => claimId > 0 ? _files.GetServerItems(claimId) : new List<ClaimFileLink>();

    /// <summary>First server file (id, name) for a saved claim; (null, "") when none.</summary>
    internal static (long? FileId, string FileName) GetServerReceipt(long claimId)
    {
        var first = GetServerFiles(claimId).FirstOrDefault();
        return first == null ? (null, string.Empty) : (first.FileId, first.FileName);
    }

    /// <summary>
    /// Restores fields the sheet / offline snapshot cannot carry ([JsonIgnore] file links) or must not change
    /// (Source is set once on insert).
    /// </summary>
    internal static void RestoreServerFields(ClaimRecord c)
    {
        string? via = null;
        if (c.ClaimId > 0 && _files.IsSavedRow(c.ClaimId))
        {
            lock (_sync) _submittedVia.TryGetValue(c.ClaimId, out via);
        }

        if (via != null)
        {
            var files = _files.GetServerItems(c.ClaimId);
            if (files.Count > 0)
            {
                c.AttachedFiles = files;
                c.ReceiptFileId = files[0].FileId;
                c.ReceiptFileName = files[0].FileName;
            }
            c.SubmittedVia = via;
        }
        else
        {
            c.SubmittedVia = ServerDispatcher.NormalizeClaimSource(c.SubmittedVia);
        }
    }

    /// <summary>True for "◷ Pending Upload", "◷ Pending (n)" or the legacy "Pending Upload", case-insensitive.</summary>
    public static bool IsPendingLabel(string? text) => FileButtonCellStyler.IsPendingLabel(text);

    /// <summary>"Claim Files" cell text (see requirements): file name / count, pending counts, attach label or "".</summary>
    internal static string DisplayFor(ClaimRecord c)
    {
        var files = c.ClaimId > 0 ? GetServerFiles(c.ClaimId) : new List<ClaimFileLink>();
        if (files.Count == 0 && c.AttachedFiles is { Count: > 0 }) files = c.AttachedFiles;
        if (files.Count == 0 && c.ReceiptFileId is > 0)
            files = new List<ClaimFileLink> { new(c.ReceiptFileId.Value, c.ReceiptFileName ?? string.Empty) };
        int s = files.Count;

        int p;
        if (c.ClaimId > 0) p = _files.CountForSaved(c.ClaimId);
        else
        {
            string sig = SignatureOf(c);
            p = _files.CountForNew(sig);
            lock (_sync) p += _pendingExistingLinks.Count(x => x.Signature == sig);
            if (p == 0 && IsPendingLabel(c.ReceiptFileDisplay) && _files.HasAnyPendingForNew) p = 1;
        }

        if (s == 1 && p == 0)
        {
            string name = files[0].FileName;
            return "▸ " + (string.IsNullOrWhiteSpace(name) ? $"File #{files[0].FileId}" : name);
        }
        if (s > 1 && p == 0) return "▸ " + s + " files";
        if (s == 0 && p > 0) return p == 1 ? PendingLabel : $"◷ Pending ({p})";
        if (s > 0 && p > 0) return $"{(s == 1 ? "▸ 1 file" : $"▸ {s} files")} (+{p} pending)";

        bool hasData = c.ClaimId > 0 || c.StaffId > 0 || c.Amount != 0m || !string.IsNullOrWhiteSpace(c.ProjectId)
                       || !string.IsNullOrWhiteSpace(c.ClaimType) || !string.IsNullOrWhiteSpace(c.Description);
        return hasData ? AttachLabel : string.Empty;
    }

    internal static FileButtonState ClassifyCellLabel(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return FileButtonState.Empty;
        if (IsPendingLabel(text)) return FileButtonState.Pending;
        string t = text.Trim();
        if (t.StartsWith("↑", StringComparison.Ordinal) || t.Equals("Attach", StringComparison.OrdinalIgnoreCase)) return FileButtonState.Upload;
        return FileButtonState.Preview;
    }

    /// <summary>Styles ClaimsTable["Claim Files"] (or legacy "Receipt File") as soft-tinted buttons (Excel macro thread).</summary>
    internal static void StyleReceiptColumn(dynamic ws, string tableName)
    {
        string header = ReceiptHeader;
        try
        {
            dynamic lo = ws.ListObjects[tableName];
            bool hasPrimary = false;
            string? legacy = null;
            foreach (dynamic col in lo.ListColumns)
            {
                string n = (Convert.ToString(col.Name) ?? string.Empty).Trim();
                if (string.Equals(n, ReceiptHeader, StringComparison.OrdinalIgnoreCase)) hasPrimary = true;
                else if (legacy == null && (string.Equals(n, LegacyClaimFilesHeader, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(n, LegacyReceiptHeader, StringComparison.OrdinalIgnoreCase))) legacy = n;
            }
            if (!hasPrimary && legacy != null) header = legacy;
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[ClaimFiles] Header probe failed: {ex.Message}");
        }

        using var _ = SheetOperations.Freeze();
        FileButtonCellStyler.StyleTableColumns(ws, tableName, new[] { header }, (Func<string, FileButtonState>)ClassifyCellLabel);
    }

    // =========================================================================
    // 3. QUEUE
    // =========================================================================
    /// <summary>Queues a file for a new (unsaved) ClaimsTable row; uploaded after 'Save to System'. Several files per row are kept.</summary>
    internal static void QueueForNewClaim(ClaimRecord claim, string localPath, string source, string docType = ClaimDocTypes.Receipt)
    {
        string sig = SignatureOf(claim);
        // Dedupe by local path within the same signature (re-adding updates the doc type only).
        _files.QueueForNew(sig, new PendingClaimFile(localPath, docType, source, sig, 0), p => SamePath(p, localPath));
        AppLogger.Info($"[ClaimFiles] Queued '{Path.GetFileName(localPath)}' ({docType}) for a new claim ({source}).");
        if (source == SourceImport && claim.ClaimId > 0)
        {
            string key = claim.ClaimId.ToString(System.Globalization.CultureInfo.InvariantCulture);
            SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.MarkRowSource("ClaimsTable", key,
                SKSB_App.Core.Types.Attributes.FileExtractors.ClaimImport, SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername);
            SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.RecordFile("ClaimsTable", key, "Receipt File", null,
                Path.GetFileName(localPath), SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername,
                SKSB_App.Core.Types.Attributes.FileExtractors.ClaimImport);
        }
    }

    /// <summary>Queues already-uploaded server files for a new (split) row; linked on save without re-uploading.</summary>
    internal static void QueueExistingFilesForNewClaim(ClaimRecord claim, IEnumerable<ClaimFileLink> links)
    {
        string sig = SignatureOf(claim);
        lock (_sync)
        {
            foreach (var l in links ?? Enumerable.Empty<ClaimFileLink>())
            {
                _pendingExistingLinks.RemoveAll(x => x.Signature == sig && x.FileId == l.FileId);
                _pendingExistingLinks.Add(new PendingExistingFileLink(l.FileId, l.FileName, l.DocType, sig));
            }
        }
        AppLogger.Info("[ClaimFiles] Queued existing server file link(s) for a new split claim.");
    }

    /// <summary>Re-keys pending local files of an unsaved row after its identity fields changed (split edits amount / GL).</summary>
    internal static void RekeyPendingForNewClaim(string oldSignature, ClaimRecord edited)
    {
        string sig = SignatureOf(edited);
        if (sig == oldSignature) return;
        _files.RekeyNew(oldSignature, sig, p => p with { Signature = sig });
        lock (_sync)
        {
            for (int i = 0; i < _pendingExistingLinks.Count; i++)
                if (_pendingExistingLinks[i].Signature == oldSignature) _pendingExistingLinks[i] = _pendingExistingLinks[i] with { Signature = sig };
        }
    }

    /// <summary>Queued existing server links of the unsaved row identified by <paramref name="signature"/>.</summary>
    internal static IReadOnlyList<ClaimFileLink> GetPendingExistingFor(string signature)
    {
        lock (_sync)
            return _pendingExistingLinks.Where(x => x.Signature == signature).Select(x => new ClaimFileLink(x.FileId, x.FileName, x.DocType)).ToList();
    }

    /// <summary>True when queued existing server file links match the unsaved row's signature.</summary>
    internal static bool HasPendingExistingLinks(ClaimRecord c)
    {
        string sig = SignatureOf(c);
        lock (_sync) return _pendingExistingLinks.Any(x => x.Signature == sig);
    }

    /// <summary>Queues a file for a saved claim (offline / attach before upload); several files per claim are kept.</summary>
    internal static void QueueForSavedClaim(long claimId, string localPath, string source, string docType = ClaimDocTypes.Receipt)
    {
        // Dedupe by local path within the same claim (re-adding updates the doc type only).
        _files.QueueForSaved(claimId, new PendingClaimFile(localPath, docType, source, string.Empty, claimId), p => SamePath(p, localPath));
        AppLogger.Info($"[ClaimFiles] Queued '{Path.GetFileName(localPath)}' ({docType}) for claim {claimId} ({source}).");
    }

    private static bool SamePath(PendingClaimFile p, string localPath)
        => string.Equals(p.LocalPath, localPath, StringComparison.OrdinalIgnoreCase);

    /// <summary>Pending (unsaved) files of a saved claim, or (claimId &lt;= 0) of the new row identified by <paramref name="signature"/>.</summary>
    internal static IReadOnlyList<PendingClaimFile> GetPendingFor(long claimId, string? signature = null)
        => claimId > 0 ? _files.GetPendingForSaved(claimId)
            : signature == null ? _files.GetAllPendingForNew() : _files.GetPendingForNew(signature);

    internal static bool RemovePending(long claimId, string localPath, string? signature = null)
    {
        if (claimId > 0) return _files.RemovePendingForSaved(claimId, p => SamePath(p, localPath));
        return signature == null
            ? _files.RemovePendingForNewAny(p => SamePath(p, localPath))
            : _files.RemovePendingForNew(signature, p => SamePath(p, localPath));
    }

    /// <summary>Changes the doc type of a pending file.</summary>
    internal static void SetPendingDocType(PendingClaimFile item, string docType)
        => _files.ReplacePendingItem(item, item with { DocType = docType });

    internal static bool HasPendingFor(long claimId)
        => claimId > 0 ? _files.HasPendingForSaved(claimId) : _files.HasAnyPendingForNew;

    internal static int PendingCount
    {
        get { lock (_sync) return _files.PendingCount + _pendingExistingLinks.Count; }
    }

    // =========================================================================
    // 4. FLUSH (after a successful save; Excel macro thread, no COM writes)
    // =========================================================================
    /// <summary>
    /// Uploads queued files whose claim now has a server id and links them to the claim. New-row files are
    /// matched by <see cref="SignatureOf"/> first, then (when unambiguous) by order among saved "Pending" rows.
    /// Returns the number of files linked (callers re-fetch claims when &gt; 0 to refresh the baseline).
    /// </summary>
    internal static int FlushPendingUploads(IEnumerable<ClaimRecord>? savedList) => FlushPendingUploadsCore(savedList, null);

    /// <summary>
    /// <see cref="FlushPendingUploads"/> returning the fresh server rows of every claim that had files linked
    /// (empty when nothing was uploaded), so callers can patch just those rows instead of re-fetching all claims.
    /// </summary>
    internal static List<ClaimRecord> FlushPendingUploadsAndReturnUpdated(IEnumerable<ClaimRecord>? savedList)
    {
        var updated = new List<ClaimRecord>();
        FlushPendingUploadsCore(savedList, updated);
        return updated;
    }

    /// <summary>Layer-2 provenance for imported claims whose id was unknown at queue time (ClaimId 0): stamps row source + receipt file once uploaded.</summary>
    private static void RecordImportProvenance(long claimId, List<(ClaimFileLink Link, PendingClaimFile Item)> uploaded)
    {
        try
        {
            var imp = uploaded.FirstOrDefault(u => u.Item.Source == SourceImport);
            if (imp.Link == null || claimId <= 0) return;
            string key = claimId.ToString(System.Globalization.CultureInfo.InvariantCulture);
            string user = SKSB_App.Core.Integration.Auth.AuthContext.ResolvedUsername;
            if (!SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.TryGetRow("ClaimsTable", key, out var row) || string.IsNullOrWhiteSpace(row.RowSource))
                SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.MarkRowSource("ClaimsTable", key,
                    SKSB_App.Core.Types.Attributes.FileExtractors.ClaimImport, user);
            if (!SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.TryGetField("ClaimsTable", key, "Receipt File", out _))
                SKSB_App.Core.WorkbookSave.Provenance.ProvenanceTracker.RecordFile("ClaimsTable", key, "Receipt File", imp.Link.FileId,
                    imp.Link.FileName, user, SKSB_App.Core.Types.Attributes.FileExtractors.ClaimImport);
        }
        catch (Exception ex) { AppLogger.Warn($"[ClaimFiles] Import provenance skipped: {ex.Message}"); }
    }

    private static int FlushPendingUploadsCore(IEnumerable<ClaimRecord>? savedList, List<ClaimRecord>? updated)
    {
        var snapshot = _files.SnapshotAll();
        int existingCount;
        lock (_sync) existingCount = _pendingExistingLinks.Count;
        if (snapshot.Count == 0 && existingCount == 0) return 0;
        if (ServerEnvironment.IsOffline) return 0;

        var saved = (savedList ?? Enumerable.Empty<ClaimRecord>()).Where(c => c.ClaimId > 0).ToList();
        var byId = saved.GroupBy(c => c.ClaimId).ToDictionary(g => g.Key, g => g.First());
        var used = new HashSet<long>();
        var work = new Dictionary<long, (ClaimRecord Claim, List<PendingClaimFile> Items)>();

        void Assign(ClaimRecord c, IEnumerable<PendingClaimFile> items)
        {
            if (!work.TryGetValue(c.ClaimId, out var w)) work[c.ClaimId] = w = (c, new List<PendingClaimFile>());
            w.Items.AddRange(items);
            used.Add(c.ClaimId);
        }

        // a. Saved-claim items (attach on an existing claim while offline).
        foreach (var g in snapshot.Where(p => p.ClaimId > 0).GroupBy(p => p.ClaimId))
            if (byId.TryGetValue(g.Key, out var c)) Assign(c, g);

        // b. New-row items: group by signature; exact signature match among saved rows still flagged pending (or any row without files).
        bool HasNoFiles(ClaimRecord c) => c.ReceiptFileId is not > 0 && c.AttachedFiles.Count == 0;
        bool IsCandidate(ClaimRecord c) => !used.Contains(c.ClaimId) && HasNoFiles(c) && IsPendingLabel(c.ReceiptFileDisplay);

        var unmatchedGroups = new List<List<PendingClaimFile>>();
        foreach (var g in snapshot.Where(p => p.ClaimId <= 0).GroupBy(p => p.Signature))
        {
            var items = g.ToList();
            var match = saved.FirstOrDefault(c => IsCandidate(c) && SignatureOf(c) == g.Key)
                        ?? saved.FirstOrDefault(c => !used.Contains(c.ClaimId) && SignatureOf(c) == g.Key);
            if (match != null) Assign(match, items);
            else unmatchedGroups.Add(items);
        }

        // c. Rows edited after queueing: pair by order only when the counts agree (otherwise keep queued).
        int unmatchedFiles = 0;
        if (unmatchedGroups.Count > 0)
        {
            var leftovers = saved.Where(IsCandidate).ToList();
            if (leftovers.Count == unmatchedGroups.Count)
            {
                for (int i = 0; i < unmatchedGroups.Count; i++) Assign(leftovers[i], unmatchedGroups[i]);
            }
            else
            {
                unmatchedFiles = unmatchedGroups.Sum(g => g.Count);
                AppLogger.Warn($"[ClaimFiles] {unmatchedFiles} queued file(s) could not be matched to a saved claim; kept pending.");
            }
        }

        int linked = 0;
        var failures = new List<string>();

        // d. Existing server files queued for split rows: link to the newly saved claims without re-uploading.
        List<PendingExistingFileLink> existing;
        lock (_sync) existing = _pendingExistingLinks.ToList();
        foreach (var g in existing.GroupBy(x => x.Signature))
        {
            var targets = saved.Where(c => SignatureOf(c) == g.Key && c.ReceiptFileId is not > 0 && c.AttachedFiles.Count == 0
                                           && GetServerFiles(c.ClaimId).Count == 0).ToList();
            if (targets.Count == 0) continue;
            var links = g.Select(x => new ClaimFileLink(x.FileId, x.FileName, x.DocType)).ToList();
            bool allOk = true;
            foreach (var t in targets)
            {
                try
                {
                    var fresh = ServerSyncCommands.AttachFilesToSavedClaim(t.ClaimId, links);
                    if (fresh == null)
                    {
                        allOk = false;
                        failures.Add($"Claim {t.ClaimId} — shared file(s) could not be linked (claim not found).");
                        continue;
                    }
                    linked += links.Count;
                    updated?.Add(fresh);
                }
                catch (Exception ex)
                {
                    allOk = false;
                    AppLogger.Warn($"[ClaimFiles] Linking shared files for claim {t.ClaimId} failed: {ex.Message}");
                    failures.Add($"Claim {t.ClaimId}: {ex.Message}");
                }
            }
            if (allOk) lock (_sync) _pendingExistingLinks.RemoveAll(x => x.Signature == g.Key);
        }

        foreach (var (claim, items) in work.Values)
        {
            var ready = new List<(string LocalPath, string DocType, string Source, PendingClaimFile Item)>();
            foreach (var item in items)
            {
                if (!File.Exists(item.LocalPath))
                {
                    Remove(item);
                    failures.Add($"Claim {claim.ClaimId} — '{Path.GetFileName(item.LocalPath)}' no longer exists on this PC.");
                    continue;
                }
                ready.Add((item.LocalPath, item.DocType, item.Source, item));
            }
            if (ready.Count == 0) continue;

            try
            {
                var uploaded = new List<(ClaimFileLink Link, PendingClaimFile Item)>();
                foreach (var r in ready)
                {
                    try
                    {
                        var link = UploadOne(claim.ProjectId, claim.Description, claim.ReceiptDate ?? DateOnly.FromDateTime(DateTime.Today), r.LocalPath, r.Source, r.DocType, out string err);
                        if (link != null) uploaded.Add((link, r.Item));
                        else failures.Add($"Claim {claim.ClaimId} — {Path.GetFileName(r.LocalPath)}: {err}");
                    }
                    catch (Exception ex)
                    {
                        var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                        AppLogger.Warn($"[ClaimFiles] Auto-upload of '{Path.GetFileName(r.LocalPath)}' for claim {claim.ClaimId} failed: {root.Message}");
                        failures.Add($"Claim {claim.ClaimId} — {Path.GetFileName(r.LocalPath)}: {root.Message}");
                    }
                }

                if (uploaded.Count == 0) continue;
                var fresh = ServerSyncCommands.AttachFilesToSavedClaim(claim.ClaimId, uploaded.Select(u => u.Link));
                if (fresh == null)
                {
                    failures.Add($"Claim {claim.ClaimId} — files uploaded but the claim was not found on the server.");
                    continue;
                }
                foreach (var u in uploaded) Remove(u.Item);
                RecordImportProvenance(claim.ClaimId, uploaded);
                linked += uploaded.Count;
                updated?.Add(fresh);
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Warn($"[ClaimFiles] Linking files for claim {claim.ClaimId} failed: {root.Message}");
                failures.Add($"Claim {claim.ClaimId}: {root.Message}");
            }
        }

        AppLogger.Info($"[ClaimFiles] Flush: {linked} file(s) linked, {failures.Count} failed, {unmatchedFiles} unmatched.");

        if (failures.Count > 0 || unmatchedFiles > 0)
        {
            string msg = (linked > 0 ? $"{linked} claim file(s) were uploaded.\n\n" : string.Empty)
                + (failures.Count > 0 ? $"{failures.Count} claim file(s) failed:\n" + string.Join("\n", failures.Select(f => "• " + f)) + "\n\n" : string.Empty)
                + (unmatchedFiles > 0 ? $"{unmatchedFiles} claim file(s) could not be matched to a saved claim and remain pending. " +
                                        "Use the 'Claim Files' cell button to attach them manually." : string.Empty);
            // Shown after the save overlay closes (Excel state restored).
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(msg.TrimEnd(), "Claim Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            });
        }
        return linked;
    }

    private static void Remove(PendingClaimFile item)
        => _files.RemovePendingItem(item);

    // =========================================================================
    // 5. UPLOAD + LINK (shared by flush, the cell overlay and the files dialog)
    // =========================================================================
    /// <summary>Uploads one local file to the File Vault; null (with <paramref name="error"/>) when the claim has no Project ID.</summary>
    private static ClaimFileLink? UploadOne(string projectId, string description, DateOnly receiptDate,
        string localPath, string source, string docType, out string error)
    {
        error = string.Empty;
        string project = RowDelta.NormUpperKey(projectId);
        if (project.Length == 0)
        {
            error = "the claim has no Project ID.";
            return null;
        }
        ProjectFileRecord rec = Task.Run(() => ProjectFileClient.UploadFileAsync(project, ProjectFileCategory.ClaimReceipt, localPath,
            source: source, description: description ?? string.Empty, documentDate: receiptDate)).GetAwaiter().GetResult();
        return new ClaimFileLink(rec.FileId, NameOf(rec, localPath), docType);
    }

    private static string NameOf(ProjectFileRecord rec, string localPath)
        => !string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.DisplayName
            : !string.IsNullOrWhiteSpace(rec.OriginalName) ? rec.OriginalName : Path.GetFileName(localPath);

    /// <summary>
    /// Uploads <paramref name="localPath"/> to the File Vault (or replaces <paramref name="existingFileId"/>'s
    /// content) and links it to saved claim <paramref name="claimId"/>. Blocks the caller (Task.Run + wait).
    /// </summary>
    internal static bool TryUploadAndLink(long claimId, string projectId, string description, DateOnly receiptDate,
        string localPath, string source, long? existingFileId, out string error, string docType = ClaimDocTypes.Receipt)
    {
        error = string.Empty;
        if (existingFileId is > 0)
        {
            ProjectFileRecord rec = Task.Run(() => ProjectFileClient.UpdateFileContentAsync(existingFileId.Value, localPath)).GetAwaiter().GetResult();
            var fresh = ServerSyncCommands.AttachFilesToSavedClaim(claimId, new[] { new ClaimFileLink(rec.FileId, NameOf(rec, localPath), docType) });
            if (fresh == null) error = $"claim {claimId} was not found on the server (file uploaded as #{rec.FileId}).";
            return fresh != null;
        }
        return TryUploadAndLinkMany(claimId, projectId, description, receiptDate,
            new[] { (localPath, docType) }, source, out error);
    }

    /// <summary>Uploads every file and links the successful ones to saved claim <paramref name="claimId"/> in one call. True only if all succeeded.</summary>
    internal static bool TryUploadAndLinkMany(long claimId, string projectId, string description, DateOnly receiptDate,
        IEnumerable<(string LocalPath, string DocType)> files, string source, out string error)
    {
        var errors = new List<string>();
        var links = new List<ClaimFileLink>();
        foreach (var (path, docType) in files)
        {
            var link = UploadOne(projectId, description, receiptDate, path, source, docType, out string err);
            if (link != null) links.Add(link);
            else errors.Add($"{Path.GetFileName(path)}: {err}");
        }

        if (links.Count > 0 && ServerSyncCommands.AttachFilesToSavedClaim(claimId, links) == null)
            errors.Add($"claim {claimId} was not found on the server (file(s) uploaded as {string.Join(", ", links.Select(l => "#" + l.FileId))}).");

        error = string.Join("; ", errors);
        return errors.Count == 0;
    }
}
