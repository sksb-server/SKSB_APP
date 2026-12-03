namespace SKSB_App.ClaimManager;

using System.Globalization;
using ExcelDna.Integration;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;
using SKSB_App.Core.Integration.Files;
using SKSB_App.Core.RuntimeUI.FileButton;
using SKSB_App.Core.Types;
using SKSB_App.Core.WorkbookOpen.Sheet;

/// <summary>
/// Receipt files for ClaimsTable (File Vault category <see cref="ProjectFileCategory.ClaimReceipt"/>):
/// caches the server's receipt link per claim, queues local files for unsaved / offline rows and flushes them after
/// 'Save to System' (upload -> <see cref="ServerDispatcher.UpdateClaimReceiptFile"/>).
/// </summary>
internal static class ClaimFilesCoordinator
{
    public const string ReceiptHeader = "Receipt File";
    public const string PendingLabel = "◷ Pending Upload";
    public const string AttachLabel = "↑ Attach";
    public const string SourceImport = "ClaimImport";
    public const string SourceManual = "Manual";

    internal const string ReceiptFileFilter =
        "Receipts (PDF / Images)|*.pdf;*.jpg;*.jpeg;*.png;*.webp|PDF Files (*.pdf)|*.pdf|Image Files|*.jpg;*.jpeg;*.png;*.webp|All Files (*.*)|*.*";

    // =========================================================================
    // 1. STATE
    // =========================================================================
    private sealed record PendingReceipt(string LocalPath, string Source, string Signature, long ClaimId);
    private sealed record ServerReceipt(long? FileId, string FileName, string SubmittedVia);

    private static readonly object _sync = new();
    private static readonly List<PendingReceipt> _pending = new();
    private static readonly Dictionary<long, ServerReceipt> _server = new();

    /// <summary>Row identity for a not-yet-saved claim (matched against the saved rows after the server assigns ids).</summary>
    internal static string SignatureOf(ClaimRecord c) => string.Join("|",
        c.ReceiptDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        RowDelta.NormUpperKey(c.ProjectId),
        c.StaffId.ToString(CultureInfo.InvariantCulture),
        ClaimTypeRecord.ExtractGlCode(c.ClaimType).ToUpperInvariant(),
        decimal.Round(c.Amount, 2).ToString("0.00", CultureInfo.InvariantCulture),
        RowDelta.NormUpperKey(c.ReceiptNo));

    // =========================================================================
    // 2. SERVER CACHE (receipt link + creation-only Source per claim id)
    // =========================================================================
    internal static void RememberServerRows(IEnumerable<ClaimRecord> serverRows)
    {
        lock (_sync)
        {
            foreach (var c in serverRows ?? Enumerable.Empty<ClaimRecord>())
            {
                if (c.ClaimId <= 0) continue;
                _server[c.ClaimId] = new ServerReceipt(
                    c.ReceiptFileId is > 0 ? c.ReceiptFileId : null,
                    c.ReceiptFileId is > 0 ? c.ReceiptFileName ?? string.Empty : string.Empty,
                    ServerDispatcher.NormalizeClaimSource(c.SubmittedVia));
            }
        }
    }

    /// <summary>Server receipt (id, name) for a saved claim; (null, "") when none.</summary>
    internal static (long? FileId, string FileName) GetServerReceipt(long claimId)
    {
        lock (_sync)
            return claimId > 0 && _server.TryGetValue(claimId, out var s) ? (s.FileId, s.FileName) : (null, string.Empty);
    }

    /// <summary>
    /// Restores fields the sheet / offline snapshot cannot carry ([JsonIgnore] receipt link) or must not change
    /// (Source is set once on insert).
    /// </summary>
    internal static void RestoreServerFields(ClaimRecord c)
    {
        ServerReceipt? s = null;
        lock (_sync)
        {
            if (c.ClaimId > 0) _server.TryGetValue(c.ClaimId, out s);
        }

        if (s != null)
        {
            if (c.ReceiptFileId is not > 0 && s.FileId is > 0)
            {
                c.ReceiptFileId = s.FileId;
                c.ReceiptFileName = s.FileName;
            }
            c.SubmittedVia = s.SubmittedVia;
        }
        else
        {
            c.SubmittedVia = ServerDispatcher.NormalizeClaimSource(c.SubmittedVia);
        }
    }

    /// <summary>True for the pending label (current or legacy "Pending Upload"), case-insensitive.</summary>
    public static bool IsPendingLabel(string? text)
    {
        string t = (text ?? string.Empty).Trim();
        return t.Equals(PendingLabel, StringComparison.OrdinalIgnoreCase) || t.Equals("Pending Upload", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>"Receipt File" cell text: "▸ file name", pending label while queued, attach label for filled rows, or "".</summary>
    internal static string DisplayFor(ClaimRecord c)
    {
        if (c.ReceiptFileId is > 0)
            return "▸ " + (string.IsNullOrWhiteSpace(c.ReceiptFileName) ? $"Receipt #{c.ReceiptFileId}" : c.ReceiptFileName);
        lock (_sync)
        {
            if (c.ClaimId > 0 && _pending.Any(p => p.ClaimId == c.ClaimId)) return PendingLabel;
            if (c.ClaimId <= 0 && IsPendingLabel(c.ReceiptFileDisplay) && _pending.Any(p => p.ClaimId <= 0))
                return PendingLabel;
        }
        bool hasData = c.ClaimId > 0 || c.StaffId > 0 || c.Amount != 0m || !string.IsNullOrWhiteSpace(c.ProjectId)
                       || !string.IsNullOrWhiteSpace(c.ClaimType) || !string.IsNullOrWhiteSpace(c.Description);
        return hasData ? AttachLabel : string.Empty;
    }

    internal static FileButtonState ClassifyCellLabel(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return FileButtonState.Empty;
        if (IsPendingLabel(text)) return FileButtonState.Pending;
        string t = text.Trim();
        if (t.Equals(AttachLabel, StringComparison.OrdinalIgnoreCase) || t.Contains("Attach", StringComparison.OrdinalIgnoreCase)) return FileButtonState.Upload;
        return FileButtonState.Preview;
    }

    /// <summary>Styles ClaimsTable[Receipt File] as soft-tinted buttons (Excel macro thread).</summary>
    internal static void StyleReceiptColumn(dynamic ws, string tableName)
    {
        using var _ = SheetOperations.Freeze();
        FileButtonCellStyler.StyleTableColumns(ws, tableName, new[] { ReceiptHeader }, (Func<string, FileButtonState>)ClassifyCellLabel);
    }

    // =========================================================================
    // 3. QUEUE
    // =========================================================================
    /// <summary>Queues a receipt for a new (unsaved) ClaimsTable row; uploaded after 'Save to System'.</summary>
    internal static void QueueForNewClaim(ClaimRecord claim, string localPath, string source)
    {
        string sig = SignatureOf(claim);
        lock (_sync)
        {
            // 'Change' on the same unsaved row replaces its earlier file.
            _pending.RemoveAll(p => p.ClaimId <= 0 && p.Signature == sig);
            _pending.Add(new PendingReceipt(localPath, source, sig, 0));
        }
        AppLogger.Info($"[ClaimFiles] Queued receipt '{Path.GetFileName(localPath)}' for a new claim ({source}).");
    }

    /// <summary>Queues a receipt for a saved claim (offline); replaces any earlier queued file for that claim.</summary>
    internal static void QueueForSavedClaim(long claimId, string localPath, string source)
    {
        lock (_sync)
        {
            _pending.RemoveAll(p => p.ClaimId == claimId);
            _pending.Add(new PendingReceipt(localPath, source, string.Empty, claimId));
        }
        AppLogger.Info($"[ClaimFiles] Queued receipt '{Path.GetFileName(localPath)}' for claim {claimId} ({source}).");
    }

    internal static bool HasPendingFor(long claimId)
    {
        lock (_sync) return claimId > 0 ? _pending.Any(p => p.ClaimId == claimId) : _pending.Any(p => p.ClaimId <= 0);
    }

    internal static int PendingCount
    {
        get { lock (_sync) return _pending.Count; }
    }

    // =========================================================================
    // 4. FLUSH (after a successful save; Excel macro thread, no COM writes)
    // =========================================================================
    /// <summary>
    /// Uploads queued receipts whose claim now has a server id and links them to the claim. New-row receipts are
    /// matched by <see cref="SignatureOf"/> first, then (when unambiguous) by order among saved "Pending Upload"
    /// rows. Returns the number of receipts linked (callers re-fetch claims when &gt; 0 to refresh the baseline).
    /// </summary>
    internal static int FlushPendingUploads(IEnumerable<ClaimRecord>? savedList)
    {
        List<PendingReceipt> snapshot;
        lock (_sync)
        {
            if (_pending.Count == 0) return 0;
            snapshot = _pending.ToList();
        }
        if (ServerEnvironment.IsOffline) return 0;

        var saved = (savedList ?? Enumerable.Empty<ClaimRecord>()).Where(c => c.ClaimId > 0).ToList();
        var byId = saved.GroupBy(c => c.ClaimId).ToDictionary(g => g.Key, g => g.First());
        var used = new HashSet<long>();
        var work = new List<(PendingReceipt Item, ClaimRecord Claim)>();

        // a. Saved-claim items (offline attach on an existing claim).
        foreach (var p in snapshot.Where(p => p.ClaimId > 0))
        {
            if (byId.TryGetValue(p.ClaimId, out var c)) { work.Add((p, c)); used.Add(c.ClaimId); }
        }

        // b. New-row items: exact signature match among saved rows still flagged "Pending Upload" (or any row).
        bool IsCandidate(ClaimRecord c) => !used.Contains(c.ClaimId) && c.ReceiptFileId is not > 0
            && IsPendingLabel(c.ReceiptFileDisplay);

        var unmatched = new List<PendingReceipt>();
        foreach (var p in snapshot.Where(p => p.ClaimId <= 0))
        {
            var match = saved.FirstOrDefault(c => IsCandidate(c) && SignatureOf(c) == p.Signature)
                        ?? saved.FirstOrDefault(c => !used.Contains(c.ClaimId) && c.ReceiptFileId is not > 0
                                                     && SignatureOf(c) == p.Signature);
            if (match != null) { work.Add((p, match)); used.Add(match.ClaimId); }
            else unmatched.Add(p);
        }

        // c. Rows edited after queueing: pair by order only when the counts agree (otherwise keep queued).
        if (unmatched.Count > 0)
        {
            var leftovers = saved.Where(IsCandidate).ToList();
            if (leftovers.Count == unmatched.Count)
            {
                for (int i = 0; i < unmatched.Count; i++) { work.Add((unmatched[i], leftovers[i])); used.Add(leftovers[i].ClaimId); }
                unmatched.Clear();
            }
            else
            {
                AppLogger.Warn($"[ClaimFiles] {unmatched.Count} queued receipt(s) could not be matched to a saved claim; kept pending.");
            }
        }

        int linked = 0;
        var failures = new List<string>();
        foreach (var (item, claim) in work)
        {
            string fileName = Path.GetFileName(item.LocalPath);
            try
            {
                if (!File.Exists(item.LocalPath))
                {
                    Remove(item);
                    failures.Add($"Claim {claim.ClaimId} — '{fileName}' no longer exists on this PC.");
                    continue;
                }
                if (TryUploadAndLink(claim.ClaimId, claim.ProjectId, claim.Description, claim.ReceiptDate,
                        item.LocalPath, item.Source, existingFileId: null, out string error))
                {
                    Remove(item);
                    linked++;
                }
                else failures.Add($"Claim {claim.ClaimId} — {fileName}: {error}");
            }
            catch (Exception ex)
            {
                var root = ex is AggregateException agg ? agg.Flatten().InnerException ?? ex : ex;
                AppLogger.Warn($"[ClaimFiles] Auto-upload of '{fileName}' for claim {claim.ClaimId} failed: {root.Message}");
                failures.Add($"Claim {claim.ClaimId} — {fileName}: {root.Message}");
            }
        }

        AppLogger.Info($"[ClaimFiles] Flush: {linked} receipt(s) linked, {failures.Count} failed, {unmatched.Count} unmatched.");

        if (failures.Count > 0 || unmatched.Count > 0)
        {
            string msg = (linked > 0 ? $"{linked} receipt file(s) were uploaded.\n\n" : string.Empty)
                + (failures.Count > 0 ? $"{failures.Count} receipt file(s) failed:\n" + string.Join("\n", failures.Select(f => "• " + f)) + "\n\n" : string.Empty)
                + (unmatched.Count > 0 ? $"{unmatched.Count} receipt file(s) could not be matched to a saved claim and remain pending. " +
                                         "Use the 'Receipt File' cell button to attach them manually." : string.Empty);
            // Shown after the save overlay closes (Excel state restored).
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                SheetOperations.UnfreezeForModal();
                MessageBox.Show(msg.TrimEnd(), "Claim Receipts", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            });
        }
        return linked;
    }

    private static void Remove(PendingReceipt item)
    {
        lock (_sync) _pending.Remove(item);
    }

    // =========================================================================
    // 5. UPLOAD + LINK (shared by flush and the cell overlay)
    // =========================================================================
    /// <summary>
    /// Uploads <paramref name="localPath"/> to the File Vault (or replaces <paramref name="existingFileId"/>'s
    /// content) and links it to saved claim <paramref name="claimId"/>. Blocks the caller (Task.Run + wait).
    /// </summary>
    internal static bool TryUploadAndLink(long claimId, string projectId, string description, DateOnly receiptDate,
        string localPath, string source, long? existingFileId, out string error)
    {
        error = string.Empty;
        string project = RowDelta.NormUpperKey(projectId);
        if (project.Length == 0)
        {
            error = "the claim has no Project ID.";
            return false;
        }

        ProjectFileRecord rec = existingFileId is > 0
            ? Task.Run(() => ProjectFileClient.UpdateFileContentAsync(existingFileId.Value, localPath)).GetAwaiter().GetResult()
            : Task.Run(() => ProjectFileClient.UploadFileAsync(project, ProjectFileCategory.ClaimReceipt, localPath,
                source: source, description: description ?? string.Empty, documentDate: receiptDate)).GetAwaiter().GetResult();

        string name = !string.IsNullOrWhiteSpace(rec.DisplayName) ? rec.DisplayName
            : !string.IsNullOrWhiteSpace(rec.OriginalName) ? rec.OriginalName : Path.GetFileName(localPath);

        var fresh = ServerSyncCommands.AttachReceiptToSavedClaim(claimId, rec.FileId, name);
        if (fresh == null)
        {
            error = $"claim {claimId} was not found on the server (file uploaded as #{rec.FileId}).";
            return false;
        }
        return true;
    }
}
