namespace SKSB_App.Core.WorkbookSave.Validation;

using SKSB_App.Core.Integration.Auth;
using SKSB_App.Core.Types;

/// <summary>Effective approval permission of the signed-in user for one manager.</summary>
public enum ApprovalMode
{
    /// <summary>Admin / unauthenticated / (Edit + Approve): no approval restrictions.</summary>
    Full,
    /// <summary>Can edit but not approve: may not set Approved/Rejected; editing an Approved row resets it to Pending.</summary>
    EditNoApprove,
    /// <summary>Read-only + Approve: only approval fields may change; no added / deleted rows.</summary>
    ApproveOnly
}

public enum RowApproval { Pending, Approved, Rejected }

/// <summary>Baseline (approval state + approval-neutral data fingerprint) captured when rows load from the server.</summary>
public sealed class ApprovalBaseline<TKey> where TKey : notnull
{
    private readonly object _sync = new();
    private Dictionary<TKey, (RowApproval State, string DataFp)> _rows = new();

    public bool HasBaseline { get { lock (_sync) return _rows.Count > 0; } }

    public void Capture<T>(IEnumerable<T>? rows, Func<T, TKey> key, Func<T, RowApproval> state, Func<T, string> dataFp,
        Func<T, bool>? include = null)
    {
        var map = new Dictionary<TKey, (RowApproval, string)>();
        foreach (var r in rows ?? Enumerable.Empty<T>())
        {
            if (r == null || (include != null && !include(r))) continue;
            map[key(r)] = (state(r), dataFp(r));
        }
        lock (_sync) _rows = map;
    }

    /// <summary>Adds / replaces one baseline row (e.g. after a single-row save).</summary>
    public void Set(TKey key, RowApproval state, string dataFp)
    {
        lock (_sync) _rows[key] = (state, dataFp);
    }

    public bool TryGet(TKey key, out (RowApproval State, string DataFp) row)
    {
        lock (_sync) return _rows.TryGetValue(key, out row);
    }

    public List<TKey> Keys() { lock (_sync) return _rows.Keys.ToList(); }
}

/// <summary>Shared enforcement of the per-manager <c>can_approve</c> permission (see CLAUDE.md §4 / manager SheetMappers).</summary>
public static class ApprovalGuard
{
    public static ApprovalMode GetMode(string managerKey)
    {
        if (!AuthContext.IsAuthenticated || AuthContext.IsAdmin) return ApprovalMode.Full;
        if (AuthContext.IsApproveOnly(managerKey)) return ApprovalMode.ApproveOnly;
        if (AuthContext.CanEdit(managerKey) && !AuthContext.CanApprove(managerKey)) return ApprovalMode.EditNoApprove;
        return ApprovalMode.Full;
    }

    /// <summary>Approval state of a unified-review row (Pending_Review / Reevaluate are both "pending").</summary>
    public static RowApproval ReviewState(IReviewableRow r) => r.ReviewStatus switch
    {
        ReviewStatus.Approved => RowApproval.Approved,
        ReviewStatus.Rejected => RowApproval.Rejected,
        _ => RowApproval.Pending
    };

    /// <summary>Resets a unified-review row to Pending_Review and clears the reviewer trail (ReviewReason is kept).</summary>
    public static void ResetReview(IReviewableRow r)
    {
        r.ReviewStatus = ReviewStatus.Pending_Review;
        r.ReviewedBy = string.Empty;
        r.ReviewedAt = null;
    }

    /// <summary>
    /// Checks <paramref name="rows"/> against <paramref name="baseline"/>. Blocking messages go to <paramref name="addIssue"/>;
    /// an Approved row whose data changed (EditNoApprove) is reset through <paramref name="resetToPending"/>.
    /// Rows without a baseline entry that already have a server key are skipped (missing baseline never crashes).
    /// </summary>
    public static void Enforce<TKey, T>(
        ApprovalMode mode, string managerLabel, IReadOnlyList<T> rows, ApprovalBaseline<TKey> baseline,
        Func<T, TKey> key, Func<T, bool> isNewRow, Func<T, RowApproval> state, Func<T, string> dataFp,
        Action<T> resetToPending, Func<T, string> describe, Action<string> addIssue, Func<TKey, string>? describeKey = null)
        where TKey : notnull
    {
        if (mode == ApprovalMode.Full) return;
        var seen = new HashSet<TKey>();
        foreach (var row in rows)
        {
            if (row == null) continue;
            var cur = state(row);
            string label = describe(row);
            bool isNew = isNewRow(row);
            if (isNew)
            {
                if (mode == ApprovalMode.ApproveOnly)
                    addIssue($"{label}: you only have Approve permission on {managerLabel}; adding new rows is not allowed.");
                else if (cur != RowApproval.Pending)
                    addIssue($"{label}: you do not have Approve permission on {managerLabel}; new rows cannot be set to {cur}.");
                continue;
            }
            var k = key(row);
            seen.Add(k);
            if (!baseline.TryGet(k, out var bl)) continue;

            bool dataChanged = !string.Equals(bl.DataFp, dataFp(row), StringComparison.Ordinal);
            if (mode == ApprovalMode.ApproveOnly)
            {
                if (dataChanged)
                    addIssue($"{label}: you only have Approve permission on {managerLabel}; only approval / review fields may be changed.");
                continue;
            }

            // EditNoApprove
            if (cur != bl.State && cur != RowApproval.Pending)
                addIssue($"{label}: you do not have Approve permission on {managerLabel}; it cannot be changed to {cur}.");
            else if (bl.State == RowApproval.Approved && cur == RowApproval.Approved && dataChanged)
                resetToPending(row);
        }

        if (mode == ApprovalMode.ApproveOnly)
        {
            foreach (var k in baseline.Keys())
                if (!seen.Contains(k))
                    addIssue($"{(describeKey?.Invoke(k) ?? k.ToString())}: you only have Approve permission on {managerLabel}; deleting rows is not allowed.");
        }
    }
}
