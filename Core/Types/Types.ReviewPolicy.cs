namespace SKSB_App.Core.Types;

using SKSB_App.Core.Types.Attributes;

// =========================================================================
// UNIFIED REVIEW STATUS (policy-driven approval / rejection / verification)
// =========================================================================

public enum ReviewStatus
{
    Pending_Review,
    Approved,
    Rejected,
    Reevaluate
}

/// <summary>A row that carries the unified review columns (<c>review_status</c>, <c>review_reason</c>, <c>reviewed_by</c>, <c>reviewed_at</c>).</summary>
public interface IReviewableRow
{
    ReviewStatus ReviewStatus { get; set; }
    string ReviewReason { get; set; }
    string ReviewedBy { get; set; }
    DateTime? ReviewedAt { get; set; }
}

public static class ReviewPolicy
{
    /// <summary>Terminal punches are trusted: always Approved.</summary>
    public static bool IsAutoApprovedSource(AttendanceSource source) => source == AttendanceSource.Thumbprint;

    /// <summary>Claims mirrored from SQL Accounting are trusted: always Approved.</summary>
    public static bool IsAutoApprovedClaimSource(string? submittedVia) =>
        string.Equals(submittedVia, ClaimSources.SqlAccounting, StringComparison.OrdinalIgnoreCase);

    public static IReadOnlyList<ReviewStatus> GetAllowedStatuses(ReviewMode mode, bool isAutoApproved)
    {
        if (isAutoApproved) return new[] { ReviewStatus.Approved };
        return mode switch
        {
            ReviewMode.ApprovableRejectable => new[] { ReviewStatus.Pending_Review, ReviewStatus.Approved, ReviewStatus.Rejected },
            ReviewMode.VerifyOnly => new[] { ReviewStatus.Pending_Review, ReviewStatus.Approved, ReviewStatus.Reevaluate },
            ReviewMode.WorkflowStatus => new[] { ReviewStatus.Pending_Review, ReviewStatus.Approved, ReviewStatus.Rejected },
            _ => Array.Empty<ReviewStatus>()
        };
    }

    public static ReviewStatus Normalize(ReviewStatus requested, ReviewMode mode, bool isAutoApproved)
    {
        if (isAutoApproved) return ReviewStatus.Approved;
        return GetAllowedStatuses(mode, false).Contains(requested) ? requested : ReviewStatus.Pending_Review;
    }

    public static ReviewStatus FromLegacyApproval(bool isApproved) =>
        isApproved ? ReviewStatus.Approved : ReviewStatus.Pending_Review;

    public static ReviewStatus MapLeaveStatus(StaffLeaveStatus status) => status switch
    {
        StaffLeaveStatus.Approved => ReviewStatus.Approved,
        StaffLeaveStatus.Rejected => ReviewStatus.Rejected,
        _ => ReviewStatus.Pending_Review
    };

    /// <summary>Approved/Rejected map 1:1; everything else is <see cref="StaffLeaveStatus.Unapproved"/>.</summary>
    public static StaffLeaveStatus ToLeaveStatus(ReviewStatus status) => status switch
    {
        ReviewStatus.Approved => StaffLeaveStatus.Approved,
        ReviewStatus.Rejected => StaffLeaveStatus.Rejected,
        _ => StaffLeaveStatus.Unapproved
    };
}
