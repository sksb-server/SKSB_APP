namespace SKSB_App.Core.Integration.Accounting;

using Dapper;
using SKSB_App.Core.Integration.Database;
using System.Data;

public sealed class AccountingPeriodService(PostgreSqlService db)
{
    private const string PeriodSelect = @"SELECT company_id AS CompanyId, period_year AS PeriodYear,
        period_month::int AS PeriodMonth, status AS Status, locked_by AS LockedBy, locked_at AS LockedAt
        FROM public.accounting_periods";

    public AccountingPeriodRecord? GetPeriod(long companyId, int year, int month) =>
        db.Query<AccountingPeriodRecord>(
            PeriodSelect + " WHERE company_id = @CompanyId AND period_year = @Year AND period_month = @Month",
            new { CompanyId = companyId, Year = year, Month = (short)month }).FirstOrDefault();

    public IReadOnlyList<AccountingPeriodRecord> ListPeriods(long companyId, int? year = null) =>
        db.Query<AccountingPeriodRecord>(
            PeriodSelect + " WHERE company_id = @CompanyId AND (@Year::int IS NULL OR period_year = @Year::int) ORDER BY period_year, period_month",
            new { CompanyId = companyId, Year = year }).ToList();

    /// <summary>Returns <c>Open</c> when no period row exists.</summary>
    public static string GetStatus(IDbConnection conn, IDbTransaction trx, long companyId, DateTime docDate)
    {
        var status = conn.QueryFirstOrDefault<string>(
            "SELECT status FROM public.accounting_periods WHERE company_id = @CompanyId AND period_year = @Year AND period_month = @Month",
            new { CompanyId = companyId, Year = docDate.Year, Month = (short)docDate.Month }, trx);
        return string.IsNullOrWhiteSpace(status) ? AccountingPeriodStatuses.Open : status;
    }

    public static void EnsureNotLocked(IDbConnection conn, IDbTransaction trx, long companyId, DateTime docDate)
    {
        if (GetStatus(conn, trx, companyId, docDate) == AccountingPeriodStatuses.Locked)
            throw new InvalidOperationException(
                $"Accounting period is locked (company {companyId}, {docDate.Year}-{docDate.Month:00}); cannot post document dated {docDate:yyyy-MM-dd}.");
    }

    public PeriodTransitionResult TransitionPeriod(long companyId, int year, int month, string targetStatus, string actor)
    {
        if (month < 1 || month > 12) throw new ArgumentOutOfRangeException(nameof(month), "Month must be 1..12.");
        if (!AccountingPeriodStatuses.IsValid(targetStatus))
            throw new ArgumentException($"Invalid period status '{targetStatus}'.", nameof(targetStatus));

        PeriodTransitionResult? result = null;
        db.ExecuteInTransaction((conn, trx) =>
        {
            var current = conn.QueryFirstOrDefault<string>(
                "SELECT status FROM public.accounting_periods WHERE company_id = @CompanyId AND period_year = @Year AND period_month = @Month FOR UPDATE",
                new { CompanyId = companyId, Year = year, Month = (short)month }, trx);
            if (string.IsNullOrWhiteSpace(current)) current = AccountingPeriodStatuses.Open;

            if (current == AccountingPeriodStatuses.Locked)
                throw new InvalidOperationException($"Period {year}-{month:00} (company {companyId}) is Locked and cannot be changed.");

            var allowed =
                (current == AccountingPeriodStatuses.Open && targetStatus is AccountingPeriodStatuses.Reviewed or AccountingPeriodStatuses.Locked) ||
                (current == AccountingPeriodStatuses.Reviewed && targetStatus is AccountingPeriodStatuses.Open or AccountingPeriodStatuses.Locked);
            if (!allowed)
                throw new InvalidOperationException($"Transition {current} -> {targetStatus} is not allowed for period {year}-{month:00}.");

            var locking = targetStatus == AccountingPeriodStatuses.Locked;
            conn.Execute(@"INSERT INTO public.accounting_periods (company_id, period_year, period_month, status, locked_by, locked_at)
                VALUES (@CompanyId, @Year, @Month, @Status, @LockedBy, CASE WHEN @Locking THEN CURRENT_TIMESTAMP ELSE NULL END)
                ON CONFLICT (company_id, period_year, period_month) DO UPDATE SET
                    status = EXCLUDED.status, locked_by = EXCLUDED.locked_by, locked_at = EXCLUDED.locked_at",
                new { CompanyId = companyId, Year = year, Month = (short)month, Status = targetStatus,
                      LockedBy = locking ? actor : null, Locking = locking }, trx);

            result = new PeriodTransitionResult(companyId, year, month, current, targetStatus, actor, DateTime.UtcNow);
        });
        return result!;
    }
}
