namespace SKSB_App.Core.Integration.Erp;

using System.Data;
using System.Globalization;
using FirebirdSql.Data.FirebirdClient;
using SKSB_App.Core.Diagnostics;

public static class ErpHelper
{
    public static string EscapeDelimitedCell(object? value, char delimiter = ',')
    {
        if (value is null) return string.Empty;

        string stringVal = value switch
        {
            DateOnly d => d.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
            DateTime dt => dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
            decimal dec => dec.ToString("F2", CultureInfo.InvariantCulture),
            double dbl => dbl.ToString("F2", CultureInfo.InvariantCulture),
            float flt => flt.ToString("F2", CultureInfo.InvariantCulture),
            _ => value.ToString() ?? string.Empty
        };

        if (stringVal.Contains(delimiter) || stringVal.Contains('"') || stringVal.Contains('\n') || stringVal.Contains('\r'))
        {
            return $"\"{stringVal.Replace("\"", "\"\"")}\"";
        }
        return stringVal;
    }

    // =========================================================================
    // FIREBIRD READ-ONLY CONNECTION HELPERS (SQL Accounting / SQL Payroll)
    // =========================================================================

    /// <summary>Builds a non-pooled, dialect-3, UTF8 Firebird connection string.</summary>
    internal static string BuildFirebirdConnectionString(
        string host, int port, string databasePath, string userId, string password, int connectionTimeoutSeconds) =>
        new FbConnectionStringBuilder
        {
            DataSource = host,
            Port = port,
            Database = databasePath,
            UserID = userId,
            Password = password,
            Charset = "UTF8",
            ConnectionTimeout = connectionTimeoutSeconds,
            Pooling = false,
            Dialect = 3
        }.ToString();

    /// <summary>
    /// Runs <paramref name="body"/> in a read-only, read-committed transaction on <paramref name="primaryHost"/>,
    /// then <paramref name="fallbackHost"/>. Throws <see cref="InvalidOperationException"/> when both hosts fail.
    /// </summary>
    internal static T RunFirebirdReadOnly<T>(
        string serviceTag,
        string primaryHost,
        string fallbackHost,
        Func<string, string> buildConnStr,
        string? label,
        Func<FbConnection, FbTransaction, string, T> body) =>
        RunFirebirdReadOnly(serviceTag, new[] { primaryHost, fallbackHost }, buildConnStr, label, body);

    /// <summary>Same as the 2-host overload but tries each of <paramref name="hosts"/> in order.</summary>
    internal static T RunFirebirdReadOnly<T>(
        string serviceTag,
        IReadOnlyList<string> hosts,
        Func<string, string> buildConnStr,
        string? label,
        Func<FbConnection, FbTransaction, string, T> body)
    {
        bool hasLabel = !string.IsNullOrEmpty(label);
        var failures = new List<string>();
        foreach (string host in hosts)
        {
            try
            {
                using var conn = new FbConnection(buildConnStr(host));
                conn.Open();
                using var trans = conn.BeginTransaction(new FbTransactionOptions
                {
                    TransactionBehavior = FbTransactionBehavior.Read | FbTransactionBehavior.ReadCommitted | FbTransactionBehavior.RecVersion
                });

                T result = body(conn, trans, host);
                // Read-only transaction: nothing to commit, roll back to release the snapshot cleanly.
                try { trans.Rollback(); } catch { }
                if (hasLabel) AppLogger.Info($"[{serviceTag}] Read {label} from {host}.");
                return result;
            }
            catch (Exception ex)
            {
                AppLogger.Warn(hasLabel
                    ? $"[{serviceTag}] Host '{host}' failed reading {label}: {ex.Message}"
                    : $"[{serviceTag}] Host '{host}' failed: {ex.Message}");
                failures.Add($"{host}: {ex.Message}");
            }
        }
        throw new InvalidOperationException($"{serviceTag} database is unreachable (" + string.Join(" | ", failures) + ").");
    }

    // =========================================================================
    // FIREBIRD READER HELPERS
    // =========================================================================
    internal static string Str(IDataRecord r, int i) =>
        r.IsDBNull(i) ? string.Empty : (Convert.ToString(r.GetValue(i), CultureInfo.InvariantCulture) ?? string.Empty).Trim();

    /// <summary>SQL Accounting / Payroll booleans are stored as 'T'/'F' chars (or 1/0 smallints, depending on version).</summary>
    internal static bool Bool(IDataRecord r, int i)
    {
        if (r.IsDBNull(i)) return false;
        object v = r.GetValue(i);
        if (v is bool b) return b;
        string s = (Convert.ToString(v, CultureInfo.InvariantCulture) ?? string.Empty).Trim();
        return s.Equals("T", StringComparison.OrdinalIgnoreCase) || s.Equals("Y", StringComparison.OrdinalIgnoreCase) ||
               s.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || s == "1";
    }

    internal static long Long(IDataRecord r, int i)
    {
        if (r.IsDBNull(i)) return 0;
        try { return Convert.ToInt64(r.GetValue(i), CultureInfo.InvariantCulture); }
        catch { return 0; }
    }

    internal static decimal Dec(IDataRecord r, int i)
    {
        if (r.IsDBNull(i)) return 0m;
        try { return Convert.ToDecimal(r.GetValue(i), CultureInfo.InvariantCulture); }
        catch { return 0m; }
    }

    internal static DateOnly? Date(IDataRecord r, int i)
    {
        if (r.IsDBNull(i)) return null;
        object v = r.GetValue(i);
        return v switch
        {
            DateTime dt when dt.Year > 1900 => DateOnly.FromDateTime(dt),
            DateOnly d when d.Year > 1900 => d,
            _ => null
        };
    }
}
