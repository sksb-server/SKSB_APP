namespace SKSB_App.Core.Integration.Erp;

using System.Globalization;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using Dapper;
using Npgsql;
using SKSB_App.Core.Diagnostics;
using SKSB_App.Core.Integration.Database;

public sealed record SqlAccPvLineRequest(long ClaimId, string GlCode, string ProjectCode, string Description, string TaxCode, decimal TaxAmount, decimal Amount, string ReceiptDate = "", string ReceiptNo = "", string VendorName = "");

public sealed record SqlAccPvCreateRequest(string Env, string DocDate, string Description, string PaymentMethod, List<SqlAccPvLineRequest> Lines, string? DocNo = null);

public sealed record SqlAccPvCreateResponse(bool Ok, string DocNo, long DocKey, string Env, int LineCount, decimal TotalAmount, string? Error = null, List<long>? DtlKeys = null);

public sealed record SqlPayPendingWageRow(string Employee, string Project, string Code, string Description, decimal WorkUnit, decimal Rate, decimal Amount);

public sealed record SqlPayPendingOtRow(string Employee, string Project, string Code, string Description, decimal WorkUnit);

public sealed record SqlPayPendingUlRow(string Employee, string TransDate, string Project, string Code, string Description, decimal LeaveDay, decimal Rate, decimal Amount);

public sealed record SqlPayPendingSyncRequest(string Env, int Year, int Month, bool ReplaceExistingForMonth, List<SqlPayPendingWageRow> Wages, List<SqlPayPendingOtRow> Overtime, List<SqlPayPendingUlRow> UnpaidLeaves);

public sealed record SqlPayPendingSyncResponse(bool Ok, string Env, int Year, int Month, int WagesInserted, int OvertimeInserted, int UnpaidLeavesInserted, int ReplacedRows, string? Error = null);

/// <summary>HTTP client for the server-side <c>SqlAccBridge</c> that posts Payment Vouchers into SQL Accounting.</summary>
public static class SqlAccBridgeClient
{
    private const string KeyUrl = "sqlacc_bridge_url";
    private const string KeyApiKey = "sqlacc_bridge_api_key";
    private const string DefaultUrl = "http://192.168.35.10:5080";
    private static readonly TimeSpan CacheTtl = TimeSpan.FromMinutes(5);

    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(45) };
    private static readonly JsonSerializerOptions JsonOut = new() { PropertyNamingPolicy = JsonNamingPolicy.CamelCase };
    private static readonly JsonSerializerOptions JsonIn = new() { PropertyNameCaseInsensitive = true };
    private static readonly object CacheLock = new();
    private static (string Url, string ApiKey, DateTime LoadedUtc)? _cache;

    private static (string Url, string ApiKey) LoadSettings(bool forceReload)
    {
        lock (CacheLock)
        {
            if (!forceReload && _cache is { } c && DateTime.UtcNow - c.LoadedUtc < CacheTtl) return (c.Url, c.ApiKey);
        }

        string url = string.Empty, apiKey = string.Empty;
        try
        {
#if DEBUG
            if (ServerEnvironment.SimulateOffline)
                throw new TimeoutException("Simulated offline mode.");
#endif
            var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.ReleaseConnectionString) { Timeout = 5, CommandTimeout = 15 };
            using var conn = new NpgsqlConnection(csb.ConnectionString);
            conn.Open();
            var rows = conn.Query<(string SettingKey, string SettingValue)>(
                "SELECT setting_key, setting_value FROM app.settings WHERE setting_key IN ('sqlacc_bridge_url', 'sqlacc_bridge_api_key')");
            foreach (var (key, value) in rows)
            {
                if (string.Equals(key, KeyUrl, StringComparison.OrdinalIgnoreCase)) url = (value ?? string.Empty).Trim();
                else if (string.Equals(key, KeyApiKey, StringComparison.OrdinalIgnoreCase)) apiKey = (value ?? string.Empty).Trim();
            }
        }
        catch (Exception ex)
        {
            AppLogger.Warn($"[SqlAccBridge] Could not read bridge settings ({ex.GetType().Name}: {ex.Message}); using defaults.");
        }

        if (url.Length == 0) url = DefaultUrl;
        var result = (url.TrimEnd('/'), apiKey);
        lock (CacheLock) _cache = (result.Item1, result.apiKey, DateTime.UtcNow);
        return result;
    }

    /// <summary>Posts one auto-numbered Payment Voucher. Throws <see cref="InvalidOperationException"/> with a user-facing message on any failure.</summary>
    public static SqlAccPvCreateResponse PostPaymentVoucher(DateOnly docDate, string paymentMethodGl, string description, List<SqlAccPvLineRequest> lines, string? docNo = null)
    {
        var request = new SqlAccPvCreateRequest(
#if DEBUG
            "debug",
#else
            "prod",
#endif
            docDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), description, paymentMethodGl, lines,
            string.IsNullOrWhiteSpace(docNo) ? null : docNo.Trim());
        string body = JsonSerializer.Serialize(request, JsonOut);

        for (int attempt = 0; attempt < 2; attempt++)
        {
            var (url, apiKey) = LoadSettings(forceReload: attempt > 0);
            try
            {
                using var msg = new HttpRequestMessage(HttpMethod.Post, $"{url}/api/pv")
                {
                    Content = new StringContent(body, Encoding.UTF8, "application/json")
                };
                msg.Headers.Add("X-Api-Key", apiKey);
                using var resp = Http.Send(msg);
                using var reader = new StreamReader(resp.Content.ReadAsStream(), Encoding.UTF8);
                string text = reader.ReadToEnd();

                if (resp.StatusCode == HttpStatusCode.Unauthorized && attempt == 0) continue;
                if (resp.StatusCode == HttpStatusCode.Unauthorized)
                    throw new InvalidOperationException("The SQL Accounting bridge rejected the API key (401).");

                SqlAccPvCreateResponse? parsed = null;
                try { parsed = JsonSerializer.Deserialize<SqlAccPvCreateResponse>(text, JsonIn); } catch (JsonException) { }

                if (!resp.IsSuccessStatusCode)
                {
                    string detail = !string.IsNullOrWhiteSpace(parsed?.Error) ? parsed!.Error! : $"HTTP {(int)resp.StatusCode}";
                    throw new InvalidOperationException($"The SQL Accounting bridge returned an error: {detail}");
                }
                if (parsed == null || !parsed.Ok || string.IsNullOrWhiteSpace(parsed.DocNo))
                    throw new InvalidOperationException($"SQL Accounting did not create the voucher: {parsed?.Error ?? "empty response"}");
                return parsed;
            }
            catch (InvalidOperationException) { throw; }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or OperationCanceledException or IOException)
            {
                throw new InvalidOperationException($"The SQL Accounting bridge ({url}) is unreachable: {ex.Message}", ex);
            }
        }
        throw new InvalidOperationException("The SQL Accounting bridge rejected the API key (401).");
    }

    /// <summary>Stages one month of pending wages / overtime / unpaid leave into SQL Payroll. Throws <see cref="InvalidOperationException"/> with a user-facing message on any failure.</summary>
    public static SqlPayPendingSyncResponse StagePendingPayroll(int year, int month, bool replaceExistingForMonth,
        List<SqlPayPendingWageRow> wages, List<SqlPayPendingOtRow> overtime, List<SqlPayPendingUlRow> unpaidLeaves)
    {
        var request = new SqlPayPendingSyncRequest(
#if DEBUG
            "debug",
#else
            "prod",
#endif
            year, month, replaceExistingForMonth, wages, overtime, unpaidLeaves);
        string body = JsonSerializer.Serialize(request, JsonOut);

        for (int attempt = 0; attempt < 2; attempt++)
        {
            var (url, apiKey) = LoadSettings(forceReload: attempt > 0);
            try
            {
                using var msg = new HttpRequestMessage(HttpMethod.Post, $"{url}/api/payroll/pending")
                {
                    Content = new StringContent(body, Encoding.UTF8, "application/json")
                };
                msg.Headers.Add("X-Api-Key", apiKey);
                using var resp = Http.Send(msg);
                using var reader = new StreamReader(resp.Content.ReadAsStream(), Encoding.UTF8);
                string text = reader.ReadToEnd();

                if (resp.StatusCode == HttpStatusCode.Unauthorized && attempt == 0) continue;
                if (resp.StatusCode == HttpStatusCode.Unauthorized)
                    throw new InvalidOperationException("The SQL Accounting bridge rejected the API key (401).");

                SqlPayPendingSyncResponse? parsed = null;
                try { parsed = JsonSerializer.Deserialize<SqlPayPendingSyncResponse>(text, JsonIn); } catch (JsonException) { }

                if (resp.StatusCode == HttpStatusCode.Conflict)
                {
                    string why = !string.IsNullOrWhiteSpace(parsed?.Error) ? parsed!.Error! : "payroll for this month has already been processed";
                    throw new InvalidOperationException($"SQL Payroll rejected the sync (409 Conflict): {why}");
                }
                if (!resp.IsSuccessStatusCode)
                {
                    string detail = !string.IsNullOrWhiteSpace(parsed?.Error) ? parsed!.Error! : $"HTTP {(int)resp.StatusCode}";
                    throw new InvalidOperationException($"The SQL Accounting bridge returned an error: {detail}");
                }
                if (parsed == null || !parsed.Ok)
                    throw new InvalidOperationException($"SQL Payroll did not stage the pending rows: {parsed?.Error ?? "empty response"}");
                return parsed;
            }
            catch (InvalidOperationException) { throw; }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or OperationCanceledException or IOException)
            {
                throw new InvalidOperationException($"The SQL Accounting bridge ({url}) is unreachable: {ex.Message}", ex);
            }
        }
        throw new InvalidOperationException("The SQL Accounting bridge rejected the API key (401).");
    }
}
