using System.Security.Cryptography;
using System.Text;
using SqlAccBridge;

var builder = WebApplication.CreateBuilder(args);
var urls = builder.Configuration["Urls"];
builder.WebHost.UseUrls(string.IsNullOrWhiteSpace(urls) ? "http://0.0.0.0:5080" : urls);

var opts = builder.Configuration.GetSection("SqlAccounting").Get<SqlAccOptions>() ?? new SqlAccOptions();
var apiKey = builder.Configuration["ApiKey"] ?? "";
builder.Services.AddSingleton(new SqlAccComWorker(opts));
var payOpts = builder.Configuration.GetSection("SqlPayroll").Get<SqlPayOptions>() ?? new SqlPayOptions();
builder.Services.AddSingleton(new SqlPayFirebirdWriter(payOpts));

var app = builder.Build();
app.Lifetime.ApplicationStopping.Register(() => app.Services.GetRequiredService<SqlAccComWorker>().Dispose());

app.MapGet("/health", () => Results.Ok(new { ok = true, service = "SqlAccBridge" }));

bool IsAuthorized(HttpRequest http)
{
    var provided = http.Headers["X-Api-Key"].ToString();
    return !(string.IsNullOrWhiteSpace(apiKey) || apiKey == "CHANGE_ME" || string.IsNullOrEmpty(provided) ||
        !CryptographicOperations.FixedTimeEquals(SHA256.HashData(Encoding.UTF8.GetBytes(provided)),
                                                 SHA256.HashData(Encoding.UTF8.GetBytes(apiKey))));
}

app.MapPost("/api/payroll/pending", (HttpRequest http, PayrollPendingSyncRequest req, SqlPayFirebirdWriter writer) =>
{
    if (!IsAuthorized(http))
        return Results.Json(new { ok = false, error = "Unauthorized" }, statusCode: 401);

    try
    {
        return Results.Ok(writer.StagePendingPayroll(req));
    }
    catch (ArgumentException ex)
    {
        return Results.Json(new { ok = false, error = ex.Message }, statusCode: 400);
    }
    catch (PayrollMonthLockedException ex)
    {
        return Results.Json(new { ok = false, error = ex.Message }, statusCode: 409);
    }
    catch (Exception ex)
    {
        return Results.Json(new { ok = false, error = ex.Message }, statusCode: 500);
    }
});

app.MapPost("/api/pv", async (HttpRequest http, PvCreateRequest req, SqlAccComWorker worker, CancellationToken ct) =>
{
    if (!IsAuthorized(http))
        return Results.Json(new { ok = false, error = "Unauthorized" }, statusCode: 401);

    try
    {
        return Results.Ok(await worker.CreatePaymentVoucherAsync(req, ct));
    }
    catch (ArgumentException ex)
    {
        return Results.Json(new { ok = false, error = ex.Message }, statusCode: 400);
    }
    catch (Exception ex)
    {
        return Results.Json(new { ok = false, error = ex.Message }, statusCode: 500);
    }
});

app.Run();
