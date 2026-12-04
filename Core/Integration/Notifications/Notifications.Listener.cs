namespace SKSB_App.Core.Integration.Notifications;

using Npgsql;
using SKSB_App.Core.Integration.Database;

/// <summary>Dedicated PG LISTEN connection that raises <see cref="SignalReceived"/> when this user is targeted.</summary>
public sealed class NotificationListener : IDisposable
{
    private readonly int _userId;
    private readonly CancellationTokenSource _cts = new();
    private Task? _loop;
    private int _disposed;

    public event Action? SignalReceived;

    public NotificationListener(int userId) => _userId = userId;

    public void Start()
    {
        if (_loop != null || _disposed != 0) return;
        var ct = _cts.Token;
        _loop = Task.Run(() => RunAsync(ct));
    }

    private async Task RunAsync(CancellationToken ct)
    {
        int[] backoff = { 3, 10, 30 };
        int attempt = 0;
        while (!ct.IsCancellationRequested)
        {
            try
            {
                ServerEnvironment.GuardConnection();
                var csb = new NpgsqlConnectionStringBuilder(PostgreSqlService.DefaultConnectionString)
                {
                    KeepAlive = 30,
                    Pooling = false,
                    Timeout = 10,
                    CommandTimeout = 0
                };
                await using var conn = new NpgsqlConnection(csb.ConnectionString);
                await conn.OpenAsync(ct);
                conn.Notification += OnNotification;
                await using (var cmd = new NpgsqlCommand($"LISTEN {NotificationsRepository.NotifyChannel};", conn))
                    await cmd.ExecuteNonQueryAsync(ct);
                attempt = 0;
                while (!ct.IsCancellationRequested)
                    await conn.WaitAsync(ct);
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested)
            {
                break;
            }
            catch
            {
                // dropped / offline: fall through to backoff
            }

            try
            {
                await Task.Delay(TimeSpan.FromSeconds(backoff[Math.Min(attempt, backoff.Length - 1)]), ct);
            }
            catch (OperationCanceledException)
            {
                break;
            }
            attempt++;
        }
    }

    private void OnNotification(object sender, NpgsqlNotificationEventArgs e)
    {
        try
        {
            string payload = e.Payload ?? string.Empty;
            string me = _userId.ToString();
            foreach (var part in payload.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                if (part == "*" || part == me)
                {
                    SignalReceived?.Invoke();
                    return;
                }
            }
        }
        catch
        {
        }
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
        try { _cts.Cancel(); } catch { }
        // CTS is intentionally left for the loop to observe; disposing it here could race with the running task.
    }
}
