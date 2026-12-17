namespace SKSB_App.Core.RuntimeUI.AiSearch;

using ExcelDna.Integration;
using SKSB_App.Core.Integration.Ai;
using SKSB_App.Core.Integration.Auth;

public enum SearchHitKind { Button, Header, Data }

public sealed record DeterministicSearchHit(
    SearchHitKind Kind,
    string Id,
    string Title,
    string Subtitle,
    string? SheetName = null,
    string? TableName = null,
    int ColumnIndex = 0,
    string? ManagerKey = null,
    string? TargetDate = null,
    Action? Invoke = null);

/// <summary>Tier-1 instant, deterministic, read-only search over buttons, workbook headers and gatekeeper data.</summary>
public static class DeterministicIndex
{
    private static bool Matches(string query, DeterministicSearchHit h)
        => (h.Title?.Contains(query, StringComparison.OrdinalIgnoreCase) ?? false)
        || (h.Subtitle?.Contains(query, StringComparison.OrdinalIgnoreCase) ?? false)
        || (h.Id?.Contains(query, StringComparison.OrdinalIgnoreCase) ?? false);

    private static List<DeterministicSearchHit> Filter(string query, IReadOnlyList<DeterministicSearchHit> src, int max)
    {
        query = (query ?? string.Empty).Trim();
        if (query.Length == 0 || src == null) return new();
        return src.Where(h => Matches(query, h)).Take(Math.Max(1, max)).ToList();
    }

    public static List<DeterministicSearchHit> SearchButtons(string query, IReadOnlyList<DeterministicSearchHit> registeredButtons, int max = 8)
        => Filter(query, registeredButtons, max);

    public static List<DeterministicSearchHit> SearchHeaders(string query, IReadOnlyList<DeterministicSearchHit> headers, int max = 8)
        => Filter(query, headers, max);

    /// <summary>Read-only snapshot of every table header in the active workbook. Must be called on the Excel thread.</summary>
    public static List<DeterministicSearchHit> SnapshotActiveWorkbookHeaders()
    {
        var list = new List<DeterministicSearchHit>();
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic wb = app.ActiveWorkbook;
            if (wb == null) return list;

            foreach (dynamic ws in wb.Worksheets)
            {
                string sheet = ws.Name;
                foreach (dynamic lo in ws.ListObjects)
                {
                    string table = lo.Name;
                    int col = 0;
                    foreach (dynamic c in lo.HeaderRowRange.Cells)
                    {
                        col++;
                        string header = (Convert.ToString(c.Value2) ?? string.Empty).Trim();
                        if (header.Length == 0) continue;
                        list.Add(new DeterministicSearchHit(SearchHitKind.Header, $"{sheet}|{table}|{col}", header,
                            $"{sheet} › {table}", sheet, table, col));
                    }
                }
            }
        }
        catch
        {
            // No workbook / COM busy: return what we have.
        }
        return list;
    }

    public static async Task<List<DeterministicSearchHit>> SearchDataAsync(int userId, string query, int max = 10, CancellationToken ct = default)
    {
        var result = new List<DeterministicSearchHit>();
        query = (query ?? string.Empty).Trim();
        if (query.Length == 0) return result;

        var resp = await AiGatekeeperClient.QuickSearchAsync(userId, query, max, ct).ConfigureAwait(false);
        foreach (var h in resp.Hits.Take(Math.Max(1, max)))
        {
            string title = h.Title ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(h.Id) && !title.Contains(h.Id, StringComparison.OrdinalIgnoreCase))
                title = $"{h.Id} — {title}";

            string raw = (h.Subtitle ?? h.Kind ?? string.Empty).Trim();
            string managerName = string.IsNullOrWhiteSpace(h.ManagerKey) ? string.Empty : (ManagerKeys.DisplayName(h.ManagerKey) ?? string.Empty);
            string subtitle = managerName.Length == 0 || raw.StartsWith(managerName, StringComparison.OrdinalIgnoreCase)
                ? raw
                : raw.Length == 0 ? managerName : $"{managerName} · {raw}";

            result.Add(new DeterministicSearchHit(SearchHitKind.Data, h.Id, title, subtitle,
                ManagerKey: h.ManagerKey, TargetDate: h.TargetDate));
        }
        return result;
    }
}
