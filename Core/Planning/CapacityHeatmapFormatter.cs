namespace SKSB_App.Core.Planning;

using System.Globalization;
using System.Net;
using System.Text;
using SKSB_App.Core.Types;

/// <summary>Pure, deterministic CSV / HTML renderers for a <see cref="CapacityForecastSummary"/>. No Excel/COM/WinForms/DB.</summary>
public static class CapacityHeatmapFormatter
{
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    // ===========================================================================
    // CSV
    // ===========================================================================

    public static string ToCsv(CapacityForecastSummary summary)
    {
        ArgumentNullException.ThrowIfNull(summary);
        var sb = new StringBuilder();
        sb.Append("Date,ResourceType,ResourceKey,IsPublicHoliday,IsNonWorkingDay,TotalSupply,LeaveCount,AvailableSupply,CommittedHardDemand,CommittedSoftDemand,RollingUrgentJobBuffer,UrgentJobBuffer,UsedManualBufferOverride,NetAvailable,ProjectedNetAvailable,UtilisationPct,MaxUtilisationPct,IsOverCapacity\r\n");
        foreach (var p in summary.Points)
        {
            // Text cells are CSV-escaped (and formula-neutralised); numeric/boolean cells are plain.
            var cells = new[]
            {
                Csv(p.Date.ToString("yyyy-MM-dd", Inv)), Csv(p.ResourceType.ToString()), Csv(p.ResourceKey),
                B(p.IsPublicHoliday), B(p.IsNonWorkingDay),
                N(p.TotalSupply), N(p.LeaveCount), N(p.AvailableSupply), N(p.CommittedHardDemand), N(p.CommittedSoftDemand),
                N(p.RollingUrgentJobBuffer), N(p.UrgentJobBuffer), B(p.UsedManualBufferOverride),
                N(p.NetAvailable), N(p.ProjectedNetAvailable), N(p.UtilisationPct), N(p.MaxUtilisationPct), B(p.IsOverCapacity)
            };
            sb.Append(string.Join(",", cells)).Append("\r\n");
        }
        return sb.ToString();
    }

    private static string B(bool v) => v ? "true" : "false";
    private static string N(decimal v) => v.ToString(Inv);
    private static string Csv(string s)
    {
        // Neutralise Excel formula injection, then apply RFC-4180 quoting.
        if (s.Length > 0 && s[0] is '=' or '+' or '-' or '@') s = "'" + s;
        return s.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0 ? "\"" + s.Replace("\"", "\"\"") + "\"" : s;
    }

    // ===========================================================================
    // HTML HEATMAP
    // ===========================================================================

    public static string ToHtmlHeatmap(CapacityForecastSummary summary, string title = "SKSB Resource Heatmap")
    {
        ArgumentNullException.ThrowIfNull(summary);
        static string E(string? s) => WebUtility.HtmlEncode(s ?? "");

        var points = summary.Points ?? Array.Empty<DailyResourceCapacityPoint>();
        var dates = points.Select(p => p.Date).Distinct().OrderBy(d => d).ToList();
        var groups = points
            .Where(p => p.ResourceType == PlanResourceType.Skill || p.ResourceType == PlanResourceType.Vehicle)
            .GroupBy(p => (p.ResourceType, Key: p.ResourceKey))
            .OrderBy(g => g.Key.ResourceType)
            .ThenBy(g => g.Key.Key, StringComparer.OrdinalIgnoreCase)
            .ToList();
        var peak = points.Count == 0 ? 0m : points.Max(p => p.UtilisationPct);

        var sb = new StringBuilder(16 * 1024);
        sb.Append("<!DOCTYPE html>\n<html lang=\"en\"><head><meta charset=\"utf-8\">")
          .Append("<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">")
          .Append("<title>").Append(E(title)).Append("</title><style>")
          .Append("body{font-family:Segoe UI,Arial,sans-serif;margin:16px;color:#1f2937;background:#fff}")
          .Append("h1{font-size:20px;margin:0 0 12px}")
          .Append(".kpi{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:14px}")
          .Append(".kpi div{background:#f3f4f6;border-radius:6px;padding:8px 14px;min-width:120px}")
          .Append(".kpi b{display:block;font-size:18px}.kpi span{font-size:11px;color:#6b7280;text-transform:uppercase}")
          .Append(".wrap{overflow-x:auto;border:1px solid #d1d5db}")
          .Append("table{border-collapse:separate;border-spacing:0;font-size:12px}")
          .Append("th,td{border-right:1px solid #e5e7eb;border-bottom:1px solid #e5e7eb;padding:4px 6px;text-align:center;white-space:nowrap}")
          .Append("thead th{background:#f9fafb;position:sticky;top:0;z-index:2}")
          .Append(".s1,.s2{position:sticky;background:#fff;text-align:left;z-index:1}")
          .Append("thead .s1,thead .s2{background:#f9fafb;z-index:3}")
          .Append(".s1{left:0;min-width:170px}.s2{left:170px;min-width:90px;text-align:right}.s3{min-width:90px;text-align:right}")
          .Append(".badge{display:inline-block;font-size:10px;padding:1px 6px;border-radius:8px;background:#e0e7ff;color:#3730a3;margin-right:6px}")
          .Append(".badge.v{background:#fef3c7;color:#92400e}")
          .Append(".ok{background:#bbf7d0}.warn{background:#fde68a}.bad{background:#fca5a5;font-weight:600}.off{background:#e5e7eb;color:#6b7280}")
          .Append(".note{margin-top:12px;font-size:12px;color:#4b5563;max-width:900px}")
          .Append("@media print{@page{size:A4 landscape;margin:8mm}body{margin:0}.wrap{overflow:visible;border:0}table{font-size:8px}th,td{padding:2px 3px}.s1,.s2,thead th{position:static}}")
          .Append("</style></head><body>");

        sb.Append("<h1>").Append(E(title)).Append("</h1><div class=\"kpi\">");
        Kpi(sb, "Date Range", $"{summary.StartDate.ToString("yyyy-MM-dd", Inv)} to {summary.EndDate.ToString("yyyy-MM-dd", Inv)}");
        Kpi(sb, "Tracked Resources", groups.Count.ToString(Inv));
        Kpi(sb, "Over-Capacity Cells", summary.OverCapacityPointCount.ToString(Inv));
        Kpi(sb, "Public Holidays", summary.PublicHolidayCount.ToString(Inv));
        Kpi(sb, "Peak Utilisation (%)", peak.ToString("0.#", Inv));
        sb.Append("</div><div class=\"wrap\"><table><thead><tr><th class=\"s1\">Resource</th><th class=\"s2\">Baseline Supply</th><th class=\"s3\">Rolling Urgent-Job Buffer</th>");
        foreach (var d in dates)
            sb.Append("<th>").Append(E(d.ToString("dd MMM", Inv))).Append("<br>").Append(E(d.ToString("ddd", Inv))).Append("</th>");
        sb.Append("</tr></thead><tbody>");

        foreach (var g in groups)
        {
            var byDate = g.GroupBy(p => p.Date).ToDictionary(x => x.Key, x => x.First());
            var ordered = g.OrderBy(p => p.Date).ToList();
            var baseline = (ordered.FirstOrDefault(p => !p.IsPublicHoliday && !p.IsNonWorkingDay) ?? ordered.First()).TotalSupply;
            summary.RollingBufferByResource.TryGetValue($"{g.Key.ResourceType}:{g.Key.Key}", out var rolling);
            var isVeh = g.Key.ResourceType == PlanResourceType.Vehicle;

            sb.Append("<tr><td class=\"s1\"><span class=\"badge").Append(isVeh ? " v" : "").Append("\">")
              .Append(isVeh ? "Vehicle" : "Skill").Append("</span>").Append(E(g.Key.Key)).Append("</td>")
              .Append("<td class=\"s2\">").Append(baseline.ToString("0.#", Inv)).Append("</td>")
              .Append("<td class=\"s3\">").Append(rolling.ToString("0.##", Inv)).Append("</td>");

            foreach (var d in dates)
            {
                if (!byDate.TryGetValue(d, out var p)) { sb.Append("<td class=\"off\">-</td>"); continue; }
                string cls, text;
                if (p.IsPublicHoliday || p.IsNonWorkingDay) { cls = "off"; text = p.IsPublicHoliday ? "PH" : "OFF"; }
                else
                {
                    cls = p.IsOverCapacity ? "bad" : p.UtilisationPct > 70m ? "warn" : "ok";
                    text = p.NetAvailable.ToString("0.#", Inv);
                }
                var tip = $"{p.Date.ToString("yyyy-MM-dd", Inv)} {p.ResourceType} {p.ResourceKey}\n" +
                          $"Supply: {p.TotalSupply.ToString("0.##", Inv)}\nLeave: {p.LeaveCount.ToString("0.##", Inv)}\n" +
                          $"Hard: {p.CommittedHardDemand.ToString("0.##", Inv)}\nSoft: {p.CommittedSoftDemand.ToString("0.##", Inv)}\n" +
                          $"Urgent Buffer: {p.UrgentJobBuffer.ToString("0.##", Inv)}\nUtil%: {p.UtilisationPct.ToString("0.#", Inv)}\n" +
                          $"Max%: {p.MaxUtilisationPct.ToString("0.#", Inv)}\nManual Override: {(p.UsedManualBufferOverride ? "Yes" : "No")}";
                sb.Append("<td class=\"").Append(cls).Append("\" title=\"").Append(E(tip)).Append("\">").Append(E(text)).Append("</td>");
            }
            sb.Append("</tr>");
        }

        sb.Append("</tbody></table></div>")
          .Append("<p class=\"note\">Each cell shows net available capacity after committed hard demand and the Daily Urgent-Job Buffer. ")
          .Append("The buffer is the average number of this resource actually used per working day over the recent rolling window (public holidays and non-working days excluded), ")
          .Append("plus any configured safety percentage, and is held back every working day so urgent jobs can be absorbed. ")
          .Append("Green: up to 70% utilised. Amber: above 70%. Red: over capacity. Grey: public holiday (PH) or non-working day (OFF).</p>")
          .Append("</body></html>");
        return sb.ToString();
    }

    private static void Kpi(StringBuilder sb, string label, string value) =>
        sb.Append("<div><span>").Append(WebUtility.HtmlEncode(label)).Append("</span><b>").Append(WebUtility.HtmlEncode(value)).Append("</b></div>");
}
