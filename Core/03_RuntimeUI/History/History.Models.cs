namespace SKSB_App.Core.RuntimeUI.History;

using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;

/// <summary>Response of <c>GET /api/history/cell</c>.</summary>
public sealed class CellHistoryResponse
{
    [JsonPropertyName("tableKey")] public string? TableKey { get; set; }
    [JsonPropertyName("rowKey")] public string? RowKey { get; set; }
    [JsonPropertyName("field")] public string? Field { get; set; }
    [JsonPropertyName("total")] public int Total { get; set; }
    [JsonPropertyName("offset")] public int Offset { get; set; }
    [JsonPropertyName("limit")] public int Limit { get; set; }
    [JsonPropertyName("hasMore")] public bool HasMore { get; set; }
    [JsonPropertyName("items")] public List<CellHistoryItem> Items { get; set; } = new();
}

/// <summary>
/// Accepts ISO-8601 and PostgreSQL-formatted timestamps (e.g. <c>2026-12-09 08:05:48.046924+00</c>).
/// Unparseable or non-string values become <c>null</c> instead of throwing.
/// </summary>
internal sealed class FlexibleDateTimeOffsetConverter : JsonConverter<DateTimeOffset?>
{
    // "YYYY-MM-DDTHH:mm[:ss[.fff]]" followed by a bare "±HH" offset.
    private static readonly Regex BareHourOffset = new(
        @"^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?)([+-]\d{2})$", RegexOptions.CultureInvariant);

    public override DateTimeOffset? Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
    {
        switch (reader.TokenType)
        {
            case JsonTokenType.Null:
                return null;

            case JsonTokenType.String:
                string? s = reader.GetString();
                if (string.IsNullOrWhiteSpace(s)) return null;
                s = s.Trim();

                if (DateTimeOffset.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var dto))
                    return dto;

                // PostgreSQL style: space instead of 'T', and "+00" instead of "+00:00".
                string normalized = s.Replace(' ', 'T');
                normalized = BareHourOffset.Replace(normalized, "$1$2:00");
                if (DateTimeOffset.TryParse(normalized, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out dto))
                    return dto;

                return null;

            default:
                reader.Skip();
                return null;
        }
    }

    public override void Write(Utf8JsonWriter writer, DateTimeOffset? value, JsonSerializerOptions options)
    {
        if (value.HasValue) writer.WriteStringValue(value.Value.ToString("O", CultureInfo.InvariantCulture));
        else writer.WriteNullValue();
    }
}

public sealed class CellHistoryItem
{
    /// <summary>"add", "mod" or "del".</summary>
    [JsonPropertyName("action")] public string? Action { get; set; }
    [JsonPropertyName("by")] public string? By { get; set; }
    [JsonPropertyName("at")][JsonConverter(typeof(FlexibleDateTimeOffsetConverter))] public DateTimeOffset? At { get; set; }
    [JsonPropertyName("via")] public string? Via { get; set; }
    [JsonPropertyName("source")] public string? Source { get; set; }
    [JsonPropertyName("sourceFile")] public string? SourceFile { get; set; }
    [JsonPropertyName("apprBy")] public string? ApprovedBy { get; set; }
    [JsonPropertyName("apprVia")] public string? ApprovedVia { get; set; }
    [JsonPropertyName("field")] public string? Field { get; set; }
    [JsonPropertyName("oldValue")] public string? OldValue { get; set; }
    [JsonPropertyName("newValue")] public string? NewValue { get; set; }
}
