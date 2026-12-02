namespace SKSB_App.Core.Integration.Ai;

using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

/// <summary>
/// Minimal Google Gemini REST client (no extra NuGet packages). The API key is sent only in the
/// <c>x-goog-api-key</c> header so it never appears in a URL or log line.
/// </summary>
public static class GeminiClient
{
    private const string BaseUrl = "https://generativelanguage.googleapis.com/v1beta/models/";
    private const int MaxDocumentBytes = 20 * 1024 * 1024;

    private static readonly HashSet<string> SupportedMimeTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        "application/pdf", "image/jpeg", "image/png", "image/webp"
    };

    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(90) };

    /// <summary>MIME type for a supported AI-import file extension (.pdf / .jpg / .jpeg / .png / .webp); null otherwise.</summary>
    public static string? GetDocumentMimeType(string path) => Path.GetExtension(path ?? string.Empty).ToLowerInvariant() switch
    {
        ".pdf" => "application/pdf",
        ".jpg" or ".jpeg" => "image/jpeg",
        ".png" => "image/png",
        ".webp" => "image/webp",
        _ => null
    };

    /// <summary>Sends <paramref name="pdfBytes"/> + <paramref name="prompt"/> and returns the model's JSON text.</summary>
    public static Task<string> ExtractJsonFromPdfAsync(string apiKey, string model, byte[] pdfBytes, string prompt, CancellationToken ct = default)
        => ExtractJsonFromDocumentAsync(apiKey, model, pdfBytes, "application/pdf", prompt, ct);

    /// <summary>
    /// Sends a PDF or image (<c>application/pdf</c>, <c>image/jpeg</c>, <c>image/png</c>, <c>image/webp</c>; max 20 MB)
    /// + <paramref name="prompt"/> and returns the model's JSON text.
    /// </summary>
    public static async Task<string> ExtractJsonFromDocumentAsync(string apiKey, string model, byte[] fileBytes, string mimeType, string prompt, CancellationToken ct = default)
    {
        string mime = (mimeType ?? string.Empty).Trim().ToLowerInvariant();
        if (mime == "image/jpg") mime = "image/jpeg";
        bool isPdf = mime == "application/pdf";
        string kind = isPdf ? "PDF" : "image";

        if (string.IsNullOrWhiteSpace(apiKey))
            throw new InvalidOperationException("Gemini API key is not configured.");
        if (!SupportedMimeTypes.Contains(mime))
            throw new InvalidOperationException($"Unsupported file type '{mimeType}'. Use a PDF, JPG, PNG or WEBP file.");
        if (fileBytes == null || fileBytes.Length == 0)
            throw new InvalidOperationException($"The selected {kind} file is empty.");
        if (fileBytes.Length > MaxDocumentBytes)
            throw new InvalidOperationException(
                $"The {kind} is {fileBytes.Length / (1024.0 * 1024.0):N1} MB; the AI import limit is 20 MB. Please compress or split the file.");

        string modelName = string.IsNullOrWhiteSpace(model) ? AiSettingsRepository.DefaultGeminiModel : model.Trim();
        string url = $"{BaseUrl}{Uri.EscapeDataString(modelName)}:generateContent";

        var body = new JsonObject
        {
            ["contents"] = new JsonArray
            {
                new JsonObject
                {
                    ["parts"] = new JsonArray
                    {
                        new JsonObject
                        {
                            ["inline_data"] = new JsonObject
                            {
                                ["mime_type"] = mime,
                                ["data"] = Convert.ToBase64String(fileBytes)
                            }
                        },
                        new JsonObject { ["text"] = prompt ?? string.Empty }
                    }
                }
            },
            ["generationConfig"] = new JsonObject
            {
                ["temperature"] = 0.1,
                ["responseMimeType"] = "application/json"
            }
        };

        using var request = new HttpRequestMessage(HttpMethod.Post, url)
        {
            Content = new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json")
        };
        request.Headers.TryAddWithoutValidation("x-goog-api-key", apiKey.Trim());

        HttpResponseMessage response;
        try
        {
            response = await _http.SendAsync(request, ct).ConfigureAwait(false);
        }
        catch (TaskCanceledException) when (!ct.IsCancellationRequested)
        {
            throw new InvalidOperationException("The Gemini request timed out after 90 seconds. Please try again.");
        }
        catch (HttpRequestException ex)
        {
            throw new InvalidOperationException($"Could not reach the Gemini service: {ex.Message}");
        }

        using (response)
        {
            string text = await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);

            if (!response.IsSuccessStatusCode)
            {
                string detail = TryReadErrorMessage(text);
                throw new InvalidOperationException(
                    $"Gemini request failed ({(int)response.StatusCode} {response.ReasonPhrase})" +
                    (detail.Length > 0 ? $": {detail}" : "."));
            }

            string? json = TryReadCandidateText(text);
            if (string.IsNullOrWhiteSpace(json))
                throw new InvalidOperationException("Gemini returned an empty response (the document may have been blocked or unreadable).");

            return StripCodeFences(json);
        }
    }

    private static string? TryReadCandidateText(string responseJson)
    {
        try
        {
            using var doc = JsonDocument.Parse(responseJson);
            if (!doc.RootElement.TryGetProperty("candidates", out var candidates)
                || candidates.ValueKind != JsonValueKind.Array || candidates.GetArrayLength() == 0)
                return null;

            var first = candidates[0];
            if (!first.TryGetProperty("content", out var content)
                || !content.TryGetProperty("parts", out var parts)
                || parts.ValueKind != JsonValueKind.Array)
                return null;

            var sb = new StringBuilder();
            foreach (var part in parts.EnumerateArray())
            {
                if (part.TryGetProperty("text", out var t) && t.ValueKind == JsonValueKind.String)
                    sb.Append(t.GetString());
            }
            return sb.ToString();
        }
        catch (JsonException)
        {
            return null;
        }
    }

    private static string TryReadErrorMessage(string responseJson)
    {
        try
        {
            using var doc = JsonDocument.Parse(responseJson);
            if (doc.RootElement.TryGetProperty("error", out var error)
                && error.TryGetProperty("message", out var msg)
                && msg.ValueKind == JsonValueKind.String)
            {
                string m = (msg.GetString() ?? string.Empty).Trim();
                return m.Length > 300 ? m[..300] + "…" : m;
            }
        }
        catch (JsonException) { }
        return string.Empty;
    }

    private static string StripCodeFences(string text)
    {
        string t = text.Trim();
        if (!t.StartsWith("```", StringComparison.Ordinal)) return t;

        int firstNewline = t.IndexOf('\n');
        if (firstNewline >= 0) t = t[(firstNewline + 1)..];
        int lastFence = t.LastIndexOf("```", StringComparison.Ordinal);
        if (lastFence >= 0) t = t[..lastFence];
        return t.Trim();
    }
}
