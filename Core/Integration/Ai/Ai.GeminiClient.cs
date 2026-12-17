namespace SKSB_App.Core.Integration.Ai;

using System.Collections.Concurrent;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using SKSB_App.Core.Diagnostics;

/// <summary>
/// Minimal Google Gemini REST client (no extra NuGet packages). The API key is sent only in the
/// <c>x-goog-api-key</c> header so it never appears in a URL or log line.
/// </summary>
public static class GeminiClient
{
    private const string BaseUrl = "https://generativelanguage.googleapis.com/v1beta/models/";
    private const int MaxDocumentBytes = 20 * 1024 * 1024;
    private const int MaxImageEdge = 1600;

    private static readonly HashSet<string> SupportedMimeTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        "application/pdf", "image/jpeg", "image/png", "image/webp"
    };

    private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(90) };

    /// <summary>Models that rejected <c>thinkingConfig</c> (HTTP 400 mentioning "thinking"); skipped on later calls.</summary>
    private static readonly ConcurrentDictionary<string, bool> _modelsWithoutThinkingBudget = new(StringComparer.OrdinalIgnoreCase);

    private static bool IsThinkingRejection(string msg) =>
        msg.Contains("thinking", StringComparison.OrdinalIgnoreCase)
        || msg.Contains("invalid argument", StringComparison.OrdinalIgnoreCase);

    /// <summary>Builds <c>generationConfig</c>; Gemini 3/4 use <c>thinkingLevel</c> and no longer accepts <c>temperature</c>.</summary>
    private static JsonObject BuildGenerationConfig(string modelName, JsonObject? responseSchema, int maxOutputTokens, bool withThinkingCfg)
    {
        bool usesThinkingLevel = modelName.StartsWith("gemini-4", StringComparison.OrdinalIgnoreCase)
            || modelName.StartsWith("gemini-3", StringComparison.OrdinalIgnoreCase);
        var gen = new JsonObject
        {
            ["maxOutputTokens"] = maxOutputTokens,
            ["responseMimeType"] = "application/json"
        };
        if (!usesThinkingLevel) gen["temperature"] = 0;
        if (responseSchema != null) gen["responseSchema"] = responseSchema.DeepClone();
        if (withThinkingCfg)
            gen["thinkingConfig"] = usesThinkingLevel
                ? new JsonObject { ["thinkingLevel"] = "low" }
                : new JsonObject { ["thinkingBudget"] = 0 };
        return gen;
    }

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
        => ExtractJsonFromDocumentAsync(apiKey, model, pdfBytes, "application/pdf", prompt, null, null, 8192, ct);

    /// <summary>PDF extraction with a separate system instruction, response schema and output-token cap.</summary>
    public static Task<string> ExtractJsonFromPdfAsync(string apiKey, string model, byte[] pdfBytes, string prompt,
        string? systemInstruction, JsonObject? responseSchema = null, int maxOutputTokens = 8192, CancellationToken ct = default)
        =>ExtractJsonFromDocumentAsync(apiKey, model, pdfBytes, "application/pdf", prompt, systemInstruction, responseSchema, maxOutputTokens, ct);

    /// <summary>Backward-compatible overload (no system instruction / schema).</summary>
    public static Task<string> ExtractJsonFromDocumentAsync(string apiKey, string model, byte[] fileBytes, string mimeType, string prompt, CancellationToken ct = default)
        => ExtractJsonFromDocumentAsync(apiKey, model, fileBytes, mimeType, prompt, null, null, 8192, ct);

    /// <summary>
    /// Sends a PDF or image (<c>application/pdf</c>, <c>image/jpeg</c>, <c>image/png</c>, <c>image/webp</c>; max 20 MB)
    /// + <paramref name="prompt"/> and returns the model's JSON text. When <paramref name="systemInstruction"/> is given it is
    /// sent in the trusted <c>systemInstruction</c> role; only the untrusted file and a minimal user text go in <c>contents</c>.
    /// </summary>
    public static async Task<string> ExtractJsonFromDocumentAsync(string apiKey, string model, byte[] fileBytes, string mimeType, string prompt,
        string? systemInstruction, JsonObject? responseSchema = null, int maxOutputTokens = 8192, CancellationToken ct = default,
        AiUserSignature? userSignature = null)
    {
        var sig = userSignature ?? AiUserSignature.RequireCurrent();
        if (sig.UserId <= 0) throw new InvalidOperationException("User signature is required for all AI calls.");

        string mime =(mimeType ?? string.Empty).Trim().ToLowerInvariant();
        if (mime == "image/jpg") mime = "image/jpeg";
        bool isPdf = mime == "application/pdf";
        string kind = isPdf ? "PDF" : "image";

        if (string.IsNullOrWhiteSpace(apiKey))
            throw new InvalidOperationException("Document reader service is not configured.");
        if (!SupportedMimeTypes.Contains(mime))
            throw new InvalidOperationException($"Unsupported file type '{mimeType}'. Use a PDF, JPG, PNG or WEBP file.");
        if (fileBytes == null || fileBytes.Length == 0)
            throw new InvalidOperationException($"The selected {kind} file is empty.");
        if (fileBytes.Length > MaxDocumentBytes)
            throw new InvalidOperationException(
                $"The {kind} is {fileBytes.Length / (1024.0 * 1024.0):N1} MB; the import limit is 20 MB. Please compress or split the file.");

        string modelName = string.IsNullOrWhiteSpace(model) ? AiSettingsRepository.DefaultGeminiModel : model.Trim();
        string url = $"{BaseUrl}{Uri.EscapeDataString(modelName)}:generateContent";

        var (sendBytes, sendMime) = PrepareDocumentForRequest(fileBytes, mime);
        string base64 = Convert.ToBase64String(sendBytes);
        bool hasSystem = !string.IsNullOrWhiteSpace(systemInstruction);
        string userText = hasSystem
            ? (string.IsNullOrWhiteSpace(prompt) ? "Extract." : prompt)
            : prompt ?? string.Empty;
        systemInstruction = AiUserSignature.InjectIntoSystemInstruction(systemInstruction, sig);

        string BuildBody(bool withThinkingCfg)
        {
            var gen = BuildGenerationConfig(modelName, responseSchema, maxOutputTokens, withThinkingCfg);

            var body = new JsonObject
            {
                ["contents"] = new JsonArray
                {
                    new JsonObject
                    {
                        ["role"] = "user",
                        ["parts"] = new JsonArray
                        {
                            new JsonObject { ["inline_data"] = new JsonObject { ["mime_type"] = sendMime, ["data"] = base64 } },
                            new JsonObject { ["text"] = userText }
                        }
                    }
                },
                ["generationConfig"] = gen
            };
            body["systemInstruction"] = new JsonObject { ["parts"] = new JsonArray { new JsonObject { ["text"] = systemInstruction } } };
            return body.ToJsonString();
        }

        async Task<(bool Ok, int Status, string Reason, string Text)> SendAsync(bool withThinkingCfg)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, url)
            {
                Content = new StringContent(BuildBody(withThinkingCfg), Encoding.UTF8, "application/json")
            };
            request.Headers.TryAddWithoutValidation("x-goog-api-key", apiKey.Trim());
            try
            {
                using var response = await _http.SendAsync(request, ct).ConfigureAwait(false);
                string t = await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
                return (response.IsSuccessStatusCode, (int)response.StatusCode, response.ReasonPhrase ?? string.Empty, t);
            }
            catch (TaskCanceledException) when (!ct.IsCancellationRequested)
            {
                throw new InvalidOperationException("The document reading request timed out after 90 seconds. Please try again.");
            }
            catch (HttpRequestException ex)
            {
                throw new InvalidOperationException($"Could not reach the document reader service: {ex.Message}");
            }
        }

        bool useThinkingCfg = !_modelsWithoutThinkingBudget.ContainsKey(modelName);
        var res = await SendAsync(useThinkingCfg).ConfigureAwait(false);
        if (!res.Ok && res.Status == 400 && useThinkingCfg
            && IsThinkingRejection(TryReadErrorMessage(res.Text)))
        {
            _modelsWithoutThinkingBudget[modelName] = true;
            res = await SendAsync(false).ConfigureAwait(false);
        }

        if (!res.Ok)
        {
            string detail = TryReadErrorMessage(res.Text);
            throw new InvalidOperationException(
                $"Document reading failed ({res.Status} {res.Reason})" + (detail.Length > 0 ? $": {detail}" : "."));
        }

        LogUsage(modelName, res.Text, sig);

        string? json = TryReadCandidateText(res.Text);
        if (string.IsNullOrWhiteSpace(json))
            throw new InvalidOperationException("Could not read the document (it may be unreadable or unsupported).");

        return StripCodeFences(json);
    }

    /// <summary>Text-only JSON generation (no document); same endpoint, retry and parsing rules as document extraction.</summary>
    public static async Task<string> GenerateJsonAsync(string apiKey, string model, string prompt, string? systemInstruction = null,
        JsonObject? responseSchema = null, int maxOutputTokens = 8192, CancellationToken ct = default,
        AiUserSignature? userSignature = null)
    {
        var sig = userSignature ?? AiUserSignature.RequireCurrent();
        if (sig.UserId <= 0) throw new InvalidOperationException("User signature is required for all AI calls.");

        if (string.IsNullOrWhiteSpace(apiKey))
            throw new InvalidOperationException("AI service is not configured.");

        string modelName = string.IsNullOrWhiteSpace(model) ? AiSettingsRepository.DefaultGeminiModel : model.Trim();
        string url = $"{BaseUrl}{Uri.EscapeDataString(modelName)}:generateContent";
        systemInstruction = AiUserSignature.InjectIntoSystemInstruction(systemInstruction, sig);

        string BuildBody(bool withThinkingCfg)
        {
            var gen = BuildGenerationConfig(modelName, responseSchema, maxOutputTokens, withThinkingCfg);

            var body = new JsonObject
            {
                ["contents"] = new JsonArray
                {
                    new JsonObject
                    {
                        ["role"] = "user",
                        ["parts"] = new JsonArray { new JsonObject { ["text"] = prompt ?? string.Empty } }
                    }
                },
                ["generationConfig"] = gen
            };
            body["systemInstruction"] = new JsonObject { ["parts"] = new JsonArray { new JsonObject { ["text"] = systemInstruction } } };
            return body.ToJsonString();
        }

        async Task<(bool Ok, int Status, string Reason, string Text)> SendAsync(bool withThinkingCfg)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, url)
            {
                Content = new StringContent(BuildBody(withThinkingCfg), Encoding.UTF8, "application/json")
            };
            request.Headers.TryAddWithoutValidation("x-goog-api-key", apiKey.Trim());
            try
            {
                using var response = await _http.SendAsync(request, ct).ConfigureAwait(false);
                string t = await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
                return (response.IsSuccessStatusCode, (int)response.StatusCode, response.ReasonPhrase ?? string.Empty, t);
            }
            catch (TaskCanceledException) when (!ct.IsCancellationRequested)
            {
                throw new InvalidOperationException("The AI request timed out after 90 seconds. Please try again.");
            }
            catch (HttpRequestException ex)
            {
                throw new InvalidOperationException($"Could not reach the AI service: {ex.Message}");
            }
        }

        bool useThinkingCfg = !_modelsWithoutThinkingBudget.ContainsKey(modelName);
        var res = await SendAsync(useThinkingCfg).ConfigureAwait(false);
        if (!res.Ok && res.Status == 400 && useThinkingCfg
            && IsThinkingRejection(TryReadErrorMessage(res.Text)))
        {
            _modelsWithoutThinkingBudget[modelName] = true;
            res = await SendAsync(false).ConfigureAwait(false);
        }

        if (!res.Ok)
        {
            string detail = TryReadErrorMessage(res.Text);
            throw new InvalidOperationException(
                $"AI request failed ({res.Status} {res.Reason})" + (detail.Length > 0 ? $": {detail}" : "."));
        }

        LogUsage(modelName, res.Text, sig);

        string? json = TryReadCandidateText(res.Text);
        if (string.IsNullOrWhiteSpace(json))
            throw new InvalidOperationException("The AI service returned an empty response.");

        return StripCodeFences(json);
    }

    /// <summary>
    /// Downscales oversized JPEG/PNG to a 1600px longest edge. Affects only the in-memory copy sent to Gemini
    /// (box_2d is normalized 0..1000, so it maps identically to the original). Falls back to the original on any failure.
    /// </summary>
    private static (byte[] Bytes, string Mime) PrepareDocumentForRequest(byte[] fileBytes, string mime)
    {
        if (mime != "image/jpeg" && mime != "image/png") return (fileBytes, mime);
        try
        {
            using var ms = new MemoryStream(fileBytes);
            using var img = Image.FromStream(ms);
            int longest = Math.Max(img.Width, img.Height);
            if (longest <= MaxImageEdge) return (fileBytes, mime);

            double scale = (double)MaxImageEdge / longest;
            int w = Math.Max(1, (int)Math.Round(img.Width * scale));
            int h = Math.Max(1, (int)Math.Round(img.Height * scale));
            using var bmp = new Bitmap(w, h);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.SmoothingMode = SmoothingMode.HighQuality;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.DrawImage(img, 0, 0, w, h);
            }

            var codec = ImageCodecInfo.GetImageEncoders().FirstOrDefault(c => c.FormatID == ImageFormat.Jpeg.Guid);
            if (codec == null) return (fileBytes, mime);
            using var ep = new EncoderParameters(1);
            ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 82L);
            using var outMs = new MemoryStream();
            bmp.Save(outMs, codec, ep);
            byte[] resized = outMs.ToArray();
            return resized.Length < fileBytes.Length ? (resized, "image/jpeg") : (fileBytes, mime);
        }
        catch
        {
            return (fileBytes, mime);
        }
    }

    private static void LogUsage(string modelName, string responseJson, AiUserSignature sig)
    {
        try
        {
            using var doc = JsonDocument.Parse(responseJson);
            if (!doc.RootElement.TryGetProperty("usageMetadata", out var u)) return;
            long Get(string n) => u.TryGetProperty(n, out var v) && v.ValueKind == JsonValueKind.Number && v.TryGetInt64(out long l) ? l : 0;
            AppLogger.Info($"[GeminiClient] user={sig.Username}(uid={sig.UserId}) model={modelName} tokens: in={Get("promptTokenCount")} out={Get("candidatesTokenCount")} think={Get("thoughtsTokenCount")} total={Get("totalTokenCount")}");
        }
        catch (JsonException) { }
    }

    /// <summary>
    /// Makes AI-extracted text safe for one Excel cell: strips control chars, collapses spaces, neutralises leading
    /// formula triggers (<c>= + @</c>, or <c>-</c> before a non-digit) and truncates to <paramref name="maxLength"/>.
    /// </summary>
    public static string SanitizeExcelText(string? value, int maxLength = 200)
    {
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;

        var sb = new StringBuilder(value.Length);
        bool lastSpace = false;
        foreach (char ch in value)
        {
            char c = ch < 0x20 || ch == 0x7F ? ' ' : ch;
            if (c == ' ')
            {
                if (lastSpace) continue;
                lastSpace = true;
            }
            else lastSpace = false;
            sb.Append(c);
        }

        string s = sb.ToString().Trim();
        while (s.Length > 0 && (s[0] is '=' or '+' or '@' || (s[0] == '-' && (s.Length == 1 || !char.IsDigit(s[1])))))
            s = s[1..].Trim();

        return maxLength > 0 && s.Length > maxLength ? s[..maxLength] : s;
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
                if (part.TryGetProperty("thought", out var th) && th.ValueKind == JsonValueKind.True) continue;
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
