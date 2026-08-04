using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace WordstatCollector;

internal sealed class WordstatApiClient : IDisposable
{
    private const string BaseUrl = "https://searchapi.api.cloud.yandex.net/v2/wordstat";
    private readonly HttpClient _httpClient;
    private readonly CacheStore _cache;
    private readonly JsonSerializerOptions _jsonOptions = new() { PropertyNameCaseInsensitive = true };
    private DateTime _lastRequestAt = DateTime.MinValue;

    public WordstatApiClient(CacheStore cache)
    {
        _cache = cache;
        _httpClient = new HttpClient { Timeout = TimeSpan.FromSeconds(90) };
    }

    public TimeSpan RequestDelay { get; set; } = TimeSpan.FromSeconds(40);

    public async Task<IReadOnlyList<RegionNode>> GetRegionsTreeAsync(
        string folderId,
        string apiKey,
        CancellationToken cancellationToken)
    {
        using var document = await PostForJsonAsync(
            $"{BaseUrl}/getRegionsTree",
            new { folderId },
            apiKey,
            cancellationToken,
            useRateDelay: false);

        if (!document.RootElement.TryGetProperty("regions", out var regionsElement))
        {
            throw new InvalidOperationException("Wordstat API не вернул дерево регионов.");
        }

        return ParseRegionArray(regionsElement);
    }

    public async Task<WordstatTopResponse> GetTopAsync(
        string folderId,
        string apiKey,
        string phrase,
        IReadOnlyList<string> regionIds,
        int numPhrases,
        CancellationToken cancellationToken)
    {
        var normalizedRegions = regionIds.Where(id => !string.IsNullOrWhiteSpace(id)).OrderBy(id => id).ToArray();
        var cacheKey = $"{folderId}|{string.Join(',', normalizedRegions)}|{numPhrases}|{phrase}";
        if (_cache.TryGet(cacheKey, out var cached))
        {
            return cached;
        }

        var body = new
        {
            phrase,
            numPhrases = numPhrases.ToString(),
            regions = normalizedRegions,
            devices = new[] { "DEVICE_ALL" },
            folderId
        };

        using var document = await PostForJsonAsync(
            $"{BaseUrl}/topRequests",
            body,
            apiKey,
            cancellationToken,
            useRateDelay: true);

        var response = document.RootElement.Deserialize<WordstatTopResponse>(_jsonOptions)
                       ?? throw new InvalidOperationException("Не удалось разобрать ответ Wordstat API.");

        _cache.Put(cacheKey, response);
        return response;
    }

    public static string BuildBroadPhrase(string phrase) => NormalizePhrase(phrase);

    public static string BuildPhrasePhrase(string phrase)
    {
        var normalized = NormalizePhrase(phrase);
        return string.IsNullOrWhiteSpace(normalized) ? phrase : $"\"{normalized}\"";
    }

    public static string BuildExactPhrase(string phrase)
    {
        var stopWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "в", "во", "на", "по", "с", "со", "из", "за", "для", "к", "ко", "у",
            "о", "об", "обо", "от", "до", "под", "при", "без", "через", "и", "или",
            "а", "но", "же", "ли", "бы", "не"
        };

        var words = Regex.Matches(phrase, @"[\p{L}\p{N}]+")
            .Select(match => match.Value)
            .Where(value => !string.IsNullOrWhiteSpace(value))
            .ToArray();

        if (words.Length == 0)
        {
            return phrase;
        }

        var prepared = words.Select(word => stopWords.Contains(word) ? $"+{word}" : $"!{word}");
        return $"\"[{string.Join(' ', prepared)}]\"";
    }

    public static Dictionary<string, RegionNode> FlattenRegions(IReadOnlyList<RegionNode> roots)
    {
        var result = new Dictionary<string, RegionNode>(StringComparer.OrdinalIgnoreCase);
        foreach (var root in roots)
        {
            AddRegionRecursive(root, result);
        }

        return result;
    }

    public static RegionNode? FindRegion(IReadOnlyList<RegionNode> roots, string requestedName)
    {
        var flat = FlattenRegions(roots).Values.ToList();
        var normalizedRequested = NormalizeRegionName(requestedName);

        var exact = flat.FirstOrDefault(region => NormalizeRegionName(region.Label) == normalizedRequested);
        if (exact is not null)
        {
            return exact;
        }

        return flat
            .Where(region => NormalizeRegionName(region.Label).Contains(normalizedRequested, StringComparison.OrdinalIgnoreCase))
            .OrderBy(region => region.Label.Length)
            .FirstOrDefault();
    }

    private async Task<JsonDocument> PostForJsonAsync(
        string url,
        object body,
        string apiKey,
        CancellationToken cancellationToken,
        bool useRateDelay)
    {
        const int maxAttempts = 4;
        Exception? lastException = null;

        for (var attempt = 1; attempt <= maxAttempts; attempt++)
        {
            cancellationToken.ThrowIfCancellationRequested();

            try
            {
                if (useRateDelay)
                {
                    await WaitForRateLimitAsync(cancellationToken);
                }

                var json = JsonSerializer.Serialize(body);
                using var request = new HttpRequestMessage(HttpMethod.Post, url);
                request.Headers.Authorization = new AuthenticationHeaderValue("Api-Key", apiKey.Trim());
                request.Content = new StringContent(json, Encoding.UTF8, "application/json");

                using var response = await _httpClient.SendAsync(request, cancellationToken);
                var responseText = await response.Content.ReadAsStringAsync(cancellationToken);

                if (response.IsSuccessStatusCode)
                {
                    return JsonDocument.Parse(responseText);
                }

                var message = $"HTTP {(int)response.StatusCode} ({response.StatusCode}): {responseText}";
                if (response.StatusCode is HttpStatusCode.TooManyRequests or HttpStatusCode.BadGateway or HttpStatusCode.ServiceUnavailable or HttpStatusCode.GatewayTimeout)
                {
                    lastException = new HttpRequestException(message);
                    await Task.Delay(TimeSpan.FromSeconds(Math.Min(60, attempt * 15)), cancellationToken);
                    continue;
                }

                throw new HttpRequestException(message);
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex) when (attempt < maxAttempts)
            {
                lastException = ex;
                await Task.Delay(TimeSpan.FromSeconds(attempt * 5), cancellationToken);
            }
        }

        throw lastException ?? new InvalidOperationException("Неизвестная ошибка Wordstat API.");
    }

    private async Task WaitForRateLimitAsync(CancellationToken cancellationToken)
    {
        var elapsed = DateTime.UtcNow - _lastRequestAt;
        var remaining = RequestDelay - elapsed;
        if (remaining > TimeSpan.Zero)
        {
            await Task.Delay(remaining, cancellationToken);
        }

        _lastRequestAt = DateTime.UtcNow;
    }

    private static IReadOnlyList<RegionNode> ParseRegionArray(JsonElement element)
    {
        var result = new List<RegionNode>();
        foreach (var item in element.EnumerateArray())
        {
            var id = item.TryGetProperty("id", out var idElement) ? idElement.GetString() ?? string.Empty : string.Empty;
            var label = item.TryGetProperty("label", out var labelElement)
                ? labelElement.GetString() ?? string.Empty
                : item.TryGetProperty("name", out var nameElement)
                    ? nameElement.GetString() ?? string.Empty
                    : string.Empty;

            IReadOnlyList<RegionNode> children = [];
            if (item.TryGetProperty("children", out var childrenElement) && childrenElement.ValueKind == JsonValueKind.Array)
            {
                children = ParseRegionArray(childrenElement);
            }

            if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(label))
            {
                result.Add(new RegionNode(id, label, children));
            }
        }

        return result;
    }

    private static void AddRegionRecursive(RegionNode node, IDictionary<string, RegionNode> result)
    {
        result[$"{node.Id}:{node.Label}"] = node;
        foreach (var child in node.Children)
        {
            AddRegionRecursive(child, result);
        }
    }

    private static string NormalizePhrase(string phrase)
    {
        var value = Regex.Replace(phrase.Trim(), @"\s+", " ");
        return value.Trim('"', '[', ']');
    }

    private static string NormalizeRegionName(string value)
    {
        var normalized = value.ToLowerInvariant().Replace('ё', 'е');
        normalized = Regex.Replace(normalized, @"[^\p{L}\p{N}]+", " ");
        return Regex.Replace(normalized, @"\s+", " ").Trim();
    }

    public void Dispose() => _httpClient.Dispose();
}
