using System.Text.Json.Serialization;

namespace WordstatCollector;

internal sealed class PhraseInfo
{
    [JsonPropertyName("phrase")]
    public string Phrase { get; set; } = string.Empty;

    [JsonPropertyName("count")]
    public string Count { get; set; } = "0";

    public long CountValue => long.TryParse(Count, out var value) ? value : 0;
}

internal sealed class WordstatTopResponse
{
    [JsonPropertyName("totalCount")]
    public string TotalCount { get; set; } = "0";

    [JsonPropertyName("results")]
    public List<PhraseInfo> Results { get; set; } = [];

    [JsonPropertyName("associations")]
    public List<PhraseInfo> Associations { get; set; } = [];

    public long TotalCountValue => long.TryParse(TotalCount, out var value) ? value : 0;
}

internal sealed record RegionNode(string Id, string Label, IReadOnlyList<RegionNode> Children);

internal sealed record GeoTarget(string Name, string? RegionId)
{
    public string CachePart => string.IsNullOrWhiteSpace(RegionId) ? "ALL" : RegionId;
}

internal sealed record QueryRow(
    int RowNumber,
    string Query,
    string Geography,
    string Priority,
    string Cluster,
    string Url,
    string Role,
    string Status,
    string Intent,
    string PageType);

internal sealed record FrequencyResult(
    int SourceRow,
    string Query,
    string Geo,
    string Mode,
    string ApiPhrase,
    long Count,
    string Cluster,
    string Url,
    string Role,
    string Priority,
    string Status,
    DateTime CollectedAt);

internal sealed record ExpansionResult(
    int SourceRow,
    string SourceQuery,
    string Geo,
    string Type,
    string Phrase,
    long Count,
    string Cluster,
    string Url);

internal sealed record CollectionError(
    int SourceRow,
    string Query,
    string Geo,
    string Mode,
    string Message,
    DateTime OccurredAt);

internal sealed class CacheEnvelope
{
    public Dictionary<string, WordstatTopResponse> Responses { get; set; } = new(StringComparer.OrdinalIgnoreCase);
}

internal sealed record CollectionOptions(
    string InputPath,
    string OutputPath,
    string FolderId,
    string ApiKey,
    bool CollectBroad,
    bool CollectPhrase,
    bool CollectExact,
    bool CollectPopular,
    bool CollectAssociations,
    bool UseGeoColumn,
    string PriorityFilter,
    int RowLimit,
    int ExpansionLimit,
    TimeSpan RequestDelay,
    IReadOnlyList<string> SelectedGeoNames,
    IReadOnlyList<string> CustomGeoNames);

internal sealed class ProgressInfo
{
    public int CompletedSteps { get; init; }
    public int TotalSteps { get; init; }
    public string CurrentQuery { get; init; } = string.Empty;
    public string Message { get; init; } = string.Empty;
}
