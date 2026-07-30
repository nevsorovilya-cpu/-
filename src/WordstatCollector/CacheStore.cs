using System.Text.Json;

namespace WordstatCollector;

internal sealed class CacheStore
{
    private readonly string _path;
    private readonly JsonSerializerOptions _jsonOptions = new()
    {
        WriteIndented = false,
        PropertyNameCaseInsensitive = true
    };

    private CacheEnvelope _cache = new();

    public CacheStore()
    {
        var appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        var directory = Path.Combine(appData, "WordstatCollector");
        Directory.CreateDirectory(directory);
        _path = Path.Combine(directory, "cache.json");
        Load();
    }

    public bool TryGet(string key, out WordstatTopResponse response)
    {
        return _cache.Responses.TryGetValue(key, out response!);
    }

    public void Put(string key, WordstatTopResponse response)
    {
        _cache.Responses[key] = response;
        Save();
    }

    public void Clear()
    {
        _cache = new CacheEnvelope();
        Save();
    }

    public int Count => _cache.Responses.Count;

    private void Load()
    {
        try
        {
            if (!File.Exists(_path))
            {
                return;
            }

            var json = File.ReadAllText(_path);
            _cache = JsonSerializer.Deserialize<CacheEnvelope>(json, _jsonOptions) ?? new CacheEnvelope();
            _cache.Responses = new Dictionary<string, WordstatTopResponse>(_cache.Responses, StringComparer.OrdinalIgnoreCase);
        }
        catch
        {
            _cache = new CacheEnvelope();
        }
    }

    private void Save()
    {
        var temp = _path + ".tmp";
        var json = JsonSerializer.Serialize(_cache, _jsonOptions);
        File.WriteAllText(temp, json);
        File.Move(temp, _path, true);
    }
}
