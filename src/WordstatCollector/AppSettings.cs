using System.Text.Json;

namespace WordstatCollector;

internal sealed class AppSettings
{
    public string FolderId { get; set; } = string.Empty;
    public string ApiKey { get; set; } = string.Empty;
    public string DefaultExcelPath { get; set; } = string.Empty;

    public static AppSettings Load()
    {
        var path = Path.Combine(AppContext.BaseDirectory, "settings.json");
        if (!File.Exists(path))
        {
            return new AppSettings();
        }

        try
        {
            var json = File.ReadAllText(path);
            return JsonSerializer.Deserialize<AppSettings>(json, new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            }) ?? new AppSettings();
        }
        catch
        {
            return new AppSettings();
        }
    }

    public string ResolveExcelPath()
    {
        if (string.IsNullOrWhiteSpace(DefaultExcelPath))
        {
            return string.Empty;
        }

        return Path.IsPathRooted(DefaultExcelPath)
            ? DefaultExcelPath
            : Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, DefaultExcelPath));
    }
}
