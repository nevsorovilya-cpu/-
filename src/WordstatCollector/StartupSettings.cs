using System.Reflection;
using System.Text.Json;

namespace WordstatCollector;

internal static class StartupSettings
{
    private const string SettingsFileName = "settings.json";

    public static void Apply(MainForm form)
    {
        try
        {
            var baseDirectory = AppContext.BaseDirectory;
            var settingsPath = Path.Combine(baseDirectory, SettingsFileName);
            StartupConfig? config = null;

            if (File.Exists(settingsPath))
            {
                var json = File.ReadAllText(settingsPath);
                config = JsonSerializer.Deserialize<StartupConfig>(json, new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true,
                    AllowTrailingCommas = true,
                    ReadCommentHandling = JsonCommentHandling.Skip
                });
            }

            SetTextBox(form, "_folderIdText", config?.FolderId);
            SetTextBox(form, "_apiKeyText", config?.ApiKey);

            var inputFile = ResolveInputFile(baseDirectory, config?.InputFile);
            SetTextBox(form, "_fileText", inputFile);

            if (config?.RowLimit is >= 0)
            {
                SetNumeric(form, "_rowLimitNumeric", config.RowLimit.Value);
            }

            if (config?.ExpansionLimit is > 0)
            {
                SetNumeric(form, "_expansionLimitNumeric", config.ExpansionLimit.Value);
            }

            if (config?.RequestDelaySeconds is >= 0)
            {
                SetNumeric(form, "_delayNumeric", config.RequestDelaySeconds.Value);
            }
        }
        catch (Exception exception)
        {
            MessageBox.Show(
                $"Не удалось прочитать settings.json. Программу можно использовать вручную.\n\n{exception.Message}",
                "Настройки не загружены",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }

    private static string? ResolveInputFile(string baseDirectory, string? configuredPath)
    {
        if (!string.IsNullOrWhiteSpace(configuredPath))
        {
            var candidate = Path.IsPathRooted(configuredPath)
                ? configuredPath
                : Path.Combine(baseDirectory, configuredPath);

            if (File.Exists(candidate))
            {
                return candidate;
            }
        }

        return Directory.EnumerateFiles(baseDirectory, "*.xlsx", SearchOption.TopDirectoryOnly)
            .Where(path => !Path.GetFileName(path).Contains("_wordstat_", StringComparison.OrdinalIgnoreCase))
            .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
            .FirstOrDefault();
    }

    private static void SetTextBox(MainForm form, string fieldName, string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return;
        }

        if (GetField<TextBox>(form, fieldName) is { } textBox)
        {
            textBox.Text = value;
        }
    }

    private static void SetNumeric(MainForm form, string fieldName, decimal value)
    {
        if (GetField<NumericUpDown>(form, fieldName) is not { } numeric)
        {
            return;
        }

        numeric.Value = Math.Clamp(value, numeric.Minimum, numeric.Maximum);
    }

    private static T? GetField<T>(MainForm form, string fieldName) where T : class
    {
        var field = typeof(MainForm).GetField(fieldName, BindingFlags.Instance | BindingFlags.NonPublic);
        return field?.GetValue(form) as T;
    }

    private sealed class StartupConfig
    {
        public string? FolderId { get; init; }
        public string? ApiKey { get; init; }
        public string? InputFile { get; init; }
        public decimal? RowLimit { get; init; }
        public decimal? ExpansionLimit { get; init; }
        public decimal? RequestDelaySeconds { get; init; }
    }
}
