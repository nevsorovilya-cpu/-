using System.Diagnostics;

namespace WordstatCollector;

internal sealed class MainForm : Form
{
    private readonly CacheStore _cache = new();
    private readonly WordstatApiClient _apiClient;
    private readonly CollectionService _collectionService;

    private readonly TextBox _folderIdText = new();
    private readonly TextBox _apiKeyText = new();
    private readonly TextBox _fileText = new();
    private readonly CheckedListBox _geoList = new();
    private readonly TextBox _customGeoText = new();
    private readonly CheckBox _useGeoColumnCheck = new();
    private readonly CheckBox _broadCheck = new();
    private readonly CheckBox _phraseCheck = new();
    private readonly CheckBox _exactCheck = new();
    private readonly CheckBox _popularCheck = new();
    private readonly CheckBox _associationsCheck = new();
    private readonly ComboBox _priorityCombo = new();
    private readonly NumericUpDown _rowLimitNumeric = new();
    private readonly NumericUpDown _expansionLimitNumeric = new();
    private readonly NumericUpDown _delayNumeric = new();
    private readonly Button _testButton = new();
    private readonly Button _startButton = new();
    private readonly Button _cancelButton = new();
    private readonly Button _browseButton = new();
    private readonly Button _openResultButton = new();
    private readonly Button _clearCacheButton = new();
    private readonly ProgressBar _progressBar = new();
    private readonly Label _statusLabel = new();
    private readonly Label _currentQueryLabel = new();
    private readonly TextBox _logText = new();

    private CancellationTokenSource? _collectionCancellation;
    private string? _lastOutputPath;

    public MainForm()
    {
        _apiClient = new WordstatApiClient(_cache);
        _collectionService = new CollectionService(_apiClient);

        Text = "Wordstat Semantic Collector 2.0";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(1080, 780);
        Size = new Size(1240, 900);
        Font = new Font("Segoe UI", 10F);
        BackColor = Color.FromArgb(245, 245, 242);

        BuildInterface();
        LoadLocalSettings();
        FormClosing += (_, _) => _collectionCancellation?.Cancel();
    }

    private void BuildInterface()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(18),
            ColumnCount = 2,
            RowCount = 3,
            BackColor = BackColor
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(root);

        var title = new Label
        {
            Text = "Сбор и подготовка семантического ядра через Wordstat API",
            AutoSize = true,
            Font = new Font("Segoe UI Semibold", 18F),
            ForeColor = Color.FromArgb(23, 62, 53),
            Margin = new Padding(0, 0, 0, 14)
        };
        root.Controls.Add(title, 0, 0);
        root.SetColumnSpan(title, 2);

        var leftPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoScroll = true,
            Padding = new Padding(0, 0, 12, 0)
        };
        root.Controls.Add(leftPanel, 0, 1);

        var rightPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(12, 0, 0, 0)
        };
        rightPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rightPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rightPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rightPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.Controls.Add(rightPanel, 1, 1);

        leftPanel.Controls.Add(BuildConnectionGroup());
        leftPanel.Controls.Add(BuildFileGroup());
        leftPanel.Controls.Add(BuildGeoGroup());
        leftPanel.Controls.Add(BuildOptionsGroup());

        rightPanel.Controls.Add(BuildActionPanel(), 0, 0);

        _progressBar.Dock = DockStyle.Top;
        _progressBar.Height = 24;
        _progressBar.Margin = new Padding(0, 12, 0, 8);
        rightPanel.Controls.Add(_progressBar, 0, 1);

        var statusPanel = new Panel { Dock = DockStyle.Top, Height = 58 };
        _statusLabel.Text = "Готово к работе";
        _statusLabel.Dock = DockStyle.Top;
        _statusLabel.Font = new Font("Segoe UI Semibold", 10F);
        _statusLabel.ForeColor = Color.FromArgb(23, 62, 53);
        _currentQueryLabel.Text = "Выберите Excel и проверьте подключение";
        _currentQueryLabel.Dock = DockStyle.Bottom;
        _currentQueryLabel.ForeColor = Color.DimGray;
        statusPanel.Controls.Add(_statusLabel);
        statusPanel.Controls.Add(_currentQueryLabel);
        rightPanel.Controls.Add(statusPanel, 0, 2);

        _logText.Dock = DockStyle.Fill;
        _logText.Multiline = true;
        _logText.ReadOnly = true;
        _logText.ScrollBars = ScrollBars.Both;
        _logText.WordWrap = false;
        _logText.Font = new Font("Consolas", 9.5F);
        _logText.BackColor = Color.White;
        rightPanel.Controls.Add(_logText, 0, 3);

        var footer = new Label
        {
            Text = "Результат: Broad + Phrase + Exact, подписанные GEO-колонки и лист «SEO страницы». Исходный Excel не изменяется.",
            AutoSize = true,
            ForeColor = Color.DimGray,
            Margin = new Padding(0, 12, 0, 0)
        };
        root.Controls.Add(footer, 0, 2);
        root.SetColumnSpan(footer, 2);
    }

    private GroupBox BuildConnectionGroup()
    {
        var group = CreateGroup("1. Подключение Yandex Cloud", 555, 190);
        var layout = CreateTwoColumnLayout();
        group.Controls.Add(layout);

        ConfigureTextBox(_folderIdText, "b1g... — Folder ID каталога");
        ConfigureTextBox(_apiKeyText, "Полный API-ключ");
        _apiKeyText.UseSystemPasswordChar = true;

        AddRow(layout, 0, "Folder ID", _folderIdText);
        AddRow(layout, 1, "API-ключ", _apiKeyText);

        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true };
        ConfigureButton(_testButton, "Проверить API и GEO", Color.FromArgb(23, 62, 53));
        _testButton.Click += TestConnectionAsync;
        ConfigureButton(_clearCacheButton, "Очистить кеш", Color.FromArgb(100, 100, 100));
        _clearCacheButton.Click += (_, _) =>
        {
            _cache.Clear();
            AppendLog("Локальный кеш очищен.");
        };
        buttons.Controls.Add(_testButton);
        buttons.Controls.Add(_clearCacheButton);
        layout.Controls.Add(buttons, 1, 2);
        return group;
    }

    private GroupBox BuildFileGroup()
    {
        var group = CreateGroup("2. Исходный Excel", 555, 135);
        var layout = CreateTwoColumnLayout();
        group.Controls.Add(layout);

        ConfigureTextBox(_fileText, "Выберите .xlsx с колонкой поисковых запросов");
        _fileText.ReadOnly = true;
        AddRow(layout, 0, "Файл", _fileText);

        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true };
        ConfigureButton(_browseButton, "Выбрать Excel", Color.FromArgb(183, 152, 116));
        _browseButton.Click += BrowseFile;
        ConfigureButton(_openResultButton, "Открыть результат", Color.FromArgb(100, 100, 100));
        _openResultButton.Enabled = false;
        _openResultButton.Click += OpenLastResult;
        buttons.Controls.Add(_browseButton);
        buttons.Controls.Add(_openResultButton);
        layout.Controls.Add(buttons, 1, 1);
        return group;
    }

    private GroupBox BuildGeoGroup()
    {
        var group = CreateGroup("3. География", 555, 315);
        var panel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4 };
        panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        group.Controls.Add(panel);

        _geoList.Dock = DockStyle.Fill;
        _geoList.CheckOnClick = true;
        foreach (var geo in new[] { "Все регионы", "Россия", "Краснодарский край", "Тимашевск", "Ростов-на-Дону" })
        {
            _geoList.Items.Add(geo, geo is "Тимашевск" or "Краснодарский край" or "Россия");
        }
        panel.Controls.Add(_geoList, 0, 0);

        var customLabel = new Label
        {
            Text = "Дополнительные GEO через запятую:",
            AutoSize = true,
            Padding = new Padding(4, 8, 0, 3)
        };
        panel.Controls.Add(customLabel, 0, 1);

        ConfigureTextBox(_customGeoText, "Например: Москва, Санкт-Петербург, Краснодар");
        _customGeoText.Dock = DockStyle.Top;
        panel.Controls.Add(_customGeoText, 0, 2);

        _useGeoColumnCheck.Text = "Брать GEO из колонки «География», если она заполнена";
        _useGeoColumnCheck.Checked = true;
        _useGeoColumnCheck.AutoSize = true;
        _useGeoColumnCheck.Padding = new Padding(4, 8, 0, 0);
        panel.Controls.Add(_useGeoColumnCheck, 0, 3);
        return group;
    }

    private GroupBox BuildOptionsGroup()
    {
        var group = CreateGroup("4. Настройки сбора", 555, 380);
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 8,
            Padding = new Padding(8)
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48));
        group.Controls.Add(layout);

        _broadCheck.Text = "Broad — общий спрос";
        _broadCheck.Checked = true;
        _phraseCheck.Text = "Phrase — запрос в кавычках";
        _phraseCheck.Checked = true;
        _exactCheck.Text = "Exact — форма и порядок слов";
        _exactCheck.Checked = true;
        _popularCheck.Text = "Популярные запросы";
        _popularCheck.Checked = true;
        _associationsCheck.Text = "Похожие запросы";
        _associationsCheck.Checked = true;

        layout.Controls.Add(_broadCheck, 0, 0);
        layout.Controls.Add(_phraseCheck, 1, 0);
        layout.Controls.Add(_exactCheck, 0, 1);
        layout.Controls.Add(_popularCheck, 1, 1);
        layout.Controls.Add(_associationsCheck, 0, 2);

        _priorityCombo.DropDownStyle = ComboBoxStyle.DropDownList;
        _priorityCombo.Items.AddRange(["P1", "P1 + P2", "Все"]);
        _priorityCombo.SelectedIndex = 0;
        AddRow(layout, 3, "Приоритет", _priorityCombo);

        ConfigureNumeric(_rowLimitNumeric, 0, 100000, 5);
        AddRow(layout, 4, "Лимит строк (0 = все)", _rowLimitNumeric);

        ConfigureNumeric(_expansionLimitNumeric, 1, 2000, 50);
        AddRow(layout, 5, "Фраз в расширении", _expansionLimitNumeric);

        ConfigureNumeric(_delayNumeric, 0, 3600, 40);
        _delayNumeric.DecimalPlaces = 1;
        _delayNumeric.Increment = 1;
        AddRow(layout, 6, "Интервал API, сек", _delayNumeric);

        var hint = new Label
        {
            Text = "Первый запуск: лимит 5 строк. После проверки поставьте 0. На листе «SEO страницы» будет одна строка на один URL/кластер.",
            AutoSize = true,
            MaximumSize = new Size(500, 0),
            ForeColor = Color.DimGray,
            Padding = new Padding(0, 8, 0, 0)
        };
        layout.Controls.Add(hint, 0, 7);
        layout.SetColumnSpan(hint, 2);
        return group;
    }

    private Control BuildActionPanel()
    {
        var panel = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true
        };

        ConfigureButton(_startButton, "НАЧАТЬ СБОР", Color.FromArgb(23, 62, 53));
        _startButton.Font = new Font("Segoe UI Semibold", 11F);
        _startButton.Height = 46;
        _startButton.Width = 190;
        _startButton.Click += StartCollectionAsync;

        ConfigureButton(_cancelButton, "Остановить", Color.FromArgb(150, 60, 60));
        _cancelButton.Enabled = false;
        _cancelButton.Height = 46;
        _cancelButton.Click += (_, _) => _collectionCancellation?.Cancel();

        panel.Controls.Add(_startButton);
        panel.Controls.Add(_cancelButton);
        return panel;
    }

    private void LoadLocalSettings()
    {
        var settings = AppSettings.Load();
        if (!string.IsNullOrWhiteSpace(settings.FolderId))
        {
            _folderIdText.Text = settings.FolderId;
        }

        if (!string.IsNullOrWhiteSpace(settings.ApiKey))
        {
            _apiKeyText.Text = settings.ApiKey;
        }

        var excelPath = settings.ResolveExcelPath();
        if (File.Exists(excelPath))
        {
            _fileText.Text = excelPath;
        }

        if (!string.IsNullOrWhiteSpace(settings.FolderId) || !string.IsNullOrWhiteSpace(settings.ApiKey) || File.Exists(excelPath))
        {
            AppendLog("Локальные настройки загружены из settings.json.");
        }
    }

    private async void TestConnectionAsync(object? sender, EventArgs e)
    {
        if (!ValidateConnectionFields())
        {
            return;
        }

        SetBusy(true, "Проверяю подключение...");
        try
        {
            var roots = await _apiClient.GetRegionsTreeAsync(
                _folderIdText.Text.Trim(),
                _apiKeyText.Text.Trim(),
                CancellationToken.None);

            AppendLog("API подключён. Дерево регионов получено.");
            foreach (var geo in GetAllRequestedGeos())
            {
                if (geo.Equals("Все регионы", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var region = WordstatApiClient.FindRegion(roots, geo);
                AppendLog(region is null
                    ? $"GEO не найдено: {geo}"
                    : $"GEO найдено: {geo} → {region.Id} ({region.Label})");
            }

            _statusLabel.Text = "Подключение работает";
            _statusLabel.ForeColor = Color.ForestGreen;
            MessageBox.Show(
                "Wordstat API работает. GEO получено автоматически.",
                "Проверка успешна",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            ShowError("Подключение не работает", ex);
        }
        finally
        {
            SetBusy(false, "Готово к работе");
        }
    }

    private void BrowseFile(object? sender, EventArgs e)
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Выберите семантическое ядро",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            CheckFileExists = true,
            Multiselect = false
        };

        if (dialog.ShowDialog(this) == DialogResult.OK)
        {
            _fileText.Text = dialog.FileName;
            AppendLog($"Выбран файл: {dialog.FileName}");
        }
    }

    private async void StartCollectionAsync(object? sender, EventArgs e)
    {
        if (!ValidateAllFields())
        {
            return;
        }

        var inputPath = _fileText.Text.Trim();
        var outputPath = BuildOutputPath(inputPath);
        var selectedGeos = _geoList.CheckedItems.Cast<string>().ToList();
        var customGeos = ParseCustomGeos().ToList();

        var options = new CollectionOptions(
            inputPath,
            outputPath,
            _folderIdText.Text.Trim(),
            _apiKeyText.Text.Trim(),
            _broadCheck.Checked,
            _phraseCheck.Checked,
            _exactCheck.Checked,
            _popularCheck.Checked,
            _associationsCheck.Checked,
            _useGeoColumnCheck.Checked,
            _priorityCombo.SelectedItem?.ToString() ?? "Все",
            decimal.ToInt32(_rowLimitNumeric.Value),
            decimal.ToInt32(_expansionLimitNumeric.Value),
            TimeSpan.FromSeconds(decimal.ToDouble(_delayNumeric.Value)),
            selectedGeos,
            customGeos);

        _collectionCancellation = new CancellationTokenSource();
        SetCollectionRunning(true);
        _progressBar.Value = 0;
        _progressBar.Maximum = 100;
        _lastOutputPath = null;
        _openResultButton.Enabled = false;

        var progress = new Progress<ProgressInfo>(info =>
        {
            if (info.TotalSteps > 0)
            {
                _progressBar.Value = Math.Clamp((int)Math.Round(info.CompletedSteps * 100d / info.TotalSteps), 0, 100);
            }

            _statusLabel.Text = info.Message;
            _currentQueryLabel.Text = info.CurrentQuery;
        });

        try
        {
            AppendLog(new string('-', 68));
            AppendLog("Начинаю сбор. Исходный файл не будет изменён.");
            var result = await _collectionService.RunAsync(
                options,
                progress,
                AppendLog,
                _collectionCancellation.Token);

            _lastOutputPath = result;
            _openResultButton.Enabled = File.Exists(result);
            _statusLabel.Text = "Сбор завершён";
            _statusLabel.ForeColor = Color.ForestGreen;
            _currentQueryLabel.Text = result;
            _progressBar.Value = 100;

            MessageBox.Show(
                "Сбор завершён. Создан новый Excel с частотностью и листом «SEO страницы».",
                "Готово",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (OperationCanceledException)
        {
            AppendLog("Сбор остановлен пользователем.");
            _statusLabel.Text = "Сбор остановлен";
            _currentQueryLabel.Text = "Промежуточный файл мог быть сохранён";
        }
        catch (Exception ex)
        {
            ShowError("Ошибка сбора", ex);
        }
        finally
        {
            SetCollectionRunning(false);
            _collectionCancellation.Dispose();
            _collectionCancellation = null;
        }
    }

    private IEnumerable<string> GetAllRequestedGeos() =>
        _geoList.CheckedItems.Cast<string>().Concat(ParseCustomGeos()).Distinct(StringComparer.OrdinalIgnoreCase);

    private IEnumerable<string> ParseCustomGeos() =>
        _customGeoText.Text.Split([',', ';', '/', '|', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

    private bool ValidateConnectionFields()
    {
        if (string.IsNullOrWhiteSpace(_folderIdText.Text))
        {
            MessageBox.Show("Укажите Folder ID.", "Не заполнено", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        if (string.IsNullOrWhiteSpace(_apiKeyText.Text))
        {
            MessageBox.Show("Укажите полный API-ключ.", "Не заполнено", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        return true;
    }

    private bool ValidateAllFields()
    {
        if (!ValidateConnectionFields())
        {
            return false;
        }

        if (!File.Exists(_fileText.Text.Trim()))
        {
            MessageBox.Show("Выберите существующий Excel-файл.", "Файл не найден", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        if (!_broadCheck.Checked && !_phraseCheck.Checked && !_exactCheck.Checked)
        {
            MessageBox.Show("Выберите хотя бы Broad, Phrase или Exact.", "Не выбран режим", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        return true;
    }

    private void SetCollectionRunning(bool running)
    {
        _startButton.Enabled = !running;
        _cancelButton.Enabled = running;
        _testButton.Enabled = !running;
        _browseButton.Enabled = !running;
        _statusLabel.ForeColor = running ? Color.FromArgb(23, 62, 53) : _statusLabel.ForeColor;
    }

    private void SetBusy(bool busy, string status)
    {
        _testButton.Enabled = !busy;
        _startButton.Enabled = !busy;
        _statusLabel.Text = status;
        UseWaitCursor = busy;
    }

    private void OpenLastResult(object? sender, EventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_lastOutputPath) || !File.Exists(_lastOutputPath))
        {
            MessageBox.Show("Результат ещё не создан.", "Нет файла", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        Process.Start(new ProcessStartInfo(_lastOutputPath) { UseShellExecute = true });
    }

    private static string BuildOutputPath(string inputPath)
    {
        var directory = Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory;
        var name = Path.GetFileNameWithoutExtension(inputPath);
        return Path.Combine(directory, $"{name}_wordstat2_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx");
    }

    private void AppendLog(string message)
    {
        if (InvokeRequired)
        {
            BeginInvoke(() => AppendLog(message));
            return;
        }

        _logText.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}{Environment.NewLine}");
    }

    private void ShowError(string title, Exception ex)
    {
        AppendLog($"{title}: {ex}");
        _statusLabel.Text = title;
        _statusLabel.ForeColor = Color.Firebrick;
        _currentQueryLabel.Text = ex.Message;
        MessageBox.Show(ex.Message, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    private static GroupBox CreateGroup(string title, int width, int height) => new()
    {
        Text = title,
        Width = width,
        Height = height,
        Margin = new Padding(0, 0, 0, 12),
        Padding = new Padding(10),
        BackColor = Color.White
    };

    private static TableLayoutPanel CreateTwoColumnLayout()
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 4,
            Padding = new Padding(8)
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        return layout;
    }

    private static void AddRow(TableLayoutPanel layout, int row, string labelText, Control control)
    {
        while (layout.RowStyles.Count <= row)
        {
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        }

        var label = new Label
        {
            Text = labelText,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 8, 8, 4)
        };
        control.Dock = DockStyle.Top;
        control.Margin = new Padding(0, 4, 0, 4);
        layout.Controls.Add(label, 0, row);
        layout.Controls.Add(control, 1, row);
    }

    private static void ConfigureTextBox(TextBox textBox, string placeholder)
    {
        textBox.PlaceholderText = placeholder;
        textBox.BorderStyle = BorderStyle.FixedSingle;
        textBox.Height = 30;
    }

    private static void ConfigureNumeric(NumericUpDown numeric, decimal min, decimal max, decimal value)
    {
        numeric.Minimum = min;
        numeric.Maximum = max;
        numeric.Value = Math.Clamp(value, min, max);
        numeric.ThousandsSeparator = true;
    }

    private static void ConfigureButton(Button button, string text, Color color)
    {
        button.Text = text;
        button.AutoSize = true;
        button.Height = 36;
        button.FlatStyle = FlatStyle.Flat;
        button.FlatAppearance.BorderSize = 0;
        button.BackColor = color;
        button.ForeColor = Color.White;
        button.Cursor = Cursors.Hand;
        button.Padding = new Padding(12, 4, 12, 4);
        button.Margin = new Padding(0, 0, 8, 0);
    }
}
