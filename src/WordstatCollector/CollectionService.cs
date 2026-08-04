using ClosedXML.Excel;
using System.Text.RegularExpressions;

namespace WordstatCollector;

internal sealed class CollectionService
{
    private static readonly string[] QueryHeaders =
    [
        "Запрос", "Поисковый запрос", "Ключевой запрос", "Ключевая фраза",
        "Фраза", "Keyword", "Search query"
    ];

    private readonly WordstatApiClient _apiClient;

    public CollectionService(WordstatApiClient apiClient)
    {
        _apiClient = apiClient;
    }

    public async Task<string> RunAsync(
        CollectionOptions options,
        IProgress<ProgressInfo> progress,
        Action<string> log,
        CancellationToken cancellationToken)
    {
        if (!File.Exists(options.InputPath))
        {
            throw new FileNotFoundException("Исходный Excel-файл не найден.", options.InputPath);
        }

        _apiClient.RequestDelay = options.RequestDelay;

        log("Получаю дерево регионов Wordstat...");
        var regionRoots = await _apiClient.GetRegionsTreeAsync(options.FolderId, options.ApiKey, cancellationToken);

        using var workbook = new XLWorkbook(options.InputPath);
        var source = FindSourceWorksheet(workbook);
        var sourceSheet = source.Sheet;
        var headers = source.Headers;
        var headerRow = source.HeaderRow;

        var queryColumn = FindHeader(headers, QueryHeaders)
            ?? throw new InvalidOperationException(
                "В Excel не найдена колонка с поисковыми запросами. Поддерживаются названия: «Запрос», «Поисковый запрос», «Ключевая фраза», «Фраза», Keyword.");

        var geographyColumn = FindHeader(headers, "География", "Гео", "GEO", "Регион", "Region");
        var priorityColumn = FindHeader(headers, "Приоритет", "Priority");
        var clusterColumn = FindHeader(headers, "Кластер", "Кластер / будущая страница", "Группа", "Cluster");
        var urlColumn = FindHeader(headers, "URL", "Целевой URL", "Страница", "Целевая страница", "Target URL");
        var roleColumn = FindHeader(headers, "Роль запроса", "Роль", "Keyword role");
        var statusColumn = FindHeader(headers, "Статус страницы", "Статус", "Действие", "Action");
        var intentColumn = FindHeader(headers, "Интент", "Intent");
        var pageTypeColumn = FindHeader(headers, "Тип страницы", "Page type");

        var rows = ReadQueryRows(
                sourceSheet,
                headerRow,
                queryColumn,
                geographyColumn,
                priorityColumn,
                clusterColumn,
                urlColumn,
                roleColumn,
                statusColumn,
                intentColumn,
                pageTypeColumn)
            .Where(row => MatchesPriority(row.Priority, options.PriorityFilter))
            .ToList();

        if (options.RowLimit > 0)
        {
            rows = rows.Take(options.RowLimit).ToList();
        }

        if (rows.Count == 0)
        {
            throw new InvalidOperationException("После применения фильтров не осталось запросов для обработки.");
        }

        var requestedGeoNames = BuildRequestedGeoNames(rows, options);
        var availableTargets = ResolveGeoTargets(regionRoots, requestedGeoNames, log);

        var defaultTargets = options.SelectedGeoNames
            .Concat(options.CustomGeoNames)
            .Select(NormalizeDisplayGeo)
            .Where(name => availableTargets.ContainsKey(name))
            .Select(name => availableTargets[name])
            .DistinctBy(target => target.CachePart)
            .ToList();

        if (defaultTargets.Count == 0)
        {
            defaultTargets.Add(availableTargets["Все регионы"]);
        }

        var rowPlans = rows
            .Select(row => new RowPlan(row, ResolveTargetsForRow(row, options.UseGeoColumn, defaultTargets, availableTargets)))
            .ToList();

        var modes = BuildModes(options);
        if (modes.Count == 0)
        {
            throw new InvalidOperationException("Выберите хотя бы один режим: Broad, Phrase или Exact.");
        }

        var frequencyResults = new List<FrequencyResult>();
        var expansionResults = new List<ExpansionResult>();
        var errors = new List<CollectionError>();
        var totalSteps = rowPlans.Sum(plan => plan.Targets.Count * modes.Count);
        var completedSteps = 0;
        var outputInitialized = false;
        var processedRows = 0;

        var genericColumns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var mode in modes)
        {
            genericColumns[mode.Name] = EnsureHeader(sourceSheet, headerRow, headers, $"Wordstat {mode.Name.ToLowerInvariant()}");
        }

        var phraseQueryColumn = options.CollectPhrase
            ? EnsureHeader(sourceSheet, headerRow, headers, "Запрос Wordstat phrase")
            : (int?)null;
        var exactQueryColumn = options.CollectExact
            ? EnsureHeader(sourceSheet, headerRow, headers, "Запрос Wordstat exact")
            : (int?)null;
        var legacyExactQueryColumn = FindHeader(headers, "Запрос для точной проверки");

        foreach (var row in rows)
        {
            if (phraseQueryColumn.HasValue)
            {
                sourceSheet.Cell(row.RowNumber, phraseQueryColumn.Value).Value = WordstatApiClient.BuildPhrasePhrase(row.Query);
            }

            if (exactQueryColumn.HasValue)
            {
                var exactPhrase = WordstatApiClient.BuildExactPhrase(row.Query);
                sourceSheet.Cell(row.RowNumber, exactQueryColumn.Value).Value = exactPhrase;
                if (legacyExactQueryColumn.HasValue)
                {
                    sourceSheet.Cell(row.RowNumber, legacyExactQueryColumn.Value).Value = exactPhrase;
                }
            }
        }

        var allTargets = rowPlans
            .SelectMany(plan => plan.Targets)
            .DistinctBy(target => target.CachePart)
            .ToList();

        foreach (var target in allTargets)
        {
            foreach (var mode in modes)
            {
                EnsureHeader(sourceSheet, headerRow, headers, $"Wordstat {mode.Name.ToLowerInvariant()} — {target.Name}");
            }
        }

        StyleSourceSheet(sourceSheet, headerRow, headers.Values.Max());

        log($"Лист: «{sourceSheet.Name}», строк запросов: {rows.Count}, API-шагов: {totalSteps}, режимов: {string.Join(", ", modes.Select(mode => mode.Name))}.");

        foreach (var plan in rowPlans)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var firstTarget = plan.Targets.FirstOrDefault();

            foreach (var target in plan.Targets)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var regionIds = string.IsNullOrWhiteSpace(target.RegionId)
                    ? Array.Empty<string>()
                    : new[] { target.RegionId };

                foreach (var mode in modes)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var apiPhrase = mode.Builder(plan.Row.Query);

                    await CollectOneAsync(
                        plan.Row,
                        target,
                        mode.Name,
                        apiPhrase,
                        regionIds,
                        options,
                        frequencyResults,
                        expansionResults,
                        errors,
                        sourceSheet,
                        headerRow,
                        headers,
                        genericColumns[mode.Name],
                        firstTarget,
                        progress,
                        log,
                        cancellationToken);

                    completedSteps++;
                    ReportProgress(progress, completedSteps, totalSteps, plan.Row.Query, $"{mode.Name} — {target.Name}");
                }
            }

            processedRows++;
            if (processedRows % 5 == 0)
            {
                SaveCheckpoint(workbook, options.OutputPath, ref outputInitialized);
                log($"Промежуточное сохранение: обработано {processedRows} строк.");
            }
        }

        WriteResultSheets(workbook, rows, frequencyResults, expansionResults, errors);
        StyleSourceSheet(sourceSheet, headerRow, headers.Values.Max());
        SaveCheckpoint(workbook, options.OutputPath, ref outputInitialized);
        log($"Готово. Итоговый файл: {options.OutputPath}");
        return options.OutputPath;
    }

    private async Task CollectOneAsync(
        QueryRow row,
        GeoTarget target,
        string mode,
        string apiPhrase,
        IReadOnlyList<string> regionIds,
        CollectionOptions options,
        ICollection<FrequencyResult> frequencyResults,
        ICollection<ExpansionResult> expansionResults,
        ICollection<CollectionError> errors,
        IXLWorksheet sourceSheet,
        int headerRow,
        IDictionary<string, int> headers,
        int genericColumn,
        GeoTarget? firstTarget,
        IProgress<ProgressInfo> progress,
        Action<string> log,
        CancellationToken cancellationToken)
    {
        try
        {
            progress.Report(new ProgressInfo
            {
                CurrentQuery = row.Query,
                Message = $"Запрос: {mode} / {target.Name}"
            });

            var response = await _apiClient.GetTopAsync(
                options.FolderId,
                options.ApiKey,
                apiPhrase,
                regionIds,
                Math.Clamp(options.ExpansionLimit, 1, 2000),
                cancellationToken);

            var result = new FrequencyResult(
                row.RowNumber,
                row.Query,
                target.Name,
                mode,
                apiPhrase,
                response.TotalCountValue,
                row.Cluster,
                row.Url,
                row.Role,
                row.Priority,
                row.Status,
                DateTime.Now);
            frequencyResults.Add(result);

            var geoColumnName = $"Wordstat {mode.ToLowerInvariant()} — {target.Name}";
            var geoColumn = EnsureHeader(sourceSheet, headerRow, headers, geoColumnName);
            sourceSheet.Cell(row.RowNumber, geoColumn).Value = result.Count;

            if (firstTarget is not null && target.CachePart == firstTarget.CachePart)
            {
                sourceSheet.Cell(row.RowNumber, genericColumn).Value = result.Count;
            }

            if (mode == "Broad")
            {
                if (options.CollectPopular)
                {
                    foreach (var item in response.Results.Take(options.ExpansionLimit))
                    {
                        expansionResults.Add(new ExpansionResult(
                            row.RowNumber, row.Query, target.Name, "Популярный", item.Phrase, item.CountValue, row.Cluster, row.Url));
                    }
                }

                if (options.CollectAssociations)
                {
                    foreach (var item in response.Associations.Take(options.ExpansionLimit))
                    {
                        expansionResults.Add(new ExpansionResult(
                            row.RowNumber, row.Query, target.Name, "Похожий", item.Phrase, item.CountValue, row.Cluster, row.Url));
                    }
                }
            }

            log($"{row.Query} | {target.Name} | {mode}: {result.Count:N0}");
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            errors.Add(new CollectionError(row.RowNumber, row.Query, target.Name, mode, ex.Message, DateTime.Now));
            log($"ОШИБКА: {row.Query} | {target.Name} | {mode}: {ex.Message}");
        }
    }

    private static List<ModeDefinition> BuildModes(CollectionOptions options)
    {
        var modes = new List<ModeDefinition>();
        if (options.CollectBroad)
        {
            modes.Add(new ModeDefinition("Broad", WordstatApiClient.BuildBroadPhrase));
        }

        if (options.CollectPhrase)
        {
            modes.Add(new ModeDefinition("Phrase", WordstatApiClient.BuildPhrasePhrase));
        }

        if (options.CollectExact)
        {
            modes.Add(new ModeDefinition("Exact", WordstatApiClient.BuildExactPhrase));
        }

        return modes;
    }

    private static SourceSheetInfo FindSourceWorksheet(XLWorkbook workbook)
    {
        var preferredNames = new[] { "Семантическое ядро", "Semantic core", "Ядро", "Keywords" };
        var orderedSheets = workbook.Worksheets
            .OrderBy(sheet => Array.FindIndex(preferredNames, name => sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) is var index && index >= 0 ? index : int.MaxValue)
            .ToList();

        foreach (var sheet in orderedSheets)
        {
            var lastRow = Math.Min(sheet.LastRowUsed()?.RowNumber() ?? 1, 20);
            for (var row = 1; row <= lastRow; row++)
            {
                var headers = ReadHeaders(sheet, row);
                if (FindHeader(headers, QueryHeaders).HasValue)
                {
                    return new SourceSheetInfo(sheet, row, headers);
                }
            }
        }

        throw new InvalidOperationException("Не найден лист с колонкой поисковых запросов в первых 20 строках.");
    }

    private static Dictionary<string, int> ReadHeaders(IXLWorksheet worksheet, int headerRow)
    {
        var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var lastColumn = worksheet.LastColumnUsed()?.ColumnNumber() ?? 1;
        for (var column = 1; column <= lastColumn; column++)
        {
            var value = worksheet.Cell(headerRow, column).GetString();
            var normalized = NormalizeHeader(value);
            if (!string.IsNullOrWhiteSpace(normalized) && !result.ContainsKey(normalized))
            {
                result[normalized] = column;
            }
        }

        return result;
    }

    private static int? FindHeader(IReadOnlyDictionary<string, int> headers, params string[] candidates)
    {
        foreach (var candidate in candidates)
        {
            if (headers.TryGetValue(NormalizeHeader(candidate), out var column))
            {
                return column;
            }
        }

        return null;
    }

    private static int EnsureHeader(
        IXLWorksheet sheet,
        int headerRow,
        IDictionary<string, int> headers,
        string header)
    {
        var key = NormalizeHeader(header);
        if (headers.TryGetValue(key, out var existing))
        {
            return existing;
        }

        var column = (sheet.LastColumnUsed()?.ColumnNumber() ?? 0) + 1;
        var cell = sheet.Cell(headerRow, column);
        cell.Value = header;
        StyleHeader(cell);
        headers[key] = column;
        return column;
    }

    private static List<QueryRow> ReadQueryRows(
        IXLWorksheet sheet,
        int headerRow,
        int queryColumn,
        int? geographyColumn,
        int? priorityColumn,
        int? clusterColumn,
        int? urlColumn,
        int? roleColumn,
        int? statusColumn,
        int? intentColumn,
        int? pageTypeColumn)
    {
        var result = new List<QueryRow>();
        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? headerRow;
        for (var rowNumber = headerRow + 1; rowNumber <= lastRow; rowNumber++)
        {
            var query = sheet.Cell(rowNumber, queryColumn).GetString().Trim();
            if (string.IsNullOrWhiteSpace(query))
            {
                continue;
            }

            result.Add(new QueryRow(
                rowNumber,
                query,
                GetCell(sheet, rowNumber, geographyColumn),
                GetCell(sheet, rowNumber, priorityColumn),
                GetCell(sheet, rowNumber, clusterColumn),
                GetCell(sheet, rowNumber, urlColumn),
                GetCell(sheet, rowNumber, roleColumn),
                GetCell(sheet, rowNumber, statusColumn),
                GetCell(sheet, rowNumber, intentColumn),
                GetCell(sheet, rowNumber, pageTypeColumn)));
        }

        return result;
    }

    private static string GetCell(IXLWorksheet sheet, int row, int? column) =>
        column.HasValue ? sheet.Cell(row, column.Value).GetString().Trim() : string.Empty;

    private static bool MatchesPriority(string priority, string filter)
    {
        if (filter.Equals("Все", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        var normalized = priority.Trim().ToUpperInvariant();
        return filter switch
        {
            "P1" => normalized == "P1",
            "P1 + P2" => normalized is "P1" or "P2",
            _ => true
        };
    }

    private static IReadOnlyList<string> BuildRequestedGeoNames(
        IReadOnlyCollection<QueryRow> rows,
        CollectionOptions options)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Все регионы"
        };

        foreach (var name in options.SelectedGeoNames.Concat(options.CustomGeoNames))
        {
            if (!string.IsNullOrWhiteSpace(name))
            {
                names.Add(NormalizeDisplayGeo(name));
            }
        }

        if (options.UseGeoColumn)
        {
            foreach (var row in rows)
            {
                foreach (var name in ParseGeoNames(row.Geography))
                {
                    names.Add(name);
                }
            }
        }

        return names.ToList();
    }

    private static Dictionary<string, GeoTarget> ResolveGeoTargets(
        IReadOnlyList<RegionNode> roots,
        IEnumerable<string> requestedNames,
        Action<string> log)
    {
        var result = new Dictionary<string, GeoTarget>(StringComparer.OrdinalIgnoreCase)
        {
            ["Все регионы"] = new GeoTarget("Все регионы", null)
        };

        foreach (var rawName in requestedNames)
        {
            var name = NormalizeDisplayGeo(rawName);
            if (string.IsNullOrWhiteSpace(name) || name.Equals("Все регионы", StringComparison.OrdinalIgnoreCase) || result.ContainsKey(name))
            {
                continue;
            }

            var region = WordstatApiClient.FindRegion(roots, name);
            if (region is null)
            {
                log($"ВНИМАНИЕ: GEO «{name}» не найдено в дереве Wordstat.");
                continue;
            }

            result[name] = new GeoTarget(name, region.Id);
            log($"GEO: {name} → {region.Id} ({region.Label})");
        }

        return result;
    }

    private static List<GeoTarget> ResolveTargetsForRow(
        QueryRow row,
        bool useGeoColumn,
        IReadOnlyList<GeoTarget> defaults,
        IReadOnlyDictionary<string, GeoTarget> available)
    {
        if (!useGeoColumn || string.IsNullOrWhiteSpace(row.Geography))
        {
            return defaults.ToList();
        }

        var found = ParseGeoNames(row.Geography)
            .Where(available.ContainsKey)
            .Select(name => available[name])
            .DistinctBy(target => target.CachePart)
            .ToList();

        return found.Count > 0 ? found : defaults.ToList();
    }

    private static IEnumerable<string> ParseGeoNames(string value)
    {
        return Regex.Split(value ?? string.Empty, @"[/;,|\r\n]+")
            .Select(NormalizeDisplayGeo)
            .Where(name => !string.IsNullOrWhiteSpace(name));
    }

    private static string NormalizeDisplayGeo(string value) =>
        Regex.Replace(value?.Trim() ?? string.Empty, @"\s+", " ");

    private static string NormalizeHeader(string value)
    {
        var normalized = (value ?? string.Empty).ToLowerInvariant().Replace('ё', 'е');
        normalized = Regex.Replace(normalized, @"[\r\n\t]+", " ");
        normalized = Regex.Replace(normalized, @"[^\p{L}\p{N}]+", " ");
        return Regex.Replace(normalized, @"\s+", " ").Trim();
    }

    private static void SaveCheckpoint(XLWorkbook workbook, string outputPath, ref bool initialized)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(outputPath) ?? Environment.CurrentDirectory);
        if (!initialized)
        {
            workbook.SaveAs(outputPath);
            initialized = true;
        }
        else
        {
            workbook.Save();
        }
    }

    private static void WriteResultSheets(
        XLWorkbook workbook,
        IReadOnlyCollection<QueryRow> rows,
        IReadOnlyCollection<FrequencyResult> frequencyResults,
        IReadOnlyCollection<ExpansionResult> expansionResults,
        IReadOnlyCollection<CollectionError> errors)
    {
        DeleteSheetIfExists(workbook, "Wordstat результаты");
        DeleteSheetIfExists(workbook, "Wordstat расширение");
        DeleteSheetIfExists(workbook, "Wordstat ошибки");
        DeleteSheetIfExists(workbook, "SEO страницы");

        WriteFrequencySheet(workbook, frequencyResults);
        WriteExpansionSheet(workbook, expansionResults);
        WriteErrorsSheet(workbook, errors);
        WritePagesSheet(workbook, rows, frequencyResults);
    }

    private static void WriteFrequencySheet(XLWorkbook workbook, IReadOnlyCollection<FrequencyResult> results)
    {
        var sheet = workbook.AddWorksheet("Wordstat результаты");
        var headers = new[]
        {
            "Строка", "Запрос", "GEO", "Режим", "Фраза API", "Частотность",
            "Кластер", "URL", "Роль", "Приоритет", "Статус", "Дата сбора"
        };
        WriteHeaders(sheet, headers);

        var row = 2;
        foreach (var item in results.OrderBy(item => item.SourceRow).ThenBy(item => item.Geo).ThenBy(item => ModeOrder(item.Mode)))
        {
            sheet.Cell(row, 1).Value = item.SourceRow;
            sheet.Cell(row, 2).Value = item.Query;
            sheet.Cell(row, 3).Value = item.Geo;
            sheet.Cell(row, 4).Value = item.Mode;
            sheet.Cell(row, 5).Value = item.ApiPhrase;
            sheet.Cell(row, 6).Value = item.Count;
            sheet.Cell(row, 7).Value = item.Cluster;
            sheet.Cell(row, 8).Value = item.Url;
            sheet.Cell(row, 9).Value = item.Role;
            sheet.Cell(row, 10).Value = item.Priority;
            sheet.Cell(row, 11).Value = item.Status;
            sheet.Cell(row, 12).Value = item.CollectedAt;
            row++;
        }

        FinalizeResultSheet(sheet, wrapColumns: [2, 5, 7, 8, 11]);
        sheet.Column(6).Style.NumberFormat.Format = "#,##0";
        sheet.Column(12).Style.DateFormat.Format = "dd.MM.yyyy HH:mm";
    }

    private static void WriteExpansionSheet(XLWorkbook workbook, IReadOnlyCollection<ExpansionResult> results)
    {
        var sheet = workbook.AddWorksheet("Wordstat расширение");
        var headers = new[] { "Строка", "Исходный запрос", "GEO", "Тип", "Найденная фраза", "Частотность", "Кластер", "URL" };
        WriteHeaders(sheet, headers);

        var row = 2;
        foreach (var item in results
                     .GroupBy(item => new { item.SourceQuery, item.Geo, item.Type, item.Phrase }, StringComparerAdapter.Instance)
                     .Select(group => group.OrderByDescending(item => item.Count).First())
                     .OrderByDescending(item => item.Count))
        {
            sheet.Cell(row, 1).Value = item.SourceRow;
            sheet.Cell(row, 2).Value = item.SourceQuery;
            sheet.Cell(row, 3).Value = item.Geo;
            sheet.Cell(row, 4).Value = item.Type;
            sheet.Cell(row, 5).Value = item.Phrase;
            sheet.Cell(row, 6).Value = item.Count;
            sheet.Cell(row, 7).Value = item.Cluster;
            sheet.Cell(row, 8).Value = item.Url;
            row++;
        }

        FinalizeResultSheet(sheet, wrapColumns: [2, 5, 7, 8]);
        sheet.Column(6).Style.NumberFormat.Format = "#,##0";
    }

    private static void WriteErrorsSheet(XLWorkbook workbook, IReadOnlyCollection<CollectionError> errors)
    {
        var sheet = workbook.AddWorksheet("Wordstat ошибки");
        var headers = new[] { "Строка", "Запрос", "GEO", "Режим", "Ошибка", "Дата" };
        WriteHeaders(sheet, headers);

        var row = 2;
        foreach (var item in errors.OrderBy(item => item.SourceRow))
        {
            sheet.Cell(row, 1).Value = item.SourceRow;
            sheet.Cell(row, 2).Value = item.Query;
            sheet.Cell(row, 3).Value = item.Geo;
            sheet.Cell(row, 4).Value = item.Mode;
            sheet.Cell(row, 5).Value = item.Message;
            sheet.Cell(row, 6).Value = item.OccurredAt;
            row++;
        }

        FinalizeResultSheet(sheet, wrapColumns: [2, 5]);
        sheet.Column(6).Style.DateFormat.Format = "dd.MM.yyyy HH:mm";
    }

    private static void WritePagesSheet(
        XLWorkbook workbook,
        IReadOnlyCollection<QueryRow> rows,
        IReadOnlyCollection<FrequencyResult> results)
    {
        var sheet = workbook.AddWorksheet("SEO страницы");
        var headers = new[]
        {
            "Кластер / страница", "Целевой URL", "Статус", "Приоритет", "GEO",
            "Основной запрос", "Broad", "Phrase", "Exact", "Дополнительные запросы",
            "Количество запросов", "Рекомендованное действие", "Примечание"
        };
        WriteHeaders(sheet, headers);

        var groups = rows
            .GroupBy(BuildPageGroupKey)
            .OrderBy(group => PriorityRank(group.Select(row => row.Priority).FirstOrDefault(value => !string.IsNullOrWhiteSpace(value)) ?? string.Empty))
            .ThenBy(group => group.Key, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var rowNumber = 2;
        foreach (var group in groups)
        {
            var groupRows = group.OrderBy(row => row.RowNumber).ToList();
            var cluster = groupRows.Select(row => row.Cluster).FirstOrDefault(value => !string.IsNullOrWhiteSpace(value))
                          ?? groupRows[0].Query;
            var url = groupRows.Select(row => row.Url).FirstOrDefault(value => !string.IsNullOrWhiteSpace(value)) ?? string.Empty;
            var status = JoinDistinct(groupRows.Select(row => row.Status));
            var priority = groupRows.Select(row => row.Priority)
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .OrderBy(PriorityRank)
                .FirstOrDefault() ?? string.Empty;
            var geo = JoinDistinct(groupRows.Select(row => row.Geography));

            var primaryCandidates = groupRows.Where(row => row.Role.Contains("основ", StringComparison.OrdinalIgnoreCase)).ToList();
            if (primaryCandidates.Count == 0)
            {
                primaryCandidates = groupRows;
            }

            var primary = primaryCandidates
                .OrderByDescending(row => GetModeCount(results, row.RowNumber, "Exact"))
                .ThenByDescending(row => GetModeCount(results, row.RowNumber, "Phrase"))
                .ThenByDescending(row => GetModeCount(results, row.RowNumber, "Broad"))
                .ThenBy(row => row.RowNumber)
                .First();

            var broad = GetModeCount(results, primary.RowNumber, "Broad");
            var phrase = GetModeCount(results, primary.RowNumber, "Phrase");
            var exact = GetModeCount(results, primary.RowNumber, "Exact");
            var secondary = string.Join(Environment.NewLine, groupRows
                .Where(row => row.RowNumber != primary.RowNumber)
                .Select(row => row.Query)
                .Distinct(StringComparer.OrdinalIgnoreCase));

            var action = BuildRecommendedAction(url, status);
            var note = groupRows.Count > 1
                ? "Одна страница на весь кластер. Не создавайте отдельную страницу под каждую фразу."
                : string.IsNullOrWhiteSpace(url)
                    ? "Назначьте целевой URL и проверьте интент."
                    : "Проверьте соответствие интента содержанию страницы.";

            sheet.Cell(rowNumber, 1).Value = cluster;
            sheet.Cell(rowNumber, 2).Value = url;
            sheet.Cell(rowNumber, 3).Value = status;
            sheet.Cell(rowNumber, 4).Value = priority;
            sheet.Cell(rowNumber, 5).Value = geo;
            sheet.Cell(rowNumber, 6).Value = primary.Query;
            sheet.Cell(rowNumber, 7).Value = broad;
            sheet.Cell(rowNumber, 8).Value = phrase;
            sheet.Cell(rowNumber, 9).Value = exact;
            sheet.Cell(rowNumber, 10).Value = secondary;
            sheet.Cell(rowNumber, 11).Value = groupRows.Count;
            sheet.Cell(rowNumber, 12).Value = action;
            sheet.Cell(rowNumber, 13).Value = note;
            rowNumber++;
        }

        FinalizeResultSheet(sheet, wrapColumns: [1, 2, 3, 5, 6, 10, 12, 13]);
        sheet.Columns(7, 9).Style.NumberFormat.Format = "#,##0";
        sheet.Column(10).Width = 45;
        sheet.Column(13).Width = 45;
    }

    private static string BuildPageGroupKey(QueryRow row)
    {
        if (!string.IsNullOrWhiteSpace(row.Url))
        {
            return $"URL::{row.Url.Trim().ToLowerInvariant()}";
        }

        if (!string.IsNullOrWhiteSpace(row.Cluster))
        {
            return $"CLUSTER::{NormalizeHeader(row.Cluster)}";
        }

        return $"UNCLUSTERED::{NormalizeHeader(row.Query)}";
    }

    private static long GetModeCount(IEnumerable<FrequencyResult> results, int sourceRow, string mode) =>
        results.Where(item => item.SourceRow == sourceRow && item.Mode.Equals(mode, StringComparison.OrdinalIgnoreCase))
            .Select(item => item.Count)
            .DefaultIfEmpty(0)
            .Max();

    private static string BuildRecommendedAction(string url, string status)
    {
        if (status.Contains("оптим", StringComparison.OrdinalIgnoreCase) || url is "/" or "https://kalyakina-advokat.ru/")
        {
            return "Оптимизировать существующую страницу";
        }

        if (status.Contains("созд", StringComparison.OrdinalIgnoreCase))
        {
            return "Создать одну страницу на весь кластер";
        }

        if (!string.IsNullOrWhiteSpace(url))
        {
            return "Закрепить весь кластер за указанным URL";
        }

        return "Назначить один целевой URL кластеру";
    }

    private static int ModeOrder(string mode) => mode switch
    {
        "Broad" => 1,
        "Phrase" => 2,
        "Exact" => 3,
        _ => 9
    };

    private static int PriorityRank(string priority) => priority.Trim().ToUpperInvariant() switch
    {
        "P1" => 1,
        "P2" => 2,
        "P3" => 3,
        _ => 9
    };

    private static string JoinDistinct(IEnumerable<string> values) =>
        string.Join(" / ", values.Where(value => !string.IsNullOrWhiteSpace(value)).Distinct(StringComparer.OrdinalIgnoreCase));

    private static void WriteHeaders(IXLWorksheet sheet, IReadOnlyList<string> headers)
    {
        for (var column = 1; column <= headers.Count; column++)
        {
            sheet.Cell(1, column).Value = headers[column - 1];
            StyleHeader(sheet.Cell(1, column));
        }
    }

    private static void StyleHeader(IXLCell cell)
    {
        cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#125B6D");
        cell.Style.Font.FontColor = XLColor.White;
        cell.Style.Font.Bold = true;
        cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        cell.Style.Alignment.WrapText = true;
        cell.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
        cell.Style.Border.BottomBorderColor = XLColor.FromHtml("#0B4655");
    }

    private static void StyleSourceSheet(IXLWorksheet sheet, int headerRow, int lastColumn)
    {
        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? headerRow;
        var headerRange = sheet.Range(headerRow, 1, headerRow, lastColumn);
        headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#125B6D");
        headerRange.Style.Font.FontColor = XLColor.White;
        headerRange.Style.Font.Bold = true;
        headerRange.Style.Alignment.WrapText = true;
        headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        sheet.Row(headerRow).Height = 34;
        sheet.SheetView.FreezeRows(headerRow);

        if (lastRow > headerRow)
        {
            var dataRange = sheet.Range(headerRow + 1, 1, lastRow, lastColumn);
            dataRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
        }

        for (var column = 1; column <= lastColumn; column++)
        {
            var header = sheet.Cell(headerRow, column).GetString();
            if (header.StartsWith("Wordstat", StringComparison.OrdinalIgnoreCase))
            {
                sheet.Column(column).Width = 16;
                sheet.Column(column).Style.NumberFormat.Format = "#,##0";
            }
            else if (header.Contains("Запрос Wordstat", StringComparison.OrdinalIgnoreCase))
            {
                sheet.Column(column).Width = 35;
            }
        }
    }

    private static void FinalizeResultSheet(IXLWorksheet sheet, IReadOnlyCollection<int> wrapColumns)
    {
        var used = sheet.RangeUsed();
        if (used is null)
        {
            return;
        }

        used.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
        foreach (var column in wrapColumns)
        {
            sheet.Column(column).Style.Alignment.WrapText = true;
        }

        sheet.SheetView.FreezeRows(1);
        used.SetAutoFilter();
        sheet.ColumnsUsed().AdjustToContents(1, 80);
        foreach (var column in sheet.ColumnsUsed())
        {
            if (column.Width > 45)
            {
                column.Width = 45;
            }
        }
    }

    private static void DeleteSheetIfExists(XLWorkbook workbook, string name)
    {
        var existing = workbook.Worksheets.FirstOrDefault(sheet => sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        existing?.Delete();
    }

    private static void ReportProgress(
        IProgress<ProgressInfo> progress,
        int completed,
        int total,
        string query,
        string message)
    {
        progress.Report(new ProgressInfo
        {
            CompletedSteps = completed,
            TotalSteps = total,
            CurrentQuery = query,
            Message = message
        });
    }

    private sealed record SourceSheetInfo(IXLWorksheet Sheet, int HeaderRow, Dictionary<string, int> Headers);
    private sealed record RowPlan(QueryRow Row, IReadOnlyList<GeoTarget> Targets);
    private sealed record ModeDefinition(string Name, Func<string, string> Builder);

    private sealed class StringComparerAdapter : IEqualityComparer<object>
    {
        public static readonly StringComparerAdapter Instance = new();

        public new bool Equals(object? x, object? y) =>
            string.Equals(x?.ToString(), y?.ToString(), StringComparison.OrdinalIgnoreCase);

        public int GetHashCode(object obj) => StringComparer.OrdinalIgnoreCase.GetHashCode(obj.ToString() ?? string.Empty);
    }
}
