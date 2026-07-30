using ClosedXML.Excel;
using System.Text.RegularExpressions;

namespace WordstatCollector;

internal sealed class CollectionService
{
    private static readonly string[] KnownGeoNames =
    [
        "Все регионы",
        "Россия",
        "Краснодарский край",
        "Тимашевск",
        "Ростов-на-Дону"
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
        var availableTargets = ResolveGeoTargets(regionRoots, log);

        using var workbook = new XLWorkbook(options.InputPath);
        var sourceSheet = FindSourceWorksheet(workbook);
        var headers = ReadHeaders(sourceSheet);

        if (!headers.TryGetValue("Запрос", out var queryColumn))
        {
            throw new InvalidOperationException("В Excel не найдена обязательная колонка «Запрос».");
        }

        var geographyColumn = FindHeader(headers, "География", "Гео", "Регион");
        var priorityColumn = FindHeader(headers, "Приоритет", "Priority");
        var clusterColumn = FindHeader(headers, "Кластер", "Группа");
        var urlColumn = FindHeader(headers, "URL", "Страница", "Целевая страница");

        var rows = ReadQueryRows(
                sourceSheet,
                queryColumn,
                geographyColumn,
                priorityColumn,
                clusterColumn,
                urlColumn)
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

        var defaultTargets = options.SelectedGeoNames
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

        var modeCount = (options.CollectBroad ? 1 : 0) + (options.CollectExact ? 1 : 0);
        if (modeCount == 0)
        {
            throw new InvalidOperationException("Выберите broad и/или exact частотность.");
        }

        var totalSteps = rowPlans.Sum(plan => plan.Targets.Count * modeCount);
        var completedSteps = 0;
        var frequencyResults = new List<FrequencyResult>();
        var expansionResults = new List<ExpansionResult>();
        var errors = new List<CollectionError>();

        var genericBroadColumn = EnsureHeader(sourceSheet, headers, "Wordstat broad");
        var genericExactColumn = EnsureHeader(sourceSheet, headers, "Wordstat exact");
        var outputInitialized = false;
        var processedRows = 0;

        log($"Запросов: {rows.Count}. API-шагов: {totalSteps}. Интервал: {options.RequestDelay.TotalSeconds:0.#} сек.");

        foreach (var plan in rowPlans)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var firstTarget = plan.Targets.FirstOrDefault();

            foreach (var target in plan.Targets)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var regionIds = string.IsNullOrWhiteSpace(target.RegionId) ? Array.Empty<string>() : new[] { target.RegionId };

                if (options.CollectBroad)
                {
                    await CollectOneAsync(
                        plan.Row,
                        target,
                        "Broad",
                        plan.Row.Query,
                        regionIds,
                        options,
                        frequencyResults,
                        expansionResults,
                        errors,
                        sourceSheet,
                        headers,
                        genericBroadColumn,
                        firstTarget,
                        progress,
                        log,
                        cancellationToken);

                    completedSteps++;
                    ReportProgress(progress, completedSteps, totalSteps, plan.Row.Query, $"Broad — {target.Name}");
                }

                if (options.CollectExact)
                {
                    var exactPhrase = WordstatApiClient.BuildExactPhrase(plan.Row.Query);
                    await CollectOneAsync(
                        plan.Row,
                        target,
                        "Exact",
                        exactPhrase,
                        regionIds,
                        options,
                        frequencyResults,
                        expansionResults,
                        errors,
                        sourceSheet,
                        headers,
                        genericExactColumn,
                        firstTarget,
                        progress,
                        log,
                        cancellationToken);

                    completedSteps++;
                    ReportProgress(progress, completedSteps, totalSteps, plan.Row.Query, $"Exact — {target.Name}");
                }
            }

            processedRows++;
            if (processedRows % 5 == 0)
            {
                SaveCheckpoint(workbook, options.OutputPath, ref outputInitialized);
                log($"Промежуточное сохранение: обработано {processedRows} строк.");
            }
        }

        WriteResultSheets(workbook, frequencyResults, expansionResults, errors);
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
                DateTime.Now);
            frequencyResults.Add(result);

            var geoColumnName = $"Wordstat {mode.ToLowerInvariant()} — {target.Name}";
            var geoColumn = EnsureHeader(sourceSheet, headers, geoColumnName);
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

    private static IXLWorksheet FindSourceWorksheet(XLWorkbook workbook)
    {
        foreach (var preferredName in new[] { "Семантическое ядро", "Semantic core", "Ядро" })
        {
            var preferred = workbook.Worksheets.FirstOrDefault(sheet =>
                sheet.Name.Equals(preferredName, StringComparison.OrdinalIgnoreCase));
            if (preferred is not null)
            {
                return preferred;
            }
        }

        foreach (var sheet in workbook.Worksheets)
        {
            var headers = ReadHeaders(sheet);
            if (headers.ContainsKey("Запрос"))
            {
                return sheet;
            }
        }

        return workbook.Worksheets.First();
    }

    private static Dictionary<string, int> ReadHeaders(IXLWorksheet worksheet)
    {
        var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var lastColumn = worksheet.LastColumnUsed()?.ColumnNumber() ?? 1;
        for (var column = 1; column <= lastColumn; column++)
        {
            var value = worksheet.Cell(1, column).GetString().Trim();
            if (!string.IsNullOrWhiteSpace(value) && !result.ContainsKey(value))
            {
                result[value] = column;
            }
        }

        return result;
    }

    private static int? FindHeader(IReadOnlyDictionary<string, int> headers, params string[] candidates)
    {
        foreach (var candidate in candidates)
        {
            if (headers.TryGetValue(candidate, out var column))
            {
                return column;
            }
        }

        return null;
    }

    private static int EnsureHeader(IXLWorksheet sheet, IDictionary<string, int> headers, string header)
    {
        if (headers.TryGetValue(header, out var existing))
        {
            return existing;
        }

        var column = (sheet.LastColumnUsed()?.ColumnNumber() ?? 0) + 1;
        sheet.Cell(1, column).Value = header;
        StyleHeader(sheet.Cell(1, column));
        headers[header] = column;
        return column;
    }

    private static List<QueryRow> ReadQueryRows(
        IXLWorksheet sheet,
        int queryColumn,
        int? geographyColumn,
        int? priorityColumn,
        int? clusterColumn,
        int? urlColumn)
    {
        var result = new List<QueryRow>();
        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 1;
        for (var rowNumber = 2; rowNumber <= lastRow; rowNumber++)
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
                GetCell(sheet, rowNumber, urlColumn)));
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

    private static Dictionary<string, GeoTarget> ResolveGeoTargets(
        IReadOnlyList<RegionNode> roots,
        Action<string> log)
    {
        var result = new Dictionary<string, GeoTarget>(StringComparer.OrdinalIgnoreCase)
        {
            ["Все регионы"] = new GeoTarget("Все регионы", null)
        };

        foreach (var name in KnownGeoNames.Where(name => name != "Все регионы"))
        {
            var region = WordstatApiClient.FindRegion(roots, name);
            if (region is null)
            {
                log($"ВНИМАНИЕ: регион «{name}» не найден в дереве Wordstat.");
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

        var normalizedCell = Normalize(row.Geography);
        var found = new List<GeoTarget>();
        foreach (var name in KnownGeoNames)
        {
            if (!available.TryGetValue(name, out var target))
            {
                continue;
            }

            if (normalizedCell.Contains(Normalize(name), StringComparison.OrdinalIgnoreCase))
            {
                found.Add(target);
            }
        }

        return found.Count > 0 ? found.DistinctBy(target => target.CachePart).ToList() : defaults.ToList();
    }

    private static string Normalize(string value)
    {
        var normalized = value.ToLowerInvariant().Replace('ё', 'е');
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
        IReadOnlyCollection<FrequencyResult> frequencyResults,
        IReadOnlyCollection<ExpansionResult> expansionResults,
        IReadOnlyCollection<CollectionError> errors)
    {
        DeleteSheetIfExists(workbook, "Wordstat результаты");
        DeleteSheetIfExists(workbook, "Wordstat расширение");
        DeleteSheetIfExists(workbook, "Wordstat ошибки");
        DeleteSheetIfExists(workbook, "Wordstat сводка");

        var resultsSheet = workbook.AddWorksheet("Wordstat результаты");
        var resultHeaders = new[] { "Строка", "Запрос", "GEO", "Режим", "Фраза API", "Частотность", "Кластер", "URL", "Дата сбора" };
        WriteHeaders(resultsSheet, resultHeaders);
        var row = 2;
        foreach (var item in frequencyResults.OrderBy(item => item.SourceRow).ThenBy(item => item.Geo).ThenBy(item => item.Mode))
        {
            resultsSheet.Cell(row, 1).Value = item.SourceRow;
            resultsSheet.Cell(row, 2).Value = item.Query;
            resultsSheet.Cell(row, 3).Value = item.Geo;
            resultsSheet.Cell(row, 4).Value = item.Mode;
            resultsSheet.Cell(row, 5).Value = item.ApiPhrase;
            resultsSheet.Cell(row, 6).Value = item.Count;
            resultsSheet.Cell(row, 7).Value = item.Cluster;
            resultsSheet.Cell(row, 8).Value = item.Url;
            resultsSheet.Cell(row, 9).Value = item.CollectedAt;
            row++;
        }
        FormatSheet(resultsSheet);

        var expansionSheet = workbook.AddWorksheet("Wordstat расширение");
        var expansionHeaders = new[] { "Строка", "Исходный запрос", "GEO", "Тип", "Найденная фраза", "Частотность", "Кластер", "URL" };
        WriteHeaders(expansionSheet, expansionHeaders);
        row = 2;
        foreach (var item in expansionResults
                     .GroupBy(item => new { item.SourceQuery, item.Geo, item.Type, Phrase = item.Phrase.ToLowerInvariant() })
                     .Select(group => group.OrderByDescending(item => item.Count).First())
                     .OrderByDescending(item => item.Count))
        {
            expansionSheet.Cell(row, 1).Value = item.SourceRow;
            expansionSheet.Cell(row, 2).Value = item.SourceQuery;
            expansionSheet.Cell(row, 3).Value = item.Geo;
            expansionSheet.Cell(row, 4).Value = item.Type;
            expansionSheet.Cell(row, 5).Value = item.Phrase;
            expansionSheet.Cell(row, 6).Value = item.Count;
            expansionSheet.Cell(row, 7).Value = item.Cluster;
            expansionSheet.Cell(row, 8).Value = item.Url;
            row++;
        }
        FormatSheet(expansionSheet);

        var errorSheet = workbook.AddWorksheet("Wordstat ошибки");
        var errorHeaders = new[] { "Строка", "Запрос", "GEO", "Режим", "Ошибка", "Дата" };
        WriteHeaders(errorSheet, errorHeaders);
        row = 2;
        foreach (var item in errors)
        {
            errorSheet.Cell(row, 1).Value = item.SourceRow;
            errorSheet.Cell(row, 2).Value = item.Query;
            errorSheet.Cell(row, 3).Value = item.Geo;
            errorSheet.Cell(row, 4).Value = item.Mode;
            errorSheet.Cell(row, 5).Value = item.Message;
            errorSheet.Cell(row, 6).Value = item.OccurredAt;
            row++;
        }
        FormatSheet(errorSheet);

        var summarySheet = workbook.AddWorksheet("Wordstat сводка");
        var summaryHeaders = new[] { "Группа / URL", "Запросов", "Broad сумма", "Exact сумма", "Максимум broad", "Максимум exact" };
        WriteHeaders(summarySheet, summaryHeaders);
        row = 2;
        foreach (var group in frequencyResults.GroupBy(item =>
                     !string.IsNullOrWhiteSpace(item.Url) ? item.Url :
                     !string.IsNullOrWhiteSpace(item.Cluster) ? item.Cluster : "Без группы"))
        {
            var broad = group.Where(item => item.Mode == "Broad").ToList();
            var exact = group.Where(item => item.Mode == "Exact").ToList();
            summarySheet.Cell(row, 1).Value = group.Key;
            summarySheet.Cell(row, 2).Value = group.Select(item => item.Query).Distinct(StringComparer.OrdinalIgnoreCase).Count();
            summarySheet.Cell(row, 3).Value = broad.Sum(item => item.Count);
            summarySheet.Cell(row, 4).Value = exact.Sum(item => item.Count);
            summarySheet.Cell(row, 5).Value = broad.Count == 0 ? 0 : broad.Max(item => item.Count);
            summarySheet.Cell(row, 6).Value = exact.Count == 0 ? 0 : exact.Max(item => item.Count);
            row++;
        }
        FormatSheet(summarySheet);
    }

    private static void DeleteSheetIfExists(XLWorkbook workbook, string name)
    {
        var existing = workbook.Worksheets.FirstOrDefault(sheet => sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        existing?.Delete();
    }

    private static void WriteHeaders(IXLWorksheet sheet, IReadOnlyList<string> headers)
    {
        for (var column = 1; column <= headers.Count; column++)
        {
            sheet.Cell(1, column).Value = headers[column - 1];
            StyleHeader(sheet.Cell(1, column));
        }
        sheet.SheetView.FreezeRows(1);
    }

    private static void StyleHeader(IXLCell cell)
    {
        cell.Style.Font.Bold = true;
        cell.Style.Font.FontColor = XLColor.White;
        cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#173E35");
        cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }

    private static void FormatSheet(IXLWorksheet sheet)
    {
        sheet.ColumnsUsed().AdjustToContents(1, 60);
        sheet.RowsUsed().Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
        sheet.RangeUsed()?.SetAutoFilter();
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

    private sealed record RowPlan(QueryRow Row, List<GeoTarget> Targets);
}
