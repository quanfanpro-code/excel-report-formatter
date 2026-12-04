using System.Collections.Frozen;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Core.Analysis;

public sealed class HeaderAndColumnAnalyzer
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private static readonly Regex SpecificPeriodLabel = new(
        @"\A(?:(?:19[0-9]{2}|20[0-9]{2}|2100)(?:年(?:度)?)?|(?:[1-9]|1[0-2])月|[Qq][1-4]|[一二三四]季度)\z");

    private static readonly FrozenSet<string> StrongHeaderLabels = new[]
    {
        "序号", "编号", "凭证号", "凭证字号", "项目", "项目名称", "名称", "摘要", "日期", "金额", "审核金额",
        "数量", "单价", "单位", "规格", "型号", "科目", "科目编码", "科目名称", "行次", "备注", "部门",
        "期初", "期初余额", "期末", "期末余额", "发生额", "借方", "贷方", "余额", "会计年月", "会计期间", "字号"
    }.ToFrozenSet(StringComparer.Ordinal);

    // 表前元信息词只在“整个标签格”或“冒号前标签”完全匹配时才生效，避免“会计期间”被“期间”误伤。
    private static readonly string[] PreHeaderInfoLabels =
    [
        "编制单位", "编制人", "制表单位", "制表人", "复核人", "公司名称", "日期", "截止日期",
        "报表日期", "币种", "货币单位", "金额单位", "计量单位", "单位", "期间", "制表",
        "报送日期", "填表人", "审核人", "制表日期", "编制日期", "填报日期", "报出日期"
    ];

    // 强表前专属标签右侧紧邻的普通人名、单位名也认作元信息值，不再要求日期、公司后缀或币种单位；
    // 单独的“日期”“单位”“期间”是多义词，仍走具体值判定，保证“日期｜单位｜数量｜完成值”被识别为真实表头。
    private static readonly FrozenSet<string> StrongPreHeaderInfoLabels = new[]
    {
        "编制人", "制表人", "复核人", "审核人", "编制单位", "制表单位", "公司名称",
        "编制日期", "制表日期", "填报日期", "报出日期", "截止日期", "报表日期",
        "币种", "货币单位", "金额单位", "计量单位"
    }.ToFrozenSet(StringComparer.Ordinal);

    // 行内有这些业务数据列名时，绝不是表前说明行，例如“本币金额：人民币”“主营业务收入”。
    private static readonly string[] PreHeaderBusinessKeywords =
        ["金额", "余额", "单价", "收入", "成本", "费用", "借方", "贷方"];

    // 金额/非金额列名的其余明确表头词由 ExcelFormattingRules 现有规则覆盖，这里只补它未覆盖的业务列名。
    private static readonly string[] ExplicitDataHeaderKeywords =
    [
        "名称", "项目", "摘要", "科目", "客户", "供应商", "发生额", "借方", "贷方",
        "完成值", "小计", "比例", "占比", "比率"
    ];

    // 表前“标签｜具体值”中的具体值只认日期、币种单位和公司名，避免把“日期｜财务资料”这类真实列名当成说明行。
    private static readonly Regex PreHeaderDateValue = new(
        @"\A\d{4}\s*[-/.年]\s*\d{1,2}(?:\s*[-/.月]\s*\d{1,2}\s*日?)?\z", RegexOptions.CultureInvariant);
    private static readonly string[] PreHeaderCurrencyValues =
        ["元", "万元", "亿元", "人民币", "人民币元", "美元", "港元", "港币", "欧元", "日元"];
    private static readonly string[] PreHeaderOrganizationSuffixes =
        ["公司", "单位", "集团", "银行", "事务所", "中心", "学校", "医院", "研究院", "委员会", "局", "厅", "委", "厂", "店", "所"];

    public ColumnAnalysisResult Analyze(
        XDocument worksheetDoc, IReadOnlyList<string> sharedStrings, CancellationToken cancellationToken = default) =>
        Analyze(worksheetDoc, sharedStrings, headerSearchStartRow: null, cancellationToken);

    /// <summary>可在已有打印区场景下限定从打印区首行开始识别表头。</summary>
    public ColumnAnalysisResult Analyze(XDocument worksheetDoc, IReadOnlyList<string> sharedStrings,
        int? headerSearchStartRow, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var (bounds, rows) = ReadRows(worksheetDoc.Root!, sharedStrings, cancellationToken);
        if (bounds.IsEmpty)
        {
            return new ColumnAnalysisResult(bounds, 0, 0, FrozenSet<int>.Empty, FrozenDictionary<int, string>.Empty);
        }

        var (headerStart, headerEnd) = FindHeaderRows(rows, bounds, headerSearchStartRow, cancellationToken);
        var headers = ReadColumnHeaders(rows, headerStart, headerEnd, cancellationToken);
        var excluded = BuildExcludedColumns(headers);
        var firstHeaderLocksAmounts = headers.TryGetValue(bounds.MinColumn, out var firstHeader)
            && (ExcelFormattingRules.IsExplicitMonetaryHeaderText(firstHeader.Text)
                || ExcelFormattingRules.IsSpecificYearAmountHeader(firstHeader.Text));
        if (!firstHeaderLocksAmounts && HasSerialNumbers(rows, bounds.MinColumn, headerEnd, cancellationToken))
        {
            excluded.Add(bounds.MinColumn);
        }

        var blocks = new List<HeaderBlock>();
        if (headerStart > 0)
        {
            blocks.Add(new HeaderBlock(headerStart, headerEnd, excluded.ToFrozenSet(),
                headers.ToFrozenDictionary(entry => entry.Key, entry => entry.Value.Text)));
        }

        blocks.AddRange(FindSubHeaderBlocks(rows, bounds, headerEnd, cancellationToken));
        return new ColumnAnalysisResult(bounds, headerStart, headerEnd, excluded.ToFrozenSet(),
            headers.ToFrozenDictionary(entry => entry.Key, entry => entry.Value.Text))
        {
            HeaderBlocks = blocks.OrderBy(block => block.StartRow).ToArray()
        };
    }

    private static HashSet<int> BuildExcludedColumns(Dictionary<int, ColumnHeader> headers)
    {
        var excluded = new HashSet<int>();
        foreach (var (column, header) in headers)
        {
            if (header.HasMergedParent && SpecificPeriodLabel.IsMatch(header.LeafText))
            {
                continue;
            }

            if ((header.HasMergedParent && ExcelFormattingRules.IsNonMonetaryHeaderText(header.LeafText))
                || ExcelFormattingRules.IsNonMonetaryHeaderText(header.Text))
            {
                excluded.Add(column);
            }
        }

        return excluded;
    }

    private static IEnumerable<HeaderBlock> FindSubHeaderBlocks(SortedDictionary<int, List<SheetCell>> rows,
        SheetBounds bounds, int primaryHeaderEnd, CancellationToken cancellationToken)
    {
        var rowKeys = rows.Keys.ToList();
        for (var index = 0; index < rowKeys.Count; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var row = rowKeys[index];
            if (row <= primaryHeaderEnd || !IsSubHeaderRow(rows[row], rowKeys, index))
            {
                continue;
            }

            var headers = ReadColumnHeaders(rows, row, row, cancellationToken);
            var excluded = BuildExcludedColumns(headers);
            if (headers.TryGetValue(bounds.MinColumn, out var firstHeader)
                && ExcelFormattingRules.IsExplicitMonetaryHeaderText(firstHeader.Text))
            {
                excluded.Remove(bounds.MinColumn);
            }

            yield return new HeaderBlock(row, row, excluded.ToFrozenSet(),
                headers.ToFrozenDictionary(entry => entry.Key, entry => entry.Value.Text));
        }
    }

    private static bool IsSubHeaderRow(List<SheetCell> cells, List<int> rowKeys, int index)
    {
        var texts = cells.Where(cell => cell.Text is not null)
            .Select(cell => cell.Text!.Trim())
            .Where(text => text.Length > 0)
            .ToList();
        if (texts.Count == 0)
        {
            return false;
        }

        // 必须是两个以上互相独立的明确表头列名，普通说明行里的单个“项目”绝不能重置主表列保护。
        var strongHeaderCount = texts.Where(StrongHeaderLabels.Contains).Distinct(StringComparer.Ordinal).Count();
        if (strongHeaderCount < 2)
        {
            return false;
        }

        if (cells.Any(cell => cell.HasFormula || (cell.Number is not null && !IsHeaderYear(cell))))
        {
            return false;
        }

        if (index + 1 >= rowKeys.Count)
        {
            return false;
        }

        // 子表头下方必须紧跟数据行；空行分隔、或同行有多个表头词时认定为新表段。
        var hasGapBefore = index == 0 || rowKeys[index - 1] < rowKeys[index] - 1;
        return hasGapBefore || texts.Count >= 2 || cells.Count >= 2;
    }

    private static Dictionary<int, ColumnHeader> ReadColumnHeaders(
        SortedDictionary<int, List<SheetCell>> rows, int start, int end, CancellationToken cancellationToken)
    {
        var headers = new Dictionary<int, ColumnHeader>();
        for (var row = start; row > 0 && row <= end; row++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!rows.TryGetValue(row, out var cells))
            {
                continue;
            }

            foreach (var cell in cells)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var text = cell.Text ?? cell.Number?.ToString("0", CultureInfo.InvariantCulture);
                if (text is null)
                {
                    continue;
                }

                for (var column = cell.Column; column <= cell.LastColumn; column++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var hasPrevious = headers.TryGetValue(column, out var previous);
                    headers[column] = new ColumnHeader(
                        hasPrevious ? $"{previous.Text} {text}" : text,
                        text,
                        previous.HasMergedParent || previous.LeafMergedThroughRow < row,
                        cell.LastColumn > cell.Column ? cell.LastRow : null);
                }
            }
        }

        return headers;
    }

    private static (SheetBounds Bounds, SortedDictionary<int, List<SheetCell>> Rows) ReadRows(
        XElement root, IReadOnlyList<string> sharedStrings, CancellationToken cancellationToken)
    {
        var merges = new Dictionary<(int Row, int Column), (int LastRow, int LastColumn)>();
        foreach (var merge in root.Element(Ns + "mergeCells")?.Elements(Ns + "mergeCell") ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            if ((string?)merge.Attribute("ref") is { } reference)
            {
                var (firstRow, firstColumn, lastRow, lastColumn) = OpenXmlPackageHelper.ParseRangeReference(reference);
                merges[(firstRow, firstColumn)] = (lastRow, lastColumn);
            }
        }

        var rows = new SortedDictionary<int, List<SheetCell>>();
        var minRow = int.MaxValue;
        var minColumn = int.MaxValue;
        var maxRow = 0;
        var maxColumn = 0;
        var rowIndex = 0;
        foreach (var row in OpenXmlPackageHelper.EnumerateAnalysisRows(root))
        {
            cancellationToken.ThrowIfCancellationRequested();
            rowIndex = OpenXmlPackageHelper.ResolveRowIndex(row, rowIndex);
            var column = 0;
            foreach (var element in OpenXmlPackageHelper.EnumerateAnalysisCells(row))
            {
                cancellationToken.ThrowIfCancellationRequested();
                column = OpenXmlPackageHelper.ResolveColumnIndex(element, column);

                var hasFormula = element.Element(Ns + "f") is not null;
                var (hasValue, text, number) = ReadCellValue(element, sharedStrings, hasFormula);
                if (!hasValue)
                {
                    continue;
                }

                var (lastRow, lastColumn) = merges.GetValueOrDefault((rowIndex, column), (rowIndex, column));
                if (!rows.TryGetValue(rowIndex, out var cells))
                {
                    cells = [];
                    rows.Add(rowIndex, cells);
                }

                cells.Add(new SheetCell(column, lastColumn, lastRow, text, number, hasFormula));
                minRow = Math.Min(minRow, rowIndex);
                minColumn = Math.Min(minColumn, column);
                maxRow = Math.Max(maxRow, lastRow);
                maxColumn = Math.Max(maxColumn, lastColumn);
            }
        }

        var bounds = rows.Count == 0
            ? new SheetBounds(0, 0, 0, 0, true)
            : new SheetBounds(minRow, maxRow, minColumn, maxColumn, false);
        return (bounds, rows);
    }

    private static (bool HasValue, string? Text, double? Number) ReadCellValue(
        XElement cell, IReadOnlyList<string> sharedStrings, bool hasFormula)
    {
        var type = (string?)cell.Attribute("t");
        var value = (string?)cell.Element(Ns + "v");
        if (type is "s" or "inlineStr" or "str")
        {
            var text = type switch
            {
                "s" => ReadSharedString(value, sharedStrings),
                "inlineStr" => OpenXmlPackageHelper.ReadRichText(cell.Element(Ns + "is")),
                _ => value
            };
            return string.IsNullOrWhiteSpace(text) ? (hasFormula, null, null) : (true, text.Trim(), null);
        }

        if ((type is null or "n") &&
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number))
        {
            return (true, null, number);
        }

        var hasTypedValue = (type is "b" or "e" or "d") && !string.IsNullOrWhiteSpace(value);
        return (hasFormula || hasTypedValue, null, null);
    }

    private static string? ReadSharedString(string? indexText, IReadOnlyList<string> sharedStrings) =>
        int.TryParse(indexText, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index < sharedStrings.Count
            ? sharedStrings[index]
            : null;

    private static (int Start, int End) FindHeaderRows(
        SortedDictionary<int, List<SheetCell>> rows, SheetBounds bounds, int? headerSearchStartRow,
        CancellationToken cancellationToken)
    {
        var searchStart = Math.Max(bounds.MinRow, headerSearchStartRow ?? bounds.MinRow);
        var searchEnd = Math.Min(searchStart + 9, bounds.MaxRow);
        for (var row = searchStart; row <= searchEnd; row++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!rows.TryGetValue(row, out var cells) || !IsHeaderCandidate(rows, row, cells, out _))
            {
                continue;
            }

            // 表前“编制单位：…｜日期：…｜币种：…”说明行不能盖过下方真正的业务表头。
            if (LooksLikePreHeaderInfoRow(cells) && HasLaterStrongHeaderRow(rows, row, searchEnd, cancellationToken))
            {
                continue;
            }

            var headerLimit = Math.Min(searchStart + 5, bounds.MaxRow);
            return (row, ExtendHeader(rows, row, headerLimit, cells, cancellationToken));
        }

        return (0, 0);
    }

    private static bool IsHeaderCandidate(SortedDictionary<int, List<SheetCell>> rows, int row, List<SheetCell> cells,
        out bool singleTextWithYears)
    {
        singleTextWithYears = false;
        if (IsTitleRow(cells, row) || !cells.All(cell => cell.Text is not null || IsHeaderYear(cell)))
        {
            return false;
        }

        var textCount = cells.Count(cell => cell.Text is not null);
        var yearNumbers = cells.Where(cell => cell.Text is null).Select(cell => cell.Number!.Value).ToList();
        if (yearNumbers.Count >= 2 && !ArePlausibleHeaderYears(yearNumbers))
        {
            return false;
        }

        // 常规表头至少含 2 个文本格；“项目｜2024｜2025”这类 1 个文本格配至少 2 个连续年份且下方存在数据行也识别为表头。
        singleTextWithYears = textCount == 1 && yearNumbers.Count >= 2 && HasFollowingDataRow(rows, row);
        return textCount >= 2 || singleTextWithYears;
    }

    private static bool ContainsStrongHeaderLabels(List<SheetCell> cells) =>
        cells.Any(cell => cell.Text is { } text && StrongHeaderLabels.Contains(text.Trim()));

    private static bool LooksLikePreHeaderInfoRow(List<SheetCell> cells)
    {
        var texts = cells.Where(cell => cell.Text is not null)
            .Select(cell => cell.Text!.Trim())
            .Where(text => text.Length > 0)
            .ToList();
        if (texts.Count == 0)
        {
            return false;
        }

        foreach (var text in texts)
        {
            var separator = text.IndexOfAny(['：', ':']);
            var label = (separator >= 0 ? text[..separator] : text).Trim();
            if (PreHeaderInfoLabels.Contains(label, StringComparer.Ordinal))
            {
                // “金额单位”“编制单位”本身是元信息标签，不再因其含“金额”等字样被否定。
                continue;
            }

            // 行内出现明确业务数据列名（如“客户代码”“完成值”）时整行不是表前说明行，
            // 否则“编制人｜客户代码｜完成值”会被当成“编制人＋人名”吞掉首段真实表头。
            if (IsExplicitDataHeaderName(text)
                || PreHeaderBusinessKeywords.Any(word => text.Contains(word, StringComparison.Ordinal)))
            {
                return false;
            }
        }

        // 必须呈现元信息键值对结构：冒号键值，或“元信息标签格 + 紧邻非表头具体值格”。
        // 整行只是“日期｜单位｜数量｜完成值”这类互相独立的真实列名时，绝不判为表前说明行。
        var ordered = cells.OrderBy(cell => cell.Column).ToList();
        for (var index = 0; index < ordered.Count; index++)
        {
            var cell = ordered[index];
            if (cell.Text is null)
            {
                continue;
            }

            var text = cell.Text.Trim();
            if (text.Length == 0)
            {
                continue;
            }

            var separator = text.IndexOfAny(['：', ':']);
            if (separator >= 0
                && PreHeaderInfoLabels.Contains(text[..separator].Trim(), StringComparer.Ordinal))
            {
                return true;
            }

            if (!PreHeaderInfoLabels.Contains(text, StringComparer.Ordinal) || index + 1 >= ordered.Count)
            {
                continue;
            }

            var value = ordered[index + 1];
            if (value.Column != cell.LastColumn + 1)
            {
                continue;
            }

            if (StrongPreHeaderInfoLabels.Contains(text)
                ? IsStrongPreHeaderValue(value)
                : IsConcretePreHeaderValue(value))
            {
                return true;
            }
        }

        return false;
    }

    // 强表前标签右侧的普通人名、单位名也合法，只要非空且本身不是明确的表头列名。
    private static bool IsStrongPreHeaderValue(SheetCell cell)
    {
        if (cell.Number is not null)
        {
            return !IsHeaderYear(cell);
        }

        if (cell.Text is null)
        {
            return false;
        }

        var text = cell.Text.Trim();
        return text.Length > 0
            && text.IndexOfAny(['：', ':']) < 0
            && !PreHeaderInfoLabels.Contains(text, StringComparer.Ordinal)
            && !StrongHeaderLabels.Contains(text)
            && !IsExplicitDataHeaderName(text);
    }

    private static bool IsConcretePreHeaderValue(SheetCell cell)
    {
        if (cell.Number is not null)
        {
            // 数字具体值（如日期序列）算具体值；孤立的四位年份仍是表头列名。
            return !IsHeaderYear(cell);
        }

        if (cell.Text is null)
        {
            return false;
        }

        var text = cell.Text.Trim();
        return text.Length > 0
            && text.IndexOfAny(['：', ':']) < 0
            && !PreHeaderInfoLabels.Contains(text, StringComparer.Ordinal)
            && !StrongHeaderLabels.Contains(text)
            && !IsExplicitDataHeaderName(text)
            && (PreHeaderCurrencyValues.Contains(text, StringComparer.Ordinal)
                || PreHeaderDateValue.IsMatch(text)
                || PreHeaderOrganizationSuffixes.Any(suffix => text.EndsWith(suffix, StringComparison.Ordinal)));
    }

    // 复用 ExcelFormattingRules 的金额/非金额列名规则，判断文字是否本身就是明确的业务数据列名。
    private static bool IsExplicitDataHeaderName(string text) =>
        ExcelFormattingRules.IsNonMonetaryHeaderText(text)
        || ExcelFormattingRules.IsExplicitMonetaryHeaderText(text)
        || ExplicitDataHeaderKeywords.Any(word => text.Contains(word, StringComparison.Ordinal));

    private static bool HasLaterStrongHeaderRow(SortedDictionary<int, List<SheetCell>> rows, int startRow, int endRow,
        CancellationToken cancellationToken)
    {
        foreach (var (row, cells) in rows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (row <= startRow)
            {
                continue;
            }

            if (row > endRow)
            {
                return false;
            }

            if (IsHeaderCandidate(rows, row, cells, out _) && ContainsStrongHeaderLabels(cells))
            {
                return true;
            }
        }

        return false;
    }

    private static int ExtendHeader(SortedDictionary<int, List<SheetCell>> rows, int start, int limit,
        List<SheetCell> parents, CancellationToken cancellationToken)
    {
        var end = start;
        var mergedThrough = parents.Max(cell => cell.LastRow);
        for (var row = start + 1; row <= limit; row++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (rows.TryGetValue(row, out var children))
            {
                if (children.All(cell => cell.Text is not null || IsHeaderYear(cell)))
                {
                    var numericCells = children.Where(cell => cell.Text is null).ToList();
                    if (numericCells.Count > 0)
                    {
                        // 如果子行同时包含“未纵向合并父列下的新文字”（如“项目”下的“材料”）和数字，这是数据行，不是子表头。
                        var hasTextUnderUnmergedParent = children.Any(child =>
                            child.Text is not null
                            && parents.Any(parent => parent.Column == child.Column && parent.LastColumn == parent.Column && parent.LastRow < row));
                        if (hasTextUnderUnmergedParent)
                        {
                            break;
                        }

                        if (numericCells.Count >= 2 && !ArePlausibleGroupedHeaderYears(parents, numericCells))
                        {
                            break;
                        }
                    }

                    var followsMerge = children.Any(cell => cell.Text is not null)
                        ? row <= mergedThrough
                        : children.All(child => IsUnderMergedHeader(parents, child));
                    if (!followsMerge && !IsHeaderContinuation(parents, children))
                    {
                        break;
                    }
                }
                else if (!IsSequentialColumnNumbers(children) || !children.All(child => IsUnderMergedHeader(parents, child)))
                {
                    break;
                }

                mergedThrough = Math.Max(mergedThrough, children.Max(cell => cell.LastRow));
                parents = children;
            }
            else if (row > mergedThrough)
            {
                break;
            }

            end = row;
        }

        return end;
    }

    private static bool ArePlausibleGroupedHeaderYears(List<SheetCell> parents, List<SheetCell> numericCells)
    {
        var grouped = new Dictionary<(int Start, int End), List<double>>();
        var ungrouped = new List<double>();
        foreach (var cell in numericCells.OrderBy(c => c.Column))
        {
            var mergedParent = parents.FirstOrDefault(p =>
                p.LastColumn > p.Column && p.Column <= cell.Column && cell.LastColumn <= p.LastColumn);
            if (mergedParent.Column > 0)
            {
                var key = (mergedParent.Column, mergedParent.LastColumn);
                if (!grouped.TryGetValue(key, out var list))
                {
                    list = [];
                    grouped.Add(key, list);
                }

                list.Add(cell.Number!.Value);
            }
            else
            {
                ungrouped.Add(cell.Number!.Value);
            }
        }

        if (ungrouped.Count >= 2 && !ArePlausibleHeaderYears(ungrouped))
        {
            return false;
        }

        return grouped.Values.All(list => list.Count < 2 || ArePlausibleHeaderYears(list));
    }

    private static bool ArePlausibleHeaderYears(List<double> years)
    {
        if (years.Count < 2)
        {
            return true;
        }

        if (years.Any(year => year != Math.Truncate(year) || year is < 1900 or > 2100))
        {
            return false;
        }

        var direction = Math.Sign(years[1] - years[0]);
        if (direction == 0)
        {
            return false;
        }

        for (var i = 1; i < years.Count; i++)
        {
            // 只要求严格单调递增或递减，允许跨度较大的多年份对比表（如 2019 与 2025）。
            if ((years[i] - years[i - 1]) * direction < 1)
            {
                return false;
            }
        }

        return true;
    }

    private static bool HasFollowingDataRow(SortedDictionary<int, List<SheetCell>> rows, int headerRow) =>
        rows.Keys.Any(r => r > headerRow);

    private static bool IsTitleRow(List<SheetCell> cells, int row)
    {
        if (cells.Any(cell => cell.LastRow > row))
        {
            return false;
        }

        var width = cells.Sum(cell => cell.LastColumn - cell.Column + 1);
        return cells.Any(cell => cell.LastColumn > cell.Column && (cell.LastColumn - cell.Column + 1) * 5 >= width * 4);
    }

    private static bool IsHeaderYear(SheetCell cell) =>
        !cell.HasFormula && cell.Number is { } number && number == Math.Truncate(number)
        && number is >= 1900 and <= 2100;

    private static bool IsSequentialColumnNumbers(List<SheetCell> cells)
    {
        if (cells.Count is < 2 or > 99)
        {
            return false;
        }

        var expected = 1;
        foreach (var cell in cells.OrderBy(cell => cell.Column))
        {
            if (cell.Text is not null || cell.HasFormula || cell.Number != expected)
            {
                return false;
            }

            expected++;
        }

        return true;
    }

    private static bool IsHeaderContinuation(List<SheetCell> parents, List<SheetCell> children)
    {
        // 用合并列、列空位和单独的金额单位判断表头层级。
        var start = parents.Min(cell => cell.Column);
        var end = parents.Max(cell => cell.LastColumn);
        if (children.Any(child => child.Column < start || child.LastColumn > end))
        {
            return false;
        }

        if (children.Any(child => ExcelFormattingRules.IsMonetaryUnitLabel(child.Text)))
        {
            return true;
        }

        if (children.Count == 1)
        {
            var child = children[0];
            return parents.Any(parent => child.Column > parent.Column && child.Column <= parent.LastColumn)
                || (child.Text is { } text && SpecificPeriodLabel.IsMatch(text) && IsUnderMergedHeader(parents, child));
        }

        var parentColumns = parents.Select(parent => parent.Column).ToHashSet();
        return children.Any(child => !parentColumns.Contains(child.Column));
    }

    private static bool IsUnderMergedHeader(List<SheetCell> parents, SheetCell child) =>
        parents.Any(parent => parent.LastColumn > parent.Column
            && parent.Column <= child.Column && child.LastColumn <= parent.LastColumn);

    private static bool HasSerialNumbers(SortedDictionary<int, List<SheetCell>> rows, int firstColumn, int headerEnd,
        CancellationToken cancellationToken)
    {
        var count = 0;
        var previous = 0d;
        foreach (var (row, cells) in rows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (row <= headerEnd)
            {
                continue;
            }

            var cell = cells.Find(cell => cell.Column == firstColumn);
            if (cell.Column == 0)
            {
                continue;
            }

            if (count >= 3 && (cell.Text is "合计" or "小计" or "总计") && row == rows.Last().Key)
            {
                return true;
            }

            if (cell.Number is not { } number || number <= previous || number != Math.Truncate(number)
                || (count == 0 && number != 1))
            {
                return false;
            }

            previous = number;
            count++;
        }

        return count >= 3;
    }

    private readonly record struct ColumnHeader(string Text, string LeafText, bool HasMergedParent, int? LeafMergedThroughRow);
    private readonly record struct SheetCell(int Column, int LastColumn, int LastRow, string? Text, double? Number, bool HasFormula);
}
