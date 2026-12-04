using System.Collections.Frozen;
using System.Globalization;
using System.Xml.Linq;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Core.Analysis;

public sealed class HeaderAndColumnAnalyzer
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;

    public ColumnAnalysisResult Analyze(
        XDocument worksheetDoc, IReadOnlyList<string> sharedStrings, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var (bounds, rows) = ReadRows(worksheetDoc.Root, sharedStrings, cancellationToken);
        if (bounds.IsEmpty)
        {
            return new ColumnAnalysisResult(bounds, 0, 0, FrozenSet<int>.Empty, FrozenDictionary<int, string>.Empty);
        }

        var (headerStart, headerEnd) = FindHeaderRows(rows, bounds, cancellationToken);
        var headers = ReadColumnHeaders(rows, headerStart, headerEnd, cancellationToken);
        var excluded = new HashSet<int>();
        foreach (var (column, text) in headers)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (ExcelFormattingRules.IsNonMonetaryHeaderText(text))
            {
                excluded.Add(column);
            }
        }

        if (HasSerialNumbers(rows, bounds.MinColumn, headerEnd, cancellationToken))
        {
            excluded.Add(bounds.MinColumn);
        }

        return new ColumnAnalysisResult(bounds, headerStart, headerEnd, excluded.ToFrozenSet(), headers.ToFrozenDictionary());
    }

    private static Dictionary<int, string> ReadColumnHeaders(
        SortedDictionary<int, List<SheetCell>> rows, int start, int end, CancellationToken cancellationToken)
    {
        var headers = new Dictionary<int, string>();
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
                if (cell.Text is not { } text)
                {
                    continue;
                }

                for (var column = cell.Column; column <= cell.LastColumn; column++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    headers[column] = headers.TryGetValue(column, out var parent) ? $"{parent} {text}" : text;
                }
            }
        }

        return headers;
    }

    private static (SheetBounds Bounds, SortedDictionary<int, List<SheetCell>> Rows) ReadRows(
        XElement? root, IReadOnlyList<string> sharedStrings, CancellationToken cancellationToken)
    {
        var merges = new Dictionary<(int Row, int Column), (int LastRow, int LastColumn)>();
        foreach (var merge in root?.Element(Ns + "mergeCells")?.Elements(Ns + "mergeCell") ?? [])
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
        foreach (var row in root?.Element(Ns + "sheetData")?.Elements(Ns + "row") ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            rowIndex = (int?)row.Attribute("r") ?? rowIndex + 1;
            var column = 0;
            foreach (var element in row.Elements(Ns + "c"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if ((string?)element.Attribute("r") is { } address)
                {
                    (rowIndex, column) = OpenXmlPackageHelper.ParseCellReference(address);
                }
                else
                {
                    column++;
                }

                var (hasValue, text, number) = ReadCellValue(element, sharedStrings);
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

                cells.Add(new SheetCell(column, lastColumn, lastRow, text, number));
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
        XElement cell, IReadOnlyList<string> sharedStrings)
    {
        var type = (string?)cell.Attribute("t");
        var value = (string?)cell.Element(Ns + "v");
        var hasFormula = cell.Element(Ns + "f") is not null;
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
        SortedDictionary<int, List<SheetCell>> rows, SheetBounds bounds, CancellationToken cancellationToken)
    {
        var searchEnd = Math.Min(bounds.MinRow + 9, bounds.MaxRow);
        for (var row = bounds.MinRow; row <= searchEnd; row++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!rows.TryGetValue(row, out var cells) || cells.Count < 2 || cells.Any(cell => cell.Text is null)
                || IsTitleRow(cells, row))
            {
                continue;
            }

            var headerLimit = Math.Min(bounds.MinRow + 5, bounds.MaxRow);
            return (row, ExtendHeader(rows, row, headerLimit, cells, cancellationToken));
        }

        return (0, 0);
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
                if (children.Any(cell => cell.Text is null)
                    || (row > mergedThrough && !IsHeaderContinuation(parents, children)))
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

    private static bool IsTitleRow(List<SheetCell> cells, int row)
    {
        if (cells.Any(cell => cell.LastRow > row))
        {
            return false;
        }

        var width = cells.Sum(cell => cell.LastColumn - cell.Column + 1);
        return cells.Any(cell => cell.LastColumn > cell.Column && (cell.LastColumn - cell.Column + 1) * 5 >= width * 4);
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
            var column = children[0].Column;
            return parents.Any(parent => column > parent.Column && column <= parent.LastColumn);
        }

        var parentColumns = parents.Select(parent => parent.Column).ToHashSet();
        return children.Any(child => !parentColumns.Contains(child.Column));
    }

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

    private readonly record struct SheetCell(int Column, int LastColumn, int LastRow, string? Text, double? Number);
}
