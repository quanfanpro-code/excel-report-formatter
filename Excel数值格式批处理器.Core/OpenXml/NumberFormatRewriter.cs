using System.Globalization;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed class NumberFormatRewriter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private const int FirstCustomFormatId = 164;
    private const int PercentageFormatId = 10;

    public int RewriteWorksheet(XDocument worksheetDoc, XDocument stylesDoc, ColumnAnalysisResult columnAnalysis,
        CancellationToken cancellationToken = default) =>
        RewriteWorksheet(worksheetDoc, stylesDoc, columnAnalysis, null, cancellationToken);

    /// <summary>
    /// 改写金额与百分比格式，并记录各列按改写后显示文本估算的最小列宽。
    /// </summary>
    public int RewriteWorksheet(XDocument worksheetDoc, XDocument stylesDoc, ColumnAnalysisResult columnAnalysis,
        IDictionary<int, double>? requiredColumnWidths, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var styles = stylesDoc.Root!;
        var formats = styles.Element(Ns + "numFmts");
        if (formats is null)
        {
            formats = new XElement(Ns + "numFmts");
            styles.AddFirst(formats);
        }

        var formatCodes = new Dictionary<int, string>();
        foreach (var format in formats.Elements(Ns + "numFmt"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            formatCodes[(int)format.Attribute("numFmtId")!] = (string)format.Attribute("formatCode")!;
        }

        var amountCode = ExcelFormattingRules.GetTargetNumberFormat();
        var amountId = formatCodes.FirstOrDefault(entry => entry.Key >= FirstCustomFormatId && entry.Value == amountCode).Key;
        if (amountId == 0)
        {
            amountId = checked(formatCodes.Keys.Aggregate(FirstCustomFormatId - 1, Math.Max) + 1);
            formats.Add(new XElement(Ns + "numFmt", new XAttribute("numFmtId", amountId), new XAttribute("formatCode", amountCode)));
        }

        formats.SetAttributeValue("count", formats.Elements(Ns + "numFmt").Count());

        var xfs = EnsureCellFormats(styles);
        var parentStyles = styles.Element(Ns + "cellStyleXfs")?.Elements(Ns + "xf").ToArray() ?? [];
        var stylesByIndex = xfs.Elements(Ns + "xf").ToList();
        var existing = new Dictionary<XNode, int>(XNode.EqualityComparer);
        for (var i = 0; i < stylesByIndex.Count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            existing.TryAdd(stylesByIndex[i], i);
        }

        var mappedStyles = new Dictionary<int, int>();
        var formatDecisions = new Dictionary<int, CellFormatDecision>();
        var formatted = 0;
        var rowIndex = 0;
        foreach (var row in OpenXmlPackageHelper.EnumerateAllRows(worksheetDoc.Root!))
        {
            cancellationToken.ThrowIfCancellationRequested();
            rowIndex = OpenXmlPackageHelper.ResolveRowIndex(row, rowIndex);
            var headerBlock = columnAnalysis.FindHeaderBlock(rowIndex);
            var isSubHeaderRow = headerBlock is { } block && rowIndex >= block.StartRow && rowIndex <= block.EndRow;
            var excludedColumns = headerBlock?.ExcludedColumns ?? columnAnalysis.ExcludedColumns;
            var column = 0;
            foreach (var cell in OpenXmlPackageHelper.EnumerateAllCells(row))
            {
                cancellationToken.ThrowIfCancellationRequested();
                StylesheetRewriter.RewriteRichText(cell.Elements(Ns + "is"), cancellationToken);
                column = OpenXmlPackageHelper.ResolveColumnIndex(cell, column);
                if (rowIndex <= columnAnalysis.HeaderEndRow || !IsNumeric(cell))
                {
                    continue;
                }

                var index = (int?)cell.Attribute("s") ?? 0;
                if (index < 0 || index >= stylesByIndex.Count)
                {
                    if (isSubHeaderRow || excludedColumns.Contains(column))
                    {
                        continue;
                    }

                    throw new InvalidOperationException($"单元格样式索引 {index} 超出范围。");
                }

                if (!formatDecisions.TryGetValue(index, out var decision))
                {
                    var style = stylesByIndex[index];
                    var numFmt = GetEffectiveNumberFormat(style, parentStyles);
                    var code = formatCodes.GetValueOrDefault(numFmt);
                    var action = IsDateStyle(numFmt, code)
                        ? CellFormatAction.Skip
                        : ExcelFormattingRules.IsHiddenNumberFormat(code) || ExcelFormattingRules.IsZeroPaddedNumberFormat(code)
                            ? CellFormatAction.Skip
                            : ExcelFormattingRules.HasLiteralPercentSign(code) || ExcelFormattingRules.HasUnitScalingCommas(code)
                                ? CellFormatAction.PreserveAlign
                                : ExcelFormattingRules.IsBuiltInPercentageFormatId(numFmt) || ExcelFormattingRules.IsPercentageNumberFormat(code)
                                    ? CellFormatAction.Percentage
                                    : CellFormatAction.Amount;
                    decision = new CellFormatDecision(action, numFmt, code);
                    formatDecisions.Add(index, decision);
                }

                if (isSubHeaderRow)
                {
                    continue;
                }

                var excluded = excludedColumns.Contains(column);
                if (decision.Action is CellFormatAction.Amount or CellFormatAction.Percentage)
                {
                    if (!excluded)
                    {
                        RecordRequiredWidth(requiredColumnWidths, column, cell, decision.Action == CellFormatAction.Percentage,
                            stylesByIndex[index], parentStyles, styles);
                    }
                }
                else
                {
                    // 列宽检查与格式改写解耦：保留原格式的千元/百万元金额与日期列在换字体后同样要防井号。
                    RecordPreservedWidth(requiredColumnWidths, column, cell, decision, stylesByIndex[index], parentStyles, styles);
                }

                if (excluded)
                {
                    continue;
                }

                if (!mappedStyles.TryGetValue(index, out var targetIndex))
                {
                    targetIndex = index;
                    if (decision.Action != CellFormatAction.Skip)
                    {
                        var style = stylesByIndex[index];
                        var clone = new XElement(style);
                        clone.SetAttributeValue("numFmtId", decision.Action switch
                        {
                            CellFormatAction.PreserveAlign => GetEffectiveNumberFormat(style, parentStyles),
                            CellFormatAction.Percentage => PercentageFormatId,
                            _ => amountId
                        });
                        clone.SetAttributeValue("applyNumberFormat", 1);
                        clone.SetAttributeValue("applyAlignment", 1);
                        var alignment = clone.Element(Ns + "alignment");
                        if ((alignment is null || (bool?)style.Attribute("applyAlignment") == false)
                            && (int?)style.Attribute("xfId") is { } parent && parent >= 0 && parent < parentStyles.Length
                            && parentStyles[parent].Element(Ns + "alignment") is { } inherited)
                        {
                            alignment?.Remove();
                            alignment = new XElement(inherited);
                            clone.AddFirst(alignment);
                        }

                        if (alignment is null)
                        {
                            alignment = new XElement(Ns + "alignment");
                            clone.AddFirst(alignment);
                        }

                        alignment.SetAttributeValue("horizontal", "right");
                        if (!existing.TryGetValue(clone, out targetIndex))
                        {
                            targetIndex = stylesByIndex.Count;
                            stylesByIndex.Add(clone);
                            xfs.Add(clone);
                            existing.Add(clone, targetIndex);
                        }
                    }

                    mappedStyles.Add(index, targetIndex);
                }

                if (targetIndex != index)
                {
                    cell.SetAttributeValue("s", targetIndex);
                    formatted++;
                }
            }
        }

        xfs.SetAttributeValue("count", stylesByIndex.Count);
        return formatted;
    }

    internal static void CompactCellFormats(XDocument stylesDoc, IReadOnlyList<XDocument> worksheets, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var xfs = stylesDoc.Root?.Element(Ns + "cellXfs");
        if (xfs is null)
        {
            return;
        }

        var oldStyles = xfs.Elements(Ns + "xf").ToList();
        if (oldStyles.Count <= 1)
        {
            return;
        }

        var usedIndices = new HashSet<int> { 0 };
        foreach (var worksheet in worksheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var row in OpenXmlPackageHelper.EnumerateAllRows(worksheet.Root!))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if ((int?)row.Attribute("s") is { } rowStyle && rowStyle >= 0 && rowStyle < oldStyles.Count)
                {
                    usedIndices.Add(rowStyle);
                }

                foreach (var cell in OpenXmlPackageHelper.EnumerateAllCells(row))
                {
                    if ((int?)cell.Attribute("s") is { } cellStyle && cellStyle >= 0 && cellStyle < oldStyles.Count)
                    {
                        usedIndices.Add(cellStyle);
                    }
                }
            }

            foreach (var col in worksheet.Root?.Descendants(Ns + "col") ?? [])
            {
                if ((int?)col.Attribute("style") is { } colStyle && colStyle >= 0 && colStyle < oldStyles.Count)
                {
                    usedIndices.Add(colStyle);
                }
            }
        }

        var newStyles = new List<XElement>();
        var dedup = new Dictionary<XNode, int>(XNode.EqualityComparer);
        var remap = new Dictionary<int, int>();
        foreach (var oldIndex in usedIndices.Order())
        {
            cancellationToken.ThrowIfCancellationRequested();
            var xf = oldStyles[oldIndex];
            if (!dedup.TryGetValue(xf, out var newIndex))
            {
                newIndex = newStyles.Count;
                newStyles.Add(xf);
                dedup.Add(xf, newIndex);
            }

            remap[oldIndex] = newIndex;
        }

        if (newStyles.Count == oldStyles.Count)
        {
            return;
        }

        xfs.ReplaceNodes(newStyles);
        xfs.SetAttributeValue("count", newStyles.Count);

        foreach (var worksheet in worksheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var row in OpenXmlPackageHelper.EnumerateAllRows(worksheet.Root!))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if ((int?)row.Attribute("s") is { } rowStyle && remap.TryGetValue(rowStyle, out var mappedRowStyle))
                {
                    row.SetAttributeValue("s", mappedRowStyle);
                }

                foreach (var cell in OpenXmlPackageHelper.EnumerateAllCells(row))
                {
                    if ((int?)cell.Attribute("s") is { } cellStyle && remap.TryGetValue(cellStyle, out var mappedCellStyle))
                    {
                        cell.SetAttributeValue("s", mappedCellStyle);
                    }
                }
            }

            foreach (var col in worksheet.Root?.Descendants(Ns + "col") ?? [])
            {
                if ((int?)col.Attribute("style") is { } colStyle && remap.TryGetValue(colStyle, out var mappedColStyle))
                {
                    col.SetAttributeValue("style", mappedColStyle);
                }
            }
        }
    }

    private static void RecordRequiredWidth(IDictionary<int, double>? requiredColumnWidths, int column,
        XElement cell, bool percentage, XElement style, XElement[] parentStyles, XElement stylesRoot)
    {
        if (requiredColumnWidths is null)
        {
            return;
        }

        double width;
        if (double.TryParse((string?)cell.Element(Ns + "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            && double.IsFinite(value))
        {
            var text = percentage
                ? (value * 100).ToString("0.00", CultureInfo.InvariantCulture) + "%"
                : value.ToString("#,##0.00;-#,##0.00", CultureInfo.InvariantCulture);
            // 预留三个字符宽度，容纳粗体、分隔符及显示余量。
            width = Math.Max(9, (text.Length * 0.95 + 3 + ReadIndent(style, parentStyles))
                * ReadFontScale(style, parentStyles, stylesRoot));
        }
        else if (cell.Element(Ns + "f") is not null)
        {
            // 公式尚无缓存值时无法按实际结果估算，按足以容纳常见九到十一位千分位金额的保守宽度预留。
            var baseWidth = percentage ? 10d : 16.5d;
            width = Math.Max(9, (baseWidth + ReadIndent(style, parentStyles)) * ReadFontScale(style, parentStyles, stylesRoot));
        }
        else
        {
            return;
        }

        requiredColumnWidths[column] = Math.Max(requiredColumnWidths.TryGetValue(column, out var existing) ? existing : 0, width);
    }

    private static bool IsDateStyle(int numFmtId, string? code) =>
        ExcelFormattingRules.IsBuiltInDateFormatId(numFmtId)
        || numFmtId is (>= 27 and <= 36 or >= 50 and <= 54)
        || ExcelFormattingRules.IsDateNumberFormat(code);

    /// <summary>
    /// 对保留原格式的日期列和单位缩放金额列，同样按实际显示文本估算最小列宽。
    /// </summary>
    private static void RecordPreservedWidth(IDictionary<int, double>? requiredColumnWidths, int column,
        XElement cell, CellFormatDecision decision, XElement style, XElement[] parentStyles, XElement stylesRoot)
    {
        if (requiredColumnWidths is null)
        {
            return;
        }

        var isDate = IsDateStyle(decision.NumberFormatId, decision.NumberFormatCode);
        var scalingCommas = ExcelFormattingRules.GetUnitScalingCommaCount(decision.NumberFormatCode);
        if (!isDate && scalingCommas == 0)
        {
            return;
        }

        double length;
        if (double.TryParse((string?)cell.Element(Ns + "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            && double.IsFinite(value))
        {
            length = isDate
                ? EstimateDateFormatLength(decision.NumberFormatCode, decision.NumberFormatId)
                : (value / Math.Pow(1000, scalingCommas)).ToString("#,##0.00;-#,##0.00", CultureInfo.InvariantCulture).Length;
        }
        else if (cell.Element(Ns + "f") is not null)
        {
            length = isDate ? 12 : 14;
        }
        else
        {
            return;
        }

        var width = Math.Max(9, (length * 0.95 + 3 + ReadIndent(style, parentStyles))
            * ReadFontScale(style, parentStyles, stylesRoot));
        requiredColumnWidths[column] = Math.Max(requiredColumnWidths.TryGetValue(column, out var existing) ? existing : 0, width);
    }

    /// <summary>按日期格式中的年月日与文字标记估算显示文本长度，无法解析时按常见日期保守取值。</summary>
    private static int EstimateDateFormatLength(string? format, int numFmtId)
    {
        if (string.IsNullOrWhiteSpace(format))
        {
            return numFmtId switch
            {
                18 or 19 or 20 or 21 or 45 or 46 or 47 => 8,
                22 or 55 => 16,
                _ => 10
            };
        }

        var length = 0;
        for (var i = 0; i < format.Length;)
        {
            var character = format[i];
            if (character is '\\' or '_' or '*')
            {
                i += 2;
                continue;
            }

            if (character == '"')
            {
                var end = format.IndexOf('"', i + 1);
                if (end < 0)
                {
                    break;
                }

                length += end - i - 1;
                i = end + 1;
                continue;
            }

            if (character == '[')
            {
                var end = format.IndexOf(']', i + 1);
                if (end < 0)
                {
                    break;
                }

                var token = format[(i + 1)..end];
                length += token.ToLowerInvariant() is "h" or "hh" or "hhh" ? 3 : token.ToLowerInvariant() is "m" or "mm" or "s" or "ss" ? 2 : 0;
                i = end + 1;
                continue;
            }

            if (char.IsAsciiLetter(character))
            {
                var run = 1;
                while (i + run < format.Length && char.ToLowerInvariant(format[i + run]) == char.ToLowerInvariant(character))
                {
                    run++;
                }

                length += char.ToLowerInvariant(character) switch
                {
                    'y' => run >= 3 ? 4 : 2,
                    'd' => run >= 3 ? 4 : 2,
                    'm' => 2,
                    'h' or 's' => 2,
                    _ => run
                };
                i += run;
                continue;
            }

            length++;
            i++;
        }

        return Math.Clamp(length, 5, 30);
    }

    private static double ReadIndent(XElement style, XElement[] parents)
    {
        var alignment = style.Element(Ns + "alignment");
        if ((alignment is null || (bool?)style.Attribute("applyAlignment") == false)
            && (int?)style.Attribute("xfId") is { } parent && parent >= 0 && parent < parents.Length
            && parents[parent].Element(Ns + "alignment") is { } inherited)
        {
            alignment = inherited;
        }

        return (double?)alignment?.Attribute("indent") ?? 0;
    }

    private static double ReadFontScale(XElement style, XElement[] parents, XElement stylesRoot)
    {
        var fontId = (int?)style.Attribute("fontId");
        if (((fontId is null || (bool?)style.Attribute("applyFont") == false)
                && (int?)style.Attribute("xfId") is { } parent && parent >= 0 && parent < parents.Length)
            && (int?)parents[parent].Attribute("fontId") is { } inherited)
        {
            fontId = inherited;
        }

        var font = stylesRoot.Element(Ns + "fonts")?.Elements(Ns + "font").ElementAtOrDefault(fontId ?? 0);
        var size = (double?)font?.Element(Ns + "sz")?.Attribute("val") ?? 11;
        return Math.Max(0.85d, size / 10d);
    }

    private static bool IsNumeric(XElement cell) =>
        (string?)cell.Attribute("t") is null or "n"
        && (cell.Element(Ns + "f") is not null
            || (double.TryParse((string?)cell.Element(Ns + "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
                && double.IsFinite(value)));

    internal static int GetEffectiveNumberFormat(XElement style, XElement[] parents)
    {
        var id = (int?)style.Attribute("numFmtId");
        if ((id is null || (bool?)style.Attribute("applyNumberFormat") == false)
            && (int?)style.Attribute("xfId") is { } parent && parent >= 0 && parent < parents.Length)
        {
            return (int?)parents[parent].Attribute("numFmtId") ?? 0;
        }

        return id ?? 0;
    }

    private static XElement EnsureCellFormats(XElement styles)
    {
        var xfs = styles.Element(Ns + "cellXfs");
        if (xfs is null)
        {
            xfs = new XElement(Ns + "cellXfs");
            var next = styles.Elements().FirstOrDefault(element => element.Name.Namespace == Ns
                && element.Name.LocalName is "cellStyles" or "dxfs" or "tableStyles" or "colors" or "extLst");
            if (next is null)
            {
                styles.Add(xfs);
            }
            else
            {
                next.AddBeforeSelf(xfs);
            }
        }

        if (xfs.Element(Ns + "xf") is null)
        {
            xfs.Add(new XElement(Ns + "xf"));
        }

        return xfs;
    }

    private enum CellFormatAction
    {
        Skip,
        PreserveAlign,
        Percentage,
        Amount
    }

    private readonly record struct CellFormatDecision(CellFormatAction Action, int NumberFormatId, string? NumberFormatCode);
}
