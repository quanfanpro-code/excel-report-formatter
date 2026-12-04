using System.Globalization;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed class NumberFormatRewriter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private const int FirstCustomFormatId = 164;
    private const int PercentageFormatId = 10;

    public int RewriteWorksheet(XDocument worksheetDoc, XDocument stylesDoc, ColumnAnalysisResult columnAnalysis,
        CancellationToken cancellationToken = default)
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
        var formatted = 0;
        var rowIndex = 0;
        foreach (var row in worksheetDoc.Root?.Element(Ns + "sheetData")?.Elements(Ns + "row") ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            var firstAddress = (string?)row.Element(Ns + "c")?.Attribute("r");
            rowIndex = (int?)row.Attribute("r") ?? (firstAddress is null
                ? rowIndex + 1 : OpenXmlPackageHelper.ParseCellReference(firstAddress).Row);
            var column = 0;
            foreach (var cell in row.Elements(Ns + "c"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                StylesheetRewriter.RewriteRichText(cell.Elements(Ns + "is"), cancellationToken);
                column = (string?)cell.Attribute("r") is { } address
                    ? OpenXmlPackageHelper.ParseCellReference(address).Column : column + 1;
                if (rowIndex <= columnAnalysis.HeaderEndRow || columnAnalysis.ExcludedColumns.Contains(column) || !IsNumeric(cell))
                {
                    continue;
                }

                var index = (int?)cell.Attribute("s") ?? 0;
                if (!mappedStyles.TryGetValue(index, out var targetIndex))
                {
                    if (index < 0 || index >= stylesByIndex.Count)
                    {
                        throw new InvalidOperationException($"单元格样式索引 {index} 超出范围。");
                    }

                    var style = stylesByIndex[index];
                    var numFmt = GetEffectiveNumberFormat(style, parentStyles);
                    var code = formatCodes.GetValueOrDefault(numFmt);
                    targetIndex = index;
                    if (!ExcelFormattingRules.IsBuiltInDateFormatId(numFmt) && numFmt is not (>= 27 and <= 36 or >= 50 and <= 54)
                        && !ExcelFormattingRules.IsDateNumberFormat(code))
                    {
                        var isLiteralPercent = ExcelFormattingRules.HasLiteralPercentSign(code);
                        var target = isLiteralPercent
                            ? numFmt
                            : ExcelFormattingRules.IsBuiltInPercentageFormatId(numFmt) || ExcelFormattingRules.IsPercentageNumberFormat(code)
                                ? PercentageFormatId
                                : amountId;
                        var clone = new XElement(style);
                        clone.SetAttributeValue("numFmtId", target);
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
            foreach (var row in worksheet.Root?.Element(Ns + "sheetData")?.Elements(Ns + "row") ?? [])
            {
                cancellationToken.ThrowIfCancellationRequested();
                if ((int?)row.Attribute("s") is { } rowStyle && rowStyle >= 0 && rowStyle < oldStyles.Count)
                {
                    usedIndices.Add(rowStyle);
                }

                foreach (var cell in row.Elements(Ns + "c"))
                {
                    if ((int?)cell.Attribute("s") is { } cellStyle && cellStyle >= 0 && cellStyle < oldStyles.Count)
                    {
                        usedIndices.Add(cellStyle);
                    }
                }
            }

            foreach (var col in worksheet.Root?.Elements(Ns + "cols").Elements(Ns + "col") ?? [])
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
            foreach (var row in worksheet.Root?.Element(Ns + "sheetData")?.Elements(Ns + "row") ?? [])
            {
                cancellationToken.ThrowIfCancellationRequested();
                if ((int?)row.Attribute("s") is { } rowStyle && remap.TryGetValue(rowStyle, out var mappedRowStyle))
                {
                    row.SetAttributeValue("s", mappedRowStyle);
                }

                foreach (var cell in row.Elements(Ns + "c"))
                {
                    if ((int?)cell.Attribute("s") is { } cellStyle && remap.TryGetValue(cellStyle, out var mappedCellStyle))
                    {
                        cell.SetAttributeValue("s", mappedCellStyle);
                    }
                }
            }

            foreach (var col in worksheet.Root?.Elements(Ns + "cols").Elements(Ns + "col") ?? [])
            {
                if ((int?)col.Attribute("style") is { } colStyle && remap.TryGetValue(colStyle, out var mappedColStyle))
                {
                    col.SetAttributeValue("style", mappedColStyle);
                }
            }
        }
    }

    private static bool IsNumeric(XElement cell) =>
        (string?)cell.Attribute("t") is null or "n"
        && (cell.Element(Ns + "f") is not null
            || (double.TryParse((string?)cell.Element(Ns + "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
                && double.IsFinite(value)));

    private static int GetEffectiveNumberFormat(XElement style, XElement[] parents)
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
}
