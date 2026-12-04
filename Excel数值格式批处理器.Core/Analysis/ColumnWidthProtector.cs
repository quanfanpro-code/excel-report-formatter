using System.Globalization;
using System.Xml.Linq;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Core.Analysis;

/// <summary>
/// 按改写后数字的显示长度拓宽过窄列，避免 Excel 与 PDF 中金额显示为井号。
/// 只拓宽、不缩小，且保留同区间其他列的原有宽度。
/// </summary>
public sealed class ColumnWidthProtector
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private const double DefaultColumnWidth = 8.43;
    private const double MaxColumnWidth = 255;

    public int Widen(XDocument worksheetDoc, IReadOnlyDictionary<int, double> requiredWidths)
    {
        if (requiredWidths.Count == 0)
        {
            return 0;
        }

        var sheet = worksheetDoc.Root!;
        var format = sheet.Element(Ns + "sheetFormatPr");
        var defaultWidth = ClampWidth((double?)format?.Attribute("defaultColWidth")) ?? DefaultColumnWidth;
        var cols = sheet.Element(Ns + "cols");
        var widened = 0;
        if (cols is not null)
        {
            foreach (var col in cols.Elements(Ns + "col").ToList())
            {
                widened += SplitAndWiden(col, requiredWidths, defaultWidth);
            }
        }

        var covered = new bool[requiredWidths.Keys.Max() + 1];
        if (cols is not null)
        {
            foreach (var col in cols.Elements(Ns + "col"))
            {
                var min = (int)col.Attribute("min")!;
                var max = (int)col.Attribute("max")!;
                for (var column = Math.Max(min, 1); column <= Math.Min(max, covered.Length - 1); column++)
                {
                    covered[column] = true;
                }
            }
        }

        foreach (var (column, required) in requiredWidths.OrderBy(pair => pair.Key))
        {
            if (column <= 0 || column >= covered.Length || covered[column] || required <= defaultWidth)
            {
                continue;
            }

            if (cols is null)
            {
                cols = new XElement(Ns + "cols");
                OpenXmlPackageHelper.InsertWorksheetElementInOrder(sheet, cols);
            }

            var target = Math.Min(MaxColumnWidth, Math.Max(defaultWidth, required));
            var element = new XElement(Ns + "col",
                new XAttribute("min", column),
                new XAttribute("max", column),
                new XAttribute("width", FormatWidth(target)),
                new XAttribute("customWidth", 1));
            var next = cols.Elements(Ns + "col").FirstOrDefault(node => (int)node.Attribute("min")! > column);
            if (next is null)
            {
                cols.Add(element);
            }
            else
            {
                next.AddBeforeSelf(element);
            }

            widened++;
        }

        return widened;
    }

    private static int SplitAndWiden(XElement col, IReadOnlyDictionary<int, double> requiredWidths, double defaultWidth)
    {
        var min = (int)col.Attribute("min")!;
        var max = (int)col.Attribute("max")!;
        var explicitWidth = ClampWidth((double?)col.Attribute("width"));
        var hidden = (bool?)col.Attribute("hidden") == true;
        var baseWidth = hidden ? 0 : explicitWidth ?? defaultWidth;
        var desired = new double?[max - min + 1];
        var widened = 0;
        var needsSplit = false;
        for (var column = min; column <= max; column++)
        {
            var width = explicitWidth;
            if (!hidden && requiredWidths.TryGetValue(column, out var required))
            {
                var target = Math.Min(MaxColumnWidth, Math.Max(baseWidth, required));
                if (target > baseWidth + 0.001)
                {
                    width = target;
                    widened++;
                    needsSplit = true;
                }
            }

            desired[column - min] = width;
        }

        if (!needsSplit)
        {
            return 0;
        }

        var replacements = new List<XElement>();
        var runStart = min;
        for (var column = min + 1; column <= max + 1; column++)
        {
            if (column <= max && Nullable.Equals(desired[column - min], desired[runStart - min]))
            {
                continue;
            }

            var clone = new XElement(col);
            clone.SetAttributeValue("min", runStart);
            clone.SetAttributeValue("max", column - 1);
            if (desired[runStart - min] is { } width)
            {
                clone.SetAttributeValue("width", FormatWidth(width));
                clone.SetAttributeValue("customWidth", 1);
            }
            else
            {
                clone.Attribute("width")?.Remove();
                clone.Attribute("customWidth")?.Remove();
            }

            replacements.Add(clone);
            runStart = column;
        }

        col.ReplaceWith(replacements);
        return widened;
    }

    private static string FormatWidth(double width) =>
        width.ToString("0.##", CultureInfo.InvariantCulture);

    private static double? ClampWidth(double? width) =>
        width is > 0 ? Math.Min(width.Value, MaxColumnWidth) : null;
}
