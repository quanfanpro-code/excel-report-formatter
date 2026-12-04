using System.Globalization;
using System.Xml.Linq;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Core.Analysis;

public sealed class A4PageLayoutAnalyzer
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private const double PortraitUsableWidth = 510.24;
    private const double PortraitUsableHeight = 700.16;
    private const double LandscapeUsableWidth = 756.85;
    private const double LandscapeUsableHeight = 453.55;

    public A4PagePlan Analyze(string sheetName, XDocument worksheetDoc, IReadOnlyList<string> sharedStrings,
        ColumnAnalysisResult columnAnalysis, CancellationToken cancellationToken = default) =>
        Analyze(sheetName, worksheetDoc, sharedStrings, columnAnalysis, existingPrintAreas: null, cancellationToken);

    public A4PagePlan Analyze(string sheetName, XDocument worksheetDoc, IReadOnlyList<string> sharedStrings,
        ColumnAnalysisResult columnAnalysis, SheetBounds? existingPrintAreaBounds, CancellationToken cancellationToken = default) =>
        Analyze(sheetName, worksheetDoc, sharedStrings, columnAnalysis,
            existingPrintAreaBounds is { IsEmpty: false } b ? [b] : null, cancellationToken);

    public A4PagePlan Analyze(string sheetName, XDocument worksheetDoc, IReadOnlyList<string> sharedStrings,
        ColumnAnalysisResult columnAnalysis, IReadOnlyList<SheetBounds>? existingPrintAreas, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var activeAreas = existingPrintAreas is { Count: > 0 }
            ? existingPrintAreas.Where(a => !a.IsEmpty).ToList()
            : columnAnalysis.Bounds.IsEmpty ? [] : [columnAnalysis.Bounds];
        if (activeAreas.Count == 0)
        {
            return new A4PagePlan(PageOrientation.Portrait, 1, 0, 0, 0, PortraitUsableWidth, null, null);
        }

        var sheet = worksheetDoc.Root!;
        var sheetFormat = sheet.Element(Ns + "sheetFormatPr");
        var defaultColWidth = (double?)sheetFormat?.Attribute("defaultColWidth");
        var validDefaultColWidth = defaultColWidth > 0 ? Math.Min(defaultColWidth.Value, 255) : (double?)null;
        var defaultHeight = (double?)sheetFormat?.Attribute("defaultRowHeight") ?? 15;
        var implicitHeight = (bool?)sheetFormat?.Attribute("zeroHeight") == true ? 0 : defaultHeight;
        var maxAreaWidthPoints = 0d;
        var totalHeightPoints = 0d;
        foreach (var area in activeAreas)
        {
            var (areaWidth, areaHeight) = MeasureArea(sheet, area, sharedStrings, validDefaultColWidth, defaultHeight, implicitHeight, cancellationToken);
            maxAreaWidthPoints = Math.Max(maxAreaWidthPoints, areaWidth);
            totalHeightPoints += areaHeight;
        }

        var scaleWidth = Math.Max(maxAreaWidthPoints, 1);
        var portraitRatio = PortraitUsableWidth / scaleWidth;
        var portrait = portraitRatio >= ExcelFormattingRules.PortraitScaleThreshold;
        var usableWidth = portrait ? PortraitUsableWidth : LandscapeUsableWidth;
        var usableHeight = portrait ? PortraitUsableHeight : LandscapeUsableHeight;
        var effectiveScale = Math.Min(1, usableWidth / scaleWidth);
        var hasDrawing = sheet.Descendants(Ns + "drawing").Any();
        // 含图表/图片/印章时保留默认打印范围（不按数据区裁图），且绝不按数据行数硬压一页高。
        var keepDefaultPrintArea = existingPrintAreas is not { Count: > 0 } && hasDrawing;
        var fitHeight = !hasDrawing && activeAreas.Count == 1
            && totalHeightPoints * effectiveScale <= usableHeight * ExcelFormattingRules.SinglePageHeightTolerance
            ? 1 : 0;

        var bounds = columnAnalysis.Bounds.IsEmpty ? activeAreas[0] : columnAnalysis.Bounds;
        var start = OpenXmlPackageHelper.IndexToColumnName(bounds.MinColumn);
        var end = OpenXmlPackageHelper.IndexToColumnName(bounds.MaxColumn);
        var prefix = OpenXmlPackageHelper.FormatSheetPrefix(sheetName);
        var (headerStartRow, headerEndRow) = ResolvePrintTitleRows(
            worksheetDoc, sharedStrings, columnAnalysis, existingPrintAreas, activeAreas, cancellationToken);
        return new A4PagePlan(portrait ? PageOrientation.Portrait : PageOrientation.Landscape, 1, fitHeight,
            maxAreaWidthPoints, totalHeightPoints, portraitRatio,
            keepDefaultPrintArea
                ? null
                : FormattableString.Invariant($"{prefix}!${start}${bounds.MinRow}:${end}${bounds.MaxRow}"),
            BuildPrintTitlesFormula(prefix, headerStartRow, headerEndRow, existingPrintAreas, activeAreas));
    }

    /// <summary>已有打印区时，只从打印区首行重新识别表头，避免打印区外备注干扰。</summary>
    private static (int Start, int End) ResolvePrintTitleRows(XDocument worksheetDoc, IReadOnlyList<string> sharedStrings,
        ColumnAnalysisResult columnAnalysis, IReadOnlyList<SheetBounds>? existingPrintAreas,
        IReadOnlyList<SheetBounds> activeAreas, CancellationToken cancellationToken)
    {
        var start = columnAnalysis.HeaderStartRow;
        var end = columnAnalysis.HeaderEndRow;
        if (existingPrintAreas is not { Count: > 0 } || activeAreas.Count != 1)
        {
            return (start, end);
        }

        var area = activeAreas[0];
        if (start >= area.MinRow && end <= area.MaxRow && start > 0)
        {
            return (start, end);
        }

        var rescanned = new HeaderAndColumnAnalyzer().Analyze(worksheetDoc, sharedStrings, area.MinRow, cancellationToken);
        return (rescanned.HeaderStartRow, rescanned.HeaderEndRow);
    }

    /// <summary>
    /// 已有打印区时，重复表头必须限定在打印区的行范围之内，避免把打印区外的内部备注带进 PDF。
    /// 无法安全确定或存在多段不连续区域时返回空，保留原有重复设置不强加。
    /// </summary>
    private static string? BuildPrintTitlesFormula(string prefix, int headerStartRow, int headerEndRow,
        IReadOnlyList<SheetBounds>? existingPrintAreas, IReadOnlyList<SheetBounds> activeAreas)
    {
        if (headerStartRow <= 0 || headerEndRow <= 0)
        {
            return null;
        }

        if (existingPrintAreas is not { Count: > 0 })
        {
            return FormattableString.Invariant($"{prefix}!$1:${headerEndRow}");
        }

        if (activeAreas.Count != 1)
        {
            return null;
        }

        var area = activeAreas[0];
        return headerStartRow >= area.MinRow && headerEndRow <= area.MaxRow
            ? FormattableString.Invariant($"{prefix}!${headerStartRow}:${headerEndRow}")
            : null;
    }

    private static (double WidthPoints, double HeightPoints) MeasureArea(
        XElement sheet, SheetBounds bounds, IReadOnlyList<string> sharedStrings,
        double? validDefaultColWidth, double defaultHeight, double implicitHeight, CancellationToken cancellationToken)
    {
        var explicitWidths = ReadColumnWidths(sheet, bounds, cancellationToken);
        var estimatedWidths = new double[explicitWidths.Length];
        var height = (bounds.MaxRow - bounds.MinRow + 1) * implicitHeight;
        var rowIndex = 0;
        foreach (var row in OpenXmlPackageHelper.EnumerateAnalysisRows(sheet))
        {
            cancellationToken.ThrowIfCancellationRequested();
            rowIndex = OpenXmlPackageHelper.ResolveRowIndex(row, rowIndex);
            if (rowIndex < bounds.MinRow || rowIndex > bounds.MaxRow)
            {
                continue;
            }

            height += (IsHidden(row) ? 0 : (double?)row.Attribute("ht") ?? defaultHeight) - implicitHeight;
            var column = 0;
            foreach (var cell in OpenXmlPackageHelper.EnumerateAnalysisCells(row))
            {
                cancellationToken.ThrowIfCancellationRequested();
                column = OpenXmlPackageHelper.ResolveColumnIndex(cell, column);
                if (column >= bounds.MinColumn && column <= bounds.MaxColumn && explicitWidths[column] is null)
                {
                    var text = ReadDisplayText(cell, sharedStrings);
                    var width = 2;
                    foreach (var rune in text.EnumerateRunes())
                    {
                        width += rune.Value is (>= 0x2E80 and <= 0xA4CF) or (>= 0xAC00 and <= 0xD7AF)
                            or (>= 0xF900 and <= 0xFAFF) or (>= 0xFF01 and <= 0xFF60)
                            or (>= 0xFFE0 and <= 0xFFE6) or (>= 0x20000 and <= 0x323AF) ? 2 : 1;
                        if (width >= 50)
                        {
                            break;
                        }
                    }

                    estimatedWidths[column] = Math.Max(estimatedWidths[column], Math.Clamp(width, 9, 50));
                }
            }
        }

        var widthInCharacters = 0d;
        for (var column = bounds.MinColumn; column <= bounds.MaxColumn; column++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            widthInCharacters += explicitWidths[column] ?? validDefaultColWidth ?? Math.Max(estimatedWidths[column], 9);
        }

        return (widthInCharacters * 5.6, height);
    }

    private static double?[] ReadColumnWidths(XElement sheet, SheetBounds bounds, CancellationToken cancellationToken)
    {
        var widths = new double?[bounds.MaxColumn + 1];
        foreach (var col in sheet.Descendants(Ns + "col"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (col.Attribute("min") is null || col.Attribute("max") is null)
            {
                continue;
            }

            var min = Math.Max((int)col.Attribute("min")!, bounds.MinColumn);
            var max = Math.Min((int)col.Attribute("max")!, bounds.MaxColumn);
            var width = (double?)col.Attribute("width");
            var explicitWidth = IsHidden(col) ? 0 : width > 0 ? Math.Min(width.Value, 255) : (double?)null;
            for (var column = min; column <= max; column++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                widths[column] = explicitWidth;
            }
        }

        return widths;
    }

    private static bool IsHidden(XElement element) => (bool?)element.Attribute("hidden") == true;

    private static string ReadDisplayText(XElement cell, IReadOnlyList<string> sharedStrings)
    {
        var value = (string?)cell.Element(Ns + "v") ?? "";
        return (string?)cell.Attribute("t") switch
        {
            "inlineStr" => OpenXmlPackageHelper.ReadRichText(cell.Element(Ns + "is")),
            "s" => int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var index)
                && index < sharedStrings.Count ? sharedStrings[index] : "",
            _ => value
        };
    }
}
