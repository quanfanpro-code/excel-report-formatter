using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed class WorkbookIntegrityValidator
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private static readonly XNamespace McNs = OpenXmlPackageHelper.MarkupCompatibilityNs;
    public const int MaxExcelCellFormats = 65_490;
    private static readonly HashSet<XName> SingletonWorksheetElements =
    [
        Ns + "sheetPr", Ns + "dimension", Ns + "sheetViews", Ns + "sheetFormatPr",
        Ns + "sheetData", Ns + "mergeCells", Ns + "printOptions", Ns + "pageMargins",
        Ns + "pageSetup", Ns + "headerFooter"
    ];

    public void Validate(string sourcePath, string outputPath, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        try
        {
            using var source = ZipFile.OpenRead(sourcePath);
            using var output = ZipFile.OpenRead(outputPath);
            var (sourceBook, _, sourceStrings) = ReadWorkbook(source, requireStyles: false, cancellationToken);
            var (outputBook, outputStyles, outputStrings) = ReadWorkbook(output, requireStyles: true, cancellationToken);
            var sourceSheets = OpenXmlPackageHelper.ReadWorksheetParts(source);
            var outputSheets = OpenXmlPackageHelper.ReadWorksheetParts(output);
            if (!ReadSheetIdentities(sourceBook, cancellationToken).SequenceEqual(ReadSheetIdentities(outputBook, cancellationToken))
                || !sourceSheets.SequenceEqual(outputSheets))
            {
                throw new InvalidOperationException("工作表清单、顺序、标识或状态与源工作簿不一致。");
            }

            var styleCount = ValidateStyles(outputStyles!, cancellationToken);
            foreach (var sheet in sourceSheets)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var sourceSheet = ReadRoot(source, sheet.EntryPath, Ns + "worksheet");
                var outputSheet = ReadRoot(output, sheet.EntryPath, Ns + "worksheet");
                ValidateWorksheetStructure(sheet.Name, outputSheet);
                if (!ReadMergeReferences(sourceSheet).SequenceEqual(ReadMergeReferences(outputSheet), StringComparer.Ordinal))
                {
                    throw new InvalidOperationException($"工作表“{sheet.Name}”的合并单元格与源工作簿不一致。");
                }

                CompareCells(sheet.Name, ReadCells(sourceSheet, sourceStrings, null, cancellationToken),
                    ReadCells(outputSheet, outputStrings, styleCount, cancellationToken));
            }
        }
        catch (Exception exception) when (exception is XmlException or InvalidDataException or FormatException or OverflowException)
        {
            throw new InvalidOperationException($"工作簿 XML 或压缩包校验失败：{exception.Message}", exception);
        }
    }

    private static IEnumerable<string?> ReadMergeReferences(XElement sheet) =>
        sheet.Elements(Ns + "mergeCells").Elements(Ns + "mergeCell")
            .Select(merge => (string?)merge.Attribute("ref")).Order(StringComparer.Ordinal);

    private static (XElement Workbook, XElement? Styles, IReadOnlyList<string> Strings) ReadWorkbook(
        ZipArchive archive, bool requireStyles, CancellationToken cancellationToken)
    {
        ReadRoot(archive, "[Content_Types].xml", XName.Get("Types", "http://schemas.openxmlformats.org/package/2006/content-types"));
        ReadRoot(archive, "_rels/.rels", OpenXmlPackageHelper.PackageRelNs + "Relationships");
        ReadRoot(archive, "xl/_rels/workbook.xml.rels", OpenXmlPackageHelper.PackageRelNs + "Relationships");
        cancellationToken.ThrowIfCancellationRequested();

        var stylesPath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/styles")
            ?? (archive.GetEntry("xl/styles.xml") is not null ? "xl/styles.xml" : null);
        var styles = stylesPath is not null
            ? ReadRoot(archive, stylesPath, Ns + "styleSheet")
            : requireStyles
                ? throw new InvalidDataException("工作簿缺少样式部件。")
                : null;

        var sharedStringsPath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/sharedStrings")
            ?? (archive.GetEntry("xl/sharedStrings.xml") is not null ? "xl/sharedStrings.xml" : null);
        var strings = sharedStringsPath is null ? null : ReadRoot(archive, sharedStringsPath, Ns + "sst");

        var themePath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/theme")
            ?? (archive.GetEntry("xl/theme/theme1.xml") is not null ? "xl/theme/theme1.xml" : null);
        if (themePath is not null)
        {
            ReadRoot(archive, themePath, OpenXmlPackageHelper.DrawingNs + "theme");
        }

        return (ReadRoot(archive, "xl/workbook.xml", Ns + "workbook"), styles,
            StylesheetRewriter.ReadSharedStringValues(strings, cancellationToken));
    }

    private static void ValidateWorksheetStructure(string sheetName, XElement sheet)
    {
        var seenSingletons = new HashSet<XName>();
        var lastOrderIndex = -1;
        foreach (var child in sheet.Elements())
        {
            if (child.Name == McNs + "AlternateContent")
            {
                var branchSingletons = new HashSet<XName>();
                foreach (var branch in child.Elements())
                {
                    if (branch.Name != McNs + "Choice" && branch.Name != McNs + "Fallback")
                    {
                        continue;
                    }

                    foreach (var inner in branch.Elements())
                    {
                        if (SingletonWorksheetElements.Contains(inner.Name))
                        {
                            branchSingletons.Add(inner.Name);
                        }
                    }
                }

                foreach (var singleton in branchSingletons)
                {
                    if (!seenSingletons.Add(singleton))
                    {
                        throw new InvalidOperationException($"工作表“{sheetName}”存在重复的结构节点：{singleton.LocalName}。");
                    }
                }

                var (altMin, altMax) = OpenXmlPackageHelper.GetWorksheetElementOrderSpan(child);
                if (altMax >= 0)
                {
                    if (altMin < lastOrderIndex)
                    {
                        throw new InvalidOperationException($"工作表“{sheetName}”兼容分支节点顺序不符合 OpenXML 规范。");
                    }

                    lastOrderIndex = Math.Max(lastOrderIndex, altMax);
                }

                continue;
            }

            if (SingletonWorksheetElements.Contains(child.Name) && !seenSingletons.Add(child.Name))
            {
                throw new InvalidOperationException($"工作表“{sheetName}”存在重复的结构节点：{child.Name.LocalName}。");
            }

            var orderIndex = OpenXmlPackageHelper.GetWorksheetElementOrderIndex(child.Name);
            if (orderIndex >= 0)
            {
                if (orderIndex < lastOrderIndex)
                {
                    throw new InvalidOperationException($"工作表“{sheetName}”节点顺序不符合 OpenXML 规范：{child.Name.LocalName}。");
                }

                lastOrderIndex = orderIndex;
            }
        }
    }

    private static XElement ReadRoot(ZipArchive archive, string path, XName expectedName)
    {
        var root = OpenXmlPackageHelper.LoadXmlEntry(archive, path).Root!;
        if (root.Name != expectedName)
        {
            throw new InvalidDataException($"工作簿部件 {path} 的 XML 根节点无效。");
        }

        return root;
    }

    private static IEnumerable<(string? Name, string? Id, string State)> ReadSheetIdentities(
        XElement workbook, CancellationToken cancellationToken)
    {
        foreach (var sheet in workbook.Elements(Ns + "sheets").Elements(Ns + "sheet"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            yield return ((string?)sheet.Attribute("name"), (string?)sheet.Attribute("sheetId"),
                (string?)sheet.Attribute("state") ?? "visible");
        }
    }

    private static int ValidateStyles(XElement styles, CancellationToken cancellationToken)
    {
        var fontCount = styles.Elements(Ns + "fonts").Elements(Ns + "font").Count();
        var fillCount = styles.Elements(Ns + "fills").Elements(Ns + "fill").Count();
        var borderCount = styles.Elements(Ns + "borders").Elements(Ns + "border").Count();
        if (fillCount < 2)
        {
            throw new InvalidOperationException("成品样式表缺少两项基础填充。");
        }

        var cellStyleCount = 0;
        foreach (var table in styles.Elements().Where(node => node.Name == Ns + "cellXfs" || node.Name == Ns + "cellStyleXfs"))
        {
            foreach (var xf in table.Elements(Ns + "xf"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                CheckIndex(xf, "fontId", fontCount, "字体索引");
                CheckIndex(xf, "fillId", fillCount, "填充索引");
                CheckIndex(xf, "borderId", borderCount, "边框索引");
                if (table.Name == Ns + "cellXfs")
                {
                    cellStyleCount++;
                }
            }
        }

        if (cellStyleCount > MaxExcelCellFormats)
        {
            throw new InvalidOperationException($"成品单元格样式数量（{cellStyleCount}）超过 Excel 上限（{MaxExcelCellFormats}）。");
        }

        return cellStyleCount;
    }

    private static IEnumerable<CellSignature> ReadCells(XElement sheet, IReadOnlyList<string> sharedStrings,
        int? styleCount, CancellationToken cancellationToken)
    {
        var rowIndex = 0;
        foreach (var row in sheet.Elements(Ns + "sheetData").Elements(Ns + "row"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var firstAddress = (string?)row.Element(Ns + "c")?.Attribute("r");
            rowIndex = (int?)row.Attribute("r") ?? (firstAddress is null
                ? rowIndex + 1 : OpenXmlPackageHelper.ParseCellReference(firstAddress).Row);
            var column = 0;
            foreach (var cell in row.Elements(Ns + "c"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if ((string?)cell.Attribute("r") is { } address)
                {
                    (rowIndex, column) = OpenXmlPackageHelper.ParseCellReference(address);
                }
                else
                {
                    column++;
                }

                if (styleCount is { } count && (int?)cell.Attribute("s") is { } index && (index < 0 || index >= count))
                {
                    throw new InvalidOperationException(
                        $"成品单元格 {OpenXmlPackageHelper.IndexToColumnName(column)}{rowIndex} 样式索引 s={index} 超出表中 {count} 项的范围。");
                }

                var type = (string?)cell.Attribute("t") ?? "n";
                var value = (string?)cell.Element(Ns + "v");
                if (type == "inlineStr")
                {
                    value = OpenXmlPackageHelper.ReadRichText(cell.Element(Ns + "is"));
                }
                else if (type == "s" && !string.IsNullOrEmpty(value))
                {
                    if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var stringIndex)
                        || stringIndex >= sharedStrings.Count)
                    {
                        throw new InvalidOperationException($"工作表单元格引用了无效的共享字符串索引 {value}。");
                    }

                    value = sharedStrings[stringIndex];
                }

                var formula = cell.Element(Ns + "f") is { } f
                    ? new FormulaSignature(f.Value, (string?)f.Attribute("t"), (string?)f.Attribute("si"), (string?)f.Attribute("ref"))
                    : (FormulaSignature?)null;
                if (formula is not null || !string.IsNullOrEmpty(value))
                {
                    yield return string.IsNullOrEmpty(value)
                        ? new CellSignature(rowIndex, column, null, null, formula)
                        : new CellSignature(rowIndex, column, type, value, formula);
                }
            }
        }
    }

    private static void CheckIndex(XElement element, string attribute, int count, string description)
    {
        if ((int?)element.Attribute(attribute) is { } index && (index < 0 || index >= count))
        {
            throw new InvalidOperationException($"成品{description} {attribute}={index} 超出表中 {count} 项的范围。");
        }
    }

    private static void CompareCells(string sheetName, IEnumerable<CellSignature> sourceCells, IEnumerable<CellSignature> outputCells)
    {
        using var left = sourceCells.GetEnumerator();
        using var right = outputCells.GetEnumerator();
        while (true)
        {
            var hasLeft = left.MoveNext();
            var hasRight = right.MoveNext();
            if (!hasLeft && !hasRight)
            {
                return;
            }

            if (hasLeft && hasRight && left.Current == right.Current)
            {
                continue;
            }

            var cell = hasLeft ? left.Current : right.Current;
            var formulaChanged = hasLeft != hasRight
                ? cell.Formula is not null : left.Current.Formula != right.Current.Formula;
            var subject = formulaChanged ? "公式" : "单元格值";
            throw new InvalidOperationException(
                $"工作表“{sheetName}”的 {OpenXmlPackageHelper.IndexToColumnName(cell.Column)}{cell.Row} {subject}与源工作簿不一致。");
        }
    }

    private readonly record struct FormulaSignature(string Text, string? Type, string? SharedIndex, string? Reference);
    private readonly record struct CellSignature(int Row, int Column, string? Type, string? Value, FormulaSignature? Formula);
}
