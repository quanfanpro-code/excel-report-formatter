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
            var (sourceBook, sourceStyles, sourceStrings) = ReadWorkbook(source, requireStyles: false, cancellationToken);
            var (outputBook, outputStyles, outputStrings) = ReadWorkbook(output, requireStyles: true, cancellationToken);
            var sourceSheets = OpenXmlPackageHelper.ReadWorksheetParts(source);
            var outputSheets = OpenXmlPackageHelper.ReadWorksheetParts(output);
            if (!ReadSheetIdentities(sourceBook, cancellationToken).SequenceEqual(ReadSheetIdentities(outputBook, cancellationToken))
                || !sourceSheets.SequenceEqual(outputSheets))
            {
                throw new InvalidOperationException("工作表清单、顺序、标识或状态与源工作簿不一致。");
            }

            ValidateWorkbookStructure(outputBook);
            var (styleCount, dxfCount) = ValidateStyles(outputStyles!, cancellationToken);
            ValidateTableParts(output, dxfCount);
            var precisionAsDisplayed = OpenXmlPackageHelper.IsPrecisionAsDisplayed(outputBook)
                || OpenXmlPackageHelper.IsPrecisionAsDisplayed(sourceBook);
            var containsFormatDependentFormula = OpenXmlPackageHelper.ContainsFormatDependentDefinedName(sourceBook)
                || sourceSheets.Any(sheet =>
                    OpenXmlPackageHelper.ContainsFormatDependentFormula(ReadRoot(source, sheet.EntryPath, Ns + "worksheet")));
            if (containsFormatDependentFormula
                && !ReadDifferentialNumberFormats(sourceStyles).SequenceEqual(ReadDifferentialNumberFormats(outputStyles)))
            {
                throw new InvalidOperationException("工作簿包含依赖显示格式的公式，成品更改了差异样式的数字格式。");
            }

            var preserveNumberFormats = precisionAsDisplayed || containsFormatDependentFormula;
            var preserveReason = precisionAsDisplayed && containsFormatDependentFormula
                ? "以显示精度为准或依赖显示格式的公式"
                : containsFormatDependentFormula ? "依赖显示格式的公式" : "以显示精度为准";
            foreach (var sheet in sourceSheets)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var sourceSheet = ReadRoot(source, sheet.EntryPath, Ns + "worksheet");
                var outputSheet = ReadRoot(output, sheet.EntryPath, Ns + "worksheet");
                ValidateWorksheetStructure(sheet.Name, outputSheet);
                ValidateStyleReferences(sheet.Name, outputSheet, styleCount, dxfCount);
                if (!ReadMergeReferences(sourceSheet).SequenceEqual(ReadMergeReferences(outputSheet), StringComparer.Ordinal))
                {
                    throw new InvalidOperationException($"工作表“{sheet.Name}”的合并单元格与源工作簿不一致。");
                }

                CompareCells(sheet.Name, ReadCells(sourceSheet, sourceStrings, null, cancellationToken),
                    ReadCells(outputSheet, outputStrings, styleCount, cancellationToken));
                if (preserveNumberFormats)
                {
                    ValidateNumberFormatsPreserved(sheet.Name, sourceSheet, sourceStyles, outputSheet, outputStyles!,
                        preserveReason, containsFormatDependentFormula);
                }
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
        var workbookPath = OpenXmlPackageHelper.ResolveWorkbookPartPath(archive);
        var workbookRelsPath = OpenXmlPackageHelper.GetPartRelsPath(workbookPath);
        if (archive.GetEntry(workbookRelsPath) is not null)
        {
            ReadRoot(archive, workbookRelsPath, OpenXmlPackageHelper.PackageRelNs + "Relationships");
        }

        cancellationToken.ThrowIfCancellationRequested();

        var stylesPath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/styles")
            ?? (archive.GetEntry(OpenXmlPackageHelper.CombinePartPath(workbookPath, "styles.xml")) is not null
                ? OpenXmlPackageHelper.CombinePartPath(workbookPath, "styles.xml") : null);
        var styles = stylesPath is not null
            ? ReadRoot(archive, stylesPath, Ns + "styleSheet")
            : requireStyles
                ? throw new InvalidDataException("工作簿缺少样式部件。")
                : null;

        var sharedStringsPath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/sharedStrings")
            ?? (archive.GetEntry(OpenXmlPackageHelper.CombinePartPath(workbookPath, "sharedStrings.xml")) is not null
                ? OpenXmlPackageHelper.CombinePartPath(workbookPath, "sharedStrings.xml") : null);
        var strings = sharedStringsPath is null ? null : ReadRoot(archive, sharedStringsPath, Ns + "sst");

        var themePath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/theme")
            ?? (archive.GetEntry(OpenXmlPackageHelper.CombinePartPath(workbookPath, "theme/theme1.xml")) is not null
                ? OpenXmlPackageHelper.CombinePartPath(workbookPath, "theme/theme1.xml") : null);
        if (themePath is not null)
        {
            ReadRoot(archive, themePath, OpenXmlPackageHelper.DrawingNs + "theme");
        }

        return (ReadRoot(archive, workbookPath, Ns + "workbook"), styles,
            StylesheetRewriter.ReadSharedStringValues(strings, cancellationToken));
    }

    private static void ValidateWorkbookStructure(XElement workbook)
    {
        var seenSingletons = new HashSet<XName>();
        var lastOrderIndex = -1;
        var hasDirectDefinedNames = false;
        var alternateDefinedNames = 0;
        foreach (var child in workbook.Elements())
        {
            if (child.Name == McNs + "AlternateContent")
            {
                var containsDefinedNames = false;
                foreach (var branch in child.Elements())
                {
                    if (branch.Name != McNs + "Choice" && branch.Name != McNs + "Fallback")
                    {
                        continue;
                    }

                    var branchSingletons = new HashSet<XName>();
                    var branchOrderIndex = -1;
                    foreach (var inner in branch.Elements())
                    {
                        var innerOrderIndex = OpenXmlPackageHelper.GetWorkbookElementOrderIndex(inner.Name);
                        if (innerOrderIndex >= 0)
                        {
                            if (innerOrderIndex < branchOrderIndex)
                            {
                                throw new InvalidOperationException(
                                    $"工作簿兼容分支节点顺序不符合 OpenXML 规范：{inner.Name.LocalName}。");
                            }

                            branchOrderIndex = innerOrderIndex;
                            if (!branchSingletons.Add(inner.Name))
                            {
                                throw new InvalidOperationException($"工作簿兼容分支内存在重复的结构节点：{inner.Name.LocalName}。");
                            }
                        }

                        if (inner.Name == Ns + "definedNames")
                        {
                            containsDefinedNames = true;
                        }
                    }
                }

                if (containsDefinedNames)
                {
                    alternateDefinedNames++;
                }

                var (altMin, altMax) = OpenXmlPackageHelper.GetWorkbookElementOrderSpan(child);
                if (altMax >= 0)
                {
                    if (altMin < lastOrderIndex)
                    {
                        throw new InvalidOperationException("工作簿兼容分支节点顺序不符合 OpenXML 规范。");
                    }

                    lastOrderIndex = Math.Max(lastOrderIndex, altMax);
                }

                continue;
            }

            if (OpenXmlPackageHelper.GetWorkbookElementOrderIndex(child.Name) >= 0 && !seenSingletons.Add(child.Name))
            {
                throw new InvalidOperationException($"工作簿存在重复的结构节点：{child.Name.LocalName}。");
            }

            if (child.Name == Ns + "definedNames")
            {
                hasDirectDefinedNames = true;
            }

            var orderIndex = OpenXmlPackageHelper.GetWorkbookElementOrderIndex(child.Name);
            if (orderIndex >= 0)
            {
                if (orderIndex < lastOrderIndex)
                {
                    throw new InvalidOperationException($"工作簿节点顺序不符合 OpenXML 规范：{child.Name.LocalName}。");
                }

                lastOrderIndex = orderIndex;
            }
        }

        if (hasDirectDefinedNames && alternateDefinedNames > 0)
        {
            throw new InvalidOperationException("工作簿根节点与兼容分支同时存在定义名容器，展开后会出现重复的 definedNames。");
        }

        if (alternateDefinedNames > 1)
        {
            throw new InvalidOperationException("工作簿多个兼容分支同时定义了定义名容器，展开后会出现重复的 definedNames。");
        }
    }

    private static void ValidateWorksheetStructure(string sheetName, XElement sheet)
    {
        foreach (var cols in sheet.Elements(Ns + "cols"))
        {
            if (!cols.Elements(Ns + "col").Any())
            {
                throw new InvalidOperationException(
                    $"工作表“{sheetName}”的列宽容器不含任何列定义，不符合 OpenXML 规范。");
            }
        }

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

    private static (int CellStyles, int Dxfs) ValidateStyles(XElement styles, CancellationToken cancellationToken)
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

        return (cellStyleCount, styles.Elements(Ns + "dxfs").Elements(Ns + "dxf").Count());
    }

    private static void ValidateStyleReferences(string sheetName, XElement sheet, int cellStyleCount, int dxfCount)
    {
        var rowIndex = 0;
        foreach (var row in OpenXmlPackageHelper.EnumerateAllRows(sheet))
        {
            rowIndex = OpenXmlPackageHelper.ResolveRowIndex(row, rowIndex);
            CheckIndex(row, "s", cellStyleCount, $"工作表“{sheetName}”的行样式索引");
            var column = 0;
            foreach (var cell in OpenXmlPackageHelper.EnumerateAllCells(row))
            {
                column = OpenXmlPackageHelper.ResolveColumnIndex(cell, column);
                CheckIndex(cell, "s", cellStyleCount,
                    $"工作表“{sheetName}”的单元格 {OpenXmlPackageHelper.IndexToColumnName(column)}{rowIndex} 样式索引");
            }
        }

        foreach (var col in sheet.Descendants(Ns + "col"))
        {
            CheckIndex(col, "style", cellStyleCount, $"工作表“{sheetName}”的列样式索引");
        }

        foreach (var rule in sheet.Descendants(Ns + "cfRule"))
        {
            if ((int?)rule.Attribute("dxfId") is { } dxfId && (dxfId < 0 || dxfId >= dxfCount))
            {
                throw new InvalidOperationException(
                    $"工作表“{sheetName}”的条件格式 dxfId={dxfId} 超出成品 {dxfCount} 项差异样式的范围。");
            }
        }
    }

    private static void ValidateTableParts(ZipArchive archive, int dxfCount)
    {
        foreach (var entryPath in CollectTableEntryPaths(archive))
        {
            var doc = OpenXmlPackageHelper.LoadXmlEntry(archive, entryPath);
            foreach (var element in doc.Descendants().Where(node => node.Attribute("dxfId") is not null))
            {
                var dxfId = (int)element.Attribute("dxfId")!;
                if (dxfId < 0 || dxfId >= dxfCount)
                {
                    throw new InvalidOperationException(
                        $"表格部件 {entryPath} 的差异样式 dxfId={dxfId} 超出成品 {dxfCount} 项范围。");
                }
            }

            foreach (var tableStyle in doc.Descendants(Ns + "tableStyleInfo"))
            {
                var name = (string?)tableStyle.Attribute("name");
                if (name is not null && (string.IsNullOrWhiteSpace(name) || name.Length > 255))
                {
                    throw new InvalidOperationException(
                        $"表格部件 {entryPath} 的 tableStyleInfo 名称不能为空白且长度不能超过 255。");
                }

                foreach (var attributeName in new[]
                         {
                             "showFirstColumn", "showLastColumn", "showRowStripes", "showColumnStripes"
                         })
                {
                    if (tableStyle.Attribute(attributeName) is { } value
                        && value.Value is not ("0" or "1" or "true" or "false"))
                    {
                        throw new InvalidOperationException(
                            $"表格部件 {entryPath} 的 tableStyleInfo {attributeName} 属性值“{value.Value}”不是合法的 OOXML 布尔值。");
                    }
                }
            }
        }
    }

    private static IEnumerable<string> CollectTableEntryPaths(ZipArchive archive)
    {
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in OpenXmlPackageHelper.ReadWorksheetParts(archive))
        {
            var relsPath = OpenXmlPackageHelper.GetPartRelsPath(sheet.EntryPath);
            if (archive.GetEntry(relsPath) is null)
            {
                continue;
            }

            var relationships = OpenXmlPackageHelper.LoadXmlEntry(archive, relsPath).Root
                ?.Elements(OpenXmlPackageHelper.PackageRelNs + "Relationship") ?? [];
            foreach (var relationship in relationships)
            {
                var type = (string?)relationship.Attribute("Type");
                if (type is null || !type.EndsWith("/table", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                try
                {
                    var target = OpenXmlPackageHelper.ResolvePartPath(sheet.EntryPath,
                        (string?)relationship.Attribute("Target") ?? "", (string?)relationship.Attribute("TargetMode"));
                    if (archive.GetEntry(target) is not null)
                    {
                        paths.Add(target);
                    }
                }
                catch (InvalidDataException)
                {
                    // 无效的外部或越界表格关系不参与校验，避免误读包外资源。
                }
            }
        }

        foreach (var entry in archive.Entries.Where(e =>
                     e.FullName.StartsWith("xl/tables/", StringComparison.OrdinalIgnoreCase)
                     && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
        {
            paths.Add(entry.FullName);
        }

        return paths;
    }

    private static IEnumerable<(int StyleIndex, string? FormatId, string? Code)> ReadDifferentialNumberFormats(XElement? styles) =>
        (styles?.Elements(Ns + "dxfs").Elements(Ns + "dxf") ?? []).SelectMany((style, index) =>
            style.Elements(Ns + "numFmt").Select(format =>
                (index, (string?)format.Attribute("numFmtId"), (string?)format.Attribute("formatCode"))));

    private static void ValidateNumberFormatsPreserved(string sheetName, XElement sourceSheet, XElement? sourceStyles,
        XElement outputSheet, XElement outputStyles, string reason, bool preserveFormatColors)
    {
        var sourceFormats = ReadNumericNumberFormats(sourceSheet, sourceStyles, preserveFormatColors);
        var outputFormats = ReadNumericNumberFormats(outputSheet, outputStyles, preserveFormatColors);
        foreach (var (cell, sourceFormat) in sourceFormats)
        {
            if (outputFormats.TryGetValue(cell, out var outputFormat) && !string.Equals(sourceFormat, outputFormat, StringComparison.Ordinal))
            {
                throw new InvalidOperationException(
                    $"工作簿{reason}，在工作表“{sheetName}”的 "
                    + $"{OpenXmlPackageHelper.IndexToColumnName(cell.Column)}{cell.Row} 改变了数字格式，可能影响公式重算结果。");
            }
        }
    }

    private static Dictionary<(int Row, int Column), string> ReadNumericNumberFormats(
        XElement sheet, XElement? styles, bool preserveFormatColors)
    {
        var cellStyles = styles?.Element(Ns + "cellXfs")?.Elements(Ns + "xf").ToArray() ?? [];
        var parents = styles?.Element(Ns + "cellStyleXfs")?.Elements(Ns + "xf").ToArray() ?? [];
        var customFormats = new Dictionary<int, string>();
        foreach (var format in styles?.Elements(Ns + "numFmts").Elements(Ns + "numFmt") ?? [])
        {
            if ((int?)format.Attribute("numFmtId") is { } id && (string?)format.Attribute("formatCode") is { } code)
            {
                customFormats[id] = "code:" + (preserveFormatColors ? code : ExcelFormattingRules.NumberFormatColorToken.Replace(code, ""));
            }
        }

        var formats = new Dictionary<(int Row, int Column), string>();
        var rowIndex = 0;
        foreach (var row in OpenXmlPackageHelper.EnumerateAllRows(sheet))
        {
            rowIndex = OpenXmlPackageHelper.ResolveRowIndex(row, rowIndex);
            var column = 0;
            foreach (var cell in OpenXmlPackageHelper.EnumerateAllCells(row))
            {
                column = OpenXmlPackageHelper.ResolveColumnIndex(cell, column);
                if (!IsNumeric(cell) && !(preserveFormatColors && cell.Element(Ns + "f") is not null))
                {
                    continue;
                }

                var styleIndex = (int?)cell.Attribute("s") ?? 0;
                if (cellStyles.Length > 0 && (styleIndex < 0 || styleIndex >= cellStyles.Length))
                {
                    formats[(rowIndex, column)] = "#invalid";
                    continue;
                }

                var id = cellStyles.Length > 0 ? NumberFormatRewriter.GetEffectiveNumberFormat(cellStyles[styleIndex], parents) : 0;
                formats[(rowIndex, column)] = customFormats.TryGetValue(id, out var code)
                    ? code : "#" + id.ToString(CultureInfo.InvariantCulture);
            }
        }

        return formats;
    }

    private static bool IsNumeric(XElement cell) =>
        (string?)cell.Attribute("t") is null or "n"
        && (cell.Element(Ns + "f") is not null
            || (double.TryParse((string?)cell.Element(Ns + "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
                && double.IsFinite(value)));

    private static IEnumerable<CellSignature> ReadCells(XElement sheet, IReadOnlyList<string> sharedStrings,
        int? styleCount, CancellationToken cancellationToken)
    {
        var rowIndex = 0;
        foreach (var row in OpenXmlPackageHelper.EnumerateAllRows(sheet))
        {
            cancellationToken.ThrowIfCancellationRequested();
            rowIndex = OpenXmlPackageHelper.ResolveRowIndex(row, rowIndex);
            var column = 0;
            foreach (var cell in OpenXmlPackageHelper.EnumerateAllCells(row))
            {
                cancellationToken.ThrowIfCancellationRequested();
                column = OpenXmlPackageHelper.ResolveColumnIndex(cell, column);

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
