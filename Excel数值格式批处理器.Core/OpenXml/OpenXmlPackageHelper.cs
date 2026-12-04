using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed record WorksheetPartInfo(int LocalSheetIndex, string SheetId, string Name, string State, string EntryPath);

/// <summary>工作簿使用了当前无法安全改写的非标准底层结构。</summary>
public sealed class UnsupportedWorkbookStructureException(string message) : Exception(message);

public static class OpenXmlPackageHelper
{
    public static readonly XNamespace SpreadsheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    public static readonly XNamespace StrictSpreadsheetNs = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    public static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    public static readonly XNamespace DrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace MarkupCompatibilityNs = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public static readonly XNamespace ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";

    private const string DefaultWorkbookPath = "xl/workbook.xml";
    private const string DefaultSharedStringsPath = "xl/sharedStrings.xml";
    private const string DefaultThemePath = "xl/theme/theme1.xml";
    private const int MaxColumn = 16_384;
    private const int MaxRow = 1_048_576;

    public const string UnsupportedCoreAlternateContentMessage =
        "检测到工作簿核心结构位于特殊兼容分支，为避免损坏文件已自动跳过；建议在 Excel 中另存为标准工作簿后再处理";

    private static readonly Regex CellFunctionCall = new(
        @"\bCELL\s*\(", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly Uri PackageUri = new("https://package.invalid/");

    private static readonly XName[] WorksheetOrder = SpreadsheetOrder(
        "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges " +
        "scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting " +
        "dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties " +
        "cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects " +
        "controls webPublishItems tableParts extLst");

    private static readonly XName[] WorkbookOrder =
    [
        ..SpreadsheetOrder("fileVersion fileSharing workbookPr"),
        XName.Get("absPath", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"),
        ..SpreadsheetOrder("workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr " +
            "oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr webPublishObjects extLst")
    ];

    private static readonly XName[] FontOrder =
        SpreadsheetOrder("b i strike condense extend outline shadow u vertAlign sz color name family charset scheme");

    public static bool IsOle2EncryptedOrLegacyFile(string filePath)
    {
        using var stream = File.OpenRead(filePath);
        return HasOle2Header(stream);
    }

    public static void EnsureValidXlsxFile(string filePath)
    {
        if (!File.Exists(filePath))
        {
            throw new FileNotFoundException("找不到工作簿。", filePath);
        }

        if (!Path.GetExtension(filePath).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidDataException("仅支持 .xlsx 工作簿。");
        }

        if (Path.GetFileName(filePath).StartsWith("~$", StringComparison.Ordinal))
        {
            throw new InvalidDataException("不能处理 Excel 临时锁定文件。");
        }

        using var stream = File.OpenRead(filePath);
        if (HasOle2Header(stream))
        {
            throw new InvalidDataException("文件已加密或为旧版 Excel 格式，请另存为未加密的 .xlsx 工作簿。");
        }

        stream.Position = 0;
        bool hasWorkbook;
        bool isStrictOpenXml = false;
        try
        {
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
            var workbookPath = ResolveWorkbookPartPath(archive);
            hasWorkbook = archive.GetEntry(workbookPath) is not null;
            if (hasWorkbook)
            {
                var doc = LoadXmlEntry(archive, workbookPath);
                isStrictOpenXml = doc.Root?.Name.Namespace == StrictSpreadsheetNs;
                if (!isStrictOpenXml)
                {
                    if (ContainsCoreStructureInAlternateContent(doc.Root!))
                    {
                        throw new UnsupportedWorkbookStructureException(UnsupportedCoreAlternateContentMessage);
                    }

                    if (archive.GetEntry(GetPartRelsPath(workbookPath)) is not null)
                    {
                        foreach (var part in ReadWorksheetParts(archive))
                        {
                            if (ContainsCoreStructureInAlternateContent(LoadXmlEntry(archive, part.EntryPath).Root!))
                            {
                                throw new UnsupportedWorkbookStructureException(UnsupportedCoreAlternateContentMessage);
                            }
                        }
                    }
                }
            }
        }
        catch (InvalidDataException exception)
        {
            throw new InvalidDataException("文件不是有效的 .xlsx 压缩包。", exception);
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException("工作簿内部 XML 结构已损坏。", exception);
        }

        if (!hasWorkbook)
        {
            throw new InvalidDataException("文件缺少工作簿部件，不是有效的 .xlsx 文件。");
        }

        if (isStrictOpenXml)
        {
            throw new InvalidDataException("暂不支持 Strict Open XML（严格开放格式）工作簿，请在 Excel 中另存为常规 .xlsx 工作簿后再处理。");
        }
    }

    /// <summary>沿包级 officeDocument 关系定位真实工作簿主部件，缺失时回退标准路径。</summary>
    public static string ResolveWorkbookPartPath(ZipArchive archive)
    {
        if (archive.GetEntry("_rels/.rels") is not null)
        {
            var rels = LoadXmlEntry(archive, "_rels/.rels").Root;
            foreach (var relationship in rels?.Elements(PackageRelNs + "Relationship") ?? [])
            {
                var type = (string?)relationship.Attribute("Type");
                if (type is null || !type.EndsWith("/officeDocument", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var target = RequiredAttribute(relationship, "Target");
                var entryPath = ResolvePartPath(string.Empty, target, (string?)relationship.Attribute("TargetMode"));
                if (archive.GetEntry(entryPath) is not null)
                {
                    return entryPath;
                }
            }
        }

        return DefaultWorkbookPath;
    }

    internal static string? FindWorkbookRelationshipTarget(ZipArchive archive, string relationshipTypeSuffix)
    {
        var workbookPath = ResolveWorkbookPartPath(archive);
        var relsPath = GetPartRelsPath(workbookPath);
        if (archive.GetEntry(relsPath) is null)
        {
            return null;
        }

        var rels = LoadXmlEntry(archive, relsPath).Root;
        foreach (var relationship in rels?.Elements(PackageRelNs + "Relationship") ?? [])
        {
            var type = (string?)relationship.Attribute("Type");
            if (type is not null && type.EndsWith(relationshipTypeSuffix, StringComparison.OrdinalIgnoreCase))
            {
                var target = RequiredAttribute(relationship, "Target");
                var entryPath = ResolvePartPath(workbookPath, target, (string?)relationship.Attribute("TargetMode"));
                if (archive.GetEntry(entryPath) is not null)
                {
                    return entryPath;
                }
            }
        }

        return null;
    }

    internal static string EnsureStylesPart(ZipArchive archive)
    {
        var existing = FindWorkbookRelationshipTarget(archive, "/styles");
        if (existing is not null)
        {
            return existing;
        }

        var workbookPath = ResolveWorkbookPartPath(archive);
        var stylesPath = CombinePartPath(workbookPath, "styles.xml");
        if (archive.GetEntry(stylesPath) is not null)
        {
            return stylesPath;
        }

        var stylesDoc = new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XElement(SpreadsheetNs + "styleSheet",
                new XElement(SpreadsheetNs + "fonts", new XAttribute("count", 1),
                    new XElement(SpreadsheetNs + "font",
                        new XElement(SpreadsheetNs + "sz", new XAttribute("val", 11)),
                        new XElement(SpreadsheetNs + "color", new XAttribute("rgb", ExcelFormattingRules.GetPureBlackHex())),
                        new XElement(SpreadsheetNs + "name", new XAttribute("val", ExcelFormattingRules.GetTargetWesternFontName())))),
                new XElement(SpreadsheetNs + "fills", new XAttribute("count", 2),
                    new XElement(SpreadsheetNs + "fill", new XElement(SpreadsheetNs + "patternFill", new XAttribute("patternType", "none"))),
                    new XElement(SpreadsheetNs + "fill", new XElement(SpreadsheetNs + "patternFill", new XAttribute("patternType", "gray125")))),
                new XElement(SpreadsheetNs + "borders", new XAttribute("count", 1),
                    new XElement(SpreadsheetNs + "border",
                        new XElement(SpreadsheetNs + "left"),
                        new XElement(SpreadsheetNs + "right"),
                        new XElement(SpreadsheetNs + "top"),
                        new XElement(SpreadsheetNs + "bottom"),
                        new XElement(SpreadsheetNs + "diagonal"))),
                new XElement(SpreadsheetNs + "cellStyleXfs", new XAttribute("count", 1),
                    new XElement(SpreadsheetNs + "xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0))),
                new XElement(SpreadsheetNs + "cellXfs", new XAttribute("count", 1),
                    new XElement(SpreadsheetNs + "xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("xfId", 0)))));
        SaveXmlEntry(archive, stylesPath, stylesDoc);

        var relsPath = GetPartRelsPath(workbookPath);
        if (archive.GetEntry(relsPath) is not null)
        {
            var relsDoc = LoadXmlEntry(archive, relsPath);
            var relsRoot = relsDoc.Root!;
            var usedIds = relsRoot.Elements(PackageRelNs + "Relationship")
                .Select(r => (string?)r.Attribute("Id"))
                .Where(id => id is not null)
                .ToHashSet(StringComparer.Ordinal);
            var idNum = 1;
            while (usedIds.Contains($"rId{idNum}"))
            {
                idNum++;
            }

            var target = Path.GetFileName(stylesPath);
            relsRoot.Add(new XElement(PackageRelNs + "Relationship",
                new XAttribute("Id", $"rId{idNum}"),
                new XAttribute("Type", RelNs.NamespaceName + "/styles"),
                new XAttribute("Target", target)));
            SaveXmlEntry(archive, relsPath, relsDoc);
        }

        if (archive.GetEntry("[Content_Types].xml") is not null)
        {
            var ctDoc = LoadXmlEntry(archive, "[Content_Types].xml");
            var ctRoot = ctDoc.Root!;
            var partName = "/" + stylesPath;
            var hasOverride = ctRoot.Elements(ContentTypesNs + "Override")
                .Any(o => string.Equals((string?)o.Attribute("PartName"), partName, StringComparison.OrdinalIgnoreCase));
            if (!hasOverride)
            {
                ctRoot.Add(new XElement(ContentTypesNs + "Override",
                    new XAttribute("PartName", partName),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml")));
                SaveXmlEntry(archive, "[Content_Types].xml", ctDoc);
            }
        }

        return stylesPath;
    }

    /// <summary>把相对目标解析为包内部件路径；targetMode 为 External 时拒绝。</summary>
    internal static string ResolvePartPath(string basePartPath, string target, string? targetMode)
    {
        // 仅用 URI 解析包内相对路径，不访问外部地址。
        if (targetMode == "External" || target.StartsWith("//", StringComparison.Ordinal)
            || target.Contains(':') || target.Contains('\\')
            || !Uri.TryCreate(PackageUri, basePartPath, out var baseUri)
            || !Uri.TryCreate(baseUri, target, out var uri)
            || uri.Query.Length > 0 || uri.Fragment.Length > 0)
        {
            throw new InvalidDataException($"部件路径无效：{target}");
        }

        return uri.AbsolutePath.TrimStart('/');
    }

    internal static string GetPartRelsPath(string partPath)
    {
        var separator = partPath.LastIndexOf('/');
        var directory = separator >= 0 ? partPath[..separator] : string.Empty;
        var fileName = separator >= 0 ? partPath[(separator + 1)..] : partPath;
        return (directory.Length == 0 ? string.Empty : directory + "/") + "_rels/" + fileName + ".rels";
    }

    internal static string CombinePartPath(string basePartPath, string relativePath)
    {
        var separator = basePartPath.LastIndexOf('/');
        var directory = separator >= 0 ? basePartPath[..separator] : string.Empty;
        if (relativePath.StartsWith('/'))
        {
            return relativePath.TrimStart('/');
        }

        return directory.Length == 0 ? relativePath : directory + "/" + relativePath;
    }

    /// <summary>仅当 calcPr/@fullPrecision 显式为 0 或 false 时才算启用“以显示精度为准”。</summary>
    public static bool IsPrecisionAsDisplayed(XElement workbookRoot)
    {
        var value = (string?)workbookRoot.Element(SpreadsheetNs + "calcPr")?.Attribute("fullPrecision");
        return value is not null
            && (value.Equals("0", StringComparison.OrdinalIgnoreCase) || value.Equals("false", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// 判断工作簿或工作表是否把核心结构放进了兼容分支。
    /// 位于 extLst 内的兼容分支属于正常扩展，绝不误判；分支内只有非主命名空间扩展元素时也放行。
    /// </summary>
    public static bool ContainsCoreStructureInAlternateContent(XElement root)
    {
        foreach (var alternate in root.Descendants(MarkupCompatibilityNs + "AlternateContent"))
        {
            if (alternate.Ancestors(SpreadsheetNs + "extLst").Any())
            {
                continue;
            }

            foreach (var branch in alternate.Elements())
            {
                if (branch.Name != MarkupCompatibilityNs + "Choice" && branch.Name != MarkupCompatibilityNs + "Fallback")
                {
                    continue;
                }

                foreach (var element in branch.DescendantsAndSelf())
                {
                    if (IsCoreStructureElement(element.Name))
                    {
                        return true;
                    }
                }
            }
        }

        return false;
    }

    private static bool IsCoreStructureElement(XName name) =>
        name.Namespace == SpreadsheetNs
        && name != SpreadsheetNs + "extLst"
        && (Array.IndexOf(WorkbookOrder, name) >= 0
            || Array.IndexOf(WorksheetOrder, name) >= 0
            || name == SpreadsheetNs + "row"
            || name == SpreadsheetNs + "c");

    /// <summary>扫描工作表中的全部公式，判断是否存在依赖单元格显示格式的公式（如 CELL 函数）。</summary>
    public static bool ContainsFormatDependentFormula(XElement worksheetRoot) =>
        worksheetRoot.Descendants(SpreadsheetNs + "f")
            .Any(formula => ContainsFormatDependentFormulaText(formula.Value));

    internal static bool ContainsFormatDependentFormulaText(string? formula)
    {
        if (string.IsNullOrEmpty(formula))
        {
            return false;
        }

        // 先剔除双引号内的普通文字，避免把 =\"CELL(\" 这类字符串误判为函数调用。
        var builder = new StringBuilder(formula.Length);
        var inString = false;
        for (var i = 0; i < formula.Length; i++)
        {
            var character = formula[i];
            if (character == '"')
            {
                if (inString && i + 1 < formula.Length && formula[i + 1] == '"')
                {
                    i++;
                    continue;
                }

                inString = !inString;
                continue;
            }

            if (!inString)
            {
                builder.Append(character);
            }
        }

        return CellFunctionCall.IsMatch(builder.ToString());
    }

    /// <summary>按行属性或首个带地址的单元格推断行号；缺省时顺延上一行。</summary>
    internal static int ResolveRowIndex(XElement row, int previousRow)
    {
        if ((int?)row.Attribute("r") is { } explicitRow)
        {
            return explicitRow;
        }

        if (row.Elements(SpreadsheetNs + "c").FirstOrDefault() is { } first
            && (string?)first.Attribute("r") is { } address)
        {
            return ParseCellReference(address).Row;
        }

        return previousRow + 1;
    }

    /// <summary>按单元格地址推断列号；缺省时顺延同一行内的前一格。</summary>
    internal static int ResolveColumnIndex(XElement cell, int previousColumn) =>
        (string?)cell.Attribute("r") is { } address
            ? ParseCellReference(address).Column
            : previousColumn + 1;

    /// <summary>按文档顺序取得工作表全部行（含 mc:AlternateContent 各分支），用于改写与门禁。</summary>
    internal static IEnumerable<XElement> EnumerateAllRows(XElement worksheetRoot) =>
        worksheetRoot.Descendants(SpreadsheetNs + "row");

    /// <summary>按文档顺序取得某行全部单元格（含 mc:AlternateContent 各分支），用于改写与门禁。</summary>
    internal static IEnumerable<XElement> EnumerateAllCells(XElement row) =>
        row.Descendants(SpreadsheetNs + "c");

    /// <summary>分析场景只取兼容分支中第一个有效分支，避免 Choice 与 Fallback 重复计数。</summary>
    internal static IEnumerable<XElement> EnumerateAnalysisRows(XElement worksheetRoot) =>
        EnumerateAnalysisElements(worksheetRoot, SpreadsheetNs + "row");

    /// <summary>分析场景只取兼容分支中第一个有效分支，避免 Choice 与 Fallback 重复计数。</summary>
    internal static IEnumerable<XElement> EnumerateAnalysisCells(XElement row) =>
        EnumerateAnalysisElements(row, SpreadsheetNs + "c");

    private static IEnumerable<XElement> EnumerateAnalysisElements(XElement container, XName target)
    {
        foreach (var child in container.Elements())
        {
            if (child.Name == MarkupCompatibilityNs + "AlternateContent")
            {
                var branch = child.Elements().FirstOrDefault(node =>
                    node.Name == MarkupCompatibilityNs + "Choice" || node.Name == MarkupCompatibilityNs + "Fallback");
                if (branch is not null)
                {
                    foreach (var item in EnumerateAnalysisElements(branch, target))
                    {
                        yield return item;
                    }
                }

                continue;
            }

            if (child.Name == target)
            {
                yield return child;
                continue;
            }

            foreach (var item in EnumerateAnalysisElements(child, target))
            {
                yield return item;
            }
        }
    }

    internal static int GetWorksheetElementOrderIndex(XName name) => Array.IndexOf(WorksheetOrder, name);

    internal static int GetWorkbookElementOrderIndex(XName name) => Array.IndexOf(WorkbookOrder, name);

    internal static (int MinOrder, int MaxOrder) GetWorksheetElementOrderSpan(XElement element) =>
        GetElementOrderSpan(element, WorksheetOrder);

    internal static (int MinOrder, int MaxOrder) GetWorkbookElementOrderSpan(XElement element) =>
        GetElementOrderSpan(element, WorkbookOrder);

    private static (int MinOrder, int MaxOrder) GetElementOrderSpan(XElement element, XName[] order)
    {
        if (element.Name == MarkupCompatibilityNs + "AlternateContent")
        {
            var min = int.MaxValue;
            var max = -1;
            foreach (var branch in element.Elements())
            {
                if (branch.Name != MarkupCompatibilityNs + "Choice" && branch.Name != MarkupCompatibilityNs + "Fallback")
                {
                    continue;
                }

                foreach (var inner in branch.Elements())
                {
                    var idx = Array.IndexOf(order, inner.Name);
                    if (idx >= 0)
                    {
                        min = Math.Min(min, idx);
                        max = Math.Max(max, idx);
                    }
                }
            }

            return max >= 0 ? (min, max) : (-1, -1);
        }

        var direct = Array.IndexOf(order, element.Name);
        return (direct, direct);
    }

    public static XDocument LoadXmlEntry(ZipArchive archive, string entryPath)
    {
        var entry = archive.GetEntry(entryPath)
            ?? throw new InvalidDataException($"工作簿缺少部件：{entryPath}");
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    public static void SaveXmlEntry(ZipArchive archive, string entryPath, XDocument document)
    {
        // 先完成 XML 序列化，防止序列化失败时损坏现有部件。
        using var buffer = new MemoryStream();
        var settings = new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            NewLineHandling = NewLineHandling.Entitize
        };
        using (var writer = XmlWriter.Create(buffer, settings))
        {
            document.Save(writer);
        }

        buffer.Position = 0;
        var existing = archive.Mode == ZipArchiveMode.Update ? archive.GetEntry(entryPath) : null;
        using var destination = (existing ?? archive.CreateEntry(entryPath)).Open();
        buffer.CopyTo(destination);
        if (existing is not null)
        {
            destination.SetLength(destination.Position);
        }
    }

    public static IReadOnlyList<WorksheetPartInfo> ReadWorksheetParts(ZipArchive archive)
    {
        var workbookPath = ResolveWorkbookPartPath(archive);
        var workbook = LoadXmlEntry(archive, workbookPath);
        var relationships = LoadXmlEntry(archive, GetPartRelsPath(workbookPath)).Root!
            .Elements(PackageRelNs + "Relationship")
            .ToDictionary(relationship => RequiredAttribute(relationship, "Id"), StringComparer.Ordinal);
        var sheets = workbook.Root?.Element(SpreadsheetNs + "sheets")?.Elements(SpreadsheetNs + "sheet") ?? [];
        var parts = new List<WorksheetPartInfo>();
        var localSheetIndex = 0;
        foreach (var sheet in sheets)
        {
            var index = localSheetIndex++;
            var relationshipId = RequiredAttribute(sheet, RelNs + "id");
            if (!relationships.TryGetValue(relationshipId, out var relationship))
            {
                throw new InvalidDataException($"工作簿缺少工作表关系：{relationshipId}");
            }

            var type = (string?)relationship.Attribute("Type");
            if (type is not null && type != RelNs.NamespaceName + "/worksheet")
            {
                continue;
            }

            var target = RequiredAttribute(relationship, "Target");
            var entryPath = ResolvePartPath(workbookPath, target, (string?)relationship.Attribute("TargetMode"));
            parts.Add(new WorksheetPartInfo(index, RequiredAttribute(sheet, "sheetId"), RequiredAttribute(sheet, "name"),
                (string?)sheet.Attribute("state") ?? "visible", entryPath));
        }

        return parts;
    }

    public static IReadOnlyList<string> ReadSharedStrings(ZipArchive archive)
    {
        var sharedStringsPath = FindWorkbookRelationshipTarget(archive, "/sharedStrings")
            ?? CombinePartPath(ResolveWorkbookPartPath(archive), "sharedStrings.xml");
        if (archive.GetEntry(sharedStringsPath) is null)
        {
            return [];
        }

        var root = LoadXmlEntry(archive, sharedStringsPath).Root!;
        return root.Elements(SpreadsheetNs + "si").Select(ReadRichText).ToArray();
    }

    internal static string ReadRichText(XElement? content) =>
        content is null
            ? string.Empty
            : string.Concat(content.Elements(SpreadsheetNs + "t")
                .Concat(content.Elements(SpreadsheetNs + "r").Elements(SpreadsheetNs + "t"))
                .Select(text => text.Value));

    public static int ColumnNameToIndex(string columnName) => ColumnNameToIndex(columnName.AsSpan());

    public static string IndexToColumnName(int columnIndex)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(columnIndex, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(columnIndex, MaxColumn);

        Span<char> name = stackalloc char[3];
        var start = name.Length;
        while (columnIndex > 0)
        {
            columnIndex--;
            name[--start] = (char)('A' + columnIndex % 26);
            columnIndex /= 26;
        }

        return new string(name[start..]);
    }

    public static (int Row, int Column) ParseCellReference(string cellRef) => ParseCellReference(cellRef.AsSpan());

    public static (int StartRow, int StartCol, int EndRow, int EndCol) ParseRangeReference(string rangeRef)
    {
        var address = rangeRef.AsSpan();
        var separator = address.IndexOf(':');
        if (separator == -1)
        {
            var cell = ParseCellReference(address);
            return (cell.Row, cell.Column, cell.Row, cell.Column);
        }

        var start = ParseCellReference(address[..separator]);
        var end = ParseCellReference(address[(separator + 1)..]);
        return (start.Row, start.Column, end.Row, end.Column);
    }

    public static string FormatSheetPrefix(string sheetName) => $"'{sheetName.Replace("'", "''")}'";

    public static void InsertWorksheetElementInOrder(XElement worksheetRoot, XElement element)
    {
        var position = Array.IndexOf(WorksheetOrder, element.Name);
        if (position < 0)
        {
            throw new ArgumentException($"不支持插入节点：{element.Name}", nameof(element));
        }

        var next = worksheetRoot.Elements().FirstOrDefault(child =>
        {
            var (minOrder, _) = GetWorksheetElementOrderSpan(child);
            return minOrder > position;
        });
        if (next is null)
        {
            worksheetRoot.Add(element);
        }
        else
        {
            next.AddBeforeSelf(element);
        }
    }

    public static void InsertWorkbookElementInOrder(XElement workbookRoot, XElement element) =>
        InsertInOrder(workbookRoot, element, WorkbookOrder);

    public static void InsertFontChildInOrder(XElement fontElement, XElement child) =>
        InsertInOrder(fontElement, child, FontOrder);

    private static bool HasOle2Header(Stream stream)
    {
        ReadOnlySpan<byte> signature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        Span<byte> header = stackalloc byte[8];
        return stream.ReadAtLeast(header, header.Length, throwOnEndOfStream: false) == header.Length
            && header.SequenceEqual(signature);
    }

    private static string RequiredAttribute(XElement element, XName name) =>
        (string?)element.Attribute(name) is { Length: > 0 } value
            ? value
            : throw new InvalidDataException($"工作簿部件的 {element.Name.LocalName} 缺少 {name.LocalName} 属性。");

    private static int ColumnNameToIndex(ReadOnlySpan<char> name)
    {
        var index = 0;
        if (name.Length is > 0 and <= 3)
        {
            foreach (var character in name)
            {
                if (!char.IsAsciiLetter(character))
                {
                    throw new FormatException($"无效的 Excel 列名：{name}");
                }

                index = index * 26 + char.ToUpperInvariant(character) - 'A' + 1;
            }

            if (index <= MaxColumn)
            {
                return index;
            }
        }

        throw new FormatException($"无效的 Excel 列名：{name}");
    }

    private static (int Row, int Column) ParseCellReference(ReadOnlySpan<char> reference)
    {
        var start = !reference.IsEmpty && reference[0] == '$' ? 1 : 0;
        var end = start;
        while (end < reference.Length && char.IsAsciiLetter(reference[end]))
        {
            end++;
        }

        var rowStart = end < reference.Length && reference[end] == '$' ? end + 1 : end;
        if (end == start || !int.TryParse(reference[rowStart..], NumberStyles.None, CultureInfo.InvariantCulture, out var row)
            || row is < 1 or > MaxRow)
        {
            throw new FormatException($"无效的 Excel 单元格引用：{reference}");
        }

        return (row, ColumnNameToIndex(reference[start..end]));
    }

    private static XName[] SpreadsheetOrder(string names) =>
        names.Split(' ').Select(SpreadsheetNs.GetName).ToArray();

    private static void InsertInOrder(XElement parent, XElement element, XName[] order)
    {
        var position = Array.IndexOf(order, element.Name);
        if (position < 0)
        {
            throw new ArgumentException($"不支持插入节点：{element.Name}", nameof(element));
        }

        var next = parent.Elements().FirstOrDefault(child => Array.IndexOf(order, child.Name) > position);
        if (next is null)
        {
            parent.Add(element);
        }
        else
        {
            next.AddBeforeSelf(element);
        }
    }
}
