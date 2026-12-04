using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed class PrintLayoutRewriter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private static readonly XNamespace McNs = OpenXmlPackageHelper.MarkupCompatibilityNs;
    private static readonly XName[] HeaderFooterOrder =
        "oddHeader oddFooter evenHeader evenFooter firstHeader firstFooter"
            .Split(' ').Select(Ns.GetName).ToArray();
    private static readonly Regex HeaderFooterControlCode = new(
        @"&[A-Za-z]\d*|&\d+", RegexOptions.CultureInvariant);

    public void RewriteWorksheet(XDocument worksheetDoc, A4PagePlan plan, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var sheet = worksheetDoc.Root!;
        foreach (var properties in EnsureWorksheetElements(sheet, "sheetPr"))
        {
            var pageProperties = properties.Element(Ns + "pageSetUpPr");
            if (pageProperties is null)
            {
                pageProperties = new XElement(Ns + "pageSetUpPr");
                properties.Add(pageProperties);
            }

            pageProperties.SetAttributeValue("fitToPage", 1);
        }

        RewriteViews(sheet, pageBreakPreview: true, cancellationToken);

        foreach (var options in EnsureWorksheetElements(sheet, "printOptions"))
        {
            options.SetAttributeValue("horizontalCentered", 1);
            options.SetAttributeValue("gridLines", 0);
        }

        foreach (var margins in EnsureWorksheetElements(sheet, "pageMargins"))
        {
            margins.SetAttributeValue("left", Margin(ExcelFormattingRules.GetTargetLeftMarginInches()));
            margins.SetAttributeValue("right", Margin(ExcelFormattingRules.GetTargetRightMarginInches()));
            margins.SetAttributeValue("top", Margin(ExcelFormattingRules.GetTargetTopMarginInches()));
            margins.SetAttributeValue("bottom", Margin(ExcelFormattingRules.GetTargetBottomMarginInches()));
            margins.SetAttributeValue("header", Margin(ExcelFormattingRules.GetTargetHeaderMarginInches()));
            margins.SetAttributeValue("footer", Margin(ExcelFormattingRules.GetTargetFooterMarginInches()));
        }

        foreach (var setup in EnsureWorksheetElements(sheet, "pageSetup"))
        {
            setup.SetAttributeValue("paperSize", ExcelFormattingRules.A4PaperSize);
            setup.Attribute("paperWidth")?.Remove();
            setup.Attribute("paperHeight")?.Remove();
            setup.SetAttributeValue("orientation", plan.Orientation == PageOrientation.Portrait ? "portrait" : "landscape");
            setup.SetAttributeValue("fitToWidth", 1);
            setup.SetAttributeValue("fitToHeight", plan.FitToHeight);
            setup.Attribute("scale")?.Remove();
        }

        foreach (var headerFooter in EnsureWorksheetElements(sheet, "headerFooter"))
        {
            CleanHeaderFooter(headerFooter);
            EnsureFooter(headerFooter);
        }

        sheet.Elements(Ns + "colBreaks").Remove();
    }

    internal static void RewriteViews(XElement sheet, bool pageBreakPreview, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        foreach (var views in EnsureWorksheetElements(sheet, "sheetViews"))
        {
            if (views.Element(Ns + "sheetView") is null)
            {
                views.AddFirst(new XElement(Ns + "sheetView", new XAttribute("workbookViewId", 0)));
            }

            foreach (var view in views.Elements(Ns + "sheetView"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                view.SetAttributeValue("showZeros", 0);
                if (pageBreakPreview)
                {
                    view.SetAttributeValue("view", "pageBreakPreview");
                }
            }
        }
    }

    internal static IReadOnlyList<SheetBounds> TryReadExistingPrintAreas(
        XDocument workbookDoc, int localSheetIndex, SheetBounds? usedBounds = null)
    {
        var defined = FindDefinedNameContainers(workbookDoc.Root!).Elements(Ns + "definedName")
            .FirstOrDefault(node => (int?)node.Attribute("localSheetId") == localSheetIndex
                && string.Equals((string?)node.Attribute("name"), "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase));
        var formula = defined?.Value?.Trim();
        if (string.IsNullOrWhiteSpace(formula))
        {
            return [];
        }

        var fallback = usedBounds is { IsEmpty: false } bounds ? bounds : new SheetBounds(1, 1, 1, 1, false);
        var areas = new List<SheetBounds>();
        foreach (var segment in SplitPrintAreas(formula))
        {
            var bang = segment.LastIndexOf('!');
            var rangeText = bang >= 0 ? segment[(bang + 1)..].Trim() : segment;
            if (!TryParsePrintAreaRange(rangeText, fallback, out var area))
            {
                return [];
            }

            areas.Add(area);
        }

        return areas;
    }

    /// <summary>
    /// 支持普通单元格区域、整列（如 $A:$B）和整行（如 $1:$50）三种打印区地址。
    /// 整列缺少行范围时按工作表实际使用行补齐，整行缺少列范围时按实际使用列补齐。
    /// </summary>
    private static bool TryParsePrintAreaRange(string rangeText, SheetBounds fallback, out SheetBounds bounds)
    {
        bounds = default;
        var text = rangeText.Trim();
        var separator = text.IndexOf(':');
        var first = separator >= 0 ? text[..separator] : text;
        var second = separator >= 0 ? text[(separator + 1)..] : text;
        if (!TryParsePrintAreaEndpoint(first, out var startRow, out var startColumn)
            || !TryParsePrintAreaEndpoint(second, out var endRow, out var endColumn))
        {
            return false;
        }

        if ((startRow is null) != (endRow is null) || (startColumn is null) != (endColumn is null))
        {
            return false;
        }

        var minRow = startRow ?? fallback.MinRow;
        var maxRow = endRow ?? fallback.MaxRow;
        var minColumn = startColumn ?? fallback.MinColumn;
        var maxColumn = endColumn ?? fallback.MaxColumn;
        bounds = new SheetBounds(Math.Min(minRow, maxRow), Math.Max(minRow, maxRow),
            Math.Min(minColumn, maxColumn), Math.Max(minColumn, maxColumn), false);
        return true;
    }

    private static bool TryParsePrintAreaEndpoint(string token, out int? row, out int? column)
    {
        row = null;
        column = null;
        var text = token.Replace("$", "", StringComparison.Ordinal).Trim();
        if (text.Length == 0)
        {
            return false;
        }

        if (text.All(char.IsAsciiDigit))
        {
            if (!int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var parsedRow) || parsedRow < 1)
            {
                return false;
            }

            row = parsedRow;
            return true;
        }

        if (text.All(char.IsAsciiLetter))
        {
            try
            {
                column = OpenXmlPackageHelper.ColumnNameToIndex(text);
                return true;
            }
            catch (FormatException)
            {
                return false;
            }
        }

        try
        {
            var cell = OpenXmlPackageHelper.ParseCellReference(token);
            row = cell.Row;
            column = cell.Column;
            return true;
        }
        catch (FormatException)
        {
            return false;
        }
    }

    /// <summary>
    /// 只在单引号工作表名之外按逗号拆分多个打印区域，并正确处理名称内的转义双单引号。
    /// </summary>
    internal static IReadOnlyList<string> SplitPrintAreas(string formula)
    {
        var segments = new List<string>();
        var start = 0;
        var inQuote = false;
        for (var i = 0; i < formula.Length; i++)
        {
            var character = formula[i];
            if (character == '\'')
            {
                if (inQuote && i + 1 < formula.Length && formula[i + 1] == '\'')
                {
                    i++;
                    continue;
                }

                inQuote = !inQuote;
            }
            else if (character == ',' && !inQuote)
            {
                AddSegment(segments, formula[start..i]);
                start = i + 1;
            }
        }

        AddSegment(segments, formula[start..]);
        return segments;
    }

    private static void AddSegment(List<string> segments, string segment)
    {
        var trimmed = segment.Trim();
        if (trimmed.Length > 0)
        {
            segments.Add(trimmed);
        }
    }

    private static void EnsureFooter(XElement headerFooter)
    {
        EnsureSingleFooterSlot(headerFooter, "oddFooter");
        if ((bool?)headerFooter.Attribute("differentOddEven") == true)
        {
            EnsureSingleFooterSlot(headerFooter, "evenFooter");
        }

        if ((bool?)headerFooter.Attribute("differentFirst") == true)
        {
            EnsureSingleFooterSlot(headerFooter, "firstFooter");
        }
    }

    private static void CleanHeaderFooter(XElement headerFooter)
    {
        foreach (var name in HeaderFooterOrder)
        {
            foreach (var slot in headerFooter.Elements(name))
            {
                var original = slot.Value;
                var cleaned = CleanHeaderFooterText(original);
                if (!string.Equals(cleaned, original, StringComparison.Ordinal))
                {
                    slot.Value = cleaned;
                }
            }
        }
    }

    /// <summary>
    /// 保留已有页眉页脚文字、位置与页码字段，只移除真正未转义的颜色代码并把西文字体统一为新罗马。
    /// 双写 && 表示一个字面量 &，必须原样保留，绝不能把其中的 &K... 当成颜色代码删除。
    /// </summary>
    internal static string CleanHeaderFooterText(string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return text;
        }

        var result = new StringBuilder(text.Length + 32);
        var sectionHasFont = false;
        var sectionHasText = false;
        var position = 0;
        while (position < text.Length)
        {
            var character = text[position];
            if (character != '&')
            {
                AppendText(character);
                position++;
                continue;
            }

            if (position + 1 >= text.Length)
            {
                AppendText(character);
                position++;
                continue;
            }

            var next = text[position + 1];
            if (next == '&')
            {
                AppendText('&');
                AppendText('&');
                position += 2;
                continue;
            }

            if (next is 'L' or 'C' or 'R' or 'l' or 'c' or 'r')
            {
                result.Append('&').Append(next);
                sectionHasFont = false;
                sectionHasText = false;
                position += 2;
                continue;
            }

            if (next is 'K' or 'k'
                && position + 7 < text.Length
                && (IsHexColor(text.AsSpan(position + 2, 6)) || IsThemeColor(text.AsSpan(position + 2, 6))))
            {
                position += 8;
                continue;
            }

            if (next == '"')
            {
                var closing = text.IndexOf('"', position + 2);
                if (closing > position)
                {
                    var fontSpec = text[(position + 2)..closing];
                    result.Append(NormalizeHeaderFooterFont(fontSpec));
                    sectionHasFont = true;
                    position = closing + 1;
                    continue;
                }
            }

            if (char.IsAsciiLetter(next) || char.IsAsciiDigit(next))
            {
                var control = HeaderFooterControlCode.Match(text, position);
                if (control.Success && control.Index == position)
                {
                    // 页码、总页数、工作表名等字段代码原样保留，且不作为普通文字触发字体前缀。
                    result.Append(control.Value);
                    position += control.Length;
                    continue;
                }
            }

            result.Append(character);
            position++;
        }

        return result.ToString();

        void AppendText(char value)
        {
            if (!sectionHasText && !char.IsWhiteSpace(value))
            {
                if (!sectionHasFont)
                {
                    result.Append("&\"Times New Roman,Regular\"");
                    sectionHasFont = true;
                }

                sectionHasText = true;
            }

            result.Append(value);
        }
    }

    private static bool IsHexColor(ReadOnlySpan<char> value)
    {
        foreach (var character in value)
        {
            if (!char.IsAsciiHexDigit(character))
            {
                return false;
            }
        }

        return value.Length == 6;
    }

    /// <summary>Excel 主题色格式：两位十进制主题色索引 + 加号或减号 + 三位十进制明暗偏移，如 05+000。</summary>
    private static bool IsThemeColor(ReadOnlySpan<char> value) =>
        value.Length == 6
        && char.IsAsciiDigit(value[0]) && char.IsAsciiDigit(value[1])
        && value[2] is '+' or '-'
        && char.IsAsciiDigit(value[3]) && char.IsAsciiDigit(value[4]) && char.IsAsciiDigit(value[5]);

    private static string NormalizeHeaderFooterFont(string fontSpec)
    {
        var comma = fontSpec.IndexOf(',');
        var style = comma >= 0 ? fontSpec[(comma + 1)..] : string.Empty;
        var bold = style.Contains("bold", StringComparison.OrdinalIgnoreCase)
            || style.Contains("加粗", StringComparison.Ordinal) || style.Contains("粗体", StringComparison.Ordinal);
        var italic = style.Contains("italic", StringComparison.OrdinalIgnoreCase)
            || style.Contains("倾斜", StringComparison.Ordinal) || style.Contains("斜体", StringComparison.Ordinal);
        var styleName = bold && italic ? "Bold Italic" : bold ? "Bold" : italic ? "Italic" : "Regular";
        return $"&\"{ExcelFormattingRules.GetTargetWesternFontName()},{styleName}\"";
    }

    private static void EnsureSingleFooterSlot(XElement headerFooter, string localName)
    {
        var slotName = Ns + localName;
        var footer = headerFooter.Element(slotName);
        if (!string.IsNullOrWhiteSpace(footer?.Value))
        {
            return;
        }

        if (footer is null)
        {
            footer = new XElement(slotName);
            var targetPosition = Array.IndexOf(HeaderFooterOrder, slotName);
            var next = headerFooter.Elements().FirstOrDefault(child =>
            {
                var idx = Array.IndexOf(HeaderFooterOrder, child.Name);
                return idx > targetPosition;
            });
            if (next is null)
            {
                headerFooter.Add(footer);
            }
            else
            {
                next.AddBeforeSelf(footer);
            }
        }

        footer.Value = ExcelFormattingRules.DefaultFooterText;
    }

    public void EnsureDefinedNames(XDocument workbookDoc, int localSheetIndex, A4PagePlan plan)
    {
        var entries = new List<(string Name, string Formula)>();
        if (plan.PrintAreaFormula is { } areaFormula)
        {
            entries.Add(("_xlnm.Print_Area", areaFormula));
        }

        if (plan.PrintTitlesFormula is { } titlesFormula)
        {
            entries.Add(("_xlnm.Print_Titles", titlesFormula));
        }

        if (entries.Count == 0)
        {
            return;
        }

        var workbook = workbookDoc.Root!;
        var containers = EnsureDefinedNameContainers(workbook);
        foreach (var (name, formula) in entries)
        {
            foreach (var names in containers)
            {
                var existing = names.Elements(Ns + "definedName").FirstOrDefault(node =>
                    (int?)node.Attribute("localSheetId") == localSheetIndex
                    && string.Equals((string?)node.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));
                if (existing is null)
                {
                    names.Add(new XElement(Ns + "definedName", new XAttribute("name", name), new XAttribute("localSheetId", localSheetIndex), formula));
                }
                else if (string.Equals(name, "_xlnm.Print_Titles", StringComparison.Ordinal))
                {
                    MergePrintTitles(existing, formula);
                }
            }
        }
    }

    /// <summary>
    /// 已有重复列而缺少重复行时，保留原重复列并补入重复行；已有重复行时不重复追加。
    /// </summary>
    private static void MergePrintTitles(XElement existing, string rowFormula)
    {
        var current = existing.Value.Trim();
        if (current.Length == 0)
        {
            existing.Value = rowFormula;
            return;
        }

        foreach (var segment in SplitPrintAreas(current))
        {
            var bang = segment.LastIndexOf('!');
            var rangeText = (bang >= 0 ? segment[(bang + 1)..] : segment).Trim();
            // 含数字即表示已覆盖具体行（整行区域或单元格区域），无需再补重复行。
            if (rangeText.Any(char.IsAsciiDigit))
            {
                return;
            }
        }

        existing.Value = current + "," + rowFormula;
    }

    private static IReadOnlyList<XElement> EnsureDefinedNameContainers(XElement workbook)
    {
        var direct = workbook.Element(Ns + "definedNames");
        if (direct is not null)
        {
            return [direct];
        }

        // 兼容分支已有定义名时，只在对应分支内补齐，绝不在根节点再造第二个容器。
        var alternates = workbook.Elements(McNs + "AlternateContent")
            .Where(alt => alt.Elements().Any(branch =>
                (branch.Name == McNs + "Choice" || branch.Name == McNs + "Fallback")
                && branch.Element(Ns + "definedNames") is not null))
            .ToList();
        if (alternates.Count > 0)
        {
            var containers = new List<XElement>();
            foreach (var alternate in alternates)
            {
                foreach (var branch in alternate.Elements())
                {
                    if (branch.Name != McNs + "Choice" && branch.Name != McNs + "Fallback")
                    {
                        continue;
                    }

                    var names = branch.Element(Ns + "definedNames");
                    if (names is null)
                    {
                        names = new XElement(Ns + "definedNames");
                        OpenXmlPackageHelper.InsertWorkbookElementInOrder(branch, names);
                    }

                    containers.Add(names);
                }
            }

            return containers;
        }

        var created = new XElement(Ns + "definedNames");
        OpenXmlPackageHelper.InsertWorkbookElementInOrder(workbook, created);
        return [created];
    }

    private static IEnumerable<XElement> FindDefinedNameContainers(XElement workbook)
    {
        var direct = workbook.Element(Ns + "definedNames");
        if (direct is not null)
        {
            yield return direct;
            yield break;
        }

        foreach (var alternate in workbook.Elements(McNs + "AlternateContent"))
        {
            foreach (var branch in alternate.Elements())
            {
                if (branch.Name != McNs + "Choice" && branch.Name != McNs + "Fallback")
                {
                    continue;
                }

                foreach (var names in branch.Elements(Ns + "definedNames"))
                {
                    yield return names;
                }
            }
        }
    }

    private static IReadOnlyList<XElement> EnsureWorksheetElements(XElement sheet, string name)
    {
        var targetName = Ns + name;
        var existing = sheet.Elements(targetName).ToList();
        foreach (var alt in sheet.Elements(McNs + "AlternateContent"))
        {
            foreach (var branch in alt.Elements())
            {
                if (branch.Name == McNs + "Choice" || branch.Name == McNs + "Fallback")
                {
                    existing.AddRange(branch.Elements(targetName));
                }
            }
        }

        if (existing.Count > 0)
        {
            return existing;
        }

        var element = new XElement(targetName);
        OpenXmlPackageHelper.InsertWorksheetElementInOrder(sheet, element);
        return [element];
    }

    private static string Margin(double inches) => inches.ToString("F4", CultureInfo.InvariantCulture);
}
