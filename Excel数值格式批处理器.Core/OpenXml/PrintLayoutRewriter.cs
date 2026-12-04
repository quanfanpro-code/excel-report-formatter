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
    private static readonly Regex HeaderFooterColorCode = new(
        @"&[Kk][0-9A-Fa-f]{6}", RegexOptions.CultureInvariant);
    private static readonly Regex HeaderFooterFontCode = new(
        "&\"([^\"]*)\"", RegexOptions.CultureInvariant);
    private static readonly Regex HeaderFooterSectionCode = new(
        "&[LCRlcr]", RegexOptions.CultureInvariant);
    private static readonly Regex HeaderFooterControlCode = new(
        "&\"[^\"]*\"|&[A-Za-z]\\d*|&\\d+", RegexOptions.CultureInvariant);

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

    internal static IReadOnlyList<SheetBounds> TryReadExistingPrintAreas(XDocument workbookDoc, int localSheetIndex)
    {
        var defined = FindDefinedNameContainers(workbookDoc.Root!).Elements(Ns + "definedName")
            .FirstOrDefault(node => (int?)node.Attribute("localSheetId") == localSheetIndex
                && string.Equals((string?)node.Attribute("name"), "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase));
        var formula = defined?.Value?.Trim();
        if (string.IsNullOrWhiteSpace(formula))
        {
            return [];
        }

        var areas = new List<SheetBounds>();
        foreach (var segment in SplitPrintAreas(formula))
        {
            var bang = segment.LastIndexOf('!');
            var rangeText = bang >= 0 ? segment[(bang + 1)..].Trim() : segment;
            try
            {
                var (sr, sc, er, ec) = OpenXmlPackageHelper.ParseRangeReference(rangeText);
                areas.Add(new SheetBounds(Math.Min(sr, er), Math.Max(sr, er), Math.Min(sc, ec), Math.Max(sc, ec), false));
            }
            catch (FormatException)
            {
                return [];
            }
        }

        return areas;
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
    /// 保留已有页眉页脚文字、位置与页码字段，只移除颜色代码并把西文字体统一为新罗马。
    /// </summary>
    internal static string CleanHeaderFooterText(string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return text;
        }

        var result = new StringBuilder(text.Length);
        var position = 0;
        while (position < text.Length)
        {
            var section = HeaderFooterSectionCode.Match(text, position);
            if (!section.Success)
            {
                result.Append(CleanHeaderFooterSegment(text[position..]));
                break;
            }

            if (section.Index > position)
            {
                result.Append(CleanHeaderFooterSegment(text[position..section.Index]));
            }

            var nextSection = HeaderFooterSectionCode.Match(text, section.Index + section.Length);
            var end = nextSection.Success ? nextSection.Index : text.Length;
            result.Append(section.Value);
            result.Append(CleanHeaderFooterSegment(text[(section.Index + section.Length)..end]));
            position = end;
        }

        return result.ToString();
    }

    private static string CleanHeaderFooterSegment(string segment)
    {
        if (segment.Length == 0)
        {
            return segment;
        }

        var cleaned = HeaderFooterColorCode.Replace(segment, string.Empty);
        cleaned = HeaderFooterFontCode.Replace(cleaned, match => NormalizeHeaderFooterFont(match.Groups[1].Value));
        if (!HeaderFooterFontCode.IsMatch(cleaned) && HasHeaderFooterText(cleaned))
        {
            cleaned = "&\"Times New Roman,Regular\"" + cleaned;
        }

        return cleaned;
    }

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

    private static bool HasHeaderFooterText(string segment) =>
        HeaderFooterControlCode.Replace(segment, string.Empty).Trim().Length > 0;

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
        var workbook = workbookDoc.Root!;
        var containers = EnsureDefinedNameContainers(workbook);
        foreach (var (name, formula) in new[] { ("_xlnm.Print_Area", plan.PrintAreaFormula), ("_xlnm.Print_Titles", plan.PrintTitlesFormula) })
        {
            if (formula is null)
            {
                continue;
            }

            foreach (var names in containers)
            {
                if (names.Elements(Ns + "definedName").Any(node =>
                    (int?)node.Attribute("localSheetId") == localSheetIndex
                    && string.Equals((string?)node.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)))
                {
                    continue;
                }

                names.Add(new XElement(Ns + "definedName", new XAttribute("name", name), new XAttribute("localSheetId", localSheetIndex), formula));
            }
        }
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
