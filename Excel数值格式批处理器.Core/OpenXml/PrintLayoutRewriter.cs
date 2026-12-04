using System.Globalization;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed class PrintLayoutRewriter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private static readonly XNamespace McNs = OpenXmlPackageHelper.MarkupCompatibilityNs;
    private static readonly XName[] HeaderFooterOrder =
        "oddHeader oddFooter evenHeader evenFooter firstHeader firstFooter"
            .Split(' ').Select(Ns.GetName).ToArray();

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

    internal static SheetBounds? TryReadExistingPrintArea(XDocument workbookDoc, int localSheetIndex)
    {
        var defined = workbookDoc.Root?.Element(Ns + "definedNames")?.Elements(Ns + "definedName")
            .FirstOrDefault(node => (int?)node.Attribute("localSheetId") == localSheetIndex
                && string.Equals((string?)node.Attribute("name"), "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase));
        var formula = defined?.Value?.Trim();
        if (string.IsNullOrWhiteSpace(formula))
        {
            return null;
        }

        var minRow = int.MaxValue;
        var maxRow = 0;
        var minCol = int.MaxValue;
        var maxCol = 0;
        var parsedAny = false;
        foreach (var segment in formula.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var bang = segment.LastIndexOf('!');
            var rangeText = bang >= 0 ? segment[(bang + 1)..].Trim() : segment;
            try
            {
                var (sr, sc, er, ec) = OpenXmlPackageHelper.ParseRangeReference(rangeText);
                minRow = Math.Min(minRow, Math.Min(sr, er));
                maxRow = Math.Max(maxRow, Math.Max(sr, er));
                minCol = Math.Min(minCol, Math.Min(sc, ec));
                maxCol = Math.Max(maxCol, Math.Max(sc, ec));
                parsedAny = true;
            }
            catch (FormatException)
            {
                return null;
            }
        }

        return parsedAny ? new SheetBounds(minRow, maxRow, minCol, maxCol, false) : null;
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
        var names = workbook.Element(Ns + "definedNames");
        foreach (var (name, formula) in new[] { ("_xlnm.Print_Area", plan.PrintAreaFormula), ("_xlnm.Print_Titles", plan.PrintTitlesFormula) })
        {
            if (formula is null || names?.Elements(Ns + "definedName").Any(node =>
                (int?)node.Attribute("localSheetId") == localSheetIndex
                && string.Equals((string?)node.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)) == true)
            {
                continue;
            }

            if (names is null)
            {
                names = new XElement(Ns + "definedNames");
                OpenXmlPackageHelper.InsertWorkbookElementInOrder(workbook, names);
            }

            names.Add(new XElement(Ns + "definedName", new XAttribute("name", name), new XAttribute("localSheetId", localSheetIndex), formula));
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
