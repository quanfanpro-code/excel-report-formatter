using System.Globalization;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed class PrintLayoutRewriter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;

    public void RewriteWorksheet(XDocument worksheetDoc, A4PagePlan plan, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var sheet = worksheetDoc.Root!;
        var properties = EnsureWorksheetElement(sheet, "sheetPr");
        var pageProperties = properties.Element(Ns + "pageSetUpPr");
        if (pageProperties is null)
        {
            pageProperties = new XElement(Ns + "pageSetUpPr");
            properties.Add(pageProperties);
        }

        pageProperties.SetAttributeValue("fitToPage", 1);

        RewriteViews(sheet, pageBreakPreview: true, cancellationToken);

        var options = EnsureWorksheetElement(sheet, "printOptions");
        options.SetAttributeValue("horizontalCentered", 1);
        options.SetAttributeValue("gridLines", 0);

        var margins = EnsureWorksheetElement(sheet, "pageMargins");
        margins.SetAttributeValue("left", Margin(ExcelFormattingRules.GetTargetLeftMarginInches()));
        margins.SetAttributeValue("right", Margin(ExcelFormattingRules.GetTargetRightMarginInches()));
        margins.SetAttributeValue("top", Margin(ExcelFormattingRules.GetTargetTopMarginInches()));
        margins.SetAttributeValue("bottom", Margin(ExcelFormattingRules.GetTargetBottomMarginInches()));
        margins.SetAttributeValue("header", Margin(ExcelFormattingRules.GetTargetHeaderMarginInches()));
        margins.SetAttributeValue("footer", Margin(ExcelFormattingRules.GetTargetFooterMarginInches()));

        var setup = EnsureWorksheetElement(sheet, "pageSetup");
        setup.SetAttributeValue("paperSize", ExcelFormattingRules.A4PaperSize);
        setup.Attribute("paperWidth")?.Remove();
        setup.Attribute("paperHeight")?.Remove();
        setup.SetAttributeValue("orientation", plan.Orientation == PageOrientation.Portrait ? "portrait" : "landscape");
        setup.SetAttributeValue("fitToWidth", 1);
        setup.SetAttributeValue("fitToHeight", plan.FitToHeight);
        setup.Attribute("scale")?.Remove();

        EnsureFooter(EnsureWorksheetElement(sheet, "headerFooter"));
        sheet.Elements(Ns + "colBreaks").Remove();
    }

    internal static void RewriteViews(XElement sheet, bool pageBreakPreview, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var views = EnsureWorksheetElement(sheet, "sheetViews");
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

    private static void EnsureFooter(XElement headerFooter)
    {
        var oddFooter = headerFooter.Element(Ns + "oddFooter");
        if (!string.IsNullOrWhiteSpace(oddFooter?.Value)
            || ((bool?)headerFooter.Attribute("differentFirst") == true
                && !string.IsNullOrWhiteSpace(headerFooter.Element(Ns + "firstFooter")?.Value))
            || ((bool?)headerFooter.Attribute("differentOddEven") == true
                && !string.IsNullOrWhiteSpace(headerFooter.Element(Ns + "evenFooter")?.Value)))
        {
            return;
        }

        if (oddFooter is null)
        {
            oddFooter = new XElement(Ns + "oddFooter");
            if (headerFooter.Element(Ns + "oddHeader") is { } oddHeader)
            {
                oddHeader.AddAfterSelf(oddFooter);
            }
            else
            {
                headerFooter.AddFirst(oddFooter);
            }
        }

        oddFooter.Value = ExcelFormattingRules.DefaultFooterText;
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

    private static XElement EnsureWorksheetElement(XElement sheet, string name)
    {
        var existing = sheet.Element(Ns + name);
        if (existing is not null)
        {
            return existing;
        }

        var element = new XElement(Ns + name);
        OpenXmlPackageHelper.InsertWorksheetElementInOrder(sheet, element);
        return element;
    }

    private static string Margin(double inches) => inches.ToString("F4", CultureInfo.InvariantCulture);
}
