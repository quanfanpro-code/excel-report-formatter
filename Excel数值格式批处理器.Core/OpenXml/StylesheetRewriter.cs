using System.IO.Compression;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed record StylesheetRewriteStats(int FontsUpdated, int FillsCleared, int BordersUpdated, int SharedStringRunsUpdated);

public sealed class StylesheetRewriter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private static readonly XName[] RichFontOrder =
        "rFont charset family b i strike outline shadow condense extend color sz u vertAlign scheme"
            .Split(' ').Select(Ns.GetName).ToArray();

    public StylesheetRewriteStats RewriteGlobalStyle(XDocument stylesDoc, XDocument? sharedStringsDoc,
        BorderUniformMode borderMode, CancellationToken cancellationToken = default)
    {
        // 出报告只统一已有边框，两个历史选项都不增加新边。
        return RewriteGlobalStyle(stylesDoc, sharedStringsDoc, rewriteBorders: true, cancellationToken);
    }

    internal StylesheetRewriteStats RewriteGlobalStyle(XDocument stylesDoc, XDocument? sharedStringsDoc,
        bool rewriteBorders, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var styles = stylesDoc.Root!;
        var fontsUpdated = 0;
        var fonts = styles.Element(Ns + "fonts");
        foreach (var font in fonts?.Elements(Ns + "font") ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            RewriteFont(font);
            fontsUpdated++;
        }

        fonts?.SetAttributeValue("count", fontsUpdated);

        var fills = styles.Element(Ns + "fills");
        if (fills is null)
        {
            fills = new XElement(Ns + "fills");
            if ((fonts ?? styles.Element(Ns + "numFmts")) is { } previous)
            {
                previous.AddAfterSelf(fills);
            }
            else
            {
                styles.AddFirst(fills);
            }
        }

        var fillsCleared = Math.Max(0, fills.Elements(Ns + "fill").Count() - 2);
        fills.ReplaceNodes(new[] { "none", "gray125" }.Select(pattern =>
            new XElement(Ns + "fill", new XElement(Ns + "patternFill", new XAttribute("patternType", pattern)))));
        fills.SetAttributeValue("count", 2);

        foreach (var xf in styles.Elements().Where(node => node.Name == Ns + "cellXfs" || node.Name == Ns + "cellStyleXfs")
            .Elements(Ns + "xf"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            xf.SetAttributeValue("fillId", 0);
        }

        var borders = styles.Element(Ns + "borders");
        var borderCount = 0;
        var bordersUpdated = 0;
        foreach (var border in borders?.Elements(Ns + "border") ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            borderCount++;
            if (rewriteBorders && RewriteBorder(border))
            {
                bordersUpdated++;
            }
        }

        borders?.SetAttributeValue("count", borderCount);

        foreach (var dxf in styles.Elements(Ns + "dxfs").Elements(Ns + "dxf"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            dxf.Elements(Ns + "fill").Remove();
            dxf.Elements(Ns + "numFmt").Remove();
            if (dxf.Element(Ns + "font") is { } font)
            {
                RewriteFont(font);
            }

            if (rewriteBorders && dxf.Element(Ns + "border") is { } border)
            {
                RewriteBorder(border);
            }
        }

        var runsUpdated = RewriteRichText(sharedStringsDoc?.Root?.Elements(Ns + "si") ?? [], cancellationToken);
        return new StylesheetRewriteStats(fontsUpdated, fillsCleared, bordersUpdated, runsUpdated);
    }

    internal static void StripVisualColorRules(XElement worksheetRoot, CancellationToken cancellationToken)
    {
        foreach (var cf in worksheetRoot.Elements(Ns + "conditionalFormatting").ToList())
        {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var rule in cf.Elements(Ns + "cfRule").ToList())
            {
                var type = (string?)rule.Attribute("type");
                if (type is "colorScale" or "dataBar" or "iconSet")
                {
                    rule.Remove();
                }
            }

            if (!cf.Elements(Ns + "cfRule").Any())
            {
                cf.Remove();
            }
        }
    }

    internal static void ClearTableBanding(ZipArchive archive, CancellationToken cancellationToken)
    {
        var tableEntries = archive.Entries
            .Where(e => e.FullName.StartsWith("xl/tables/", StringComparison.OrdinalIgnoreCase)
                && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            .Select(e => e.FullName)
            .ToArray();

        foreach (var entryPath in tableEntries)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var doc = OpenXmlPackageHelper.LoadXmlEntry(archive, entryPath);
            var tableStyle = doc.Root?.Element(Ns + "tableStyleInfo");
            if (tableStyle is null)
            {
                continue;
            }

            tableStyle.Attribute("name")?.Remove();
            tableStyle.SetAttributeValue("showFirstColumn", 0);
            tableStyle.SetAttributeValue("showLastColumn", 0);
            tableStyle.SetAttributeValue("showRowStripes", 0);
            tableStyle.SetAttributeValue("showColumnStripes", 0);
            OpenXmlPackageHelper.SaveXmlEntry(archive, entryPath, doc);
        }
    }

    internal static int RewriteRichText(IEnumerable<XElement> strings, CancellationToken cancellationToken)
    {
        var count = 0;
        foreach (var text in strings)
        {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var run in text.Elements(Ns + "r"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (run.Element(Ns + "rPr") is not { } properties)
                {
                    continue;
                }

                RemoveFontOverrides(properties, "rFont");
                properties.Add(FontName("rFont"), BlackColor());
                var ordered = properties.Elements().OrderBy(node =>
                {
                    var index = Array.IndexOf(RichFontOrder, node.Name);
                    return index == -1 ? int.MaxValue : index;
                }).ToArray();
                properties.ReplaceNodes(ordered);
                count++;
            }
        }

        return count;
    }

    internal static IReadOnlyList<string> ReadSharedStringValues(XElement? sharedStrings, CancellationToken cancellationToken)
    {
        var values = new List<string>();
        foreach (var item in sharedStrings?.Elements(Ns + "si") ?? [])
        {
            cancellationToken.ThrowIfCancellationRequested();
            values.Add(OpenXmlPackageHelper.ReadRichText(item));
        }

        return values;
    }

    private static void RewriteFont(XElement font)
    {
        RemoveFontOverrides(font, "name");
        OpenXmlPackageHelper.InsertFontChildInOrder(font, BlackColor());
        OpenXmlPackageHelper.InsertFontChildInOrder(font, FontName("name"));
    }

    private static void RemoveFontOverrides(XElement font, string name)
    {
        font.Elements(Ns + name).Remove();
        font.Elements(Ns + "color").Remove();
        font.Elements(Ns + "scheme").Remove();
    }

    private static bool RewriteBorder(XElement border)
    {
        var updated = false;
        foreach (var edge in border.Elements())
        {
            if (edge.Name.Namespace != Ns || (string?)edge.Attribute("style") is null or "" or "none")
            {
                continue;
            }

            edge.SetAttributeValue("style", "thin");
            edge.Elements(Ns + "color").Remove();
            edge.Add(BlackColor());
            updated = true;
        }

        return updated;
    }

    private static XElement FontName(string name) => new(Ns + name, new XAttribute("val", ExcelFormattingRules.GetTargetWesternFontName()));
    private static XElement BlackColor() => new(Ns + "color", new XAttribute("rgb", ExcelFormattingRules.GetPureBlackHex()));
}
