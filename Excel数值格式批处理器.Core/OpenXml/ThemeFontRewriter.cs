using System.IO.Compression;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed class ThemeFontRewriter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.DrawingNs;

    public bool Rewrite(ZipArchive archive, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var workbookPath = OpenXmlPackageHelper.ResolveWorkbookPartPath(archive);
        var themePath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/theme")
            ?? (archive.GetEntry(OpenXmlPackageHelper.CombinePartPath(workbookPath, "theme/theme1.xml")) is not null
                ? OpenXmlPackageHelper.CombinePartPath(workbookPath, "theme/theme1.xml") : null);
        if (themePath is null)
        {
            return false;
        }

        var theme = OpenXmlPackageHelper.LoadXmlEntry(archive, themePath);
        var ns = theme.Root?.Name.Namespace ?? Ns;
        var scheme = theme.Root?.Element(ns + "themeElements")?.Element(ns + "fontScheme");
        if (scheme is null)
        {
            return false;
        }
        foreach (var name in new[] { "majorFont", "minorFont" })
        {
            cancellationToken.ThrowIfCancellationRequested();
            var fonts = scheme.Element(ns + name);
            if (fonts is null)
            {
                continue;
            }

            var latin = fonts.Element(ns + "latin");
            if (latin is null)
            {
                latin = new XElement(ns + "latin");
                fonts.AddFirst(latin);
            }

            var eastAsian = fonts.Element(ns + "ea");
            if (eastAsian is null)
            {
                eastAsian = new XElement(ns + "ea");
                latin.AddAfterSelf(eastAsian);
            }

            var chinese = ExcelFormattingRules.GetTargetChineseFontName();
            latin.SetAttributeValue("typeface", ExcelFormattingRules.GetTargetWesternFontName());
            eastAsian.SetAttributeValue("typeface", chinese);
            foreach (var script in new[] { "Hans", "Hant" })
            {
                var found = false;
                foreach (var font in fonts.Elements(ns + "font"))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if ((string?)font.Attribute("script") == script)
                    {
                        font.SetAttributeValue("typeface", chinese);
                        found = true;
                    }
                }

                if (!found)
                {
                    var font = new XElement(ns + "font", new XAttribute("script", script), new XAttribute("typeface", chinese));
                    if (fonts.Element(ns + "extLst") is { } extensions)
                    {
                        extensions.AddBeforeSelf(font);
                    }
                    else
                    {
                        fonts.Add(font);
                    }
                }
            }
        }

        cancellationToken.ThrowIfCancellationRequested();
        OpenXmlPackageHelper.SaveXmlEntry(archive, themePath, theme);
        return true;
    }
}
