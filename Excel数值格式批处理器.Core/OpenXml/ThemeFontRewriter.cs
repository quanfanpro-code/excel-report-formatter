using System.IO.Compression;
using System.Xml.Linq;

namespace Excel数值格式批处理器.Core.OpenXml;

public sealed class ThemeFontRewriter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.DrawingNs;
    private const string ThemePath = "xl/theme/theme1.xml";

    public bool Rewrite(ZipArchive archive, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (archive.GetEntry(ThemePath) is null)
        {
            return false;
        }

        var theme = OpenXmlPackageHelper.LoadXmlEntry(archive, ThemePath);
        var scheme = theme.Root?.Element(Ns + "themeElements")?.Element(Ns + "fontScheme")
            ?? throw new InvalidDataException("主题缺少字体方案。");
        foreach (var name in new[] { "majorFont", "minorFont" })
        {
            cancellationToken.ThrowIfCancellationRequested();
            var fonts = scheme.Element(Ns + name) ?? throw new InvalidDataException($"主题缺少 {name} 字体组。");
            var latin = fonts.Element(Ns + "latin");
            if (latin is null)
            {
                latin = new XElement(Ns + "latin");
                fonts.AddFirst(latin);
            }

            var eastAsian = fonts.Element(Ns + "ea");
            if (eastAsian is null)
            {
                eastAsian = new XElement(Ns + "ea");
                latin.AddAfterSelf(eastAsian);
            }

            var chinese = ExcelFormattingRules.GetTargetChineseFontName();
            latin.SetAttributeValue("typeface", ExcelFormattingRules.GetTargetWesternFontName());
            eastAsian.SetAttributeValue("typeface", chinese);
            foreach (var script in new[] { "Hans", "Hant" })
            {
                var found = false;
                foreach (var font in fonts.Elements(Ns + "font"))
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
                    var font = new XElement(Ns + "font", new XAttribute("script", script), new XAttribute("typeface", chinese));
                    if (fonts.Element(Ns + "extLst") is { } extensions)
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
        OpenXmlPackageHelper.SaveXmlEntry(archive, ThemePath, theme);
        return true;
    }
}
