using System.IO.Compression;
using System.Xml.Linq;
using Excel数值格式批处理器.Core;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Tests;

public sealed class ThemeAndStyleRewriterTests
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private static readonly XNamespace Drawing = OpenXmlPackageHelper.DrawingNs;

    [Fact]
    public void 主题保留其他语种并按次序补齐中西文字体()
    {
        const string path = "xl/theme/theme1.xml";
        using var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            OpenXmlPackageHelper.SaveXmlEntry(zip, path, XDocument.Parse($"""
                <a:theme xmlns:a="{Drawing}"><a:themeElements><a:fontScheme name="原主题">
                  <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="微软雅黑"/><a:cs typeface="Arial"/>
                    <a:font script="Hans" typeface="黑体"/><a:font script="Jpan" typeface="MS Gothic"/><a:extLst/></a:majorFont>
                  <a:minorFont><a:cs typeface="Arial"/><a:font script="Hant" typeface="細明體"/></a:minorFont>
                </a:fontScheme></a:themeElements></a:theme>
                """));
        }

        using var archive = new ZipArchive(stream, ZipArchiveMode.Update);
        Assert.True(new ThemeFontRewriter().Rewrite(archive));
        var fonts = OpenXmlPackageHelper.LoadXmlEntry(archive, path).Descendants(Drawing + "fontScheme").Single().Elements().ToArray();
        foreach (var font in fonts)
        {
            Assert.Equal(["latin", "ea", "cs"], font.Elements().Take(3).Select(node => node.Name.LocalName));
            Assert.Equal("Times New Roman", (string?)font.Element(Drawing + "latin")?.Attribute("typeface"));
            Assert.Equal("宋体", (string?)font.Element(Drawing + "ea")?.Attribute("typeface"));
            foreach (var script in new[] { "Hans", "Hant" })
            {
                var item = Assert.Single(font.Elements(Drawing + "font"), node => (string?)node.Attribute("script") == script);
                Assert.Equal("宋体", (string?)item.Attribute("typeface"));
            }
        }

        Assert.Equal("MS Gothic", (string?)fonts[0].Elements(Drawing + "font")
            .Single(node => (string?)node.Attribute("script") == "Jpan").Attribute("typeface"));
        Assert.Equal(Drawing + "extLst", fonts[0].Elements().Last().Name);
    }

    [Fact]
    public void 没有主题时安全跳过()
    {
        using var stream = new MemoryStream();
        using var archive = new ZipArchive(stream, ZipArchiveMode.Update);

        Assert.False(new ThemeFontRewriter().Rewrite(archive));
        Assert.Empty(archive.Entries);
    }

    [Fact]
    public void 统一全局和条件样式并保留字重字号及原有边框范围()
    {
        var styles = Document("styleSheet", """
            <fonts count="9"><font><b/><i/><strike/><u/><vertAlign val="superscript"/><sz val="13"/>
              <color theme="1" tint=".5" indexed="3" auto="1"/><name val="微软雅黑"/><scheme val="minor"/></font></fonts>
            <fills count="5"><fill><patternFill patternType="solid"><fgColor rgb="FF0000FF"/></patternFill></fill>
              <fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="darkHorizontal"/></fill></fills>
            <borders count="8"><border diagonalUp="1"><left style="dashed"><color indexed="1"/></left>
              <right style="none"/><top/><diagonal style="double"><color theme="3"/></diagonal></border></borders>
            <cellStyleXfs><xf fillId="2"/></cellStyleXfs><cellXfs><xf fillId="1"/></cellXfs>
            <dxfs><dxf><font><b/><color rgb="FFFF0000"/></font><fill><patternFill patternType="solid"/></fill>
              <border><bottom style="thick"/></border></dxf></dxfs>
            """);
        var strings = Document("sst", """
            <si><r><rPr><rFont val="微软雅黑"/><charset val="134"/><b/><i/><color theme="2"/><sz val="14"/><u/><scheme val="major"/></rPr><t>报告文本</t></r></si>
            """);

        var stats = new StylesheetRewriter().RewriteGlobalStyle(styles, strings);

        Assert.Equal(new StylesheetRewriteStats(1, 1, 1, 1), stats);
        var font = styles.Root!.Element(Ns + "fonts")!.Element(Ns + "font")!;
        AssertFont(font, "name");
        Assert.Equal(["b", "i", "strike", "u", "vertAlign", "sz", "color", "name"], font.Elements().Select(node => node.Name.LocalName));
        Assert.Equal("13", (string?)font.Element(Ns + "sz")?.Attribute("val"));
        var fills = styles.Root.Element(Ns + "fills")!;
        Assert.Equal(["none", "gray125"], fills.Elements(Ns + "fill")
            .Select(fill => (string?)fill.Element(Ns + "patternFill")?.Attribute("patternType")));
        Assert.Empty(fills.Descendants(Ns + "fgColor"));
        var border = styles.Root.Element(Ns + "borders")!.Element(Ns + "border")!;
        AssertThinBlack(border.Element(Ns + "left")!);
        AssertThinBlack(border.Element(Ns + "diagonal")!);
        Assert.Equal("1", (string?)border.Attribute("diagonalUp"));
        Assert.Equal("none", (string?)border.Element(Ns + "right")?.Attribute("style"));
        Assert.True(border.Element(Ns + "top")!.IsEmpty);
        Assert.Null(border.Element(Ns + "bottom"));
        Assert.All(styles.Descendants(Ns + "xf"), xf => Assert.Equal("0", (string?)xf.Attribute("fillId")));
        Assert.Equal("1", (string?)styles.Root.Element(Ns + "fonts")?.Attribute("count"));
        Assert.Equal("2", (string?)fills.Attribute("count"));
        Assert.Equal("1", (string?)styles.Root.Element(Ns + "borders")?.Attribute("count"));
        var differential = Assert.Single(styles.Descendants(Ns + "dxf"));
        Assert.Null(differential.Element(Ns + "fill"));
        AssertFont(differential.Element(Ns + "font")!, "name");
        AssertThinBlack(differential.Element(Ns + "border")!.Element(Ns + "bottom")!);
        var run = Assert.Single(strings.Descendants(Ns + "rPr"));
        AssertFont(run, "rFont");
        Assert.Equal(["rFont", "charset", "b", "i", "color", "sz", "u"], run.Elements().Select(node => node.Name.LocalName));
        Assert.Equal("报告文本", Assert.Single(strings.Descendants(Ns + "t")).Value);
    }

    [Fact]
    public void 富文本的未知扩展节点保留在标准属性之后()
    {
        XNamespace extension = "urn:test:rich-text";
        var styles = Document("styleSheet", "");
        var strings = Document("sst", $"""
            <si><r><rPr xmlns:ext="{extension}"><ext:first val="保留"/><b/><ext:second/><sz val="12"/></rPr><t>附表</t></r></si>
            """);

        new StylesheetRewriter().RewriteGlobalStyle(styles, strings);

        var properties = Assert.Single(strings.Descendants(Ns + "rPr"));
        Assert.Equal([Ns + "rFont", Ns + "b", Ns + "color", Ns + "sz", extension + "first", extension + "second"],
            properties.Elements().Select(node => node.Name));
        Assert.Equal("保留", (string?)properties.Element(extension + "first")?.Attribute("val"));
    }

    [Fact]
    public void 仅金额和百分比数值或公式换格式_跨表和重复运行均复用样式()
    {
        var styles = Document("styleSheet", """
            <numFmts count="99"><numFmt numFmtId="170" formatCode="yyyy-mm-dd"/><numFmt numFmtId="174" formatCode="0.0%"/></numFmts>
            <fonts/><cellStyleXfs><xf numFmtId="14"/></cellStyleXfs>
            <cellXfs count="99">
              <xf numFmtId="0" fontId="1" borderId="2"><alignment horizontal="left" vertical="center" wrapText="1" indent="2" shrinkToFit="0"/><protection locked="0"/></xf>
              <xf numFmtId="9"/><xf numFmtId="14"/><xf numFmtId="170"/><xf numFmtId="174"/><xf numFmtId="28"/>
              <xf numFmtId="0" xfId="0" applyNumberFormat="0"/>
            </cellXfs>
            """);
        const string rows = """
            <sheetData>
              <row r="1"><c r="A1"><v>2024</v></c></row>
              <row r="2">
                <c r="A2"><v>1500.5</v></c><c r="B2"><v>-30</v></c><c r="C2" s="1"><v>0.05</v></c>
                <c r="D2" s="2"><v>45292</v></c><c r="E2" s="3"><f>TODAY()</f></c>
                <c r="F2"><v>2024</v></c><c r="G2" t="inlineStr"><is><r><rPr><b/><sz val="11"/><scheme val="minor"/></rPr><t>123</t></r></is></c>
                <c r="H2" t="e"><v>#VALUE!</v></c><c r="I2" t="b"><v>1</v></c><c r="J2" s="0"/>
                <c r="K2" s="4"><v>0.1</v></c><c r="L2" s="5"><v>45292</v></c><c r="M2" s="6"><v>45292</v></c>
                <c r="N2" t="d"><v>2024-01-01</v></c>
              </row>
              <row r="3"><c r="A3"><f>SUM(A2:B2)</f></c><c r="B3" t="str"><f>TEXT(A2,"0")</f></c>
                <c r="C3" t="s"><v>0</v></c><c r="D3"><f>SUM(A2)</f><v>1500.5</v></c><c r="E3"><v/></c></row>
            </sheetData>
            """;
        var sheet = Document("worksheet", rows);
        var analysis = new ColumnAnalysisResult(default, 1, 1, new HashSet<int> { 6 }, new Dictionary<int, string>());
        var rewriter = new NumberFormatRewriter();
        var untouched = new[] { "A1", "D2", "E2", "F2", "G2", "H2", "I2", "J2", "L2", "M2", "N2", "B3", "C3", "E3" }
            .ToDictionary(cellAddress => cellAddress, cellAddress => (string?)Cell(sheet, cellAddress).Attribute("s"));

        Assert.Equal(6, rewriter.RewriteWorksheet(sheet, styles, analysis));
        var amounts = new[] { "A2", "B2", "A3", "D3" }.Select(address => StyleIndex(sheet, address)).Distinct();
        var amount = Assert.Single(amounts);
        var percentage = StyleIndex(sheet, "C2");
        Assert.Equal(percentage, StyleIndex(sheet, "K2"));
        Assert.All(untouched, pair => Assert.Equal(pair.Value, (string?)Cell(sheet, pair.Key).Attribute("s")));

        var xfs = styles.Root!.Element(Ns + "cellXfs")!;
        var amountStyle = xfs.Elements().ElementAt(amount);
        Assert.Equal("175", (string?)amountStyle.Attribute("numFmtId"));
        Assert.Equal("10", (string?)xfs.Elements().ElementAt(percentage).Attribute("numFmtId"));
        Assert.Equal("1", (string?)amountStyle.Attribute("applyNumberFormat"));
        Assert.Equal("1", (string?)amountStyle.Attribute("applyAlignment"));
        Assert.Equal("1", (string?)amountStyle.Attribute("fontId"));
        Assert.Equal("2", (string?)amountStyle.Attribute("borderId"));
        Assert.Equal(["alignment", "protection"], amountStyle.Elements().Select(node => node.Name.LocalName));
        var alignment = amountStyle.Element(Ns + "alignment")!;
        Assert.Equal(
            new Dictionary<string, string> { ["horizontal"] = "right", ["vertical"] = "center", ["wrapText"] = "1", ["indent"] = "2", ["shrinkToFit"] = "0" },
            alignment.Attributes().ToDictionary(attribute => attribute.Name.LocalName, attribute => attribute.Value));
        var numFmts = Assert.Single(styles.Root.Elements(Ns + "numFmts"));
        Assert.Equal("3", (string?)numFmts.Attribute("count"));
        Assert.Equal("#,##0.00;-#,##0.00", (string?)numFmts.Elements().Last().Attribute("formatCode"));
        Assert.Equal("9", (string?)xfs.Attribute("count"));
        AssertFont(Assert.Single(sheet.Descendants(Ns + "rPr")), "rFont");

        Assert.Equal(6, rewriter.RewriteWorksheet(Document("worksheet", rows), styles, analysis));
        rewriter.RewriteWorksheet(sheet, styles, analysis);
        Assert.Equal(9, xfs.Elements().Count());
        Assert.Equal(3, numFmts.Elements().Count());
    }

    [Theory]
    [InlineData("""<xf xfId="1"/>""")]
    [InlineData("""<xf xfId="1" applyAlignment="0"><alignment vertical="top"/><protection locked="0"/></xf>""")]
    public void 金额右对齐保留父样式的有效对齐属性(string childXml)
    {
        var styles = Document("styleSheet", $"""
            <cellStyleXfs><xf/><xf><alignment vertical="center" wrapText="1" indent="2"
              shrinkToFit="0" textRotation="15" readingOrder="2"/></xf></cellStyleXfs>
            <cellXfs><xf/>{childXml}</cellXfs>
            """);
        var sheet = Document("worksheet", """<sheetData><row r="1"><c r="A1" s="1"><v>1234</v></c></row></sheetData>""");
        var analysis = new ColumnAnalysisResult(default, 0, 0, new HashSet<int>(), new Dictionary<int, string>());

        Assert.Equal(1, new NumberFormatRewriter().RewriteWorksheet(sheet, styles, analysis));

        var xfs = styles.Root!.Element(Ns + "cellXfs")!;
        var clone = xfs.Elements().ElementAt(StyleIndex(sheet, "A1"));
        var parent = styles.Root.Element(Ns + "cellStyleXfs")!.Elements().Last().Element(Ns + "alignment")!;
        var alignment = Assert.Single(clone.Elements(Ns + "alignment"));
        Assert.Equal(alignment, clone.Elements().First());
        Assert.Equal("1", (string?)clone.Attribute("applyAlignment"));
        Assert.Equal("right", (string?)alignment.Attribute("horizontal"));
        Assert.Null(parent.Attribute("horizontal"));
        Assert.All(parent.Attributes(), attribute => Assert.Equal(attribute.Value, (string?)alignment.Attribute(attribute.Name)));
    }

    [Fact]
    public void 重复数字格式编号读取最后一条定义并继续排版()
    {
        var styles = Document("styleSheet", """
            <numFmts count="2"><numFmt numFmtId="170" formatCode="0.0%"/><numFmt numFmtId="170" formatCode="yyyy-mm-dd"/></numFmts>
            <cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="170"/></cellXfs>
            """);
        var sheet = Document("worksheet", """
            <sheetData><row r="1"><c r="A1" s="1"><v>45292</v></c><c r="B1"><v>3500.5</v></c></row></sheetData>
            """);

        Assert.Equal(1, new NumberFormatRewriter().RewriteWorksheet(sheet, styles,
            new ColumnAnalysisResult(default, 0, 0, new HashSet<int>(), new Dictionary<int, string>())));
        Assert.Equal(1, StyleIndex(sheet, "A1"));
        Assert.Equal(171, (int?)styles.Descendants(Ns + "xf").ElementAt(StyleIndex(sheet, "B1")).Attribute("numFmtId"));
    }

    [Fact]
    public void 缺少数字格式表时应在字体表之前创建()
    {
        var styles = Document("styleSheet", """<fonts/><cellXfs><xf><protection locked="1"/></xf></cellXfs>""");
        var sheet = Document("worksheet", """<sheetData><row><c><v>3.5</v></c></row></sheetData>""");

        Assert.Equal(1, new NumberFormatRewriter().RewriteWorksheet(sheet, styles,
            new ColumnAnalysisResult(default, 0, 0, new HashSet<int>(), new Dictionary<int, string>())));

        Assert.Equal(Ns + "numFmts", styles.Root!.Elements().First().Name);
        Assert.Equal(164, (int?)styles.Root.Element(Ns + "numFmts")?.Element(Ns + "numFmt")?.Attribute("numFmtId"));
        Assert.Equal(["alignment", "protection"], styles.Descendants(Ns + "xf").Last().Elements().Select(node => node.Name.LocalName));
    }

    [Fact]
    public void 带单位缩放的自定义数字格式保留原缩放语义并只统一右对齐()
    {
        var styles = Document("styleSheet", """
            <numFmts count="1"><numFmt numFmtId="166" formatCode="#,##0.00,"/></numFmts>
            <cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="166"/></cellXfs>
            """);
        var sheet = Document("worksheet", """
            <sheetData><row r="1"><c r="A1" s="1"><v>1234567.89</v></c></row></sheetData>
            """);
        var analysis = new ColumnAnalysisResult(default, 0, 0, new HashSet<int>(), new Dictionary<int, string>());

        Assert.Equal(1, new NumberFormatRewriter().RewriteWorksheet(sheet, styles, analysis));

        var xf = styles.Root!.Element(Ns + "cellXfs")!.Elements().ElementAt(StyleIndex(sheet, "A1"));
        Assert.Equal("166", (string?)xf.Attribute("numFmtId"));
        Assert.Equal("right", (string?)xf.Element(Ns + "alignment")?.Attribute("horizontal"));
        Assert.Contains(styles.Descendants(Ns + "numFmt"), format =>
            (string?)format.Attribute("numFmtId") == "166" && (string?)format.Attribute("formatCode") == "#,##0.00,");
    }

    [Fact]
    public void 条件格式差异样式只去除颜色并保留百分比日期与单位缩放语义()
    {
        var styles = Document("styleSheet", """
            <dxfs count="4">
              <dxf><font><color rgb="FFFF0000"/></font><numFmt numFmtId="200" formatCode="[Red]0.00%"/></dxf>
              <dxf><numFmt numFmtId="201" formatCode="[Blue]yyyy-mm-dd"/></dxf>
              <dxf><numFmt numFmtId="202" formatCode="[Green]#,##0.00,"/></dxf>
              <dxf><numFmt numFmtId="203" formatCode="[Blue]"/></dxf>
            </dxfs>
            """);

        new StylesheetRewriter().RewriteGlobalStyle(styles, null);

        var formats = styles.Descendants(Ns + "dxf").Select(dxf => dxf.Element(Ns + "numFmt")).ToArray();
        Assert.Equal("0.00%", (string?)formats[0]?.Attribute("formatCode"));
        Assert.Equal("yyyy-mm-dd", (string?)formats[1]?.Attribute("formatCode"));
        Assert.Equal("#,##0.00,", (string?)formats[2]?.Attribute("formatCode"));
        Assert.Null(formats[3]);
    }

    [Theory]
    [InlineData("&K05+000审计复核页眉", "&\"Times New Roman,Regular\"审计复核页眉")]
    [InlineData("&C&K05+000审计复核页眉", "&C&\"Times New Roman,Regular\"审计复核页眉")]
    [InlineData("&C&K04-025审计复核页眉", "&C&\"Times New Roman,Regular\"审计复核页眉")]
    [InlineData("&C&KFF0000审计复核页眉", "&C&\"Times New Roman,Regular\"审计复核页眉")]
    [InlineData("&C&&K05+000字面量", "&C&\"Times New Roman,Regular\"&&K05+000字面量")]
    public void 页眉页脚颜色控制码应完整剥离且保留双写与号(string text, string expected)
    {
        Assert.Equal(expected, PrintLayoutRewriter.CleanHeaderFooterText(text));
    }

    [Fact]
    public void 保留原格式的千元缩放和日期列也按实际显示长度记录列宽()
    {
        var styles = Document("styleSheet", """
            <numFmts count="2"><numFmt numFmtId="190" formatCode="#,##0.00,"/><numFmt numFmtId="191" formatCode="yyyy-mm-dd"/></numFmts>
            <fonts count="2"><font><sz val="10"/><name val="宋体"/></font><font><sz val="12"/><name val="宋体"/></font></fonts>
            <cellXfs count="3"><xf numFmtId="0" fontId="0"/>
              <xf numFmtId="190" fontId="1" applyNumberFormat="1"/><xf numFmtId="191" fontId="1" applyNumberFormat="1"/></cellXfs>
            """);
        var sheet = Document("worksheet", """
            <sheetData>
              <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额（千元）</v></c><c r="C1" t="str"><v>日期</v></c></row>
              <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="1"><v>1234567.89</v></c><c r="C2" s="2"><v>45292</v></c></row>
            </sheetData>
            """);
        var analysis = new ColumnAnalysisResult(new SheetBounds(1, 2, 1, 3, false), 1, 1,
            new HashSet<int>(), new Dictionary<int, string>());
        var widths = new Dictionary<int, double>();

        new NumberFormatRewriter().RewriteWorksheet(sheet, styles, analysis, widths);

        Assert.True(widths[2] >= 12.5, $"千元缩放列宽不足：{widths.GetValueOrDefault(2)}");
        Assert.True(widths[3] >= 14.5, $"日期列宽不足：{widths.GetValueOrDefault(3)}");
    }

    [Fact]
    public void 保留原格式的四位小数千元后缀和十二磅日期按真实显示宽度拓宽()
    {
        var styles = Document("styleSheet", """
            <numFmts count="2"><numFmt numFmtId="190" formatCode="#,##0.0000,&quot;千元&quot;"/>
              <numFmt numFmtId="191" formatCode="yyyy-mm-dd"/></numFmts>
            <fonts count="2"><font><sz val="10"/><name val="宋体"/></font><font><sz val="12"/><name val="宋体"/></font></fonts>
            <cellXfs count="3"><xf numFmtId="0" fontId="0"/>
              <xf numFmtId="190" fontId="1" applyNumberFormat="1"/><xf numFmtId="191" fontId="1" applyNumberFormat="1"/></cellXfs>
            """);
        var sheet = Document("worksheet", """
            <sheetData>
              <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额（千元）</v></c><c r="C1" t="str"><v>日期</v></c></row>
              <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="1"><v>1234567.89</v></c><c r="C2" s="2"><v>45292</v></c></row>
            </sheetData>
            """);
        var analysis = new ColumnAnalysisResult(new SheetBounds(1, 2, 1, 3, false), 1, 1,
            new HashSet<int>(), new Dictionary<int, string>());
        var widths = new Dictionary<int, double>();

        new NumberFormatRewriter().RecordPreservedWidths(sheet, styles, analysis, widths);

        Assert.True(widths[2] >= 19, $"四位小数千元列宽不足：{widths.GetValueOrDefault(2)}");
        Assert.True(widths[3] >= 14.5, $"十二磅日期列宽不足：{widths.GetValueOrDefault(3)}");
    }

    [Fact]
    public void 受保护工作簿表前窄列十二磅日期也按显示宽度记录列宽()
    {
        var styles = Document("styleSheet", """
            <numFmts count="1"><numFmt numFmtId="191" formatCode="yyyy-mm-dd"/></numFmts>
            <fonts count="2"><font><sz val="10"/><name val="宋体"/></font><font><sz val="12"/><name val="宋体"/></font></fonts>
            <cellXfs count="2"><xf numFmtId="0" fontId="0"/>
              <xf numFmtId="191" fontId="1" applyNumberFormat="1"/></cellXfs>
            """);
        var sheet = Document("worksheet", """
            <sheetData>
              <row r="1"><c r="A1" t="str"><v>编制日期</v></c><c r="B1" s="1"><v>45292</v></c></row>
              <row r="2"><c r="A2" t="str"><v>项目</v></c><c r="B2" t="str"><v>日期</v></c></row>
              <row r="3"><c r="A3" t="str"><v>甲</v></c></row>
            </sheetData>
            """);
        var analysis = new ColumnAnalysisResult(new SheetBounds(1, 3, 1, 2, false), 2, 2,
            new HashSet<int>(), new Dictionary<int, string>());
        var widths = new Dictionary<int, double>();

        new NumberFormatRewriter().RecordPreservedWidths(sheet, styles, analysis, widths);

        Assert.True(widths.GetValueOrDefault(2) >= 14.5, $"表前日期列宽不足：{widths.GetValueOrDefault(2)}");
    }

    private static void AssertFont(XElement font, string name)
    {
        Assert.Equal("Times New Roman", (string?)font.Element(Ns + name)?.Attribute("val"));
        Assert.Equal(new XAttribute("rgb", "FF000000").ToString(), Assert.Single(font.Element(Ns + "color")!.Attributes()).ToString());
        Assert.Null(font.Element(Ns + "scheme"));
    }

    private static void AssertThinBlack(XElement edge)
    {
        Assert.Equal("thin", (string?)edge.Attribute("style"));
        Assert.Equal("FF000000", (string?)edge.Element(Ns + "color")?.Attribute("rgb"));
    }

    private static XDocument Document(string root, string content) =>
        XDocument.Parse($"<{root} xmlns=\"{Ns}\">{content}</{root}>", LoadOptions.PreserveWhitespace);

    private static XElement Cell(XDocument sheet, string address) =>
        sheet.Descendants(Ns + "c").Single(cell => (string?)cell.Attribute("r") == address);

    private static int StyleIndex(XDocument sheet, string address) => (int)Cell(sheet, address).Attribute("s")!;
}
