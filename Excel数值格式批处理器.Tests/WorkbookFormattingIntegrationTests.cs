using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using Excel数值格式批处理器.Core;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Tests;

public sealed class WorkbookFormattingIntegrationTests : IDisposable
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private static readonly XNamespace Drawing = OpenXmlPackageHelper.DrawingNs;
    private static readonly XNamespace Rel = OpenXmlPackageHelper.RelNs;
    private static readonly XNamespace PackageRel = OpenXmlPackageHelper.PackageRelNs;
    private const ProcessingMode FullMode = ProcessingMode.NumberFormat | ProcessingMode.BorderUniform;
    private const string Workbook = "xl/workbook.xml";
    private const string Styles = "xl/styles.xml";
    private const string Shared = "xl/sharedStrings.xml";
    private const string NarrowSheet = "xl/worksheets/sheet1.xml";
    private const string WideSheet = "xl/worksheets/sheet2.xml";
    private const string HiddenSheet = "xl/worksheets/sheet3.xml";
    private const string Theme = "xl/theme/theme1.xml";

    private readonly string directory = Directory.CreateTempSubdirectory("Excel排版测试-").FullName;

    [Fact]
    public void 多表排版后保全业务数据并按宽窄分别打印()
    {
        var source = MakeWorkbook();
        var output = Path.Combine(directory, "出报告.xlsx");
        var originalHash = SHA256.HashData(File.ReadAllBytes(source));

        var result = new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        Assert.Equal(3, result.SheetCount);
        Assert.True(result.FormattedCellCount > 0);
        Assert.True(result.BorderTouchedCount > 0);
        Assert.Equal(originalHash, SHA256.HashData(File.ReadAllBytes(source)));
        new WorkbookIntegrityValidator().Validate(source, output);
        Assert.Empty(TemporaryFiles());

        using var original = ZipFile.OpenRead(source);
        using var finished = ZipFile.OpenRead(output);
        var theme = Read(finished, Theme);
        Assert.All(theme.Descendants(Drawing + "latin"), node => Assert.Equal("Times New Roman", Attr(node, "typeface")));
        Assert.All(theme.Descendants(Drawing + "ea"), node => Assert.Equal("宋体", Attr(node, "typeface")));
        var styles = Read(finished, Styles);
        Assert.Equal(["none", "gray125"], styles.Descendants(Ns + "patternFill").Select(fill => Attr(fill, "patternType")));
        Assert.All(styles.Descendants(Ns + "xf"), xf => Assert.Equal("0", Attr(xf, "fillId")));
        Assert.All(styles.Descendants(Ns + "fonts").Elements(Ns + "font"), font =>
        {
            Assert.Equal("Times New Roman", Attr(font.Element(Ns + "name")!, "val"));
            Assert.Equal("FF000000", Attr(font.Element(Ns + "color")!, "rgb"));
        });
        var border = styles.Descendants(Ns + "bottom").Single(node => node.Attribute("style") is not null);
        Assert.Equal("thin", Attr(border, "style"));
        Assert.Equal("FF000000", Attr(border.Element(Ns + "color")!, "rgb"));

        var narrow = Read(finished, NarrowSheet);
        Assert.Equal("0", Attr(Cell(narrow, "A4"), "s"));
        Assert.Equal("0", Attr(Cell(narrow, "B4"), "s"));
        Assert.Equal("14", CellFormat(narrow, styles, "C4").Format);
        Assert.Equal(("10", "right"), CellFormat(narrow, styles, "D4"));
        var currency = Assert.Single(styles.Descendants(Ns + "numFmt"));
        Assert.Equal("#,##0.00;-#,##0.00", Attr(currency, "formatCode"));
        Assert.Equal((Attr(currency, "numFmtId"), "right"), CellFormat(narrow, styles, "E4"));
        Assert.Equal("0", Cell(narrow, "E5").Element(Ns + "v")!.Value);
        Assert.Equal("SUM(E4:E6)", Cell(narrow, "E7").Element(Ns + "f")!.Value);
        CheckPrintSettings(narrow, "portrait");
        var view = narrow.Descendants(Ns + "sheetView").Single();
        Assert.Equal("1", Attr(view, "tabSelected"));
        Assert.Contains(view.Elements(), child => child.Name == Ns + "pane");
        Assert.Contains(view.Elements(), child => child.Name == Ns + "selection");
        Assert.Equal(ExcelFormattingRules.DefaultFooterText, narrow.Descendants(Ns + "oddFooter").Single().Value);

        var wide = Read(finished, WideSheet);
        CheckPrintSettings(wide, "landscape");
        Assert.Empty(wide.Descendants(Ns + "colBreaks"));
        Assert.Equal("&C&\"Times New Roman,Regular\"自定义页脚", wide.Descendants(Ns + "oddFooter").Single().Value);
        Assert.Equal(ExcelFormattingRules.DefaultFooterText, wide.Descendants(Ns + "evenFooter").Single().Value);
        Assert.Equal(["oddHeader", "oddFooter", "evenHeader", "evenFooter"], wide.Descendants(Ns + "headerFooter").Single().Elements()
            .Select(element => element.Name.LocalName));
        var hidden = Read(finished, HiddenSheet);
        Assert.Equal("0", Attr(Assert.Single(hidden.Descendants(Ns + "sheetView")), "showZeros"));
        hidden.Root!.Element(Ns + "sheetViews")!.Remove();
        Assert.True(XNode.DeepEquals(Read(original, HiddenSheet), hidden));

        var names = Read(finished, Workbook).Descendants(Ns + "definedName").ToArray();
        Assert.Equal("'窄表'!$A$1:$E$7", FindName(names, "0", "_xlnm.Print_Area").Value);
        Assert.Equal("'窄表'!$1:$3", FindName(names, "0", "_xlnm.Print_Titles").Value);
        Assert.Equal("'宽表'!$A$2:$N$2", FindName(names, "1", "_xlnm.Print_Area").Value);
        Assert.Equal("'内部'!$1:$1", FindName(names, "2", "_xlnm.Print_Titles").Value);
        Assert.DoesNotContain(names, name => Attr(name, "localSheetId") == "2" && Attr(name, "name") == "_xlnm.Print_Area");
    }

    [Fact]
    public void 数字年份作为表头保持原格式并生成重复打印行()
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>序号</v></c><c r="B1" t="str"><v>项目</v></c>
                    <c r="C1" t="str"><v>行次</v></c><c r="D1"><v>2024</v></c><c r="E1"><v>2025</v></c></row>
                  <row r="3"><c r="A3"><v>1</v></c><c r="C3"><v>10</v></c><c r="D3"><v>1000</v></c><c r="E3"><v>2000</v></c></row>
                  <row r="4"><c r="A4"><v>2</v></c><c r="C4"><v>20</v></c><c r="D4"><v>3000</v></c></row>
                  <row r="5"><c r="A5"><v>3</v></c><c r="C5"><v>30</v></c><c r="D5"><v>4000</v></c></row>
                </sheetData>
                """));
            Write(archive, WideSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>行次</v></c><c r="C1" t="str"><v>各年度支出</v></c></row>
                  <row r="2"><c r="C2"><v>2023</v></c><c r="D2"><v>2024</v></c><c r="E2"><v>2025</v></c></row>
                  <row r="3"><c r="C3"><v>1000</v></c><c r="D3"><v>2000</v></c><c r="E3"><v>3000</v></c></row>
                </sheetData><mergeCells count="1"><mergeCell ref="C1:E1"/></mergeCells>
                """));
        }

        var output = Path.Combine(directory, "数字表头.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var finished = ZipFile.OpenRead(output);
        var narrow = Read(finished, NarrowSheet);
        var wide = Read(finished, WideSheet);
        var styles = Read(finished, Styles);
        var amount = Assert.Single(styles.Descendants(Ns + "numFmt"));
        Assert.Equal("#,##0.00;-#,##0.00", Attr(amount, "formatCode"));
        var amountStyle = (Attr(amount, "numFmtId"), "right");
        Assert.Equal("2024", Cell(narrow, "D1").Element(Ns + "v")!.Value);
        Assert.Equal("2025", Cell(narrow, "E1").Element(Ns + "v")!.Value);
        Assert.All(new[] { "D1", "E1", "A3", "A4", "A5", "C3", "C4", "C5" },
            address => Assert.Null(Attr(Cell(narrow, address), "s")));
        Assert.All(new[] { "D3", "E3", "D4", "D5" }, address => Assert.Equal(amountStyle, CellFormat(narrow, styles, address)));
        Assert.All(new[] { "C2", "D2", "E2" }, address => Assert.Null(Attr(Cell(wide, address), "s")));
        Assert.All(new[] { "C3", "D3", "E3" }, address => Assert.Equal(amountStyle, CellFormat(wide, styles, address)));
        var names = Read(finished, Workbook).Descendants(Ns + "definedName");
        Assert.Equal("'窄表'!$1:$1", FindName(names, "0", "_xlnm.Print_Titles").Value);
        Assert.DoesNotContain(names, name => Attr(name, "localSheetId") == "1" && Attr(name, "name") == "_xlnm.Print_Titles");
    }

    [Fact]
    public void 无表头的小整数和年份数据按金额排版且不生成重复打印行()
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData><row r="1">
                  <c r="A1" t="str"><v>财务部</v></c><c r="B1" t="str"><v>张三</v></c>
                  <c r="C1"><v>12</v></c><c r="D1"><v>2024</v></c>
                </row></sheetData>
                """));
        }

        var output = Path.Combine(directory, "无表头.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var finished = ZipFile.OpenRead(output);
        var names = Read(finished, Workbook).Descendants(Ns + "definedName");
        Assert.DoesNotContain(names, name => Attr(name, "localSheetId") == "0" && Attr(name, "name") == "_xlnm.Print_Titles");
        var sheet = Read(finished, NarrowSheet);
        var styles = Read(finished, Styles);
        var amount = Assert.Single(styles.Descendants(Ns + "numFmt"));
        Assert.Equal("#,##0.00;-#,##0.00", Attr(amount, "formatCode"));
        Assert.All(new[] { "C1", "D1" }, address => Assert.Equal((Attr(amount, "numFmtId"), "right"), CellFormat(sheet, styles, address)));
    }

    [Theory]
    [InlineData("审核金额", true, 12, 8, 30, 1)]
    [InlineData("审核金额", false, 12, 8, 30, 1)]
    [InlineData("分栏", false, 1, 2, 3, 2)]
    public void 合并标题下只有连续栏次号行保留原格式并重复打印(
        string group, bool hasItemName, int first, int second, int third, int headerEnd)
    {
        var source = MakeWorkbook();
        var itemCell = hasItemName ? """<c r="A2" t="str"><v>材料</v></c>""" : "";
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>{group}</v></c></row>
                  <row r="2">{itemCell}<c r="B2"><v>{first}</v></c><c r="C2"><v>{second}</v></c><c r="D2"><v>{third}</v></c></row>
                  <row r="3"><c r="B3"><v>1000</v></c><c r="C3"><v>2000</v></c><c r="D3"><v>3000</v></c></row>
                </sheetData><mergeCells count="1"><mergeCell ref="B1:D1"/></mergeCells>
                """));
        }

        var output = Path.Combine(directory, "合并标题.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var finished = ZipFile.OpenRead(output);
        var names = Read(finished, Workbook).Descendants(Ns + "definedName");
        Assert.Equal($"'窄表'!$1:${headerEnd}", FindName(names, "0", "_xlnm.Print_Titles").Value);
        var sheet = Read(finished, NarrowSheet);
        var styles = Read(finished, Styles);
        var amount = Assert.Single(styles.Descendants(Ns + "numFmt"));
        Assert.Equal("#,##0.00;-#,##0.00", Attr(amount, "formatCode"));
        var amountStyle = (Attr(amount, "numFmtId"), "right");
        (string? Format, string? Alignment) secondRowStyle = headerEnd == 2 ? ("0", null) : amountStyle;
        Assert.All(new[] { "B2", "C2", "D2" }, address => Assert.Equal(secondRowStyle, CellFormat(sheet, styles, address)));
        Assert.All(new[] { "B3", "C3", "D3" }, address => Assert.Equal(amountStyle, CellFormat(sheet, styles, address)));
    }

    [Fact]
    public void 新打印节点按规范顺序插入且补齐空白页脚()
    {
        var sheet = Document("worksheet", """
            <sheetPr><outlinePr summaryBelow="0"/></sheetPr><dimension ref="A1"/><sheetData/>
            <pageSetup scale="85" paperWidth="200mm" paperHeight="300mm"/><headerFooter differentOddEven="1">
              <oddHeader>&amp;L原标题</oddHeader><evenHeader>&amp;L偶数页</evenHeader><firstFooter>&amp;L首页</firstFooter>
            </headerFooter><rowBreaks/><colBreaks/><extLst/>
            """);
        var rewriter = new PrintLayoutRewriter();
        var plan = new A4PagePlan(PageOrientation.Landscape, 1, 0, 820, 850, .62, "'表'!$A$1", "'表'!$1:$1");

        rewriter.RewriteWorksheet(sheet, plan);

        Assert.Equal(["sheetPr", "dimension", "sheetViews", "sheetData", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "extLst"],
            sheet.Root!.Elements().Select(node => node.Name.LocalName));
        Assert.Equal(["outlinePr", "pageSetUpPr"], sheet.Root.Element(Ns + "sheetPr")!.Elements().Select(node => node.Name.LocalName));
        CheckPrintSettings(sheet, "landscape");
        Assert.Equal("0", Attr(sheet.Root.Element(Ns + "pageSetup")!, "fitToHeight"));
        Assert.Equal("0", Attr(sheet.Descendants(Ns + "sheetView").Single(), "workbookViewId"));
        Assert.Equal(["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstFooter"],
            sheet.Root.Element(Ns + "headerFooter")!.Elements().Select(node => node.Name.LocalName));
        Assert.Equal(ExcelFormattingRules.DefaultFooterText, sheet.Descendants(Ns + "oddFooter").Single().Value);
        Assert.Equal(ExcelFormattingRules.DefaultFooterText, sheet.Descendants(Ns + "evenFooter").Single().Value);
        Assert.Equal("&L&\"Times New Roman,Regular\"首页", sheet.Descendants(Ns + "firstFooter").Single().Value);

        var book = Document("workbook", "<sheets/><calcPr/>");
        rewriter.EnsureDefinedNames(book, 1, plan);
        rewriter.EnsureDefinedNames(book, 1, plan with { PrintAreaFormula = "'表'!$B$2" });
        Assert.Equal(["sheets", "definedNames", "calcPr"], book.Root!.Elements().Select(node => node.Name.LocalName));
        var names = book.Descendants(Ns + "definedName").ToArray();
        Assert.Equal(2, names.Length);
        Assert.Equal(plan.PrintAreaFormula, FindName(names, "1", "_xlnm.Print_Area").Value);
    }

    [Theory]
    [InlineData("differentFirst", "firstFooter", "")]
    [InlineData("differentOddEven", "evenFooter", null)]
    public void 保留已启用的首页或偶数页页脚并补齐其余启用页空页脚(string flag, string footer, string? oddFooter)
    {
        var sheet = Document("worksheet", $"""
            <sheetData/><headerFooter {flag}="1">
              {(oddFooter is null ? "" : $"<oddFooter>{oddFooter}</oddFooter>")}<{footer}>&amp;L原页脚</{footer}>
            </headerFooter>
            """);
        var plan = new A4PagePlan(PageOrientation.Portrait, 1, 1, 80, 80, 1, null, null);

        new PrintLayoutRewriter().RewriteWorksheet(sheet, plan);

        Assert.Equal("&L&\"Times New Roman,Regular\"原页脚", sheet.Descendants(Ns + footer).Single().Value);
        Assert.Equal(ExcelFormattingRules.DefaultFooterText, sheet.Descendants(Ns + "oddFooter").Single().Value);
    }

    [Fact]
    public void 启用首页和奇偶页差异且页脚全空时_三类页脚全部补齐页码()
    {
        var sheet = Document("worksheet", """
            <sheetData/><headerFooter differentFirst="1" differentOddEven="1"><firstHeader>&amp;C首页标题</firstHeader></headerFooter>
            """);
        var plan = new A4PagePlan(PageOrientation.Portrait, 1, 0, 80, 2000, 1, null, null);

        new PrintLayoutRewriter().RewriteWorksheet(sheet, plan);

        Assert.Equal(ExcelFormattingRules.DefaultFooterText, sheet.Descendants(Ns + "oddFooter").Single().Value);
        Assert.Equal(ExcelFormattingRules.DefaultFooterText, sheet.Descendants(Ns + "evenFooter").Single().Value);
        Assert.Equal(ExcelFormattingRules.DefaultFooterText, sheet.Descendants(Ns + "firstFooter").Single().Value);
    }

    [Fact]
    public void 兼容分支内的视图节点时安全跳过且绝不生成损坏成品()
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, XDocument.Parse($"""
                <worksheet xmlns="{Ns}" xmlns:mc="{OpenXmlPackageHelper.MarkupCompatibilityNs}" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">
                  <mc:AlternateContent>
                    <mc:Choice Requires="x14ac"><sheetViews><sheetView workbookViewId="0" showZeros="1"/></sheetViews></mc:Choice>
                    <mc:Fallback><sheetViews><sheetView workbookViewId="0" showZeros="1"/></sheetViews></mc:Fallback>
                  </mc:AlternateContent>
                  <sheetData>
                    <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                    <row r="2"><c r="A2" t="str"><v>办公</v></c><c r="B2"><v>100</v></c></row>
                  </sheetData>
                </worksheet>
                """));
        }

        var output = Path.Combine(directory, "mc_skip.xlsx");
        var exception = Assert.Throws<UnsupportedWorkbookStructureException>(() =>
            new ExcelWorkbookFormatter().FormatFile(source, output, FullMode));

        Assert.Equal(OpenXmlPackageHelper.UnsupportedCoreAlternateContentMessage, exception.Message);
        Assert.False(File.Exists(output));
        Assert.Empty(TemporaryFiles());
    }

    [Fact]
    public void 门禁仍拦截根节点与兼容分支同时出现重复单例结构()
    {
        var source = MakeWorkbook(fileName: "dup_singleton_src.xlsx");
        var candidate = Path.Combine(directory, "dup_singleton.xlsx");
        File.Copy(source, candidate);
        using (var archive = ZipFile.Open(candidate, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "bookViews")!.AddAfterSelf(new XElement(Ns + "bookViews"));
            Write(archive, Workbook, book);
        }

        var ex = Assert.Throws<InvalidOperationException>(() => new WorkbookIntegrityValidator().Validate(source, candidate));
        Assert.Contains("重复的结构节点", ex.Message);
    }

    [Fact]
    public void 兼容分支包装页面设置时安全跳过且绝不生成成品()
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, XDocument.Parse($"""
                <worksheet xmlns="{Ns}" xmlns:mc="{OpenXmlPackageHelper.MarkupCompatibilityNs}" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">
                  <sheetData>
                    <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                    <row r="2"><c r="A2" t="str"><v>办公</v></c><c r="B2"><v>100</v></c></row>
                  </sheetData>
                  <mc:AlternateContent>
                    <mc:Choice Requires="x14ac"><pageSetup paperSize="9" orientation="portrait"/></mc:Choice>
                    <mc:Fallback><pageSetup paperSize="9" orientation="portrait"/></mc:Fallback>
                  </mc:AlternateContent>
                </worksheet>
                """));
        }

        var output = Path.Combine(directory, "mc_pagesetup.xlsx");
        var exception = Assert.Throws<UnsupportedWorkbookStructureException>(() =>
            new ExcelWorkbookFormatter().FormatFile(source, output, FullMode));

        Assert.Contains("核心结构位于特殊兼容分支", exception.Message);
        Assert.False(File.Exists(output));
        Assert.Empty(TemporaryFiles());
    }

    [Fact]
    public void 普通扩展分支内的数据条和条件格式不被误杀()
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, XDocument.Parse($"""
                <worksheet xmlns="{Ns}" xmlns:mc="{OpenXmlPackageHelper.MarkupCompatibilityNs}"
                  xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
                  xmlns:ext="http://schemas.microsoft.com/office/excel/2006/main">
                  <sheetData>
                    <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                    <row r="2"><c r="A2" t="str"><v>办公</v></c><c r="B2"><v>100</v></c></row>
                  </sheetData>
                  <extLst>
                    <ext:ext uri="78C0D931-6437-407d-A8EE-F0AAD7539E65">
                      <mc:AlternateContent>
                        <mc:Choice Requires="x14">
                          <x14:conditionalFormattings>
                            <x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
                              <x14:cfRule type="dataBar" id="11111111-1111-1111-1111-111111111111">
                                <x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/></x14:dataBar>
                              </x14:cfRule>
                              <xm:sqref>B2</xm:sqref>
                            </x14:conditionalFormatting>
                          </x14:conditionalFormattings>
                        </mc:Choice>
                        <mc:Fallback/>
                      </mc:AlternateContent>
                    </ext:ext>
                  </extLst>
                </worksheet>
                """));
        }

        var output = Path.Combine(directory, "ext_data_bar.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        Assert.True(File.Exists(output));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 条件格式数字红字规则被清除且单文件被独占锁定时批次继续处理其余文件()
    {
        var source = MakeWorkbook(fileName: "dxf_numfmt.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            var dxfs = styles.Root!.Element(Ns + "dxfs");
            if (dxfs is null)
            {
                dxfs = new XElement(Ns + "dxfs", new XAttribute("count", 1), new XElement(Ns + "dxf"));
                styles.Root.Add(dxfs);
            }
            dxfs.Elements(Ns + "dxf").First().Add(new XElement(Ns + "numFmt",
                new XAttribute("numFmtId", 0), new XAttribute("formatCode", "[Red]0\"元\"")));
            Write(archive, Styles, styles);
        }

        var locked = MakeWorkbook(fileName: "locked.xlsx");
        var outDir = Path.Combine(directory, "batch_out");
        var goodOut = Path.Combine(outDir, "dxf_numfmt.xlsx");
        var lockedOut = Path.Combine(outDir, "locked.xlsx");
        using var exclusiveLock = File.Open(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None);

        var summary = new ExcelWorkbookFormatter().RunBatch(
            [new(locked, lockedOut), new(source, goodOut)],
            FullMode);

        Assert.Equal(1, summary.SuccessCount);
        Assert.Equal(1, summary.FailureCount);
        Assert.True(File.Exists(goodOut));
        using var zip = ZipFile.OpenRead(goodOut);
        var dxfNumFmt = Assert.Single(Read(zip, Styles).Descendants(Ns + "dxf").Elements(Ns + "numFmt"));
        Assert.Equal("0\"元\"", Attr(dxfNumFmt, "formatCode"));
    }

    [Fact]
    public void 目标输出文件已存在时_FormatFile拒绝覆盖并保留原内容()
    {
        var source = MakeWorkbook(fileName: "src_no_overwrite.xlsx");
        var existingTarget = Path.Combine(directory, "已复核成品.xlsx");
        File.WriteAllBytes(existingTarget, [9, 9, 9, 9]);

        var ex = Assert.Throws<InvalidOperationException>(() => new ExcelWorkbookFormatter().FormatFile(
            source, existingTarget, FullMode));

        Assert.Contains("已存在", ex.Message);
        Assert.Equal(new byte[] { 9, 9, 9, 9 }, File.ReadAllBytes(existingTarget));
    }

    [Fact]
    public void 文字百分号不放大100倍_色阶带状表与隐藏表富文本均清色()
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            var numFmts = styles.Root!.Element(Ns + "numFmts") ?? new XElement(Ns + "numFmts");
            if (numFmts.Parent is null) styles.Root.AddFirst(numFmts);
            numFmts.Add(new XElement(Ns + "numFmt", new XAttribute("numFmtId", 170), new XAttribute("formatCode", "0.00\"%\"")));
            numFmts.SetAttributeValue("count", numFmts.Elements().Count());
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var litPctIndex = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 170), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);

            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>利润率</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>产品A</v></c><c r="B2" s="{litPctIndex}"><v>12.35</v></c></row>
                </sheetData>
                <conditionalFormatting sqref="B2"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>
                """));

            Write(archive, HiddenSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="inlineStr"><is><r><rPr><rFont val="Arial"/><color rgb="FFFF0000"/></rPr><t>隐藏红字</t></r></is></c></row>
                </sheetData>
                """));

            Write(archive, "xl/tables/table1.xml", Document("table", """
                <tableStyleInfo name="TableStyleMedium9" showFirstColumn="1" showLastColumn="1" showRowStripes="1" showColumnStripes="1"/>
                """));
        }

        var output = Path.Combine(directory, "ratio_and_clean.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, ProcessingMode.NumberFormat | ProcessingMode.BorderUniform);

        using var zip = ZipFile.OpenRead(output);
        var narrow = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        Assert.Equal(("170", "right"), CellFormat(narrow, stylesOut, "B2"));
        Assert.Empty(narrow.Descendants(Ns + "conditionalFormatting"));

        var tableOut = Read(zip, "xl/tables/table1.xml").Root!.Element(Ns + "tableStyleInfo")!;
        Assert.Null(tableOut.Attribute("name"));
        Assert.Equal("0", Attr(tableOut, "showRowStripes"));

        var hiddenRpr = Read(zip, HiddenSheet).Descendants(Ns + "rPr").Single();
        Assert.Equal("Times New Roman", Attr(hiddenRpr.Element(Ns + "rFont")!, "val"));
        Assert.Equal("FF000000", Attr(hiddenRpr.Element(Ns + "color")!, "rgb"));
    }

    [Fact]
    public void 样式压缩避免超限且门禁拦截超过65490样式上限的工作簿()
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            var xfs = styles.Root!.Element(Ns + "cellXfs")!;
            var baseCount = xfs.Elements().Count();
            var rows = new System.Text.StringBuilder("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>项目</v></c><c r=\"B1\" t=\"str\"><v>金额</v></c></row>");
            for (var i = 0; i < 600; i++)
            {
                var idx = baseCount + i;
                xfs.Add(new XElement(Ns + "xf",
                    new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0),
                    new XAttribute("applyAlignment", 1),
                    new XElement(Ns + "alignment", new XAttribute("indent", i % 15), new XAttribute("textRotation", i % 90))));
                rows.Append($"<row r=\"{i + 2}\"><c r=\"A{i + 2}\" t=\"str\"><v>行{i}</v></c><c r=\"B{i + 2}\" s=\"{idx}\"><v>{i + 10.5}</v></c></row>");
            }
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"<sheetData>{rows}</sheetData>"));
        }

        var output = Path.Combine(directory, "compacted.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, ProcessingMode.NumberFormat | ProcessingMode.BorderUniform);

        using (var zip = ZipFile.OpenRead(output))
        {
            var finalXfCount = Read(zip, Styles).Root!.Element(Ns + "cellXfs")!.Elements().Count();
            Assert.True(finalXfCount <= 620, $"压缩后样式数不应翻倍膨胀，实际：{finalXfCount}");
        }

        var overflow = Path.Combine(directory, "overflow.xlsx");
        File.Copy(output, overflow);
        using (var archive = ZipFile.Open(overflow, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            var xfs = styles.Root!.Element(Ns + "cellXfs")!;
            var need = WorkbookIntegrityValidator.MaxExcelCellFormats + 1 - xfs.Elements().Count();
            for (var i = 0; i < need; i++)
            {
                xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0)));
            }
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
        }

        var ex = Assert.Throws<InvalidOperationException>(() => new WorkbookIntegrityValidator().Validate(source, overflow));
        Assert.Contains("超过 Excel 上限", ex.Message);
    }

    [Fact]
    public void 兼容缺少样式部件的工作簿并清晰提示StrictOpenXml格式()
    {
        var noStyles = MakeWorkbook();
        using (var archive = ZipFile.Open(noStyles, ZipArchiveMode.Update))
        {
            archive.GetEntry(Styles)!.Delete();
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>测试</v></c><c r="B2"><v>888</v></c></row>
                </sheetData>
                """));
            Write(archive, WideSheet, Document("worksheet", "<sheetData/>"));
            Write(archive, HiddenSheet, Document("worksheet", "<sheetData/>"));
            var rels = Read(archive, "xl/_rels/workbook.xml.rels");
            rels.Descendants(PackageRel + "Relationship").Where(r => Attr(r, "Target") == "styles.xml").Remove();
            Write(archive, "xl/_rels/workbook.xml.rels", rels);
        }

        var noStylesOut = Path.Combine(directory, "no_styles_out.xlsx");
        var res = new ExcelWorkbookFormatter().FormatFile(noStyles, noStylesOut, ProcessingMode.NumberFormat | ProcessingMode.BorderUniform);
        Assert.Equal(1, res.FormattedCellCount);

        var strictPath = MakeWorkbook(fileName: "strict.xlsx");
        using (var archive = ZipFile.Open(strictPath, ZipArchiveMode.Update))
        {
            Write(archive, Workbook, XDocument.Parse($"""<workbook xmlns="{OpenXmlPackageHelper.StrictSpreadsheetNs}"><sheets/></workbook>"""));
        }

        var ex = Assert.Throws<InvalidDataException>(() => new ExcelWorkbookFormatter().FormatFile(
            strictPath, Path.Combine(directory, "strict_out.xlsx"), ProcessingMode.NumberFormat | ProcessingMode.BorderUniform));
        Assert.Contains("Strict Open XML", ex.Message);
    }

    [Fact]
    public void 目录联结指向另一源表时_RunBatch拒绝启动且不破坏任何源表()
    {
        var rootA = Directory.CreateDirectory(Path.Combine(directory, "srcRoot")).FullName;
        var sub = Directory.CreateDirectory(Path.Combine(rootA, "sub")).FullName;
        var file1 = Path.Combine(rootA, "A.xlsx");
        var file2 = Path.Combine(sub, "A.xlsx");
        var sample = MakeWorkbook(fileName: "junction_seed.xlsx");
        File.Copy(sample, file1);
        File.Copy(sample, file2);
        var hashBefore = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(file2)));

        var junction = Path.Combine(directory, "outJunction");
        var psi = new System.Diagnostics.ProcessStartInfo("cmd.exe", $"/c mklink /J \"{junction}\" \"{sub}\"")
        {
            UseShellExecute = false,
            CreateNoWindow = true
        };
        using var proc = System.Diagnostics.Process.Start(psi)!;
        proc.WaitForExit();
        Assert.Equal(0, proc.ExitCode);

        try
        {
            PlannedFileOperation[] plan = [
                new(file1, Path.Combine(junction, "A.xlsx")),
                new(file2, Path.Combine(junction, "sub", "A.xlsx"))
            ];
            Assert.Throws<InvalidOperationException>(() => new ExcelWorkbookFormatter().RunBatch(
                plan, ProcessingMode.NumberFormat | ProcessingMode.BorderUniform));
            Assert.Equal(hashBefore, Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(file2))));
        }
        finally
        {
            Directory.Delete(junction, recursive: false);
        }
    }

    [Theory]
    [InlineData("hidden")]
    [InlineData("veryHidden")]
    public void 隐藏表只关闭零值显示且不新增打印区域或重复表头(string state)
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Descendants(Ns + "sheet").Single(sheet => Attr(sheet, "name") == "内部").SetAttributeValue("state", state);
            FindName(book.Descendants(Ns + "definedName"), "2", "_xlnm.Print_Titles").Remove();
            Write(archive, Workbook, book);
            Write(archive, HiddenSheet, Document("worksheet", """
                <sheetViews><sheetView workbookViewId="0" view="normal" showZeros="1"/></sheetViews>
                <sheetData><row r="1"><c r="A1" s="0"><v>0</v></c></row></sheetData>
                <pageSetup orientation="landscape" paperSize="5" scale="90"/>
                """));
        }

        var output = Path.Combine(directory, "隐藏表.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var original = ZipFile.OpenRead(source);
        using var finished = ZipFile.OpenRead(output);
        var expected = Read(original, HiddenSheet);
        expected.Descendants(Ns + "sheetView").Single().SetAttributeValue("showZeros", 0);
        Assert.True(XNode.DeepEquals(expected, Read(finished, HiddenSheet)));
        Assert.DoesNotContain(Read(finished, Workbook).Descendants(Ns + "definedName"), name => Attr(name, "localSheetId") == "2");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void 完整性门禁拒绝成品删除或改动合并区域(bool remove)
    {
        var source = MakeWorkbook();
        var output = Path.Combine(directory, "合并区域被改动.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);
        using (var archive = ZipFile.Open(output, ZipArchiveMode.Update))
        {
            var sheet = Read(archive, NarrowSheet);
            var merge = sheet.Descendants(Ns + "mergeCell").First();
            if (remove)
            {
                merge.Remove();
            }
            else
            {
                merge.SetAttributeValue("ref", "A1:D1");
            }

            Write(archive, NarrowSheet, sheet);
        }

        var exception = Assert.Throws<InvalidOperationException>(() => new WorkbookIntegrityValidator().Validate(source, output));

        Assert.Equal("工作表“窄表”的合并单元格与源工作簿不一致。", exception.Message);
    }

    [Theory]
    [InlineData("工作表顺序", "工作表")]
    [InlineData("sheetId", "工作表")]
    [InlineData("公式文本", "公式")]
    [InlineData("公式类型", "公式")]
    [InlineData("公式组索引", "公式")]
    [InlineData("公式区域", "公式")]
    [InlineData("公式缓存值", "单元格值")]
    [InlineData("共享文字", "单元格值")]
    [InlineData("数值类型", "单元格值")]
    [InlineData("填充数量", "填充")]
    [InlineData("字体索引", "fontId")]
    [InlineData("填充索引", "fillId")]
    [InlineData("边框索引", "borderId")]
    [InlineData("空白单元格样式索引", "样式索引")]
    [InlineData("无法解析", "XML")]
    public void 完整性门禁拒绝改动数据或破坏结构(string change, string expectedMessage)
    {
        var source = MakeWorkbook();
        var candidate = Path.Combine(directory, "校验候选.xlsx");
        File.Copy(source, candidate);
        Tamper(candidate, change);

        var exception = Assert.Throws<InvalidOperationException>(() => new WorkbookIntegrityValidator().Validate(source, candidate));

        Assert.Contains(expectedMessage, exception.Message);
    }

    [Theory]
    [InlineData(true, "加密")]
    [InlineData(false, "有效的 .xlsx")]
    public void 批处理中报告失败消息并继续处理正常文件(bool encrypted, string reason)
    {
        var invalid = Path.Combine(directory, "无法打开.xlsx");
        if (encrypted)
        {
            File.WriteAllBytes(invalid, [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
        }
        else
        {
            File.WriteAllText(invalid, "不是 Excel", Encoding.UTF8);
        }

        var output = Path.Combine(directory, "成品");
        var operations = new[] { invalid, MakeWorkbook() }
            .Select(path => new PlannedFileOperation(path, Path.Combine(output, Path.GetFileName(path)))).ToArray();
        var events = new ProgressLog();

        var result = new ExcelWorkbookFormatter().RunBatch(operations, FullMode, events);

        Assert.Equal(1, result.SuccessCount);
        Assert.Equal(1, result.FailureCount);
        var failedMessage = Assert.Single(result.FailedMessages);
        Assert.StartsWith($"处理失败：{invalid}，", failedMessage);
        Assert.Contains(reason, failedMessage);
        Assert.Equal(new BatchRunProgress(1, 2, failedMessage), events.Events[0]);
        Assert.Equal(new BatchRunProgress(2, 2, $"排版完成：{operations[1].OutputPath}"), events.Events[1]);
        Assert.Equal(2, events.Events.Count);
        Assert.Equal(operations[1].OutputPath, Assert.Single(Directory.GetFiles(output)));
        Assert.Empty(TemporaryFiles());
        Assert.Equal($"成功 1 个，失败 1 个。调整数字格式 {result.FormattedCellCount} 个单元格，统一边框样式 {result.BorderTouchedCount} 项。",
            result.CompletionMessage);
    }

    [Fact]
    public void 完整性门禁失败时报告门禁原因并清理临时文件且不破坏旧成品()
    {
        var source = MakeWorkbook(fileName: "门禁失败源.xlsx");
        Tamper(source, "字体索引");
        var output = Path.Combine(directory, "门禁失败成品.xlsx");
        var oldProduct = Path.Combine(directory, "旧成品.xlsx");
        File.WriteAllBytes(oldProduct, [1, 2, 3]);

        var exception = Assert.Throws<InvalidOperationException>(() => new ExcelWorkbookFormatter().FormatFile(
            source, output, FullMode));

        Assert.Contains("fontId", exception.Message);
        Assert.False(File.Exists(output));
        Assert.Empty(TemporaryFiles());
        Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(oldProduct));
    }

    [Fact]
    public void 拒绝原地覆盖并始终保留源文件()
    {
        var source = MakeWorkbook();
        var original = File.ReadAllBytes(source);

        Assert.Throws<InvalidOperationException>(() => new ExcelWorkbookFormatter().FormatFile(
            source, Path.Combine(directory, ".", Path.GetFileName(source)), FullMode));

        Assert.Equal(original, File.ReadAllBytes(source));
        Assert.Empty(TemporaryFiles());
    }

    [Fact]
    public void 批处理中取消会清理临时文件并保留已完成及旧成品()
    {
        var firstSource = MakeWorkbook();
        var secondSource = MakeWorkbook(extraRows: 40_000, fileName: "第二份.xlsx");
        var firstOutput = Path.Combine(directory, "已完成.xlsx");
        var output = Path.Combine(directory, "第二份成品.xlsx");
        PlannedFileOperation[] plan = [new(firstSource, firstOutput), new(secondSource, output)];
        using var cancellation = new CancellationTokenSource();
        var events = new CancellingProgress(cancellation);

        Assert.ThrowsAny<OperationCanceledException>(() => new ExcelWorkbookFormatter().RunBatch(
            plan, FullMode, events, cancellation.Token));

        Assert.True(cancellation.IsCancellationRequested);
        Assert.Equal(new BatchRunProgress(1, 2, $"排版完成：{firstOutput}"), Assert.Single(events.Events));
        new WorkbookIntegrityValidator().Validate(firstSource, firstOutput);
        Assert.False(File.Exists(output));
        Assert.Empty(TemporaryFiles());
    }

    [Fact]
    public void 原表没有窗口视图时为新建分页预览补上索引对应的工作簿视图()
    {
        var source = MakeWorkbook();
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "bookViews")!.Remove();
            Write(archive, Workbook, book);
            var sheet = Read(archive, NarrowSheet);
            sheet.Root!.Element(Ns + "sheetViews")!.Remove();
            Write(archive, NarrowSheet, sheet);
        }

        var output = Path.Combine(directory, "分页视图.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var result = ZipFile.OpenRead(output);
        Assert.Single(Read(result, Workbook).Descendants(Ns + "workbookView"));
        Assert.Equal("0", Attr(Read(result, NarrowSheet).Descendants(Ns + "sheetView").Single(), "workbookViewId"));
    }

    [Fact]
    public void 仅启用边框时保留原数值格式并清理内联富文本()
    {
        var source = MakeWorkbook();
        var output = Path.Combine(directory, "仅边框.xlsx");

        var result = new ExcelWorkbookFormatter().FormatFile(source, output, ProcessingMode.BorderUniform);

        Assert.Equal(0, result.FormattedCellCount);
        using var archive = ZipFile.OpenRead(output);
        var sheet = Read(archive, NarrowSheet);
        Assert.Equal("0", Attr(Cell(sheet, "E4"), "s"));
        Assert.Equal("Times New Roman", Attr(sheet.Descendants(Ns + "rFont").Single(), "val"));
    }

    [Fact]
    public void 启用显示精度时保留全部原数字格式并记录保护性提示()
    {
        var source = MakeWorkbook(fileName: "显示精度.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "calcPr")!.SetAttributeValue("fullPrecision", "0");
            Write(archive, Workbook, book);

            var styles = Read(archive, Styles);
            var numFmts = new XElement(Ns + "numFmts",
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 180), new XAttribute("formatCode", "0.0000")));
            styles.Root!.AddFirst(numFmts);
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var index = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 180), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);

            var sheet = Read(archive, NarrowSheet);
            Cell(sheet, "E4").SetAttributeValue("s", index);
            Write(archive, NarrowSheet, sheet);
        }

        var output = Path.Combine(directory, "显示精度成品.xlsx");
        var result = new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        Assert.Equal(0, result.FormattedCellCount);
        Assert.Contains("以显示精度为准", Assert.Single(result.Warnings));
        using (var zip = ZipFile.OpenRead(output))
        {
            var narrow = Read(zip, NarrowSheet);
            var styles = Read(zip, Styles);
            Assert.Equal("180", CellFormat(narrow, styles, "E4").Format);
        }

        new WorkbookIntegrityValidator().Validate(source, output);

        using (var archive = ZipFile.Open(output, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            var numFmts = styles.Root!.Element(Ns + "numFmts");
            if (numFmts is null)
            {
                numFmts = new XElement(Ns + "numFmts");
                styles.Root.AddFirst(numFmts);
            }

            var amountId = numFmts.Elements(Ns + "numFmt").Select(format => (int)format.Attribute("numFmtId")!)
                .DefaultIfEmpty(163).Max() + 1;
            numFmts.Add(new XElement(Ns + "numFmt", new XAttribute("numFmtId", amountId),
                new XAttribute("formatCode", "#,##0.00;-#,##0.00")));
            numFmts.SetAttributeValue("count", numFmts.Elements().Count());
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var tamperedIndex = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", amountId), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);

            var sheet = Read(archive, NarrowSheet);
            Cell(sheet, "E4").SetAttributeValue("s", tamperedIndex);
            Write(archive, NarrowSheet, sheet);
        }

        var exception = Assert.Throws<InvalidOperationException>(() => new WorkbookIntegrityValidator().Validate(source, output));
        Assert.Contains("以显示精度为准", exception.Message);
    }

    [Fact]
    public void 显示精度反例两个四位小数求和乘一亿时保留原格式和公式()
    {
        var source = MakeWorkbook(fileName: "显示精度反例.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "calcPr")!.SetAttributeValue("fullPrecision", "0");
            Write(archive, Workbook, book);

            var styles = Read(archive, Styles);
            styles.Root!.AddFirst(new XElement(Ns + "numFmts",
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 164), new XAttribute("formatCode", "0.0000"))));
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var precisionStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 164), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);

            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>比例</v></c>
                    <c r="C1" t="str"><v>比例合计</v></c><c r="D1" t="str"><v>预算分摊金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="{precisionStyle}"><v>0.0049</v></c>
                    <c r="C2" s="{precisionStyle}"><f>SUM(B2:B3)</f><v>0.0098</v></c><c r="D2"><f>C2*100000000</f><v>980000</v></c></row>
                  <row r="3"><c r="A3" t="str"><v>乙</v></c><c r="B3" s="{precisionStyle}"><v>0.0049</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "显示精度反例成品.xlsx");
        var result = new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        Assert.Equal(0, result.FormattedCellCount);
        Assert.Contains("以显示精度为准", Assert.Single(result.Warnings));
        using var zip = ZipFile.OpenRead(output);
        var narrow = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        Assert.Equal("164", CellFormat(narrow, stylesOut, "B2").Format);
        Assert.Equal("164", CellFormat(narrow, stylesOut, "C2").Format);
        Assert.Equal("0", CellFormat(narrow, stylesOut, "D2").Format);
        Assert.Equal("SUM(B2:B3)", Cell(narrow, "C2").Element(Ns + "f")!.Value);
        Assert.Equal("C2*100000000", Cell(narrow, "D2").Element(Ns + "f")!.Value);
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 兼容分支内工作表数据时安全跳过且不谎报成功()
    {
        var source = MakeWorkbook(fileName: "mc_style.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, AlternateContentWorksheet("""
                <row r="1"><c r="A1" t="inlineStr"><is><t>项目</t></is></c><c r="B1" t="inlineStr"><is><t>金额</t></is></c></row>
                <row r="2"><c r="A2" s="3" t="inlineStr"><is><t>材料</t></is></c><c r="B2" s="2"><v>10</v></c></row>
                """));
        }

        var output = Path.Combine(directory, "mc_style_out.xlsx");
        var exception = Assert.Throws<UnsupportedWorkbookStructureException>(() =>
            new ExcelWorkbookFormatter().FormatFile(source, output, FullMode));

        Assert.Contains("核心结构位于特殊兼容分支", exception.Message);
        Assert.False(File.Exists(output));
        Assert.Empty(TemporaryFiles());
    }

    [Fact]
    public void 定义名容器位于兼容分支时安全跳过且门禁仍拦截展开后的重复容器()
    {
        var source = MakeWorkbook(fileName: "mc_names.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, Workbook, XDocument.Parse($"""
                <workbook xmlns="{Ns}" xmlns:r="{Rel}" xmlns:mc="{OpenXmlPackageHelper.MarkupCompatibilityNs}"
                  xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
                  <bookViews><workbookView activeTab="0"/></bookViews>
                  <sheets><sheet name="窄表" sheetId="1" r:id="rId1"/><sheet name="宽表" sheetId="2" r:id="rId2"/>
                    <sheet name="内部" sheetId="3" state="veryHidden" r:id="rId3"/></sheets>
                  <mc:AlternateContent>
                    <mc:Choice Requires="x14"><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'窄表'!$A$1:$A$2</definedName></definedNames></mc:Choice>
                    <mc:Fallback><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'窄表'!$A$1:$A$2</definedName></definedNames></mc:Fallback>
                  </mc:AlternateContent>
                  <calcPr calcId="191029"/>
                </workbook>
                """));
        }

        var output = Path.Combine(directory, "mc_names_out.xlsx");
        var exception = Assert.Throws<UnsupportedWorkbookStructureException>(() =>
            new ExcelWorkbookFormatter().FormatFile(source, output, FullMode));
        Assert.Contains("核心结构位于特殊兼容分支", exception.Message);
        Assert.False(File.Exists(output));

        var candidate = Path.Combine(directory, "mc_names_tamper.xlsx");
        File.Copy(source, candidate);
        using (var archive = ZipFile.Open(candidate, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "calcPr")!.AddBeforeSelf(new XElement(Ns + "definedNames",
                new XElement(Ns + "definedName", new XAttribute("name", "_xlnm.Print_Area"),
                    new XAttribute("localSheetId", 0), "'窄表'!$A$1:$A$2")));
            Write(archive, Workbook, book);
        }

        var validatorError = Assert.Throws<InvalidOperationException>(() =>
            new WorkbookIntegrityValidator().Validate(MakeWorkbook(fileName: "mc_names_valid_src.xlsx"), candidate));
        Assert.Contains("definedNames", validatorError.Message);
    }

    [Fact]
    public void 表名含逗号时按引号外逗号拆分打印区并保持竖向A4()
    {
        var source = MakeWorkbook(fileName: "comma_sheet.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, Workbook, XDocument.Parse($"""
                <workbook xmlns="{Ns}" xmlns:r="{Rel}">
                  <bookViews><workbookView activeTab="0"/></bookViews>
                  <sheets><sheet name="预算,结余" sheetId="1" r:id="rId1"/></sheets>
                  <definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'预算,结余'!$A$1:$B$2</definedName></definedNames>
                  <calcPr calcId="191029"/>
                </workbook>
                """));
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>85</v></c><c r="Z2" t="str"><v>内部备注</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "comma_sheet_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        Assert.Equal("portrait", Attr(Read(zip, NarrowSheet).Root!.Element(Ns + "pageSetup")!, "orientation"));
        var names = Read(zip, Workbook).Descendants(Ns + "definedName").ToArray();
        Assert.Equal("'预算,结余'!$A$1:$B$2", FindName(names, "0", "_xlnm.Print_Area").Value);
        Assert.Equal("'预算,结余'!$1:$1", FindName(names, "0", "_xlnm.Print_Titles").Value);
    }

    [Fact]
    public void 窄列金额套千分位后自动拓宽且不改变同区间其他列()
    {
        var source = MakeWorkbook(fileName: "narrow_amount.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <cols><col min="2" max="3" width="8" customWidth="1"/></cols>
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c><c r="C1" t="str"><v>备注</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>999999</v></c><c r="C2" t="str"><v>短</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "narrow_amount_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var columns = sheet.Root!.Element(Ns + "cols")!.Elements(Ns + "col").ToArray();
        var amountColumn = Assert.Single(columns, col => (int)col.Attribute("min")! <= 2 && (int)col.Attribute("max")! >= 2);
        Assert.True(double.Parse(Attr(amountColumn, "width")!, System.Globalization.CultureInfo.InvariantCulture) >= 11.5);
        var remarkColumn = Assert.Single(columns, col => (int)col.Attribute("min")! <= 3 && (int)col.Attribute("max")! >= 3);
        Assert.Equal(8d, double.Parse(Attr(remarkColumn, "width")!, System.Globalization.CultureInfo.InvariantCulture));
        Assert.Equal("portrait", Attr(sheet.Root.Element(Ns + "pageSetup")!, "orientation"));
    }

    [Fact]
    public void 已有彩色页眉页脚保留文字页码并统一去色和西文字体()
    {
        var source = MakeWorkbook(fileName: "hf_clean.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>100</v></c></row>
                </sheetData>
                <headerFooter>
                  <oddHeader>&amp;C&amp;"Calibri"&amp;KFF0000报告ABC123</oddHeader>
                  <oddFooter>&amp;C&amp;"宋体,Bold"&amp;K0000FF复核ABC123</oddFooter>
                </headerFooter>
                """));
        }

        var output = Path.Combine(directory, "hf_clean_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var header = sheet.Descendants(Ns + "oddHeader").Single().Value;
        var footer = sheet.Descendants(Ns + "oddFooter").Single().Value;
        Assert.Equal("&C&\"Times New Roman,Regular\"报告ABC123", header);
        Assert.Equal("&C&\"Times New Roman,Bold\"复核ABC123", footer);
        Assert.DoesNotContain("&K", header + footer);
        Assert.DoesNotContain("Calibri", header + footer);
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 非标准主部件路径与超长文件名均可正常处理()
    {
        var source = MakeWorkbook(fileName: "renamed_part.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var workbook = Read(archive, Workbook);
            Write(archive, "xl/report.xml", workbook);
            archive.GetEntry(Workbook)!.Delete();
            var rels = Read(archive, "xl/_rels/workbook.xml.rels");
            Write(archive, "xl/_rels/report.xml.rels", rels);
            archive.GetEntry("xl/_rels/workbook.xml.rels")!.Delete();
            var contentTypes = Read(archive, "[Content_Types].xml");
            var overrideNode = contentTypes.Descendants()
                .Single(node => Attr(node, "PartName") == "/xl/workbook.xml");
            overrideNode.SetAttributeValue("PartName", "/xl/report.xml");
            Write(archive, "[Content_Types].xml", contentTypes);
            var packageRels = Read(archive, "_rels/.rels");
            packageRels.Descendants()
                .Single(node => Attr(node, "Type")?.EndsWith("/officeDocument", StringComparison.Ordinal) == true)
                .SetAttributeValue("Target", "xl/report.xml");
            Write(archive, "_rels/.rels", packageRels);
        }

        var output = Path.Combine(directory, "renamed_part_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);
        Assert.True(File.Exists(output));
        new WorkbookIntegrityValidator().Validate(source, output);

        var longName = new string('附', 224) + ".xlsx";
        var longSource = MakeWorkbook(fileName: longName);
        var longOutput = Path.Combine(directory, new string('附', 224) + "_已排版.xlsx");
        var result = new ExcelWorkbookFormatter().FormatFile(longSource, longOutput, FullMode);
        Assert.True(File.Exists(longOutput));
        new WorkbookIntegrityValidator().Validate(longSource, longOutput);
    }

    [Fact]
    public void 千元百万元小数点前缩放逗号保留原格式()
    {
        var source = MakeWorkbook(fileName: "unit_scaling.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            var numFmts = new XElement(Ns + "numFmts",
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 180), new XAttribute("formatCode", "#,##0,.00")),
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 181), new XAttribute("formatCode", "#,##0,,.00")),
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 182), new XAttribute("formatCode", "#,##0.00,")),
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 183), new XAttribute("formatCode", "#,##0.00,,")));
            styles.Root!.AddFirst(numFmts);
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var first = xfs.Elements().Count();
            for (var index = 0; index < 4; index++)
            {
                xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 180 + index), new XAttribute("fontId", 0),
                    new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            }

            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额（千元）</v></c>
                    <c r="C1" t="str"><v>金额（千元尾）</v></c><c r="D1" t="str"><v>金额（百万元）</v></c>
                    <c r="E1" t="str"><v>金额（百万元尾）</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="{first}"><v>1234567.89</v></c>
                    <c r="C2" s="{first + 2}"><v>1234567.89</v></c><c r="D2" s="{first + 1}"><v>1234567.89</v></c>
                    <c r="E2" s="{first + 3}"><v>1234567.89</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "unit_scaling_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        Assert.Equal(("180", "right"), CellFormat(sheet, stylesOut, "B2"));
        Assert.Equal((("181", "right")), CellFormat(sheet, stylesOut, "D2"));
        Assert.Equal((("182", "right")), CellFormat(sheet, stylesOut, "C2"));
        Assert.Equal((("183", "right")), CellFormat(sheet, stylesOut, "E2"));
        Assert.Equal(["#,##0,.00", "#,##0,,.00", "#,##0.00,", "#,##0.00,,"],
            stylesOut.Descendants(Ns + "numFmt").Select(node => Attr(node, "formatCode") ?? "").Take(4).ToArray());
    }

    [Theory]
    [InlineData(";;;", "987654.32")]
    [InlineData("0.00;;0.00", "-987654.32")]
    public void 隐藏格式单元格和条件格式保持隐藏语义(string code, string value)
    {
        var source = MakeWorkbook(fileName: "hidden_formats.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            styles.Root!.AddFirst(new XElement(Ns + "numFmts",
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 184), new XAttribute("formatCode", code))));
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var hiddenStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 184), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            styles.Root.Add(new XElement(Ns + "dxfs", new XAttribute("count", 1),
                new XElement(Ns + "dxf", new XElement(Ns + "numFmt",
                    new XAttribute("numFmtId", 0), new XAttribute("formatCode", ";;;")))));
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>薪酬</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="{hiddenStyle}"><v>{value}</v></c></row>
                </sheetData>
                <conditionalFormatting sqref="B2">
                  <cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule>
                </conditionalFormatting>
                """));
        }

        var output = Path.Combine(directory, "hidden_formats_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        Assert.Equal("184", CellFormat(sheet, stylesOut, "B2").Format);
        Assert.Equal(code, Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "numFmtId") == "184"), "formatCode"));
        Assert.Equal(value, Cell(sheet, "B2").Element(Ns + "v")!.Value);
        var dxfFormat = Assert.Single(stylesOut.Descendants(Ns + "dxf").Elements(Ns + "numFmt"));
        Assert.Equal(";;;", Attr(dxfFormat, "formatCode"));
    }

    [Fact]
    public void 无显式打印区且带图表时不新建打印区并保留默认打印范围()
    {
        var source = MakeWorkbook(fileName: "chart_print.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, "xl/drawings/drawing1.xml", XDocument.Parse(
                """<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>"""));
            Write(archive, "xl/worksheets/_rels/sheet1.xml.rels", new XDocument(
                new XElement(PackageRel + "Relationships",
                    new XElement(PackageRel + "Relationship",
                        new XAttribute("Id", "rId1"),
                        new XAttribute("Type", $"{Rel}/drawing"),
                        new XAttribute("Target", "../drawings/drawing1.xml")))));
            var sheet = Read(archive, NarrowSheet);
            sheet.Root!.Add(new XElement(Ns + "drawing", new XAttribute(Rel + "id", "rId1")));
            Write(archive, NarrowSheet, sheet);
            var contentTypes = Read(archive, "[Content_Types].xml");
            contentTypes.Root!.Add(new XElement(OpenXmlPackageHelper.ContentTypesNs + "Override",
                new XAttribute("PartName", "/xl/drawings/drawing1.xml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.drawing+xml")));
            Write(archive, "[Content_Types].xml", contentTypes);
        }

        var output = Path.Combine(directory, "chart_print_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var names = Read(zip, Workbook).Descendants(Ns + "definedName").ToArray();
        Assert.DoesNotContain(names, name => Attr(name, "localSheetId") == "0" && Attr(name, "name") == "_xlnm.Print_Area");
        Assert.Equal("'窄表'!$1:$3", FindName(names, "0", "_xlnm.Print_Titles").Value);
        var sheetOut = Read(zip, NarrowSheet);
        Assert.Equal("9", Attr(sheetOut.Root!.Element(Ns + "pageSetup")!, "paperSize"));
        Assert.Equal("0", Attr(sheetOut.Root.Element(Ns + "pageSetup")!, "fitToHeight"));
        Assert.Equal("1", Attr(sheetOut.Root.Element(Ns + "pageSetup")!, "fitToWidth"));
        Assert.NotNull(sheetOut.Root.Element(Ns + "drawing"));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 已有打印区时重复表头只覆盖区内行且不包含区外备注()
    {
        var source = MakeWorkbook(fileName: "print_area_guard.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "definedNames")!.Add(new XElement(Ns + "definedName",
                new XAttribute("name", "_xlnm.Print_Area"), new XAttribute("localSheetId", 0), "'窄表'!$A$5:$B$10"));
            Write(archive, Workbook, book);
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>内部备注一</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>内部备注二</v></c></row>
                  <row r="5"><c r="A5" t="str"><v>项目</v></c><c r="B5" t="str"><v>金额</v></c></row>
                  <row r="6"><c r="A6" t="str"><v>甲</v></c><c r="B6"><v>100</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "print_area_guard_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var names = Read(zip, Workbook).Descendants(Ns + "definedName");
        Assert.Equal("'窄表'!$5:$5", FindName(names, "0", "_xlnm.Print_Titles").Value);
        Assert.Equal("'窄表'!$A$5:$B$10", FindName(names, "0", "_xlnm.Print_Area").Value);
    }

    [Fact]
    public void 整列打印区按列宽决定方向且不被表外备注拉成横向()
    {
        var source = MakeWorkbook(fileName: "full_column_area.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "definedNames")!.Add(new XElement(Ns + "definedName",
                new XAttribute("name", "_xlnm.Print_Area"), new XAttribute("localSheetId", 0), "'窄表'!$A:$B"));
            Write(archive, Workbook, book);
            Write(archive, NarrowSheet, Document("worksheet", """
                <cols><col min="1" max="1" width="20" customWidth="1"/></cols>
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c><c r="Z1" t="str"><v>内部备注</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>85</v></c><c r="Z2" t="str"><v>内部备注</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "full_column_area_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        Assert.Equal("portrait", Attr(Read(zip, NarrowSheet).Root!.Element(Ns + "pageSetup")!, "orientation"));
        Assert.Equal("'窄表'!$A:$B", FindName(Read(zip, Workbook).Descendants(Ns + "definedName"), "0", "_xlnm.Print_Area").Value);
    }

    [Fact]
    public void 仅设置重复列时保留原列并补入重复行()
    {
        var source = MakeWorkbook(fileName: "title_merge.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "definedNames")!.Add(new XElement(Ns + "definedName",
                new XAttribute("name", "_xlnm.Print_Titles"), new XAttribute("localSheetId", 0), "'窄表'!$A:$B"));
            Write(archive, Workbook, book);
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>100</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "title_merge_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var titles = FindName(Read(zip, Workbook).Descendants(Ns + "definedName"), "0", "_xlnm.Print_Titles").Value;
        Assert.Equal("'窄表'!$A:$B,'窄表'!$1:$1", titles);
    }

    [Fact]
    public void 普通说明行不再重置主表序号和凭证号保护()
    {
        var source = MakeWorkbook(fileName: "note_row.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>序号</v></c><c r="B1" t="str"><v>项目</v></c>
                    <c r="C1" t="str"><v>凭证号</v></c><c r="D1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2"><v>1</v></c><c r="B2" t="str"><v>甲</v></c><c r="C2"><v>25001</v></c><c r="D2"><v>100</v></c></row>
                  <row r="3"><c r="A3"><v>2</v></c><c r="B3" t="str"><v>乙</v></c><c r="C3"><v>25002</v></c><c r="D3"><v>200</v></c></row>
                  <row r="4"><c r="A4" t="str"><v>项目</v></c><c r="B4" t="str"><v>账务附表</v></c></row>
                  <row r="5"><c r="A5"><v>3</v></c><c r="B5" t="str"><v>丙</v></c><c r="C5"><v>25003</v></c><c r="D5"><v>300</v></c></row>
                  <row r="6"><c r="A6"><v>4</v></c><c r="B6" t="str"><v>丁</v></c><c r="C6"><v>25004</v></c><c r="D6"><v>400</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "note_row_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        Assert.Null(Attr(Cell(sheet, "A5"), "s"));
        Assert.Null(Attr(Cell(sheet, "C5"), "s"));
        Assert.Equal("#,##0.00;-#,##0.00", Attr(stylesOut.Root!.Element(Ns + "numFmts")!
            .Elements(Ns + "numFmt").Single(node => Attr(node, "numFmtId") == CellFormat(sheet, stylesOut, "D5").Format), "formatCode"));
    }

    [Fact]
    public void 无缓存金额公式按保守宽度拓宽防井号且计入缩进与字号()
    {
        var source = MakeWorkbook(fileName: "uncached_formula.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <cols><col min="2" max="2" width="11" customWidth="1"/></cols>
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><f>123456789</f></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "uncached_formula_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var column = Assert.Single(sheet.Root!.Element(Ns + "cols")!.Elements(Ns + "col"),
            node => (int)node.Attribute("min")! <= 2 && (int)node.Attribute("max")! >= 2);
        Assert.True(double.Parse(Attr(column, "width")!, System.Globalization.CultureInfo.InvariantCulture) >= 16.5);
    }

    [Fact]
    public void 页脚双写与号保留为字面量且不误删颜色后缀()
    {
        var source = MakeWorkbook(fileName: "footer_amp.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>100</v></c></row>
                </sheetData>
                <headerFooter>
                  <oddHeader>&amp;C&amp;A</oddHeader>
                  <oddFooter>&amp;C批注&amp;&amp;KFF0000 审阅</oddFooter>
                </headerFooter>
                """));
        }

        var output = Path.Combine(directory, "footer_amp_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        Assert.Equal("&C&\"Times New Roman,Regular\"批注&&KFF0000 审阅", sheet.Descendants(Ns + "oddFooter").Single().Value);
        Assert.Equal("&C&A", sheet.Descendants(Ns + "oddHeader").Single().Value);
    }

    [Fact]
    public void 普通数字格式的红色日期标记被剥离而日期语义保留()
    {
        var source = MakeWorkbook(fileName: "red_date.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            styles.Root!.AddFirst(new XElement(Ns + "numFmts",
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 185), new XAttribute("formatCode", "[Red]yyyy-mm-dd"))));
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var dateStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 185), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>日期</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="{dateStyle}"><v>45292</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "red_date_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var stylesOut = Read(zip, Styles);
        var format = Assert.Single(stylesOut.Descendants(Ns + "numFmt"), node => Attr(node, "numFmtId") == "185");
        Assert.Equal("yyyy-mm-dd", Attr(format, "formatCode"));
        Assert.Equal("185", CellFormat(Read(zip, NarrowSheet), stylesOut, "B2").Format);
    }

    [Fact]
    public void 自定义路径表格部件按工作表关系定位并清理条纹()
    {
        var source = MakeWorkbook(fileName: "custom_table.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, "xl/customTables/t1.xml", Document("table", """
                <tableStyleInfo name="TableStyleMedium9" showFirstColumn="1" showLastColumn="1" showRowStripes="1" showColumnStripes="1"/>
                """));
            Write(archive, "xl/worksheets/_rels/sheet1.xml.rels", new XDocument(
                new XElement(PackageRel + "Relationships",
                    new XElement(PackageRel + "Relationship",
                        new XAttribute("Id", "rId1"),
                        new XAttribute("Type", $"{Rel}/table"),
                        new XAttribute("Target", "../customTables/t1.xml")))));
        }

        var output = Path.Combine(directory, "custom_table_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var tableStyle = Read(zip, "xl/customTables/t1.xml").Root!.Element(Ns + "tableStyleInfo")!;
        Assert.Null(tableStyle.Attribute("name"));
        Assert.Equal("0", Attr(tableStyle, "showRowStripes"));
    }

    [Fact]
    public void 默认列宽充足时不留下空列宽容器且门禁通过()
    {
        var source = MakeWorkbook(fileName: "wide_default_src.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetFormatPr defaultColWidth="24" defaultRowHeight="15"/>
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>123456.78</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "wide_default_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);
        new WorkbookIntegrityValidator().Validate(source, output);

        using var zip = ZipFile.OpenRead(output);
        var cols = Read(zip, NarrowSheet).Root!.Element(Ns + "cols");
        Assert.True(cols is null || cols.Elements(Ns + "col").Any(), "默认列宽充足时不应留下空列宽容器");
    }

    [Fact]
    public void 门禁拒绝不含列定义的空列宽容器()
    {
        var source = MakeWorkbook(fileName: "empty_cols_src.xlsx");
        var candidate = Path.Combine(directory, "empty_cols.xlsx");
        File.Copy(source, candidate);
        using (var archive = ZipFile.Open(candidate, ZipArchiveMode.Update))
        {
            var sheet = Read(archive, NarrowSheet);
            sheet.Root!.Element(Ns + "cols")!.RemoveNodes();
            Write(archive, NarrowSheet, sheet);
        }

        var ex = Assert.Throws<InvalidOperationException>(() => new WorkbookIntegrityValidator().Validate(source, candidate));
        Assert.Contains("列宽容器", ex.Message);
    }

    [Theory]
    [InlineData("""<tableStyleInfo name="" showRowStripes="0"/>""", "名称")]
    [InlineData("""<tableStyleInfo showRowStripes="banana"/>""", "布尔值")]
    [InlineData("""<tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="0" showColumnStripes="0"/>""", null)]
    public void 门禁校验表格样式名称与显示开关(string tableStyle, string? expectedError)
    {
        var source = MakeWorkbook(fileName: "table_style_src.xlsx");
        var candidate = Path.Combine(directory, "table_style.xlsx");
        File.Copy(source, candidate);
        using (var archive = ZipFile.Open(candidate, ZipArchiveMode.Update))
        {
            Write(archive, "xl/customTables/t1.xml", Document("table", tableStyle));
            Write(archive, "xl/worksheets/_rels/sheet1.xml.rels", new XDocument(
                new XElement(PackageRel + "Relationships",
                    new XElement(PackageRel + "Relationship",
                        new XAttribute("Id", "rId1"),
                        new XAttribute("Type", $"{Rel}/table"),
                        new XAttribute("Target", "../customTables/t1.xml")))));
        }

        Action validate = () => new WorkbookIntegrityValidator().Validate(source, candidate);
        if (expectedError is null)
        {
            validate();
            return;
        }

        var ex = Assert.Throws<InvalidOperationException>(validate);
        Assert.Contains(expectedError, ex.Message);
    }

    [Fact]
    public void 省略单元格地址属性的合法工作表能正常排版并通过门禁()
    {
        var source = MakeWorkbook(fileName: "missing_cell_ref.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c><v>100</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "missing_cell_ref_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);
        new WorkbookIntegrityValidator().Validate(source, output);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var cell = Assert.Single(sheet.Descendants(Ns + "c"), node => node.Attribute("r") is null);
        var index = (int)cell.Attribute("s")!;
        var xf = stylesOut.Root!.Element(Ns + "cellXfs")!.Elements().ElementAt(index);
        Assert.Equal("#,##0.00;-#,##0.00", Attr(stylesOut.Descendants(Ns + "numFmt").Single(node => Attr(node, "numFmtId") == Attr(xf, "numFmtId")), "formatCode"));
    }

    [Fact]
    public void 首段金额表头补零金额与复合分摊系数在整表排版中互不误伤()
    {
        var source = MakeWorkbook(fileName: "header_guard.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            styles.Root!.AddFirst(new XElement(Ns + "numFmts",
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 167), new XAttribute("formatCode", "000000"))));
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var zeroStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 167), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>本币金额：人民币</v></c><c r="B1" t="str"><v>备注</v></c></row>
                  <row r="2"><c r="A2" s="{zeroStyle}"><v>100234</v></c><c r="B2" t="str"><v>甲</v></c></row>
                  <row r="5"><c r="A5" t="str"><v>科目编码</v></c><c r="B5" t="str"><v>科目名称</v></c>
                    <c r="C5" t="str"><v>期初余额</v></c><c r="D5" t="str"><v>成本分摊系数</v></c>
                    <c r="E5" t="str"><v>分摊金额</v></c></row>
                  <row r="6"><c r="A6"><v>1001</v></c><c r="B6" t="str"><v>库存现金</v></c>
                    <c r="C6"><v>1000</v></c><c r="D6"><v>0.0049</v></c><c r="E6"><v>490000</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "header_guard_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var narrow = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var amountId = Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "formatCode") == "#,##0.00;-#,##0.00"), "numFmtId");
        Assert.Equal((amountId, "right"), CellFormat(narrow, stylesOut, "A2"));
        Assert.Equal("0", CellFormat(narrow, stylesOut, "A6").Format);
        Assert.Equal("0", CellFormat(narrow, stylesOut, "D6").Format);
        Assert.Equal((amountId, "right"), CellFormat(narrow, stylesOut, "C6"));
        Assert.Equal((amountId, "right"), CellFormat(narrow, stylesOut, "E6"));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 表前只有日期和单位时业务表头仍正常排版()
    {
        var source = MakeWorkbook(fileName: "preheader_date_unit.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>日期</v></c><c r="B1" t="str"><v>2025-12-31</v></c>
                    <c r="C1" t="str"><v>单位</v></c><c r="D1" t="str"><v>元</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>科目编码</v></c><c r="B2" t="str"><v>科目名称</v></c>
                    <c r="C2" t="str"><v>期初余额</v></c><c r="D2" t="str"><v>分摊系数</v></c>
                    <c r="E2" t="str"><v>分摊金额</v></c></row>
                  <row r="3"><c r="A3"><v>1001</v></c><c r="B3" t="str"><v>库存现金</v></c>
                    <c r="C3"><v>1000</v></c><c r="D3"><v>0.0049</v></c><c r="E3"><v>490000</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "preheader_date_unit_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var narrow = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var amountId = Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "formatCode") == "#,##0.00;-#,##0.00"), "numFmtId");
        Assert.Equal("0", CellFormat(narrow, stylesOut, "A3").Format);
        Assert.Equal("0", CellFormat(narrow, stylesOut, "D3").Format);
        Assert.Equal((amountId, "right"), CellFormat(narrow, stylesOut, "C3"));
        Assert.Equal((amountId, "right"), CellFormat(narrow, stylesOut, "E3"));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 金额列隐藏负数区段时补零格式仍原样保留()
    {
        var source = MakeWorkbook(fileName: "hidden_section_amount.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            styles.Root!.AddFirst(new XElement(Ns + "numFmts",
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 167), new XAttribute("formatCode", "000000;;000000"))));
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var hiddenStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 167), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="{hiddenStyle}"><v>-123456</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "hidden_section_amount_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        Assert.Equal("167", CellFormat(sheet, stylesOut, "B2").Format);
        Assert.Equal("000000;;000000", Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "numFmtId") == "167"), "formatCode"));
        Assert.Equal("-123456", Cell(sheet, "B2").Element(Ns + "v")!.Value);
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 编制日期元信息行下方客户代码保持整数()
    {
        var source = MakeWorkbook(fileName: "preheader_compile_date.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>编制日期</v></c><c r="B1" t="str"><v>2025-12-31</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>客户代码</v></c><c r="B2" t="str"><v>名称</v></c><c r="C2" t="str"><v>金额</v></c></row>
                  <row r="3"><c r="A3"><v>1001</v></c><c r="B3" t="str"><v>公开客户</v></c><c r="C3"><v>1000</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "preheader_compile_date_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var amountId = Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "formatCode") == "#,##0.00;-#,##0.00"), "numFmtId");
        Assert.Equal("0", CellFormat(sheet, stylesOut, "A3").Format);
        Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, "C3"));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 编制人姓名元信息行下方客户代码保持整数()
    {
        var source = MakeWorkbook(fileName: "preheader_compiler_name.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>编制人</v></c><c r="B1" t="str"><v>张三</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>客户代码</v></c><c r="B2" t="str"><v>名称</v></c><c r="C2" t="str"><v>金额</v></c></row>
                  <row r="3"><c r="A3"><v>1001</v></c><c r="B3" t="str"><v>公开客户</v></c><c r="C3"><v>1000</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "preheader_compiler_name_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var amountId = Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "formatCode") == "#,##0.00;-#,##0.00"), "numFmtId");
        Assert.Equal("0", CellFormat(sheet, stylesOut, "A3").Format);
        Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, "C3"));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 首段编制人与客户代码同列名表头下方客户代码保持整数()
    {
        var source = MakeWorkbook(fileName: "compiler_code_header.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>编制人</v></c><c r="B1" t="str"><v>客户代码</v></c>
                    <c r="C1" t="str"><v>完成值</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>张三</v></c><c r="B2"><v>1001</v></c><c r="C2"><v>1000</v></c></row>
                  <row r="3"><c r="A3" t="str"><v>李四</v></c><c r="B3"><v>1002</v></c><c r="C3"><v>2000</v></c></row>
                  <row r="5"><c r="A5" t="str"><v>项目</v></c><c r="B5" t="str"><v>金额</v></c></row>
                  <row r="6"><c r="A6" t="str"><v>材料</v></c><c r="B6"><v>500</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "compiler_code_header_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var amountId = Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "formatCode") == "#,##0.00;-#,##0.00"), "numFmtId");
        Assert.Equal("0", CellFormat(sheet, stylesOut, "B2").Format);
        Assert.Equal("0", CellFormat(sheet, stylesOut, "B3").Format);
        Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, "C2"));
        Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, "C3"));
        Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, "B6"));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 两段表首段独立字段列名表头下方金额正常排版()
    {
        var source = MakeWorkbook(fileName: "two_segment_header.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>日期</v></c><c r="B1" t="str"><v>单位</v></c>
                    <c r="C1" t="str"><v>数量</v></c><c r="D1" t="str"><v>完成值</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>2025-01-01</v></c><c r="B2" t="str"><v>元</v></c>
                    <c r="C2"><v>10</v></c><c r="D2"><v>1000</v></c></row>
                  <row r="3"><c r="A3" t="str"><v>2025-01-02</v></c><c r="B3" t="str"><v>元</v></c>
                    <c r="C3"><v>20</v></c><c r="D3"><v>2000</v></c></row>
                  <row r="5"><c r="A5" t="str"><v>项目</v></c><c r="B5" t="str"><v>金额</v></c></row>
                  <row r="6"><c r="A6" t="str"><v>材料</v></c><c r="B6"><v>500</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "two_segment_header_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var amountId = Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "formatCode") == "#,##0.00;-#,##0.00"), "numFmtId");
        Assert.Equal("0", CellFormat(sheet, stylesOut, "C2").Format);
        Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, "D2"));
        Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, "D3"));
        Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, "B6"));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 首列具体年度排名保持整数而金额列正常排版()
    {
        var source = MakeWorkbook(fileName: "year_rank.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>2025年排名</v></c><c r="B1" t="str"><v>项目</v></c><c r="C1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2"><v>1</v></c><c r="B2" t="str"><v>甲</v></c><c r="C2"><v>100</v></c></row>
                  <row r="3"><c r="A3"><v>2</v></c><c r="B3" t="str"><v>乙</v></c><c r="C3"><v>200</v></c></row>
                  <row r="4"><c r="A4"><v>3</v></c><c r="B4" t="str"><v>丙</v></c><c r="C4"><v>300</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "year_rank_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var sheet = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var amountId = Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "formatCode") == "#,##0.00;-#,##0.00"), "numFmtId");
        Assert.All(new[] { "A2", "A3", "A4" }, address => Assert.Equal("0", CellFormat(sheet, stylesOut, address).Format));
        Assert.All(new[] { "C2", "C3", "C4" }, address => Assert.Equal((amountId, "right"), CellFormat(sheet, stylesOut, address)));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 受保护工作簿表前窄列十二磅日期拓宽防井号()
    {
        var source = MakeWorkbook(fileName: "precision_preheader_date.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "calcPr")!.SetAttributeValue("fullPrecision", "0");
            Write(archive, Workbook, book);

            var styles = Read(archive, Styles);
            var fonts = styles.Root!.Element(Ns + "fonts")!;
            fonts.Add(new XElement(Ns + "font",
                new XElement(Ns + "sz", new XAttribute("val", 12)),
                new XElement(Ns + "name", new XAttribute("val", "宋体"))));
            fonts.SetAttributeValue("count", fonts.Elements().Count());
            var fontIndex = fonts.Elements().Count() - 1;
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var dateStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 14), new XAttribute("fontId", fontIndex),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0),
                new XAttribute("applyNumberFormat", 1), new XAttribute("applyFont", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <cols><col min="2" max="2" width="8" customWidth="1"/></cols>
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>编制日期</v></c><c r="B1" s="{dateStyle}"><v>45292</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>项目</v></c><c r="B2" t="str"><v>日期</v></c></row>
                  <row r="3"><c r="A3" t="str"><v>甲</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "precision_preheader_date_out.xlsx");
        var result = new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        Assert.Equal(0, result.FormattedCellCount);
        Assert.Contains("以显示精度为准", Assert.Single(result.Warnings));
        using var zip = ZipFile.OpenRead(output);
        var narrow = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        Assert.Equal("14", CellFormat(narrow, stylesOut, "B1").Format);
        var column = Assert.Single(narrow.Root!.Element(Ns + "cols")!.Elements(Ns + "col"),
            node => (int)node.Attribute("min")! <= 2 && (int)node.Attribute("max")! >= 2);
        Assert.True((double)column.Attribute("width")! >= 14.5, $"表前日期列宽不足：{column.Attribute("width")}");
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 首列直接以具体年度开头时一二三仍按金额排版()
    {
        var source = MakeWorkbook(fileName: "year_first.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            Write(archive, NarrowSheet, Document("worksheet", """
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>2025年度</v></c><c r="B1" t="str"><v>2024年度</v></c></row>
                  <row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>100</v></c></row>
                  <row r="3"><c r="A3"><v>2</v></c><c r="B3"><v>200</v></c></row>
                  <row r="4"><c r="A4"><v>3</v></c><c r="B4"><v>300</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "year_first_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var narrow = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        var amountId = Attr(Assert.Single(stylesOut.Descendants(Ns + "numFmt"),
            node => Attr(node, "formatCode") == "#,##0.00;-#,##0.00"), "numFmtId");
        Assert.All(new[] { "A2", "A3", "A4", "B2", "B3", "B4" },
            address => Assert.Equal((amountId, "right"), CellFormat(narrow, stylesOut, address)));
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Fact]
    public void 依赖显示格式公式保护时十二磅日期列仍按字体拓宽防井号()
    {
        var source = MakeWorkbook(fileName: "cell_date_width.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            var fonts = styles.Root!.Element(Ns + "fonts")!;
            fonts.Add(new XElement(Ns + "font",
                new XElement(Ns + "sz", new XAttribute("val", 12)),
                new XElement(Ns + "name", new XAttribute("val", "宋体"))));
            fonts.SetAttributeValue("count", fonts.Elements().Count());
            var fontIndex = fonts.Elements().Count() - 1;
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var dateStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 14), new XAttribute("fontId", fontIndex),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0),
                new XAttribute("applyNumberFormat", 1), new XAttribute("applyFont", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <cols><col min="2" max="2" width="8" customWidth="1"/></cols>
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>日期</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="{dateStyle}"><v>45292</v></c>
                    <c r="D2"><f>CELL("format",B2)</f></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "cell_date_width_out.xlsx");
        var result = new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        Assert.Equal(0, result.FormattedCellCount);
        Assert.Contains("依赖显示格式的公式", Assert.Single(result.Warnings));
        using var zip = ZipFile.OpenRead(output);
        var narrow = Read(zip, NarrowSheet);
        var stylesOut = Read(zip, Styles);
        Assert.Equal("14", CellFormat(narrow, stylesOut, "B2").Format);
        var column = Assert.Single(narrow.Root!.Element(Ns + "cols")!.Elements(Ns + "col"),
            node => (int)node.Attribute("min")! <= 2 && (int)node.Attribute("max")! >= 2);
        Assert.True((double)column.Attribute("width")! >= 14.5, $"日期列宽不足：{column.Attribute("width")}");
        new WorkbookIntegrityValidator().Validate(source, output);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void 依赖显示格式的公式及定义名保护整本原格式并给出提示(bool useDefinedName)
    {
        const string code = "0.00;[Red]-0.00";
        const string definedFormula = """CELL("format",'窄表'!$B$2)""";
        var formula = useDefinedName ? "格式检查" : """CELL("color",B2)*10000""";
        var source = MakeWorkbook(fileName: "cell_formula.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            if (useDefinedName)
            {
                var book = Read(archive, Workbook);
                book.Root!.Element(Ns + "definedNames")!.Add(
                    new XElement(Ns + "definedName", new XAttribute("name", formula), definedFormula));
                Write(archive, Workbook, book);
            }

            var styles = Read(archive, Styles);
            styles.Root!.AddFirst(new XElement(Ns + "numFmts",
                new XElement(Ns + "numFmt", new XAttribute("numFmtId", 186), new XAttribute("formatCode", code))));
            styles.Root.Add(new XElement(Ns + "dxfs", new XAttribute("count", 1),
                new XElement(Ns + "dxf", new XElement(Ns + "numFmt",
                    new XAttribute("numFmtId", 201), new XAttribute("formatCode", code)))));
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var numberStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 186), new XAttribute("fontId", 0),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyNumberFormat", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>基数</v></c><c r="C1" t="str"><v>换算</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="{numberStyle}"><v>10000.25</v></c>
                    <c r="C2"><f>{formula}</f></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "cell_formula_out.xlsx");
        var result = new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        Assert.Equal(0, result.FormattedCellCount);
        Assert.Contains("依赖显示格式的公式", Assert.Single(result.Warnings));
        using (var zip = ZipFile.Open(output, ZipArchiveMode.Update))
        {
            var rewritten = Read(zip, Styles);
            Assert.Equal("186", CellFormat(Read(zip, NarrowSheet), rewritten, "B2").Format);
            var normal = Assert.Single(rewritten.Root!.Element(Ns + "numFmts")!.Elements(Ns + "numFmt"));
            var differential = Assert.Single(rewritten.Root!.Element(Ns + "dxfs")!.Descendants(Ns + "numFmt"));
            Assert.Equal(code, Attr(normal, "formatCode"));
            Assert.Equal(code, Attr(differential, "formatCode"));
            if (useDefinedName)
            {
                var name = Assert.Single(Read(zip, Workbook).Descendants(Ns + "definedName"),
                    node => Attr(node, "name") == formula);
                Assert.Equal(definedFormula, name.Value);
            }

            (useDefinedName ? differential : normal).SetAttributeValue("formatCode", "0.00;-0.00");
            Write(zip, Styles, rewritten);
        }

        var error = Assert.Throws<InvalidOperationException>(() => new WorkbookIntegrityValidator().Validate(source, output));
        Assert.Contains(useDefinedName ? "更改了差异样式的数字格式" : "B2 改变了数字格式", error.Message);
    }

    [Fact]
    public void 定义名和工作表的引号内文字不会触发数字格式保护()
    {
        var source = MakeWorkbook(fileName: "cell_literal.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var book = Read(archive, Workbook);
            book.Root!.Element(Ns + "definedNames")!.Add(
                new XElement(Ns + "definedName", new XAttribute("name", "说明文字"), "\"此处写有 \"\"CELL(\"\" 字样\""));
            Write(archive, Workbook, book);
            var sheet = Read(archive, NarrowSheet);
            Cell(sheet, "E4").AddFirst(new XElement(Ns + "f", "IF(\"CELL(\"=\"\",0,1)"));
            Write(archive, NarrowSheet, sheet);
        }

        var output = Path.Combine(directory, "cell_literal_out.xlsx");
        var result = new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        Assert.Empty(result.Warnings);
        Assert.True(result.FormattedCellCount > 0);
    }

    [Fact]
    public void 大字号金额按字号缩放拓宽列宽防井号()
    {
        var source = MakeWorkbook(fileName: "large_font_amount.xlsx");
        using (var archive = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var styles = Read(archive, Styles);
            var fonts = styles.Root!.Element(Ns + "fonts")!;
            fonts.Add(new XElement(Ns + "font",
                new XElement(Ns + "b"),
                new XElement(Ns + "sz", new XAttribute("val", 28)),
                new XElement(Ns + "color", new XAttribute("rgb", "FF000000")),
                new XElement(Ns + "name", new XAttribute("val", "Arial"))));
            fonts.SetAttributeValue("count", fonts.Elements().Count());
            var fontIndex = fonts.Elements().Count() - 1;
            var xfs = styles.Root.Element(Ns + "cellXfs")!;
            var largeStyle = xfs.Elements().Count();
            xfs.Add(new XElement(Ns + "xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", fontIndex),
                new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("applyFont", 1)));
            xfs.SetAttributeValue("count", xfs.Elements().Count());
            Write(archive, Styles, styles);
            Write(archive, NarrowSheet, Document("worksheet", $"""
                <cols><col min="2" max="2" width="35.36" customWidth="1"/></cols>
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="{largeStyle}"><v>1234567890123</v></c></row>
                </sheetData>
                """));
        }

        var output = Path.Combine(directory, "large_font_amount_out.xlsx");
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);

        using var zip = ZipFile.OpenRead(output);
        var column = Assert.Single(Read(zip, NarrowSheet).Root!.Element(Ns + "cols")!.Elements(Ns + "col"),
            node => (int)node.Attribute("min")! <= 2 && (int)node.Attribute("max")! >= 2);
        Assert.InRange((double)column.Attribute("width")!, 60, 255);
    }

    [Fact]
    public void 二百五十三字符源文件名默认保存时自动截断并成功落盘()
    {
        var longName = new string('a', 248) + ".xlsx";
        var source = MakeWorkbook(fileName: longName);
        var plan = new FileBatchPlanner().Plan(new BatchRequest(
            InputMode.Files, [source], null, false, null, FullMode));

        var output = Assert.Single(plan).OutputPath;
        Assert.True(Path.GetFileName(output).Length <= 250);
        Assert.EndsWith("_已排版.xlsx", output, StringComparison.Ordinal);
        new ExcelWorkbookFormatter().FormatFile(source, output, FullMode);
        Assert.True(File.Exists(output));
    }

    [Fact]
    public void 指定输出目录由规划到落盘统一使用已排版后缀()
    {
        var source = MakeWorkbook(fileName: "规划输出.xlsx");
        var outputRoot = Path.Combine(directory, "规划成果");
        var request = new BatchRequest(InputMode.Files, [source], null, false, outputRoot, FullMode);

        var operation = Assert.Single(new FileBatchPlanner().Plan(request));
        Assert.Equal(Path.Combine(outputRoot, "规划输出_已排版.xlsx"), operation.OutputPath);

        new ExcelWorkbookFormatter().FormatFile(operation.SourcePath, operation.OutputPath, FullMode);

        Assert.True(File.Exists(operation.OutputPath));
        new WorkbookIntegrityValidator().Validate(source, operation.OutputPath);
    }

    private string MakeWorkbook(int extraRows = 0, string fileName = "原表.xlsx")
    {
        var source = Path.Combine(directory, fileName);
        using var zip = ZipFile.Open(source, ZipArchiveMode.Create);
        var overrides = new Dictionary<string, string>
        {
            [Workbook] = "spreadsheetml.sheet.main+xml", [Styles] = "spreadsheetml.styles+xml",
            [Shared] = "spreadsheetml.sharedStrings+xml", [NarrowSheet] = "spreadsheetml.worksheet+xml",
            [WideSheet] = "spreadsheetml.worksheet+xml", [HiddenSheet] = "spreadsheetml.worksheet+xml", [Theme] = "theme+xml"
        };
        XNamespace contentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
        Write(zip, "[Content_Types].xml", new XDocument(new XElement(contentTypes + "Types",
            new XElement(contentTypes + "Default", new XAttribute("Extension", "rels"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(contentTypes + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
            overrides.Select(pair => new XElement(contentTypes + "Override", new XAttribute("PartName", "/" + pair.Key),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument." + pair.Value))))));
        Write(zip, "_rels/.rels", Relationships(("rId1", "officeDocument", Workbook)));
        Write(zip, "xl/_rels/workbook.xml.rels", Relationships(
            ("rId1", "worksheet", "worksheets/sheet1.xml"), ("rId2", "worksheet", "worksheets/sheet2.xml"),
            ("rId3", "worksheet", "worksheets/sheet3.xml"), ("rId4", "styles", "styles.xml"),
            ("rId5", "sharedStrings", "sharedStrings.xml"), ("rId6", "theme", "theme/theme1.xml")));
        Write(zip, Workbook, Document("workbook", $"""
            <bookViews><workbookView activeTab="0"/></bookViews>
            <sheets xmlns:r="{Rel}"><sheet name="窄表" sheetId="1" r:id="rId1"/><sheet name="宽表" sheetId="2" r:id="rId2"/>
              <sheet name="内部" sheetId="3" state="veryHidden" r:id="rId3"/></sheets>
            <definedNames><definedName name="_xlnm.Print_Area" localSheetId="1">'宽表'!$A$2:$N$2</definedName>
              <definedName name="_xlnm.Print_Titles" localSheetId="2">'内部'!$1:$1</definedName></definedNames><calcPr calcId="191029"/>
            """));
        Write(zip, Styles, Document("styleSheet", """
            <fonts count="2"><font><sz val="11"/><color rgb="FFFF0000"/><name val="微软雅黑"/></font>
              <font><b/><sz val="16"/><name val="Calibri"/><scheme val="major"/></font></fonts>
            <fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
              <fill><patternFill patternType="solid"><fgColor rgb="FF003060"/></patternFill></fill>
              <fill><patternFill patternType="solid"><fgColor rgb="FFEEF5FF"/></patternFill></fill></fills>
            <borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>
              <border><left/><right/><top/><bottom style="thick"><color rgb="FF00FF00"/></bottom><diagonal/></border></borders>
            <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
            <cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1"/>
              <xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
              <xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
              <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>
            <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
            """));
        Write(zip, Shared, Document("sst", """
            <si><r><rPr><b/><color rgb="FFFF0000"/></rPr><t>投资汇总表</t></r></si><si><t>合计</t></si>
            """));
        Write(zip, NarrowSheet, Document("worksheet", """
            <dimension ref="A1:E7"/>
            <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>
              <selection pane="bottomLeft" activeCell="A4" sqref="A4"/></sheetView></sheetViews>
            <sheetFormatPr defaultRowHeight="15"/>
            <cols><col min="1" max="5" width="13" customWidth="1"/></cols>
            <sheetData>
              <row r="1"><c r="A1" s="3" t="s"><v>0</v></c></row>
              <row r="2"><c r="A2" s="3" t="inlineStr"><is><r><rPr><color rgb="FF0000FF"/></rPr><t>项目</t></r></is></c>
                <c r="B2" t="inlineStr"><is><t>年度</t></is></c><c r="C2" t="inlineStr"><is><t>日期</t></is></c>
                <c r="D2" t="inlineStr"><is><t>财务资料</t></is></c></row>
              <row r="3"><c r="D3" t="inlineStr"><is><t>比例</t></is></c><c r="E3" t="inlineStr"><is><t>金额</t></is></c></row>
              <row r="4"><c r="A4" s="0"><v>1</v></c><c r="B4" s="0"><v>2024</v></c><c r="C4" s="1"><v>45292</v></c><c r="D4" s="2"><v>0.1</v></c><c r="E4" s="0"><v>1200.5</v></c></row>
              <row r="5"><c r="A5"><v>2</v></c><c r="E5"><v>0</v></c></row>
              <row r="6"><c r="A6"><v>3</v></c><c r="E6"><v>39.5</v></c></row>
              <row r="7"><c r="A7" t="s"><v>1</v></c><c r="D7" s="0"/><c r="E7"><f>SUM(E4:E6)</f><v>1240</v></c></row>
            </sheetData><mergeCells count="5"><mergeCell ref="A1:E1"/><mergeCell ref="A2:A3"/><mergeCell ref="B2:B3"/>
              <mergeCell ref="C2:C3"/><mergeCell ref="D2:E2"/></mergeCells>
            """));
        var wideRows = new StringBuilder("""<row r="2"><c r="A2"><v>11</v></c><c r="N2"><v>25</v></c></row>""");
        for (var row = 3; row < extraRows + 3; row++)
        {
            wideRows.Append($"""<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="N{row}"><v>21</v></c></row>""");
        }

        Write(zip, WideSheet, Document("worksheet", $"""
            <cols><col min="1" max="14" width="15" customWidth="1"/></cols><sheetData>{wideRows}</sheetData>
            <headerFooter differentOddEven="1"><oddHeader>&amp;C宽表</oddHeader><oddFooter>&amp;C自定义页脚</oddFooter><evenHeader>&amp;C偶数页</evenHeader></headerFooter>
            <colBreaks count="1" manualBreakCount="1"><brk id="7" min="0" max="1048575" man="1"/></colBreaks>
            """));
        Write(zip, HiddenSheet, Document("worksheet", """
            <sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row></sheetData>
            """));
        Write(zip, Theme, MakeTheme());
        return source;
    }

    private static XDocument AlternateContentWorksheet(string rows) =>
        XDocument.Parse($"""
            <worksheet xmlns="{Ns}" xmlns:mc="{OpenXmlPackageHelper.MarkupCompatibilityNs}"
              xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">
              <mc:AlternateContent>
                <mc:Choice Requires="x14ac"><sheetData>{rows}</sheetData></mc:Choice>
                <mc:Fallback><sheetData>{rows}</sheetData></mc:Fallback>
              </mc:AlternateContent>
            </worksheet>
            """);

    private static XDocument MakeTheme()
    {
        var colors = "dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink".Split(' ');
        XElement Solid() => new(Drawing + "solidFill", new XElement(Drawing + "schemeClr", new XAttribute("val", "phClr")));
        XElement FontGroup(string name) => new(Drawing + name,
            new XElement(Drawing + "latin", new XAttribute("typeface", "Calibri")),
            new XElement(Drawing + "ea", new XAttribute("typeface", "微软雅黑")),
            new XElement(Drawing + "cs", new XAttribute("typeface", "")));
        return new XDocument(new XElement(Drawing + "theme", new XAttribute("name", "原主题"),
            new XElement(Drawing + "themeElements",
                new XElement(Drawing + "clrScheme", new XAttribute("name", "原色"),
                    colors.Select(color => new XElement(Drawing + color, new XElement(Drawing + "srgbClr", new XAttribute("val", "000000"))))),
                new XElement(Drawing + "fontScheme", new XAttribute("name", "原字体"), FontGroup("majorFont"), FontGroup("minorFont")),
                new XElement(Drawing + "fmtScheme", new XAttribute("name", "原格式"),
                    new XElement(Drawing + "fillStyleLst", Enumerable.Range(0, 3).Select(_ => Solid())),
                    new XElement(Drawing + "lnStyleLst", Enumerable.Range(0, 3).Select(_ => new XElement(Drawing + "ln", Solid()))),
                    new XElement(Drawing + "effectStyleLst", Enumerable.Range(0, 3).Select(_ =>
                        new XElement(Drawing + "effectStyle", new XElement(Drawing + "effectLst")))),
                    new XElement(Drawing + "bgFillStyleLst", Enumerable.Range(0, 3).Select(_ => Solid()))))));
    }

    private static void Tamper(string path, string change)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        var part = change switch
        {
            "工作表顺序" or "sheetId" => Workbook,
            "共享文字" => Shared,
            "填充数量" or "字体索引" or "填充索引" or "边框索引" => Styles,
            _ => NarrowSheet
        };
        if (change == "无法解析")
        {
            using var entry = archive.GetEntry(part)!.Open();
            entry.SetLength(0);
            entry.Write("<worksheet><"u8);
            return;
        }

        var doc = Read(archive, part);
        var formula = doc.Descendants(Ns + "f").FirstOrDefault();
        var xf = doc.Root!.Element(Ns + "cellXfs")?.Element(Ns + "xf");
        switch (change)
        {
            case "工作表顺序":
                var sheets = doc.Root.Element(Ns + "sheets")!;
                var last = sheets.Elements().Last();
                last.Remove();
                sheets.AddFirst(last);
                break;
            case "sheetId": doc.Descendants(Ns + "sheet").First().SetAttributeValue("sheetId", 91); break;
            case "公式文本": formula!.Value = "SUM(E4:E5)"; break;
            case "公式类型": formula!.SetAttributeValue("t", "array"); break;
            case "公式组索引": formula!.SetAttributeValue("si", 3); break;
            case "公式区域": formula!.SetAttributeValue("ref", "E7:E8"); break;
            case "公式缓存值": Cell(doc, "E7").SetElementValue(Ns + "v", "99"); break;
            case "共享文字": doc.Descendants(Ns + "t").First().Value = "改了"; break;
            case "数值类型": Cell(doc, "A4").SetAttributeValue("t", "str"); break;
            case "填充数量": doc.Root.Element(Ns + "fills")!.Elements().Skip(1).Remove(); break;
            case "字体索引": xf!.SetAttributeValue("fontId", 999); break;
            case "填充索引": xf!.SetAttributeValue("fillId", 999); break;
            case "边框索引": xf!.SetAttributeValue("borderId", 999); break;
            case "空白单元格样式索引": Cell(doc, "D7").SetAttributeValue("s", 999); break;
        }

        Write(archive, part, doc);
    }

    private static void CheckPrintSettings(XDocument sheet, string orientation)
    {
        var view = sheet.Descendants(Ns + "sheetView").Single();
        Assert.Equal("0", Attr(view, "showZeros"));
        Assert.Equal("pageBreakPreview", Attr(view, "view"));
        Assert.Equal("1", Attr(sheet.Descendants(Ns + "pageSetUpPr").Single(), "fitToPage"));
        var options = sheet.Root!.Element(Ns + "printOptions")!;
        Assert.Equal("1", Attr(options, "horizontalCentered"));
        Assert.Equal("0", Attr(options, "gridLines"));
        var margins = sheet.Root.Element(Ns + "pageMargins")!;
        Assert.Equal(["0.5906", "0.5906", "0.7874", "1.1811", "0.3150", "0.3150"],
            new[] { "left", "right", "top", "bottom", "header", "footer" }.Select(name => Attr(margins, name)));
        var setup = sheet.Root.Element(Ns + "pageSetup")!;
        Assert.Equal("9", Attr(setup, "paperSize"));
        Assert.Equal(orientation, Attr(setup, "orientation"));
        Assert.Equal("1", Attr(setup, "fitToWidth"));
        Assert.Null(setup.Attribute("scale"));
        Assert.Null(setup.Attribute("paperWidth"));
        Assert.Null(setup.Attribute("paperHeight"));
    }

    private static (string? Format, string? Alignment) CellFormat(XDocument sheet, XDocument styles, string address)
    {
        var index = (int?)Cell(sheet, address).Attribute("s") ?? 0;
        var xf = styles.Root!.Element(Ns + "cellXfs")!.Elements().ElementAt(index);
        return (Attr(xf, "numFmtId"), (string?)xf.Element(Ns + "alignment")?.Attribute("horizontal"));
    }

    private static XElement FindName(IEnumerable<XElement> names, string sheet, string name) =>
        Assert.Single(names, node => Attr(node, "localSheetId") == sheet && Attr(node, "name") == name);

    private static XElement Cell(XDocument sheet, string address) =>
        sheet.Descendants(Ns + "c").Single(cell => Attr(cell, "r") == address);

    private static string? Attr(XElement element, string name) => (string?)element.Attribute(name);
    private static XDocument Read(ZipArchive zip, string path) => OpenXmlPackageHelper.LoadXmlEntry(zip, path);
    private static void Write(ZipArchive zip, string path, XDocument doc) => OpenXmlPackageHelper.SaveXmlEntry(zip, path, doc);

    private static XDocument Document(string root, string content) =>
        XDocument.Parse($"<{root} xmlns=\"{Ns}\">{content}</{root}>");

    private static XDocument Relationships(params (string Id, string Type, string Target)[] items) =>
        new(new XElement(PackageRel + "Relationships", items.Select(item => new XElement(PackageRel + "Relationship",
            new XAttribute("Id", item.Id), new XAttribute("Type", $"{Rel}/{item.Type}"), new XAttribute("Target", item.Target)))));

    private string[] TemporaryFiles() => Directory.GetFiles(directory, "*.tmp.xlsx", SearchOption.AllDirectories);

    public void Dispose() => Directory.Delete(directory, recursive: true);

    private sealed class ProgressLog : IProgress<BatchRunProgress>
    {
        public List<BatchRunProgress> Events { get; } = [];
        public void Report(BatchRunProgress value) => Events.Add(value);
    }

    private sealed class CancellingProgress : IProgress<BatchRunProgress>
    {
        private readonly CancellationTokenSource _cancellation;

        public CancellingProgress(CancellationTokenSource cancellation) => _cancellation = cancellation;

        public List<BatchRunProgress> Events { get; } = [];

        public void Report(BatchRunProgress value)
        {
            Events.Add(value);
            if (value.ProcessedCount == 1)
            {
                _cancellation.Cancel();
            }
        }
    }
}
