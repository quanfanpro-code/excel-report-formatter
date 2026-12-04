using System.Xml.Linq;
using Excel数值格式批处理器.Core;
using Excel数值格式批处理器.Core.Analysis;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Tests;

public sealed class A4PageLayoutAnalyzerTests
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;

    [Fact]
    public void 列宽保护只拓宽目标列并保留同区间其他列宽度()
    {
        var sheet = Worksheet("""<cols><col min="1" max="3" width="8" customWidth="1"/></cols><sheetData/>""");

        var widened = new ColumnWidthProtector().Widen(sheet, new Dictionary<int, double> { [2] = 12.5 });

        Assert.Equal(1, widened);
        var columns = sheet.Root!.Element(Ns + "cols")!.Elements(Ns + "col").ToArray();
        Assert.Equal(3, columns.Length);
        Assert.Equal((1, 1, 8d), (int.Parse((string)columns[0].Attribute("min")!), int.Parse((string)columns[0].Attribute("max")!),
            double.Parse((string)columns[0].Attribute("width")!)));
        Assert.Equal((2, 2, 12.5d), (int.Parse((string)columns[1].Attribute("min")!), int.Parse((string)columns[1].Attribute("max")!),
            double.Parse((string)columns[1].Attribute("width")!)));
        Assert.Equal((3, 3, 8d), (int.Parse((string)columns[2].Attribute("min")!), int.Parse((string)columns[2].Attribute("max")!),
            double.Parse((string)columns[2].Attribute("width")!)));
    }

    [Theory]
    [InlineData(75, 75)]
    [InlineData(300, 255)]
    public void 列宽保护允许大字号所需宽度并遵守表格上限(double required, double expected)
    {
        var sheet = Worksheet("""<cols><col min="2" max="2" width="35.36"/></cols><sheetData/>""");

        Assert.Equal(1, new ColumnWidthProtector().Widen(sheet, new Dictionary<int, double> { [2] = required }));
        var column = Assert.Single(sheet.Descendants(Ns + "col"));
        Assert.Equal(expected, (double)column.Attribute("width")!);
    }

    [Theory]
    [InlineData(4, 13.4, 30, PageOrientation.Portrait, 1)]
    [InlineData(4, 13.4, 100, PageOrientation.Portrait, 0)]
    [InlineData(1, 130.162, 20, PageOrientation.Portrait, 1)]
    [InlineData(1, 130.164, 20, PageOrientation.Landscape, 1)]
    [InlineData(15, 14.2857142857, 54, PageOrientation.Landscape, 1)]
    [InlineData(15, 14.2857142857, 56, PageOrientation.Landscape, 0)]
    public void 依据列宽和缩放后行高决定方向及页数(int columns, double width, int rows, PageOrientation orientation, int fitHeight)
    {
        var plan = Analyze(FormattableString.Invariant(
            $"""<cols><col min="1" max="{columns}" width="{width}"/></cols><sheetData/>"""),
            new SheetBounds(1, rows, 1, columns, false));

        Assert.Equal(orientation, plan.Orientation);
        Assert.Equal(fitHeight, plan.FitToHeight);
        Assert.Equal(1, plan.FitToWidth);
        Assert.Equal(columns * width * 5.6, plan.EstimatedContentWidthPoints, 6);
        Assert.Equal(rows * 15, plan.EstimatedContentHeightPoints);
        Assert.Equal(510.24 / plan.EstimatedContentWidthPoints, plan.PortraitScaleRatio, 8);
    }

    [Fact]
    public void 宽度优先取列设置并按实际内容估算缺失列_高度计入间隔行()
    {
        var plan = Analyze("""
            <sheetFormatPr defaultRowHeight="20"/>
            <cols><col min="1" max="1" width="12"/><col min="4" max="4" hidden="true" width="100"/></cols>
            <sheetData>
              <row r="1" ht="30"><c r="A1" t="str"><v>显式列宽优先</v></c><c r="B1" t="s"><v>0</v></c></row>
              <row r="2" hidden="1" ht="99"><c r="F2"><v>12</v></c></row>
              <row r="4"><c r="C4" t="inlineStr"><is><r><t>abcdefghijklmnopqrstuvwxyz</t></r><r><t>abcdefghijklmnopqrstuvwxyz</t></r></is></c><c r="F4"><v>123</v></c></row>
            </sheetData>
            """, new SheetBounds(1, 4, 1, 6, false), sharedStrings: ["中文字符A"]);

        Assert.Equal((12 + 11 + 50 + 0 + 9 + 9) * 5.6, plan.EstimatedContentWidthPoints, 8);
        Assert.Equal(70d, plan.EstimatedContentHeightPoints);
    }

    [Theory]
    [InlineData("表2-1 投资汇总表", "'表2-1 投资汇总表'")]
    [InlineData("A'B", "'A''B'")]
    public void 生成正确的打印区域和重复标题(string sheetName, string prefix)
    {
        var plan = Analyze("<sheetData/>", new SheetBounds(1, 30, 1, 6, false), sheetName, 3);

        Assert.Equal($"{prefix}!$A$1:$F$30", plan.PrintAreaFormula);
        Assert.Equal($"{prefix}!$1:$3", plan.PrintTitlesFormula);
    }

    [Fact]
    public void 默认隐藏的间隔行不应把短表推到多页()
    {
        var plan = Analyze("""
            <sheetFormatPr defaultRowHeight="20" zeroHeight="1"/>
            <sheetData>
              <row r="1" hidden="0" ht="30"><c r="A1"><v>1</v></c></row>
              <row r="100" hidden="0" ht="20"><c r="A100"><v>2</v></c></row>
            </sheetData>
            """, new SheetBounds(1, 100, 1, 1, false));

        Assert.Equal(50d, plan.EstimatedContentHeightPoints);
        Assert.Equal(1, plan.FitToHeight);
    }

    [Fact]
    public void 已有打印区时重复表头只取区内行且无法安全判定时保留原设置()
    {
        var sheet = Worksheet("""
            <sheetData>
              <row r="1"><c r="A1" t="str"><v>内部备注一</v></c></row>
              <row r="5"><c r="A5" t="str"><v>项目</v></c><c r="B5" t="str"><v>金额</v></c></row>
              <row r="6"><c r="A6" t="str"><v>甲</v></c><c r="B6"><v>100</v></c></row>
            </sheetData>
            """);
        var analysis = new ColumnAnalysisResult(new SheetBounds(1, 6, 1, 2, false), 5, 5,
            new HashSet<int>(), new Dictionary<int, string>());

        var inside = new A4PageLayoutAnalyzer().Analyze("明细", sheet, [], analysis,
            existingPrintAreaBounds: new SheetBounds(5, 95, 1, 2, false));
        Assert.Equal("'明细'!$5:$5", inside.PrintTitlesFormula);

        var outside = new A4PageLayoutAnalyzer().Analyze("明细", sheet, [], analysis,
            existingPrintAreaBounds: new SheetBounds(6, 95, 1, 2, false));
        Assert.Null(outside.PrintTitlesFormula);

        // 打印区外前四行即使看起来像表头，也必须从打印区首行重新识别。
        var misleading = Worksheet("""
            <sheetData>
              <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
              <row r="2"><c r="A2" t="str"><v>内部备注</v></c></row>
              <row r="5"><c r="A5" t="str"><v>项目</v></c><c r="B5" t="str"><v>金额</v></c></row>
              <row r="6"><c r="A6" t="str"><v>甲</v></c><c r="B6"><v>100</v></c></row>
            </sheetData>
            """);
        var wrongHeader = new ColumnAnalysisResult(new SheetBounds(1, 6, 1, 2, false), 1, 1,
            new HashSet<int>(), new Dictionary<int, string>());
        var rescanned = new A4PageLayoutAnalyzer().Analyze("明细", misleading, [], wrongHeader,
            existingPrintAreaBounds: new SheetBounds(5, 95, 1, 2, false));
        Assert.Equal("'明细'!$5:$5", rescanned.PrintTitlesFormula);
    }

    [Fact]
    public void 多个不连续打印区无法安全判定重复表头时不强加()
    {
        var sheet = Worksheet("""
            <sheetData>
              <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
              <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2"><v>100</v></c></row>
            </sheetData>
            """);
        var analysis = new ColumnAnalysisResult(new SheetBounds(1, 2, 1, 2, false), 1, 1,
            new HashSet<int>(), new Dictionary<int, string>());

        var plan = new A4PageLayoutAnalyzer().Analyze("明细", sheet, [], analysis,
            existingPrintAreas: [new SheetBounds(1, 2, 1, 2, false), new SheetBounds(4, 5, 1, 2, false)]);

        Assert.Null(plan.PrintTitlesFormula);
    }

    [Fact]
    public void 打印区整列和整行地址应解析为实际数据范围()
    {
        var workbook = XDocument.Parse($"""
            <workbook xmlns="{OpenXmlPackageHelper.SpreadsheetNs}">
              <definedNames>
                <definedName name="_xlnm.Print_Area" localSheetId="0">'明细'!$A:$B</definedName>
                <definedName name="_xlnm.Print_Area" localSheetId="1">'明细'!$1:$50</definedName>
              </definedNames>
            </workbook>
            """);
        var used = new SheetBounds(3, 80, 2, 5, false);

        var columns = PrintLayoutRewriter.TryReadExistingPrintAreas(workbook, 0, used);
        Assert.Equal([new SheetBounds(3, 80, 1, 2, false)], columns);

        var rows = PrintLayoutRewriter.TryReadExistingPrintAreas(workbook, 1, used);
        Assert.Equal([new SheetBounds(1, 50, 2, 5, false)], rows);
    }
    [Fact]
    public void 空表不生成打印名称并使用默认布局()
    {
        var plan = Analyze("<sheetData/>", new SheetBounds(0, 0, 0, 0, true));

        Assert.Null(plan.PrintAreaFormula);
        Assert.Null(plan.PrintTitlesFormula);
        Assert.Equal(PageOrientation.Portrait, plan.Orientation);
        Assert.Equal(1, plan.FitToWidth);
        Assert.Equal(0, plan.FitToHeight);
    }

    [Fact]
    public void 无显式打印区但带图表时保留默认打印范围并仍设置重复表头()
    {
        var plan = Analyze("""
            <sheetData>
              <row r="1"><c r="A1" t="str"><v>月份</v></c><c r="B1" t="str"><v>金额</v></c></row>
              <row r="2"><c r="A2" t="str"><v>1月</v></c><c r="B2"><v>100</v></c></row>
            </sheetData>
            <drawing/>
            """, new SheetBounds(1, 2, 1, 2, false), headerEnd: 1);

        Assert.Null(plan.PrintAreaFormula);
        Assert.Equal("'明细'!$1:$1", plan.PrintTitlesFormula);
        Assert.Equal(PageOrientation.Portrait, plan.Orientation);
        // 带绘图时绝不能按数据区把整张表压成一页高，否则下方图表会把文字压到几磅。
        Assert.Equal(0, plan.FitToHeight);
    }

    [Fact]
    public void 第一百二十行有图表或图片时不得按数据行数压成一页高()
    {
        var rows = string.Concat(Enumerable.Range(1, 4)
            .Select(row => $"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c><c r=\"B{row}\"><v>{row * 100}</v></c></row>"));
        var plan = Analyze($"""
            <sheetData>{rows}</sheetData>
            <drawing/>
            """, new SheetBounds(1, 120, 1, 2, false));

        Assert.Equal(1, plan.FitToWidth);
        Assert.Equal(0, plan.FitToHeight);
    }

    [Fact]
    public void 没有需要写入的定义名时不创建空的定义名容器()
    {
        var workbook = XDocument.Parse($"""<workbook xmlns="{OpenXmlPackageHelper.SpreadsheetNs}"><sheets/></workbook>""");

        new PrintLayoutRewriter().EnsureDefinedNames(workbook, 0,
            new A4PagePlan(PageOrientation.Portrait, 1, 0, 0, 0, 1, null, null));

        Assert.Null(workbook.Root!.Element(Ns + "definedNames"));
    }

    [Fact]
    public void 已取消时停止分析()
    {
        Assert.Throws<OperationCanceledException>(() => new A4PageLayoutAnalyzer().Analyze(
            "明细", Worksheet("<sheetData/>"), [], new ColumnAnalysisResult(default, 0, 0, new HashSet<int>(), new Dictionary<int, string>()),
            new CancellationToken(canceled: true)));
    }

    [Fact]
    public void 读取工作表默认列宽与已有打印区域决定A4方向()
    {
        var wideDefault = Analyze(
            """<sheetFormatPr defaultColWidth="55" defaultRowHeight="15"/><sheetData><row r="1"><c r="A1" t="str"><v>短</v></c><c r="B1" t="str"><v>短</v></c><c r="C1" t="str"><v>短</v></c></row></sheetData>""",
            new SheetBounds(1, 1, 1, 3, false));
        Assert.Equal(PageOrientation.Landscape, wideDefault.Orientation);

        var narrowPrintArea = new A4PageLayoutAnalyzer().Analyze(
            "明细",
            Worksheet("""<sheetData><row r="1"><c r="A1" t="str"><v>项</v></c><c r="B1"><v>100</v></c></row><row r="2"><c r="Z2" t="str"><v>表外内部备注</v></c></row></sheetData>"""),
            [],
            new ColumnAnalysisResult(new SheetBounds(1, 2, 1, 26, false), 1, 1, new HashSet<int>(), new Dictionary<int, string>()),
            existingPrintAreaBounds: new SheetBounds(1, 2, 1, 2, false));
        Assert.Equal(PageOrientation.Portrait, narrowPrintArea.Orientation);
    }

    [Fact]
    public void 多块不连续窄打印区域逐块计算宽度不因中间空列切换为横向()
    {
        var plan = new A4PageLayoutAnalyzer().Analyze(
            "明细",
            Worksheet("""
                <sheetData>
                  <row r="1"><c r="A1" t="str"><v>左表</v></c><c r="B1"><v>100</v></c><c r="X1" t="str"><v>右表</v></c><c r="Y1"><v>200</v></c></row>
                  <row r="2"><c r="A2" t="str"><v>合计</v></c><c r="B2"><v>100</v></c><c r="X2" t="str"><v>合计</v></c><c r="Y2"><v>200</v></c></row>
                </sheetData>
                """),
            [],
            new ColumnAnalysisResult(new SheetBounds(1, 2, 1, 25, false), 1, 1, new HashSet<int>(), new Dictionary<int, string>()),
            existingPrintAreas: [new SheetBounds(1, 2, 1, 2, false), new SheetBounds(1, 2, 24, 25, false)]);

        Assert.Equal(PageOrientation.Portrait, plan.Orientation);
        Assert.Equal(0, plan.FitToHeight);
    }

    private static A4PagePlan Analyze(string content, SheetBounds bounds, string sheetName = "明细", int headerEnd = 0,
        IReadOnlyList<string>? sharedStrings = null) =>
        new A4PageLayoutAnalyzer().Analyze(sheetName, Worksheet(content), sharedStrings ?? [],
            new ColumnAnalysisResult(bounds, headerEnd == 0 ? 0 : 1, headerEnd, new HashSet<int>(), new Dictionary<int, string>()));

    private static XDocument Worksheet(string content) =>
        XDocument.Parse($"""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{content}</worksheet>""");
}
