using System.Xml.Linq;
using Excel数值格式批处理器.Core;
using Excel数值格式批处理器.Core.Analysis;

namespace Excel数值格式批处理器.Tests;

public sealed class HeaderAndColumnAnalyzerTests
{
    [Fact]
    public void 空白表_应返回空边界()
    {
        var analysis = new HeaderAndColumnAnalyzer().Analyze(Worksheet(""), []);

        Assert.True(analysis.Bounds.IsEmpty);
        Assert.Equal((0, 0), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Empty(analysis.ExcludedColumns);
        Assert.Empty(analysis.ColumnHeaders);
    }

    [Fact]
    public void 有值的合并区应计入边界_空样式空文本与空合并区应忽略()
    {
        var worksheet = Worksheet("""
            <row r="4"><c r="C4"><v>0</v></c></row>
            <row r="20">
              <c r="A20" s="1"/>
              <c r="X20" s="1"><v/></c>
              <c r="Y20" t="s"><v>0</v></c>
              <c r="Z20" t="inlineStr"><is><t>   </t></is></c>
              <c r="AA20" t="str"><v/></c>
            </row>
            <row r="1048576"><c r="XFD1048576" s="1"/></row>
            """, "C4:F6", "A20:J21", "X20:X22");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, [""]);

        Assert.Equal(new SheetBounds(4, 6, 3, 6, false), analysis.Bounds);
    }

    [Fact]
    public void 无缓存公式布尔与错误值_应纳入边界()
    {
        var worksheet = Worksheet("""
            <row r="2"><c r="C2"><f t="shared" si="0"/></c></row>
            <row r="5"><c r="E5" t="b"><v>0</v></c></row>
            <row r="12"><c r="I12" t="e"><v>#DIV/0!</v></c></row>
            """, "E5:J6");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal(new SheetBounds(2, 12, 3, 10, false), analysis.Bounds);
    }

    [Fact]
    public void 缺省的行号和单元格引用_应按出现位置推断()
    {
        var worksheet = Worksheet("""
            <row r="13"><c/><c><v>0</v></c></row>
            <row><c r="D14"/><c><v>1</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal(new SheetBounds(13, 14, 2, 5, false), analysis.Bounds);
    }

    [Fact]
    public void 多级表头_应跳过大标题和单位说明并继承合并父表头的文字()
    {
        var worksheet = Worksheet("""
            <row r="1">
              <c r="A1" t="inlineStr"><is><t>竣工财务决算附表</t></is></c>
              <c r="K1" t="str"><v>附表一</v></c>
            </row>
            <row r="2"><c r="A2" t="str"><v>编制单位及金额单位说明</v></c></row>
            <row r="3">
              <c r="A3" t="str"><v>序号</v></c>
              <c r="B3" t="s"><v>0</v></c>
              <c r="D3" t="str"><v>数量</v></c>
              <c r="F3" t="str"><v>审核金额（元）</v></c>
              <c r="G3" t="str"><v>凭证号</v></c>
              <c r="H3" t="str"><v>天数</v></c>
            </row>
            <row r="4">
              <c r="B4" t="str"><v>期初</v></c>
              <c r="C4" t="str"><v>期末</v></c>
              <c r="D4" t="str"><v>登记</v></c>
              <c r="E4" t="str"><v>合计</v></c>
            </row>
            <row r="5"><c r="A5"><v>1</v></c><c r="F5"><v>100.50</v></c></row>
            """, "A1:G1", "A3:A4", "B3:C3", "D3:E3", "F3:F4", "G3:G4", "H3:H4");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, ["年度"]);

        Assert.Equal((3, 4), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal("序号", analysis.ColumnHeaders[1]);
        Assert.Equal("年度 期末", analysis.ColumnHeaders[3]);
        Assert.Equal("数量 合计", analysis.ColumnHeaders[5]);
        Assert.Equal("审核金额（元）", analysis.ColumnHeaders[6]);
        Assert.Equal([1, 2, 3, 4, 7, 8], analysis.ExcludedColumns.Order());
    }

    [Fact]
    public void 横向父表头_下一级应继承父标题且到数值数据行前结束()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>凭证号</v></c><c r="B1" t="str"><v>数量</v></c></row>
            <row r="2"><c r="B2" t="str"><v>当期</v></c><c r="C2" t="str"><v>累计</v></c></row>
            <row r="3"><c r="A3" t="str"><v>记-01</v></c><c r="B3"><v>5</v></c><c r="C3"><v>50</v></c></row>
            """, "B1:C1");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal("数量 累计", analysis.ColumnHeaders[3]);
        Assert.Equal([1, 2, 3], analysis.ExcludedColumns.Order());
    }

    [Fact]
    public void 无合并的复合表头_下行填补上行列空位时应一起识别()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="D1" t="str"><v>审核金额</v></c></row>
            <row r="2"><c r="B2" t="str"><v>年度</v></c><c r="C2" t="str"><v>数量</v></c></row>
            <row r="3"><c r="B3"><v>2024</v></c><c r="C3"><v>5</v></c><c r="D3"><v>100</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal([2, 3], analysis.ExcludedColumns.Order());
    }

    [Fact]
    public void 无合并的金额单位行_应纳入表头并优先按金额判断()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>数量</v></c></row>
            <row r="2"><c r="B2" t="str"><v>（万元）</v></c></row>
            <row r="3"><c r="A3" t="str"><v>材料</v></c><c r="B3"><v>10.35</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal("数量 （万元）", analysis.ColumnHeaders[2]);
        Assert.Empty(analysis.ExcludedColumns);
    }

    [Fact]
    public void 单行表头_应识别内联富文本并保留下面的全字符数据行()
    {
        var worksheet = Worksheet("""
            <row r="1">
              <c r="A1" t="inlineStr"><is><r><t>会计</t></r><r><t>期间</t></r></is></c>
              <c r="B1" t="str"><v>2024年金额</v></c>
            </row>
            <row r="2"><c r="A2" t="str"><v>年初</v></c><c r="B2" t="str"><v>尚无金额</v></c></row>
            <row r="3"><c r="A3" t="str"><v>年末</v></c><c r="B3"><v>1550.23</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal("会计期间", analysis.ColumnHeaders[1]);
        Assert.Equal([1], analysis.ExcludedColumns.Order());
    }

    [Fact]
    public void 复合表头最大深度_应从首个有效行计算六行上限()
    {
        var worksheet = Worksheet("""
            <row r="4"><c r="A4" t="str"><v>项目</v></c><c r="B4" t="str"><v>账面金额</v></c></row>
            """, "A4:A12", "B4:B12");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((4, 9), (analysis.HeaderStartRow, analysis.HeaderEndRow));
    }

    [Theory]
    [InlineData(14, 14)]
    [InlineData(15, 0)]
    public void 表头搜索_只检查从首个有效行算起的前十行(int row, int expected)
    {
        var worksheet = Worksheet($"""
            <row r="5"><c r="A5" t="str"><v>表前标题</v></c></row>
            <row r="{row}"><c r="A{row}" t="str"><v>项目</v></c><c r="B{row}" t="str"><v>金额</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((expected, expected), (analysis.HeaderStartRow, analysis.HeaderEndRow));
    }

    [Fact]
    public void 无表头_首列从一开始严格递增且有至少三值时应排除()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="B1"><v>1</v></c><c r="C1"><v>1</v></c></row>
            <row r="2"><c r="B2"><v>3</v></c><c r="C2"><v>2</v></c></row>
            <row r="3"><c r="B3" s="1"/><c r="C3"><v>3</v></c></row>
            <row r="5"><c r="B5"><v>8</v></c><c r="C5"><v>4</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((0, 0), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal([2], analysis.ExcludedColumns.Order());
    }

    [Theory]
    [InlineData("100.5", "200.0", "300.0")]
    [InlineData("2", "3", "4")]
    [InlineData("1", "2", "2")]
    [InlineData("1", "3", "2")]
    [InlineData("1", "2.5", "3")]
    [InlineData("1", "0", "3")]
    [InlineData("1", "", "3")]
    public void 非纯首列序号_不得自动排除(string first, string second, string third)
    {
        var worksheet = Worksheet($"""
            <row r="1"><c r="A1"><v>{first}</v></c></row>
            <row r="2"><c r="A2"><v>{second}</v></c></row>
            <row r="3"><c r="A3"><v>{third}</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Empty(analysis.ExcludedColumns);
    }

    [Theory]
    [InlineData("合计", 3, true, true)]
    [InlineData("小计", 3, true, true)]
    [InlineData("总计", 3, true, true)]
    [InlineData("合计", 2, true, false)]
    [InlineData("小计", 3, false, false)]
    public void 首列序号_仅在至少三个序号之后允许表尾合计(string label, int serialCount, bool atEnd, bool excluded)
    {
        var serialRows = string.Concat(Enumerable.Range(1, serialCount)
            .Select(i => $"<row r=\"{i}\"><c r=\"A{i}\"><v>{i}</v></c></row>"));
        var totalRow = serialCount + 1;
        var trailingRow = atEnd ? "" : $"<row r=\"{totalRow + 1}\"><c r=\"A{totalRow + 1}\"><v>{totalRow}</v></c></row>";
        var worksheet = Worksheet($"""
            {serialRows}
            <row r="{totalRow}"><c r="A{totalRow}" t="s"><v>0</v></c><c r="B{totalRow}"><v>100</v></c></row>
            {trailingRow}
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, [label]);

        Assert.Equal(excluded, analysis.ExcludedColumns.Contains(1));
    }

    [Fact]
    public void 首列包含有值文本_即使另有三个递增数值也不得自动排除()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1"><v>1</v></c></row>
            <row r="2"><c r="A2"><v>2</v></c></row>
            <row r="3"><c r="A3" t="inlineStr"><is><t>3</t></is></c></row>
            <row r="4"><c r="A4"><v>4</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Empty(analysis.ExcludedColumns);
    }

    [Fact]
    public void 已收到取消请求_应立即中止分析()
    {
        var cancellationToken = new CancellationToken(canceled: true);

        Assert.Throws<OperationCanceledException>(() =>
            new HeaderAndColumnAnalyzer().Analyze(Worksheet(""), [], cancellationToken));
    }

    private static XDocument Worksheet(string rows, params string[] mergeReferences)
    {
        var worksheet = XDocument.Parse($"""
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <sheetData>{rows}</sheetData>
            </worksheet>
            """, LoadOptions.PreserveWhitespace);
        if (mergeReferences.Length > 0)
        {
            var ns = worksheet.Root!.Name.Namespace;
            worksheet.Root.Add(new XElement(ns + "mergeCells",
                mergeReferences.Select(reference => new XElement(ns + "mergeCell", new XAttribute("ref", reference)))));
        }

        return worksheet;
    }
}
