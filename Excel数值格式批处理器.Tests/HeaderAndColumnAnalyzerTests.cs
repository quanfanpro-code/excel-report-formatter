using System.Xml.Linq;
using Excel数值格式批处理器.Core;
using Excel数值格式批处理器.Core.Analysis;
using Excel数值格式批处理器.Core.OpenXml;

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
    public void 数字年份表头应保护序号行次并读出年份列名()
    {
        var worksheet = Worksheet("""
            <row r="1">
              <c r="A1" t="str"><v>序号</v></c><c r="B1" t="str"><v>项目</v></c><c r="C1" t="str"><v>行次</v></c>
              <c r="D1"><v>2024</v></c><c r="E1"><v>2025</v></c>
            </row>
            <row r="3"><c r="A3"><v>1</v></c><c r="C3"><v>10</v></c><c r="D3"><v>1000</v></c><c r="E3"><v>2000</v></c></row>
            <row r="4"><c r="A4"><v>2</v></c><c r="C4"><v>20</v></c><c r="D4"><v>3000</v></c></row>
            <row r="5"><c r="A5"><v>3</v></c><c r="C5"><v>30</v></c><c r="D5"><v>4000</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal([1, 3], analysis.ExcludedColumns.Order());
        Assert.Equal("2024", analysis.ColumnHeaders[4]);
        Assert.Equal("2025", analysis.ColumnHeaders[5]);
    }

    [Theory]
    [InlineData("各年度支出", "B1:D1", 2023, 2024, 2025, 2)]
    [InlineData("分栏", "B1:D1", 1, 2, 3, 2)]
    [InlineData("审核金额", "B1:D1", 12, 8, 30, 1)]
    [InlineData("审核金额", "B1:D1", 2024, 2000, 1988, 2)]
    [InlineData("审核金额", "B1:D1", 2, 3, 4, 1)]
    [InlineData("审核金额", "B1:D1", 2, 1, 3, 1)]
    [InlineData("分年度投资", null, 2023, 2024, 2025, 2)]
    [InlineData("分栏", null, 1, 2, 3, 1)]
    public void 数字子表头按合并关系年份范围和栏次顺序判断(string group, string? merge, int first, int second, int third, int end)
    {
        var worksheet = Worksheet($"""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>{group}</v></c>
              {(merge is null ? """<c r="D1" t="str"><v>投资金额</v></c>""" : "")}</row>
            <row r="2"><c r="B2"><v>{first}</v></c><c r="C2"><v>{second}</v></c><c r="D2"><v>{third}</v></c></row>
            <row r="3"><c r="B3"><v>1000</v></c><c r="C3"><v>2000</v></c><c r="D3"><v>3000</v></c></row>
            """, merge is null ? [] : [merge]);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, end), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        if (end == 2)
        {
            Assert.Equal(merge is null ? $"{second}" : $"{group} {second}", analysis.ColumnHeaders[3]);
        }
    }

    [Fact]
    public void 一文字配连续年份表头应准确识别且合并审核金额下年份区间金额明细不被误吞()
    {
        var yearHeaderSheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1"><v>2024</v></c><c r="C1"><v>2025</v></c></row>
            <row r="2"><c r="A2" t="str"><v>办公费</v></c><c r="B2"><v>1000</v></c><c r="C2"><v>2000</v></c></row>
            """);
        var yearResult = new HeaderAndColumnAnalyzer().Analyze(yearHeaderSheet, []);
        Assert.Equal((1, 1), (yearResult.HeaderStartRow, yearResult.HeaderEndRow));

        var amountDetailSheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>审核金额</v></c></row>
            <row r="2"><c r="A2" t="str"><v>材料</v></c><c r="B2"><v>2024</v></c><c r="C2"><v>2000</v></c><c r="D2"><v>1988</v></c></row>
            """, ["B1:D1"]);
        var detailResult = new HeaderAndColumnAnalyzer().Analyze(amountDetailSheet, []);
        Assert.Equal((1, 1), (detailResult.HeaderStartRow, detailResult.HeaderEndRow));
    }

    [Fact]
    public void 并列多个合并父表头各自下方的连续年份应识别为二级表头()
    {
        var sheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>实收金额</v></c><c r="D1" t="str"><v>结存金额</v></c></row>
            <row r="2"><c r="B2"><v>2024</v></c><c r="C2"><v>2025</v></c><c r="D2"><v>2024</v></c><c r="E2"><v>2025</v></c></row>
            <row r="3"><c r="A3" t="str"><v>材料</v></c><c r="B3"><v>100</v></c><c r="C3"><v>200</v></c><c r="D3"><v>300</v></c><c r="E3"><v>400</v></c></row>
            """, ["A1:A2", "B1:C1", "D1:E1"]);

        var result = new HeaderAndColumnAnalyzer().Analyze(sheet, []);

        Assert.Equal((1, 2), (result.HeaderStartRow, result.HeaderEndRow));
        Assert.Empty(result.ExcludedColumns);
    }

    [Theory]
    [InlineData("各年度支出", "n", "2023", "2024")]
    [InlineData("按年份汇总", "str", "2024年", "2025年")]
    [InlineData("分月份收入", "str", "1月", "2月")]
    [InlineData("分月份收入", "str", "11月", "12月")]
    [InlineData("各期间投入", "str", "Q1", "Q4")]
    [InlineData("各期间投入", "str", "一季度", "四季度")]
    [InlineData("各年度支出", "str", "1900", "2100年")]
    public void 跨列父表头下的具体期间列应参与金额格式化(string group, string cellType, string first, string second)
    {
        var worksheet = Worksheet($"""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>{group}</v></c></row>
            <row r="2"><c r="B2" t="{cellType}"><v>{first}</v></c><c r="C2" t="{cellType}"><v>{second}</v></c></row>
            <row r="3"><c r="B3"><v>1000</v></c><c r="C3"><v>2000</v></c></row>
            """, "B1:C1");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal($"{group} {first}", analysis.ColumnHeaders[2]);
        Assert.Equal($"{group} {second}", analysis.ColumnHeaders[3]);
        Assert.Empty(analysis.ExcludedColumns);
    }

    [Fact]
    public void 跨列父表头下只有左侧填有具体年份时也应识别子表头()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>按年份汇总</v></c></row>
            <row r="2"><c r="B2" t="str"><v>2024年</v></c></row>
            <row r="3"><c r="B3"><v>1000</v></c><c r="C3"><v>2000</v></c></row>
            """, "B1:C1");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal("按年份汇总 2024年", analysis.ColumnHeaders[2]);
        Assert.Equal([3], analysis.ExcludedColumns.Order());
    }

    [Fact]
    public void 三层表头的具体期间应继承上层跨列分组关系()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>各期间投入</v></c></row>
            <row r="2"><c r="B2" t="str"><v>计划</v></c><c r="C2" t="str"><v>实际</v></c></row>
            <row r="3"><c r="B3" t="str"><v>Q2</v></c><c r="C3" t="str"><v>三季度</v></c></row>
            <row r="4"><c r="B4"><v>1000</v></c><c r="C4"><v>2000</v></c></row>
            """, "A1:A3", "B1:C1");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 3), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal("各期间投入 计划 Q2", analysis.ColumnHeaders[2]);
        Assert.Empty(analysis.ExcludedColumns);
    }

    [Theory]
    [InlineData("分年度统计", "笔数")]
    [InlineData("按期间费用", "天数")]
    [InlineData("分年度统计", "编号")]
    [InlineData("分年度统计", "2024年笔数")]
    [InlineData("分年度投资", "2")]
    [InlineData("各年度支出", "1899")]
    [InlineData("各年度支出", "2101年")]
    [InlineData("分月份收入", "0月")]
    [InlineData("分月份收入", "13月")]
    [InlineData("各期间投入", "Q5")]
    public void 跨列父表头下非具体期间的排除列仍受保护(string group, string leaf)
    {
        var worksheet = Worksheet($"""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>{group}</v></c></row>
            <row r="2"><c r="B2" t="str"><v>{leaf}</v></c><c r="C2" t="str"><v>2024年</v></c></row>
            <row r="3"><c r="B3"><v>20</v></c><c r="C3"><v>2000</v></c></row>
            """, "B1:C1");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal([2], analysis.ExcludedColumns.Order());
    }

    [Fact]
    public void 单行表头的年度和月份列仍应排除()
    {
        var worksheet = Worksheet("""
            <row r="1">
              <c r="A1" t="str"><v>年度</v></c><c r="B1" t="str"><v>月份</v></c><c r="C1" t="str"><v>金额</v></c>
            </row>
            <row r="2"><c r="A2"><v>2024</v></c><c r="B2"><v>12</v></c><c r="C2"><v>1000</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal([1, 2], analysis.ExcludedColumns.Order());
    }

    [Theory]
    [InlineData("<v>12345.67</v>", 50000)]
    [InlineData("<v>2024.5</v>", 2025)]
    [InlineData("<v>377821107</v>", 2025)]
    [InlineData("<f>2023+1</f><v>2024</v>", 2025)]
    [InlineData("<v>12</v>", 2024)]
    public void 含小整数小数大额整数或公式缓存值的数据行不是表头(string cellValue, int otherValue)
    {
        var worksheet = Worksheet($"""
            <row r="1"><c r="A1" t="str"><v>财务部</v></c><c r="B1" t="str"><v>张三</v></c>
              <c r="C1">{cellValue}</c><c r="D1"><v>{otherValue}</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((0, 0), (analysis.HeaderStartRow, analysis.HeaderEndRow));
    }

    [Theory]
    [InlineData(12, 8, 30)]
    [InlineData(1, 2, 3)]
    public void 合并父表头下混有项目名称的小整数行是数据行(int first, int second, int third)
    {
        var worksheet = Worksheet($"""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>审核金额</v></c></row>
            <row r="2"><c r="A2" t="str"><v>材料</v></c>
              <c r="B2"><v>{first}</v></c><c r="C2"><v>{second}</v></c><c r="D2"><v>{third}</v></c></row>
            """, "B1:D1");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
    }

    [Fact]
    public void 无关的纵向合并不应把小整数数据行并入表头()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c>
              <c r="D1" t="str"><v>金额</v></c></row>
            <row r="2"><c r="B2"><v>1</v></c><c r="C2"><v>2</v></c><c r="D2"><v>3</v></c></row>
            """, "A1:A2");

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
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

    [Fact]
    public void 跨年度超过五年的年份表头仍应识别并保护年份和序号()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>序号</v></c><c r="B1" t="str"><v>项目</v></c>
              <c r="C1"><v>2019</v></c><c r="D1"><v>2025</v></c></row>
            <row r="2"><c r="A2"><v>1</v></c><c r="B2" t="str"><v>材料</v></c><c r="C2"><v>100</v></c><c r="D2"><v>200</v></c></row>
            <row r="3"><c r="A3"><v>2</v></c><c r="B3" t="str"><v>人工</v></c><c r="C3"><v>300</v></c><c r="D3"><v>400</v></c></row>
            <row r="4"><c r="A4"><v>3</v></c><c r="B4" t="str"><v>合计</v></c><c r="C4"><v>400</v></c><c r="D4"><v>600</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal("2019", analysis.ColumnHeaders[3]);
        Assert.Equal("2025", analysis.ColumnHeaders[4]);
        Assert.Contains(1, analysis.ExcludedColumns);
        Assert.DoesNotContain(3, analysis.ExcludedColumns);
        Assert.DoesNotContain(4, analysis.ExcludedColumns);
    }

    [Fact]
    public void 最左列明确写审核金额时不得因数据为一二三而被当作序号排除()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>审核金额</v></c><c r="B1" t="str"><v>项目</v></c></row>
            <row r="2"><c r="A2"><v>1</v></c><c r="B2" t="str"><v>材料</v></c></row>
            <row r="3"><c r="A3"><v>2</v></c><c r="B3" t="str"><v>人工</v></c></row>
            <row r="4"><c r="A4"><v>3</v></c><c r="B4" t="str"><v>合计</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.DoesNotContain(1, analysis.ExcludedColumns);
    }

    [Fact]
    public void 同页第二段子表头应分段识别并保护凭证号列()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>支出金额</v></c></row>
            <row r="2"><c r="A2" t="str"><v>建筑</v></c><c r="B2"><v>518</v></c></row>
            <row r="12"><c r="A12" t="str"><v>项目</v></c><c r="B12" t="str"><v>凭证号</v></c></row>
            <row r="13"><c r="A13" t="str"><v>建筑</v></c><c r="B13" s="1"><v>15</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        var block = Assert.Single(analysis.HeaderBlocks, item => item.StartRow == 12);
        Assert.Equal(12, block.EndRow);
        Assert.Contains(2, block.ExcludedColumns);

        var styles = XDocument.Parse($"""
            <styleSheet xmlns="{OpenXmlPackageHelper.SpreadsheetNs}">
              <numFmts count="1"><numFmt numFmtId="167" formatCode="000000"/></numFmts>
              <cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="167"/></cellXfs>
            </styleSheet>
            """);
        new NumberFormatRewriter().RewriteWorksheet(worksheet, styles, analysis, new Dictionary<int, double>());
        Assert.Equal("1", (string?)worksheet.Descendants(OpenXmlPackageHelper.SpreadsheetNs + "c")
            .Single(cell => (string?)cell.Attribute("r") == "B13").Attribute("s"));
        Assert.NotEqual("1", (string?)worksheet.Descendants(OpenXmlPackageHelper.SpreadsheetNs + "c")
            .Single(cell => (string?)cell.Attribute("r") == "B2").Attribute("s"));
    }

    [Fact]
    public void 表前信息行不得压过下方含标准业务列名的真实表头()
    {
        var worksheet = Worksheet("""
            <row r="1">
              <c r="A1" t="str"><v>编制单位</v></c><c r="B1" t="str"><v>公开样本单位</v></c>
              <c r="C1" t="str"><v>日期</v></c><c r="D1" t="str"><v>2025-12-31</v></c>
              <c r="E1" t="str"><v>币种</v></c><c r="F1" t="str"><v>人民币</v></c>
              <c r="G1" t="str"><v>单位</v></c><c r="H1" t="str"><v>元</v></c>
            </row>
            <row r="2">
              <c r="A2" t="str"><v>科目编码</v></c><c r="B2" t="str"><v>科目名称</v></c>
              <c r="C2" t="str"><v>期初余额</v></c><c r="D2" t="str"><v>借方发生额</v></c>
              <c r="E2" t="str"><v>贷方发生额</v></c><c r="F2" t="str"><v>期末余额</v></c>
              <c r="G2" t="str"><v>凭证字号</v></c><c r="H2" t="str"><v>会计年月</v></c>
            </row>
            <row r="3">
              <c r="A3"><v>1001</v></c><c r="B3" t="str"><v>库存现金</v></c>
              <c r="C3"><v>1000</v></c><c r="D3"><v>500</v></c><c r="E3"><v>200</v></c>
              <c r="F3"><v>1300</v></c><c r="G3"><v>1002</v></c><c r="H3"><v>202511</v></c>
            </row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((2, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Contains(1, analysis.ExcludedColumns);
        Assert.Contains(7, analysis.ExcludedColumns);
        Assert.Contains(8, analysis.ExcludedColumns);
        Assert.DoesNotContain(3, analysis.ExcludedColumns);
    }

    [Fact]
    public void 横向具体年度对比金额列不得命中年度排除规则()
    {
        var worksheet = Worksheet("""
            <row r="1">
              <c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>2025年度</v></c>
              <c r="C1" t="str"><v>2024年度</v></c>
            </row>
            <row r="2">
              <c r="A2" t="str"><v>主营业务收入</v></c><c r="B2"><v>8523512.55</v></c>
              <c r="C2"><v>8746580.55</v></c>
            </row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Empty(analysis.ExcludedColumns);
    }

    [Fact]
    public void 前导补零编号格式原样保留不改成两位小数金额()
    {
        var worksheet = Worksheet("""
            <row r="1">
              <c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>单据号</v></c>
              <c r="C1" t="str"><v>金额</v></c>
            </row>
            <row r="2">
              <c r="A2" t="str"><v>甲</v></c><c r="B2" s="1"><v>1002</v></c><c r="C2"><v>100</v></c>
            </row>
            """);
        var styles = XDocument.Parse($"""
            <styleSheet xmlns="{OpenXmlPackageHelper.SpreadsheetNs}">
              <numFmts count="1"><numFmt numFmtId="167" formatCode="000000"/></numFmts>
              <cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="167"/></cellXfs>
            </styleSheet>
            """);
        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);
        Assert.DoesNotContain(2, analysis.ExcludedColumns);

        new NumberFormatRewriter().RewriteWorksheet(worksheet, styles, analysis, new Dictionary<int, double>());

        Assert.Equal("1", (string?)worksheet.Descendants(OpenXmlPackageHelper.SpreadsheetNs + "c")
            .Single(cell => (string?)cell.Attribute("r") == "B2").Attribute("s"));
        Assert.NotEqual("0", (string?)worksheet.Descendants(OpenXmlPackageHelper.SpreadsheetNs + "c")
            .Single(cell => (string?)cell.Attribute("r") == "C2").Attribute("s"));
    }

    [Fact]
    public void 金额单位元信息行不得压过下方业务表头()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>金额单位：元</v></c><c r="B1" t="str"><v>币种：人民币</v></c></row>
            <row r="2"><c r="A2" t="str"><v>科目编码</v></c><c r="B2" t="str"><v>期初余额</v></c></row>
            <row r="3"><c r="A3"><v>1001</v></c><c r="B3"><v>1000</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((2, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
    }

    [Fact]
    public void 首段本币金额表头不得被当作表前说明行()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>本币金额：人民币</v></c><c r="B1" t="str"><v>备注</v></c></row>
            <row r="2"><c r="A2"><v>12345</v></c><c r="B2" t="str"><v>甲</v></c></row>
            <row r="5"><c r="A5" t="str"><v>科目编码</v></c><c r="B5" t="str"><v>科目名称</v></c>
              <c r="C5" t="str"><v>期初余额</v></c></row>
            <row r="6"><c r="A6"><v>1001</v></c><c r="B6" t="str"><v>库存现金</v></c><c r="C6"><v>100</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Equal("本币金额：人民币", analysis.ColumnHeaders[1]);
        Assert.DoesNotContain(1, analysis.ExcludedColumns);
    }

    [Fact]
    public void 表前只有日期和单位时仍应让下方业务表头胜出()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>日期</v></c><c r="B1" t="str"><v>2025-12-31</v></c>
              <c r="C1" t="str"><v>单位</v></c><c r="D1" t="str"><v>元</v></c></row>
            <row r="2"><c r="A2" t="str"><v>科目编码</v></c><c r="B2" t="str"><v>科目名称</v></c>
              <c r="C2" t="str"><v>期初余额</v></c><c r="D2" t="str"><v>分摊系数</v></c>
              <c r="E2" t="str"><v>分摊金额</v></c></row>
            <row r="3"><c r="A3"><v>1001</v></c><c r="B3" t="str"><v>库存现金</v></c>
              <c r="C3"><v>1000</v></c><c r="D3"><v>0.0049</v></c><c r="E3"><v>490000</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((2, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Contains(1, analysis.ExcludedColumns);
        Assert.Contains(4, analysis.ExcludedColumns);
        Assert.DoesNotContain(3, analysis.ExcludedColumns);
        Assert.DoesNotContain(5, analysis.ExcludedColumns);
    }

    [Fact]
    public void 明确金额列使用补零格式时仍应按金额列排版()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>收入金额</v></c></row>
            <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="1"><v>100234</v></c></row>
            """);
        var styles = XDocument.Parse($"""
            <styleSheet xmlns="{OpenXmlPackageHelper.SpreadsheetNs}">
              <numFmts count="1"><numFmt numFmtId="167" formatCode="000000"/></numFmts>
              <cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="167"/></cellXfs>
            </styleSheet>
            """);
        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        new NumberFormatRewriter().RewriteWorksheet(worksheet, styles, analysis, new Dictionary<int, double>());

        var styleIndex = (int)worksheet.Descendants(OpenXmlPackageHelper.SpreadsheetNs + "c")
            .Single(cell => (string?)cell.Attribute("r") == "B2").Attribute("s")!;
        var formatId = (string)styles.Root!.Element(OpenXmlPackageHelper.SpreadsheetNs + "cellXfs")!
            .Elements(OpenXmlPackageHelper.SpreadsheetNs + "xf").ElementAt(styleIndex)
            .Attribute("numFmtId")!;
        var formatCode = styles.Root.Element(OpenXmlPackageHelper.SpreadsheetNs + "numFmts")!
            .Elements(OpenXmlPackageHelper.SpreadsheetNs + "numFmt")
            .Single(node => (string?)node.Attribute("numFmtId") == formatId)
            .Attribute("formatCode")!.Value;
        Assert.Equal("#,##0.00;-#,##0.00", formatCode);
    }

    [Fact]
    public void 首列直接以具体年度开头时不得因数据为一二三而当作序号排除()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>2025年度</v></c><c r="B1" t="str"><v>2024年度</v></c></row>
            <row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>100</v></c></row>
            <row r="3"><c r="A3"><v>2</v></c><c r="B3"><v>200</v></c></row>
            <row r="4"><c r="A4"><v>3</v></c><c r="B4"><v>300</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Empty(analysis.ExcludedColumns);
    }

    [Fact]
    public void 首列具体年度排名应保持整数序号()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>2025年排名</v></c><c r="B1" t="str"><v>项目</v></c><c r="C1" t="str"><v>金额</v></c></row>
            <row r="2"><c r="A2"><v>1</v></c><c r="B2" t="str"><v>甲</v></c><c r="C2"><v>100</v></c></row>
            <row r="3"><c r="A3"><v>2</v></c><c r="B3" t="str"><v>乙</v></c><c r="C3"><v>200</v></c></row>
            <row r="4"><c r="A4"><v>3</v></c><c r="B4" t="str"><v>丙</v></c><c r="C4"><v>300</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Contains(1, analysis.ExcludedColumns);
        Assert.DoesNotContain(3, analysis.ExcludedColumns);
    }

    [Fact]
    public void 金额列隐藏负数区段格式时不得被补零金额逻辑改写()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>项目</v></c><c r="B1" t="str"><v>金额</v></c></row>
            <row r="2"><c r="A2" t="str"><v>甲</v></c><c r="B2" s="1"><v>-123456</v></c></row>
            """);
        var styles = XDocument.Parse($"""
            <styleSheet xmlns="{OpenXmlPackageHelper.SpreadsheetNs}">
              <numFmts count="1"><numFmt numFmtId="167" formatCode="000000;;000000"/></numFmts>
              <cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="167"/></cellXfs>
            </styleSheet>
            """);
        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);
        Assert.DoesNotContain(2, analysis.ExcludedColumns);

        new NumberFormatRewriter().RewriteWorksheet(worksheet, styles, analysis, new Dictionary<int, double>());

        Assert.Equal("1", (string?)worksheet.Descendants(OpenXmlPackageHelper.SpreadsheetNs + "c")
            .Single(cell => (string?)cell.Attribute("r") == "B2").Attribute("s"));
        Assert.Equal("000000;;000000", (string?)styles.Descendants(OpenXmlPackageHelper.SpreadsheetNs + "numFmt")
            .Single(node => (string?)node.Attribute("numFmtId") == "167").Attribute("formatCode"));
    }

    [Fact]
    public void 编制日期元信息行不得压过下方客户代码表头()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>编制日期</v></c><c r="B1" t="str"><v>2025-12-31</v></c></row>
            <row r="2"><c r="A2" t="str"><v>客户代码</v></c><c r="B2" t="str"><v>名称</v></c><c r="C2" t="str"><v>金额</v></c></row>
            <row r="3"><c r="A3"><v>1001</v></c><c r="B3" t="str"><v>公开客户</v></c><c r="C3"><v>1000</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((2, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Contains(1, analysis.ExcludedColumns);
        Assert.DoesNotContain(3, analysis.ExcludedColumns);
    }

    [Fact]
    public void 编制人姓名元信息行不得压过下方客户代码表头()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>编制人</v></c><c r="B1" t="str"><v>张三</v></c></row>
            <row r="2"><c r="A2" t="str"><v>客户代码</v></c><c r="B2" t="str"><v>名称</v></c><c r="C2" t="str"><v>金额</v></c></row>
            <row r="3"><c r="A3"><v>1001</v></c><c r="B3" t="str"><v>公开客户</v></c><c r="C3"><v>1000</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((2, 2), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Contains(1, analysis.ExcludedColumns);
        Assert.DoesNotContain(3, analysis.ExcludedColumns);
    }

    [Fact]
    public void 首段编制人与客户代码同列名行应识别为真实表头()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>编制人</v></c><c r="B1" t="str"><v>客户代码</v></c>
              <c r="C1" t="str"><v>完成值</v></c></row>
            <row r="2"><c r="A2" t="str"><v>张三</v></c><c r="B2"><v>1001</v></c><c r="C2"><v>1000</v></c></row>
            <row r="3"><c r="A3" t="str"><v>李四</v></c><c r="B3"><v>1002</v></c><c r="C3"><v>2000</v></c></row>
            <row r="5"><c r="A5" t="str"><v>项目</v></c><c r="B5" t="str"><v>金额</v></c></row>
            <row r="6"><c r="A6" t="str"><v>材料</v></c><c r="B6"><v>500</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Contains(2, analysis.ExcludedColumns);
        Assert.DoesNotContain(3, analysis.ExcludedColumns);
        Assert.Contains(analysis.HeaderBlocks, block => block.StartRow == 5);
    }

    [Fact]
    public void 两段表首段独立字段列名行应识别为真实表头()
    {
        var worksheet = Worksheet("""
            <row r="1"><c r="A1" t="str"><v>日期</v></c><c r="B1" t="str"><v>单位</v></c>
              <c r="C1" t="str"><v>数量</v></c><c r="D1" t="str"><v>完成值</v></c></row>
            <row r="2"><c r="A2" t="str"><v>2025-01-01</v></c><c r="B2" t="str"><v>元</v></c>
              <c r="C2"><v>10</v></c><c r="D2"><v>1000</v></c></row>
            <row r="3"><c r="A3" t="str"><v>2025-01-02</v></c><c r="B3" t="str"><v>元</v></c>
              <c r="C3"><v>20</v></c><c r="D3"><v>2000</v></c></row>
            <row r="5"><c r="A5" t="str"><v>项目</v></c><c r="B5" t="str"><v>金额</v></c></row>
            <row r="6"><c r="A6" t="str"><v>材料</v></c><c r="B6"><v>500</v></c></row>
            """);

        var analysis = new HeaderAndColumnAnalyzer().Analyze(worksheet, []);

        Assert.Equal((1, 1), (analysis.HeaderStartRow, analysis.HeaderEndRow));
        Assert.Contains(3, analysis.ExcludedColumns);
        Assert.DoesNotContain(4, analysis.ExcludedColumns);
        Assert.Contains(analysis.HeaderBlocks, block => block.StartRow == 5);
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
