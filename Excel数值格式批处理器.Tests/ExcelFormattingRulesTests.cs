using Excel数值格式批处理器.Core;

namespace Excel数值格式批处理器.Tests;

public class ExcelFormattingRulesTests
{
    [Fact]
    public void 默认边框样式_应该是黑色细实线()
    {
        var style = ExcelFormattingRules.GetDefaultBorderStyle();

        Assert.Equal(1, style.LineStyle);
        Assert.Equal(2, style.Weight);
        Assert.Equal(0, style.ColorIndex);
    }

    [Fact]
    public void 处理模式枚举_应该支持数值和边框组合()
    {
        var processingMode = ProcessingMode.NumberFormat | ProcessingMode.BorderUniform;

        Assert.True(ExcelFormattingRules.IncludesNumberFormat(processingMode));
        Assert.True(ExcelFormattingRules.IncludesBorderUniform(processingMode));
    }

    [Fact]
    public void 空处理模式_不应该命中任何处理项()
    {
        Assert.False(ExcelFormattingRules.IncludesNumberFormat(ProcessingMode.None));
        Assert.False(ExcelFormattingRules.IncludesBorderUniform(ProcessingMode.None));
    }

    [Fact]
    public void 边框模式枚举_应该包含整块重画和仅修正已有边框()
    {
        Assert.Equal(BorderUniformMode.AllUsedRangeBorders, BorderUniformMode.AllUsedRangeBorders);
        Assert.Equal(BorderUniformMode.ExistingBordersOnly, BorderUniformMode.ExistingBordersOnly);
    }

    [Fact]
    public void 纯数字单元格_应该需要格式化()
    {
        var cell = new CellInspectionInfo(CellValueKind.Number, false, false, false, "#,##0");

        var result = ExcelFormattingRules.ShouldFormat(cell);

        Assert.True(result);
    }

    [Fact]
    public void 公式结果为数字_应该需要格式化()
    {
        var cell = new CellInspectionInfo(CellValueKind.Number, true, false, false, "0.00");

        var result = ExcelFormattingRules.ShouldFormat(cell);

        Assert.True(result);
    }

    [Fact]
    public void 日期值_不应该格式化()
    {
        var cell = new CellInspectionInfo(CellValueKind.Number, false, true, false, "yyyy-mm-dd");

        var result = ExcelFormattingRules.ShouldFormat(cell);

        Assert.False(result);
    }

    [Theory]
    [InlineData("yyyy-mm-dd")]
    [InlineData("m/d/yyyy")]
    [InlineData("yyyy年m月d日")]
    [InlineData("[$-F800]dddd, mmmm dd, yyyy")]
    [InlineData("m:ss")]
    [InlineData("[mm]:ss")]
    [InlineData("[$-F400]")]
    public void 日期格式_不应该格式化(string numberFormat)
    {
        var cell = new CellInspectionInfo(CellValueKind.Number, false, false, false, numberFormat);

        var result = ExcelFormattingRules.ShouldFormat(cell);

        Assert.False(result);
    }

    [Theory]
    [InlineData("#,##0.00")]
    [InlineData("#,##0.00;-#,##0.00")]
    [InlineData("0.00%")]
    [InlineData("0.00\"小时\"")]
    [InlineData("0.00\\m")]
    [InlineData("[Red][<=0]0.00")]
    public void 非日期数字格式_应该继续格式化(string numberFormat)
    {
        var cell = new CellInspectionInfo(CellValueKind.Number, false, false, false, numberFormat);

        var result = ExcelFormattingRules.ShouldFormat(cell);

        Assert.True(result);
    }

    [Fact]
    public void 普通数字目标格式_应该是无符号两位小数货币格式()
    {
        var result = ExcelFormattingRules.GetTargetNumberFormat();

        Assert.Equal("#,##0.00;-#,##0.00", result);
    }

    [Fact]
    public void 排版规则_应提供百分比字体颜色和纸张设置()
    {
        Assert.Equal("0.00%", ExcelFormattingRules.GetTargetPercentageFormat());
        Assert.Equal("宋体", ExcelFormattingRules.GetTargetChineseFontName());
        Assert.Equal("Times New Roman", ExcelFormattingRules.GetTargetWesternFontName());
        Assert.Equal("FF000000", ExcelFormattingRules.GetPureBlackHex());
        Assert.Equal(9, ExcelFormattingRules.A4PaperSize);
        Assert.Equal(0.70, ExcelFormattingRules.PortraitScaleThreshold);
        Assert.Equal(1.15, ExcelFormattingRules.SinglePageHeightTolerance);
        Assert.Equal("&C&\"Times New Roman,常规\"&9第 &P 页，共 &N 页", ExcelFormattingRules.DefaultFooterText);
    }

    [Fact]
    public void 页边距_应按厘米设置并能换算为英寸()
    {
        Assert.Equal(2.0, ExcelFormattingRules.GetTargetTopMarginCentimeters());
        Assert.Equal(3.0, ExcelFormattingRules.GetTargetBottomMarginCentimeters());
        Assert.Equal(1.5, ExcelFormattingRules.GetTargetLeftMarginCentimeters());
        Assert.Equal(1.5, ExcelFormattingRules.GetTargetRightMarginCentimeters());
        Assert.Equal(0.8, ExcelFormattingRules.GetTargetHeaderMarginCentimeters());
        Assert.Equal(0.8, ExcelFormattingRules.GetTargetFooterMarginCentimeters());
        Assert.Equal(0.7874, ExcelFormattingRules.GetTargetTopMarginInches(), 4);
        Assert.Equal(1.1811, ExcelFormattingRules.GetTargetBottomMarginInches(), 4);
        Assert.Equal(0.5906, ExcelFormattingRules.GetTargetLeftMarginInches(), 4);
        Assert.Equal(0.5906, ExcelFormattingRules.GetTargetRightMarginInches(), 4);
        Assert.Equal(0.3150, ExcelFormattingRules.GetTargetHeaderMarginInches(), 4);
        Assert.Equal(0.3150, ExcelFormattingRules.GetTargetFooterMarginInches(), 4);
    }

    [Theory]
    [InlineData(9, false, true)]
    [InlineData(10, false, true)]
    [InlineData(11, false, false)]
    [InlineData(13, false, false)]
    [InlineData(14, true, false)]
    [InlineData(18, true, false)]
    [InlineData(22, true, false)]
    [InlineData(23, false, false)]
    [InlineData(44, false, false)]
    [InlineData(45, true, false)]
    [InlineData(47, true, false)]
    [InlineData(48, false, false)]
    [InlineData(54, false, false)]
    [InlineData(55, true, false)]
    [InlineData(58, true, false)]
    [InlineData(59, false, false)]
    public void 内置格式编号_应准确区分日期与百分比(int id, bool isDate, bool isPercentage)
    {
        Assert.Equal(isDate, ExcelFormattingRules.IsBuiltInDateFormatId(id));
        Assert.Equal(isPercentage, ExcelFormattingRules.IsBuiltInPercentageFormatId(id));
    }

    [Theory]
    [InlineData("本年度", true)]
    [InlineData("序号", true)]
    [InlineData("凭证号", true)]
    [InlineData("人员数量", true)]
    [InlineData("2024年金额", false)]
    [InlineData("年度金额", false)]
    [InlineData("数量合计", false)]
    [InlineData("期数（元）", false)]
    [InlineData("期数(万元)", false)]
    [InlineData("年度余额", false)]
    [InlineData(null, false)]
    public void 非金额表头_应排除非金额列并保留金额列(string? text, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.IsNonMonetaryHeaderText(text));
    }

    [Theory]
    [InlineData(CellValueKind.Text)]
    [InlineData(CellValueKind.Empty)]
    [InlineData(CellValueKind.Boolean)]
    [InlineData(CellValueKind.Error)]
    public void 非数字类型_不应该格式化(CellValueKind valueKind)
    {
        var cell = new CellInspectionInfo(valueKind, false, false, false, "General");

        var result = ExcelFormattingRules.ShouldFormat(cell);

        Assert.False(result);
    }
}
