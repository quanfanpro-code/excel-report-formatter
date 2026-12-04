using Excel数值格式批处理器.Core;

namespace Excel数值格式批处理器.Tests;

public class ExcelFormattingRulesTests
{
    [Fact]
    public void 规则不再暴露废弃的排版方法和类型()
    {
        var rules = typeof(ExcelFormattingRules);
        var obsolete = new[]
        {
            rules.GetMethod("GetTargetFitToHeight"),
            rules.GetMethod("GetDefaultBorderStyle"),
            rules.GetMethod("ShouldFormat"),
            (System.Reflection.MemberInfo?)rules.Assembly.GetType($"{rules.Namespace}.BorderStyleOptions"),
            rules.Assembly.GetType($"{rules.Namespace}.CellValueKind"),
            rules.Assembly.GetType($"{rules.Namespace}.CellInspectionInfo")
        };

        Assert.All(obsolete, member => Assert.Null(member));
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

    [Theory]
    [InlineData("yyyy-mm-dd")]
    [InlineData("m/d/yyyy")]
    [InlineData("yyyy年m月d日")]
    [InlineData("[$-F800]dddd, mmmm dd, yyyy")]
    [InlineData("m:ss")]
    [InlineData("[mm]:ss")]
    [InlineData("[$-F400]")]
    public void 识别日期和累计时间格式(string numberFormat)
    {
        Assert.True(ExcelFormattingRules.IsDateNumberFormat(numberFormat));
    }

    [Theory]
    [InlineData("#,##0.00")]
    [InlineData("#,##0.00;-#,##0.00")]
    [InlineData("0.00%")]
    [InlineData("0.00\"小时\"")]
    [InlineData("0.00\\m")]
    [InlineData("[Red][<=0]0.00")]
    public void 非日期格式不会触发日期保护(string numberFormat)
    {
        Assert.False(ExcelFormattingRules.IsDateNumberFormat(numberFormat));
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
        Assert.Equal("&C&\"Times New Roman,Regular\"&9第 &P 页，共 &N 页", ExcelFormattingRules.DefaultFooterText);
    }

    [Theory]
    [InlineData("0.00%", true, false)]
    [InlineData("0%", true, false)]
    [InlineData("0.00\"%\"", false, true)]
    [InlineData("0.00\\%", false, true)]
    [InlineData("#,##0.00\"%\"", false, true)]
    [InlineData("[>=1]0.00\"%\";0.00%", false, true)]
    [InlineData("0.00％", false, true)]
    [InlineData("0.00\"％\"", false, true)]
    [InlineData("#,##0.00", false, false)]
    public void 百分比格式_应区分乘100百分号与文字百分号(string format, bool isScalingPercent, bool hasLiteralPercent)
    {
        Assert.Equal(isScalingPercent, ExcelFormattingRules.IsPercentageNumberFormat(format));
        Assert.Equal(hasLiteralPercent, ExcelFormattingRules.HasLiteralPercentSign(format));
    }

    [Theory]
    [InlineData("#,##0.00", 0)]
    [InlineData("#,##0.00,", 1)]
    [InlineData("#,##0.00,,", 2)]
    [InlineData("#,##0,.00", 1)]
    [InlineData("#,##0,,.00", 2)]
    [InlineData("#,##0,,", 2)]
    [InlineData("#,##0.00,[Red]", 1)]
    [InlineData("[Red]#,##0.00", 0)]
    [InlineData("[Red]#,##0,.00", 1)]
    [InlineData("0.00\"元,千\"", 0)]
    [InlineData("0.00\\,", 0)]
    [InlineData("0.00;[Red]#,##0.00", 0)]
    public void 单位缩放逗号_只识别数字占位符之后的未转义逗号(string format, int expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.CountUnitScalingCommas(format));
        Assert.Equal(expected > 0, ExcelFormattingRules.HasUnitScalingCommas(format));
    }

    [Theory]
    [InlineData("#,##0.00,", 1)]
    [InlineData("#,##0.00,,", 2)]
    [InlineData("#,##0.00,;[Red]-#,##0.00,", 1)]
    [InlineData("#,##0.00,;[Red]-#,##0.00,,", 1)]
    [InlineData("#,##0.00", 0)]
    [InlineData(null, 0)]
    public void 单位缩放显示估算按单段取最小逗号数(string? format, int expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.GetUnitScalingCommaCount(format));
    }

    [Theory]
    [InlineData(";;;", true)]
    [InlineData(";", true)]
    [InlineData(";;", true)]
    [InlineData("\"\"", true)]
    [InlineData("[Red];;;", true)]
    [InlineData("[Red];;;@", true)]
    [InlineData("", false)]
    [InlineData("General", false)]
    [InlineData("0.00", false)]
    [InlineData("0.00;;;", true)]
    [InlineData("0.00;;0.00", true)]
    [InlineData(";0.00", true)]
    [InlineData(";0.00;0.00", true)]
    [InlineData("0.00;[Red][<0] \"\";0.00", true)]
    [InlineData("#,##0.00;-#,##0.00;", false)]
    [InlineData("0.00;\"未列示;金额\";0.00", false)]
    [InlineData(@"0.00;\;;0.00", false)]
    [InlineData("#,##0.00", false)]
    [InlineData("0.00%", false)]
    [InlineData("yyyy-mm-dd", false)]
    public void 隐藏格式识别_不得把分号空区段当成普通空格式(string format, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.IsHiddenNumberFormat(format));
    }

    [Theory]
    [InlineData("0.00", true)]
    [InlineData("#,##0.00", true)]
    [InlineData("\"元\"", false)]
    [InlineData("[Red]", false)]
    [InlineData(";;;", false)]
    [InlineData("0.00\"元\"", true)]
    public void 数字占位符识别_应跳过引号和方括号(string format, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.ContainsDigitPlaceholder(format));
    }

    [Theory]
    [InlineData("审核金额", true)]
    [InlineData("支出金额（千元）", true)]
    [InlineData("费用", true)]
    [InlineData("项目", false)]
    [InlineData("凭证号", false)]
    [InlineData("费用编码", false)]
    [InlineData("人员数量", false)]
    public void 明确金额列名_优先于序号启发式(string header, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.IsExplicitMonetaryHeaderText(header));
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
    [InlineData("电话费", false)]
    [InlineData("手机费", false)]
    [InlineData("年度费用", false)]
    [InlineData("  办公电话维修费金额  ", false)]
    [InlineData(" 办公电话（元） ", false)]
    [InlineData("办公电话(元)", false)]
    [InlineData("办公电话（万元）", false)]
    [InlineData("办公电话(万元)", false)]
    [InlineData("成本中心代码", true)]
    [InlineData("费用编码", true)]
    [InlineData("资产编号", true)]
    [InlineData("成本行次", true)]
    [InlineData("附注", true)]
    [InlineData("注释", true)]
    [InlineData("备注", true)]
    [InlineData("联系电话", true)]
    [InlineData("手机号", true)]
    [InlineData("电话", true)]
    [InlineData("年度", true)]
    [InlineData("天数", true)]
    [InlineData("费用编码（元）说明", true)]
    [InlineData("备注金额说明", true)]
    [InlineData("会计年月", true)]
    [InlineData("会计期间", true)]
    [InlineData("凭证字号", true)]
    [InlineData("字号", true)]
    [InlineData("科目编码", true)]
    [InlineData("科目代码", true)]
    [InlineData("分摊系数", true)]
    [InlineData("系数", true)]
    [InlineData("权重", true)]
    [InlineData("比例系数", true)]
    [InlineData("折旧年限", true)]
    [InlineData("使用年限", true)]
    [InlineData("摊销年限", true)]
    [InlineData("年限", true)]
    [InlineData("证件号", true)]
    [InlineData("身份证号", true)]
    [InlineData("信用代码", true)]
    [InlineData("税号", true)]
    [InlineData("银行账号", true)]
    [InlineData("分摊金额", false)]
    [InlineData("分摊系数金额", false)]
    [InlineData("成本分摊系数", true)]
    [InlineData("费用分摊系数", true)]
    [InlineData("收入确认年限", true)]
    [InlineData("成本金额", false)]
    [InlineData("费用合计", false)]
    [InlineData("所属年度", true)]
    [InlineData("会计年度", true)]
    [InlineData("年份", true)]
    [InlineData("2025年度", false)]
    [InlineData("2024年度", false)]
    [InlineData("2025年", false)]
    [InlineData("2024年1-12月", false)]
    [InlineData("2025年度（审定）", false)]
    [InlineData("2024年笔数", true)]
    [InlineData("2025年排名", true)]
    [InlineData("2025年名次", true)]
    [InlineData("2025年排序", true)]
    [InlineData("2025年顺位", true)]
    [InlineData(" \t ", false)]
    [InlineData(null, false)]
    public void 非金额表头_应排除非金额列并保留金额列(string? text, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.IsNonMonetaryHeaderText(text));
    }

    [Theory]
    [InlineData("0000", true)]
    [InlineData("000", true)]
    [InlineData("000000", true)]
    [InlineData("00000000", true)]
    [InlineData("[Blue]000000", true)]
    [InlineData("\"编号\"000000", true)]
    [InlineData("0000;0000", true)]
    [InlineData("0000;", true)]
    [InlineData("0", false)]
    [InlineData("0000.00", false)]
    [InlineData("0,000", false)]
    [InlineData("0000%", false)]
    [InlineData("#,##0.00", false)]
    [InlineData("0000;-0000", false)]
    [InlineData("0000-0000", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void 纯前导补零编号格式应被识别并保护(string? format, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.IsZeroPaddedNumberFormat(format));
    }

    [Theory]
    [InlineData("2025年度", true)]
    [InlineData("2024年", true)]
    [InlineData("2025年度（审定）", true)]
    [InlineData("年度", false)]
    [InlineData("所属年度", false)]
    [InlineData("项目", false)]
    [InlineData(null, false)]
    public void 具体四位年份列名应识别为横向年度金额列(string? text, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.ContainsSpecificYearLabel(text));
    }

    [Theory]
    [InlineData("2025年度", true)]
    [InlineData("2024年金额", true)]
    [InlineData("2025年排名", false)]
    [InlineData("2025年名次", false)]
    [InlineData("2025年数量", false)]
    [InlineData("2025年编码", false)]
    [InlineData("年度", false)]
    [InlineData(null, false)]
    public void 具体年份横向列_先排除明确非金额词(string? text, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.IsSpecificYearAmountHeader(text));
    }

    [Theory]
    [InlineData("0%", true)]
    [InlineData("0.000%;-0.000%", true)]
    [InlineData("#,##0.00;-#,##0.00", false)]
    [InlineData(null, false)]
    public void 识别自定义百分比数字格式(string? numberFormat, bool expected)
    {
        Assert.Equal(expected, ExcelFormattingRules.IsPercentageNumberFormat(numberFormat));
    }
}
