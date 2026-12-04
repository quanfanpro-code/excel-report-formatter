using System.Text.RegularExpressions;

namespace Excel数值格式批处理器.Core;

public static class ExcelFormattingRules
{
    public const int A4PaperSize = 9;
    public const double PortraitScaleThreshold = 0.70d;
    public const double SinglePageHeightTolerance = 1.15d;
    public const string DefaultFooterText = "&C&\"Times New Roman,常规\"&9第 &P 页，共 &N 页";

    public const double TopMarginCentimeters = 2.0d;
    public const double BottomMarginCentimeters = 3.0d;
    public const double LeftMarginCentimeters = 1.5d;
    public const double RightMarginCentimeters = 1.5d;
    public const double HeaderMarginCentimeters = 0.8d;
    public const double FooterMarginCentimeters = 0.8d;

    private const double CentimetersPerInch = 2.54d;
    private static readonly string[] IdentifierKeywords =
    [
        "序号", "编号", "代码", "编码", "行次", "栏次", "凭证号", "发票号", "账号", "税号",
        "邮编", "手机号", "电话号", "联系电话", "办公电话", "附注", "注释", "备注"
    ];
    private static readonly string[] NonMonetaryKeywords =
    [
        "年度", "年份", "月份", "期间", "期数", "天数", "月数", "笔数", "张数",
        "人数", "户数", "套数", "件数", "份数", "数量", "电话", "手机"
    ];
    private static readonly string[] MonetaryUnitLabels = ["（元）", "（万元）", "(元)", "(万元)"];
    private static readonly string[] MonetaryKeywords =
    [
        "金额", "单价", "原值", "净值", "余额", "费用", "成本", "税额", "合计",
        ..MonetaryUnitLabels
    ];

    // 跳过引号文字、转义字符和颜色条件，保留日期标记与累计时间格式。
    private static readonly Regex DateFormatTokens = new(
        """(?:\\|_|\*).|"[^"]*"|(?<date>\[(?:h+|m+|s+|\$-f(?:400|800))\])|\[[^\]]*\]|(?<date>(?<![a-z])(?:am/pm|a/p|[ymdhs]+)(?![a-z]))""",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    // 跳过引号文字、转义字符和方括号条件，仅匹配真正会乘以 100 的未转义百分号。
    private static readonly Regex ScalingPercentToken = new(
        """(?:\\|_|\*).|"[^"]*"|\[[^\]]*\]|(?<pct>%)""",
        RegexOptions.CultureInvariant);

    // 匹配带引号的文字百分号、反斜杠转义百分号或全角百分号（均不触发 Excel 乘以 100）。
    private static readonly Regex LiteralPercentToken = new(
        """(?<lit>"[^"]*[%％][^"]*"|\\%|％)""",
        RegexOptions.CultureInvariant);

    public static string GetTargetNumberFormat() => "#,##0.00;-#,##0.00";
    public static string GetTargetPercentageFormat() => "0.00%";
    public static string GetTargetChineseFontName() => "宋体";
    public static string GetTargetWesternFontName() => "Times New Roman";
    public static string GetPureBlackHex() => "FF000000";

    public static double GetTargetTopMarginCentimeters() => TopMarginCentimeters;
    public static double GetTargetBottomMarginCentimeters() => BottomMarginCentimeters;
    public static double GetTargetLeftMarginCentimeters() => LeftMarginCentimeters;
    public static double GetTargetRightMarginCentimeters() => RightMarginCentimeters;
    public static double GetTargetHeaderMarginCentimeters() => HeaderMarginCentimeters;
    public static double GetTargetFooterMarginCentimeters() => FooterMarginCentimeters;

    public static double GetTargetTopMarginInches() => TopMarginCentimeters / CentimetersPerInch;
    public static double GetTargetBottomMarginInches() => BottomMarginCentimeters / CentimetersPerInch;
    public static double GetTargetLeftMarginInches() => LeftMarginCentimeters / CentimetersPerInch;
    public static double GetTargetRightMarginInches() => RightMarginCentimeters / CentimetersPerInch;
    public static double GetTargetHeaderMarginInches() => HeaderMarginCentimeters / CentimetersPerInch;
    public static double GetTargetFooterMarginInches() => FooterMarginCentimeters / CentimetersPerInch;

    public static int GetTargetFitToWidth() => 1;

    public static bool IncludesNumberFormat(ProcessingMode processingMode) =>
        (processingMode & ProcessingMode.NumberFormat) != 0;

    public static bool IncludesBorderUniform(ProcessingMode processingMode) =>
        (processingMode & ProcessingMode.BorderUniform) != 0;

    public static bool IsBuiltInDateFormatId(int numFmtId) =>
        numFmtId is (>= 14 and <= 22) or (>= 45 and <= 47) or (>= 55 and <= 58);

    public static bool IsBuiltInPercentageFormatId(int numFmtId) => numFmtId is 9 or 10;

    public static bool IsPercentageNumberFormat(string? numberFormat) =>
        !string.IsNullOrWhiteSpace(numberFormat)
        && !HasLiteralPercentSign(numberFormat)
        && ScalingPercentToken.Matches(numberFormat).Any(match => match.Groups["pct"].Success);

    public static bool HasLiteralPercentSign(string? numberFormat) =>
        !string.IsNullOrWhiteSpace(numberFormat)
        && LiteralPercentToken.IsMatch(numberFormat);

    public static bool IsDateNumberFormat(string? numberFormat) =>
        !string.IsNullOrWhiteSpace(numberFormat)
        && DateFormatTokens.Matches(numberFormat).Any(match => match.Groups["date"].Success);

    public static bool IsNonMonetaryHeaderText(string? headerText)
    {
        var text = headerText?.Trim();
        if (string.IsNullOrEmpty(text)
            || text.EndsWith("金额", StringComparison.Ordinal)
            || MonetaryUnitLabels.Any(unit => text.EndsWith(unit, StringComparison.Ordinal)))
        {
            return false;
        }

        if (IdentifierKeywords.Any(word => text.Contains(word, StringComparison.Ordinal)))
        {
            return true;
        }

        if (text.EndsWith('费') || MonetaryKeywords.Any(word => text.Contains(word, StringComparison.Ordinal)))
        {
            return false;
        }

        return NonMonetaryKeywords.Any(word => text.Contains(word, StringComparison.Ordinal));
    }

    internal static bool IsMonetaryUnitLabel(string? text) => Array.IndexOf(MonetaryUnitLabels, text) >= 0;
}
