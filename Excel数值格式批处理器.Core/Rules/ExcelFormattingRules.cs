using System.Text.RegularExpressions;

namespace Excel数值格式批处理器.Core;

public static class ExcelFormattingRules
{
    public const int A4PaperSize = 9;
    public const double PortraitScaleThreshold = 0.70d;
    public const double SinglePageHeightTolerance = 1.15d;
    public const string DefaultFooterText = "&C&\"Times New Roman,Regular\"&9第 &P 页，共 &N 页";

    public const double TopMarginCentimeters = 2.0d;
    public const double BottomMarginCentimeters = 3.0d;
    public const double LeftMarginCentimeters = 1.5d;
    public const double RightMarginCentimeters = 1.5d;
    public const double HeaderMarginCentimeters = 0.8d;
    public const double FooterMarginCentimeters = 0.8d;

    private const double CentimetersPerInch = 2.54d;
    private static readonly string[] IdentifierKeywords =
    [
        "序号", "编号", "代码", "编码", "行次", "行数", "栏次", "凭证号", "凭证字号", "字号",
        "发票号", "账号", "税号", "证件号", "身份证号", "邮编", "手机号", "电话号",
        "联系电话", "办公电话", "附注", "注释", "备注"
    ];
    private static readonly string[] NonMonetaryKeywords =
    [
        "年度", "年份", "月份", "期间", "期数", "天数", "月数", "笔数", "张数",
        "人数", "户数", "套数", "件数", "份数", "数量", "电话", "手机",
        "会计年月", "会计期间", "分摊系数", "系数", "权重", "比例系数",
        "折旧年限", "使用年限", "摊销年限", "年限", "排名", "名次", "排序", "顺位"
    ];
    // 列名带具体四位年份时表示横向年度对比金额列，只有泛指年份才按年份列排除。
    private static readonly Regex SpecificYearLabel = new(
        @"(?:19|20)[0-9]{2}\s*年", RegexOptions.CultureInvariant);
    private static readonly Regex FormatDecorationToken = new(
        """\\.|"[^"]*"|\[[^\]]*\]""", RegexOptions.CultureInvariant);
    // 列名明确以这些非金额性质词结尾时，前缀里的“成本/费用/收入/资产”等词不得把整列误判为金额。
    private static readonly string[] NonMonetarySuffixes =
    [
        "分摊系数", "比例系数", "系数", "权重", "年限", "编码", "代码", "字号", "账号",
        "证件号", "税号", "期间", "年月"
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

    private const string ColorNames = "black|blue|cyan|green|magenta|red|white|yellow|color\\d{1,2}|黑色|蓝色|青色|绿色|洋红色?|红色|白色|黄色|颜色\\d{1,2}";
    internal static readonly Regex NumberFormatColorToken = new(
        $"""\[(?:{ColorNames})\]""", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex EmptyNumberFormatSection = new(
        $"""\A(?:\s|"[\s]*"|_.|(?:\\|\*)\s|\[(?:{ColorNames}|[<>=][^\]]*)\])*\z""",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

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

    /// <summary>
    /// 检测自定义数字格式的单位缩放逗号（一个逗号除以一千，两个除以一百万）。
    /// 既识别数字区段末尾的逗号（如 #,##0.00,），也识别紧跟在整数位占位符后、
    /// 小数点前的缩放逗号（如 #,##0,.00 与 #,##0,,.00）。
    /// 引号内文字、反斜杠转义、方括号颜色或条件均不参与判断。
    /// </summary>
    public static int CountUnitScalingCommas(string? numberFormat)
    {
        if (string.IsNullOrEmpty(numberFormat))
        {
            return 0;
        }

        var total = 0;
        foreach (var section in SplitFormatSections(numberFormat))
        {
            total += CountSectionScalingCommas(section);
        }

        return total;
    }

    /// <summary>
    /// 按单个格式段估算显示长度时使用的最小缩放逗号数，避免正负两段各有一个逗号被误当成百万缩放。
    /// </summary>
    public static int GetUnitScalingCommaCount(string? numberFormat)
    {
        if (string.IsNullOrEmpty(numberFormat))
        {
            return 0;
        }

        var minimum = int.MaxValue;
        foreach (var section in SplitFormatSections(numberFormat))
        {
            var count = CountSectionScalingCommas(section);
            if (count > 0)
            {
                minimum = Math.Min(minimum, count);
            }
        }

        return minimum == int.MaxValue ? 0 : minimum;
    }

    private static int CountSectionScalingCommas(string section)
    {
        var total = 0;
        for (var i = 0; i < section.Length; i++)
        {
            var character = section[i];
            if (character == '\\')
            {
                i++;
                continue;
            }

            if (character == '"')
            {
                var end = section.IndexOf('"', i + 1);
                i = end < 0 ? section.Length : end;
                continue;
            }

            if (character == '[')
            {
                var end = section.IndexOf(']', i + 1);
                i = end < 0 ? section.Length : end;
                continue;
            }

            if (character != ',')
            {
                continue;
            }

            var runEnd = i;
            while (runEnd + 1 < section.Length && section[runEnd + 1] == ',')
            {
                runEnd++;
            }

            var previous = i > 0 ? section[i - 1] : '\0';
            var nextIndex = runEnd + 1;
            var next = nextIndex < section.Length ? section[nextIndex] : '\0';
            var previousIsPlaceholder = previous is '0' or '#' or '?';
            var nextIsPlaceholder = next is '0' or '#' or '?';

            // 千分位逗号后面紧跟另一个占位符，属于分组而非单位缩放。
            if (previousIsPlaceholder && (next == '\0' || next == '.' || !nextIsPlaceholder))
            {
                total += runEnd - i + 1;
            }

            i = runEnd;
        }

        return total;
    }

    public static bool HasUnitScalingCommas(string? numberFormat) => CountUnitScalingCommas(numberFormat) > 0;

    /// <summary>
    /// 判断格式是否含真正的数字占位符；引号文字、转义字符和方括号内容不参与判断。
    /// </summary>
    public static bool ContainsDigitPlaceholder(string? formatCode)
    {
        if (string.IsNullOrWhiteSpace(formatCode))
        {
            return false;
        }

        for (var i = 0; i < formatCode.Length; i++)
        {
            var character = formatCode[i];
            if (character == '\\')
            {
                i++;
            }
            else if (character == '"')
            {
                var end = formatCode.IndexOf('"', i + 1);
                i = end < 0 ? formatCode.Length : end;
            }
            else if (character == '[')
            {
                var end = formatCode.IndexOf(']', i + 1);
                i = end < 0 ? formatCode.Length : end;
            }
            else if (character is '0' or '#' or '?')
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// 保护正数或负数留空的格式，以及原本就不显示数字的格式。
    /// </summary>
    public static bool IsHiddenNumberFormat(string? numberFormat)
    {
        if (string.IsNullOrWhiteSpace(numberFormat))
        {
            return false;
        }

        var sections = SplitFormatSections(numberFormat).ToArray();
        if (sections.Length > 1
            && (EmptyNumberFormatSection.IsMatch(sections[0]) || EmptyNumberFormatSection.IsMatch(sections[1])))
        {
            return true;
        }

        return !numberFormat.Trim().Equals("General", StringComparison.OrdinalIgnoreCase)
            && !IsDateNumberFormat(numberFormat)
            && !sections.Any(ContainsDigitPlaceholder);
    }

    /// <summary>列名含具体四位年份（如 2025年度）时表示横向年度对比金额列。</summary>
    public static bool ContainsSpecificYearLabel(string? headerText) =>
        !string.IsNullOrWhiteSpace(headerText) && SpecificYearLabel.IsMatch(headerText);

    /// <summary>
    /// 具体年份横向列只有在不含明确非金额词（如排名、序号、编码、系数、年限、数量）时才按金额列处理。
    /// </summary>
    public static bool IsSpecificYearAmountHeader(string? headerText) =>
        ContainsSpecificYearLabel(headerText) && !IsNonMonetaryHeaderText(headerText);

    /// <summary>列头明确表达金额含义时返回 true，用于压过“最左列递增整数=序号”的启发式。</summary>
    public static bool IsExplicitMonetaryHeaderText(string? headerText)
    {
        var text = headerText?.Trim();
        if (string.IsNullOrEmpty(text) || IsNonMonetaryHeaderText(text))
        {
            return false;
        }

        return text.EndsWith('费')
            || MonetaryUnitLabels.Any(unit => text.EndsWith(unit, StringComparison.Ordinal))
            || MonetaryKeywords.Any(word => text.Contains(word, StringComparison.Ordinal));
    }

    public static bool IsNonMonetaryHeaderText(string? headerText)
    {
        var text = headerText?.Trim();
        if (string.IsNullOrEmpty(text)
            || text.EndsWith("金额", StringComparison.Ordinal)
            || MonetaryUnitLabels.Any(unit => text.EndsWith(unit, StringComparison.Ordinal)))
        {
            return false;
        }

        // “成本分摊系数”“费用分摊系数”“收入确认年限”“资产编号”等后缀已明确业务性质，优先于前缀金额词。
        if (NonMonetarySuffixes.Any(suffix => text.EndsWith(suffix, StringComparison.Ordinal)))
        {
            return true;
        }

        if (IdentifierKeywords.Any(word => text.Contains(word, StringComparison.Ordinal)))
        {
            return true;
        }

        if (text.EndsWith('费') || MonetaryKeywords.Any(word => text.Contains(word, StringComparison.Ordinal)))
        {
            return false;
        }

        // “2025年度”“2024年1-12月”等带具体年份的横向对比列是金额列，只有泛指年度仍按年份列排除。
        var withoutSpecificYear = SpecificYearLabel.Replace(text, "");
        return NonMonetaryKeywords.Any(word => withoutSpecificYear.Contains(word, StringComparison.Ordinal));
    }

    /// <summary>
    /// 识别纯前导补零编号格式（如 0000、000000），剥离颜色与引号文字后只允许连续的 0。
    /// </summary>
    public static bool IsZeroPaddedNumberFormat(string? numberFormat)
    {
        if (string.IsNullOrWhiteSpace(numberFormat))
        {
            return false;
        }

        var hasZeros = false;
        foreach (var section in SplitFormatSections(numberFormat))
        {
            var stripped = FormatDecorationToken.Replace(section, "").Trim();
            if (stripped.Length == 0)
            {
                continue;
            }

            if (stripped.Length < 2 || stripped.Any(character => character != '0'))
            {
                return false;
            }

            hasZeros = true;
        }

        return hasZeros;
    }

    internal static bool IsMonetaryUnitLabel(string? text) => Array.IndexOf(MonetaryUnitLabels, text) >= 0;

    internal static IEnumerable<string> SplitFormatSections(string formatCode)
    {
        var start = 0;
        var inQuote = false;
        var inBracket = false;
        for (var i = 0; i < formatCode.Length; i++)
        {
            var character = formatCode[i];
            if (character == '\\' || (!inQuote && !inBracket && character is '_' or '*'))
            {
                i++;
                continue;
            }

            if (character == '"' && !inBracket)
            {
                inQuote = !inQuote;
            }
            else if (character == '[' && !inQuote)
            {
                inBracket = true;
            }
            else if (character == ']' && inBracket)
            {
                inBracket = false;
            }
            else if (character == ';' && !inQuote && !inBracket)
            {
                yield return formatCode[start..i];
                start = i + 1;
            }
        }

        yield return formatCode[start..];
    }
}
