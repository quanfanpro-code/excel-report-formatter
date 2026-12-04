using System.Xml.Linq;

namespace Excel数值格式批处理器.Tests;

public class MainWindowSourceTests
{
    private static string ReadXaml()
    {
        var file = Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "..",
            "Excel数值格式批处理器.App",
            "MainWindow.xaml");

        return File.ReadAllText(Path.GetFullPath(file));
    }

    private static string ReadCodeBehind()
    {
        var file = Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "..",
            "Excel数值格式批处理器.App",
            "MainWindow.xaml.cs");

        return File.ReadAllText(Path.GetFullPath(file));
    }

    [Fact]
    public void 主窗口不应该再保留手动处理选项控件()
    {
        var xaml = ReadXaml();

        Assert.DoesNotContain("NumberFormatCheckBox", xaml);
        Assert.DoesNotContain("BorderUniformCheckBox", xaml);
        Assert.DoesNotContain("BorderModePanel", xaml);
        Assert.DoesNotContain("ToggleButton", xaml);
        Assert.DoesNotContain("RadioButton", xaml);
        var checkBox = Assert.Single(XDocument.Parse(xaml).Descendants(), element => element.Name.LocalName == "CheckBox");
        XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        Assert.Equal("IncludeSubfoldersCheckBox", (string?)checkBox.Attribute(x + "Name"));
    }

    [Fact]
    public void 主窗口和顶部标题均应显示Excel出报告排版器()
    {
        var root = XDocument.Parse(ReadXaml()).Root!;
        Assert.Equal("Excel出报告排版器", (string?)root.Attribute("Title"));
        Assert.Equal("Excel出报告排版器", (string?)root.Descendants(root.Name.Namespace + "TitleBar").Single().Attribute("Title"));
    }

    [Fact]
    public void 主窗口请求应该固定为自动统一处理()
    {
        var codeBehind = ReadCodeBehind();

        Assert.Contains("ProcessingMode.NumberFormat | ProcessingMode.BorderUniform", codeBehind);
        Assert.Contains("BorderUniformMode.ExistingBordersOnly", codeBehind);
    }

    [Fact]
    public void 主窗口应在后台调用Core并通过进度接口更新界面()
    {
        var codeBehind = ReadCodeBehind();

        Assert.Contains("using Excel数值格式批处理器.Core;", codeBehind);
        Assert.Contains("ExcelWorkbookFormatter", codeBehind);
        Assert.DoesNotContain("ExcelBatchFormatter", codeBehind);
        Assert.Matches(@"await\s+Task\.Run\(\s*\(\)\s*=>\s*\w+\.RunBatch\(", codeBehind);
        Assert.Contains("new Progress<BatchRunProgress>(ReportProgress)", codeBehind);
    }

    [Fact]
    public void 正在处理时应等安全取消完成再关闭窗口()
    {
        var codeBehind = ReadCodeBehind();

        Assert.Matches(@"OnClosing\([^)]*\)[\s\S]*?e\.Cancel\s*=\s*true;", codeBehind);
        Assert.Matches(@"finally\s*\{[\s\S]*?SetIdleState\(\);[\s\S]*?\bClose\(\);", codeBehind);
    }
}
