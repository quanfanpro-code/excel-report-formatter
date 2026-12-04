using System.Xml.Linq;

namespace Excel数值格式批处理器.Tests;

public class MainWindowSourceTests
{
    private static XDocument ReadXaml()
    {
        var file = Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "..",
            "Excel数值格式批处理器.App",
            "MainWindow.xaml");

        return XDocument.Load(Path.GetFullPath(file));
    }

    [Fact]
    public void 主窗口不应该再保留手动处理选项控件()
    {
        var controls = ReadXaml().Descendants();
        Assert.DoesNotContain(controls, element => element.Name.LocalName is "ToggleButton" or "RadioButton");
        var checkBox = Assert.Single(controls, element => element.Name.LocalName == "CheckBox");
        XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        Assert.DoesNotContain(controls, element => (string?)element.Attribute(x + "Name") == "BorderModePanel");
        Assert.Equal("IncludeSubfoldersCheckBox", (string?)checkBox.Attribute(x + "Name"));
    }

    [Fact]
    public void 主窗口和顶部标题均应显示当前版本()
    {
        var root = ReadXaml().Root!;
        Assert.Equal("Excel出报告排版器 2.2", (string?)root.Attribute("Title"));
        Assert.Equal("Excel出报告排版器 2.2", (string?)root.Descendants(root.Name.Namespace + "TitleBar").Single().Attribute("Title"));
    }
}
