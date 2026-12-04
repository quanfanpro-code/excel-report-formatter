namespace Excel数值格式批处理器.Tests;

public class ExcelBatchFormatterSourceTests
{
    private static readonly string Root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
    private static readonly string CorePath = Path.Combine(Root, "Excel数值格式批处理器.Core");

    private static IEnumerable<string> FindSources(string projectPath)
    {
        return Directory.EnumerateFiles(projectPath, "*.cs", SearchOption.AllDirectories)
            .Where(file => !Path.GetRelativePath(projectPath, file).Split(Path.DirectorySeparatorChar)
                .Any(part => part.Equals("bin", StringComparison.OrdinalIgnoreCase)
                    || part.Equals("obj", StringComparison.OrdinalIgnoreCase)));
    }

    private static string ReadCoreEntryPoint() => File.ReadAllText(Path.Combine(CorePath, "ExcelWorkbookFormatter.cs"));

    [Fact]
    public void Core和App源码禁止通过COM操作Excel()
    {
        string[] forbidden =
        [
            "Excel.Application", "Workbooks.Open", "SpecialCells(", "FinalReleaseComObject",
            "Marshal.", "System.Runtime.InteropServices"
        ];
        var sources = FindSources(CorePath).Concat(FindSources(Path.Combine(Root, "Excel数值格式批处理器.App")));
        foreach (var source in sources)
        {
            var content = File.ReadAllText(source);
            foreach (var token in forbidden)
            {
                Assert.False(content.Contains(token, StringComparison.Ordinal), $"{source} 含禁用写法 {token}。");
            }
        }
    }

    [Fact]
    public void 格式化器应该包含边框统一处理分支()
    {
        var content = ReadCoreEntryPoint();

        Assert.Contains("IncludesBorderUniform", content);
        Assert.Contains("RewriteGlobalStyle(", content);
    }

    [Fact]
    public void Core应该通过压缩包直接改写工作簿()
    {
        Assert.Contains("ZipFile.Open(", ReadCoreEntryPoint());
        Assert.Matches(@"\bZipArchive\b", string.Join("\n", FindSources(CorePath).Select(File.ReadAllText)));
    }

    [Fact]
    public void 格式化器应该在深层循环中持续检查取消信号()
    {
        var count = FindSources(CorePath)
            .Where(path => Path.GetFileName(path) != "ExcelWorkbookFormatter.cs")
            .Sum(path => File.ReadAllText(path).Split("ThrowIfCancellationRequested()").Length - 1);

        Assert.True(count >= 6, $"Core 深层处理模块应至少有 6 处取消检查，实际有 {count} 处。");
    }

    [Fact]
    public void 格式化器应该接入主题字体素雅样式数字格式和打印排版模块()
    {
        var content = ReadCoreEntryPoint();

        Assert.Contains("new ThemeFontRewriter()", content);
        Assert.Contains("new StylesheetRewriter()", content);
        Assert.Contains("new NumberFormatRewriter()", content);
        Assert.Contains("new A4PageLayoutAnalyzer()", content);
        Assert.Contains("new PrintLayoutRewriter()", content);
    }

    [Fact]
    public void 格式化器应该在处理后校验输出工作簿结构()
    {
        Assert.Contains("new WorkbookIntegrityValidator().Validate(", ReadCoreEntryPoint());
    }
}
