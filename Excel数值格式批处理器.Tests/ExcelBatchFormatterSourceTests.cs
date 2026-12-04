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
    public void Core应该通过压缩包直接改写工作簿()
    {
        Assert.Contains("ZipFile.Open(", ReadCoreEntryPoint());
        Assert.Matches(@"\bZipArchive\b", string.Join("\n", FindSources(CorePath).Select(File.ReadAllText)));
    }

    [Fact]
    public void 格式化器应该在处理后校验输出工作簿结构()
    {
        Assert.Contains("new WorkbookIntegrityValidator().Validate(", ReadCoreEntryPoint());
    }
}
