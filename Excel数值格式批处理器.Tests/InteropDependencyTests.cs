namespace Excel数值格式批处理器.Tests;

public class InteropDependencyTests
{
    private static string ReadProjectFile(string layer)
    {
        var projectName = $"Excel数值格式批处理器.{layer}";
        var projectFile = Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "..",
            projectName,
            $"{projectName}.csproj");

        return File.ReadAllText(Path.GetFullPath(projectFile));
    }

    [Theory]
    [InlineData("App")]
    [InlineData("Core")]
    public void 项目不应该依赖ExcelInterop(string layer)
    {
        Assert.DoesNotContain("Microsoft.Office.Interop.Excel", ReadProjectFile(layer), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Core不应该依赖任何外部包()
    {
        Assert.DoesNotContain("<PackageReference", ReadProjectFile("Core"));
    }
}
