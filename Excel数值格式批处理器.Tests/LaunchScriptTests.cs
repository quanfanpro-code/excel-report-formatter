namespace Excel数值格式批处理器.Tests;

public class LaunchScriptTests
{
    [Fact]
    public void Python启动脚本应该在检查Exe前先执行构建()
    {
        var scriptFile = Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "..",
            "run.py");

        var content = File.ReadAllText(Path.GetFullPath(scriptFile));
        var buildIndex = content.IndexOf("[\"dotnet\", \"build\", 项目文件]", StringComparison.Ordinal);
        var exeCheckIndex = content.IndexOf("if not os.path.exists(可执行文件):", StringComparison.Ordinal);

        Assert.True(buildIndex >= 0, "启动脚本里必须有构建命令。");
        Assert.True(exeCheckIndex >= 0, "启动脚本里必须有 exe 检查。");
        Assert.True(buildIndex < exeCheckIndex, "构建命令必须出现在 exe 检查之前，避免启动旧版本。");
    }

    [Fact]
    public void Python启动脚本不应该写入额外运行时输出目录()
    {
        var scriptFile = Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "..",
            "run.py");

        var content = File.ReadAllText(Path.GetFullPath(scriptFile));

        Assert.DoesNotContain("_runtime", content, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("OutDir", content, StringComparison.OrdinalIgnoreCase);
    }
}
