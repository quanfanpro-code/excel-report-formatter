namespace Excel数值格式批处理器.Tests;

public class LaunchScriptTests
{
    [Fact]
    public void Python启动脚本先构建再从默认输出位置启动()
    {
        var scriptFile = Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "..",
            "run.py");

        var content = File.ReadAllText(Path.GetFullPath(scriptFile));
        var buildIndex = content.IndexOf("[\"dotnet\", \"build\"", StringComparison.Ordinal);
        var exeCheckIndex = content.IndexOf("os.path.exists(", StringComparison.Ordinal);
        var launchIndex = content.IndexOf("subprocess.Popen(", StringComparison.Ordinal);

        Assert.True(buildIndex >= 0, "启动脚本里必须有构建命令。");
        Assert.True(exeCheckIndex >= 0, "启动脚本里必须有 exe 检查。");
        Assert.True(buildIndex < exeCheckIndex, "构建命令必须出现在 exe 检查之前，避免启动旧版本。");
        Assert.True(exeCheckIndex < launchIndex, "启动之前必须检查可执行文件。");
        Assert.DoesNotContain("_runtime", content, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("OutDir", content, StringComparison.OrdinalIgnoreCase);
    }
}
