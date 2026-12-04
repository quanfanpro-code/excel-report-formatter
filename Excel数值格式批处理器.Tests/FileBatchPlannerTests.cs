using Excel数值格式批处理器.Core;

namespace Excel数值格式批处理器.Tests;

public sealed class FileBatchPlannerTests : IDisposable
{
    private readonly string _tempRoot;

    public FileBatchPlannerTests()
    {
        _tempRoot = Path.Combine(Path.GetTempPath(), "Excel数值格式批处理器测试", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_tempRoot);
    }

    private static BatchRequest CreateRequest(
        InputMode mode,
        IReadOnlyCollection<string> selectedFiles,
        string? selectedFolder,
        bool includeSubfolders,
        string? outputRoot)
    {
        return new BatchRequest(
            mode,
            selectedFiles,
            selectedFolder,
            includeSubfolders,
            outputRoot,
            ProcessingMode.NumberFormat | ProcessingMode.BorderUniform);
    }

    [Fact]
    public void 文件夹递归模式_应该保留原层级()
    {
        var sourceRoot = Path.Combine(_tempRoot, "源目录");
        var nestedFolder = Path.Combine(sourceRoot, "一层", "二层");
        var outputRoot = Path.Combine(_tempRoot, "输出目录");
        Directory.CreateDirectory(nestedFolder);
        File.WriteAllText(Path.Combine(sourceRoot, "顶层.xlsx"), "a");
        File.WriteAllText(Path.Combine(nestedFolder, "深层.xlsx"), "b");

        var planner = new FileBatchPlanner();
        var request = CreateRequest(
            InputMode.Folder,
            Array.Empty<string>(),
            sourceRoot,
            true,
            outputRoot);

        var plan = planner.Plan(request).OrderBy(item => item.SourcePath).ToList();

        Assert.Collection(
            plan,
            first =>
            {
                Assert.Equal(Path.Combine(sourceRoot, "顶层.xlsx"), first.SourcePath);
                Assert.Equal(Path.Combine(outputRoot, "顶层_已排版.xlsx"), first.OutputPath);
            },
            second =>
            {
                Assert.Equal(Path.Combine(nestedFolder, "深层.xlsx"), second.SourcePath);
                Assert.Equal(Path.Combine(outputRoot, "一层", "二层", "深层_已排版.xlsx"), second.OutputPath);
            });
    }

    [Fact]
    public void 文件夹非递归模式_不应该包含子文件夹文件()
    {
        var sourceRoot = Path.Combine(_tempRoot, "源目录");
        var nestedFolder = Path.Combine(sourceRoot, "子目录");
        var outputRoot = Path.Combine(_tempRoot, "输出目录");
        Directory.CreateDirectory(nestedFolder);
        File.WriteAllText(Path.Combine(sourceRoot, "顶层.xlsx"), "a");
        File.WriteAllText(Path.Combine(nestedFolder, "深层.xlsx"), "b");

        var planner = new FileBatchPlanner();
        var request = CreateRequest(
            InputMode.Folder,
            Array.Empty<string>(),
            sourceRoot,
            false,
            outputRoot);

        var plan = planner.Plan(request).ToList();

        var single = Assert.Single(plan);
        Assert.Equal(Path.Combine(sourceRoot, "顶层.xlsx"), single.SourcePath);
        Assert.Equal(Path.Combine(outputRoot, "顶层_已排版.xlsx"), single.OutputPath);
    }

    [Fact]
    public void 手动多选文件模式_重名文件应该自动避让()
    {
        var folderA = Path.Combine(_tempRoot, "A");
        var folderB = Path.Combine(_tempRoot, "B");
        var outputRoot = Path.Combine(_tempRoot, "输出目录");
        Directory.CreateDirectory(folderA);
        Directory.CreateDirectory(folderB);
        var fileA = Path.Combine(folderA, "报表.xlsx");
        var fileB = Path.Combine(folderB, "报表.xlsx");
        File.WriteAllText(fileA, "a");
        File.WriteAllText(fileB, "b");

        var planner = new FileBatchPlanner();
        var request = CreateRequest(
            InputMode.Files,
            new[] { fileA, fileB },
            null,
            false,
            outputRoot);

        var plan = planner.Plan(request).ToList();
        var outputPaths = plan.Select(item => item.OutputPath).ToHashSet(StringComparer.OrdinalIgnoreCase);

        Assert.Equal(2, plan.Count);
        Assert.Contains(Path.Combine(outputRoot, "报表_已排版.xlsx"), outputPaths);
        Assert.Contains(Path.Combine(outputRoot, "报表_已排版_2.xlsx"), outputPaths);
    }

    [Fact]
    public void 应该只包含Xlsx文件()
    {
        var sourceRoot = Path.Combine(_tempRoot, "源目录");
        var outputRoot = Path.Combine(_tempRoot, "输出目录");
        Directory.CreateDirectory(sourceRoot);
        File.WriteAllText(Path.Combine(sourceRoot, "保留.xlsx"), "a");
        File.WriteAllText(Path.Combine(sourceRoot, "跳过.xlsm"), "b");
        File.WriteAllText(Path.Combine(sourceRoot, "跳过.xls"), "c");

        var planner = new FileBatchPlanner();
        var request = CreateRequest(
            InputMode.Folder,
            Array.Empty<string>(),
            sourceRoot,
            false,
            outputRoot);

        var plan = planner.Plan(request).ToList();

        var single = Assert.Single(plan);
        Assert.Equal(Path.Combine(sourceRoot, "保留.xlsx"), single.SourcePath);
    }

    [Fact]
    public void 文件夹模式_未指定输出目录_应该在原目录附加已排版后缀()
    {
        var sourceRoot = Path.Combine(_tempRoot, "源目录");
        var nestedFolder = Path.Combine(sourceRoot, "子目录");
        Directory.CreateDirectory(nestedFolder);
        File.WriteAllText(Path.Combine(sourceRoot, "顶层.xlsx"), "a");
        File.WriteAllText(Path.Combine(nestedFolder, "深层.xlsx"), "b");

        var planner = new FileBatchPlanner();
        var request = CreateRequest(
            InputMode.Folder,
            Array.Empty<string>(),
            sourceRoot,
            true,
            null);

        var plan = planner.Plan(request).OrderBy(item => item.SourcePath).ToList();

        Assert.Collection(
            plan,
            first =>
            {
                Assert.Equal(Path.Combine(sourceRoot, "顶层.xlsx"), first.SourcePath);
                Assert.Equal(Path.Combine(sourceRoot, "顶层_已排版.xlsx"), first.OutputPath);
            },
            second =>
            {
                Assert.Equal(Path.Combine(nestedFolder, "深层.xlsx"), second.SourcePath);
                Assert.Equal(Path.Combine(nestedFolder, "深层_已排版.xlsx"), second.OutputPath);
            });
    }

    [Fact]
    public void 多选文件模式_未指定输出目录_应该在原目录附加已排版后缀()
    {
        var folderA = Path.Combine(_tempRoot, "A");
        Directory.CreateDirectory(folderA);
        var fileA = Path.Combine(folderA, "报表.xlsx");
        File.WriteAllText(fileA, "a");

        var planner = new FileBatchPlanner();
        var request = CreateRequest(
            InputMode.Files,
            new[] { fileA },
            null,
            false,
            null);

        var plan = planner.Plan(request).ToList();
        var single = Assert.Single(plan);

        Assert.Equal(fileA, single.SourcePath);
        Assert.Equal(Path.Combine(folderA, "报表_已排版.xlsx"), single.OutputPath);
    }

    [Fact]
    public void 未选择任何处理类型_应该直接报错()
    {
        var planner = new FileBatchPlanner();
        var request = new BatchRequest(
            InputMode.Files,
            new[] { Path.Combine(_tempRoot, "空白.xlsx") },
            null,
            false,
            Path.Combine(_tempRoot, "输出目录"),
            ProcessingMode.None);

        var exception = Assert.Throws<ArgumentException>(() => planner.Plan(request));

        Assert.Contains("至少要选择一种处理类型", exception.Message);
    }

    [Theory]
    [InlineData(InputMode.Files)]
    [InlineData(InputMode.Folder)]
    public void 文件扫描_应自动跳过临时锁定文件(InputMode mode)
    {
        var locked = Path.Combine(_tempRoot, "~$预算表.xlsx");
        var workbook = Path.Combine(_tempRoot, "预算表.XLSX");
        File.WriteAllText(locked, "临时文件");
        File.WriteAllText(workbook, "工作簿");
        var request = CreateRequest(mode, [locked, workbook], _tempRoot, false, null);

        Assert.Equal(workbook, Assert.Single(new FileBatchPlanner().Plan(request)).SourcePath);
    }

    [Theory]
    [InlineData(InputMode.Files, false, 2)]
    [InlineData(InputMode.Folder, false, 1)]
    [InlineData(InputMode.Folder, true, 2)]
    public void 批次规划只处理正常工作簿并报告跳过的旧版和宏表格(InputMode mode, bool recurse, int count)
    {
        var nested = Directory.CreateDirectory(Path.Combine(_tempRoot, "子目录")).FullName;
        var workbook = Path.Combine(_tempRoot, "预算.xlsx");
        var legacy = Path.Combine(_tempRoot, "旧预算.XLS");
        var macro = Path.Combine(nested, "宏预算.xlsm");
        var locked = Path.Combine(_tempRoot, "~$预算.xlsx");
        var lockedMacro = Path.Combine(_tempRoot, "~$宏预算.xlsm");
        string[] files = [workbook, legacy, macro, locked, lockedMacro];
        foreach (var path in files)
        {
            File.WriteAllText(path, "");
        }

        var request = CreateRequest(mode, files, _tempRoot, recurse, null);
        var planner = new FileBatchPlanner();

        Assert.Equal(workbook, Assert.Single(planner.Plan(request)).SourcePath);
        var skipped = planner.FindSkippedLegacyFiles(request);
        Assert.Equal(count, skipped.Count);
        Assert.Contains(legacy, skipped);
        Assert.Equal(count == 2, skipped.Contains(macro));
    }

    [Theory]
    [InlineData(InputMode.Files)]
    [InlineData(InputMode.Folder)]
    public void 输出目录规范化后等于源目录时_应拒绝覆盖源工作簿(InputMode mode)
    {
        var sourceFolder = Directory.CreateDirectory(Path.Combine(_tempRoot, "Source")).FullName;
        var workbook = Path.Combine(sourceFolder, "预算表.xlsx");
        File.WriteAllText(workbook, "工作簿");
        var outputFolder = Path.Combine(_tempRoot, ".", "source");
        var request = CreateRequest(mode, [workbook], sourceFolder, false, outputFolder);

        Assert.Throws<InvalidOperationException>(() => new FileBatchPlanner().Plan(request));
    }

    [Fact]
    public void 批次中输出路径与另一个源工作簿相同时_应拒绝覆盖源工作簿()
    {
        var first = Path.Combine(_tempRoot, "预算表.xlsx");
        var second = Path.Combine(_tempRoot, "预算表_已排版.xlsx");
        var request = CreateRequest(InputMode.Files, [first, second], null, false, null);

        Assert.Throws<InvalidOperationException>(() => new FileBatchPlanner().Plan(request));
    }

    [Fact]
    public void 输出目录为指向源子目录的目录联结时_应拒绝覆盖另一份源工作簿()
    {
        var sourceRoot = Directory.CreateDirectory(Path.Combine(_tempRoot, "源目录")).FullName;
        var nested = Directory.CreateDirectory(Path.Combine(sourceRoot, "子目录")).FullName;
        File.WriteAllText(Path.Combine(sourceRoot, "A.xlsx"), "111");
        File.WriteAllText(Path.Combine(nested, "A.xlsx"), "222");
        var junction = Path.Combine(_tempRoot, "输出联结");
        var psi = new System.Diagnostics.ProcessStartInfo("cmd.exe", $"/c mklink /J \"{junction}\" \"{nested}\"")
        {
            UseShellExecute = false,
            CreateNoWindow = true
        };
        using var proc = System.Diagnostics.Process.Start(psi)!;
        proc.WaitForExit();
        Assert.Equal(0, proc.ExitCode);

        try
        {
            var request = CreateRequest(InputMode.Folder, [], sourceRoot, true, junction);
            Assert.Throws<InvalidOperationException>(() => new FileBatchPlanner().Plan(request));
        }
        finally
        {
            Directory.Delete(junction, recursive: false);
        }
    }

    [Fact]
    public void 同目录已有已排版成品时_应自动避让不静默覆盖()
    {
        var folder = Directory.CreateDirectory(Path.Combine(_tempRoot, "审定目录")).FullName;
        var source = Path.Combine(folder, "决算附表.xlsx");
        var reviewed = Path.Combine(folder, "决算附表_已排版.xlsx");
        File.WriteAllText(source, "源");
        File.WriteAllText(reviewed, "人工复核版");

        var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Files, [source], null, false, null));

        var single = Assert.Single(plan);
        Assert.Equal(Path.Combine(folder, "决算附表_已排版_2.xlsx"), single.OutputPath);
    }

    [Fact]
    public void 递归扫描文件夹时_应跳过指向所选根目录之外的目录联结()
    {
        var projectRoot = Directory.CreateDirectory(Path.Combine(_tempRoot, "送审项目")).FullName;
        var outsideRoot = Directory.CreateDirectory(Path.Combine(_tempRoot, "其他项目")).FullName;
        var insideFile = Path.Combine(projectRoot, "本项目附表.xlsx");
        var outsideFile = Path.Combine(outsideRoot, "外项目机密.xlsx");
        File.WriteAllText(insideFile, "in");
        File.WriteAllText(outsideFile, "out");
        var link = Path.Combine(projectRoot, "外部联结");
        var psi = new System.Diagnostics.ProcessStartInfo("cmd.exe", $"/c mklink /J \"{link}\" \"{outsideRoot}\"")
        {
            UseShellExecute = false,
            CreateNoWindow = true
        };
        using var proc = System.Diagnostics.Process.Start(psi)!;
        proc.WaitForExit();
        Assert.Equal(0, proc.ExitCode);

        try
        {
            var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Folder, [], projectRoot, true, Path.Combine(_tempRoot, "输出")));
            var single = Assert.Single(plan);
            Assert.Equal(insideFile, single.SourcePath);
        }
        finally
        {
            Directory.Delete(link, recursive: false);
        }
    }

    [Fact]
    public void 文件夹再次运行_应跳过已有排版成品并自动避让目标名()
    {
        var folder = Directory.CreateDirectory(Path.Combine(_tempRoot, "决算目录")).FullName;
        var source = Path.Combine(folder, "决算附表.xlsx");
        var generated = Path.Combine(folder, "决算附表_已排版 (2).xlsx");
        File.WriteAllText(Path.Combine(folder, "决算附表_已排版.xlsx"), "已有成品");
        File.WriteAllText(source, "源");
        File.WriteAllText(generated, "首轮成品");

        var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Folder, [], folder, false, null));

        var single = Assert.Single(plan);
        Assert.Equal(source, single.SourcePath);
        Assert.Equal(Path.Combine(folder, "决算附表_已排版_2.xlsx"), single.OutputPath);
    }

    [Fact]
    public void 二百五十三字符文件名连续三轮只规划源表且完整保留成品后缀()
    {
        var source = Path.Combine(_tempRoot, new string('附', 248) + ".xlsx");
        File.WriteAllText(source, "源");
        var planner = new FileBatchPlanner();
        var request = CreateRequest(InputMode.Folder, [], _tempRoot, false, null);

        foreach (var suffix in new[] { "_已排版.xlsx", "_已排版_2.xlsx", "_已排版_3.xlsx" })
        {
            var planned = Assert.Single(planner.Plan(request));
            Assert.Equal(source, planned.SourcePath);
            Assert.EndsWith(suffix, planned.OutputPath);
            Assert.True(Path.GetFileName(planned.OutputPath).Length <= 250);
            File.WriteAllText(planned.OutputPath, "成品");
        }
    }

    [Fact]
    public void 输出目录位于输入目录内并递归_应跳过输出子树避免套娃()
    {
        var root = Directory.CreateDirectory(Path.Combine(_tempRoot, "送审目录")).FullName;
        var source = Path.Combine(root, "独立附表.xlsx");
        var output = Directory.CreateDirectory(Path.Combine(root, "排版成果")).FullName;
        var previous = Path.Combine(output, "独立附表_已排版.xlsx");
        File.WriteAllText(source, "源");
        File.WriteAllText(previous, "上一轮成品");

        var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Folder, [], root, true, output));

        var single = Assert.Single(plan);
        Assert.Equal(source, single.SourcePath);
        Assert.Equal(Path.Combine(output, "独立附表_已排版_2.xlsx"), single.OutputPath);
    }

    [Fact]
    public void 指定输出目录时成品统一加已排版后缀并在重名时顺序避让()
    {
        var sourceRoot = Directory.CreateDirectory(Path.Combine(_tempRoot, "费用目录")).FullName;
        var outputRoot = Directory.CreateDirectory(Path.Combine(_tempRoot, "审定成果")).FullName;
        var singleA = Path.Combine(sourceRoot, "费用附表.xlsx");
        var nested = Directory.CreateDirectory(Path.Combine(sourceRoot, "明细")).FullName;
        var singleB = Path.Combine(nested, "明细附表.xlsx");
        File.WriteAllText(singleA, "a");
        File.WriteAllText(singleB, "b");
        File.WriteAllText(Path.Combine(outputRoot, "费用附表_已排版.xlsx"), "人工复核版");

        var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Folder, [], sourceRoot, true, outputRoot))
            .OrderBy(item => item.SourcePath).ToList();

        Assert.Collection(
            plan,
            first =>
            {
                Assert.Equal(singleA, first.SourcePath);
                Assert.Equal(Path.Combine(outputRoot, "费用附表_已排版_2.xlsx"), first.OutputPath);
            },
            second =>
            {
                Assert.Equal(singleB, second.SourcePath);
                Assert.Equal(Path.Combine(outputRoot, "明细", "明细附表_已排版.xlsx"), second.OutputPath);
            });
    }

    [Fact]
    public void 递归扫描时统一带已排版标记的旧成品一律跳过不二次排版()
    {
        var sourceRoot = Directory.CreateDirectory(Path.Combine(_tempRoot, "清空重跑目录")).FullName;
        var outputRoot = Path.Combine(_tempRoot, "输出成果");
        var originalA = Path.Combine(sourceRoot, "费用附表.xlsx");
        var originalB = Path.Combine(sourceRoot, "明细附表.xlsx");
        File.WriteAllText(originalA, "源一");
        File.WriteAllText(originalB, "源二");
        // 模拟输出目录被清空后，旧成品散落在输入目录中的情况。
        File.WriteAllText(Path.Combine(sourceRoot, "费用附表_已排版.xlsx"), "旧成品一");
        File.WriteAllText(Path.Combine(sourceRoot, "明细附表_已排版_2.xlsx"), "旧成品二");

        var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Folder, [], sourceRoot, true, outputRoot))
            .OrderBy(item => item.SourcePath).ToList();

        Assert.Equal(2, plan.Count);
        Assert.All(plan, item => Assert.DoesNotContain("_已排版", Path.GetFileName(item.SourcePath), StringComparison.Ordinal));
        Assert.Contains(plan, item => item.SourcePath == originalA);
        Assert.Contains(plan, item => item.SourcePath == originalB);
    }

    [Fact]
    public void 手动单选已有成品文件_应允许处理并生成独立避让名()
    {
        var folder = Directory.CreateDirectory(Path.Combine(_tempRoot, "复核目录")).FullName;
        var formatted = Path.Combine(folder, "报表_已排版.xlsx");
        File.WriteAllText(formatted, "人工复核版");

        var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Files, [formatted], null, false, null));

        var single = Assert.Single(plan);
        Assert.Equal(formatted, single.SourcePath);
        Assert.Equal(Path.Combine(folder, "报表_已排版_2.xlsx"), single.OutputPath);
    }

    [Fact]
    public void 已有历史序号成品_再次单选时继续递增避让新名()
    {
        var folder = Directory.CreateDirectory(Path.Combine(_tempRoot, "历史目录")).FullName;
        var formatted = Path.Combine(folder, "报表_已排版_2.xlsx");
        File.WriteAllText(formatted, "历史成品");

        var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Files, [formatted], null, false, null));

        Assert.Equal(Path.Combine(folder, "报表_已排版_2_2.xlsx"), Assert.Single(plan).OutputPath);
    }

    [Fact]
    public void 手工选中序号本身过长的成品仍生成安全文件名()
    {
        var source = Path.Combine(_tempRoot, "表_已排版_" + new string('2', 242) + ".xlsx");
        File.WriteAllText(source, "历史成品");

        var plan = new FileBatchPlanner().Plan(CreateRequest(InputMode.Files, [source], null, false, null));

        Assert.Equal(Path.Combine(_tempRoot, "表_已排版_2.xlsx"), Assert.Single(plan).OutputPath);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempRoot))
        {
            Directory.Delete(_tempRoot, true);
        }
    }
}
