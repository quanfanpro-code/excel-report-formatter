using System.Diagnostics;
using Excel数值格式批处理器.Core;

namespace Excel数值格式批处理器.Tests;

public sealed class PackagingTests
{
    [Fact]
    public void 随包许可文件与发布配置齐全()
    {
        var root = FindRepositoryRoot();
        var license = File.ReadAllText(Path.Combine(root, "LICENSE"));
        Assert.Contains("GNU AFFERO GENERAL PUBLIC LICENSE", license);
        Assert.Contains("Version 3, 19 November 2007", license);
        Assert.Contains("13. Remote Network Interaction", license);
        Assert.Contains("END OF TERMS AND CONDITIONS", license);
        var thirdParty = File.ReadAllText(Path.Combine(root, "THIRD-PARTY-LICENSES.txt"));
        Assert.Contains("WPF UI", thirdParty);
        Assert.Contains("MIT License", thirdParty);
        Assert.Contains("Copyright (c) 2021-2025 Leszek Pomianowski and WPF UI Contributors.", thirdParty);
        Assert.Contains("sbaeumlisberger/VirtualizingWrapPanel NOTICES AND INFORMATION BEGIN HERE", thirdParty);
        Assert.Contains("microsoft/fluentui-system-icons NOTICES AND INFORMATION BEGIN HERE", thirdParty);
        var project = File.ReadAllText(Path.Combine(root, "Excel数值格式批处理器.App", "Excel数值格式批处理器.App.csproj"));
        Assert.Contains("THIRD-PARTY-LICENSES.txt", project);
        Assert.Contains("..\\LICENSE", project);
        Assert.Contains("CopyToOutputDirectory", project);
    }

    [Fact]
    public void 核心程序集和文件版本均为封盘版本()
    {
        var assembly = typeof(ExcelWorkbookFormatter).Assembly;
        Assert.Equal(new Version(2, 2, 0, 0), assembly.GetName().Version);
        Assert.Equal("2.2.0.0", FileVersionInfo.GetVersionInfo(assembly.Location).FileVersion);
    }

    [Fact]
    public void 应用图标包含七种方形尺寸()
    {
        var iconPath = Path.Combine(FindRepositoryRoot(), "Excel数值格式批处理器.App", "Assets", "app.ico");
        using var stream = File.OpenRead(iconPath);
        using var reader = new BinaryReader(stream);
        Assert.Equal(0, reader.ReadUInt16());
        Assert.Equal(1, reader.ReadUInt16());
        Assert.Equal(7, reader.ReadUInt16());

        var sizes = new List<int>();
        for (var index = 0; index < 7; index++)
        {
            var width = reader.ReadByte();
            Assert.Equal(width, reader.ReadByte());
            sizes.Add(width == 0 ? 256 : width);
            stream.Position += 14;
        }

        Assert.Equal(new[] { 16, 24, 32, 48, 64, 128, 256 }, sizes.Order());
    }

    private static string FindRepositoryRoot()
    {
        for (var directory = new DirectoryInfo(AppContext.BaseDirectory); directory is not null; directory = directory.Parent)
        {
            if (File.Exists(Path.Combine(directory.FullName, "Excel数值格式批处理器.sln")))
            {
                return directory.FullName;
            }
        }

        throw new InvalidOperationException("找不到仓库根目录。");
    }
}
