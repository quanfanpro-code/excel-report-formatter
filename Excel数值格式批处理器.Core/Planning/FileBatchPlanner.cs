namespace Excel数值格式批处理器.Core;

public sealed class FileBatchPlanner
{
    public IReadOnlyList<PlannedFileOperation> Plan(BatchRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (request.ProcessingModes == ProcessingMode.None)
        {
            throw new ArgumentException("至少要选择一种处理类型。");
        }

        var plan = request.Mode switch
        {
            InputMode.Files => PlanForFiles(request),
            InputMode.Folder => PlanForFolder(request),
            _ => throw new ArgumentOutOfRangeException(nameof(request.Mode))
        };

        var sourcePaths = plan.Select(item => Path.GetFullPath(item.SourcePath))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var item in plan)
        {
            if (sourcePaths.Contains(Path.GetFullPath(item.OutputPath)))
            {
                throw new InvalidOperationException($"输出路径会覆盖源工作簿：{item.OutputPath}");
            }
        }

        return plan;
    }

    private static List<PlannedFileOperation> PlanForFiles(BatchRequest request)
    {
        if (request.SelectedFiles.Count == 0)
        {
            throw new ArgumentException("至少要选择一个文件。");
        }

        var plan = new List<PlannedFileOperation>();
        var usedOutputPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sourcePath in request.SelectedFiles.Where(IsSupportedExcelFile))
        {
            var outputPath = string.IsNullOrWhiteSpace(request.OutputRootDirectory)
                ? WithFormattedSuffix(sourcePath)
                : Path.Combine(request.OutputRootDirectory, Path.GetFileName(sourcePath));
            outputPath = ResolveDuplicateOutputPath(outputPath, usedOutputPaths);
            plan.Add(new PlannedFileOperation(sourcePath, outputPath));
        }

        return plan;
    }

    private static List<PlannedFileOperation> PlanForFolder(BatchRequest request)
    {
        if (string.IsNullOrWhiteSpace(request.SelectedFolder))
        {
            throw new ArgumentException("文件夹模式必须提供源目录。");
        }

        var option = request.IncludeSubfolders ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        return Directory.EnumerateFiles(request.SelectedFolder, "*.xlsx", option)
            .Where(IsSupportedExcelFile)
            .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
            .Select(path => new PlannedFileOperation(path,
                string.IsNullOrWhiteSpace(request.OutputRootDirectory)
                    ? WithFormattedSuffix(path)
                    : Path.Combine(request.OutputRootDirectory, Path.GetRelativePath(request.SelectedFolder, path))))
            .ToList();
    }

    private static bool IsSupportedExcelFile(string path) =>
        string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase)
        && !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal);

    private static string WithFormattedSuffix(string path) =>
        WithFileNameSuffix(path, "_已排版");

    private static string ResolveDuplicateOutputPath(string proposedPath, HashSet<string> usedOutputPaths)
    {
        if (usedOutputPaths.Add(Path.GetFullPath(proposedPath)))
        {
            return proposedPath;
        }

        for (var index = 2; ; index++)
        {
            var candidate = WithFileNameSuffix(proposedPath, $" ({index})");
            if (usedOutputPaths.Add(Path.GetFullPath(candidate)))
            {
                return candidate;
            }
        }
    }

    private static string WithFileNameSuffix(string path, string suffix)
    {
        var directory = Path.GetDirectoryName(path) ?? string.Empty;
        var name = Path.GetFileNameWithoutExtension(path);
        return Path.Combine(directory, $"{name}{suffix}{Path.GetExtension(path)}");
    }
}
