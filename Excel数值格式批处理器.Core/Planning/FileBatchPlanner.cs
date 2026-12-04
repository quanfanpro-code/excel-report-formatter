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

        var sourcePaths = plan.Select(item => ResolveCanonicalPath(item.SourcePath))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var seenOutputs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in plan)
        {
            var canonicalOutput = ResolveCanonicalPath(item.OutputPath);
            if (sourcePaths.Contains(canonicalOutput))
            {
                throw new InvalidOperationException($"输出路径会覆盖源工作簿：{item.OutputPath}");
            }

            if (!seenOutputs.Add(canonicalOutput))
            {
                throw new InvalidOperationException($"输出路径存在冲突：{item.OutputPath}");
            }
        }

        return plan;
    }

    internal static string ResolveCanonicalPath(string path)
    {
        var full = Path.GetFullPath(path);
        var root = Path.GetPathRoot(full);
        if (string.IsNullOrEmpty(root))
        {
            return full;
        }

        var relative = full[root.Length..];
        if (string.IsNullOrEmpty(relative))
        {
            return root;
        }

        var segments = relative.Split([Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar], StringSplitOptions.RemoveEmptyEntries);
        var current = root;
        var resolvedDepth = 0;
        for (var i = 0; i < segments.Length; i++)
        {
            current = Path.Combine(current, segments[i]);
            if (resolvedDepth >= 32)
            {
                continue;
            }

            FileSystemInfo? target = null;
            if (Directory.Exists(current))
            {
                target = Directory.ResolveLinkTarget(current, returnFinalTarget: true);
            }
            else if (File.Exists(current))
            {
                target = File.ResolveLinkTarget(current, returnFinalTarget: true);
            }

            if (target is not null)
            {
                resolvedDepth++;
                var remaining = i + 1 < segments.Length ? Path.Combine(segments[(i + 1)..]) : string.Empty;
                var combined = string.IsNullOrEmpty(remaining) ? target.FullName : Path.Combine(target.FullName, remaining);
                return ResolveCanonicalPath(combined);
            }
        }

        return Path.GetFullPath(current);
    }

    public IReadOnlyList<string> FindSkippedLegacyFiles(BatchRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        var paths = request.Mode switch
        {
            InputMode.Files => request.SelectedFiles,
            InputMode.Folder => EnumerateFolderFiles(request, "*.xls*"),
            _ => throw new ArgumentOutOfRangeException(nameof(request.Mode))
        };
        return paths.Where(path => Path.GetExtension(path)?.ToLowerInvariant() is (".xls" or ".xlsm") && !IsLockFile(path))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Order(StringComparer.OrdinalIgnoreCase)
            .ToArray();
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
        return EnumerateFolderFiles(request, "*.xlsx")
            .Where(IsSupportedExcelFile)
            .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
            .Select(path => new PlannedFileOperation(path,
                string.IsNullOrWhiteSpace(request.OutputRootDirectory)
                    ? WithFormattedSuffix(path)
                    : Path.Combine(request.OutputRootDirectory, Path.GetRelativePath(request.SelectedFolder!, path))))
            .ToList();
    }

    private static IEnumerable<string> EnumerateFolderFiles(BatchRequest request, string pattern)
    {
        if (string.IsNullOrWhiteSpace(request.SelectedFolder))
        {
            throw new ArgumentException("文件夹模式必须提供源目录。");
        }

        var option = request.IncludeSubfolders ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        return Directory.EnumerateFiles(request.SelectedFolder, pattern, option);
    }

    private static bool IsSupportedExcelFile(string path) =>
        string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase)
        && !IsLockFile(path);

    private static bool IsLockFile(string path) => Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal);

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
