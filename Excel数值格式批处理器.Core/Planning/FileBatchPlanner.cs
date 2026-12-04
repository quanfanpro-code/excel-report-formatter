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

        var rawPlan = request.Mode switch
        {
            InputMode.Files => CollectFilePairs(request),
            InputMode.Folder => CollectFolderPairs(request),
            _ => throw new ArgumentOutOfRangeException(nameof(request.Mode))
        };

        var sourcePaths = rawPlan.Select(item => ResolveCanonicalPath(item.SourcePath))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        // 先校验原始规划是否会直接撞上任一源工作簿（含目录联结/别名），避免把错误的“输出目录=源目录”静默改名掩盖。
        foreach (var item in rawPlan)
        {
            if (sourcePaths.Contains(ResolveCanonicalPath(item.OutputPath)))
            {
                throw new InvalidOperationException($"输出路径会覆盖源工作簿：{item.OutputPath}");
            }
        }

        // 再对批内重名及磁盘上已存在的非源成品自动追加序号避让，绝不静默覆盖任何已有文件。
        var finalPlan = new List<PlannedFileOperation>(rawPlan.Count);
        var usedOutputs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in rawPlan)
        {
            var safeOutput = ResolveDuplicateOutputPath(item.OutputPath, sourcePaths, usedOutputs);
            finalPlan.Add(new PlannedFileOperation(item.SourcePath, safeOutput));
        }

        return finalPlan;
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

    private static List<PlannedFileOperation> CollectFilePairs(BatchRequest request)
    {
        if (request.SelectedFiles.Count == 0)
        {
            throw new ArgumentException("至少要选择一个文件。");
        }

        var plan = new List<PlannedFileOperation>();
        foreach (var sourcePath in request.SelectedFiles.Where(IsSupportedExcelFile))
        {
            var outputPath = string.IsNullOrWhiteSpace(request.OutputRootDirectory)
                ? WithFormattedSuffix(sourcePath)
                : Path.Combine(request.OutputRootDirectory, Path.GetFileName(sourcePath));
            plan.Add(new PlannedFileOperation(sourcePath, outputPath));
        }

        return plan;
    }

    private static List<PlannedFileOperation> CollectFolderPairs(BatchRequest request)
    {
        return EnumerateFolderFiles(request, "*.xlsx")
            .Where(IsSupportedExcelFile)
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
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

        var rootDir = Path.GetFullPath(request.SelectedFolder);
        var canonicalRoot = EnsureTrailingSeparator(ResolveCanonicalPath(rootDir));
        var pending = new Queue<string>();
        var visitedDirs = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { canonicalRoot };
        pending.Enqueue(rootDir);

        while (pending.Count > 0)
        {
            var currentDir = pending.Dequeue();
            foreach (var file in Directory.EnumerateFiles(currentDir, pattern, SearchOption.TopDirectoryOnly))
            {
                var canonicalFile = ResolveCanonicalPath(file);
                if (canonicalFile.StartsWith(canonicalRoot, StringComparison.OrdinalIgnoreCase))
                {
                    yield return file;
                }
            }

            if (!request.IncludeSubfolders)
            {
                continue;
            }

            foreach (var subDir in Directory.EnumerateDirectories(currentDir, "*", SearchOption.TopDirectoryOnly))
            {
                var canonicalSub = EnsureTrailingSeparator(ResolveCanonicalPath(subDir));
                if (!canonicalSub.StartsWith(canonicalRoot, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (visitedDirs.Add(canonicalSub))
                {
                    pending.Enqueue(subDir);
                }
            }
        }
    }

    private static string EnsureTrailingSeparator(string path) =>
        path.EndsWith(Path.DirectorySeparatorChar) || path.EndsWith(Path.AltDirectorySeparatorChar)
            ? path
            : path + Path.DirectorySeparatorChar;

    private static bool IsSupportedExcelFile(string path) =>
        string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase)
        && !IsLockFile(path);

    private static bool IsLockFile(string path) => Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal);

    private static string WithFormattedSuffix(string path) =>
        WithFileNameSuffix(path, "_已排版");

    private static string ResolveDuplicateOutputPath(string proposedPath, HashSet<string> sourcePaths, HashSet<string> usedOutputPaths)
    {
        var canonicalProposed = ResolveCanonicalPath(proposedPath);
        if (!sourcePaths.Contains(canonicalProposed) && !File.Exists(canonicalProposed) && usedOutputPaths.Add(canonicalProposed))
        {
            return proposedPath;
        }

        for (var index = 2; ; index++)
        {
            var candidate = WithFileNameSuffix(proposedPath, $" ({index})");
            var canonicalCandidate = ResolveCanonicalPath(candidate);
            if (!sourcePaths.Contains(canonicalCandidate) && !File.Exists(canonicalCandidate) && usedOutputPaths.Add(canonicalCandidate))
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
