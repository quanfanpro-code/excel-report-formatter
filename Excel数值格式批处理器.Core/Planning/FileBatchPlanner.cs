namespace Excel数值格式批处理器.Core;

using System.Text.RegularExpressions;

public sealed class FileBatchPlanner
{
    // 为 Windows 单段文件名预留安全余量，避免 253 字符源名加后缀后落盘失败。
    private const int MaxOutputFileNameLength = 250;
    private const string FormattedMarker = "_已排版";

    public IReadOnlyList<PlannedFileOperation> Plan(BatchRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (request.ProcessingModes == ProcessingMode.None)
        {
            throw new ArgumentException("至少要选择一种处理类型。");
        }

        EnsureOutputRootIsNotSourceRoot(request);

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

    /// <summary>
    /// 显式输出目录若与源文件所在目录相同，仍按原有防呆规则拒绝，避免成品与原稿混放。
    /// </summary>
    private static void EnsureOutputRootIsNotSourceRoot(BatchRequest request)
    {
        if (string.IsNullOrWhiteSpace(request.OutputRootDirectory))
        {
            return;
        }

        var outputRoot = EnsureTrailingSeparator(ResolveCanonicalPath(request.OutputRootDirectory));
        IEnumerable<string> sourceRoots = request.Mode switch
        {
            InputMode.Folder when !string.IsNullOrWhiteSpace(request.SelectedFolder) =>
                [EnsureTrailingSeparator(ResolveCanonicalPath(request.SelectedFolder))],
            InputMode.Files => request.SelectedFiles
                .Where(IsSupportedExcelFile)
                .Select(path => Path.GetDirectoryName(Path.GetFullPath(path))!)
                .Select(directory => EnsureTrailingSeparator(ResolveCanonicalPath(directory))),
            _ => []
        };
        if (sourceRoots.Any(root => string.Equals(root, outputRoot, StringComparison.OrdinalIgnoreCase)))
        {
            throw new InvalidOperationException($"输出目录不能与源文件所在目录相同：{request.OutputRootDirectory}");
        }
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
                : WithFormattedSuffix(Path.Combine(request.OutputRootDirectory, Path.GetFileName(sourcePath)));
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
                WithFormattedSuffix(string.IsNullOrWhiteSpace(request.OutputRootDirectory)
                    ? path
                    : Path.Combine(request.OutputRootDirectory, Path.GetRelativePath(request.SelectedFolder!, path)))))
            .ToList();
    }

    private static IEnumerable<string> EnumerateFolderFiles(BatchRequest request, string pattern)
    {
        if (string.IsNullOrWhiteSpace(request.SelectedFolder))
        {
            throw new ArgumentException("文件夹模式必须提供源目录。");
        }

        var rootDir = Path.GetFullPath(request.SelectedFolder);
        var lexicalRoot = EnsureTrailingSeparator(rootDir);
        var canonicalRoot = EnsureTrailingSeparator(ResolveCanonicalPath(rootDir));
        var canonicalOutput = ResolveOutputSubtree(request.OutputRootDirectory, lexicalRoot, canonicalRoot);
        var pending = new Queue<string>();
        var visitedDirs = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { canonicalRoot };
        pending.Enqueue(rootDir);

        while (pending.Count > 0)
        {
            var currentDir = pending.Dequeue();
            foreach (var file in Directory.EnumerateFiles(currentDir, pattern, SearchOption.TopDirectoryOnly))
            {
                if (IsFormattedOutputName(file))
                {
                    continue;
                }

                var canonicalFile = ResolveCanonicalPath(file);
                if (canonicalFile.StartsWith(canonicalRoot, StringComparison.OrdinalIgnoreCase)
                    && (canonicalOutput is null || !canonicalFile.StartsWith(canonicalOutput, StringComparison.OrdinalIgnoreCase)))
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

                if (canonicalOutput is not null && canonicalSub.StartsWith(canonicalOutput, StringComparison.OrdinalIgnoreCase))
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

    private static string? ResolveOutputSubtree(string? outputRoot, string lexicalRoot, string canonicalRoot)
    {
        if (string.IsNullOrWhiteSpace(outputRoot))
        {
            return null;
        }

        var fullOutput = Path.GetFullPath(outputRoot);
        var canonicalOutput = EnsureTrailingSeparator(ResolveCanonicalPath(fullOutput));
        if (canonicalOutput.Length <= canonicalRoot.Length
            || !canonicalOutput.StartsWith(canonicalRoot, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var lexicalOutput = EnsureTrailingSeparator(fullOutput);
        if (!lexicalOutput.StartsWith(lexicalRoot, StringComparison.OrdinalIgnoreCase)
            && !lexicalOutput.StartsWith(canonicalRoot, StringComparison.OrdinalIgnoreCase))
        {
            // 输出路径字面上不在源目录内，却经目录联结落进源目录子树：按原有安全规则直接拒绝。
            throw new InvalidOperationException($"输出目录通过目录联结指向源目录内部，可能覆盖源工作簿：{outputRoot}");
        }

        // 仅当输出目录是输入目录的真子目录时跳过；输出等于输入仍交给后续覆盖校验明确拒绝。
        return canonicalOutput;
    }

    internal static bool IsFormattedOutputName(string path) =>
        FindFormattedSuffixIndex(Path.GetFileNameWithoutExtension(path)) > 0;

    private static int FindFormattedSuffixIndex(string name)
    {
        var index = name.LastIndexOf(FormattedMarker, StringComparison.Ordinal);
        return index > 0 && Regex.IsMatch(name[(index + FormattedMarker.Length)..],
            @"^(?:\s*\(\d+\)|_\d+)*$", RegexOptions.CultureInvariant) ? index : -1;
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
        IsFormattedOutputName(path)
            ? WithFileNameSuffix(path, "_2")
            : WithFileNameSuffix(path, FormattedMarker);

    private static string ResolveDuplicateOutputPath(string proposedPath, HashSet<string> sourcePaths, HashSet<string> usedOutputPaths)
    {
        var canonicalProposed = ResolveCanonicalPath(proposedPath);
        if (!sourcePaths.Contains(canonicalProposed) && !File.Exists(canonicalProposed) && usedOutputPaths.Add(canonicalProposed))
        {
            return proposedPath;
        }

        var isFormatted = IsFormattedOutputName(proposedPath);
        for (var index = 2; ; index++)
        {
            var candidate = WithFileNameSuffix(proposedPath, isFormatted ? $"_{index}" : $" ({index})");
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
        var extension = Path.GetExtension(path);
        var name = Path.GetFileNameWithoutExtension(path);
        var markerIndex = FindFormattedSuffixIndex(name);
        if (markerIndex > 0)
        {
            var existingSuffix = name[markerIndex..];
            suffix = existingSuffix.Length + suffix.Length + extension.Length < MaxOutputFileNameLength
                ? existingSuffix + suffix : FormattedMarker + suffix;
            name = name[..markerIndex];
        }

        var budget = Math.Max(1, MaxOutputFileNameLength - suffix.Length - extension.Length);
        if (name.Length > budget)
        {
            var length = budget;
            if (char.IsHighSurrogate(name[length - 1]))
            {
                length--;
            }

            name = name[..length].TrimEnd(' ', '.');
            if (name.Length == 0)
            {
                name = "_";
            }
        }

        return Path.Combine(directory, $"{name}{suffix}{extension}");
    }
}
