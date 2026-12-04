using System.IO.Compression;
using System.Xml.Linq;
using Excel数值格式批处理器.Core.Analysis;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Core;

public sealed class ExcelWorkbookFormatter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;

    public SingleFileFormatResult FormatFile(string sourcePath, string outputPath, ProcessingMode processingModes,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        sourcePath = Path.GetFullPath(sourcePath);
        outputPath = Path.GetFullPath(outputPath);
        var canonicalSource = FileBatchPlanner.ResolveCanonicalPath(sourcePath);
        var canonicalOutput = FileBatchPlanner.ResolveCanonicalPath(outputPath);
        if (string.Equals(canonicalSource, canonicalOutput, StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException("输出路径不能与源工作簿相同。");
        }

        if (File.Exists(canonicalOutput))
        {
            throw new InvalidOperationException($"目标输出文件已存在，为防覆盖已有成果已拒绝写入：{outputPath}");
        }

        // 在发布成品前锁住源文件，目录别名也不能绕过 Windows 的覆盖保护。
        using var source = File.Open(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read);
        OpenXmlPackageHelper.EnsureValidXlsxFile(sourcePath);
        var outputDirectory = Path.GetDirectoryName(outputPath)!;
        Directory.CreateDirectory(outputDirectory);
        var temp = Path.Combine(outputDirectory, $".{Guid.NewGuid():N}.tmp.xlsx");
        var ownsTemp = false;

        try
        {
            using (var copy = File.Open(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                ownsTemp = true;
                var buffer = new byte[64 * 1024];
                while (true)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var bytesRead = source.Read(buffer, 0, buffer.Length);
                    cancellationToken.ThrowIfCancellationRequested();
                    if (bytesRead == 0)
                    {
                        break;
                    }

                    copy.Write(buffer, 0, bytesRead);
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            File.SetAttributes(temp, FileAttributes.Hidden);
            var (sheets, formatted, borders, warnings) = Rewrite(temp, processingModes, cancellationToken);
            new WorkbookIntegrityValidator().Validate(sourcePath, temp, cancellationToken);
            File.SetAttributes(temp, FileAttributes.Normal);
            cancellationToken.ThrowIfCancellationRequested();
            File.Move(temp, outputPath, overwrite: false);
            ownsTemp = false;
            return new SingleFileFormatResult(sourcePath, outputPath, sheets, formatted, borders) { Warnings = warnings };
        }
        finally
        {
            if (ownsTemp)
            {
                File.Delete(temp);
            }
        }
    }

    public BatchRunSummary RunBatch(IReadOnlyList<PlannedFileOperation> plan, ProcessingMode processingModes,
        IProgress<BatchRunProgress>? progress = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ValidateBatchCanonicalPaths(plan);

        var sourceLocks = new List<FileStream>();
        var preLockErrors = new Dictionary<int, string>();
        try
        {
            for (var i = 0; i < plan.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var fullSource = Path.GetFullPath(plan[i].SourcePath);
                if (!File.Exists(fullSource))
                {
                    continue;
                }

                try
                {
                    sourceLocks.Add(File.Open(fullSource, FileMode.Open, FileAccess.Read, FileShare.Read));
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    preLockErrors[i] = $"处理失败：{plan[i].SourcePath}，文件正被其他程序占用或无读取权限（{ex.Message}）";
                }
            }

            var successes = 0;
            var formatted = 0;
            var borders = 0;
            var failures = new List<string>();
            var warnings = new List<string>();
            for (var i = 0; i < plan.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var operation = plan[i];
                string message;
                if (preLockErrors.TryGetValue(i, out var lockError))
                {
                    message = lockError;
                    failures.Add(message);
                }
                else
                {
                    try
                    {
                        var result = FormatFile(operation.SourcePath, operation.OutputPath, processingModes, cancellationToken);
                        successes++;
                        formatted += result.FormattedCellCount;
                        borders += result.BorderTouchedCount;
                        warnings.AddRange(result.Warnings.Select(warning => $"{result.OutputPath}：{warning}"));
                        message = $"排版完成：{result.OutputPath}";
                        if (result.Warnings.Count > 0)
                        {
                            message += $"；提示：{string.Join("；", result.Warnings)}";
                        }
                    }
                    catch (Exception exception) when (exception is not OperationCanceledException)
                    {
                        message = $"处理失败：{operation.SourcePath}，{exception.Message}";
                        failures.Add(message);
                    }
                }

                progress?.Report(new BatchRunProgress(successes + failures.Count, plan.Count, message));
            }

            return new BatchRunSummary(successes, failures.Count, formatted, borders, failures.AsReadOnly())
            {
                Warnings = warnings.AsReadOnly()
            };
        }
        finally
        {
            foreach (var stream in sourceLocks)
            {
                stream.Dispose();
            }
        }
    }

    private static void ValidateBatchCanonicalPaths(IReadOnlyList<PlannedFileOperation> plan)
    {
        var canonicalSources = plan
            .Select(item => FileBatchPlanner.ResolveCanonicalPath(item.SourcePath))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var canonicalOutputs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in plan)
        {
            var canonicalOutput = FileBatchPlanner.ResolveCanonicalPath(item.OutputPath);
            if (canonicalSources.Contains(canonicalOutput))
            {
                throw new InvalidOperationException($"输出路径会覆盖源工作簿：{item.OutputPath}");
            }

            if (!canonicalOutputs.Add(canonicalOutput))
            {
                throw new InvalidOperationException($"批处理中存在指向同一文件的重复输出路径：{item.OutputPath}");
            }
        }
    }

    private static (int Sheets, int Formatted, int Borders, IReadOnlyList<string> Warnings) Rewrite(string path,
        ProcessingMode modes, CancellationToken cancellationToken)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        new ThemeFontRewriter().Rewrite(archive, cancellationToken);
        var workbookPath = OpenXmlPackageHelper.ResolveWorkbookPartPath(archive);
        var workbook = OpenXmlPackageHelper.LoadXmlEntry(archive, workbookPath);
        var sheets = OpenXmlPackageHelper.ReadWorksheetParts(archive);
        var loadedWorksheets = sheets.Select(part =>
        {
            cancellationToken.ThrowIfCancellationRequested();
            return (Part: part, Document: OpenXmlPackageHelper.LoadXmlEntry(archive, part.EntryPath));
        }).ToArray();
        var containsFormatDependentFormula = OpenXmlPackageHelper.ContainsFormatDependentDefinedName(workbook.Root!)
            || loadedWorksheets.Any(item => OpenXmlPackageHelper.ContainsFormatDependentFormula(item.Document.Root!));
        var stylesPath = OpenXmlPackageHelper.EnsureStylesPart(archive);
        var styles = OpenXmlPackageHelper.LoadXmlEntry(archive, stylesPath);
        var sharedStringsPath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/sharedStrings")
            ?? (archive.GetEntry(OpenXmlPackageHelper.CombinePartPath(workbookPath, "sharedStrings.xml")) is not null
                ? OpenXmlPackageHelper.CombinePartPath(workbookPath, "sharedStrings.xml") : null);
        var sharedStringsDoc = sharedStringsPath is null ? null
            : OpenXmlPackageHelper.LoadXmlEntry(archive, sharedStringsPath);
        var sharedStrings = StylesheetRewriter.ReadSharedStringValues(sharedStringsDoc?.Root, cancellationToken);
        var styleRewriter = new StylesheetRewriter();
        var styleStats = styleRewriter.RewriteGlobalStyle(styles, sharedStringsDoc,
            ExcelFormattingRules.IncludesBorderUniform(modes), containsFormatDependentFormula, cancellationToken);
        StylesheetRewriter.ClearTableBanding(archive, cancellationToken);

        var columnAnalyzer = new HeaderAndColumnAnalyzer();
        var numberRewriter = new NumberFormatRewriter();
        var widthProtector = new ColumnWidthProtector();
        var layoutAnalyzer = new A4PageLayoutAnalyzer();
        var layoutRewriter = new PrintLayoutRewriter();
        var formatNumbers = ExcelFormattingRules.IncludesNumberFormat(modes);
        var precisionAsDisplayed = OpenXmlPackageHelper.IsPrecisionAsDisplayed(workbook.Root!);
        var preserveNumberFormats = formatNumbers && (precisionAsDisplayed || containsFormatDependentFormula);
        var warnings = new List<string>();
        if (formatNumbers && precisionAsDisplayed)
        {
            warnings.Add("该工作簿启用了“以显示精度为准”，已保留原数字格式以防改变公式计算结果。");
        }

        if (formatNumbers && containsFormatDependentFormula)
        {
            warnings.Add("检测到工作簿包含依赖显示格式的公式，已保留原数字格式以防改变计算结果。");
        }

        var formatted = 0;
        foreach (var (part, worksheet) in loadedWorksheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            StylesheetRewriter.StripVisualColorRules(worksheet.Root!, cancellationToken);
            if (part.State != "visible")
            {
                StylesheetRewriter.RewriteRichText(worksheet.Root!.Descendants(Ns + "is"), cancellationToken);
                PrintLayoutRewriter.RewriteViews(worksheet.Root!, pageBreakPreview: false, cancellationToken);
                continue;
            }

            EnsureWorkbookView(workbook.Root!, part.LocalSheetIndex);
            var columns = columnAnalyzer.Analyze(worksheet, sharedStrings, cancellationToken);
            if (formatNumbers && !preserveNumberFormats)
            {
                var requiredWidths = new Dictionary<int, double>();
                formatted += numberRewriter.RewriteWorksheet(worksheet, styles, columns, requiredWidths, cancellationToken);
                widthProtector.Widen(worksheet, requiredWidths);
            }
            else
            {
                StylesheetRewriter.RewriteRichText(worksheet.Root!.Descendants(Ns + "is"), cancellationToken);
                if (preserveNumberFormats)
                {
                    // 即使整本保留原数字格式，字体已换成新罗马，日期与单位缩放金额仍要防井号。
                    var requiredWidths = new Dictionary<int, double>();
                    numberRewriter.RecordPreservedWidths(worksheet, styles, columns, requiredWidths, cancellationToken);
                    widthProtector.Widen(worksheet, requiredWidths);
                }
            }

            var existingPrintAreas = PrintLayoutRewriter.TryReadExistingPrintAreas(
                workbook, part.LocalSheetIndex, columns.Bounds);
            var layout = layoutAnalyzer.Analyze(part.Name, worksheet, sharedStrings, columns, existingPrintAreas, cancellationToken);
            layoutRewriter.RewriteWorksheet(worksheet, layout, cancellationToken);
            layoutRewriter.EnsureDefinedNames(workbook, part.LocalSheetIndex, layout);
        }

        var allDocs = loadedWorksheets.Select(item => item.Document).ToArray();
        NumberFormatRewriter.CompactCellFormats(styles, allDocs, cancellationToken);

        foreach (var (part, worksheet) in loadedWorksheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            OpenXmlPackageHelper.SaveXmlEntry(archive, part.EntryPath, worksheet);
        }

        cancellationToken.ThrowIfCancellationRequested();
        OpenXmlPackageHelper.SaveXmlEntry(archive, stylesPath, styles);
        OpenXmlPackageHelper.SaveXmlEntry(archive, workbookPath, workbook);
        if (sharedStringsDoc is not null && sharedStringsPath is not null)
        {
            cancellationToken.ThrowIfCancellationRequested();
            OpenXmlPackageHelper.SaveXmlEntry(archive, sharedStringsPath, sharedStringsDoc);
        }

        return (sheets.Count, formatted, styleStats.BordersUpdated, warnings.AsReadOnly());
    }

    private static void EnsureWorkbookView(XElement workbook, int visibleSheetIndex)
    {
        var views = workbook.Element(Ns + "bookViews");
        if (views is null)
        {
            views = new XElement(Ns + "bookViews");
            OpenXmlPackageHelper.InsertWorkbookElementInOrder(workbook, views);
        }

        if (views.Element(Ns + "workbookView") is null)
        {
            views.Add(new XElement(Ns + "workbookView", new XAttribute("activeTab", visibleSheetIndex)));
        }
    }
}
