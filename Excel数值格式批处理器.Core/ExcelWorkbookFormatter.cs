using System.IO.Compression;
using System.Xml.Linq;
using Excel数值格式批处理器.Core.Analysis;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Core;

public sealed class ExcelWorkbookFormatter
{
    private static readonly XNamespace Ns = OpenXmlPackageHelper.SpreadsheetNs;
    private const string WorkbookPath = "xl/workbook.xml";
    private const string StylesPath = "xl/styles.xml";
    private const string SharedStringsPath = "xl/sharedStrings.xml";

    public SingleFileFormatResult FormatFile(string sourcePath, string outputPath, ProcessingMode processingModes,
        BorderUniformMode borderMode, CancellationToken cancellationToken = default)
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
        var temp = Path.Combine(outputDirectory, $".{Path.GetFileNameWithoutExtension(outputPath)}.{Guid.NewGuid():N}.tmp.xlsx");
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
            var (sheets, formatted, borders) = Rewrite(temp, processingModes, borderMode, cancellationToken);
            new WorkbookIntegrityValidator().Validate(sourcePath, temp, cancellationToken);
            File.SetAttributes(temp, FileAttributes.Normal);
            cancellationToken.ThrowIfCancellationRequested();
            File.Move(temp, outputPath, overwrite: false);
            ownsTemp = false;
            return new SingleFileFormatResult(sourcePath, outputPath, sheets, formatted, borders);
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
        BorderUniformMode borderMode, IProgress<BatchRunProgress>? progress = null, CancellationToken cancellationToken = default)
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
                        var result = FormatFile(operation.SourcePath, operation.OutputPath, processingModes, borderMode, cancellationToken);
                        successes++;
                        formatted += result.FormattedCellCount;
                        borders += result.BorderTouchedCount;
                        message = $"排版完成：{result.OutputPath}";
                    }
                    catch (Exception exception) when (exception is not OperationCanceledException)
                    {
                        message = $"处理失败：{operation.SourcePath}，{exception.Message}";
                        failures.Add(message);
                    }
                }

                progress?.Report(new BatchRunProgress(successes + failures.Count, plan.Count, message));
            }

            return new BatchRunSummary(successes, failures.Count, formatted, borders, failures.AsReadOnly());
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

    private static (int Sheets, int Formatted, int Borders) Rewrite(string path, ProcessingMode modes,
        BorderUniformMode borderMode, CancellationToken cancellationToken)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        new ThemeFontRewriter().Rewrite(archive, cancellationToken);
        var workbook = OpenXmlPackageHelper.LoadXmlEntry(archive, WorkbookPath);
        var sheets = OpenXmlPackageHelper.ReadWorksheetParts(archive);
        var stylesPath = OpenXmlPackageHelper.EnsureStylesPart(archive);
        var styles = OpenXmlPackageHelper.LoadXmlEntry(archive, stylesPath);
        var sharedStringsPath = OpenXmlPackageHelper.FindWorkbookRelationshipTarget(archive, "/sharedStrings")
            ?? (archive.GetEntry(SharedStringsPath) is not null ? SharedStringsPath : null);
        var sharedStringsDoc = sharedStringsPath is null ? null
            : OpenXmlPackageHelper.LoadXmlEntry(archive, sharedStringsPath);
        var sharedStrings = StylesheetRewriter.ReadSharedStringValues(sharedStringsDoc?.Root, cancellationToken);
        var styleRewriter = new StylesheetRewriter();
        var styleStats = ExcelFormattingRules.IncludesBorderUniform(modes)
            ? styleRewriter.RewriteGlobalStyle(styles, sharedStringsDoc, borderMode, cancellationToken)
            : styleRewriter.RewriteGlobalStyle(styles, sharedStringsDoc, rewriteBorders: false, cancellationToken);
        StylesheetRewriter.ClearTableBanding(archive, cancellationToken);

        var columnAnalyzer = new HeaderAndColumnAnalyzer();
        var numberRewriter = new NumberFormatRewriter();
        var layoutAnalyzer = new A4PageLayoutAnalyzer();
        var layoutRewriter = new PrintLayoutRewriter();
        var formatNumbers = ExcelFormattingRules.IncludesNumberFormat(modes);
        var formatted = 0;
        var loadedWorksheets = new List<(string EntryPath, XDocument Document)>(sheets.Count);
        foreach (var part in sheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var worksheet = OpenXmlPackageHelper.LoadXmlEntry(archive, part.EntryPath);
            loadedWorksheets.Add((part.EntryPath, worksheet));
            StylesheetRewriter.StripVisualColorRules(worksheet.Root!, cancellationToken);
            if (part.State != "visible")
            {
                StylesheetRewriter.RewriteRichText(worksheet.Root!.Elements(Ns + "sheetData")
                    .Elements(Ns + "row").Elements(Ns + "c").Elements(Ns + "is"), cancellationToken);
                PrintLayoutRewriter.RewriteViews(worksheet.Root!, pageBreakPreview: false, cancellationToken);
                continue;
            }

            EnsureWorkbookView(workbook.Root!, part.LocalSheetIndex);
            var columns = columnAnalyzer.Analyze(worksheet, sharedStrings, cancellationToken);
            if (formatNumbers)
            {
                formatted += numberRewriter.RewriteWorksheet(worksheet, styles, columns, cancellationToken);
            }
            else
            {
                StylesheetRewriter.RewriteRichText(worksheet.Root!.Elements(Ns + "sheetData")
                    .Elements(Ns + "row").Elements(Ns + "c").Elements(Ns + "is"), cancellationToken);
            }

            var existingPrintAreas = PrintLayoutRewriter.TryReadExistingPrintAreas(workbook, part.LocalSheetIndex);
            var layout = layoutAnalyzer.Analyze(part.Name, worksheet, sharedStrings, columns, existingPrintAreas, cancellationToken);
            layoutRewriter.RewriteWorksheet(worksheet, layout, cancellationToken);
            layoutRewriter.EnsureDefinedNames(workbook, part.LocalSheetIndex, layout);
        }

        var allDocs = loadedWorksheets.Select(item => item.Document).ToArray();
        NumberFormatRewriter.CompactCellFormats(styles, allDocs, cancellationToken);

        foreach (var (entryPath, worksheet) in loadedWorksheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            OpenXmlPackageHelper.SaveXmlEntry(archive, entryPath, worksheet);
        }

        cancellationToken.ThrowIfCancellationRequested();
        OpenXmlPackageHelper.SaveXmlEntry(archive, stylesPath, styles);
        OpenXmlPackageHelper.SaveXmlEntry(archive, WorkbookPath, workbook);
        if (sharedStringsDoc is not null && sharedStringsPath is not null)
        {
            cancellationToken.ThrowIfCancellationRequested();
            OpenXmlPackageHelper.SaveXmlEntry(archive, sharedStringsPath, sharedStringsDoc);
        }

        return (sheets.Count, formatted, styleStats.BordersUpdated);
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
