namespace Excel数值格式批处理器.Core;

[Flags]
public enum ProcessingMode
{
    None = 0,
    NumberFormat = 1,
    BorderUniform = 2
}

public enum InputMode
{
    Files,
    Folder
}

public sealed record BatchRequest(
    InputMode Mode,
    IReadOnlyCollection<string> SelectedFiles,
    string? SelectedFolder,
    bool IncludeSubfolders,
    string? OutputRootDirectory,
    ProcessingMode ProcessingModes);

public sealed record PlannedFileOperation(string SourcePath, string OutputPath);

public enum PageOrientation
{
    Portrait,
    Landscape
}

public readonly record struct SheetBounds(int MinRow, int MaxRow, int MinColumn, int MaxColumn, bool IsEmpty);

public sealed record ColumnAnalysisResult(
    SheetBounds Bounds,
    int HeaderStartRow,
    int HeaderEndRow,
    IReadOnlySet<int> ExcludedColumns,
    IReadOnlyDictionary<int, string> ColumnHeaders)
{
    /// <summary>主表头及同页下方各子表头分段；按起始行升序排列。</summary>
    public IReadOnlyList<HeaderBlock> HeaderBlocks { get; init; } = [];

    /// <summary>返回覆盖指定行的表头段；该行若落在段内即为表头行。</summary>
    public HeaderBlock? FindHeaderBlock(int row)
    {
        var low = 0;
        var high = HeaderBlocks.Count - 1;
        HeaderBlock? found = null;
        while (low <= high)
        {
            var middle = (low + high) / 2;
            var block = HeaderBlocks[middle];
            if (block.StartRow <= row)
            {
                found = block;
                low = middle + 1;
            }
            else
            {
                high = middle - 1;
            }
        }

        return found;
    }
}

public sealed record HeaderBlock(
    int StartRow,
    int EndRow,
    IReadOnlySet<int> ExcludedColumns,
    IReadOnlyDictionary<int, string> ColumnHeaders);

public sealed record A4PagePlan(
    PageOrientation Orientation,
    int FitToWidth,
    int FitToHeight,
    double EstimatedContentWidthPoints,
    double EstimatedContentHeightPoints,
    double PortraitScaleRatio,
    string? PrintAreaFormula,
    string? PrintTitlesFormula);

public sealed record BatchRunProgress(int ProcessedCount, int TotalCount, string Message);

public sealed record SingleFileFormatResult(
    string SourcePath, string OutputPath, int SheetCount, int FormattedCellCount, int BorderTouchedCount)
{
    /// <summary>不影响成品安全的保护性提示，例如启用“以显示精度为准”后保留原数字格式。</summary>
    public IReadOnlyList<string> Warnings { get; init; } = [];
}

public sealed record BatchRunSummary(
    int SuccessCount, int FailureCount, int FormattedCellCount, int BorderTouchedCount, IReadOnlyList<string> FailedMessages)
{
    public IReadOnlyList<string> Warnings { get; init; } = [];

    public string CompletionMessage => $"成功 {SuccessCount} 个，失败 {FailureCount} 个。"
        + $"调整数字格式 {FormattedCellCount} 个单元格，统一边框样式 {BorderTouchedCount} 项。"
        + (Warnings.Count == 0 ? string.Empty : $" 另有 {Warnings.Count} 条保护性提示。");
}
