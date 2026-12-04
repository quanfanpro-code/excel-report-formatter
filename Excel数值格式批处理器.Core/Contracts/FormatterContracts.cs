namespace Excel数值格式批处理器.Core;

[Flags]
public enum ProcessingMode
{
    None = 0,
    NumberFormat = 1,
    BorderUniform = 2
}

public enum BorderUniformMode
{
    AllUsedRangeBorders,
    ExistingBordersOnly
}

public enum CellValueKind
{
    Empty,
    Number,
    Text,
    Boolean,
    Error
}

public readonly record struct CellInspectionInfo(
    CellValueKind ValueKind,
    bool HasFormula,
    bool IsDateValue,
    bool IsPercentageFormat,
    string? NumberFormat);

public readonly record struct BorderStyleOptions(int LineStyle, int Weight, int ColorIndex);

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
    ProcessingMode ProcessingModes,
    BorderUniformMode BorderUniformMode);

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
    string SourcePath, string OutputPath, int SheetCount, int FormattedCellCount, int BorderTouchedCount);

public sealed record BatchRunSummary(
    int SuccessCount, int FailureCount, int FormattedCellCount, int BorderTouchedCount, IReadOnlyList<string> FailedMessages);
