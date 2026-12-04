# Excel出报告排版器 — TDD 实施计划

> **执行分工声明**：本计划全部业务代码与测试代码由本机 **Codex CLI**（`gpt-6.2-sol`，推理强度 `xhigh`）按红-绿-重构（TDD）节奏落地实现；Antigravity 负责修改前完整备份、逐任务调度与代码复核、真实复杂工作簿端到端验收以及最终文档与开源发布。

- **对应需求**：`docs/requirements/2026-12-04-excel-report-formatter-requirement.md`
- **对应设计**：`docs/superpowers/specs/2026-12-04-excel-report-formatter-design.md`
- **领域词汇表**：`CONTEXT.md`
- **架构决策**：`docs/adr/0001-direct-openxml-zip-editing-without-com.md`、`docs/adr/0002-move-modular-xml-engine-to-core.md`
- **目标解决方案**：`<项目根目录>\Excel数值格式批处理器.sln`
- **日期**：2026-12-04
- **流程阶段**：需求优先工作流 · 阶段 3（实施计划）

---

## 一、实施前必须完成的保护前置动作

1. **完整备份现有工程**（执行任何代码改动前，由 Antigravity 完成并核对）：
   - 将 `<项目根目录>`（排除 `bin`、`obj`、`.trae`）完整复制到 `%USERPROFILE%\BackUp\Excel数值格式批处理器_YYYYMMDD_HHMMSS\`，并核对文件总数与关键源码一致。
2. **清理旧路径清单（需在检查点 3 获得用户明确同意，且仅在备份校验成功后通过 Windows 回收站移入）**：
   - `Excel数值格式批处理器.App\ExcelBatchFormatter.cs`（原 1,628 行单体引擎，拆分为 `Core` 层模块化引擎后退役）
   - `Excel数值格式批处理器.Core\ExcelFormattingRules.cs`（迁入 `Core\Rules\ExcelFormattingRules.cs`）
   - `Excel数值格式批处理器.Core\FileBatchPlanner.cs`（迁入 `Core\Planning\FileBatchPlanner.cs`）
3. **测试与构建基准命令**（每个任务完成后必须运行并全绿通过）：
   - 单元测试：`dotnet test "<项目根目录>\Excel数值格式批处理器.Tests\Excel数值格式批处理器.Tests.csproj" --nologo`
   - 完整构建：`dotnet build "<项目根目录>\Excel数值格式批处理器.sln" --nologo`

---

## 二、任务拆分总览与依赖顺序

| 任务编号 | 模块归属 | 核心交付物 | 依赖 |
|---|---|---|---|
| Task 1 | Core 契约、规则与文件规划 | `Contracts/FormatterContracts.cs`、`Rules/ExcelFormattingRules.cs`、`Planning/FileBatchPlanner.cs` 及单元测试 | 无 |
| Task 2 | Core 底层 OpenXML 工具层 | `OpenXml/OpenXmlPackageHelper.cs` 及单元测试 | Task 1 |
| Task 3 | Core 表头与非金额业务列识别 | `Analysis/HeaderAndColumnAnalyzer.cs` 及单元测试 | Task 1, Task 2 |
| Task 4 | Core A4 页面方案分析器 | `Analysis/A4PageLayoutAnalyzer.cs` 及单元测试 | Task 1, Task 2, Task 3 |
| Task 5 | Core 主题字体、素雅黑白样式与数字格式改写器 | `OpenXml/ThemeFontRewriter.cs`、`OpenXml/StylesheetRewriter.cs`、`OpenXml/NumberFormatRewriter.cs` 及单元测试 | Task 1, Task 2, Task 3 |
| Task 6 | Core 打印排版改写器、完整性门禁与总门面 | `OpenXml/PrintLayoutRewriter.cs`、`OpenXml/WorkbookIntegrityValidator.cs`、`ExcelWorkbookFormatter.cs` 及端到端集成测试 | Task 1–5 |
| Task 7 | App 薄 UI 壳升级与全项目架构约束测试 | 更新 `MainWindow.xaml`、`MainWindow.xaml.cs`、`ExcelBatchFormatterSourceTests.cs`、`InteropDependencyTests.cs`、`MainWindowSourceTests.cs` | Task 6 |

---

## 三、分任务详细 TDD 实施步骤

### Task 1：Core 契约类型、核心排版规则与批处理文件规划器

**目标文件**：
- 新建 `Excel数值格式批处理器.Core\Contracts\FormatterContracts.cs`
- 新建 `Excel数值格式批处理器.Core\Rules\ExcelFormattingRules.cs`（替代旧 `Core\ExcelFormattingRules.cs`）
- 新建 `Excel数值格式批处理器.Core\Planning\FileBatchPlanner.cs`（替代旧 `Core\FileBatchPlanner.cs`）
- 更新 `Excel数值格式批处理器.Tests\ExcelFormattingRulesTests.cs`
- 更新 `Excel数值格式批处理器.Tests\FileBatchPlannerTests.cs`

**接口与核心签名（统一命名空间 `Excel数值格式批处理器.Core`）**：
1. `Contracts\FormatterContracts.cs`：
   - 保留并集中定义：`ProcessingMode`（Flags：`None`, `NumberFormat`, `BorderUniform`）、`BorderUniformMode`、`CellValueKind`、`CellInspectionInfo`、`BorderStyleOptions`、`InputMode`、`BatchRequest`、`PlannedFileOperation`。
   - 新增引擎与分析记录类型：
     - `public enum PageOrientation { Portrait, Landscape }`
     - `public readonly record struct SheetBounds(int MinRow, int MaxRow, int MinColumn, int MaxColumn, bool IsEmpty)`
     - `public sealed record ColumnAnalysisResult(SheetBounds Bounds, int HeaderStartRow, int HeaderEndRow, IReadOnlySet<int> ExcludedColumns, IReadOnlyDictionary<int, string> ColumnHeaders)`
     - `public sealed record A4PagePlan(PageOrientation Orientation, int FitToWidth, int FitToHeight, double EstimatedContentWidthPoints, double EstimatedContentHeightPoints, double PortraitScaleRatio, string? PrintAreaFormula, string? PrintTitlesFormula)`
     - `public sealed record BatchRunProgress(int ProcessedCount, int TotalCount, string Message)`
     - `public sealed record SingleFileFormatResult(string SourcePath, string OutputPath, int SheetCount, int FormattedCellCount, int BorderTouchedCount)`
     - `public sealed record BatchRunSummary(int SuccessCount, int FailureCount, int FormattedCellCount, int BorderTouchedCount, IReadOnlyList<string> FailedMessages)`
2. `Rules\ExcelFormattingRules.cs`：
   - 常量更新：
     - `GetTargetNumberFormat()` 返回 `"#,##0.00;-#,##0.00"`（无货币符号两位小数货币格式，零值由全表 `showZeros="0"` 统一隐藏，不强行改短横线）。
     - `GetTargetPercentageFormat()` 返回 `"0.00%"`。
     - `GetTargetChineseFontName()` 返回 `"宋体"`；`GetTargetWesternFontName()` 返回 `"Times New Roman"`。
     - `GetPureBlackHex()` 返回 `"FF000000"`。
     - 页边距常量（厘米与英寸双出口）：上 `2.0cm`（`0.7874in`）、下 `3.0cm`（`1.1811in`）、左 `1.5cm`（`0.5906in`）、右 `1.5cm`（`0.5906in`）、页眉 `0.8cm`（`0.3150in`）、页脚 `0.8cm`（`0.3150in`）。
     - A4 尺寸与阈值常量：`A4PaperSize = 9`、`PortraitScaleThreshold = 0.70d`、`SinglePageHeightTolerance = 1.15d`、`DefaultFooterText = "&C&\"Times New Roman,常规\"&9第 &P 页，共 &N 页"`。
   - 判定方法：
     - `bool IsBuiltInDateFormatId(int numFmtId)`：命中 `14..22`、`45..47`、`55..58` 返回 `true`。
     - `bool IsBuiltInPercentageFormatId(int numFmtId)`：命中 `9` 或 `10` 返回 `true`。
     - `bool IsDateNumberFormat(string? numberFormat)`：识别日期/时间格式（保护 `#,##0` 数值格式不被误判）。
     - `bool IsNonMonetaryHeaderText(string? headerText)`：命中非金额关键词（`序号、编号、代码、编码、行次、栏次、年度、年份、月份、期间、凭证号、发票号、账号、税号、手机、电话、邮编、天数、月数、笔数、张数、人数、户数、套数、件数、份数、数量、期数`）且**不同时包含**金额后缀词（`金额、单价、原值、净值、余额、费用、成本、税额、合计、（元）、（万元）、(元)、(万元)`）时返回 `true`。
     - `bool ShouldFormat(CellInspectionInfo cell)`：非数字、日期值、日期格式均返回 `false`。
3. `Planning\FileBatchPlanner.cs`：
   - 保留现有文件/文件夹扫描、未指定输出目录自动追加 `_已排版.xlsx`、重名避让 ` (2)` 逻辑。
   - 新增规则：
     - 跳过 `~$` 开头的 Excel 临时锁定文件；
     - 校验每一条计划的 `SourcePath` 与 `OutputPath`（经 `Path.GetFullPath` 规范化后不区分大小写）绝不相同，若相同立即抛出 `InvalidOperationException`。

**TDD 步骤**：
1. **Red**：先在 `ExcelFormattingRulesTests.cs` 与 `FileBatchPlannerTests.cs` 编写覆盖新规则的失败测试：
   - `普通数字目标格式_应该是无符号两位小数货币格式`（断言 `#,##0.00;-#,##0.00`）；
   - `非金额表头关键词_应排除非金额列但保留含金额后缀的列`（`InlineData("年度", true)`、`InlineData("序号", true)`、`InlineData("凭证号", true)`、`InlineData("2024年金额", false)`、`InlineData("数量合计", false)`、`InlineData("期数（元）", false)`）；
   - `内置日期与百分比格式编号_应准确识别`；
   - `页边距常量_应符合上2下3左右1点5页眉页脚0点8厘米`；
   - `文件夹扫描_应自动跳过临时锁定文件`（`~$预算表.xlsx` 被过滤）；
   - `输出目录等于源目录且会覆盖源工作簿时_应抛出异常`。
2. **Green**：实现 `FormatterContracts.cs`、`ExcelFormattingRules.cs`、`FileBatchPlanner.cs`，删除旧根路径重复文件（在用户确认并完成备份后通过回收站移入），使 `dotnet test` 全部通过。
3. **Refactor**：确认零编译警告、无重复常量。

---

### Task 2：Core 底层 OpenXML ZIP 与安全 XML 工具层

**目标文件**：
- 新建 `Excel数值格式批处理器.Core\OpenXml\OpenXmlPackageHelper.cs`
- 新建 `Excel数值格式批处理器.Tests\OpenXmlPackageHelperTests.cs`

**接口与核心职责（命名空间 `Excel数值格式批处理器.Core.OpenXml`）**：
- `public static class OpenXmlPackageHelper`：
  - 命名空间常量：`SpreadsheetNs`（`http://schemas.openxmlformats.org/spreadsheetml/2006/main`）、`RelNs`（`http://schemas.openxmlformats.org/officeDocument/2006/relationships`）、`PackageRelNs`（`http://schemas.openxmlformats.org/package/2006/relationships`）、`DrawingNs`（`http://schemas.openxmlformats.org/drawingml/2006/main`）。
  - `bool IsOle2EncryptedOrLegacyFile(string filePath)`：读取前 8 字节检测 `D0 CF 11 E0 A1 B1 1A E1`。
  - `void EnsureValidXlsxFile(string filePath)`：检测存在性、扩展名、非 OLE2 加密文件、可作为合法 ZIP 打开且包含 `xl/workbook.xml`。
  - `XDocument LoadXmlEntry(ZipArchive archive, string entryPath)` / `void SaveXmlEntry(ZipArchive archive, string entryPath, XDocument document)`（使用无 BOM UTF-8 写入 XML，符合 OpenXML 标准）。
  - `IReadOnlyList<WorksheetPartInfo> ReadWorksheetParts(ZipArchive archive)`：解析 `xl/workbook.xml` 与 `xl/_rels/workbook.xml.rels`，返回按工作簿实际顺序排列的 `WorksheetPartInfo(int LocalSheetIndex, string SheetId, string Name, string State, string EntryPath)`（`LocalSheetIndex` 为 0-based 序号，正确处理 `/xl/...` 与相对路径 `worksheets/sheet1.xml`）。
  - `IReadOnlyList<string> ReadSharedStrings(ZipArchive archive)`：安全解析 `xl/sharedStrings.xml`（兼容 `<t>` 与富文本 `<r><t>` 拼接）。
  - 列索引与地址换算：`int ColumnNameToIndex(string columnName)`（`A->1`, `Z->26`, `AA->27`）、`string IndexToColumnName(int columnIndex)`、`(int Row, int Column) ParseCellReference(string cellRef)`、`(int StartRow, int StartCol, int EndRow, int EndCol) ParseRangeReference(string rangeRef)`、`string FormatSheetPrefix(string sheetName)`（自动单引号包裹并转义单引号 `'` -> `''`）。
  - **OpenXML 严格子节点顺序插入器**：
    - `void InsertWorksheetElementInOrder(XElement worksheetRoot, XElement element)`（严格遵循 OOXML Schema 顺序：`sheetPr`, `dimension`, `sheetViews`, `sheetFormatPr`, `cols`, `sheetData`, `sheetCalcPr`, `sheetProtection`, `protectedRanges`, `scenarios`, `autoFilter`, `sortState`, `dataConsolidate`, `customSheetViews`, `mergeCells`, `phoneticPr`, `conditionalFormatting`, `dataValidations`, `hyperlinks`, `printOptions`, `pageMargins`, `pageSetup`, `headerFooter`, `rowBreaks`, `colBreaks`, `customProperties`, `cellWatches`, `ignoredErrors`, `smartTags`, `drawing`, `legacyDrawing`, `legacyDrawingHF`, `drawingHF`, `picture`, `oleObjects`, `controls`, `webPublishItems`, `tableParts`, `extLst`）。
    - `void InsertWorkbookElementInOrder(XElement workbookRoot, XElement element)`（确保 `<definedNames>` 位于 `<sheets>` 之后、`<calcPr>` 之前）。
    - `void InsertFontChildInOrder(XElement fontElement, XElement child)`（确保 `<font>` 子节点满足 `b, i, strike, condense, extend, outline, shadow, u, vertAlign, sz, color, name, family, charset, scheme` 顺序）。

**TDD 步骤**：
1. **Red**：编写 `OpenXmlPackageHelperTests.cs`，覆盖列字母双向换算（`A/Z/AA/AZ/XFD`）、单元格与范围解析、含空格/连字符/单引号工作表名格式化、OLE2 加密头识别、工作表严格元素顺序插入（如在已有 `sheetData` 和 `extLst` 之间依次插入 `pageSetup`、`printOptions`、`pageMargins`、`headerFooter` 后顺序必须严格为 `printOptions -> pageMargins -> pageSetup -> headerFooter`）、`<definedNames>` 在 `<sheets>` 与 `<calcPr>` 之间插入。
2. **Green**：实现 `OpenXmlPackageHelper.cs`，运行 `dotnet test` 全绿。

---

### Task 3：Core 表头行与非金额业务列识别器

**目标文件**：
- 新建 `Excel数值格式批处理器.Core\Analysis\HeaderAndColumnAnalyzer.cs`
- 新建 `Excel数值格式批处理器.Tests\HeaderAndColumnAnalyzerTests.cs`

**接口与核心算法（命名空间 `Excel数值格式批处理器.Core.Analysis`）**：
- `public sealed class HeaderAndColumnAnalyzer`
- `public ColumnAnalysisResult Analyze(XDocument worksheetDoc, IReadOnlyList<string> sharedStrings, CancellationToken cancellationToken = default)`
- 核心逻辑：
  1. **读取全部非空单元格与合并单元格**：仅将真正有值（非空文本、数字、公式、布尔、错误）的单元格纳入有效打印区域边界；若合并单元格覆盖了有值左上角，则将该合并区域右下角一并纳入 `SheetBounds`，彻底避免末尾带空格式格的“幽灵空行空列”撑大打印区域。
  2. **空白工作表判定**：若无任何非空单元格，返回 `Bounds.IsEmpty = true`、`HeaderStartRow = 0`、`HeaderEndRow = 0`、空排除集。
  3. **定位表头行区间 `[HeaderStartRow..HeaderEndRow]`**：
     - 从 `Bounds.MinRow` 向下扫描前 10 行（不超过 `Bounds.MaxRow`）：
       - 若整行主要被一个跨多列（宽度 ≥ 2 且覆盖该行绝大多数有值列）的合并单元格占据，或全行仅有 1 个非空文本单元格（典型大标题/副标题/单位说明行），视为表前标题行跳过；
       - 首个包含 ≥ 2 个文本单元格且不包含纯数字（不含日期/金额值）的行判定为 `HeaderStartRow`；
       - 从 `HeaderStartRow` 起若其单元格向下跨行合并（`mergeCell` 跨多行），或紧邻下一行同样全部为文本且无数值（多级复合表头），则顺延扩展 `HeaderEndRow`（上限最多覆盖至 `Min(Bounds.MinRow + 5, Bounds.MaxRow)` 且不吞入数据行）。
       - 若前 10 行都未找到符合条件的文本表头行，则 `HeaderStartRow = 0`、`HeaderEndRow = 0`。
  4. **判定非金额业务列 `ExcludedColumns`**：
     - 规则 1（表头关键词）：对每列拼接 `[HeaderStartRow..HeaderEndRow]`（考虑跨列合并父表头继承）文本，调用 `ExcelFormattingRules.IsNonMonetaryHeaderText(headerText)`，命中则加入 `ExcludedColumns`。
     - 规则 2（纯序号首列特征）：考察 `Bounds.MinColumn` 在表头行下方（或全表）的非空单元格值——若有效数值单元格数量 ≥ 3、全部为无小数正整数，且从 `1` 开始严格递增（允许跳过合并汇总空行但数值严格满足 `1, 2, 3, ...` 或严格单调递增且首值等于 1），则将 `Bounds.MinColumn` 加入 `ExcludedColumns`。

**TDD 步骤**：
1. **Red**：编写 `HeaderAndColumnAnalyzerTests.cs`，构造工作表 XML 覆盖：
   - 空白表（`IsEmpty == true`）；
   - 带末尾仅设置边框但无值的幽灵空行空列（确认 `Bounds` 不被撑大）；
   - 大标题跨列合并（第 1 行）+ 单位说明（第 2 行）+ 多级复合表头（第 3–4 行）+ 数据行（确认 `HeaderStartRow=3, HeaderEndRow=4`）；
   - 非金额列识别：含“序号”“年度”“凭证号”“天数”“数量”被排除，而“2024年金额”“审核金额（元）”“数量合计”保留为金额列；
   - 无表头但最左侧列为 `1, 2, 3, 4` 严格递增正整数首列时，自动排除第 1 列；若首列为金额 `100.5, 200.0, 300.0` 则不排除。
2. **Green**：实现 `HeaderAndColumnAnalyzer.cs`，运行 `dotnet test` 全绿。

---

### Task 4：Core A4 页面方案分析器

**目标文件**：
- 新建 `Excel数值格式批处理器.Core\Analysis\A4PageLayoutAnalyzer.cs`
- 新建 `Excel数值格式批处理器.Tests\A4PageLayoutAnalyzerTests.cs`

**接口与核心算法（命名空间 `Excel数值格式批处理器.Core.Analysis`）**：
- `public sealed class A4PageLayoutAnalyzer`
- `public A4PagePlan Analyze(string sheetName, XDocument worksheetDoc, IReadOnlyList<string> sharedStrings, ColumnAnalysisResult columnAnalysis, CancellationToken cancellationToken = default)`
- 核心算法（与 Python `page_analyzer.py` 经真实 24 表验证一致）：
  1. **A4 可用宽高（单位：磅 `pt`，1 英寸 = 72 pt，1 厘米 = 72/2.54 pt）**：
     - 竖向 A4 纸张：`595.28 × 841.89 pt`；横向 A4 纸张：`841.89 × 595.28 pt`。
     - 扣除页边距（左右各 `1.5cm = 42.52 pt`，上 `2.0cm = 56.69 pt`，下 `3.0cm = 85.04 pt`）：
       - 竖向可用宽 `PortraitUsableWidth = 595.28 - 2 * 42.52 = 510.24 pt`，竖向可用高 `PortraitUsableHeight = 841.89 - 56.69 - 85.04 = 700.16 pt`；
       - 横向可用宽 `LandscapeUsableWidth = 841.89 - 2 * 42.52 = 756.85 pt`，横向可用高 `LandscapeUsableHeight = 595.28 - 56.69 - 85.04 = 453.55 pt`。
  2. **有效区域内容宽度估算**：
     - 解析 `<cols>/<col min max width customWidth>`，对 `[Bounds.MinColumn..Bounds.MaxColumn]` 的每一列：
       - 若存在显式列宽且 `> 0`，取显式宽度（上限截断合理值避免异常列宽）；
       - 若缺失，按该列单元格文本显示宽度估算（中文字符计 `2.0`，ASCII 计 `1.0`，取列内最大值并加 `2.0` 留白，下限保底 `9.0` 字符、上限 `50.0` 字符）；
       - 隐藏列（`hidden="1"`）宽度计 `0`；
       - 按 `1 字符宽度 ≈ 5.6 pt` 累加得 `EstimatedContentWidthPoints`。
  3. **有效区域内容高度估算**：
     - 读取 `<sheetFormatPr defaultRowHeight>`（缺失时默认 `15.0 pt`），遍历 `[Bounds.MinRow..Bounds.MaxRow]` 跳过隐藏行（`hidden="1"`），有显式 `<row ht="...">` 取 `ht` 否则取默认行高，累加得 `EstimatedContentHeightPoints`。
  4. **方向与缩放决策**：
     - `PortraitScaleRatio = PortraitUsableWidth / Math.Max(EstimatedContentWidthPoints, 1.0)`；
     - 若 `PortraitScaleRatio >= 0.70` → `PageOrientation.Portrait`，否则 `PageOrientation.Landscape`；
     - 计算选定方向下的实际宽度缩放比 `effectiveScale = Math.Min(1.0, usableWidth / Math.Max(EstimatedContentWidthPoints, 1.0))`；
     - 估算缩放后总高度 `scaledHeight = EstimatedContentHeightPoints * effectiveScale`；
     - 若 `scaledHeight <= usableHeight * 1.15` → `FitToHeight = 1`（短表单页防孤页），否则 `FitToHeight = 0`（多页自然分页）；
     - `FitToWidth = 1`。
  5. **打印区域与跨页重复表头公式生成**：
     - 若 `Bounds.IsEmpty`：`PrintAreaFormula = null`，`PrintTitlesFormula = null`，默认竖向、`FitToWidth = 1`、`FitToHeight = 0`。
     - 非空时：`PrintAreaFormula = $"{OpenXmlPackageHelper.FormatSheetPrefix(sheetName)}!${startCol}${Bounds.MinRow}:${endCol}${Bounds.MaxRow}"`；
     - 若 `columnAnalysis.HeaderEndRow > 0`：`PrintTitlesFormula = $"{OpenXmlPackageHelper.FormatSheetPrefix(sheetName)}!$1:${columnAnalysis.HeaderEndRow}"`；否则为 `null`。

**TDD 步骤**：
1. **Red**：编写 `A4PageLayoutAnalyzerTests.cs`，覆盖：
   - 窄表（4 列，估算宽约 300pt，缩放比 ≥ 0.70）→ 竖向；
   - 临界宽度测试（刚好 ≥ 70% 为竖向，略低于 70% 切横向）；
   - 宽表（15 列，估算宽约 1200pt，缩放比 < 0.70）→ 横向；
   - 短表（缩放后高 ≤ 115% 可用高）→ `FitToHeight = 1`；
   - 长表（100 行，缩放后高 > 115% 可用高）→ `FitToHeight = 0`；
   - 带空格与连字符的工作表名（如 `表2-1 投资汇总表`）生成合法的 `'表2-1 投资汇总表'!$A$1:$F$30` 与 `'表2-1 投资汇总表'!$1:$3`；
   - 空白表不生成 `PrintAreaFormula`。
2. **Green**：实现 `A4PageLayoutAnalyzer.cs`，运行 `dotnet test` 全绿。

---

### Task 5：Core 主题字体、素雅黑白样式与数字格式改写器

**目标文件**：
- 新建 `Excel数值格式批处理器.Core\OpenXml\ThemeFontRewriter.cs`
- 新建 `Excel数值格式批处理器.Core\OpenXml\StylesheetRewriter.cs`
- 新建 `Excel数值格式批处理器.Core\OpenXml\NumberFormatRewriter.cs`
- 新建 `Excel数值格式批处理器.Tests\ThemeAndStyleRewriterTests.cs`

**接口与核心规则（命名空间 `Excel数值格式批处理器.Core.OpenXml`）**：
1. `ThemeFontRewriter`：
   - `public bool Rewrite(ZipArchive archive, CancellationToken cancellationToken = default)`
   - 打开 `xl/theme/theme1.xml`（若不存在则安全跳过并返回 `false`）；
   - 对 `a:fontScheme/a:majorFont` 与 `a:fontScheme/a:minorFont`：
     - 设置 `<a:latin typeface="Times New Roman"/>`；
     - 设置 `<a:ea typeface="宋体"/>`；
     - 更新所有 `<a:font script="Hans">` 与 `<a:font script="Hant">` 的 `typeface="宋体"`（如不存在则补齐）。
2. `StylesheetRewriter`：
   - `public sealed record StylesheetRewriteStats(int FontsUpdated, int FillsCleared, int BordersUpdated, int SharedStringRunsUpdated)`
   - `public StylesheetRewriteStats RewriteGlobalStyle(XDocument stylesDoc, XDocument? sharedStringsDoc, BorderUniformMode borderMode, CancellationToken cancellationToken = default)`
   - 核心规则：
     - **全局字体**：遍历 `<fonts>/<font>`，使用 `InsertFontChildInOrder` 统一 `<name val="Times New Roman"/>`、统一 `<color rgb="FF000000"/>`（移除 `theme`/`indexed`/`tint`/`auto`），移除 `<scheme>` 避免主题覆盖，**保留原 `b`/`i`/`u`/`strike`/`sz`/`vertAlign`**；
     - **全局去底色（纯白底）**：确保 `<fills>` 索引 0 为 `<fill><patternFill patternType="none"/></fill>`、索引 1 为 `<fill><patternFill patternType="gray125"/></fill>`（OpenXML 规范强制），将 `<cellXfs>`（及 `<cellStyleXfs>`）中所有 `<xf>` 的 `fillId` 全部置为 `"0"`；
     - **全局已有边框统一纯黑细实线**：遍历 `<borders>/<border>`，对 `left`/`right`/`top`/`bottom`（及 `diagonal` 若已有 `style`）中已存在 `style` 且非 `none` 的边，统一设为 `style="thin"` 且 `<color rgb="FF000000"/>`；原本无边的方向保持不变；统计 `BordersUpdated`；
     - **条件格式 `<dxfs>` 素雅清理**：遍历 `<dxfs>/<dxf>`，移除其中的 `<fill>`，将 `<font>` 的颜色设为 `FF000000` 且字体名设为 `Times New Roman`，并将 `<border>` 已有边统一为 `thin` + `FF000000`；
     - **富文本共享字符串清理**：若 `sharedStringsDoc != null`，遍历 `<si>/<r>/<rPr>`，将 `<rFont val="Times New Roman"/>` 和 `<color rgb="FF000000"/>` 统一（保留加粗/斜体/字号/下划线）。
     - 同步刷新 `<fonts count>`、`<fills count>`、`<borders count>`。
3. `NumberFormatRewriter`：
   - `public int RewriteWorksheet(XDocument worksheetDoc, XDocument stylesDoc, ColumnAnalysisResult columnAnalysis, CancellationToken cancellationToken = default)`
   - 核心规则：
     - 在 `stylesDoc` 中确保自定义货币格式 `#,##0.00;-#,##0.00` 已注册（查找已有匹配 `formatCode`，否则分配新 `numFmtId >= 164` 并追加至 `<numFmts>`）；百分比使用内置 `numFmtId="10"`（`0.00%`）；
     - 维护样式克隆缓存 `Dictionary<(int BaseStyleIndex, int TargetNumFmtId, string HorizontalAlign), int>` 避免重复创建相同 `<xf>`；
     - 遍历工作表 `<sheetData>/<row>/<c>`：
       - 若所在列在 `columnAnalysis.ExcludedColumns` 中 → 跳过（保持原整数/文本格式，不改货币）；
       - 若单元格位于表头行（`row <= columnAnalysis.HeaderEndRow`）→ 跳过；
       - 判断单元格类型：跳过文本（`t="s"`/`t="str"`/`t="inlineStr"`）、布尔（`t="b"`）、错误（`t="e"`）、空值（无 `<v>` 且无 `<f>`）；
       - 若有公式且无有效数字缓存，仍检查其当前格式是否日期（非日期数值公式若原格式非日期且非文本结果，则按公式数值处理；但若 `t="str"`/`t="b"`/`t="e"` 已在上面跳过）；
       - 跳过日期格式（含内置日期 `numFmtId` 与自定义日期格式字符串）；
       - 若原格式是百分比（内置 `9`/`10` 或含 `%`）→ 克隆原 `<xf>`，设 `numFmtId="10"`、`applyNumberFormat="1"`、`<alignment horizontal="right" .../>`、`applyAlignment="1"`；
       - 否则 → 克隆原 `<xf>`，设 `numFmtId` 为无符号两位小数货币格式、`applyNumberFormat="1"`、`<alignment horizontal="right" .../>`、`applyAlignment="1"`；
       - 更新单元格 `s` 属性并累加格式化计数；
       - 同时若单元格内存在内联富文本 `<is>/<r>/<rPr>`，一并清理为 `Times New Roman` + `FF000000`；
     - 同步刷新 `<numFmts count>` 与 `<cellXfs count>`。

**TDD 步骤**：
1. **Red**：编写 `ThemeAndStyleRewriterTests.cs`，覆盖：
   - `ThemeFontRewriter` 将默认微软雅黑/Calibri 主题改为 `latin=Times New Roman`、`ea/Hans/Hant=宋体`；
   - `StylesheetRewriter` 清除深蓝表头底纹与斑马纹（所有 `xf` 的 `fillId=="0"` 且保留 `fills[0]=none, fills[1]=gray125`）、把红字/蓝字全部改 `FF000000`、把已有粗虚线彩色边框改 `thin`+`FF000000`、无边方向不新增边、清理 `dxfs` 彩色填充与红字、清理 `sharedStrings` 富文本红字；
   - `NumberFormatRewriter` 对金额列套 `#,##0.00;-#,##0.00` 右对齐、百分比套 `0.00%` 右对齐、保留原加粗/边框/换行（克隆去重验证 `<cellXfs>` 不重复膨胀）、跳过日期格式（含内置 `numFmtId=14`）、跳过 `ExcludedColumns`（序号/年度/天数）、跳过文本与错误值。
2. **Green**：实现三个改写器，运行 `dotnet test` 全绿。

---

### Task 6：Core 打印排版改写器、完整性门禁与总门面 `ExcelWorkbookFormatter`

**目标文件**：
- 新建 `Excel数值格式批处理器.Core\OpenXml\PrintLayoutRewriter.cs`
- 新建 `Excel数值格式批处理器.Core\OpenXml\WorkbookIntegrityValidator.cs`
- 新建 `Excel数值格式批处理器.Core\ExcelWorkbookFormatter.cs`
- 新建 `Excel数值格式批处理器.Tests\WorkbookFormattingIntegrationTests.cs`

**接口与核心规则**：
1. `PrintLayoutRewriter`（命名空间 `Excel数值格式批处理器.Core.OpenXml`）：
   - `public void RewriteWorksheet(XDocument worksheetDoc, A4PagePlan plan, CancellationToken cancellationToken = default)`
     - `sheetPr/pageSetUpPr`：`fitToPage="1"`；
     - `sheetViews/sheetView`：`showZeros="0"`、`view="pageBreakPreview"`（保留 `tabSelected` 与 `<pane>`/`<selection>`）；
     - `printOptions`：`horizontalCentered="1"`、`gridLines="0"`；
     - `pageMargins`：`left="0.5906"`、`right="0.5906"`、`top="0.7874"`、`bottom="1.1811"`、`header="0.3150"`、`footer="0.3150"`；
     - `pageSetup`：`paperSize="9"`、`orientation="portrait"|"landscape"`、`fitToWidth="1"`、`fitToHeight="0"|"1"`，移除 `scale`；
     - `headerFooter`：若已有非空 `<oddFooter>` 则原样保留；否则写入默认页脚 `&C&"Times New Roman,常规"&9第 &P 页，共 &N 页`；
     - 删除 `<colBreaks>` 节点；
     - 所有新增节点全部通过 `OpenXmlPackageHelper.InsertWorksheetElementInOrder` 按标准顺序插入。
   - `public void EnsureDefinedNames(XDocument workbookDoc, int localSheetIndex, A4PagePlan plan)`
     - 在 `xl/workbook.xml` 的 `<definedNames>`（通过 `InsertWorkbookElementInOrder` 确保位于 `<sheets>` 后、`<calcPr>` 前）中：
       - 若该 `localSheetIndex` 尚无 `name="_xlnm.Print_Area"` 且 `plan.PrintAreaFormula != null`，新增之；
       - 若该 `localSheetIndex` 尚无 `name="_xlnm.Print_Titles"` 且 `plan.PrintTitlesFormula != null`，新增之；
       - 已有用户自定义打印区域或打印标题时尊重保留，不强行覆盖。
2. `WorkbookIntegrityValidator`（命名空间 `Excel数值格式批处理器.Core.OpenXml`）：
   - `public void Validate(string sourcePath, string outputPath, CancellationToken cancellationToken = default)`
   - 校验项（任一不通过即抛出 `InvalidOperationException` 并附中文明细）：
     1. 关键 XML 部件均可正常解析；
     2. 工作表数量、名称、顺序、`sheetId` 与源工作簿 100% 一致；
     3. 每张工作表全部公式单元格（公式文本及 `t`/`si`/`ref` 属性）与源工作簿 100% 一致；
     4. 每张工作表全部非空单元格的值签名（坐标、类型、数值/解析后的文本内容）与源工作簿 100% 一致；
     5. `styles.xml` 中 `fills.Count >= 2`，所有单元格的 `s` 索引未越界，所有 `<xf>` 的 `fontId`/`fillId`/`borderId` 均未越界。
3. `ExcelWorkbookFormatter`（命名空间 `Excel数值格式批处理器.Core`）：
   - `public SingleFileFormatResult FormatFile(string sourcePath, string outputPath, ProcessingMode processingModes, BorderUniformMode borderMode, CancellationToken cancellationToken = default)`
   - `public BatchRunSummary RunBatch(IReadOnlyList<PlannedFileOperation> plan, ProcessingMode processingModes, BorderUniformMode borderMode, IProgress<BatchRunProgress>? progress = null, CancellationToken cancellationToken = default)`
   - 事务性安全流水线：
     - 预检源文件（含加密/损坏友好中文报错）；
     - 校验 `sourcePath != outputPath`；
     - 复制源文件到目标目录同级隐藏临时文件 `.<文件名>.<guid>.tmp.xlsx`；
     - 单次打开 `ZipArchive`（Update 模式）按顺序执行：`ThemeFontRewriter` → `StylesheetRewriter`（含 `sharedStrings.xml`）→ 逐工作表 `HeaderAndColumnAnalyzer` + `NumberFormatRewriter` + `A4PageLayoutAnalyzer` + `PrintLayoutRewriter` → 回写 `styles.xml`、`workbook.xml`、`sharedStrings.xml`（在深层循环持续调用 `cancellationToken.ThrowIfCancellationRequested()`）；
     - 释放归档后执行 `WorkbookIntegrityValidator.Validate(sourcePath, tempOutputPath, cancellationToken)`；
     - 门禁通过后 `File.Move(tempOutputPath, outputPath, overwrite: true)` 原子落盘；
     - 任何异常或取消在 `catch`/`finally` 自动清理临时文件，单文件失败记录到 `FailedMessages` 不中断整批其他文件。

**TDD 步骤**：
1. **Red**：编写 `WorkbookFormattingIntegrationTests.cs`，在内存中构造一个逼真的多表 `.xlsx` 测试工作簿（工作表 1：窄表含深蓝底纹、红字、斑马纹、微软雅黑、大标题+二级表头、序号列、年度列、日期列、百分比列、金额列、0 值、公式 `SUM`、无页脚；工作表 2：宽表 14 列含已有自定义页脚、竖向手动分页符 `<colBreaks>`、已有彩色粗边框），运行 `ExcelWorkbookFormatter.FormatFile`，逐项断言：
   - 源工作簿字节哈希完全未变；
   - 成品通过 `WorkbookIntegrityValidator`；
   - `theme1.xml` 为 `Times New Roman` + `宋体`；
   - `styles.xml` 无彩色填充（所有 `xf` 的 `fillId==0`）、纯黑字体、`Times New Roman`、已有边框统一 `thin`+`FF000000`；
   - 工作表 1：序号/年度/日期列保留原格式未变两位小数，金额列为 `#,##0.00;-#,##0.00` 右对齐，百分比为 `0.00%` 右对齐，竖向 A4，`fitToWidth=1`，`showZeros=0`，`view=pageBreakPreview`，`horizontalCentered=1`，`gridLines=0`，自动补充页脚页码，自动写入 `Print_Area` 与 `Print_Titles`；
   - 工作表 2：自动切换为横向 A4，移除 `<colBreaks>`，保留原自定义页脚不被覆盖；
   - 异常用例：传入加密 OLE2 伪文件与损坏 ZIP 文件时，返回友好中文失败信息且不留下 `.tmp.xlsx` 残留；
   - 取消用例：取消令牌触发时立即中止并清理临时文件。
2. **Green**：实现 `PrintLayoutRewriter.cs`、`WorkbookIntegrityValidator.cs`、`ExcelWorkbookFormatter.cs`，运行 `dotnet test` 全绿。

---

### Task 7：App 层薄 UI 壳升级与全项目源码防退化测试

**目标文件**：
- 修改 `Excel数值格式批处理器.App\MainWindow.xaml`
- 修改 `Excel数值格式批处理器.App\MainWindow.xaml.cs`
- 退役 `Excel数值格式批处理器.App\ExcelBatchFormatter.cs`（先备份，再按用户批准移入回收站）
- 更新 `Excel数值格式批处理器.Tests\ExcelBatchFormatterSourceTests.cs`
- 更新 `Excel数值格式批处理器.Tests\InteropDependencyTests.cs`
- 更新 `Excel数值格式批处理器.Tests\MainWindowSourceTests.cs`

**改动要点**：
1. `MainWindow.xaml`：
   - 窗口 `Title` 与顶部标题栏文案升级为 **`Excel出报告排版器`**；
   - 说明文案更新为准确描述新版全自动排版内容：
     “纯白底纯黑字、新罗马与宋体统一、金额两位小数右对齐（自动避开序号/年份/日期等非金额列）、全表隐藏零值、自动匹配 A4 横竖向与标准页边距、一页宽与重复表头、零依赖直改不伤原表”。
   - 保持现有简洁的 Fluent 卡片布局（不引入多余复选框或复杂配置）。
2. `MainWindow.xaml.cs`：
   - 改由调用 `Core` 层的 `ExcelWorkbookFormatter` 执行批处理；
   - 汇总提示与完成弹窗清晰反馈成功数、失败数、格式化单元格数、统一边框数与自动排版项摘要；
   - 保留窗口关闭安全取消与日志滚动展示。
3. 架构约束测试升级：
   - `ExcelBatchFormatterSourceTests.cs`：改为扫描 `Excel数值格式批处理器.Core` 与 `Excel数值格式批处理器.App` 目录下**全部 `.cs` 源码**，强制断言：
     - 禁止出现 `Excel.Application`、`Workbooks.Open`、`SpecialCells(`、`FinalReleaseComObject`、`Marshal.`、`System.Runtime.InteropServices`；
     - `Core` 引擎包含 `ZipArchive` / `ZipFile.Open`、深层取消检查 `ThrowIfCancellationRequested()`（不少于 6 处）、字体/主题/打印/完整性门禁完整模块。
   - `InteropDependencyTests.cs`：同时检查 `App.csproj` 与 `Core.csproj` 均零 COM / Interop 依赖（且 `Core.csproj` 零外部 NuGet 依赖）。
   - `MainWindowSourceTests.cs`：验证无多余手动开关控件、窗口标题为 `Excel出报告排版器`、直接调用 `ExcelWorkbookFormatter`。

**TDD 步骤**：
1. **Red**：先更新三个约束测试，运行验证失败（旧代码仍含旧标题或旧引用）。
2. **Green**：升级 `MainWindow.xaml` 与 `MainWindow.xaml.cs`，移入回收站退役旧单体 `App\ExcelBatchFormatter.cs`（完成备份后），运行 `dotnet test` 与 `dotnet build` 全绿通过。

---

## 四、风险识别与兜底措施

| 风险点 | 触发场景 | 应对与验证手段 |
|---|---|---|
| OpenXML 子节点顺序错乱导致 Excel 弹窗修复 | 插入 `printOptions`/`pageMargins`/`pageSetup`/`headerFooter`/`definedNames` 时顺序不合规 | Task 2 统一封装顺序插入器并写单测；阶段 5 用 `officecli validate` 与本机真实 Excel 实测零修复弹窗 |
| 富文本单元格残留红字或雅黑字体 | 源表在 `sharedStrings.xml` 的 `<r><rPr>` 中单独设置了文字颜色/字体 | Task 5 同步清理 `sharedStrings.xml` 与内联 `<is><r><rPr>` |
| 非金额列被误改两位小数或金额列被误跳过 | 列标题含“2024年金额”“数量合计”或首列是纯序号 `1,2,3` | Task 1/3 通过关键词 + 金额后缀优先规则 + 纯序号特征双重测试覆盖 |
| 已有 `Print_Area` / `Print_Titles` / 页脚被误覆盖 | 审计师已手工调过部分表页脚或打印区域 | Task 6 严格遵循“已有非空则保留，空白才补齐”策略 |
| 删除旧路径源码导致意外丢失 | 模块迁入 `Core` 后清理旧文件 | 严格在阶段 4 动手前完成全量备份至 `%USERPROFILE%\BackUp\` 并校验，经用户确认后仅通过 Windows 回收站移入 |

---

## 五、阶段 5 验收标准预告

完成 Task 1–7 后，阶段 5 将执行：
1. 全部单元测试与集成测试 `dotnet test` 100% 通过，`dotnet build -c Release` 零错误零警告；
2. 对真实的 24 张表复杂彩色决算附表副本执行实机排版；真实工程样本仅在本地私有环境复核，公开仓库仅提供不含涉密信息的合成公开样本供任何人复现，真实样本及其路径不进入公开仓库与测试；
3. 使用 `officecli validate` 验证成品 `.xlsx` 零 OpenXML 结构错误；
4. 使用本机 Excel 只读打开成品并导出 A4 PDF 抽检，核验零修复提示、100% A4 纸张、零值全空、纯白纯黑、数字新罗马、中文宋体、序号/日期/年份未误改、金额两位小数右对齐；
5. 逐项复测第五轮独立审查反例：显示精度保护、千元单位缩放、兼容分支单元格样式、兼容分支打印定义名、窄列防井号、条件格式百分比、含逗号表名、文件夹重跑、非标准主部件与长文件名、已有彩色页眉页脚。
