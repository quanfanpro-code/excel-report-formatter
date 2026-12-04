# Excel出报告排版器 — 方案设计说明书

- **对应需求**：`docs/requirements/2026-12-04-excel-report-formatter-requirement.md`
- **领域词汇表**：`CONTEXT.md`
- **架构决策记录**：`docs/adr/0001-direct-openxml-zip-editing-without-com.md`、`docs/adr/0002-move-modular-xml-engine-to-core.md`
- **日期**：2026-12-04
- **流程阶段**：需求优先工作流 · 阶段 2（方案设计）

---

## 一、关于 `minimax-xlsx` 技能思路的吸收与取舍

结合您提出的参考 `minimax-xlsx` 技能指导的建议，我们在设计中明确区分**吸收项**与**排除项**：

1. **吸收的核心设计原则**
   - **压缩包直改、绝不新建工作簿重建**：始终复制源工作簿后在原 ZIP 包内精准改写目标 XML 部件，天然保护公式、合并单元格、图表、批注等非目标元素。
   - **样式克隆（Style Cloning）而非暴力覆盖**：调整数字格式、去底色、改纯黑字、统一样式边框时，基于单元格原 `<xf>` 克隆新样式索引并去重复用，绝不误伤原有的对齐方式、自动换行、缩进、字号与加粗层级。
   - **双层门禁先验后放行**：处理后强制回读校验工作簿结构、工作表顺序、公式表达式及单元格值签名，发现异常立刻清理临时输出文件并明确报错。
2. **明确不采纳的冲突项**
   - 不采纳 `minimax-xlsx` 中的投行彩色字体规范（输入蓝字 `#0000FF`、跨表绿字 `#00B050`），严格执行您已拍板的**彻底纯白底、纯黑字素雅风格**。
   - 不依赖 Python 或 LibreOffice 运行时，全部规则以零外部依赖的 C#（.NET 9）模块落地。

---

## 二、备选技术方案对比

| 维度 | 方案一：Core 层模块化纯 OpenXML 引擎 + 薄 WPF 界面壳（推荐） | 方案二：原地修补 App 层单体 `ExcelBatchFormatter.cs` | 方案三：引入 OpenXML SDK / ClosedXML 重写引擎 |
|---|---|---|---|
| **实现成本** | 中（约 6–8 个清晰模块，复用现有 XML/ZIP 基础与 WPF 界面） | 低（直接在 1,628 行文件继续堆代码至 2,500+ 行） | 中高（需引入新 NuGet 包并重写全部样式与边框逻辑） |
| **维护成本** | 低（每个模块 100–250 行、单一职责、可直接单元测试） | 高（样式、数字、打印、校验全部缠在一起，改一处容易坏另一处） | 中（需跟随第三方库版本并处理库对非目标节点的隐式改动） |
| **无损安全风险** | 极低（延续零 COM + 精准 XML 改写 + 完整性门禁） | 中（大文件修改易引入节点顺序或样式索引冲突） | 中（ClosedXML 等高层库保存时会重序列化整个工作簿，违背 `minimax-xlsx` 直改铁律） |
| **可测试性** | 极高（`Core` 为纯 `net9.0`，xUnit 直接跑全部单元与真实 `.xlsx` 回归测试） | 差（引擎在 WPF 层，`Tests` 无法直接调用测试） | 高 |
| **可逆性** | 高（旧项目完整备份至 `%USERPROFILE%\BackUp\`，且按模块逐步替换） | 高 | 中（引入新依赖后回退成本高） |

**推荐结论**：采用 **方案一（Core 层模块化纯 OpenXML 引擎 + 薄 WPF 界面壳）**。既彻底解决原 1,628 行单体文件不可测试、难扩展的根因，又保持零新增外部 NuGet 依赖和最高级别的文件安全护栏。

---

## 三、模块化架构设计

保持三工程解决方案结构（`Excel数值格式批处理器.Core`、`Excel数值格式批处理器.App`、`Excel数值格式批处理器.Tests`），将业务引擎全部收归 `Core` 层，内部按单一职责拆分为 8 个聚焦模块：

```
Excel数值格式批处理器.Core/
├── Contracts/
│   └── FormatterContracts.cs          # 请求、进度、单文件结果、批处理汇总、页面方案、单元格分类等不可变记录类型
├── Rules/
│   └── ExcelFormattingRules.cs        # 集中管理全部常量与纯判定规则（货币格式、非金额列关键词、边距、70%阈值、素雅黑白参数）
├── Analysis/
│   ├── HeaderAndColumnAnalyzer.cs     # 识别有效数据边界、跳过顶部大标题定位表头行、判定非金额业务列与纯序号首列
│   └── A4PageLayoutAnalyzer.cs        # 基于有效区域列宽与行高估算内容宽高，按70%阈值计算A4方向、单页防孤页与重复表头范围
├── OpenXml/
│   ├── OpenXmlPackageHelper.cs        # ZIP 读写、UTF-8 XML 载入/回写、OpenXML 严格元素顺序插入、列字母/索引换算
│   ├── StylesheetRewriter.cs          # 素雅黑白清理（去全部底色填充、纯黑字体、dxf清理）、西文Times New Roman、已有边框纯黑细实线、样式克隆去重
│   ├── ThemeFontRewriter.cs           # 改写 xl/theme/theme1.xml（majorFont/minorFont：latin=Times New Roman, ea/Hans/Hant=宋体）
│   ├── NumberFormatRewriter.cs        # 按列分类结果对金额列套无符号货币两位小数(#,##0.00;-#,##0.00)右对齐，百分比套0.00%右对齐，保护日期/序号/非金额列
│   ├── PrintLayoutRewriter.cs         # 写 sheetViews(showZeros=0, view=pageBreakPreview)、printOptions、pageMargins(上2/下3/左右1.5cm)、pageSetup(A4/方向/一页宽/单页防孤页)、清竖向分页符、补齐页脚页码、写 workbook definedNames(Print_Area / Print_Titles)
│   └── WorkbookIntegrityValidator.cs  # 完整性门禁：比对源/成品工作表名、顺序、公式文本、非空值签名，并校验关键 XML 结构合法性
├── Planning/
│   └── FileBatchPlanner.cs            # 沿用并完善文件/文件夹扫描、跳过 ~$ 临时文件与输出路径规划
└── ExcelWorkbookFormatter.cs          # 门面协调器：先复制到临时输出→顺序执行分析与改写→完整性门禁→原子落盘→清理残留

Excel数值格式批处理器.App/
├── MainWindow.xaml                    # 窗口标题升级为“Excel出报告排版器”，更新自动排版说明文案
├── MainWindow.xaml.cs                 # 薄 UI 壳：文件/目录选择、调用 Core 门面、异步进度与日志展示
└── App.xaml / App.xaml.cs
```

---

## 四、核心数据流与关键算法设计

### 1. 单文件安全处理流水线（事务性防损坏）
1. **输入预检**：校验文件存在、扩展名为 `.xlsx`、非 `~$` 临时文件、非加密 OLE2 包（若是加密包或非法 ZIP，明确提示“文件已加密或不是有效的 .xlsx 文件”并跳过）；规划阶段同时把成品名统一为“原主名_已排版”（无论是否指定输出目录），重名顺延 `_已排版_2` 等序号，清空输出目录后递归扫描可凭该标记识别并跳过旧成品。
2. **临时隔离复制**：在目标输出目录创建临时文件（如 `.<原名>.tmp.<guid>`），绝不直接改写源工作簿，也不把半成品直接暴露给用户。
3. **单次归档协同改写**（单次打开 `ZipArchive` 完成所有部件读写，避免反复解压缩开销）：
   - **步骤 A（共享字符串与工作簿元数据读取）**：读取 `xl/workbook.xml`、`xl/_rels/workbook.xml.rels` 与 `xl/sharedStrings.xml`，映射每张可见工作表的名称、sheetId、localSheetId（0-based 索引，供 `Print_Area`/`Print_Titles` 使用）与对应 XML 路径。
   - **步骤 B（主题与全局素雅样式改写）**：
     - `ThemeFontRewriter` 将 `xl/theme/theme1.xml` 的 `majorFont` 与 `minorFont` 设为 `latin="Times New Roman"`、`ea="宋体"`、`Hans="宋体"`、`Hant="宋体"`；
     - `StylesheetRewriter` 在 `xl/styles.xml` 中：
       1. 所有 `<font>`：统一 `<name val="Times New Roman"/>`、统一 `<color rgb="FF000000"/>`（清除 theme/indexed/tint 彩色字体），保留原 `sz`、`b`、`i`、`u`；
       2. 所有 `<fill>`：保留索引 0（`none`）和索引 1（`gray125`，OpenXML 规范要求前两项保留），将全部 `<xf>` 的 `fillId` 指向 `0`（彻底纯白无底纹），同步清理 `<dxfs>` 中条件格式的彩色填充与彩色文字；
       3. 所有已有 `<border>`：将已存在方向（left/right/top/bottom 非空边）统一为 `style="thin"`、`<color rgb="FF000000"/>`，保持无边方向继续为空；同步更新 `<dxfs>` 中已有边框。
   - **步骤 C（逐工作表分析与改写）**：对每张工作表：
     1. 跳过完全空白的工作表（无非空单元格，仍设 `showZeros="0"` 与 A4 基础设置，不盲目写无效 `Print_Area`）；
     2. `HeaderAndColumnAnalyzer` 识别有效数据矩形 `[minRow..maxRow, minCol..maxCol]`、定位表头行区间 `[headerStartRow..headerEndRow]`、识别非金额业务列集合（`ExcludedColumns`）；
     3. `NumberFormatRewriter` 遍历工作表全部数值与公式单元格，跳过日期、文本、空白、错误值及 `ExcludedColumns`，将百分比统一为 `0.00%` 右对齐，其余金额/普通数值统一为无符号货币两位小数 `#,##0.00;-#,##0.00` 右对齐（基于原 `xf` 克隆，保留原有边框、加粗、字号与自动换行）；
     4. `A4PageLayoutAnalyzer` 估算有效区域列宽总和（优先读取 `<cols>` 显式列宽，缺失列按单元格内容显示宽度估算并下限保底 `9.0` 字符，按 1 字符 ≈ `5.6 pt` 折算）与总行高，按 **70% 竖向 A4 缩放阈值**（`A4 竖向可用宽 = 595.28 - 2 × (1.5/2.54 × 72) = 510.24 pt`）决定竖向或横向；若缩放后总高度 ≤ 对应方向 A4 可用高度的 `115%`，则 `fitToHeight = 1`，否则 `fitToHeight = 0`；
     5. `PrintLayoutRewriter` 按严格 OpenXML 子节点顺序写入：
        - `sheetPr/pageSetUpPr`：`fitToPage="1"`；
        - `sheetViews/sheetView`：`showZeros="0"`、`view="pageBreakPreview"`（保留原 `tabSelected` 等属性）；
        - `printOptions`：`horizontalCentered="1"`、`gridLines="0"`；
        - `pageMargins`：`top="0.7874"`（2.0cm）、`bottom="1.1811"`（3.0cm）、`left="0.5906"`（1.5cm）、`right="0.5906"`（1.5cm）、`header="0.3150"`（0.8cm）、`footer="0.3150"`（0.8cm）；
        - `pageSetup`：`paperSize="9"`（A4）、`orientation="portrait"|"landscape"`、`fitToWidth="1"`、`fitToHeight="0"|"1"`，移除冲突的 `scale` 属性；
        - `headerFooter`：若已有 `<oddFooter>` 且非空则保留；为空则写入 `<oddFooter>&amp;C&amp;"Times New Roman,常规"&amp;9第 &amp;P 页，共 &amp;N 页</oddFooter>`；
        - 移除与一页宽冲突的 `<colBreaks>`（手动竖向分页符）；
        - 在 `xl/workbook.xml` 的 `<definedNames>` 中，若该工作表尚未定义 `_xlnm.Print_Area` 则写入有效打印区域；若该表原本没有打印区域但带有图表，则保留 Excel 默认打印范围，不强行新建只覆盖数据格的打印区域；若尚未定义 `_xlnm.Print_Titles` 且识别出表头行，则写入重复标题：无已有打印区时从第 1 行写到表头末行；已有打印区时只从打印区首行起识别并写入区内表头行，无法安全判定时保留原设置；已有重复列时补入重复行；没有需要写入的定义名时不创建空容器。
   - **步骤 D（回写 `styles.xml` 与 `workbook.xml`）**：更新 `<fonts count>`、`<fills count>`、`<borders count>`、`<numFmts count>`、`<cellXfs count>`。
4. **完整性门禁校验**：调用 `WorkbookIntegrityValidator` 对比源工作簿与临时成品，确认工作表清单、顺序、全部公式文本、非空单元格值签名完全一致，且 `styles.xml`/`workbook.xml`/各工作表 XML 均可正常解析、样式索引全部未越界。
5. **原子替换落盘**：校验通过后将临时文件落盘；不覆盖已有成品，遇到同名文件自动追加序号避让；任意步骤异常或取消时自动删除临时文件，绝不留下残缺文件。

### 2. 表头行与非金额业务列识别规则（细化至无歧义）
- **表头行定位**：
  - 从有效区域首行向下扫描前 10 行：
    - 若某行被横跨多列的单一合并单元格覆盖（如大标题行、副标题/口径说明行），视为“表前标题区”，继续向下找；
    - 首个包含 ≥ 2 个文本单元格且非纯数字的数据上方行，判定为表头起始行；若该行属于编制单位、日期、币种、单位等表前信息行，且其下方存在含科目编码、科目名称、期初余额、凭证字号等标准业务列名的表头行，则跳过说明行优先选择下方业务表头；若其紧邻下一行存在跨行合并或全部为文本且无金额数值，则一并纳入多级表头结束行 `headerEndRow`（上限不超过第 6 行）。
- **非金额业务列判定（满足任一即排除，不改两位小数货币）**：
  1. **列标题关键词命中**：该列在表头行拼接后的标题文本包含任一非金额特征词（`序号`、`编号`、`代码`、`编码`、`行次`、`行数`、`栏次`、`年度`、`年份`、`月份`、`期间`、`期数`、`会计年月`、`会计期间`、`凭证号`、`凭证字号`、`字号`、`发票号`、`账号`、`税号`、`证件号`、`身份证号`、`手机`、`电话`、`邮编`、`分摊系数`、`系数`、`权重`、`比例系数`、`折旧年限`、`使用年限`、`摊销年限`、`年限`、`天数`、`月数`、`笔数`、`张数`、`人数`、`户数`、`套数`、`件数`、`份数`、`数量`），但若同时明确含金额后缀（如`金额`、`单价`、`原值`、`净值`、`余额`、`费用`、`成本`、`税额`、`合计`、`（元）`、`（万元）`）则按金额列处理（例如“2024年金额”归金额列，“分摊金额”归金额列，“年度”归非金额列）；列名含具体四位年份（如`2025年度`、`2024年1-12月`）且不含编号代码等排除词时，不命中年度排除规则，按金额列处理；
  2. **纯序号首列特征**：位于数据区最左侧第一列，数据行非空值 ≥ 3 个且全部为无小数正整数，呈现从 1 开始的严格递增序列（如 `1, 2, 3, ...`）。
  3. **单格特征排除**：该单元格本身为日期值、带日期格式代码、文本类型、布尔值或错误值。

---

## 五、错误处理与安全边界

- **无效或加密文件**：捕获 `InvalidDataException` 或 OLE2 文件头（`D0 CF 11 E0`），日志明确记录中文原因并计入失败列表，不中断批次中其他文件的处理。
- **输出目录防覆盖源目录**：在规划阶段校验输出路径不等于源文件路径，禁止覆盖源工作簿。
- **用户中途取消**：每个工作簿、每个工作表及每次大循环均检查 `CancellationToken`，取消后立即清理未完成的临时文件并汇报已完成数量。
- **零外部进程残留**：不启动任何 Excel 或子进程，彻底杜绝僵尸进程风险。

---

## 六、三层测试与验证策略

1. **Core 层单元测试（xUnit）**：
   - `ExcelFormattingRulesTests`：验证非金额关键词边界（含“年度”排除 vs “2024年金额”保留）、日期格式识别、货币格式与边距常量；
   - `HeaderAndColumnAnalyzerTests`：覆盖单行表头、合并大标题+副标题+多级表头、纯序号首列、空表；
   - `A4PageLayoutAnalyzerTests`：覆盖窄表竖向（≥70%）、宽表横向（<70%）、短表单页防孤页（`fitToHeight=1`）、长表多页自然分页（`fitToHeight=0`）；
   - `WorkbookFormattingIntegrationTests`：内存构造真实 `.xlsx` 样本（含深蓝底、斑马纹、红字、杂乱字体、序号列、日期列、百分比、金额、0值、公式、宽窄双表、已有页脚 vs 无页脚），跑完整门面流程并逐项断言 XML 输出结果与完整性校验。
2. **源码级防退化约束测试**：
   - 扫描 `Core` 与 `App` 全部 `.cs` 源码，禁止出现 `Excel.Application`、`Workbooks.Open`、`Marshal`、`System.Runtime.InteropServices`。
3. **真实复杂样本端到端验收（阶段 5 执行）**：
   - 使用包含花哨底纹与 24 张表的真实大型工程决算附表样本运行成品程序；
   - 使用 `officecli validate` 验证成品 `.xlsx` 零 OpenXML 错误；
   - 使用本机真实 Excel 只读打开并导出 A4 PDF 抽检，确认零修复弹窗、全部页面标准 A4、零值全空白、所有数字新罗马、中文宋体、彻底纯白纯黑素雅效果。

---

## 七、迁移、备份与回滚方案

- **修改前备份**：阶段 4 动手修改 `<项目根目录>` 中任何已有源码前，先完整备份整个目录至 `%USERPROFILE%\BackUp\Excel数值格式批处理器_年月日_时分秒\` 并核对备份完整。
- **平滑过渡**：保留原项目目录与 `.sln` 命名兼容，使原有启动方式（`run.py` 与直接编译 `.exe`）开箱即用；项目对外展示名称、窗口标题、Git 仓库与 `README.md` 统一使用 **Excel出报告排版器**（`excel-report-formatter`）。
- **回滚方式**：如验收发现重大偏差，可直接通过 Git 回滚提交或从 `%USERPROFILE%\BackUp\` 恢复原版本。
