# Excel出报告排版器 — 代码复核与实机验收报告

- **复核日期**：2026-12-04
- **流程阶段**：需求优先工作流 · 阶段 5（验收审查）
- **复核对象**：`<项目根目录>`（Core 全部 10 个模块、App 界面壳与 Tests 全部 10 个测试套件）
- **编码执行方**：本机 Codex CLI（`gpt-6.2-sol`，推理强度 `xhigh`）
- **复核与实机验收方**：Antigravity
- **审查结论**：**通过（Approve）**，未发现阻塞项（0 个 🔴 阻塞项、0 个 🟡 重要项；复核过程中发现的 3 处现实表格边界已全部以 TDD 方式加固并通过回归测试）。

---

## 一、需求与设计对照核查

| 核查项 | 需求/设计要求 | 实际落点与结果 | 状态 |
|---|---|---|---|
| 架构解耦与零依赖 | 引擎全部迁入 `Core`（`net9.0` 零外部 NuGet、零 COM）；`App` 仅保留薄 UI 壳 | 10 个聚焦模块均位于 `Core`，`App` 旧单体文件已备份并移入回收站，`InteropDependencyTests` 与 `ExcelBatchFormatterSourceTests` 全项目源码扫描通过 | 通过 |
| 彻底素雅黑白风格 | 全部去底纹（纯白底 `fillId=0`）、全纯黑字（`#000000`）、清理 `dxfs` 与富文本残余色、已有边框统一纯黑细实线 | 28 表实机测试：`fills=2`（仅保留规范要求的 `none` 与 `gray125`）、`non_zero_fill=0`、`non_black=0` | 通过 |
| 中西文字体分离统一 | 全表西文与数字统一 `Times New Roman`，中文统一 `宋体`（含 `theme1.xml` 与富文本） | 28 表实机测试：`non_tnr=0`，`theme1.xml` `majorFont`/`minorFont` 均为 `latin=Times New Roman`、`ea=宋体`、`Hans=宋体` | 通过 |
| 数字格式与智能排除 | 金额统一 `#,##0.00;-#,##0.00` 右对齐，百分比 `0.00%` 右对齐；自动排除日期、文本、序号首列与非金额关键词列，保护含金额后缀的列；全表隐藏零值 | 28 表实机抽检：金额列与公式列均套 `#,##0.00;-#,##0.00` 右对齐，百分比列均套 `0.00%` 右对齐，序号列保持整数 `0` 未误改，全 28 张可见表 `DisplayZeros=False` | 通过 |
| 完整 A4 打印方案 | A4 纸张、70% 竖向缩放阈值自动横竖向、上 2 / 下 3 / 左右 1.5 / 页眉页脚 0.8 厘米边距、一页宽、115% 单页防孤页、清竖向分页符、水平居中、隐藏网格线、分页预览、自动 `Print_Area`/`Print_Titles`、保留已有页脚并补齐空页脚 | 28 表实机导出 56 页 PDF：100% 标准 A4（竖向 4 页、横向 52 页、非 A4 页面 0 页），全部页边距精确匹配，全部 `FitToPagesWide=1` | 通过 |
| 防损坏安全护栏 | 源工作簿只读不改、跳过 `~$` 临时文件、防输出覆盖源路径、加密/损坏友好提示、临时文件改写 + 完整性门禁 + 原子替换 + 关闭窗口安全取消 | 单元测试与集成测试全面覆盖，实机 28 表耗时 **168 ms** 通过完整性门禁 | 通过 |

---

## 二、复核中发现并已闭环修复的 3 处边界问题

1. **纯序号首列底部含合计行边界**（批次 A 复核发现 → 批次 B TDD 修复）
   - 原实现遇到首列为 `1, 2, 3, ...` 但末行写着“合计/小计/总计”文字时，会中止序号列识别。已补充 5 项边界测试并修复。
2. **不规范工作簿中重复 `numFmtId` 容错**（批次 B 复核发现 → 批次 C TDD 修复）
   - 原 `NumberFormatRewriter` 使用 `Dictionary.Add` 读取 `<numFmts>`，遇到非规范表格存在重复编号时会抛异常。已改为覆盖赋值并补充回归测试。
3. **富文本 `<rPr>` 未知扩展节点排序保护**（批次 B 复核发现 → 批次 C TDD 修复）
   - 原 `StylesheetRewriter.RewriteRichText` 按 `Array.IndexOf` 排序，未知节点返回 `-1` 会排到 `rFont` 之前。已改为将 `-1` 映射至末尾并补充回归测试。

---

## 三、过度设计审查（Ponytail Review）

- 全部核心模块按单一职责拆分，无多余单实现接口、无工厂样板、无冗余第三方库；
- `Core` 合计约 1,300 行清晰直白代码，无死代码或无用开关；
- 审查结论：**`Lean already. Ship.`**

---

## 四、实际验证证据（全部实时执行）

1. **自动化单元测试与集成测试**：
   - 命令：`dotnet test "<项目根目录>\Excel数值格式批处理器.Tests\Excel数值格式批处理器.Tests.csproj" --nologo`
   - 结果：**通过 175 项，失败 0 项，跳过 0 项**（耗时 327 ms）。
2. **Release 全解决方案编译**：
   - 命令：`dotnet build "<项目根目录>\Excel数值格式批处理器.sln" -c Release --nologo`
   - 结果：**0 个警告，0 个错误**（耗时 1.37 s）。
3. **28 张表复杂彩色决算附表实机排版**：
   - 耗时：**168 ms**，处理 28 张工作表，格式化 1,608 个单元格，通过内置 `WorkbookIntegrityValidator` 完整性门禁。
4. **OpenXML 结构校验**：
   - 命令：`officecli validate acceptance_formatted.xlsx`
   - 结果：**`Validation passed: no errors found.`（退出码 0）**。
5. **本机 Microsoft Excel 只读打开与 A4 PDF 实机导出**：
   - 本机 Excel 无任何修复弹窗正常打开；
   - 28 张可见工作表：`bad_a4=[]`、`bad_zeros=[]`、`bad_fit=[]`（竖向 3 张、横向 25 张）；
   - 导出 56 页 PDF：`portrait_pages=4`、`landscape_pages=52`、`non_a4_pages=[]`（100% 标准 A4）。

---

## 五、二轮独立复核缺陷闭环与双样本实机验收（v2.0.1，2026-12-04）

针对独立复核提出的全部问题，逐条核查源码并以本机真实 Excel 实证后，完成以下闭环修复与验证：

### 1. 已全部闭环修复的 6 组属实问题（由 Codex 按 TDD 落地并经逐行复核）
1. **表头含数字格（如 `2024`、`2025`）与多级合并表头时间子列**（`HeaderAndColumnAnalyzer.cs`）：
   - 支持表头行包含无公式的 4 位年份（`1900..2100`）与小列号整数，同时严格拒绝小数、大额整数和公式行，避免数据行误判；
   - 按每列跨列合并关系与叶级子表头通用规则判定，精准区分“各年度支出 → 2023/2024/2025”（金额列）与“分年度统计 → 笔数”（非金额列），零硬编码。
2. **上级样式 `cellStyleXfs` 对齐属性继承**（`NumberFormatRewriter.cs`）：
   - 单元格自身未定义 `<alignment>` 或 `applyAlignment="0"` 时，先克隆父样式 `<alignment>`（保留 `wrapText`、`indent`、`vertical` 等属性），再覆盖 `horizontal="right"`。
3. **列名关键词三层优先级**（`ExcelFormattingRules.cs`）：
   - 第一层强标识/代码/附注（含 `成本中心代码`、`费用编码`、`资产编号`、`附注`、`注释`、`备注`）优先排除；第二层明确金额与以`费`结尾（含 `电话费`、`手机费`）归金额列；第三层期间/计数/号码列归非金额列。
4. **打印边界、隐藏表与完整性门禁加固**：
   - `PrintLayoutRewriter.cs`：设 `paperSize="9"` 时移除残留 `paperWidth`/`paperHeight`；已有页脚判定同时覆盖 `oddFooter`、`firstFooter`（`differentFirst="1"`）与 `evenFooter`（`differentOddEven="1"`）。
   - `ExcelWorkbookFormatter.cs`：对隐藏工作表同步开启 `showZeros="0"`，不干扰其打印定义名。
   - `WorkbookIntegrityValidator.cs`：新增逐表 `<mergeCells>` 合并区域一致性比对。
5. **旧版/宏表格提示与行为测试补强**：
   - `FileBatchPlanner.cs` 新增 `FindSkippedLegacyFiles`，`MainWindow.xaml.cs` 在日志中明确提示跳过数量；补充多文件失败继续、取消清理与跳过文件查询等真实工作簿行为测试。
6. **死代码清理**：移除无生产调用的废弃规则方法与类型。

### 2. 关于字体 `<scheme>` 绑定的本机真实 Excel 对比实证
- 详见 [ADR 0003](../adr/0003-font-binding-without-scheme-for-mixed-cjk-latin.md)：本机中文版 Microsoft Excel 导出 PDF 逐字解析证实，加回 `<scheme val="minor"/>` 会使数字与英文退化为 `SimSun`（宋体），而维持当前移除 `<scheme>` + `Times New Roman` + 同步写入 `theme1.xml` 的方案，在双样本全部 58 页导出 PDF 中均实测为：**中文 100% 渲染为 `SimSun`（宋体），数字与英文 100% 渲染为 `TimesNewRomanPSMT` / `TimesNewRomanPS-BoldMT`**。

### 3. 二轮最新实机验证证据（2026-12-04 实时执行）
1. **自动化测试**：`dotnet test` **230 项通过，0 失败，0 跳过**；`dotnet build -c Release` **0 警告，0 错误**。
2. **公开综合边界样本（3 表：含数字年份表头、多级年份子表头、电话费/成本中心代码/附注、继承换行缩进、自定义 `paperWidth/paperHeight`、隐藏表）**：
   - 耗时 136 ms，`officecli validate` 退出码 0（`Validation passed: no errors found.`）；
   - `D3=2024`/`E3=2025`/`A4=1`/`C4=10`/`G4=1001`/`H4=1`/`E3(笔数)=12` 均保持原格式未被误改；`D4`/`E4`/`F4(电话费)`/`B3..D3`/`F3(金额)` 均格式为 `#,##0.00;-#,##0.00` 右对齐且完整保留继承的 `vertical=center, wrap=True, indent=2.0`；`paperWidth`/`paperHeight` 已清除；隐藏表 `showZeros="0"` 已开启；
   - 本机 Excel 只读打开 0 弹窗，导出 2 页 PDF：`non_a4_pdf=[]`，`cjk_fonts=['SimSun']`，`latin_fonts=['TimesNewRomanPS-BoldMT', 'TimesNewRomanPSMT']`。
3. **28 表大型审计样本复测**：
   - 耗时 202 ms，`officecli validate` 退出码 0；
   - 本机 Excel 只读打开 0 弹窗，28 张可见表 `bad_a4=[]`、`bad_zeros=[]`、`bad_fit=[]`，导出 56 页 PDF：`non_a4_pdf=[]`，`cjk_fonts=['SimSun']`，`latin_fonts=['TimesNewRomanPS-BoldMT', 'TimesNewRomanPSMT']`。

---

## 六、三轮收口验收与公开可复现脚本落库（v2.0.2，2026-12-04）

针对第二次独立复核指出的剩余 3 点问题，全部完成闭环：

1. **收紧表头数字判定（`HeaderAndColumnAnalyzer.cs`）**：
   - 将原 `IsHeaderLikeNumber` 拆分为 `IsHeaderYear`（仅 4 位整数年份 `1900..2100`）与 `IsSequentialColumnNumbers`（纯无公式数字且按列序从 1 连续递增 `1, 2, 3...`）；
   - `FindHeaderRows` 仅接受文本 + `IsHeaderYear`，不再误判无表头首行 `["财务部", "张三", 12, 2024]`；
   - `ExtendHeader` 仅接受常规/年份子表头，或位于合并父表头正下方的 `IsSequentialColumnNumbers`，彻底阻止合并标题下 `["材料", 12, 8, 30]` 被误吞进表头。
2. **消除文件复制 sync-over-async（`ExcelWorkbookFormatter.cs`）**：
   - 替换为 64 KiB 同步分块缓冲复制并在每次读取前后响应 `CancellationToken`。
3. **补齐文档说明与仓库内一键可复现公开实机验收脚本**：
   - 在 `README.md` 补齐 ADR-0003 要求的非中文系统字体回退说明；
   - 新增仓库内公开脚本 `scripts/实机验收公开样本.py`（零涉密客户数据，动态构造 4 表综合边界样本并自动执行 Core 排版、单元格/XML 断言、`officecli validate`、本机 Excel 只读打开、PDF A4 与渲染字体实测；此前涉密 28 表客户样本按隐私规范不提交至公开仓库）。

### 最新实测结果（2026-12-04 实时执行）
- `dotnet test`：**240 项通过，0 失败，0 跳过**（耗时 470 ms）；
- `dotnet build -c Release`：**0 警告，0 错误**；
- `python scripts/实机验收公开样本.py`：
  - `FORMAT_OK elapsedMs=98 sheets=4 formattedCells=19 bordersTouched=1`
  - `CELL_AND_XML_CHECKS=PASS`（含表 3 `["材料", 12, 8, 30]` 按金额排版且 `Print_Titles` 仅为 `$1:$1`、表 2 `differentFirst="1"` 首页页脚保留、表 4 隐藏表 `showZeros="0"`）
  - `OFFICECLI_VALIDATE (exit=0): Validation passed: no errors found.`
  - `EXCEL_COM_CHECK=PASS (visible_sheets=3)`
  - `PDF_FONT_A4_CHECK=PASS pages=3 cjk_fonts=['SimSun'] latin_fonts=['TimesNewRomanPS-BoldMT', 'TimesNewRomanPSMT']`

---

## 七、四轮深度对抗复核 11 项全量闭环与发行版发布（v2.1.0，2026-12-04）

针对独立盲审 Codex 复现出的 4 项阻塞项与 7 项重要项，已全部逐条修复并补齐自动化回归测试：

1. **目录联结/符号链接源表覆盖保护**（`FileBatchPlanner.cs`、`ExcelWorkbookFormatter.cs`）：实现逐段解析 Windows 目录联结与符号链接的 `ResolveCanonicalPath`，并在 `RunBatch` 启动前对全部规范化路径查重、全程只读锁定全部源工作簿，杜绝跨文件覆盖。
2. **`mc:AlternateContent` 兼容分支与结构门禁**（`PrintLayoutRewriter.cs`、`WorkbookIntegrityValidator.cs`）：更新兼容分支内的视图与打印节点不再插入重复根节点；门禁新增单例节点唯一性与 OpenXML 子节点顺序校验。
3. **超大样式表压缩与 65,490 硬上限门禁**（`NumberFormatRewriter.cs`、`WorkbookIntegrityValidator.cs`）：格式化后执行全工作簿样式引用回收与等价去重压缩（`CompactCellFormats`），门禁强制校验 `cellXfs <= 65490`。
4. **文字型百分号保护**（`ExcelFormattingRules.cs`、`NumberFormatRewriter.cs`）：通过正则跳过引号与转义百分号，区分真正乘以 100 的百分比与 `0.00"%"` 等文字百分号，后者保持原显示口径并右对齐，经本机 Excel 实测 `12.35` 仍精确显示为 `12.35%`。
5. **表头年份边界、色阶/带状表格/隐藏表富文本、默认列宽/已有打印区域、多页页脚、Strict/无样式表兼容**：全部修复并纳入单元测试与集成测试。
6. **公开脚本逐字符字体校验与文档/发行版补全**：升级 `scripts/实机验收公开样本.py` 为逐字符字体校验并内置反例自检；对齐需求与说明中的输出目录规则；补齐 `README.md` 下载安装步骤并发布 GitHub Release `v2.1.0` 即用压缩包。

### 最新实测结果（2026-12-04 实时执行）
- `dotnet test`：**256 项通过，0 失败，0 跳过**；
- `dotnet build -c Release`：**0 警告，0 错误**；
- `python scripts/实机验收公开样本.py`：耗时 113 ms，`CELL_AND_XML_CHECKS=PASS`、`OFFICECLI_VALIDATE (exit=0)`、`EXCEL_COM_CHECK=PASS (visible_sheets=3, I4="12.35%")`、`PDF_FONT_A4_CHECK=PASS (pages=3, cjk_fonts=['SimSun'], latin_fonts=['TimesNewRomanPS-BoldMT', 'TimesNewRomanPSMT'])`。

---

## 八、五轮对抗复核 9 项全量闭环与洁净发行版（v2.1.1，2026-12-04）

针对四轮盲审 Codex 复现的 3 项阻塞项与 6 项重要项，全部修复并补齐自动化回归测试：

1. **禁止静默覆盖磁盘已有成品**（`FileBatchPlanner.cs`、`ExcelWorkbookFormatter.cs`）：规划层在拦截撞源后对已存在的非源成品自动顺延序号避让，落盘层改用 `File.Move(..., overwrite: false)` 并在写入前拒绝覆盖已有文件。
2. **`mc:AlternateContent` 展开顺序插入与校验**（`OpenXmlPackageHelper.cs`、`WorkbookIntegrityValidator.cs`）：按兼容分支内部有效节点顺序插入 `printOptions`/`pageMargins` 并在门禁校验分支顺序。
3. **混合分段百分比与全角百分号保护**（`ExcelFormattingRules.cs`、`NumberFormatRewriter.cs`）：识别 `[>=1]0.00"%";0.00%` 及全角 `％` 格式并保留原显示口径仅设右对齐。
4. **单文件独占锁定容错、并列分组年份、`<dxf>/<numFmt>` 清理、递归越界联结过滤、多块不连续 `Print_Area` 逐块测宽**：全部修复并通过回归测试。
5. **洁净发行包防本机路径泄漏**：为 `Core.csproj` 与 `App.csproj` 配置 `Deterministic`、`ContinuousIntegrationBuild`、`PathMap` 与 Release `DebugType=none`，删除旧 `v2.1.0` 发行版并重新发布经逐字节扫描零路径泄漏的 `v2.1.1` 发行包。
6. **测试实测**：`dotnet test` **266/266 通过**，`dotnet build -c Release` **0 警告 0 错误**。
