# ADR 0003：单元格字体移除 `<scheme>` 绑定以在中文版 Excel 中同时实现数字新罗马与中文宋体

- **状态**：已采纳（2026-12-04 经真实 Microsoft Excel 实测验证）
- **背景**：独立复核指出 `StylesheetRewriter` 移除了 `<font>` 中的 `<scheme>` 节点，担心单元格不再跟随 `xl/theme/theme1.xml` 的东亚字体 `宋体`，建议保留或补回 `<scheme val="minor"/>`。

## 实测对比（本机中文版 Microsoft Excel 导出 PDF 逐字解析）

使用同一份包含 `中文测试ABC123456.78`、`123456.78`、`纯中文财务报告附表` 的工作簿与同一份 `theme1.xml`（`majorFont`/`minorFont` 均为 `latin="Times New Roman"`、`ea="宋体"`、`Hans="宋体"`），测试三种 `<font>` 写法：

| 方案 | `styles.xml` `<font>` 写法 | Excel COM 读到的 `Font.Name` | PDF 实测中文渲染字体 | PDF 实测数字/英文渲染字体 |
|---|---|---|---|---|
| **方案 A（采纳）** | `<name val="Times New Roman"/>`（无 `<scheme>`） | `Times New Roman` | **`SimSun`（宋体）** | **`TimesNewRomanPSMT`（Times New Roman）** |
| 方案 B（否决） | `<name val="Times New Roman"/><scheme val="minor"/>` | `宋体` | `SimSun`（宋体） | **`SimSun`（宋体 — 数字新罗马失效！）** |
| 方案 C（否决） | `<name val="宋体"/><scheme val="minor"/>` | `宋体` | `SimSun`（宋体） | `SimSun`（宋体 — 数字新罗马失效！） |

## 决策

1. **保持方案 A**：在 `xl/styles.xml` 的全部 `<font>` 与富文本 `<rPr>` 中移除 `<scheme>` 并设为 `<name val="Times New Roman"/>`，同时在 `xl/theme/theme1.xml` 中将 `latin` 设为 `Times New Roman`、`ea`/`Hans`/`Hant` 设为 `宋体`。
2. **原因**：与 Word 的 `w:rFonts` 可同时写 `w:ascii` 与 `w:eastAsia` 不同，Excel 的 `<font>` 仅有单一 `<name>` 属性；在中文版 Excel 中，只要携带 `<scheme val="minor"/>`，Excel 会将整格（含数字与拉丁字母）统一解析为东亚主题字体 `宋体`，直接破坏“全表数字和英文使用新罗马字体”的核心要求。采用方案 A 可在中文 Windows + Microsoft Excel 环境下稳定实现**数字英文 `Times New Roman` + 中文 `SimSun（宋体）`** 的混排效果。
3. **已知边界**：在非中文系统或修改过 Windows 字体回退链（FontLink）的机器上，无 `<scheme>` 时中文回退取决于系统字体链接设置；这是 Excel OpenXML 单一 `<name>` 模型的固有边界，须在文档中如实说明。
