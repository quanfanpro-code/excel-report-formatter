---
status: accepted
---

# 将模块化 XML 排版引擎下沉至 Core 项目，App 仅保留薄桌面界面壳

原项目将 1,628 行的 `ExcelBatchFormatter.cs` 放在 `net9.0-windows` 的 WPF 应用层，导致 `Tests` 项目（仅引用 `Core`）无法直接对排版引擎编写单元与集成测试，只能绕道做源码文本检查。本次重构将全部模块化排版引擎、页面分析器、样式改写器与完整性门禁统一迁入零依赖的 `Excel数值格式批处理器.Core`，`App` 层仅保留文件选择、进度绑定、日志展示和取消控制。

## Considered Options

- **排版引擎全面下沉至 Core 并按职责拆分为独立模块（采纳）**：`Tests` 可直接用 xUnit 高速执行全量单元与端到端 `.xlsx` 回归测试，无需启动 WPF 窗口；未来如需扩展命令行入口或复用引擎零耦合。
- **继续留在 App 层仅做文件拆分**：测试项目必须改为 `net9.0-windows` 并引用 WPF 项目，耦合界面生命周期，不利于清晰分层。

## Consequences

- `App` 层保留兼容外观或直接调用 `Core` 提供的 `ExcelWorkbookFormatter` 门面接口，对外交互与批处理规划行为保持平稳升级；原有防 COM 源码约束测试同步覆盖 `Core` 与 `App` 两个项目。
