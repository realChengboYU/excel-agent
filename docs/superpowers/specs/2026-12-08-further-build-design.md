# ExcelAgent 进一步构建 设计文档（简短）

**Intent:** 在已跑通的 17 个声明式工具 + 网格 + 智能体在线回环基础上，把它从"工具集"升级为"会办事、会分析、可作为产品"的 Excel 智能体。

**Goals:**
- A 智能体深化：跨轮次动作记忆、写后自校验收敛、Diff 预览确认、数据洞察回答。
- B 公式引擎 + 公式栏：常见公式求值、依赖重算、`set_formula` 集成、公式栏 UI。
- C 交互细节补齐：行/列冻结、双击表头重命名、筛选显示公式。
- D 图表与可视化：agent 读表生成 SVG 柱/折线/饼。
- E 产品化：保存/另存 + 脏标记、多工作簿、错误面与快照一致性。

**Non-goals / Anti-goals:** 不改声明式架构（后端工具只校验+确认，前端唯一数据源）；不引入运行时前端写盘破坏模型；不做云端协同/共享。

**Approaches（已定）:**
- 前端公式求值：独立 `formula.ts`（纯函数，TDD，返回 `CellValue`），而非后端计算——保持"前端是唯一数据源"。
- 图表：声明式 `create_chart` 工具（校验+确认文本）+ 前端 `ChartPanel` 读快照渲染 SVG，不存图表数据到模型。
- 冻结/重命名：在既有 `SpreadsheetGrid`/`workbookModel` 内扩展模型字段（`freeze`），不引入新依赖。
- 保存：复用既有 xlsx 序列化，加 `dirty`/`path` 状态。

**Constraints:** 沿用 A1 风格（cell/range/column）；工具不写持久数据；`applyAgentActions` 永不抛错；每任务 TDD + 全绿提交。

**Left to the builder:** 具体解析公式的分支顺序、SVG 图表细节、冻结的 sticky 实现细节、多工作簿的 store 形状，均按 TDD 最小实现决定。
