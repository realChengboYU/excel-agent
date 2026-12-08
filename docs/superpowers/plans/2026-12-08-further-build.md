# ExcelAgent 进一步构建（智能体深化 · 公式 · 交互 · 图表 · 产品化）实现计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在已跑通的 17 个声明式工具与网格基础上，分五阶段进一步构建：A 智能体深化、B 公式引擎 + 公式栏、C 交互细节补齐、D 图表与可视化、E 产品化，每阶段产出可测试、可提交的成果，前后端全绿后合入。

**Architecture:** 沿用既有约定 —— 后端 `agent_graph/tools.py` 声明式工具（只校验+返回确认文本），前端 `agent.ts` 映射工具调用为 `AgentAction`，`workbookModel.ts` 的 `applyAgentActions` 落到在内存 `WorkbookModel`（前端是唯一数据源）。复杂交互复用 `editOps.ts`（行列增删/合并重映射）、`format.ts`（格式/复制表）、`a1.ts`（A1/范围/列解析）、`cell` 单元格模型。公式求值新增独立 `formula.ts`，图表新增在网格旁渲染的宽图表面板。

**Tech Stack:** 前端 React + TypeScript + vitest（tsc/build 校验）；后端 Python 3.12 + langchain-core `@tool` + langgraph + pytest；vLLM OpenAI 兼容模型。所有断言用既有 `parseA1`/`parseRange`（row 1-based、col 0-based，`rows[r][c]` 用 `r=row-1`）。

**Spec:** `docs/superpowers/specs/2026-12-08-further-build-design.md`（本计划配套设计文档，实施时与计划同读）

## Global Constraints
- 工具命名与参数沿用 **A1 风格**：cell=`'B2'`、range=`'A1:C10'`、column=`'B'`；`row` 1-based、`col` 0-based。
- 后端工具**不修改任何持久数据**，只校验并返回确认文本；仅 `get_sheet_data` 读快照。
- 前端 `applyAgentActions` **永不抛出**：未知/越界一律跳过并计数（`skipped++`）。
- 声明式：新增工具**不引入**剪贴板/导出/列宽行高写入类。
- 每个公式/图表/交互新增单元都要 TDD：先写失败测试，后最小实现，再验证通过才提交。
- 提交前跑 `backend` pytest、`frontend` vitest + tsc + build 全绿。

## Review Focus
1. 公式引擎对`#REF!`/循环引用/除零不抛异常，返回错误标记而非崩溃 —— Task B1/B3 的测试覆盖。
2. 公式计算与 `applyAgentActions` 写盘路径一致（`set_formula` 写入后重算，结果为标量而非字符串拼接）—— Task B3 覆盖。
3. 图表面板在数据为空/一列/非数值时不渲染且不报错 —— Task D1 覆盖。
4. Diff 预览在"无差异"与"整表重排"下不误报/不卡死 —— Task A2 覆盖。
5. 保存/另存对未保存标记与路径刷新不产生脏数据 —— Task E1 覆盖。

---

## Phase A — 智能体深化

### Task A1: 跨轮次动作记忆（agent 不再重复读同一块）
**Files:**
- Modify: `frontend/src/lib/agent.ts`、`frontend/src/lib/workbookModel.ts`
- Test: `frontend/src/lib/agent.test.ts`

**Interfaces:**
- Consumes: `buildAgentSnapshot` 输出的 `AgentSnapshot`（含 `sheets[i].rows`、`active_sheet`）。
- Produces: `applyAgentActions` 返回对象的 `applied`/`skipped`/`changedCells`，`changedCells: string[]`（A1 坐标列表），供后续"自校验/Diff"用。

- [ ] **Step 1: Write failing test** —— `applyAgentActions` 对 `edit_cell` 返回 `changedCells` 含 `"B2"`。
- [ ] **Step 2: Run to confirm fail** —— `pnpm exec vitest run src/lib/agent.test.ts`
- [ ] **Step 3: Implement** —— 在 `applyAgentActions` 累积有变更的坐标到 `changedCells`，返回对象加入该字段。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(agent): track changed cells for self-verification"`

### Task A2: 写后自校验 + Diff 预览确认
**Files:**
- Modify: `frontend/src/components/ChatPanel.tsx`、`frontend/src/lib/agent.ts`
- Test: `frontend/src/lib/agent.test.ts`

**Interfaces:**
- Consumes: Task A1 的 `changedCells`。
- Produces: `buildAgentSnapshot` 增加 `prevRowCount`/`prevColCount`（写前行/列数），供 Diff 对比。

- [ ] **Step 1: Write failing test** —— `buildAgentSnapshot` 快照携带 `prevRowCount`/`prevColCount`；对一批动作，`applyAgentActions` 前后模型 hash 不一致时返回 `hasChanges: true`。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— 在 ChatPanel 的 `ApplyToolCalls` 中，工具调用批次应用前对 `get_sheet_data` 之外的变更做"前后 contrast"，产生 `pendingChanges`（坐标+旧值/新值），展示可折叠的 Diff；用户点"应用"才提交，点"取消"回滚（`undo`）。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(agent): preview diff and confirm before applying edits"`

### Task A3: 数据洞察回答（agent 读表 → 分析）
**Files:**
- Modify: `backend/agent_graph/tools.py`（新增 `summarize_sheet`）、`backend/agent_graph/agent.py`（系统提示）
- Test: `backend/tests/test_agent_graph_tools.py`

**Interfaces:**
- Produces: `summarize_sheet(sheet, columns: list | None = None) -> str`，读快照返回数值列的 min/max/sum/mean/count 等统计的文本。

- [ ] **Step 1: Write failing test** —— `summarize_sheet` 对含数值列的快照返回 `OK: ... min=.. max=..`。
- [ ] **Step 2: Run to confirm fail**（`python -m pytest tests/test_agent_graph_tools.py -q`）。
- [ ] **Step 3: Implement** —— 在 `tools.py` 加 `summarize_sheet`，从 `config` 读 `table.sheets[i].rows` 切片，非数值列跳过；`agent.py` 系统提示追加"可用 summarize_sheet 做数值统计"。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(agent): add summarize_sheet for data insights"`

---

## Phase B — 公式引擎 + 公式栏

### Task B1: 公式求值引擎 `formula.ts`
**Files:**
- Create: `frontend/src/lib/formula.ts`
- Test: `frontend/src/lib/formula.test.ts`

**Interfaces:**
- Produces: `computeFormula(expr: string, ctx: FormulaContext) -> CellValue`；`FormulaContext = { getCell(a1: string): CellValue; sheet: string; activeSheet: string }`。支持 `SUM/AVERAGE/COUNT/COUNTA/MIN/MAX/IF/CONCATENATE/ROUND/ABS/INT/LEFT/RIGHT/LEN/TRIM/UPPER/LOWER`；除零/循环/未知返回错误字符串。

- [ ] **Step 1: Write failing tests** —— `computeFormula("=SUM(A1:A3)", ctx)` = 6；`=IF(A1>5,"高","低")`；`=1/0` 返回 `#DIV/0!`；`=SUM(A1:A1)` 循环引用返回 `#REF!`（依赖检测）。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— 解析函数名+参数，`=` 去前缀，递归求值，循环用访问集检测，返回 CellValue（number/string/boolean）。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(formula): compute common sheet formulas"`

### Task B2: 公式栏 + 网格集成
**Files:**
- Create: `frontend/src/components/FormulaBar.tsx`
- Modify: `frontend/src/App.tsx`、`frontend/src/components/ExcelWorkbook.tsx`
- Test: `frontend/src/agentPipeline.test.ts`（或 `formula.test.ts` 集成）

**Interfaces:**
- Consumes: `computeFormula`（B1）、`getCellA1` 选中单元格。
- Produces: 公式栏显示当前选中单元格的 `v`（若是 `=` 开头显示公式），编辑后对选中单元格写入 `v`，并触发该工作簿依赖重算。

- [ ] **Step 1: Write failing test** —— 对含 `A1=5,A2=3` 的模型，`=SUM(A1:A2)` 写入 `B1` 后，`B1.v` 计算为 `8`。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— `FormulaBar` 订阅 `selection`/`model`；提交时若为 `=` 开头用 `computeFormula` 得结果再写 `v`，并走 `applyAgentActions` 的 `set_formula` 语义；受控组件防抖。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(formula): formula bar writes and recalcs"`

### Task B3: 依赖重算 + `set_formula` 集成
**Files:**
- Modify: `frontend/src/lib/workbookModel.ts`、`frontend/src/lib/formula.ts`
- Test: `frontend/src/lib/workbookModel.test.ts`

**Interfaces:**
- Consumes: `computeFormula`。
- Produces: `recalcSheet(sheet: SheetModel): SheetModel`，对含 `=` 的单元格重算，返回新模型（含依赖更新）。

- [ ] **Step 1: Write failing test** —— `A1=5,B1=3,C1="=SUM(A1:B1)"`，改 `A1=10` 后 `recalcSheet` 使 `C1=13`。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— `recalcSheet` 遍历含 `=` 单元格，按拓扑/依赖顺序重算；`set_formula` 写盘后调用重算。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(formula): recalc dependencies after write"`

---

## Phase C — 交互细节补齐

### Task C1: 行/列冻结（pane freeze）
**Files:**
- Modify: `frontend/src/components/SpreadsheetGrid.tsx`、`frontend/src/lib/workbookModel.ts`
- Test: `frontend/src/lib/workbookModel.test.ts`

**Interfaces:**
- Produces: `SheetModel.freeze: {rows: number; cols: number}`（默认 `{rows:0, cols:0}`）。

- [ ] **Step 1: Write failing test** —— 工作表 `freeze` 字段缺省为 `{rows:0,cols:0}`；设置冻结行/列数在模型可读。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— `SheetModel` 加 `freeze`；`SpreadsheetGrid` 用 sticky 定位把前 `rows` 行/前 `cols` 列冻结，`header` 双列最大值处理。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(grid): freeze rows/cols panes"`

### Task C2: 双击表头重命名 + 筛选显示公式
**Files:**
- Modify: `frontend/src/components/SpreadsheetGrid.tsx`、`frontend/src/components/AutoFilterDropdown.tsx`
- Test: `frontend/src/lib/agent.test.ts`（表头重命名回路）

**Interfaces:**
- Consumes: `lookupCellLabel`/`renameSheet`（既有）。
- Produces: 双击列/行头进入内联重命名；AutoFilter 下拉对含 `=` 的取值显示公式原文。

- [ ] **Step 1: Write failing test** —— 双击表头触发布局为编辑态（受控），`AutoFilterDropdown` 对 `=` 开头值显示原公式。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— 表头双击进入 `contentEditable`，onBlur 提交；`AutoFilterDropdown` 选项渲染 `raw` 为 `=` 时显示 `v`。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(grid): rename header on double-click and show formulas in filter"`

---

## Phase D — 图表与可视化

### Task D1: agent 读表生成图表
**Files:**
- Create: `frontend/src/components/ChartPanel.tsx`、`frontend/src/lib/chart.ts`
- Modify: `backend/agent_graph/tools.py`（新增 `create_chart`）、`backend/agent_graph/agent.py`
- Test: `frontend/src/lib/chart.test.ts`、`backend/tests/test_agent_graph_tools.py`

**Interfaces:**
- Produces: `create_chart(sheet, chart_type, x_col, y_col) -> str`（声明式：校验+确认）；前端 `chart.ts` `buildChartData(sheet, spec) -> {labels, series}`；`ChartPanel` 渲染 SVG 柱/折线/饼。

- [ ] **Step 1: Write failing tests** —— 后端 `create_chart` 对非法 `chart_type` 抛 `ValueError`、对合法返回 `OK: ...`；前端 `buildChartData` 对数值列产出 `labels`/`series`。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— 后端加 `create_chart`（校验+确认文本）；前端 `chart.ts` 从快照切片提取数列，`ChartPanel` 渲染 SVG；ChatPanel 收到 `create_chart` 调用时在网格旁挂出图表面板（读快照数据）。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(chart): agent-driven chart from sheet data"`

---

## Phase E — 产品化

### Task E1: 保存/另存 + 脏标记
**Files:**
- Modify: `frontend/src/lib/fileIo.ts`、`frontend/src/workbookStore.tsx`、`frontend/src/components/Toolbar.tsx`
- Test: `frontend/src/lib/fileIo.test.ts`

**Interfaces:**
- Produces: `saveWorkbook(model, path?) -> Promise<void>`（写 `.xlsx`，更新 `dirty`/`path` 状态）。

- [ ] **Step 1: Write failing test** —— `saveWorkbook` 将模型序列化可被 `loadWorkbook` 回读并等值。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— 用既有 xlsx 写入逻辑，`dirty` 在 `setModel` 时置 true、保存后置 false；`Toolbar` 显示未保存标记与"保存/另存为"。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(save): dirty flag and save/save-as"`

### Task E2: 多工作簿 + 快照一致性
**Files:**
- Modify: `frontend/src/workbookStore.tsx`、`frontend/src/lib/agent.ts`、`frontend/src/lib/workbookModel.ts`
- Test: `frontend/src/lib/agent.test.ts`

**Interfaces:**
- Produces: 工作簿列表 `workbooks: WorkbookModel[]` + 当前 `activeWorkbook`；`buildAgentSnapshot` 只作用于 activeWorkbook，`applyAgentActions` 应用到 activeWorkbook，操作示意图不串。

- [ ] **Step 1: Write failing test** —— 多工作簿下 `applyAgentActions` 仅改 activeWorkbook，快照 history 不交错。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— `workbookStore` 加 `workbooks`/`activeWorkbook`/`switchWorkbook`；`applyAgentActions` 通过 `activeWorkbook` 路由。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(multi): multiple workbooks with per-workbook undo"`

### Task E3: 错误面/快照一致性兜底
**Files:**
- Modify: `frontend/src/workbookStore.tsx`、`frontend/src/lib/workbookModel.ts`
- Test: `frontend/src/lib/workbookModel.test.ts`

**Interfaces:**
- Produces: `setModel` 在任何抛异常路径不破坏模型；快照 `max_rows/max_cols` 超出返回 `null`/空而非抛错。

- [ ] **Step 1: Write failing test** —— `get_sheet_data` 快照为空/超界返回 `null` 不抛错；`applyAgentActions` 遇异常动作计数并继续。
- [ ] **Step 2: Run to confirm fail**。
- [ ] **Step 3: Implement** —— 兜底 try/catch + 关键字抹平，越界返回空/`null`。
- [ ] **Step 4: Run to confirm pass**。
- [ ] **Step 5: Commit** —— `git commit -m "feat(robust): graceful errors and snapshot guard"`

---

## Self-Review Notes
- 覆盖：A/B/C/D/E 每个方向都有可独立测试、可提交的任务；Review Focus 各项均在各任务 Step 1 中测试固定。
- 类型一致：`computeFormula`/`recalcSheet`/`buildChartData`/`saveWorkbook` 在后续任务沿用的签名与前面定义一致。
- 比例：总计划聚焦"文件 + 接口 + 测试 + 提交"，具体实现以 TDD 最小实现驱动，避免逐行转述代码。
