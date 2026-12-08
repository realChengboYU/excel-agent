# Excel Agent

一个全栈 Demo：让 **AI 直接操作 Excel 风格表格**。

- **左侧**：自研的**手写虚拟化电子表格**（替换 Univer），直接消费 `WorkbookModel`，还原合并单元格、填充色、边框、对齐等效果，导入 `.xlsx` 后渲染"一模一样"。
- **右侧**：AI 聊天侧栏（`assistant-ui`），可对话让智能体修改表格、执行操作。
- 智能体由 **LangGraph / LangChain** 驱动，对接本地部署的 **vLLM** 模型（OpenAI 兼容接口）。

## 功能特性

- **渲染**：导入 `.xlsx`（ExcelJS / fast-xml-parser / jszip / xlsx），合并单元格、颜色、边框、数字格式等完整还原。
- **编辑闭环**：复制 / 剪切 / 粘贴 / 清空、填充柄拖拽（复制 + 等差序列）、表头点选行/列与全选、完整键盘导航（方向键 / Tab / Enter / F2 / F4 / Ctrl+C/V/A / PageUp/Down / Home/End）、双击或直接输入进入编辑。
- **结构操作**：插入 / 删除行、列（自动重映射合并区域），列 / 行头双击自动适应宽度 / 高度。
- **数据操作**：快速排序 + 多级排序对话框、每列自动筛选（灰色显示不匹配行，不删除数据）、选区状态栏（引用 / 行列数 / 非空数 / 求和 / 均值）。
- **格式化工具栏**：撤销 / 重做、字号、加粗 / 斜体 / 下划线 / 自动换行、左中右对齐、填充色、文字色、数字格式（常规 / 数值 / 货币 / 百分比 / 科学 / 日期 / 文本）、升 / 降序排序、自适应列宽、查找替换；右侧复制工作表 / 导出 / CSV / 导入。
- **右键菜单**：撤销 / 重做 / 剪切 / 复制 / 粘贴 / 清空内容、上/下方插入行、左/右侧插入列、删除行、删除列、升 / 降序排序。
- **工作表**：底部标签栏，可点 "+" 新增工作表，切换、复制工作表。
- **AI 侧栏**：对话让智能体改表格，工具调用（`edit_cell` / `add_row` / `delete_row` / `sort` / `filter`）经前端订阅后立即应用到表格。

## 架构

```
浏览器 (React + assistant-ui useStreamRuntime)
   │  /agent/*  (同源，Vite 代理)
   ▼
Vite dev server (:5177)
   │  重写 URL (去掉 /agent 前缀)
   ▼
LangGraph agent server (:2024, langgraph dev)
   │  create_react_agent + 表格工具 + chat model
   ▼
vLLM OpenAI 兼容模型 (:4000/v1)
```

- **前端**：`@assistant-ui/react`（原语 + `useStreamRuntime` 适配器）驱动聊天，工具调用经 `useLangChainToolCalls` 订阅并立即应用到表格。网格为自研虚拟化组件（前缀和偏移 + 二分求可视窗口），只绘制可视单元格。
- **后端**：`langgraph` 的 `create_react_agent` + 表格工具，由 `langgraph dev`（in-memory）以 LangGraph 服务协议提供，前端 `useStreamRuntime` 直接对接。另有 **FastAPI** 后端（CSV 导入 / 健康检查）。
- **动作模型**：后端工具是"声明式"的——agent 决定调用哪个工具、传什么参数；前端订阅到工具调用后把参数应用到表格（后端不改表格，前端是唯一数据源）。

## 快速开始

### 1. 准备环境

- Node 24+ 与 pnpm（前端）
- Python 3.12+（后端，推荐 venv / uv）
- 本地可访问的 OpenAI 兼容模型服务（vLLM）
- Docker 可选（`langgraph dev` 用 in-memory runtime，可不依赖 Docker）

### 2. 配置环境变量

```powershell
Copy-Item .env.example .env
```

`.env` 内容：

```ini
LLM_BASE_URL=http://172.168.100.146:4000/v1
LLM_MODEL=smbs/LLM-284B-MXFP4
LLM_API_KEY=<你的 key>
```

### 3. 安装依赖

```powershell
# 后端（用 uv 更快，或 pip）
cd backend
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
# 额外：LangGraph 服务端（in-memory）与 editable 包
pip install "langgraph" "langgraph-cli" "langgraph-cli[inmem]" "langgraph-api[inmem]" "langchain" "langchain-openai"
pip install -e .

# 前端
cd ..\frontend
pnpm install
```

### 4. 一键启动

```powershell
.\run.ps1
```

启动三个服务：
- **LangGraph agent server**：http://127.0.0.1:2024
- **FastAPI 后端**（CSV 导入 / 健康检查）：http://127.0.0.1:8642
- **前端**：http://127.0.0.1:5177

打开浏览器访问 http://127.0.0.1:5177。

## 使用说明

### 导入 Excel

点击表格上方「导入」，选择 `.xlsx` 文件后表格替换为新数据（合并、样式、数字格式等完整还原）。也可导出为 `.xlsx` 或 `.csv`。

### 表格交互

- 单元格：单击选中、双击 / F2 / 直接输入编辑、拖动选择区域、右下角填充柄拖拽自动填充。
- 表头：点列 / 行头选整列 / 整行，Shift+点击扩展，左上角方块全选，双击列 / 行头自动适应，列头漏斗图标打开筛选。
- 键盘：方向键 / Tab / Enter 移动与提交、Ctrl+C/V/X 剪贴板、Ctrl+A 全选、Delete 清空、F4 切换引用、Home/End/Ctrl+Home/Ctrl+End 跳转。
- 右键：弹出上下文字菜单（撤销 / 重做 / 剪贴板 / 插入删除行列 / 排序）。
- 底部：工作表标签（+ 新增）、状态栏（工作表 / 活动单元格 / 选区统计）。

### 让智能体改表格

在右侧对话框直接提需求，例如：
- 「把苹果的价格改成 6.5」
- 「按 age 降序排序」
- 「删除库存小于 60 的行」

智能体调用工具后，前端**立即把工具参数应用到表格**；无法应用的操作（行已被删、列不存在）会被安全跳过，不会报错。

## 接口

| 方法 | 路径 | 说明 |
| --- | --- | --- |
| GET | `/api/health` | 健康检查，返回模型名 |
| POST | `/api/csv/import` | 上传 CSV（multipart） |
| GET | `/agent/ok` | LangGraph 服务健康检查（经 Vite 代理） |
| POST | `/agent/threads` 等 | LangGraph 服务协议，供前端 `useStreamRuntime` 使用 |

## 测试

```powershell
cd frontend
pnpm test    # vitest run，覆盖编辑/填充/排序/筛选/格式等纯逻辑
pnpm build
```
