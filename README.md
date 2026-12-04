# Excel Agent MVP

一个最小可用的全栈 Demo，让 **AI 直接操作 Excel 风格表格**：

- **左侧**：Excel 风格的可编辑表格（[AdaptTable React](https://adapttable.dev)），支持排序 / 单元格编辑。
- **右侧**：AI 聊天侧栏（**assistant-ui React**），可对话让智能体修改表格、执行操作。
- 支持导入**自定义风格**的 CSV（自定义分隔符 / 编码 / 是否首行为表头）。
- 智能体由 **LangGraph / LangChain** 驱动，对接本地部署的 **vLLM** 模型（OpenAI 兼容接口），工具调用流式返回后由前端应用到表格。

## 架构

```
浏览器 (React + assistant-ui useStreamRuntime)
   │  /agent/*  (同源，Vite 代理)
   ▼
Vite dev server (:5177)
   │  重新写入 (去掉 /agent 前缀)
   ▼
LangGraph agent server (:2024, langgraph dev)
   │  create_react_agent + 表格工具 + chat model
   ▼
vLLM OpenAI 兼容模型 (:4000/v1)
```

- **前端**：`@assistant-ui/react`（原语 + `useStreamRuntime` 适配器）驱动聊天，工具调用经 `useLangChainToolCalls` 订阅并立即应用到表格。
- **后端**：`langgraph` 的 `create_react_agent` + 表格工具（`edit_cell` / `add_row` / `delete_row` / `sort` / `filter`），由 `langgraph dev`（in-memory）以 LangGraph 服务协议提供，前端 `useStreamRuntime` 直接对接。
- **动作模型**：后端工具是"声明式"的——agent 决定调用哪个工具、传什么参数；前端订阅到工具调用后把参数应用到表格（后端不改表格，前端是唯一数据源）。

## 快速开始

### 1. 准备环境

- Node 24+ 与 pnpm（前端）
- Python 3.12+（后端，推荐 venv / uv）
- 本地可访问的 OpenAI 兼容模型服务（vLLM）
- Docker 可选（`langgraph dev` 用 in-memory runtime，可不用 Docker）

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
uv pip install "langgraph" "langgraph-cli" "langgraph-cli[inmem]" "langgraph-api[inmem]" "langchain" "langchain-openai"
uv pip install -e .

# 前端
cd ..\frontend
pnpm install
```

### 4. 一键启动

```powershell
.\run.ps1
```

启动三个服务：

- **LangGraph agent server**：<http://127.0.0.1:2024>
- **FastAPI 后端**（CSV 导入 / 健康检查）：<http://127.0.0.1:8642>
- **前端**：<http://127.0.0.1:5177>

打开浏览器访问 <http://127.0.0.1:5177>。

## 使用说明

### 导入 CSV

点击表格上方「导入 CSV」，选择文件后设置**分隔符 / 编码 / 首行为表头**，导入后表格替换为新数据。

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
# 后端
python -m pytest backend/tests -q

# 前端
cd frontend
pnpm test
pnpm build
```

## 技术栈

- **前端**：React 19, Vite, TypeScript, `@assistant-ui/react`（原语 + `useStreamRuntime`），`@assistant-ui/react-langchain`，`@adapttable/unstyled`
- **后端**：FastAPI（CSV/健康）、LangGraph / LangChain（`create_react_agent`），`langgraph dev`（in-memory 服务端），`ChatOpenAI`（langchain-openai）驱动 vLLM

## 备注

- 数据保存在浏览器内存里，无数据库。
- assistant-ui React 当前发布版（`@assistant-ui/react@0.15.38`）只导出**原语**；顶层 `<Thread />` 组件需通过 shadcn CLI 安装，而该注册表需要鉴权、`ui.shadcn.com` 在当前网络不可达，因此本项目用**原语自行组装聊天 UI**，并直接使用 `useStreamRuntime` 官方适配器对接 LangGraph 服务端（不手写 `useExternalStoreRuntime`）。
- 每轮对话前端通过 `runtime.thread.composer.setRunConfig({ custom: { table } })` 把当前表格快照传给后端（映射为 `config.configurable.table`），供 agent 推理与工具校验。
