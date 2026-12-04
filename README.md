# Excel Agent MVP

一个最小可用的全栈 Demo：

- **左侧**：Excel 风格的可编辑表格（[AdaptTable](https://adapttable.dev)）。
- **右侧**：AI 对话侧栏，样式与结构参考 assistant-ui。
- 你可以直接对话，让智能体修改表格内容、执行操作。
- 支持导入**自定义风格**的 CSV（自定义分隔符 / 编码 / 是否首行为表头）。
- 后端为 **FastAPI**，前端为 **Vue 3 + Vite + TypeScript**，由本地部署的 **vLLM** 模型（OpenAI 兼容接口）驱动。

## 快速开始

### 1. 准备环境

- Node 24+ 与 pnpm（前端）
- Python 3.12+（后端，推荐用 venv）
- 本地可访问的 OpenAI 兼容模型服务（vLLM）

### 2. 配置环境变量

复制模板并填入真实值（`.env` 已被 gitignore，不会提交）：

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
# 后端
cd backend
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

# 前端
cd ..\frontend
pnpm install
```

### 4. 一键启动

```powershell
.\run.ps1
```

- 前端：<http://127.0.0.1:5177>
- 后端：<http://127.0.0.1:8642>

打开浏览器访问 <http://127.0.0.1:5177>，左侧即示例表格。

## 使用说明

### 导入 CSV

点击表格上方的「导入 CSV」，选择文件后设置：

- **分隔符**：逗号 / 分号 / 制表符 / 竖线
- **编码**：UTF-8 / GBK / Big5 / Latin-1
- **首行为表头**：勾选则第一行作为列名

点「选择文件」后即可导入，表格会用新数据替换。

### 让智能体改表格

在右侧对话框直接提需求，例如：

- 「把第 1 行 name 改成 Ada」
- 「按 age 降序排序」
- 「删除 id 为 2 的行」

智能体返回的 `actions` 会**在前端即时应用到表格**；若某操作无法应用（例如行已被删除、列不存在），会被安全跳过并在对话里提示，不会让页面报错。

## 接口

| 方法 | 路径 | 说明 |
| --- | --- | --- |
| GET | `/api/health` | 健康检查，返回模型名 |
| POST | `/api/csv/import` | 上传 CSV（multipart） |
| POST | `/api/agent` | 对话，返回 `{ text, actions }` |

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

- **前端**：Vue 3, Vite, TypeScript, `@adapttable/vue-unstyled`, `@assistant-ui/vue`
- **后端**：FastAPI, uvicorn, httpx, python-dotenv, pydantic

## 备注

- 数据保存在浏览器内存里，无数据库。
- 聊天 UI 当前按 assistant-ui 的结构与样式实现（`@assistant-ui/vue@0.0.8` 为早期 alpha 版，其聊天原语需要重建一套自定义 client runtime 才能对接自定义后端；MVP 直接对接 `/api/agent`，后续可升级到完整 runtime）。

设计文档见 `docs/superpowers/specs/2026-12-04-adaptable-excel-agent-design.md`，实现计划见 `docs/superpowers/plans/2026-12-04-adaptable-excel-agent.md`。
