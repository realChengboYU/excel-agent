# AdaptTable + assistant-ui + FastAPI Excel Agent MVP — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans (recommended) or superpowers:subagent-driven-development to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A working minimal full-stack app: an Excel-style editable table (AdaptTable) on the left, an assistant-ui chat panel on the right, an AI agent that edits the table by talking, custom-style CSV import, and a FastAPI backend powered by a local OpenAI-compatible model.

**Architecture:** Frontend (Vue 3 + Vite + TS) owns the table data in a reactive store and applies agent-returned actions to it. The FastAPI backend parses custom CSV and runs the agent (builds a prompt + tool schemas, calls the configured OpenAI-compatible endpoint, validates and returns `{ text, actions }`). The chat panel (assistant-ui) sends messages to `/api/agent`; the returned actions mutate the rows so the grid updates live.

**Tech Stack:** Vue 3, Vite, TypeScript, `@adapttable/vue-unstyled`, `@assistant-ui/vue`, FastAPI, uvicorn, httpx, python-multipart, pytest, vitest.

**Spec:** `docs/superpowers/specs/2026-12-04-adaptable-excel-agent-design.md`

## Global Constraints

- Frontend dev server port: **5177**. Backend bind: **127.0.0.1:8642**. Vite proxies `/api` to `http://127.0.0.1:8642`.
- Model config via env / `.env`: `LLM_BASE_URL` (default `http://172.168.100.146:4000/v1`), `LLM_MODEL` (default `smbs/LLM-284B-MXFP4`), `LLM_API_KEY` (secret). `.env` is gitignored; `.env.example` is committed.
- API key is never hard-coded and never committed.
- Data lives in the browser; no DB. Agent actions applied client-side to the rows array.
- One dev process each for front and back; a `run.ps1`/`run.bat` starts both.
- Agent uses only the actions in the contract — no free-form table writes.
- Node 24 / pnpm 11 / Python 3.13 / uv 0.11 available.

## Review Focus

- **Agent returns actions referencing a rowId that no longer exists** — the app must skip the action gracefully and report it, not throw, when the user has edited the table between turns.
- **Model is unreachable or returns no tool call** — `/api/agent` must return a usable `{ text }` with empty `actions` (or an error message the UI can show) rather than a 500.
- **CSV with a non-default encoding (e.g. GBK) or a non-comma delimiter** — the chosen delimiter/encoding must be honoured, not auto-guessed to comma/UTF-8.
- **Action editing a column that is not present** — the backend validates column names against `columns` and drops invalid actions.
- **The table is re-sorted/filtered after an edit** — edits address by `rowId`, not by visual position, so an edit after a sort lands on the intended row.

---

## File Structure

```
E:\PYcode\ExcelAgent\
  .env.example                 # committed template
  .env                         # gitignored; real LLM_* values
  .gitignore
  README.md
  run.ps1                      # start backend + frontend
  docs/superpowers/plans/2026-12-04-adaptable-excel-agent.md
  backend/
    requirements.txt
    app/__init__.py
    app/config.py              # Settings from env
    app/schemas.py             # pydantic request/response models
    app/csv_import.py          # parse csv -> { columns, rows }
    app/agent.py               # prompt, tool defs, model call, action parse
    app/main.py                # FastAPI app + routes + CORS
    tests/__init__.py
    tests/test_schemas.py
    tests/test_csv_import.py
    tests/test_agent.py
    tests/test_main.py
  frontend/
    package.json
    tsconfig.json
    tsconfig.node.json
    vite.config.ts
    index.html
    src/main.ts
    src/App.vue
    src/style.css
    src/store.ts               # reactive rows/columns/filters/sort + applyActions
    src/lib/table.ts           # types, sample data, action types
    src/lib/actions.ts         # pure applyActionsToState (tested)
    src/lib/api.ts             # fetch helpers: base URL, health, agent
    src/lib/csv.ts             # importCsv -> { columns, rows }
    src/lib/agent.ts           # assistant-ui transport + action application
    src/components/DataGrid.vue # AdaptTable wrapper (editing feature)
    src/components/ChatPanel.vue# assistant-ui Thread + transport
    src/lib/actions.test.ts    # vitest for applyActionsToState
```

---

### Task 1: Repo scaffold and config

**Files:**
- Create: `.gitignore`, `.env.example`, `.env`, `README.md`, `run.ps1`, `docs/superpowers/plans/2026-12-04-adaptable-excel-agent.md` (this file)

**Interfaces:**
- Produces: `.env` with `LLM_BASE_URL=http://172.168.100.146:4000/v1`, `LLM_MODEL=smbs/LLM-284B-MXFP4`, `LLM_API_KEY=<placeholder>`; `.gitignore` ignoring `.env`, `node_modules`, `__pycache__`, `dist`.

- [ ] **Step 1:** Create `.gitignore` (ignore `.env`, `node_modules/`, `dist/`, `__pycache__/`, `*.pyc`, `.venv/`, `backend/.venv/`).
- [ ] **Step 2:** Create `.env.example` (committed) with the three `LLM_*` keys and empty/placeholder values.
- [ ] **Step 3:** Write `.env` (gitignored) with the real values supplied by the user.
- [ ] **Step 4:** Write `run.ps1` that starts uvicorn in `backend/` (port 8642) and `pnpm dev` in `frontend/` (port 5177) in parallel; write a README stub.
- [ ] **Step 5:** Commit: `git add .gitignore .env.example README.md run.ps1 && git commit -m "chore: scaffold repo, env, run script"` (do NOT add `.env`).

---

### Task 2: Backend settings + schemas

**Files:**
- Create: `backend/requirements.txt`, `backend/app/__init__.py`, `backend/app/config.py`, `backend/app/schemas.py`
- Test: `backend/tests/__init__.py`, `backend/tests/test_schemas.py`

**Interfaces:**
- `app/config.py` → `class Settings` (pydantic) with `llm_base_url`, `llm_model`, `llm_api_key`; `def load_settings() -> Settings` reads from env, defaults as above; also `def allow_origins() -> list[str]`.
- `app/schemas.py` → `class CsvImportResponse(BaseModel): columns: list[str]; rows: list[dict]`; `class AgentRequest(BaseModel): message: str; columns: list[str]; sample_rows: list[dict] = []; total_rows: int = 0`; `class AgentAction(BaseModel): type: str; row_id: str|None = None; column: str|None = None; value: Any = None; direction: str|None = None; row: dict|None = None;` (permissive, alias-friendly) and `class AgentResponse(BaseModel): text: str; actions: list[AgentAction]`.

- [ ] **Step 1:** Add `requirements.txt` (fastapi, uvicorn[standard], httpx, python-multipart, python-dotenv, pydantic; dev: pytest, pytest-asyncio).
- [ ] **Step 2:** Write the failing test for `load_settings` (defaults + env override) and `Settings` validation.
- [ ] **Step 3:** Implement `config.py`.
- [ ] **Step 4:** Run `python -m pytest backend/tests/test_schemas.py -v` — PASS.
- [ ] **Step 5:** Commit: `feat(backend): settings and agent/csv schemas`.

---

### Task 3: Backend CSV import

**Files:**
- Create: `backend/app/csv_import.py`
- Test: `backend/tests/test_csv_import.py`

**Interfaces:**
- `def parse_csv(content: bytes, delim: str, encoding: str, has_header: bool) -> CsvImportResponse` — pure. Uses stdlib `csv` + `codecs`. Decodes bytes with the chosen encoding; reads rows; if `has_header`, first row is column names, else generates `field_1..field_n` (or `col_1..col_n`). Adds an `id` to every row. Trims empty trailing lines. Maps each row to a dict keyed by column with an `"id"` field.
- `def detect_encoding(content: bytes) -> str` — small heuristic (utf-8, gbk, latin-1).

- [ ] **Step 1:** Write failing tests: UTF-8 comma with header; GBK semicolon without header (generates columns); delimiter tab; rows get distinct `id`; a row with fewer/more fields than columns does not crash.
- [ ] **Step 2:** Implement `parse_csv` and `detect_encoding`.
- [ ] **Step 3:** Run `python -m pytest backend/tests/test_csv_import.py -v` — PASS.
- [ ] **Step 4:** Commit: `feat(backend): custom CSV import parser`.

---

### Task 4: Backend agent (prompt, tools, model call, action parse)

**Files:**
- Create: `backend/app/agent.py`
- Test: `backend/tests/test_agent.py`

**Interfaces:**
- `TOOL_DEFS` (list of OpenAI tool schemas for `edit_cell`, `add_row`, `delete_row`, `sort`, `filter`).
- `def build_system_prompt(columns, sample_rows, total_rows) -> str`.
- `def call_model(settings, messages, tools) -> tuple[str|None, list]` — httpx POST `{settings.llm_base_url}/chat/completions`, streams none; returns `(content, tool_calls)` (tool_calls normalized to `{name, args}`). Raises `AgentUnavailable` on network/5xx.
- `def parse_actions(tool_calls, columns) -> list[AgentAction]` — maps tool name → action; drops a call whose `column` is not in `columns`, whose `row_id` is missing where required, or whose args are structurally wrong.
- `def run_agent(settings, request: AgentRequest) -> AgentResponse` — builds messages (system + user), calls model; if `AgentUnavailable` or no tool call, returns `AgentResponse(text=<answer or error>, actions=[])`.

- [ ] **Step 1:** Write failing tests for `build_system_prompt` (mentions available columns/actions), `parse_actions` (valid edit/sort; drops unknown column; drops missing row_id; blocks a column not in `columns`).
- [ ] **Step 2:** Implement `build_system_prompt`, `TOOL_DEFS`, `parse_actions`; add `call_model` with httpx.
- [ ] **Step 3:** Run `python -m pytest backend/tests/test_agent.py -v` — PASS.
- [ ] **Step 4:** Commit: `feat(backend): agent prompt, tool defs, model call, action validation`.

---

### Task 5: Backend FastAPI app + routes

**Files:**
- Create: `backend/app/main.py`
- Test: `backend/tests/test_main.py`

**Interfaces:**
- FastAPI app at `app/main.py`. `CORSMiddleware` with `allow_origins(settings)` for the Vite origin. Routes:
  - `GET /api/health` → `{"ok": true, "model": settings.llm_model}`.
  - `POST /api/csv/import` — multipart `file: UploadFile`, form fields `delimiter`, `encoding`, `has_header: bool`; returns `CsvImportResponse`.
  - `POST /api/agent` — JSON `AgentRequest`; returns `AgentResponse`.

- [ ] **Step 1:** Write failing tests using `TestClient`: `/api/health` returns ok; `/api/csv/import` with a UTF-8 CSV file returns columns+rows; `/api/agent` with monkeypatched `run_agent` returns the body and never 500s when `run_agent` returns empty actions.
- [ ] **Step 2:** Implement `main.py`.
- [ ] **Step 3:** Run `python -m pytest backend/tests -v` — all PASS.
- [ ] **Step 4:** Commit: `feat(backend): FastAPI app with csv import and agent routes`.

---

### Task 6: Frontend scaffold (Vite + Vue + TS)

**Files:**
- Create: `frontend/package.json`, `frontend/tsconfig.json`, `frontend/tsconfig.node.json`, `frontend/vite.config.ts`, `frontend/index.html`, `frontend/src/main.ts`, `frontend/src/style.css`

**Interfaces:**
- `package.json` deps: `vue`, `@adapttable/vue-unstyled`, `@assistant-ui/vue`, plus dev `vite`, `@vitejs/plugin-vue`, `typescript`, `vitest`, `@vue/test-utils` (if needed). Scripts: `dev`, `build`, `preview`, `test`.
- `vite.config.ts`: `server.port = 5177`, `server.proxy['/api'] = { target: 'http://127.0.0.1:8642', changeOrigin: true }`.

- [ ] **Step 1:** Create `package.json` and `vite.config.ts` with the port + proxy; `index.html` mounts `#app`.
- [ ] **Step 2:** Create `main.ts` that mounts `App.vue`; `style.css` with a basic layout (flex row: table area + chat panel).
- [ ] **Step 3:** Install deps: `pnpm install` in `frontend/`. Verify `pnpm build` runs without error (may be a stub resolve failure until components exist — keep `App.vue` minimal here).
- [ ] **Step 4:** Commit: `feat(frontend): vite + vue + ts scaffold with port and /api proxy`. (Add `App.vue` minimal in the next task.)

---

### Task 7: Frontend table types, store, pure action applicator

**Files:**
- Create: `frontend/src/lib/table.ts`, `frontend/src/store.ts`, `frontend/src/lib/actions.ts`
- Test: `frontend/src/lib/actions.test.ts`

**Interfaces:**
- `table.ts`: `export type Row = Record<string, unknown> & { id: string }`; `export type Column = { key: string; title: string; type?: "text" | "number" | "date" }`; `export type AgentAction = { type: "edit_cell"|"add_row"|"delete_row"|"sort"|"filter"; rowId?: string; column?: string; value?: unknown; direction?: "asc"|"desc"; row?: Record<string,unknown> }`; `SAMPLE_COLUMNS`; `SAMPLE_ROWS`.
- `actions.ts`: `export function applyActionsToState(state: { allRows: Row[]; filters: {column:string;value:unknown}[]; sort: {column:string;direction:"asc"|"desc"}|null }, actions: AgentAction[]): { applied: number; skipped: number }` — pure. edit_cell mutates matching row; add_row pushes; delete_row removes by id; sort sets `sort`; filter upserts `filters`. Returns counts. Never throws on unknown rowId/column (counts as skipped).
- `store.ts`: `reactive` holdings `columns`, `allRows`, `filters`, `sort`; `const visRows = computed(...)` applying filter+sort; `function replaceData(columns, rows)`; `function applyActions(actions): {applied,skipped}` calling `applyActionsToState`; `function editCellByHost(rowId, column, value)` used by the grid's editing callback.

- [ ] **Step 1:** Write failing vitest for `applyActionsToState`: edit_cell changes a value; add_row grows; delete_row removes; sort reorders; filter subsets; an unknown rowId/column is skipped and counted; the array is not mutated when actions target nothing.
- [ ] **Step 2:** Implement `table.ts`, `actions.ts`, `store.ts`.
- [ ] **Step 3:** Run `pnpm --dir frontend test` (or `npx vitest run`) — PASS.
- [ ] **Step 4:** Commit: `feat(frontend): table types, reactive store, and pure action applicator`.

---

### Task 8: Frontend API/CSV/agent libs

**Files:**
- Create: `frontend/src/lib/api.ts`, `frontend/src/lib/csv.ts`, `frontend/src/lib/agent.ts`

**Interfaces:**
- `api.ts`: `const BASE = "/api"`; `async function health()`; `async function postAgent(payload: AgentRequest): Promise<{ text: string; actions: AgentAction[] }>`.
- `csv.ts`: `async function importCsv(file: File, opts: { delimiter: string; encoding: string; has_header: boolean }): Promise<{ columns: string[]; rows: Row[] }>` — builds FormData (`file`, `delimiter`, `encoding`, `has_header`) and POST `/api/csv/import`.
- `agent.ts`: `export function buildAgentRequest(store): AgentRequest` (message + columns + sample of allRows + total); `export async function sendAgentMessage(message): Promise<{ text: string; actions: AgentAction[] }>`.

- [ ] **Step 1:** Implement the three modules (no network test for MVP; types are the contract).
- [ ] **Step 2:** Commit: `feat(frontend): api, csv import and agent client libs`.

---

### Task 9: Frontend DataGrid (AdaptTable)

**Files:**
- Create: `frontend/src/components/DataGrid.vue`

**Interfaces:**
- Uses `@adapttable/vue-unstyled` `DataTable`, the `editing`/`editingFamily` feature from `@adapttable/vue-unstyled/editing`, and `filters` for column filters. Props: `columns`, `rows` (visRows), callbacks. On a committed cell edit, calls `store.editCellByHost(rowId, column, value)`. Renders a "Import CSV" control (file input + delimiter/encoding/header selectors) that calls `importCsv`. After import, calls `store.replaceData`.
- Column definitions derive from `columns` with `key`/`title`; row key is `(r) => r.id`.

- [ ] **Step 1:** Consult `@adapttable/vue-unstyled` + `/editing` docs to confirm the exact component/feature props (verify during execution, e.g. the `<DataTable>` `features` array and the `editing` factory signature), then implement `DataGrid.vue`.
- [ ] **Step 2:** Wire the import control and the host edit callback.
- [ ] **Step 3:** Commit: `feat(frontend): AdaptTable grid with editing and CSV import`.

---

### Task 10: Frontend ChatPanel (assistant-ui)

**Files:**
- Create: `frontend/src/components/ChatPanel.vue`

**Interfaces:**
- Uses `@assistant-ui/vue`: the provider and `<Thread>` component, plus a custom runtime/transport that POSTs to `/api/agent` (via `sendAgentMessage`) and applies returned `actions` through `store.applyActions`. The panel shows the assistant text and streams/returns the reply. Renders the message list + composer.

- [ ] **Step 1:** Consult `@assistant-ui/vue` docs (provider + custom transport / runtime) to confirm the exact API, then implement a transport whose `run` posts to `/api/agent`, applies actions, and returns the assistant text to the UI.
- [ ] **Step 2:** Wire `<Thread>` and the runtime in `ChatPanel.vue`, passing the applied action summary back into the thread as needed.
- [ ] **Step 3:** Commit: `feat(frontend): assistant-ui chat panel wired to the agent backend`.

---

### Task 11: Frontend App layout + integration

**Files:**
- Create/modify: `frontend/src/App.vue`

**Interfaces:**
- Layout: a top toolbar (title + Import CSV triggers from DataGrid) and a flex row: left `DataGrid` (flex: 1) and right `ChatPanel` (fixed width ~380px). Both read the shared store.

- [ ] **Step 1:** Compose `<DataGrid>` and `<ChatPanel>` in `App.vue` with the flex layout.
- [ ] **Step 2:** Ensure `pnpm build` passes; run `pnpm --dir frontend dev` and confirm the grid renders the sample data.
- [ ] **Step 3:** Commit: `feat(frontend): app layout composing grid and chat from the shared store`.

---

### Task 12: Integration, run script, README, end-to-end verification

**Files:**
- Modify: `run.ps1`, `README.md`

**Interfaces:**
- `run.ps1` starts uvicorn (`backend`) on 8642 and Vite on 5177.

- [ ] **Step 1:** Write `run.ps1` to launch both dev servers (two jobs, `pnpm dev` and `uvicorn app.main:app --host 127.0.0.1 --port 8642`).
- [ ] **Step 2:** Finalize `README.md`: setup, `.env`, ports, how to import a CSV, how to talk to the agent.
- [ ] **Step 3:** End-to-end manual check: start both, open `http://127.0.0.1:5177`, import a small CSV, ask the agent to "把第 2 行 name 改成 Ada" — confirm the cell updates and the chat shows a reply. Confirm `/api/health` reaches the model.
- [ ] **Step 4:** Commit: `chore: integration run script, README, end-to-end verification`.

---

## Self-Review

- **Spec coverage:** Goals covered — grid (Task 9), assistant-ui chat (Task 10), agent edits (Task 4 + 7), custom CSV import (Task 3 + 6/9), FastAPI backend (Task 5), local model (Task 4). Non-goals respected — no auth/DB/approvals.
- **Review Focus:** Unknown rowId/column → skipped+counted (Task 7). Model unreachable/no tool → text+empty actions (Task 4). Non-UTF8/non-comma CSV → honoured (Task 3). Invalid column → dropped (Task 4). Edit after sort → addressed by rowId (Task 7), plus Task 7 test.
- **Type consistency:** `AgentAction` name/fields used in `actions.ts`, `agent.ts`, `api.ts` and backend `schemas.py` are aligned (rowId/column/value/direction/row). `applyActionsToState` signature matches store usage.
- **Proportion:** Plan stays at signature/test level; the two libraries' exact component props are left to live verification (Tasks 9/10) because their surface varies by version.
