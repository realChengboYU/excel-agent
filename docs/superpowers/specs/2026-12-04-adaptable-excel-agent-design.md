# AdaptTable + assistant-ui + FastAPI — Excel-style Agent MVP

Date: 2026-12-04

## Intent and why

A minimal full-stack application where a user edits tabular data in an
Excel-style grid on the left and talks to an AI agent in an assistant-ui
chat panel on the right. The agent can answer questions about the data and
perform operations on it (edit cells, add/delete rows, filter/sort) just by
being asked. Data can be loaded from a custom-style CSV. Backend is FastAPI.

Why this shape: the two UI libraries and the backend each solve one half of
the product cleanly — AdaptTable gives the grid + host-owned editing,
assistant-ui gives the chat look, FastAPI gives real CSV parsing and the
agent brain.

## Goals

- Left pane: an editable, Excel-style data grid (AdaptTable Vue).
- Right pane: an AI chat panel styled with assistant-ui (`@assistant-ui/vue`).
- The agent modifies the table by talking — applies edits/adds/deletes/filters
  to the live grid.
- Import a custom-style CSV: user picks delimiter, encoding and whether row 1
  is a header; FastAPI parses and returns columns + rows.
- FastAPI backend (Python) serves the API and runs the agent.
- The agent is powered by a locally-deployed, OpenAI-compatible model
  (vLLM/LiteLLM proxy).
- Runs out of the box with the supplied model config; minimal, demoable.

## Non-goals / anti-goals

- No user auth, no accounts, no multi-user isolation.
- No DB persistence in the MVP — data lives in the browser; CSV is the
  persistence/storage story.
- No AdaptTable governed-executor/approval/staging session in the MVP. The
  agent's returned actions are applied directly to the frontend rows array.
  (Approvals and revision checks are a later, non-MVP hardening.)
- No real-time collaboration.
- Not production-hardened: no secret rotation, minimal CORS, single dev
  process each for front and backend.

## Constraints

- Frontend: Vue 3 + Vite + TypeScript.
- Grid: `@adapttable/vue-unstyled` (native controls, fewest deps; easy to swap
  to Element Plus later).
- Chat: `@assistant-ui/vue`.
- Backend: FastAPI + uvicorn, `httpx` for the model call, `python-multipart`
  for CSV upload, stdlib `csv`/`codecs` for parsing.
- Model endpoint (OpenAI-compatible) and tool calling driven by the model.
- Local toolchain available: Node 24, pnpm 11, Python 3.13, uv 0.11.

## Approaches considered

1. **AdaptTable's own governed AI session + its assistant widget.** Most
   faithful to AdaptTable's approval/revision machinery, but it renders its
   own chat UI, which conflicts with the assistant-ui look, and the
   twin-runtime bridge is heavy for an MVP. Rejected for now.
2. **assistant-ui chat + FastAPI agent returning structured actions, applied
   by the frontend.** The chat panel is assistant-ui; the backend parses CSV
   and runs the model; the model returns text + a list of actions that the
   frontend applies straight to the `rows` array. Chosen — simplest path that
   meets every stated requirement.
3. **Server-authoritative data (FastAPI owns the data).** More "full-stack,"
   but requires CRUD and state-sync that an MVP doesn't need. Deferred.

Chosen: **approach 2.** Tradeoff accepted: no AdaptTable approval/staging in
the MVP; data stays in the browser; the backend's job is CSV parsing + agent
reasoning.

## Architecture

Vue 3 + Vite
 - Left : <DataGrid>  (AdaptTable, inline editing)      owns `rows`
 - Right: <ChatPanel> (assistant-ui Vue <Thread>)       conversation
 - /api/*  ->  FastAPI (127.0.0.1:8000)
      POST /api/csv/import            parse CSV (delimiter/encoding/header)
                                        -> { columns, rows }
      POST /api/agent                 message + table context ->
                                        OpenAI-compatible model call (vLLM)
                                        -> { text, actions }
      GET  /api/health                ok / model reachable

### Frontend

- `src/lib/csv.ts` — `importCsv(file, opts)` -> POST `/api/csv/import` -> sets
  columns and rows into the grid state.
- `src/lib/agent.ts` — the assistant-ui transport. Sends the user message plus
  a capped snapshot of the table (columns + rows, truncated for payload size)
  to `/api/agent`; parses `{ text, actions }`; applies each action to the
  `rows` array and returns the assistant reply text.
- `src/lib/table.ts` — row/column types, a small sample dataset, and the
  action types (`edit_cell`, `add_row`, `delete_row`, `filter`, `sort`).
- `src/store` — a small reactive store (Pinia or a plain `reactive`) holding
  `columns` and `rows`.

Action application is deterministic: cells are addressed by `rowId` + column
key; add/delete by `rowId`; filter/sort mutate the displayed rows. The grid
re-renders from the reactive `rows`, so an edit is visible immediately.

### Backend (FastAPI, `backend/`)

- `app/config.py` — reads `LLM_BASE_URL`, `LLM_MODEL`, `LLM_API_KEY` from env
  / `.env` (via `python-dotenv`).
- `app/schemas.py` — pydantic models for the import request and the agent
  request/response (`{ text, actions }`).
- `app/csv_import.py` — parse an uploaded file with a chosen encoding and
  delimiter, detect a header row, return columns + rows.
- `app/agent.py` — the core: build a system prompt describing the table
  (columns, types, sample rows, available actions), define tool/action schema,
  call the OpenAI-compatible `/chat/completions` endpoint, parse the
  completion into `{ text, actions }`, and validate each action against the
  actual columns before returning it. If the model is unreachable or returns
  no callable action, fall back to a plain text answer.
- `app/main.py` — FastAPI app, CORS for the dev frontend origin, the routes
  above.

### Agent action contract

{ "text": "...", "actions": [ { "type": "edit_cell", "rowId": "...",
  "column": "name", "value": "Ada" } ] }

Supported (MVP): `edit_cell`, `add_row`, `delete_row`, `filter` (set a column
value), `sort` (by column + direction). Question-only turns return `text`
with `actions: []`.

## What's left to the builder

- Exact assistant-ui Vue runtime wiring (the `@assistant-ui/vue` provider +
  custom transport) — verify the current Vue API during implementation.
- Exact AdaptTable `@adapttable/vue-unstyled` data/editing feature wiring.
- Column type inference (number/date/text) from CSV for nicer editors.
- Payload cap for the agent snapshot; decide on the sample/truncation rule.
- Sample dataset contents and UI polish (layout, resize, dark/light).

## Owned decisions (made here, can be challenged)

- Frontend owns the data; agent actions are applied client-side.
- `@adapttable/vue-unstyled` over a styled kit for the MVP.
- Model endpoint configured through `.env`; API key never committed.
- Both dev servers run via a single `run` script / README instructions.
- Agent uses only the actions in the contract (no free-form table writes).
