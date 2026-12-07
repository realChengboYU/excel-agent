# Excel-Style Editor for Excel Agent — Design

Date: 2026-12-04

## Intent and why

The existing **Excel Agent MVP** (React 19 + Vite + TS + Tailwind; `@adapttable/unstyled`
grid; `@assistant-ui/react` chat; FastAPI + LangGraph backend with a vLLM model) lets a
user edit a single tabular grid and ask an AI agent to edit/sort/filter it, and import a
custom-style CSV.

The user wants the grid upgraded into a **full Excel-style editor** while keeping the AI
agent, now **multi-sheet aware**. The grid must support Excel-style editing & selection,
formulas with dependency recalculation, formatting, data operations, worksheet management,
and file import/export with a cross-validation report.

Why this shape: the interaction/format inventory the user listed (formula + dependency
recalc, multi-sheet, number formats, cell styles, drag-fill, context menu, autofilter,
find/replace, undo/redo, row/col sizing, xlsx/xlsb/xls import) is the domain of a **real
spreadsheet engine**, not a data grid. AdaptTable (`@adapttable/unstyled`) is a capable
data grid (editing, selection, cell-navigation, context-menu, resizable columns, filters,
multi-sort, find-in-table, export, cell-span, bulk-actions) but has **no** formula engine,
no worksheet/workbook concept, no cell-level number formats / rich cell styling, no drag-fill
handle, and no whole-workbook XLSX IO. So the grid is replaced with a spreadsheet engine and
the agent is re-pointed at it.

## Chosen approach

**Replace AddressTable with Univer, keep the AI agent (multi-sheet, A1 addressing), and add
SheetJS for file IO + a cross-validation report.**

Per the user's decisions:
- **Approach:** A — switch to the **Univer** spreadsheet engine (`@univerjs/presets` +
  `@univerjs/preset-sheets-core`, ~1.6.x). It natively provides: multiple sheets
  (new/rename/copy/delete/switch), formula + dependency recalculation, cell styles and
  number formats, row/column sizing, drag-fill, right-click context menu, copy/cut/paste,
  undo/redo, find/replace, sort, autofilter, merge cells — i.e. nearly the whole requested
  inventory, driven through its **Facade API** (`univerAPI`).
- **AI agent:** keep the right chat panel + LangGraph backend, and make it **multi-sheet
  aware**, addressing cells by **sheet + A1** (e.g. `edit_cell(sheet="Sheet1", cell="B3")`).
- **Cross-validation report:** compare **file-parsed data vs in-app/model data** after an
  import — list column-name, row-count and per-cell mismatches.

## Goals

1. **Excel-style editing & selection.** Direct input, double-click and F2 edit, formula-bar
   edit, Enter/Tab navigation, multi-select ranges, whole-row/whole-column and select-all,
   right-click menu, drag-fill.
2. **Formulas & formatting.** Common formulas (SUM/AVERAGE/COUNT/MIN/MAX/IF/ROUND/… plus
   basic arithmetic and cross-cell references) with **automatic dependency recalculation**;
   basic text styles (bold/italic/underline, font color/fill), alignment, wrap text, number
   formats, and row-height / column-width adjustment.
3. **Data operations.** Copy / cut / paste, undo / redo, find & replace, sort, autofilter,
   clear contents, auto-fit row height / column width.
4. **Worksheet management.** Multiple sheets; new / rename / copy / delete / switch.
5. **Import / export / validation.** Import `xlsx` / `xlsm` / `xlsb` / `xls`; export the
   whole workbook as `xlsx`; export the current worksheet as `csv`; after an import, generate
   a cross-validation report (file data vs in-app data).

## Non-goals / anti-goals

- No server-side persistence — data lives in the browser; file import/export is the
  storage story. (Existing CSV-import backend route is kept for its encoding/delimiter
  handling; XLSX-family files are parsed client-side with SheetJS.)
- No auth, accounts, multi-user isolation, or real-time collaboration.
- No "Excel-complete" formula set — only common formulas (list above). Unsupported formula
  names are left as literal/showing an error like Excel does; they must not crash.
- The AI agent may read and change the workbook through the declared tool contract only
  (no free-form writes, no style mutations).
- The cell-formatting the agent can request is out of scope for the agent; formatting is a
  user-only concern.

## Constraints

- Frontend: React 19 + Vite + TypeScript (existing project, pnpm, Tailwind v4).
- Spreadsheet engine: `@univerjs/presets` + `@univerjs/preset-sheets-core` (latest ~1.6.x),
  locale `zh-CN`. Use the **Facade API** (`univerAPI`) as the public surface.
- File IO: `xlsx` (SheetJS Community Edition, ~0.20.x) — reads xlsx/xlsm/xlsb/xls, writes
  xlsx/xlsm/xlsb/xls/csv. Univer's own import/export page requires a conversion backend, so
  file IO is done with SheetJS and mapped into/out of Univer via an adapter; do **not** add a
  conversion backend.
- Backend: FastAPI + LangGraph (unchanged server). Agent tool contract is updated for
  multi-sheet + A1 addressing; model endpoint unchanged (`LLM_*` env).
- Node 24 / pnpm 11 available in the repo (frontend already installed).
- Existing frontend tests use vitest + @testing-library/react; keep this for the new pure logic.

## Architecture

```
Browser (React 19 + Vite)
  ├─ <ExcelWorkbook>  (Univer preset-sheets-core in a container; exposes univer/univerAPI)
  │     ● owns the interactive grid (edit/select/formulas/format/multi-sheet/undo/etc.)
  │     ● syncs a lightweight WorkbookModel (cells + formulas + sheet names) on change
  ├─ <Toolbar>        import xlsx/xlsm/xlsb/xls (+CSV) · export xlsx · export csv ·
  │                    find/replace · undo/redo · auto-fit · sheet ops (via Univer UI + API)
  ├─ <ValidationReport>  the cross-validation report modal (file vs model)
  ├─ <ChatPanel>      assistant-ui chat (unchanged transport), agent actions applied to the
  │                    WorkbookModel then pushed to Univer
  └─ lib/
       workbookAdapter.ts  SheetJS <-> Univer <-> WorkbookModel mapping (pure)
       workbookModel.ts    types + pure action applicator (agent actions, A1 addressing)
       fileIo.ts           import(file) -> {workbook, report}; exportXlsx(workbook); exportCsv(sheet)
       agent.ts            build sheets+sample snapshot for the model; normalize backend actions
/api/*  ->  FastAPI (unchanged host/port, routes kept) + LangGraph agent (tool contract updated)
```

### Frontend data model

`WorkbookModel` is the single source of truth for the **agent, export, and validation**
(Univer is the interactive view; the two stay in sync).

```ts
// cells: value, or { f: string; v: unknown } for a formula; c? holds a style hint for export
type Cell = { f?: string; v: unknown; c?: { bold?: boolean; numFmt?: string } };
type SheetModel = { name: string; rows: Cell[][] };           // 0-indexed
type WorkbookModel = { sheets: SheetModel[]; activeSheet: number };
```

Agent addressing is **A1**: `{ sheet: number|string; cell: string; value: unknown }`, where
`cell` is e.g. `"B3"`. A pure `applyAgentActions(model, actions)` returns applied/skipped
counts and never throws on an unknown sheet/cell (mirrors the existing `actions.ts` pattern
and tests).

### Agent contract (updated for multi-sheet + A1)

Tools, all addressed by sheet (id or name) and A1 cell/range:

- `edit_cell(sheet, cell, value)` — set one cell.
- `add_row(sheet, at, values)` — insert a row after `at` (A1 row number).
- `delete_row(sheet, row)` — delete row `row`.
- `sort_range(sheet, range, column, direction)` — sort a range by a column (A1).
- `filter(sheet, range, column, value)` — filter rows in a range to a value.

Request `AgentRequest` gains `sheets: [{ name, header: string[], sample_rows: Cell[][],
  total_rows }]` (capped). Backend validates `sheet` exists and `cell` is a valid A1 ref and
the `column`/range is sane. Response `{ text, actions }` as before; frontend normalizes
to camelCase and applies via `applyAgentActions`.

### File IO and the cross-validation report

- **Import:** `fileIo.import(file)` uses SheetJS to parse into a `Workbook` (sheets, cell
  values, formulas `cell.f`, merged cells, column widths, number formats, row heights). The
  SheetJS-parsed data is retained as `importedSource`. An adapter `applyWorkbook(workbook)`
  builds the Univer workbook (sheets, cell values/formulas, basic styles, merges, col widths)
  and sets the `WorkbookModel`.
- **Cross-validation report** (`buildValidationReport(importedSource, model)`): compares the
  SheetJS-parsed sheet names, per-sheet row/column dimensions, and each cell's value & formula
  against the `WorkbookModel` after load; returns `{ sheetNamesMatch, perSheet: [{ name, rows,
  mismatches: { cell, expected, actual } }] }`. The report is shown in a modal; it must
  faithfully report any loss in the Univer round-trip.

- **Export whole workbook → xlsx:** `exportXlsx` reads the `WorkbookModel` (values + formulas
  + style hints) → SheetJS `Workbook` → `XLSX.writeFile`.
- **Export current sheet → csv:** `exportCsv` reads the active sheet model → a `.csv` string →
  download. (Detailed CSV options such as delimiter/encoding are out of scope; UTF-8, comma.)

### CSV import (existing)

Kept: the existing `POST /api/csv/import` path and its delimiter/encoding/header controls.
On success the parsed `{ columns, rows }` is converted into a single-sheet `WorkbookModel`
(header row + data rows) and the Univer workbook is rebuilt.

## How it gets made (my calls)

- **IO via SheetJS, not Univer's backend conversion.** Univer's documented import/export API
  needs a conversion backend; SheetJS reads/writes all required formats in-browser and gives
  us the parsed data for the validation report. This is the deterministic, testable path.
- **A lightweight `WorkbookModel` mirror** is kept in sync with Univer on load and on user
  edits. This keeps the agent action applicator and the export/validation logic pure functions
  (unit-testable with vitest) instead of coupling them to Univer internals.
- **Exact Univer Facade API names** (e.g. `univerAPI.createWorkbook`, get/set cell values,
  sheets add/rename/delete, subscribe to edits) are to be confirmed against the installed
  `@univerjs/presets` version during implementation — the package surface varies by minor
  release. A verification task will pin them before the dependent tasks are built.

## What's left to the builder

- Exact Univer Facade API method names/signatures and the change-event subscription API
  (verify against `@univerjs/presets@~1.6` before wiring; adjust `workbookAdapter`/sync
  accordingly).
- Whether the latest `@univerjs/preset-sheets-core` ships an auto-fit row/column action and a
  fill handle; if not, implement auto-fit by measuring, and confirm drag-fill is present.
- Tailwind vs Univer's own CSS container interaction (Univer brings its own chrome; keep the
  existing app-shell layout, let Univer fill a flex region).
- Whether to keep the existing AdaptTable `DataGrid` file or remove it entirely (removed —
  replaced by the Univer component; the old `store.tsx`/`actions.ts` row/column model is
  replaced by the new sheet model).
- The agent snapshot cap and sample rule (e.g. first N rows per sheet, total cell budget).

## Owned decisions (made here, can be challenged)

- Grid: Univer replaces AdaptTable; AdaptTable is removed from the frontend.
- Agent addresses cells by **sheet + A1**, not rowId + column key; backend tool contract is
  updated accordingly (multi-sheet aware).
- Cell formatting is user-only; the agent does not change styles.
- File IO is Client-side SheetJS; no conversion backend.
- Data stays in the browser; export is the persistence story.
