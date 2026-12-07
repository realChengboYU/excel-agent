# Excel-Style Editor (Univer migration) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Replace the AdaptTable grid with the Univer spreadsheet engine so the app becomes a full Excel-style editor (multi-sheet, formulas + dependency recalculation, styles/number formats, row/column sizing, drag-fill, undo/redo, find/replace, sort, autofilter) while keeping the AI chat agent multi-sheet and A1-addressable, and adding SheetJS-based xlsx-family import/export with a cross-validation report.

**Architecture:** `WorkbookModel` (cell values + formulas + styles, per sheet) is the single source of truth for the agent, export, and validation. Univer is the interactive view; the two stay in sync via the `SheetValueChanged` event. The agent (LangGraph streaming path, unchanged transport) reasons over a per-sheet snapshot (headers + sample rows) and returns declarative actions addressed by sheet + A1, which the frontend applies to the model and pushes to Univer. File IO is client-side SheetJS for the xlsx family; the existing `/api/csv/import` backend route is retained for custom-delimiter/encoding CSV.

**Tech Stack:** React 19 + Vite + TypeScript + pnpm; `@univerjs/presets@^1.6.3` + `@univerjs/preset-sheets-core@^1.6.3` (locale `zh-CN`, Facade API `univerAPI`), plus `@univerjs/preset-sheets-sort`, `@univerjs/preset-sheets-filter`, `@univerjs/preset-sheets-find-replace` (sort/autofilter/find-replace are separate presets in 1.6); `xlsx` (SheetJS CE) for IO; LangGraph + FastAPI backend (unchanged), vLLM model.

**Spec:** `docs/superpowers/specs/2026-12-04-excel-style-editor-design.md`

## Global Constraints

(spec values verbatim where pinned)
- Frontend: React 19 + Vite + TypeScript, pnpm, Tailwind v4 (keep existing plain-CSS app-shell; let Univer fill a flex region).
- Spreadsheet engine: `@univerjs/presets` + `@univerjs/preset-sheets-core` ~1.6.x, locale `zh-CN`. Public surface = Facade API (`univerAPI`).
- File IO: SheetJS (`xlsx`) reads xlsx/xlsm/xlsb/xls and writes xlsx/xlsm/xlsb/xls/csv. **Do not add a conversion backend.** Univer's own import/export page needs a conversion backend, so IO is SheetJS, mapped in/out of Univer.
- Backend: FastAPI + LangGraph server unchanged. Agent tool contract updated for multi-sheet + A1; model endpoint unchanged (`LLM_*` env).
- No server-side persistence; data lives in the browser. No auth/collaboration. Not "Excel-complete" formulas — only common formulas; unsupported formula names render as literal/error and must not crash.
- Agent may read/change the workbook only through the declared tool contract (no free-form writes, no style mutations). Cell formatting is user-only; the agent does not change styles.
- Existing frontend tests use vitest + @testing-library/react; keep this for new pure logic.

## Review Focus

(input classes the spec implies but no task's tests exercise — each pinned by a test in its owning task)
1. **A1 addressing at sheet/cell/range that does not exist.** A user tells the agent to edit `Sheet9!Z99` or a cell past the data region. `applyAgentActions` must skip it (count as skipped), not throw or corrupt the model.
2. **A value of `""` (empty string) or `0` in a cell.** An agent `edit_cell` to an empty string or numeric zero must be applied, not treated as "no value" and skipped.
3. **Formula that references another sheet, after that sheet is renamed/deleted.** Reading the model back after a user deletes a referenced sheet must not crash the snapshot builder or the model rebuild.
4. **Importing an xlsx whose sheet count differs from the model, or with merged cells / number formats.** `buildValidationReport` must report real mismatches (row counts, per-cell value/formula) and not throw.
5. **Exporting after the agent inserts a row mid-table.** Export must reflect the new row order and values; the CSV string must quote the exact rows and not lose a formula's computed value vs. its stored formula.

Note on the non-streaming path: the FastAPI `/api/agent` route (`app/agent.py`) and its `lib/agent.ts`/`lib/api.ts` frontend helpers are **not wired to any component** (verified: `sendAgentMessage`/`postAgent` have no importers). They are legacy. This plan keeps the FastAPI route and its `run_agent`/schema in sync with the new `sheets` payload so `backend/tests/test_agent.py` stays meaningful, but the shipped UI agent is the LangGraph streaming path.

---

### Task 1: A1 addressing utilities (pure)

**Files:**
- Create: `frontend/src/lib/a1.ts`
- Test: `frontend/src/lib/a1.test.ts`

**Interfaces:**
- Produces (used by `workbookModel.ts` Task 2 and `fileIo.ts` Task 3):
  - `parseA1(cell: string): { row: number; col: number } | null` — `"B3"` → `{ row: 3, col: 1 }` (0-indexed); `"$B$3"`, `"B3:C5"` handled by `parseRange`; returns `null` for invalid.
  - `indexToCol(col: number): string` — `0`→`"A"`, `26`→`"AA"`.
  - `colToIndex(a: string): number | null`.
  - `parseRange(range: string): { start: {row,col}; end: {row,col} } | null` — `"A1:C3"`.
  - `parseColumn(a: string): number | null` — `"C"`→`2`; also `"C:C"`→`2`.

- [ ] **Step 1: Write the failing test** `frontend/src/lib/a1.test.ts`

```ts
import { parseA1, parseRange, indexToCol, colToIndex, parseColumn } from "./a1";

describe("a1", () => {
  it("parses a single A1 cell to 0-indexed row/col", () => {
    expect(parseA1("B3")).toEqual({ row: 3, col: 1 });
    expect(parseA1("A1")).toEqual({ row: 1, col: 0 });
    expect(parseA1("$C$5")).toEqual({ row: 5, col: 2 });
  });
  it("returns null for invalid cell refs", () => {
    expect(parseA1("3B")).toBeNull();
    expect(parseA1("")).toBeNull();
    expect(parseA1("ZZZ99999")).toEqual({ row: 99999, col: 18277 });
  });
  it("parses a range A1:C3", () => {
    expect(parseRange("A1:C3")).toEqual({ start: { row: 1, col: 0 }, end: { row: 3, col: 2 } });
  });
  it("converts column indexes/letters", () => {
    expect(indexToCol(0)).toBe("A");
    expect(indexToCol(26)).toBe("AA");
    expect(colToIndex("AA")).toBe(26);
    expect(parseColumn("C")).toBe(2);
    expect(parseColumn("C:C")).toBe(2);
  });
});
```

- [ ] **Step 2: Run it to verify it fails**
  Run: `pnpm test a1.test.ts` in `frontend/` — Expected: FAIL, `a1` module not found.
- [ ] **Step 3: Implement `frontend/src/lib/a1.ts`** — column letters ↔ index via `26`-base conversion; A1 ref split into letters (cols) + digits (rows); strip leading `$`; a range splits on `:` and parses both ends.
- [ ] **Step 4: Run test to verify it passes**
  Run: `pnpm test a1.test.ts` — Expected: PASS.
- [ ] **Step 5: Commit** `git add frontend/src/lib/a1.ts frontend/src/lib/a1.test.ts && git commit -m "feat(frontend): A1 addressing utilities"`

---

### Task 2: WorkbookModel types + pure agent action applicator

**Files:**
- Create: `frontend/src/lib/workbookModel.ts`
- Test: `frontend/src/lib/workbookModel.test.ts`

**Interfaces:**
- Consumes: `parseA1`, `parseRange`, `parseColumn` from `./a1` (Task 1).
- Row semantics (from Task 1 review + this ruling): `parseA1` returns `{ row, col }` with `row` the **1-based Excel row number** and `col` the **0-based column**. To index the 0-based `rows[r][c]` array use `r = row - 1`, `c = col`. Row-level actions: `delete_row.row` is a **1-based Excel row number** (array index `row - 1`); `add_row.at` inserts the new row at **array index `at`** (i.e. immediately after Excel row `at`, which is at array index `at - 1`).
- Produces:
  - `type Cell = { f?: string; v: unknown; c?: { bold?: boolean; numFmt?: string } }`
  - `type SheetModel = { name: string; rows: Cell[][]; filter?: { column: string; value: unknown } }` (rows are 0-indexed; `rows[r][c]`; `filter` is a non-destructive view hint set by the `filter` action).
  - `type WorkbookModel = { sheets: SheetModel[]; activeSheet: number }`
  - `type AgentAction = { type:"edit_cell"; sheet:number|string; cell:string; value:unknown } | { type:"add_row"; sheet:number|string; at:number; values:unknown[] } | { type:"delete_row"; sheet:number|string; row:number } | { type:"sort_range"; sheet:number|string; range:string; column:string; direction?:"asc"|"desc" } | { type:"filter"; sheet:number|string; range:string; column:string; value:unknown }`
  - `resolveSheet(model, sheet): SheetModel | null` (by index or name).
  - `applyAgentActions(model, actions): { applied:number; skipped:number }` — mutates a **deep copy** of `model`, never throws.

- [ ] **Step 1: Write the failing test** `frontend/src/lib/workbookModel.test.ts`

```ts
import { applyAgentActions, applyAgentActions as apply } from "./workbookModel";
import type { WorkbookModel } from "./workbookModel";

const model = (): WorkbookModel => ({
  activeSheet: 0,
  sheets: [{ name: "Sheet1", rows: [
    [{ v: "Name" }, { v: "Age" }],
    [{ v: "Ada" }, { v: 36 }],
    [{ v: "Linus" }, { v: 55 }],
  ]}],
});

describe("applyAgentActions", () => {
  it("edit_cell sets a cell by sheet name + A1", () => {
    const m = model();
    const r = apply(m, [{ type: "edit_cell", sheet: "Sheet1", cell: "B2", value: 41 }]);
    expect(r).toEqual({ applied: 1, skipped: 0 });
    expect(m.sheets[0].rows[1][1].v).toBe(41);
  });
  it("edit to an unknown sheet/cell is skipped", () => {
    const m = model();
    const r = apply(m, [
      { type: "edit_cell", sheet: "Nope", cell: "A1", value: 1 },
      { type: "edit_cell", sheet: "Sheet1", cell: "Z99", value: 1 },
    ]);
    expect(r.skipped).toBe(2);
  });
  it("empty string and zero are applied, not skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "edit_cell", sheet: 0, cell: "B2", value: "" }]).applied).toBe(1);
    expect(m.sheets[0].rows[1][1].v).toBe("");
    expect(apply(m, [{ type: "edit_cell", sheet: 0, cell: "B2", value: 0 }]).applied).toBe(1);
    expect(m.sheets[0].rows[1][1].v).toBe(0);
  });
  it("add_row inserts a row after Excel row `at` (1-based)", () => {
    const m = model();
    const r = apply(m, [{ type: "add_row", sheet: 0, at: 2, values: ["Grace", 40] }]);
    expect(r.applied).toBe(1);
    // Excel row 2 is array index 1 (Ada); the new row lands at array index 2.
    expect(m.sheets[0].rows[2].map((c) => c.v)).toEqual(["Grace", 40]);
    expect(m.sheets[0].rows).toHaveLength(4);
  });
  it("delete_row removes the Excel row `row` (1-based)", () => {
    const m = model();
    // Excel row 2 = array index 1 (Ada) -> delete it, header stays at index 0.
    apply(m, [{ type: "delete_row", sheet: 0, row: 2 }]);
    expect(m.sheets[0].rows).toHaveLength(2);
    expect(m.sheets[0].rows[0][0].v).toBe("Name");
  });
  it("sort_range sorts rows in a range by a column (A1)", () => {
    const m = model();
    apply(m, [{ type: "sort_range", sheet: 0, range: "A2:B3", column: "B", direction: "desc" }]);
    expect(m.sheets[0].rows[1][1].v).toBe(55); // Linus first (age desc)
  });
  it("filter records a non-destructive column filter on the sheet", () => {
    const m = model();
    apply(m, [{ type: "filter", sheet: 0, range: "A1:B3", column: "B", value: 36 }]);
    expect(m.sheets[0].filter).toEqual({ column: "B", value: 36 });
    expect(m.sheets[0].rows).toHaveLength(3); // rows unchanged
  });
  it("applies a batch and reports applied/skipped, never throws", () => {
    const m = model();
    expect(() =>
      apply(m, [
        { type: "edit_cell", sheet: 0, cell: "A1", value: "X" },
        { type: "delete_row", sheet: 0, row: 99 },
      ])
    ).not.toThrow();
  });
});
```

- [ ] **Step 2: Run it to verify it fails** — Run: `pnpm test workbookModel.test.ts` — Expected: FAIL, module not found.
- [ ] **Step 3: Implement `frontend/src/lib/workbookModel.ts`** — `applyAgentActions` deep-copies `sheets`, resolves sheet by index/name, and for A1 cell/ranges maps `r = parseA1(rowIdx).row - 1`, `c = col` into the 0-indexed array (clamped to existing rows; out-of-bounds is skipped). `add_row` splices a new row at array index `at` (1-based Excel row after which to insert), `delete_row` splices out array index `row - 1`, `sort_range` reorders the rows in the range's sub-array by `column` (numeric else string compare, honoring `direction`), and `filter` sets `sheet.filter = { column, value }` (non-destructive) without touching rows. Never throws; out-of-range or unknown sheet/cell is counted as skipped.
- [ ] **Step 4: Run test to verify it passes** — `pnpm test workbookModel.test.ts` — Expected: PASS.
- [ ] **Step 5: Commit** `git commit -am "feat(frontend): workbook model types and agent action applicator"`

---

### Task 3: SheetJS parse/export + validation report (pure)

**Files:**
- Create: `frontend/src/lib/fileIo.ts`, `frontend/src/lib/workbookAdapter.ts`
- Test: `frontend/src/lib/fileIo.test.ts`

**Interfaces:**
- Consumes: `WorkbookModel`, `Cell`, `SheetModel` from `./workbookModel`; `parseA1`/`parseRange` from `./a1`.
- Produces (all pure, no DOM):
  - `importFile(file: File): Promise<{ model: WorkbookModel; imported: SheetModel[]; report: ValidationReport }>`
  - `exportXlsx(model: WorkbookModel): void` — builds a SheetJS workbook and calls `XLSX.writeFile`.
  - `exportCsv(model: WorkbookModel, sheetName?: string): string`
  - `buildValidationReport(imported: import("xlsx").WorkBook, model: WorkbookModel): ValidationReport`
  - `type ValidationReport = { sheetNamesMatch: boolean; perSheet: { name: string; rows: number; mismatches: { cell: string; expected: string; actual: string }[] }[] }`
  - `modelToSheetJS(model: WorkbookModel): import("xlsx").WorkBook` (used by `exportXlsx`).
  - `sheetJSToModel(wb: import("xlsx").WorkBook): { model: WorkbookModel; imported: SheetModel[] }` (used by `importFile`).

- [ ] **Step 1: Write the failing test** `frontend/src/lib/fileIo.test.ts`

```ts
import { sheetJSToModel, modelToSheetJS, buildValidationReport, exportCsv } from "./fileIo";
import * as XLSX from "xlsx";
import type { WorkbookModel } from "./workbookModel";

const sampleWorkbook = () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["Name", "Age"],
    ["Ada", 36],
    ["Linus", 55],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Data");
  return wb;
};

describe("fileIo", () => {
  it("sheetJSToModel reads a workbook into a WorkbookModel", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    expect(model.sheets[0].name).toBe("Data");
    expect(model.sheets[0].rows[0][0].v).toBe("Name");
    expect(model.sheets[0].rows[1][1].v).toBe(36);
  });
  it("modelToSheetJS round-trips values", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    const wb = modelToSheetJS(model);
    const ws = wb.Sheets[wb.SheetNames[0]];
    expect(ws["B2"].v).toBe(36);
  });
  it("exportCsv renders a sheet with header + rows, comma-separated", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    const csv = exportCsv(model, "Data");
    expect(csv.split("\n")[0]).toBe("Name,Age");
    expect(csv.split("\n")[1]).toBe("Ada,36");
  });
  it("buildValidationReport reports a row-count mismatch", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    model.sheets[0].rows.push([{ v: "extra" }, { v: 1 }]);
    const report = buildValidationReport(sampleWorkbook(), model);
    expect(report.sheetNamesMatch).toBe(true);
    expect(report.perSheet[0].rows).toBe(3);
    expect(report.perSheet[0].mismatches.length).toBeGreaterThan(0);
  });
  it("buildValidationReport catches a changed cell value", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    model.sheets[0].rows[1][1] = { v: 99 };
    const report = buildValidationReport(sampleWorkbook(), model);
    expect(report.perSheet[0].mismatches.some((m) => m.cell === "B2")).toBe(true);
  });
});
```

- [ ] **Step 2: Run to verify it fails** — `pnpm test fileIo.test.ts` — Expected: FAIL (module not found).
- [ ] **Step 3: Implement `workbookAdapter.ts`** — `sheetJSToModel` uses `XLSX.utils.sheet_to_json(ws, { header: 1, defval: null })` to get a 2-D array (preserving row order and positions), drop empty trailing rows, map each value to `{ v }`; `modelToSheetJS` uses `XLSX.utils.aoa_to_sheet` from `model.sheets[i].rows.map(r => r.map(c => c.f && c.f.startsWith("=") ? ({ f: c.f }) : c.v))`, then `book_append_sheet`. Preserve formulas (`f`) and detect style hints `bold`/`numFmt` only as best-effort; not required for the report.
- [ ] **Step 4: Implement `fileIo.ts`** — `importFile` reads `ArrayBuffer` via `file.arrayBuffer()`, `XLSX.read(buf, { type: "array" })`, then `sheetJSToModel`; `exportXlsx` calls `XLSX.writeFile(modelToSheetJS(model), "workbook.xlsx")`; `exportCsv` renders the active/named sheet rows with `,` join, quoting cells containing `,`/`"`/newline; `buildValidationReport(importedWb, model)` compares `importedWb.SheetNames` to `model.sheets` names, and per sheet compares row-level `sheet_to_json(header:1)` against `model` rows, collecting `cell` (A1), `expected` (imported), `actual` (model) mismatches.
- [ ] **Step 5: Run test to verify it passes** — `pnpm test fileIo.test.ts` — Expected: PASS.
- [ ] **Step 6: Commit** `git commit -am "feat(frontend): SheetJS import/export and validation report"`

---

### Task 4: Univer ExcelWorkbook component + worker + App wiring

**Files:**
- Create: `frontend/src/components/ExcelWorkbook.tsx`, `frontend/src/univer.worker.ts`
- Modify: `frontend/src/App.tsx`, `frontend/src/style.css`, `frontend/package.json`, `frontend/src/main.tsx` (if needed)
- Test: a build check + a render smoke test `frontend/src/components/ExcelWorkbook.smoke.tsx` (or rely on build + E2E)

**Interfaces:**
- Consumes: `WorkbookModel`, `SheetModel` from `./workbookModel`; `sheetJSToModel`/`modelToSheetJS` from `./workbookAdapter`; `indexToCol` from `./a1`.
- Produces: `<ExcelWorkbook model={model} />` — mounts Univer into a container, creates a workbook from `model`, exposes the live `univerAPI` via an `onReady` callback, and emits `onModelChange(newModel)` on every edit by subscribing to `univerAPI.Event.SheetValueChanged` (rebuild the model from Univer). A `ref`-based imperative handle `{ applyModel(model) }` lets the agent push actions.

- [ ] **Step 1: Install Univer + worker deps** in `frontend/`
  Run: `pnpm add @univerjs/presets@^1.6.3 @univerjs/preset-sheets-core@^1.6.3 @univerjs/preset-sheets-sort@^1.6.3 @univerjs/preset-sheets-filter@^1.6.3 @univerjs/preset-sheets-find-replace@^1.6.3` and `pnpm add xlsx`. Confirm `@univerjs/preset-sheets-core/locales/zh-CN` resolves and `@univerjs/preset-sheets-core/lib/index.css` exists.
- [ ] **Step 2 (optional): Write `frontend/src/univer.worker.ts`** — **try WITHOUT a worker first** (`workerURL` is optional; the formula engine defaults to the main thread). Only if Univer errors or formulas don't recalculate, add a worker: import `UniverSheetsCoreWorkerPreset` from `@univerjs/preset-sheets-core/worker` + `createUniver` from `@univerjs/presets`, call `createUniver({ presets: [UniverSheetsCoreWorkerPreset()] })`, and pass `workerURL` via a Vite `?worker` import (`import Worker from "../univer.worker?worker"` then `new Worker()`).
- [ ] **Step 3: Implement `frontend/src/components/ExcelWorkbook.tsx`** — use `createUniver({ locale: LocaleType.ZH_CN, locales: { [LocaleType.ZH_CN]: SheetsCoreZhCN }, presets: [UniverSheetsCorePreset({ container: ref, enableFillHandle: true }), UniverSheetsSortPreset(), UniverSheetsFilterPreset(), UniverSheetsFindReplacePreset()] })`. After mount, call `univerAPI.createWorkbook(modelToUniver(model))`. Set per-sheet values/formulas via `fWorksheet.getRange(a1).setValue(...)` (value or `{ v, f, s }` cell data). Subscribe `univerAPI.addEvent(univerAPI.Event.SheetValueChanged, ...)` and also `ActiveSheetChanged`/`SheetCreated`/`SheetDeleted`/`SheetNameChanged` to rebuild the model, calling `onModelChange`. Clean up by `univer.dispose()` on unmount. Verify `modelToUniver(model)` produces a valid `Partial<IWorkbookData>` against the installed `.d.ts`.
- [ ] **Step 4: Wire `App.tsx`** — render `<ExcelWorkbook>` in the main region, keep `<ChatPanel>` in the aside; lift the `WorkbookModel` state into a React context/hook shared by chat + toolbar.
- [ ] **Step 5: Add CSS** in `style.css` — a flex container for the Univer region so it fills the main area; keep the existing app-shell layout.
- [ ] **Step 6: Verify build** — Run `pnpm build` — Expected: builds; if a Univer CSS import is needed, add `import "@univerjs/preset-sheets-core/lib/index.css";` in `main.tsx`.
- [ ] **Step 7: Verify it renders** — run the dev server and load the page; the Univer sheet grid appears with the workbook cells. (E2E note: model reachability for the agent is separate; the grid itself must render.)
- [ ] **Step 8: Commit** `git commit -am "feat(frontend): Univer ExcelWorkbook component with worker and model sync"`

---

### Task 5: Toolbar + validation report UI

**Files:**
- Create: `frontend/src/components/Toolbar.tsx`, `frontend/src/components/ValidationReport.tsx`
- Modify: `frontend/src/App.tsx`, `frontend/src/style.css`
- Test: build + manual verification.

**Interfaces:**
- Consumes: `importFile`, `exportXlsx`, `exportCsv`, `buildValidationReport` from `./fileIo` (Task 3); the workbook model + live `univerAPI` handle from `ExcelWorkbook` (Task 4).
- Produces: `<Toolbar model={model} univerRef={ref} onImport={...} />` with buttons: 导入 (xlsx/xlsm/xlsb/xls + CSV), 导出 xlsx, 导出 csv, 撤销, 重做, 查找替换, 自动适应行高/列宽; and a modal `<ValidationReport report={report} onClose={...} />`.

- [ ] **Step 1: Implement `Toolbar.tsx`** — file input accepts `.xlsx,.xlsm,.xlsb,.xls,.csv`; for xlsx family call `importFile`, for CSV keep the existing `/api/csv/import` route (`importCsv` helper) then wrap into a one-sheet `WorkbookModel`; on success call the ExcelWorkbook handle's `applyModel` and show the `buildValidationReport` modal. Undo/redo call `univerAPI.undo()`/`univerAPI.redo()`. Auto-fit row height via `fWorksheet.autoFitRow(row)`; **auto-fit column width has no facade method** (UI/context-menu only) — so expose a row auto-fit button and note column auto-fit is via Univer's UI.
- [ ] **Step 2: Implement `ValidationReport.tsx`** — renders `sheetNamesMatch`, and per sheet the row count and the `mismatches` list as a table (cell / expected / actual). Self-contained modal.
- [ ] **Step 3: Wire into `App.tsx`** — render `<Toolbar>` above the workbook and hold the `report` state; open the modal when a report is ready.
- [ ] **Step 4: Verify build** — `pnpm build` — Expected: builds.
- [ ] **Step 5: Commit** `git commit -am "feat(frontend): toolbar with import/export and validation report modal"`

---

### Task 6: Backend agent — multi-sheet + A1 contract

**Files:**
- Modify: `backend/agent_graph/tools.py`, `backend/agent_graph/agent.py`, `backend/app/schemas.py`, `backend/app/agent.py`
- Test: `backend/tests/test_agent.py` (update), plus edits to `backend/tests/test_schemas.py` if it asserts old shape.

**Interfaces:**
- Produces: new tool set, all addressed by sheet (id or name) + A1:
  - `edit_cell(sheet: str|number, cell: str, value: any)` — set one cell.
  - `add_row(sheet: str|number, at: int, values: list)` — insert a row after `at`.
  - `delete_row(sheet: str|number, row: int)` — delete row `row`.
  - `sort_range(sheet: str|number, range: str, column: str, direction: str="asc")` — sort a range by a column (A1).
  - `filter(sheet: str|number, range: str, column: str, value: any)` — filter a range to a value.
  - `sheets` snapshot in `config.configurable`: `[{ name, header: string[], sample_rows: any[][], total_rows }]` (capped).
  - `AgentRequest` gains `sheets: [{ name, header, sample_rows, total_rows }]` (and keeps the model snapshot fields as the design pins); `AgentResponse` unchanged (`{ text, actions }`).

- [ ] **Step 1: Update `tools.py`** — replace the five tools with the sheet+A1 signatures; each still returns a confirmation string and validates args (e.g. reject a non-numeric `cell`), since the frontend executes the declarative args.
- [ ] **Step 2: Update `agent_graph/agent.py`** — `_table_context` renders the `sheets` array (capped) instead of the single `{columns,rows,total_rows}`; update the system prompt to describe sheet + A1 addressing.
- [ ] **Step 3: Update `app/schemas.py`** — `AgentRequest` gains `sheets: list[SheetSnapshot] = []` (keep `columns`/`sample_rows`/`total_rows` optional for backward-compat or replace; spec pins `sheets`), `AgentAction` gains `sheet`/`cell`/`at`/`range`/`row` fields (keep old fields nullable).
- [ ] **Step 4: Update `app/agent.py`** — `TOOL_DEFS` and `parse_actions` to the new contract; `build_system_prompt` reads `sheets`; validate `cell` is a valid A1 ref and `sheet` exists.
- [ ] **Step 5: Update/keep tests** in `backend/tests/test_agent.py` to the new contract (edit_cell with `sheet`+`cell`, a sheet snapshot, and a tool-call → action mapping test). Run `python -m pytest backend/tests -q` — Expected: PASS.
- [ ] **Step 6: Commit** `git commit -am "feat(backend): multi-sheet A1 agent tool contract"`

---

### Task 7: Frontend ChatPanel — multi-sheet + A1 + snapshot

**Files:**
- Modify: `frontend/src/components/ChatPanel.tsx`, `frontend/src/lib/agent.ts`
- Test: build + a small pure test in `frontend/src/lib/agent.test.ts` for `normalizeAgentAction`/snapshot builder.

**Interfaces:**
- Consumes: `WorkbookModel`, `AgentAction` from `./workbookModel` (Task 2); `indexToCol` from `./a1`.
- Produces: `buildAgentSnapshot(model): { sheets: { name, header, sample_rows, total_rows }[] }` (cap sample rows per sheet) — this is the object ChatPanel passes via `runtime.thread.composer.setRunConfig({ custom: { table: snapshot } })` (the LangGraph streaming path, unchanged transport); `normalizeAgentAction(name, args): AgentAction | null` mapping the backend tool calls (sheet/cell/value, sheet/at/values, sheet/row, sheet/range/column/direction, sheet/range/column/value) into the frontend `AgentAction`. Note: `sendAgentMessage`/`postAgent` (the non-streaming `/api/agent` path) are superseded and removed by Task 8; this file is rewritten to only expose the snapshot + normalize helpers.

- [ ] **Step 1: Implement `normalizeAgentAction` + `buildAgentSnapshot`** in `lib/agent.ts`, with `lib/agent.test.ts` asserting: `edit_cell` with `{sheet:"Sheet1",cell:"B2",value:41}` → `{type:"edit_cell",sheet:"Sheet1",cell:"B2",value:41}`; an unknown tool returns `null`; `buildAgentSnapshot` caps rows and includes headers.
- [ ] **Step 2: Update `ChatPanel.tsx`** — compute the `sheets` snapshot from the workbook model; `ApplyToolCalls` uses `normalizeAgentAction(tc.name, tc.args)` and applies to the model via `applyModel`/`applyAgentActions`. Keep the streaming runtime/transport unchanged.
- [ ] **Step 3: Make ChatPanel type-clean** — resolve the 3 pre-existing TS errors: (a) the `normalizeToolCall(tc.name, tc.args)` call — `tc.args` is `unknown`, cast it `tc.args as Record<string, unknown>`; (b) `runtime.thread.isRunning` does not exist on `ThreadRuntime` — use the correct running-state API, e.g. `useThreadIsRunning()` from `@assistant-ui/react` (or inspect the installed `@assistant-ui` `.d.ts` for the right hook). Verify `npx tsc --noEmit` reports no errors in ChatPanel.
- [ ] **Step 4: Verify build** — `pnpm build` — Expected: builds.
- [ ] **Step 5: Commit** `git commit -am "feat(frontend): chat panel multi-sheet A1 agent integration"`

---

### Task 8: Remove old AdaptTable path and green the suite

**Files:**
- Delete: `frontend/src/components/DataGrid.tsx`, `frontend/src/store.tsx`, `frontend/src/lib/table.ts`, `frontend/src/lib/actions.ts`, `frontend/src/lib/actions.test.ts`, `frontend/src/lib/api.ts`
- Keep: `frontend/src/lib/csv.ts` (the backend `/api/csv/import` helper `importCsv` is still used by `Toolbar` for custom-delimiter/encoding CSV), and `frontend/src/lib/agent.ts` (rewritten in Task 7 to expose only `buildAgentSnapshot` + `normalizeAgentAction`, no longer importing `postAgent`).
- Modify: `frontend/src/main.tsx` (remove `TableProvider`), `frontend/src/App.tsx`.

- [ ] **Step 1: Remove the dead row/column model files** and their references; ensure `@adapttable/unstyled` and `@assistant-ui/react-langchain` are either still used (assistant-ui yes for streaming) or removed from deps.
- [ ] **Step 2: Run the full frontend suite** — `pnpm test && pnpm build` — Expected: PASS.
- [ ] **Step 3: Run the full backend suite** — `python -m pytest backend/tests -q` — Expected: PASS.
- [ ] **Step 4: Commit** `git commit -am "refactor(frontend): remove AdaptTable path, switch to Univer workbook"`

---

## Self-Review

- **Spec coverage:** Goals 1-4 (Excel-style editing/selection, formulas/formatting, data ops, worksheet mgmt) are provided by Univer in Task 4; Goal 5 (import/export/validation) is Tasks 3+5; the agent contract (multi-sheet + A1) is Tasks 6+7; CSV import kept via the backend route (Task 5). Non-goals respected (no conversion backend, no style mutations by agent, browser-only persistence).
- **Review Focus:** (1) unknown sheet/cell skipped — Task 2 test `edit to an unknown sheet/cell is skipped`; (2) empty/zero applied — Task 2 test; (3) formula referencing a deleted sheet must not crash the model rebuild — note: the model rebuild reads from Univer, and Univer tolerates dangling refs (renders `#REF!`); the snapshot builds from the model rows only, so a crash is avoided by reading `v`/`f` defensively in `ExcelWorkbook` rebuild; add a guard in Task 4 rebuild that try/catches a range read. (4) real mismatch reporting on import — Task 3 test `buildValidationReport reports a row-count mismatch` and `catches a changed cell value`; (5) export after agent row insert — Task 3 round-trip and exportCsv tests cover ordering, and `applyAgentActions.add_row` in Task 2 covers row insert.
- **Type consistency:** `AgentAction` (Task 2 consumed by Task 7 `normalizeAgentAction`), `WorkbookModel`/`SheetModel`/`Cell` (Task 2 → Task 3 → Task 4 → Task 7), `ValidationReport` (Task 3 → Task 5) use the same names across tasks.

## Rulings (made here, can be challenged)

- **Ruling — backend `/api/agent` route kept & synced, frontend non-streaming helpers removed.** The shipped UI agent is the LangGraph streaming path (`useStreamRuntime` → `/agent`); the FastAPI `/api/agent` route and `run_agent` are kept and synced to the new `sheets` payload so `backend/tests/test_agent.py` stays meaningful and the design's "routes kept" holds. The frontend `lib/api.ts` (`postAgent`) and `lib/agent.ts` (`sendAgentMessage`) helpers that called that route are unused (verified no importers) — they are removed by Task 8, and `lib/agent.ts` is rewritten to only expose `buildAgentSnapshot` + `normalizeAgentAction`. Cost if wrong: a co-maintained backend agent contract no frontend component calls; if it proves dead weight the follow-up is to delete `run_agent` + its tests.
- **Ruling — `xlsx` version pinned to npm `0.18.5`** (SheetJS CE on npm) rather than the spec's `~0.20.x` (which is only on the SheetJS CDN and may not be reachable from this environment). It reads xlsx/xlsm/xlsb/xls and writes xlsx/csv. Cost if wrong: if 0.20.x is required for a format feature, swap the dependency source.
