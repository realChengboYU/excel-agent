/**
 * Workbook model types + a pure agent action applicator.
 *
 * Consumes the A1 helpers from `./a1` (Task 1). This module is pure
 * TypeScript: no DOM, no Univer, no `@univerjs` imports.
 *
 * Row semantics (per the Task 1 review ruling):
 *   - `parseA1(cell)` returns `{ row, col }` where `row` is the 1-based Excel
 *     row number and `col` is the 0-based column index.
 *   - `rows` is a 0-indexed `Cell[][]` array, so `rows[r][c]` indexes with
 *     `r = row - 1`, `c = col`.
 *   - Row-level actions use 1-based Excel row numbers: `add_row.at` inserts the
 *     new row at array index `at` (i.e. "after Excel row `at`"),
 *     `delete_row.row` deletes array index `row - 1`.
 */

import { parseA1, parseRange, parseColumn, indexToCol } from "./a1";
import { setCellFormat, duplicateSheet } from "./format";
import { insertCols, deleteCols } from "./editOps";

/**
 * A color reference. Carries the full set of ways an xlsx can specify a color
 * so import/export round-trips it faithfully instead of collapsing to rgb:
 *   - `argb`: 8-digit `AARRGGBB` (ExcelJS canonical, alpha usually `FF`).
 *   - `hex`: 6-digit `#RRGGBB` / `RRGGBB` (model convention convenience).
 *   - `theme`: theme color index (ExcelJS `theme` / Univer `th`).
 *   - `tint`: theme tint multiplier (only meaningful alongside `theme`).
 *   - `indexed`: palette index (ExcelJS `indexed`); no Univer equivalent.
 * At most one of `argb`/`hex`/`theme`/`indexed` is normally set; `tint` may
 * accompany `theme`.
 */
export type ColorRef = {
  argb?: string;
  hex?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
};

/** One side of a cell border: a line style plus an optional color. */
export type BorderSide = {
  style?: string;
  color?: ColorRef;
};

/**
 * A cell style. Backward-compatible with the old `{ bold?, numFmt? }` shape:
 * `bold`, `italic`, `numFmt`, `align`, `valign` remain top-level fields, so
 * existing `cell.c.bold` / `cell.c.numFmt` usages still compile. `color` /
 * `fill` were upgraded from `#RRGGBB` strings to `ColorRef` (so theme/indexed/
 * tint survive), and `border` was upgraded from boolean side flags to per-side
 * `{ style, color }`.
 *
 * `fill` holds the foreground (pattern `fgColor`) of the background fill;
 * `fillType`/`fillPattern` describe the ExcelJS fill (e.g. `pattern`/`solid`).
 * `wrapText`/`readingOrder` carry the alignment wrap flags (Univer `tb`/`td`).
 */
export type CellStyle = {
  bold?: boolean;
  italic?: boolean;
  numFmt?: string;
  /** Font color. */
  color?: ColorRef;
  /** Background fill foreground color. */
  fill?: ColorRef;
  align?: "left" | "center" | "right" | "justify" | "fill" | "centerContinuous" | "distributed";
  valign?: "top" | "middle" | "bottom" | "distributed" | "justify";
  fontSize?: number;
  fontFamily?: string;
  eastAsiaFontFamily?: string;
  underline?: boolean | string;
  strike?: boolean;
  fillType?: "pattern" | "gradient" | "none";
  fillPattern?: string;
  wrapText?: boolean;
  readingOrder?: string;
  border?: Partial<Record<"top" | "bottom" | "left" | "right", BorderSide>>;
};

/** Resolve a `ColorRef` to a 6-digit `#RRGGBB` for display; `undefined` for a theme/indexed-only color. */
export function resolveColor(c?: ColorRef): string | undefined {
  if (!c) return undefined;
  const raw = c.argb ?? c.hex;
  if (!raw) return undefined;
  let s = raw.trim();
  if (s.startsWith("#")) s = s.slice(1);
  if (/^[0-9a-fA-F]{8}$/.test(s)) s = s.slice(2); // drop alpha
  if (/^[0-9a-fA-F]{3}$/.test(s)) s = s.split("").map((ch) => ch + ch).join("");
  if (!/^[0-9a-fA-F]{6}$/.test(s)) return undefined;
  return `#${s.toUpperCase()}`;
}

/** A single cell. `v` is the displayed value; `f`/`c` are optional formula/style. */
export type Cell = {
  f?: string;
  v: unknown;
  c?: CellStyle;
};

/** A sheet with a 0-indexed `rows[r][c]` grid and an optional non-destructive filter. */
export type SheetModel = {
  name: string;
  rows: Cell[][];
  filter?: { column: string; value: unknown };
  /** Merged-cell ranges as A1 strings (e.g. `["A1:F1"]`), in file order. */
  merges?: string[];
  /**
   * Column widths keyed by **0-based** column index, value = width in
   * characters. Only non-default widths are stored, so a sheet that uses the
   * default width everywhere carries an empty/absent map rather than 16384
   * entries. Set by `excelJSToModel`, written back by `modelToExcelJS`, and
   * mapped to/from Univer `columnData`.
   */
  columnWidths?: Record<number, number>;
  /**
   * Row heights keyed by **0-based** row index, value = height in points.
   * Only rows that differ from the sheet default are stored. Set by
   * `excelJSToModel`, written back by `modelToExcelJS`, and mapped to/from
   * Univer `rowData`.
   */
  rowHeights?: Record<number, number>;
  /** Sheet default column width (ExcelJS `defaultColWidth`; fallback 9). */
  defaultColumnWidth?: number;
  /** Sheet default row height (ExcelJS `defaultRowHeight`; fallback 15). */
  defaultRowHeight?: number;
};

/** A workbook made of sheets, with the active sheet index. */
export type WorkbookModel = {
  sheets: SheetModel[];
  activeSheet: number;
};

/** A discrete, pure instruction an agent can apply to a workbook. */
export type AgentAction =
  | { type: "edit_cell"; sheet: number | string; cell: string; value: unknown }
  | { type: "set_range"; sheet: number | string; start: string; data: unknown[][] }
  | { type: "clear_cells"; sheet: number | string; range: string }
  | { type: "add_row"; sheet: number | string; at: number; values: unknown[] }
  | { type: "add_column"; sheet: number | string; at: string; values: unknown[] | null }
  | { type: "delete_row"; sheet: number | string; row: number }
  | { type: "delete_column"; sheet: number | string; col: string }
  | {
      type: "sort_range";
      sheet: number | string;
      range: string;
      column: string;
      direction?: "asc" | "desc";
    }
  | { type: "filter"; sheet: number | string; range: string; column: string; value: unknown }
  | { type: "format_cells"; sheet: number | string; range: string; format: Record<string, unknown> }
  | { type: "set_formula"; sheet: number | string; cell: string; formula: string }
  | { type: "create_sheet"; name: string }
  | { type: "activate_sheet"; sheet: number | string }
  | { type: "rename_sheet"; sheet: number | string; name: string }
  | { type: "duplicate_sheet"; sheet: number | string; newName?: string }
  | { type: "delete_sheet"; sheet: number | string };

/** Resolve a sheet by index (into `sheets`) or by name. Returns null when not found. */
export function resolveSheet(model: WorkbookModel, sheet: number | string): SheetModel | null {
  if (typeof sheet === "number") {
    if (Number.isInteger(sheet) && sheet >= 0 && sheet < model.sheets.length) {
      return model.sheets[sheet];
    }
    return null;
  }
  if (typeof sheet === "string") {
    return model.sheets.find((s) => s.name === sheet) ?? null;
  }
  return null;
}

/** Deep-clone plain model data (arrays, plain objects, primitives). Never throws on exotic data. */
function deepClone<T>(value: T): T {
  if (Array.isArray(value)) {
    return value.map((v) => deepClone(v)) as unknown as T;
  }
  if (value && typeof value === "object") {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value)) {
      out[k] = deepClone(v);
    }
    return out as unknown as T;
  }
  return value;
}

/** Shift `columnWidths` keys `>= after` up by 1 (for an inserted column). */
function shiftColumnWidths(
  widths: Record<number, number> | undefined,
  after: number
): Record<number, number> {
  const out: Record<number, number> = {};
  for (const [k, v] of Object.entries(widths ?? {})) {
    const key = Number(k);
    out[key >= after ? key + 1 : key] = v;
  }
  return out;
}

/** Drop the deleted column's width and shift keys `> del` down by 1. */
function deleteColumnWidth(
  widths: Record<number, number> | undefined,
  del: number
): Record<number, number> {
  const out: Record<number, number> = {};
  for (const [k, v] of Object.entries(widths ?? {})) {
    const key = Number(k);
    if (key === del) continue;
    out[key > del ? key - 1 : key] = v;
  }
  return out;
}

/** Return `base`, or `base N` (N=2,3,…) so it never collides with an existing sheet name. */
function uniqueSheetName(sheets: { name: string }[], base: string): string {
  const used = new Set(sheets.map((s) => s.name.toLowerCase()));
  let name = base;
  let n = 2;
  while (used.has(name.toLowerCase())) {
    name = `${base} ${n}`;
    n++;
  }
  return name;
}

/** Collect the A1 coordinates (col letter + 1-based row) whose cell `v`
 *  differs between the before/after sheets, matched by sheet name. */
function diffChangedCells(
  beforeSheets: WorkbookModel["sheets"],
  afterSheets: WorkbookModel["sheets"]
): string[] {
  const out: string[] = [];
  for (const before of beforeSheets) {
    const after = afterSheets.find((s) => s.name === before.name);
    if (!after) continue;
    const rows = Math.max(before.rows.length, after.rows.length);
    for (let r = 0; r < rows; r++) {
      const br = before.rows[r] ?? [];
      const ar = after.rows[r] ?? [];
      const cols = Math.max(br.length, ar.length);
      for (let c = 0; c < cols; c++) {
        const bv = br[c]?.v;
        const av = ar[c]?.v;
        if (bv !== av) out.push(`${indexToCol(c)}${r + 1}`);
      }
    }
  }
  return out;
}

/**
 * Apply a batch of agent actions to a deep copy of `model`, then write the
 * result back into the passed `model`. Never throws: an action that references
 * an unknown sheet/cell/row, or is otherwise out of bounds, is skipped and
 * counted. Returns how many actions were applied vs skipped.
 */
export function applyAgentActions(
  model: WorkbookModel,
  actions: AgentAction[]
): { applied: number; skipped: number; changedCells: string[] } {
  let work = deepClone(model);
  let applied = 0;
  let skipped = 0;
  for (const action of actions) {
    if (action.type === "create_sheet") {
      const name = action.name.trim();
      if (!name) {
        skipped++;
        continue;
      }
      if (work.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase())) {
        skipped++;
        continue;
      }
      work.sheets.push({ name, rows: [[]] });
      applied++;
      continue;
    }

    const sheet = resolveSheet(work, action.sheet);
    if (!sheet) {
      skipped++;
      continue;
    }

    switch (action.type) {
      case "edit_cell": {
        const ref = parseA1(action.cell);
        if (!ref) {
          skipped++;
          break;
        }
        const r = ref.row - 1;
        const c = ref.col;
        if (r < 0 || r >= sheet.rows.length) {
          skipped++;
          break;
        }
        if (c < 0 || c >= sheet.rows[r].length) {
          skipped++;
          break;
        }
        sheet.rows[r][c].v = action.value;
        applied++;
        break;
      }
      case "add_row": {
        const at = action.at;
        if (!Number.isInteger(at) || at < 1 || at > sheet.rows.length) {
          skipped++;
          break;
        }
        const newRow: Cell[] = action.values.map((v) => ({ v }));
        sheet.rows.splice(at, 0, newRow);
        applied++;
        break;
      }
      case "delete_row": {
        const row = action.row;
        if (!Number.isInteger(row) || row < 1 || row > sheet.rows.length) {
          skipped++;
          break;
        }
        sheet.rows.splice(row - 1, 1);
        applied++;
        break;
      }
      case "sort_range": {
        const range = parseRange(action.range);
        const col = parseColumn(action.column);
        if (!range || col === null || col < 0) {
          skipped++;
          break;
        }
        const startRow = range.start.row - 1;
        const endRow = range.end.row - 1;
        if (startRow < 0 || endRow >= sheet.rows.length || startRow > endRow) {
          skipped++;
          break;
        }
        const dir = action.direction === "desc" ? -1 : 1;
        const sub = sheet.rows.slice(startRow, endRow + 1);
        sub.sort((a, b) => {
          const av = a[col]?.v;
          const bv = b[col]?.v;
          if (av === bv) return 0;
          if (av == null) return 1;
          if (bv == null) return -1;
          if (typeof av === "number" && typeof bv === "number") return (av - bv) * dir;
          return String(av).localeCompare(String(bv)) * dir;
        });
        for (let i = 0; i < sub.length; i++) {
          sheet.rows[startRow + i] = sub[i];
        }
        applied++;
        break;
      }
      case "filter": {
        sheet.filter = { column: action.column, value: action.value };
        applied++;
        break;
      }
      case "set_range": {
        const ref = parseA1(action.start);
        if (!ref) {
          skipped++;
          break;
        }
        const startR = ref.row - 1;
        const startC = ref.col;
        const data = Array.isArray(action.data) ? action.data : [];
        for (let i = 0; i < data.length; i++) {
          while (sheet.rows.length <= startR + i) sheet.rows.push([]);
          const rowArr = sheet.rows[startR + i];
          const colVals = Array.isArray(data[i]) ? (data[i] as unknown[]) : [];
          for (let j = 0; j < colVals.length; j++) {
            while (rowArr.length <= startC + j) rowArr.push({ v: "" });
            rowArr[startC + j].v = colVals[j];
          }
        }
        applied++;
        break;
      }
      case "clear_cells": {
        const range = parseRange(action.range);
        if (!range) {
          skipped++;
          break;
        }
        for (let r = range.start.row - 1; r <= range.end.row - 1; r++) {
          if (r < 0 || r >= sheet.rows.length) continue;
          for (let c = range.start.col; c <= range.end.col; c++) {
            if (c < 0 || c >= sheet.rows[r].length) continue;
            const cell = sheet.rows[r][c];
            cell.v = "";
            delete cell.f;
            delete cell.c;
          }
        }
        applied++;
        break;
      }
      case "add_column": {
        const colIdx = parseColumn(action.at);
        if (colIdx === null || colIdx < 0) {
          skipped++;
          break;
        }
        const insertAt = colIdx + 1;
        const idx = work.sheets.indexOf(sheet);
        work = insertCols(work, idx, insertAt, 1);
        const s = work.sheets[idx];
        if (s.columnWidths) s.columnWidths = shiftColumnWidths(s.columnWidths, insertAt);
        if (action.values) {
          const n = Math.min(action.values.length, s.rows.length);
          for (let i = 0; i < n; i++) s.rows[i][insertAt].v = action.values[i];
        }
        applied++;
        break;
      }
      case "delete_column": {
        const colIdx = parseColumn(action.col);
        if (colIdx === null || colIdx < 0) {
          skipped++;
          break;
        }
        const idx = work.sheets.indexOf(sheet);
        work = deleteCols(work, idx, colIdx, 1);
        const s = work.sheets[idx];
        if (s.columnWidths) s.columnWidths = deleteColumnWidth(s.columnWidths, colIdx);
        applied++;
        break;
      }
      case "format_cells": {
        const range = parseRange(action.range);
        if (!range) {
          skipped++;
          break;
        }
        const sheetIdx = work.sheets.indexOf(sheet);
        work = setCellFormat(work, sheetIdx, {
          startRow: range.start.row - 1,
          startCol: range.start.col,
          endRow: range.end.row - 1,
          endCol: range.end.col,
        }, action.format);
        applied++;
        break;
      }
      case "set_formula": {
        const ref = parseA1(action.cell);
        if (!ref) {
          skipped++;
          break;
        }
        const r = ref.row - 1;
        const c = ref.col;
        if (r < 0) {
          skipped++;
          break;
        }
        while (sheet.rows.length <= r) sheet.rows.push([]);
        const rowArr = sheet.rows[r];
        while (rowArr.length <= c) rowArr.push({ v: "" });
        rowArr[c].f = action.formula;
        applied++;
        break;
      }
      case "activate_sheet": {
        const idx = work.sheets.indexOf(sheet);
        if (idx < 0) {
          skipped++;
          break;
        }
        work.activeSheet = idx;
        applied++;
        break;
      }
      case "rename_sheet": {
        const newName = action.name.trim();
        if (!newName) {
          skipped++;
          break;
        }
        const idx = work.sheets.indexOf(sheet);
        if (idx < 0) {
          skipped++;
          break;
        }
        if (work.sheets.some((s, i) => i !== idx && s.name.toLowerCase() === newName.toLowerCase())) {
          skipped++;
          break;
        }
        work.sheets[idx].name = newName;
        applied++;
        break;
      }
      case "duplicate_sheet": {
        const idx = work.sheets.indexOf(sheet);
        if (idx < 0) {
          skipped++;
          break;
        }
        const sourceName = work.sheets[idx].name;
        const explicit = action.newName && action.newName.trim();
        if (explicit) {
          if (work.sheets.some((s) => s.name.toLowerCase() === explicit.toLowerCase())) {
            skipped++;
            break;
          }
        }
        const candidate = explicit ? explicit : `${sourceName} 副本`;
        // Compute the unique name BEFORE duplicating, so the copy's own default
        // name isn't mistaken for a collision.
        const finalName = uniqueSheetName(work.sheets, candidate);
        work = duplicateSheet(work, idx);
        work.sheets[work.sheets.length - 1].name = finalName;
        applied++;
        break;
      }
      case "delete_sheet": {
        const idx = work.sheets.indexOf(sheet);
        if (idx < 0) {
          skipped++;
          break;
        }
        if (work.sheets.length <= 1) {
          skipped++;
          break;
        }
        const wasActive = work.activeSheet === idx;
        work.sheets.splice(idx, 1);
        if (wasActive) {
          work.activeSheet = Math.min(idx, work.sheets.length - 1);
        } else if (work.activeSheet > idx) {
          work.activeSheet -= 1;
        }
        applied++;
        break;
      }
      default: {
        skipped++;
        break;
      }
    }
  }

  // Commit the deep copy's result back into the passed model.
  const changedCells = diffChangedCells(model.sheets, work.sheets);
  model.sheets = work.sheets;
  model.activeSheet = work.activeSheet;
  return { applied, skipped, changedCells };
}
