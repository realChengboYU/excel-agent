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

import { parseA1, parseRange, parseColumn } from "./a1";

/**
 * A cell style. Backward-compatible with the old `{ bold?, numFmt? }` shape:
 * `bold` and `numFmt` remain top-level fields, so existing `cell.c.bold` /
 * `cell.c.numFmt` usages still compile.
 *
 * Colors are normalized to 6-digit `#RRGGBB` (see `normalizeColor` in
 * `workbookAdapter`). `fill` is the solid background fill color; `border` is a
 * set of sides drawn as thin black lines.
 */
export type CellStyle = {
  bold?: boolean;
  italic?: boolean;
  numFmt?: string;
  /** Font color, `#RRGGBB`. */
  color?: string;
  /** Solid background fill color, `#RRGGBB`. */
  fill?: string;
  align?: "left" | "center" | "right";
  valign?: "top" | "middle" | "bottom";
  border?: { top?: boolean; bottom?: boolean; left?: boolean; right?: boolean };
};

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
};

/** A workbook made of sheets, with the active sheet index. */
export type WorkbookModel = {
  sheets: SheetModel[];
  activeSheet: number;
};

/** A discrete, pure instruction an agent can apply to a workbook. */
export type AgentAction =
  | { type: "edit_cell"; sheet: number | string; cell: string; value: unknown }
  | { type: "add_row"; sheet: number | string; at: number; values: unknown[] }
  | { type: "delete_row"; sheet: number | string; row: number }
  | {
      type: "sort_range";
      sheet: number | string;
      range: string;
      column: string;
      direction?: "asc" | "desc";
    }
  | { type: "filter"; sheet: number | string; range: string; column: string; value: unknown };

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

/**
 * Apply a batch of agent actions to a deep copy of `model`, then write the
 * result back into the passed `model`. Never throws: an action that references
 * an unknown sheet/cell/row, or is otherwise out of bounds, is skipped and
 * counted. Returns how many actions were applied vs skipped.
 */
export function applyAgentActions(
  model: WorkbookModel,
  actions: AgentAction[]
): { applied: number; skipped: number } {
  const work = deepClone(model);
  let applied = 0;
  let skipped = 0;

  for (const action of actions) {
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
      default: {
        skipped++;
        break;
      }
    }
  }

  // Commit the deep copy's result back into the passed model.
  model.sheets = work.sheets;
  model.activeSheet = work.activeSheet;
  return { applied, skipped };
}
