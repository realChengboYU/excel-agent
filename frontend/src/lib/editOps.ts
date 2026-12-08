/**
 * Pure, immutable spreadsheet edit operations over `WorkbookModel`.
 * Clipboard (copy/paste/clear), row/column insertion & deletion (with merge
 * remapping). No DOM. Each function returns a NEW `WorkbookModel`.
 */

import type { Cell, WorkbookModel, SheetModel } from "./workbookModel";
import { parseRange, indexToCol, parseA1 } from "./a1";

export interface CellRect {
  startRow: number; // 0-based inclusive
  startCol: number; // 0-based inclusive
  endRow: number;
  endCol: number;
}

function cloneCell(c: Cell | undefined): Cell {
  if (!c) return { v: "" };
  return { ...c, c: c.c ? JSON.parse(JSON.stringify(c.c)) : undefined };
}

function cloneModel(m: WorkbookModel): WorkbookModel {
  return JSON.parse(JSON.stringify(m));
}

/** Copy a rectangular block of cells (empty cells become `{v:""}`). */
export function copyRange(sheet: SheetModel, rect: CellRect): Cell[][] {
  const out: Cell[][] = [];
  for (let r = rect.startRow; r <= rect.endRow; r++) {
    const row: Cell[] = [];
    for (let c = rect.startCol; c <= rect.endCol; c++) {
      const cell = sheet.rows[r]?.[c];
      row.push(cell && (cell.v != null || cell.c) ? cloneCell(cell) : { v: "" });
    }
    out.push(row);
  }
  return out;
}

/** Paste a `cells` block with its top-left at `(topRow, topCol)`. */
export function pasteCells(
  model: WorkbookModel,
  sheetIdx: number,
  topRow: number,
  topCol: number,
  cells: Cell[][]
): WorkbookModel {
  const next = cloneModel(model);
  const s = next.sheets[sheetIdx];
  if (!s) return model;
  for (let i = 0; i < cells.length; i++) {
    const r = topRow + i;
    if (r < 0) continue;
    while (s.rows.length <= r) s.rows.push([]);
    for (let j = 0; j < cells[i].length; j++) {
      const c = topCol + j;
      if (c < 0) continue;
      while (s.rows[r].length <= c) s.rows[r].push({ v: "" });
      s.rows[r][c] = cloneCell(cells[i][j]);
    }
  }
  return next;
}

/** Clear the VALUE (and formula) of every cell in `rect`, keeping styles. */
export function clearRange(model: WorkbookModel, sheetIdx: number, rect: CellRect): WorkbookModel {
  const next = cloneModel(model);
  const s = next.sheets[sheetIdx];
  if (!s) return model;
  for (let r = rect.startRow; r <= rect.endRow; r++) {
    const row = s.rows[r];
    if (!row) continue;
    for (let c = rect.startCol; c <= rect.endCol; c++) {
      if (row[c]) {
        row[c].v = "";
        row[c].f = undefined;
      }
    }
  }
  return next;
}

/**
 * Shift an A1 merge range when rows/cols are inserted/deleted.
 * `idx` is the 0-based array index of the insertion point (for insert) or the
 * start of the deleted block (for delete). `delta` is +N for insert, -N for
 * delete. `axis` is "row" or "col". Returns null when the merge collapses.
 */
function shiftMerge(
  merge: string,
  axis: "row" | "col",
  idx: number,
  delta: number
): string | null {
  const p = parseRange(merge);
  if (!p) return null;
  const startRaw = axis === "row" ? p.start.row - 1 : p.start.col;
  const endRaw = axis === "row" ? p.end.row - 1 : p.end.col;
  let start = startRaw;
  let end = endRaw;
  if (delta > 0) {
    // insert `delta` at `idx`
    if (start >= idx) {
      start += delta;
      end += delta;
    } else if (end >= idx) {
      end += delta; // insertion splits/extds inside the merge
    }
  } else {
    // delete `-delta` starting at `idx`
    const count = -delta;
    if (end < idx) {
      // unchanged
    } else if (start >= idx + count) {
      start += delta;
      end += delta;
    } else if (start >= idx && start < idx + count) {
      // start row/col removed
      if (end <= idx + count - 1) return null; // whole merge deleted
      start = idx;
      end += delta;
    } else {
      // start < idx but end inside deleted block
      end = idx - 1;
      if (end < start) return null;
    }
  }
  if (end < start) return null;

  const sr = axis === "row" ? start + 1 : start;
  const er = axis === "row" ? end + 1 : end;
  if (axis === "row") {
    return `${indexToCol(p.start.col)}${sr}:${indexToCol(p.end.col)}${er}`;
  }
  return `${indexToCol(start)}${p.start.row}:${indexToCol(end)}${p.end.row}`;
}

function remapMerges(merges: string[] | undefined, axis: "row" | "col", idx: number, delta: number): string[] {
  const out: string[] = [];
  for (const m of merges ?? []) {
    const s = shiftMerge(m, axis, idx, delta);
    if (s) out.push(s);
  }
  return out;
}

/** Insert `count` empty rows at 0-based array index `idx`. */
export function insertRows(model: WorkbookModel, sheetIdx: number, idx: number, count: number): WorkbookModel {
  const next = cloneModel(model);
  const s = next.sheets[sheetIdx];
  if (!s) return model;
  for (let i = 0; i < count; i++) s.rows.splice(idx, 0, []);
  s.merges = remapMerges(s.merges, "row", idx, count);
  return next;
}

/** Insert `count` empty columns at 0-based array index `idx`. */
export function insertCols(model: WorkbookModel, sheetIdx: number, idx: number, count: number): WorkbookModel {
  const next = cloneModel(model);
  const s = next.sheets[sheetIdx];
  if (!s) return model;
  for (const row of s.rows) {
    for (let i = 0; i < count; i++) row.splice(idx, 0, { v: "" });
  }
  s.merges = remapMerges(s.merges, "col", idx, count);
  return next;
}

/** Delete `count` rows starting at 0-based array index `idx`. */
export function deleteRows(model: WorkbookModel, sheetIdx: number, idx: number, count: number): WorkbookModel {
  const next = cloneModel(model);
  const s = next.sheets[sheetIdx];
  if (!s) return model;
  s.rows.splice(idx, count);
  s.merges = remapMerges(s.merges, "row", idx, -count);
  return next;
}

/** Delete `count` columns starting at 0-based array index `idx`. */
export function deleteCols(model: WorkbookModel, sheetIdx: number, idx: number, count: number): WorkbookModel {
  const next = cloneModel(model);
  const s = next.sheets[sheetIdx];
  if (!s) return model;
  for (const row of s.rows) row.splice(idx, count);
  s.merges = remapMerges(s.merges, "col", idx, -count);
  return next;
}

/** Find a cell's A1 ref (1-based). */
export function refToString(row: number, col: number): string {
  return `${indexToCol(col)}${row + 1}`;
}

/** Resolve an A1 ref to 0-based {row,col}; null when invalid. */
export function a1ToIdx(ref: string): { row: number; col: number } | null {
  const p = parseA1(ref);
  if (!p) return null;
  return { row: p.row - 1, col: p.col };
}
