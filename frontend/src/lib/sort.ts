/**
 * Multi-level sort over a rectangular range of a sheet's rows. Sorts the rows
 * in `range` in place on a copy, by each level in order (stable). Pure.
 */

import type { Cell, CellStyle, WorkbookModel } from "./workbookModel";

export interface SortLevel {
  col: number; // 0-based
  dir: "asc" | "desc";
}

function compareValues(a: unknown, b: unknown): number {
  if (a == null && b == null) return 0;
  if (a == null) return 1;
  if (b == null) return -1;
  if (typeof a === "number" && typeof b === "number") return a - b;
  if (typeof a === "number") return -1;
  if (typeof b === "number") return 1;
  return String(a).localeCompare(String(b), undefined, { numeric: true });
}

function sortRows(data: Cell[][], levels: SortLevel[]): Cell[][] {
  const arr = data.map((row) => row.slice());
  arr.sort((a, b) => {
    for (const lv of levels) {
      const cmp = compareValues(a[lv.col]?.v, b[lv.col]?.v);
      if (cmp !== 0) return lv.dir === "asc" ? cmp : -cmp;
    }
    return 0;
  });
  return arr;
}

/** Sort `range` (0-based inclusive) of a sheet. `hasHeader` skips the first row. */
export function sortRange(
  model: WorkbookModel,
  sheetIdx: number,
  rect: { startRow: number; endRow: number },
  levels: SortLevel[],
  hasHeader: boolean
): WorkbookModel {
  const sheet = model.sheets[sheetIdx];
  if (!sheet || levels.length === 0) return model;
  const start = rect.startRow;
  const end = Math.min(rect.endRow, sheet.rows.length - 1);
  if (start < 0 || start > end) return model;
  const headerEnd = hasHeader ? start : start - 1; // header stays at `start`
  const bodyStart = hasHeader ? start + 1 : start;
  if (bodyStart > end) return model;

  const rowsCopy = sheet.rows.map((r) => r.slice());
  const body = rowsCopy.slice(bodyStart, end + 1);
  const sorted = sortRows(body, levels);
  for (let i = 0; i < sorted.length; i++) rowsCopy[bodyStart + i] = sorted[i];

  const next: WorkbookModel = JSON.parse(JSON.stringify(model));
  next.sheets[sheetIdx].rows = rowsCopy;
  return next;
}

/** Sort an entire selection by a single column (quick sort). */
export function quickSort(
  model: WorkbookModel,
  sheetIdx: number,
  rect: { startRow: number; endRow: number },
  col: number,
  dir: "asc" | "desc",
  hasHeader: boolean
): WorkbookModel {
  return sortRange(model, sheetIdx, rect, [{ col, dir }], hasHeader);
}

// export a no-op to satisfy unused import guard in some bundlers
export type { CellStyle };
