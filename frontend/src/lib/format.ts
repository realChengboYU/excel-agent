/**
 * Formatting + sheet helpers (pure, immutable).
 * `setCellFormat` applies a partial `CellStyle` to every cell in a range.
 * `duplicateSheet` clones the active sheet under a new name.
 */

import type { Cell, CellStyle, WorkbookModel, ColorRef } from "./workbookModel";

function cloneModel(m: WorkbookModel): WorkbookModel {
  return JSON.parse(JSON.stringify(m));
}

/** Merge a partial style into a cell's existing style (preserves other fields). */
function withStyle(cell: Cell | undefined, fmt: Partial<CellStyle>): Cell {
  const base: Cell = cell ? { ...cell } : { v: "" };
  if (base.c || Object.keys(fmt).length > 0) {
    base.c = { ...(base.c ?? {}), ...fmt };
  }
  return base;
}

/** Apply `fmt` to every cell in `range` (0-based inclusive) of a sheet. */
export function setCellFormat(
  model: WorkbookModel,
  sheetIdx: number,
  range: { startRow: number; startCol: number; endRow: number; endCol: number },
  fmt: Partial<CellStyle>
): WorkbookModel {
  const next = cloneModel(model);
  const s = next.sheets[sheetIdx];
  if (!s) return model;
  for (let r = range.startRow; r <= range.endRow; r++) {
    while (s.rows.length <= r) s.rows.push([]);
    while (s.rows[r].length <= range.endCol) s.rows[r].push({ v: "" });
    for (let c = range.startCol; c <= range.endCol; c++) {
      s.rows[r][c] = withStyle(s.rows[r][c], fmt);
    }
  }
  return next;
}

/** Duplicate a sheet with a " 副本" suffix. */
export function duplicateSheet(model: WorkbookModel, sheetIdx: number): WorkbookModel {
  const next = cloneModel(model);
  const src = next.sheets[sheetIdx];
  if (!src) return model;
  const copy: WorkbookModel["sheets"][number] = JSON.parse(JSON.stringify(src));
  copy.name = `${copy.name} 副本`;
  next.sheets.push(copy);
  return next;
}

export type { ColorRef };
