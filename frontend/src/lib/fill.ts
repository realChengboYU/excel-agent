/**
 * Fill-handle logic. Drags a source rectangular selection in one direction and
 * writes the destination cells: copies the source values (block repeat) or, for
 * a single-row / single-column all-numeric source, extends an arithmetic series.
 * Pure and immutable.
 */

import type { Cell, WorkbookModel, SheetModel } from "./workbookModel";
import type { CellRect } from "./editOps";
import { copyRange } from "./editOps";

function cloneCell(c: Cell | undefined): Cell {
  if (!c) return { v: "" };
  return { ...c, c: c.c ? JSON.parse(JSON.stringify(c.c)) : undefined };
}

/** Detect an arithmetic step across a numeric segment; null when not linear. */
function inferStep(values: number[]): number | null {
  if (values.length < 2) return null;
  const d = values[1] - values[0];
  return Number.isFinite(d) ? d : null;
}

/** The next values after `values` when filling; falls back to copying when not a series. */
export function fillSeries(values: unknown[]): unknown[] {
  if (values.length === 0) return [];
  const nums = values as unknown[];
  if (nums.every((v) => typeof v === "number" && Number.isFinite(v))) {
    const numbers = nums as number[];
    const d = inferStep(numbers);
    if (d !== null) {
      const last = numbers[numbers.length - 1];
      const out: number[] = [];
      for (let i = 1; i <= numbers.length; i++) out.push(last + d * i);
      return out;
    }
  }
  return nums.map((v) => v);
}

/** Determine the fill direction: 0 none, 1 down, 2 right, 3 up, 4 left. */
function fillDir(src: CellRect, dst: CellRect): number {
  if (dst.startRow === src.startRow && dst.endCol === src.endCol && dst.endRow > src.endRow) return 1;
  if (dst.startRow === src.startRow && dst.endRow === src.endRow && dst.endCol > src.endCol) return 2;
  if (dst.startCol === src.startCol && dst.endCol === src.endCol && dst.startRow < src.startRow) return 3;
  if (dst.startRow === src.startRow && dst.endRow === src.endRow && dst.startCol < src.startCol) return 4;
  return 0;
}

/**
 * Fill `dstRect` from the cells of `srcRect`. `dstRect` must include `srcRect`.
 * Returns a NEW `WorkbookModel`; the source cells are left untouched.
 */
export function applyFill(
  model: WorkbookModel,
  sheetIdx: number,
  srcRect: CellRect,
  dstRect: CellRect
): WorkbookModel {
  const sheet: SheetModel | undefined = model.sheets[sheetIdx];
  if (!sheet) return model;
  const dir = fillDir(srcRect, dstRect);
  const src = copyRange(sheet, srcRect);
  const next: WorkbookModel = JSON.parse(JSON.stringify(model));
  const s = next.sheets[sheetIdx];

  const writeCell = (r: number, c: number, cell: Cell) => {
    while (s.rows.length <= r) s.rows.push([]);
    while (s.rows[r].length <= c) s.rows[r].push({ v: "" });
    s.rows[r][c] = cloneCell(cell);
  };

  if (dir === 0) {
    // No clean single-axis fill: just repeat the block within dst.
    const h = srcRect.endRow - srcRect.startRow + 1;
    const w = srcRect.endCol - srcRect.startCol + 1;
    for (let r = dstRect.startRow; r <= dstRect.endRow; r++) {
      for (let c = dstRect.startCol; c <= dstRect.endCol; c++) {
        const sr = srcRect.startRow + ((r - srcRect.startRow) % h);
        const sc = srcRect.startCol + ((c - srcRect.startCol) % w);
        if (r >= srcRect.startRow && r <= srcRect.endRow && c >= srcRect.startCol && c <= srcRect.endCol) continue;
        writeCell(r, c, src[sr - srcRect.startRow][sc - srcRect.startCol]);
      }
    }
    return next;
  }

  if (dir === 1) {
    // Fill down: for each column, treat the source row-segment as a series.
    const h = srcRect.endRow - srcRect.startRow + 1;
    const w = srcRect.endCol - srcRect.startCol + 1;
    for (let ci = 0; ci < w; ci++) {
      const c = srcRect.startCol + ci;
      // gather source column values (top -> bottom) for this column offset
      const colValues: unknown[] = [];
      for (let ri = 0; ri < h; ri++) colValues.push(src[ri][ci].v);
      const series = fillSeries(colValues);
      let k = 0;
      for (let r = srcRect.endRow + 1; r <= dstRect.endRow; r++) {
        const value = series[k % series.length];
        writeCell(r, c, { v: value });
        k++;
      }
    }
    return next;
  }

  if (dir === 2) {
    // Fill right
    const h = srcRect.endRow - srcRect.startRow + 1;
    const w = srcRect.endCol - srcRect.startCol + 1;
    for (let ri = 0; ri < h; ri++) {
      const r = srcRect.startRow + ri;
      const rowValues: unknown[] = [];
      for (let ci = 0; ci < w; ci++) rowValues.push(src[ri][ci].v);
      const series = fillSeries(rowValues);
      let k = 0;
      for (let c = srcRect.endCol + 1; c <= dstRect.endCol; c++) {
        const value = series[k % series.length];
        writeCell(r, c, { v: value });
        k++;
      }
    }
    return next;
  }

  // dir 3 / 4 (up / left): treat analogously with reversed series.
  if (dir === 3) {
    const w = srcRect.endCol - srcRect.startCol + 1;
    for (let ci = 0; ci < w; ci++) {
      const c = srcRect.startCol + ci;
      const colValues: unknown[] = [];
      for (let ri = srcRect.startRow; ri <= srcRect.endRow; ri++) colValues.push(sheet.rows[ri]?.[c]?.v);
      const series = fillSeries(colValues);
      let k = series.length;
      for (let r = srcRect.startRow - 1; r >= dstRect.startRow; r--) {
        const value = series[((k % series.length) + series.length) % series.length];
        writeCell(r, c, { v: value });
        k++;
      }
    }
    return next;
  }

  const h = srcRect.endRow - srcRect.startRow + 1;
  for (let ri = 0; ri < h; ri++) {
    const r = srcRect.startRow + ri;
    const rowValues: unknown[] = [];
    for (let ci = srcRect.startCol; ci <= srcRect.endCol; ci++) rowValues.push(sheet.rows[r]?.[ci]?.v);
    const series = fillSeries(rowValues);
    let k = series.length;
    for (let c = srcRect.startCol - 1; c >= dstRect.startCol; c--) {
      const value = series[((k % series.length) + series.length) % series.length];
      writeCell(r, c, { v: value });
      k++;
    }
  }
  return next;
}
