/**
 * Pure geometry helpers for the hand-written virtualized spreadsheet grid.
 *
 * The grid lays cells out with absolutely-positioned divs. Column widths and
 * row heights are stored in **pixels** (our import already normalises them).
 * We build a prefix-sum offset array once, then binary-search the visible
 * window for a scroll position, so we only render the cells on screen.
 *
 * This module is pure TypeScript (no DOM, no React, no Univer) and is unit
 * testable.
 */

/** Default pixel sizes used when a column/row has no explicit size. */
export const DEFAULT_COL_PX = 100;
export const DEFAULT_ROW_PX = 25;

/**
 * Build a prefix-sum array of the given sizes (0-based) falling back to
 * `defaultSize`. Returns `number[]` of length `count + 1` where `out[i]` is the
 * left/top edge of item `i` and `out[i + 1] - out[i]` is its size.
 */
export function offsetPrefixSum(
  sizes: Record<number, number> | undefined,
  count: number,
  defaultSize: number
): number[] {
  const out = new Array<number>(count + 1);
  out[0] = 0;
  for (let i = 0; i < count; i++) {
    out[i + 1] = out[i] + (sizes?.[i] ?? defaultSize);
  }
  return out;
}

/** First visible index whose right/top edge is beyond `scrollPos`. */
export function findVisibleStart(offsets: number[], scrollPos: number): number {
  let lo = 0;
  let hi = offsets.length - 2;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (offsets[mid + 1] < scrollPos) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** Last visible index whose left/bottom edge is within `scrollPos + viewport`. */
export function findVisibleEnd(offsets: number[], scrollPos: number, viewportSize: number): number {
  let lo = 0;
  let hi = offsets.length - 2;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (offsets[mid] <= scrollPos + viewportSize) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

/** Zero-based column index -> column letters (0 -> "A", 26 -> "AA"). */
export function colToLetter(col: number): string {
  let n = Math.floor(col) + 1;
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Column letters -> zero-based index ("AA" -> 26). Returns -1 on invalid input. */
export function letterToCol(letters: string): number {
  if (!/^[A-Za-z]+$/.test(letters)) return -1;
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col - 1;
}

/** A zero-based inclusive rectangle. */
export interface GridRect {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

/** Normalise a rect so start <= end on both axes. */
export function normalizeRect(rect: GridRect): GridRect {
  return {
    startRow: Math.min(rect.startRow, rect.endRow),
    startCol: Math.min(rect.startCol, rect.endCol),
    endRow: Math.max(rect.startRow, rect.endRow),
    endCol: Math.max(rect.startCol, rect.endCol),
  };
}

/** Does `(row, col)` fall inside `rect` (inclusive)? */
export function isInRect(row: number, col: number, rect: GridRect): boolean {
  return row >= rect.startRow && row <= rect.endRow && col >= rect.startCol && col <= rect.endCol;
}

/** Do two rects intersect (inclusive)? */
export function rectsIntersect(a: GridRect, b: GridRect): boolean {
  return (
    a.startRow <= b.endRow &&
    a.endRow >= b.startRow &&
    a.startCol <= b.endCol &&
    a.endCol >= b.startCol
  );
}

/**
 * Build merge rects from a sheet's A1 merge strings (e.g. `["A1:F1"]`).
 * Returns zero-based inclusive rects, sorted by (startRow, startCol).
 * Uses the 0-based, end-INCLUSIVE convention of this grid.
 */
export function parseMerges(merges: string[] | undefined): GridRect[] {
  if (!merges) return [];
  const out: GridRect[] = [];
  for (const a1 of merges) {
    const m = /^\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+)$/.exec(a1.trim());
    if (!m) continue;
    const sc = letterToCol(m[1]);
    const sr = parseInt(m[2], 10) - 1;
    const ec = letterToCol(m[3]);
    const er = parseInt(m[4], 10) - 1;
    if (sc < 0 || ec < 0 || sr < 0 || er < 0) continue;
    out.push(normalizeRect({ startRow: sr, startCol: sc, endRow: er, endCol: ec }));
  }
  out.sort((a, b) => a.startRow - b.startRow || a.startCol - b.startCol);
  return out;
}

/**
 * Given a list of merge rects, return the master (top-left) rect that contains
 * `(row, col)`, or `undefined` if the cell is not part of a merge.
 */
export function findMergeAt(merges: GridRect[], row: number, col: number): GridRect | undefined {
  for (const rect of merges) {
    if (isInRect(row, col, rect)) return rect;
  }
  return undefined;
}

/** Build a lookup: for each cell inside a merge, point to the master rect. */
export function buildMergeLookup(merges: GridRect[]): Map<string, GridRect> {
  const map = new Map<string, GridRect>();
  for (const rect of merges) {
    for (let r = rect.startRow; r <= rect.endRow; r++) {
      for (let c = rect.startCol; c <= rect.endCol; c++) {
        map.set(`${r},${c}`, rect);
      }
    }
  }
  return map;
}
