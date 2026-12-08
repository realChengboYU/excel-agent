/**
 * Rough content-based column width / row height estimation for auto-fit.
 * Estimates the "printed width" of each line (CJK chars count ~2 units), then
 * maps units to pixels. Pure functions; dimension results are clamped.
 */

import type { Cell } from "./workbookModel";

/** Count print units for a line: CJK/full-width chars count as 2, ASCII 1. */
function lineUnits(text: string): number {
  let u = 0;
  for (const ch of text) {
    const code = ch.codePointAt(0) ?? 0;
    u += code > 0x2e7f ? 2 : 1;
  }
  return u;
}

/** Longest line (in units) across a column of cells, 0 when empty. */
export function colUnits(rows: Cell[][], col: number): number {
  let max = 0;
  for (let r = 0; r < rows.length; r++) {
    const v = rows[r]?.[col]?.v;
    if (v == null) continue;
    for (const line of String(v).split("\n")) max = Math.max(max, lineUnits(line));
  }
  return max;
}

/** Auto-fit a column width (px) from its content. Clamped [60, 420]. */
export function autofitColWidth(rows: Cell[][], col: number, fontPx = 13): number {
  const units = colUnits(rows, col);
  if (units === 0) return 100;
  const px = units * fontPx * 0.62 + 14;
  return Math.max(60, Math.min(420, Math.round(px)));
}

/** Auto-fit a row height (px) from its content and wrap width. Clamped [25, 240]. */
export function autofitRowHeight(rows: Cell[][], row: number, colWidthPx = 100, fontPx = 13): number {
  const rowCells = rows[row] ?? [];
  const lineHeight = fontPx + 5;
  let maxLines = 1;
  for (let c = 0; c < rowCells.length; c++) {
    const v = rowCells[c]?.v;
    if (v == null) continue;
    const text = String(v);
    const widthChars = Math.max(1, Math.floor(colWidthPx / (fontPx * 0.62)));
    let lines = 0;
    for (const seg of text.split("\n")) {
      lines += Math.max(1, Math.ceil(lineUnits(seg) / widthChars));
    }
    maxLines = Math.max(maxLines, lines);
  }
  const px = maxLines * lineHeight + 6;
  return Math.max(25, Math.min(240, Math.round(px)));
}
