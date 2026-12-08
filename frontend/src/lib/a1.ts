/**
 * Pure A1 spreadsheet addressing helpers.
 *
 * All refs use zero-based row/col: "A1" => { row: 1, col: 0 }.
 * A `$` absolute marker on a cell ref is stripped. `B3:C5` ranges are
 * handled by `parseRange`; full-column refs like "C:C" are handled by
 * `parseColumn`. This module has no DOM or Univer dependencies.
 */

/** Convert a zero-based column index to a column letter: 0 -> "A", 26 -> "AA". */
export function indexToCol(col: number): string {
  let n = Math.floor(col) + 1;
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Convert a column letter to a zero-based index: "AA" -> 26. Returns null for invalid. */
export function colToIndex(a: string): number | null {
  if (typeof a !== "string" || !/^[A-Za-z]+$/.test(a)) return null;
  let value = 0;
  for (const ch of a.toUpperCase()) {
    value = value * 26 + (ch.charCodeAt(0) - 64);
  }
  return value - 1;
}

/** Parse a single A1 cell into 0-indexed { row, col }. "$B$3" -> { row: 3, col: 1 }. Returns null for invalid refs. */
export function parseA1(cell: string): { row: number; col: number } | null {
  if (typeof cell !== "string") return null;
  const cleaned = cell.replace(/\$/g, "");
  const m = /^([A-Za-z]+)(\d+)$/.exec(cleaned);
  if (!m) return null;
  const col = colToIndex(m[1]);
  if (col === null) return null;
  const row = parseInt(m[2], 10);
  return { row, col };
}

/**
 * Parse an A1 range like "A1:C3" into 0-indexed start/end refs. A single A1
 * cell (e.g. "B2") is treated as a 1x1 range. Returns null if either endpoint
 * is invalid.
 */
export function parseRange(
  range: string
): { start: { row: number; col: number }; end: { row: number; col: number } } | null {
  if (typeof range !== "string") return null;
  const parts = range.split(":");
  if (parts.length === 1) {
    const cell = parseA1(parts[0]);
    if (!cell) return null;
    return { start: cell, end: cell };
  }
  if (parts.length !== 2) return null;
  const start = parseA1(parts[0]);
  const end = parseA1(parts[1]);
  if (!start || !end) return null;
  return { start, end };
}

/** Parse a column reference to a zero-based index. Accepts a bare letter ("C" -> 2) or a full-column range ("C:C" -> 2). Returns null for invalid. */
export function parseColumn(a: string): number | null {
  if (typeof a !== "string") return null;
  const first = a.split(":")[0];
  return colToIndex(first);
}
