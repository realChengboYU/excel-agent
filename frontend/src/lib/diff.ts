import type { SheetModel } from "./workbookModel";
import { indexToCol } from "./a1";

/** A single changed cell across a before/after workbook snapshot. */
export interface DiffEntry {
  sheet: string;
  a1: string;
  before: unknown;
  after: unknown;
}

/** Diff two snapshots (matched by sheet name) and return every cell whose
 *  `v` changed, in A1 coordinates with before/after values. */
export function diffSheets(
  beforeSheets: SheetModel[],
  afterSheets: SheetModel[]
): DiffEntry[] {
  const out: DiffEntry[] = [];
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
        if (bv !== av) {
          out.push({ sheet: before.name, a1: `${indexToCol(c)}${r + 1}`, before: bv, after: av });
        }
      }
    }
  }
  return out;
}
