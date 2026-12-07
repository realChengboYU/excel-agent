/**
 * SheetJS -> WorkbookModel / WorkbookModel -> SheetJS adapters.
 *
 * Pure TypeScript: no DOM, no Univer. Uses the `xlsx` (SheetJS Community
 * Edition) runtime helpers to convert between a parsed `XLSX.WorkBook` and the
 * app's `WorkbookModel` / `SheetModel` / `Cell` shapes.
 *
 * Row semantics (shared with `./workbookModel`): `rows` is a 0-indexed
 * `Cell[][]`, so `rows[r][c]` maps to Excel cell at row `r + 1`, column `c`.
 */

import * as XLSX from "xlsx";
import type { WorkbookModel, SheetModel, Cell } from "./workbookModel";

/** Drop trailing rows that are entirely empty (every value null/undefined). */
function dropEmptyTrailingRows(aoa: unknown[][]): unknown[][] {
  let end = aoa.length;
  while (end > 0) {
    const row = aoa[end - 1];
    const empty = row.every((v) => v == null);
    if (!empty) break;
    end--;
  }
  return aoa.slice(0, end);
}

/**
 * Read an `XLSX.WorkBook` into a `WorkbookModel` (normalized `model`) plus the
 * raw `imported` sheets. Both share the same row order and cell positions; a
 * value is wrapped as `{ v }`. Empty trailing rows are dropped.
 */
export function sheetJSToModel(
  wb: XLSX.WorkBook
): { model: WorkbookModel; imported: SheetModel[] } {
  const names = wb.SheetNames ?? [];
  const imported: SheetModel[] = names.map((name) => {
    const ws = wb.Sheets[name];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null }) as unknown[][];
    const cleaned = dropEmptyTrailingRows(aoa);
    const rows: Cell[][] = cleaned.map((row) => row.map((v) => ({ v })));
    return { name, rows };
  });

  const model: WorkbookModel = {
    sheets: imported,
    activeSheet: 0,
  };

  return { model, imported };
}

/**
 * Build an `XLSX.WorkBook` from a `WorkbookModel`. Cells whose formula `f`
 * starts with `=` are written as formula cells (`{ f }`); all other cells are
 * written as their value `v`.
 */
export function modelToSheetJS(model: WorkbookModel): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  for (const sheet of model.sheets) {
    const aoa = sheet.rows.map((row) =>
      row.map((cell): unknown => (cell.f && cell.f.startsWith("=") ? { f: cell.f } : cell.v))
    );
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, sheet.name);
  }
  return wb;
}
