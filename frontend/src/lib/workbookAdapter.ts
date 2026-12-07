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
import { LocaleType } from "@univerjs/presets";
import type { IWorkbookData, IWorksheetData, ICellData, IStyleData } from "@univerjs/presets";
import type { WorkbookModel, SheetModel, Cell } from "./workbookModel";

/**
 * Convert a single app `Cell` (`{ v, f, c }`) into Univer `ICellData`.
 *
 * Formula cells (`f` starting with `=`) are written as `{ f }` only, matching
 * Univer's `setValue`/`ICellData` semantics (a formula stores its source in `f`
 * and lets the engine compute `v`). Plain cells write their value `v`. The
 * model's `c` style (`bold` / `numFmt`) maps into `ICellData.s`.
 */
function cellToUniver(cell: Cell): ICellData {
  const out: ICellData = {};
  if (typeof cell.f === "string" && cell.f.startsWith("=")) {
    out.f = cell.f;
  } else if (cell.v !== undefined && cell.v !== null) {
    out.v = cell.v as string | number | boolean;
  }
  if (cell.c) {
    const s: Record<string, unknown> = {};
    if (cell.c.bold) s.bl = 1;
    if (typeof cell.c.numFmt === "string" && cell.c.numFmt.length > 0) {
      s.n = { pattern: cell.c.numFmt };
    }
    if (Object.keys(s).length > 0) out.s = s as IStyleData;
  }
  return out;
}

/**
 * Convert a `WorkbookModel` into Univer's `IWorkbookData` snapshot shape.
 *
 * Univer's `IWorksheetData.cellData` is an `IObjectMatrixPrimitiveType<ICellData>`
 * — a two-level object keyed by zero-based row, then zero-based column
 * (`{ [row]: { [col]: ICellData } }`). The task brief describes A1-string keys;
 * the installed `IWorksheetData` type uses numeric matrix keys, which is the
 * shape Univer's loaders actually consume, so `modelToUniver` produces that.
 */
export function modelToUniver(model: WorkbookModel): IWorkbookData {
  const workbookId = `wb-${Date.now().toString(36)}`;
  const sheetOrder: string[] = [];
  const sheets: Record<string, Partial<IWorksheetData>> = {};
  const styles: Record<string, IStyleData | null> = {};

  model.sheets.forEach((sheet, index) => {
    const sheetId = `sheet-${index + 1}`;
    sheetOrder.push(sheetId);

    const rowCount = sheet.rows.length;
    const columnCount = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);

    const cellData: Record<number, Record<number, ICellData>> = {};
    sheet.rows.forEach((row, r) => {
      row.forEach((cell, c) => {
        const d = cellToUniver(cell);
        if (d.v !== undefined || d.f !== undefined || d.s !== undefined) {
          (cellData[r] ??= {})[c] = d;
        }
      });
    });

    sheets[sheetId] = {
      id: sheetId,
      name: sheet.name,
      rowCount,
      columnCount,
      cellData,
    };
  });

  return {
    id: workbookId,
    name: "Workbook",
    appVersion: "1.6.3",
    locale: LocaleType.ZH_CN,
    styles,
    sheetOrder,
    sheets,
  };
}

/** Whether a cell has no stored value and no formula. */
function isEmptyCell(cell: Cell): boolean {
  return cell.v == null && cell.f == null;
}

/** Drop trailing fully-empty rows, then trailing fully-empty columns, so the
 *  model only reflects populated data (mirrors `dropEmptyTrailingRows`). */
function trimGrid(rows: Cell[][]): Cell[][] {
  let rowEnd = rows.length;
  while (rowEnd > 0 && rows[rowEnd - 1].every(isEmptyCell)) rowEnd--;
  const kept = rows.slice(0, rowEnd);

  let colEnd = 0;
  for (const row of kept) {
    let c = row.length;
    while (c > 0 && isEmptyCell(row[c - 1])) c--;
    colEnd = Math.max(colEnd, c);
  }

  return kept.map((row) => row.slice(0, colEnd));
}

/**
 * Resolve a cell's Univer style reference (`cd.s`) into the app's `Cell.c`.
 *
 * Univer's `ICellData.s` is `IStyleData | string`: `modelToUniver` writes an
 * inline `IStyleData` object, while the live engine's snapshot serializer
 * (`wb.save()`) stores a style-id string that points into the workbook-level
 * `styles` map. Handle both. Read back the fields the model carries — bold
 * (`bl`) and number format (`n.pattern`).
 */
function styleToCellStyle(
  s: IStyleData | string | null | undefined | void,
  styles: Record<string, IStyleData | null | undefined | void>
): Cell["c"] | undefined {
  const style = typeof s === "string" ? styles[s] : s;
  if (!style) return undefined;
  const out: NonNullable<Cell["c"]> = {};
  if (style.bl) out.bold = Boolean(style.bl);
  if (style.n?.pattern) out.numFmt = style.n.pattern;
  return Object.keys(out).length > 0 ? out : undefined;
}

/**
 * Convert a Univer `IWorkbookData` snapshot back into a `WorkbookModel`.
 *
 * Reads each sheet's `cellData` matrix back into `Cell[][]` rows and trims
 * trailing empty rows/columns so the model only reflects populated data. The
 * active sheet index is not part of the workbook snapshot; callers that need it
 * should set it on the returned model (the live `ExcelWorkbook` does so).
 */
export function univerToModel(data: IWorkbookData): WorkbookModel {
  const styles = data.styles ?? {};
  const sheets: SheetModel[] = data.sheetOrder.map((sheetId) => {
    const ws = data.sheets[sheetId];
    const name = ws?.name ?? sheetId;
    const rowCount = ws?.rowCount ?? 0;
    const columnCount = ws?.columnCount ?? 0;
    const cellData = ws?.cellData ?? {};

    const rows: Cell[][] = [];
    for (let r = 0; r < rowCount; r++) {
      const rowCells = cellData[r] ?? {};
      const row: Cell[] = [];
      for (let c = 0; c < columnCount; c++) {
        const cd = rowCells[c];
        if (!cd) {
          row.push({ v: null });
        } else {
          const style = styleToCellStyle(cd.s, styles);
          const cell: Cell = { v: cd.v ?? null, f: cd.f ?? undefined };
          if (style) cell.c = style;
          row.push(cell);
        }
      }
      rows.push(row);
    }

    return { name, rows: trimGrid(rows) };
  });

  return { sheets, activeSheet: 0 };
}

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
