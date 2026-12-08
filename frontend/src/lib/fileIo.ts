/**
 * ExcelJS import/export + validation report.
 *
 * Import/export around the pure adapters in `./workbookAdapter`. The mapping
 * and comparison logic (`excelJSToModel`, `modelToExcelJS`, `buildValidationReport`,
 * `exportCsv`) is pure (no DOM, no `File`/`ArrayBuffer`), and is exercised
 * directly by the vitest suite. `importFile`/`exportXlsx` are thin browser
 * wrappers around those pure functions.
 */

import ExcelJS from "exceljs";
import type { Workbook as ExcelWorkbook } from "exceljs";
import type { WorkbookModel, SheetModel } from "./workbookModel";
import { indexToCol } from "./a1";
import {
  excelJSToModel,
  modelToExcelJS,
  readSheetValues,
  readSheetPixelDimensions,
  applyPixelDimensions,
} from "./workbookAdapter";
import { applyStylesFromOoxml, materializeThemeColors } from "./ooxmlStyles";

/** Result of comparing an imported workbook against a workbook model. */
export type ValidationReport = {
  sheetNamesMatch: boolean;
  perSheet: {
    name: string;
    rows: number;
    mismatches: { cell: string; expected: string; actual: string }[];
  }[];
};

/** Compare two cell values for the report; null/undefined are treated as equal. */
function valuesEqual(a: unknown, b: unknown): boolean {
  if (a == null && b == null) return true;
  if (a == null || b == null) return false;
  return a === b;
}

/** Render a cell value as a comparison string. */
function cellString(v: unknown): string {
  return v == null ? "" : String(v);
}

/** Compare the imported grid against the model grid, collecting A1 mismatches. */
function compareGrid(importedRows: unknown[][], modelRows: SheetModel["rows"]): ValidationReport["perSheet"][number]["mismatches"] {
  const mismatches: ValidationReport["perSheet"][number]["mismatches"] = [];
  const maxRows = Math.max(importedRows.length, modelRows.length);

  for (let r = 0; r < maxRows; r++) {
    const iRow = importedRows[r] ?? [];
    const mRow = modelRows[r] ?? [];
    const maxCols = Math.max(iRow.length, mRow.length);

    for (let c = 0; c < maxCols; c++) {
      const iVal = iRow[c] ?? null;
      const mVal = mRow[c]?.v ?? null;
      if (!valuesEqual(iVal, mVal)) {
        mismatches.push({
          cell: `${indexToCol(c)}${r + 1}`,
          expected: cellString(iVal),
          actual: cellString(mVal),
        });
      }
    }
  }

  return mismatches;
}

/** Whether two name lists are identical, in order. */
function namesMatch(a: string[], b: string[]): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) {
    if (a[i] !== b[i]) return false;
  }
  return true;
}

/**
 * Compare an imported workbook against the model, per sheet, without throwing.
 * Reports sheet-name mismatches and cell-level value mismatches (`expected` is
 * the imported value, `actual` is the model value).
 */
export function buildValidationReport(
  importedWb: ExcelWorkbook,
  model: WorkbookModel
): ValidationReport {
  const importedNames = importedWb.worksheets.map((ws) => ws.name);
  const modelNames = model.sheets.map((s) => s.name);

  const perSheet = importedNames.map((name) => {
    const ws = importedWb.getWorksheet(name);
    const importedRows = ws ? readSheetValues(ws) : [];
    const modelSheet = model.sheets.find((s) => s.name === name);
    const modelRows = modelSheet?.rows ?? [];
    return {
      name,
      rows: importedRows.length,
      mismatches: compareGrid(importedRows, modelRows),
    };
  });

  return { sheetNamesMatch: namesMatch(importedNames, modelNames), perSheet };
}

/** Escape a single CSV field: quote when it contains `,`, `"`, or a newline. */
function csvEscape(s: string): string {
  if (/[",\r\n]/.test(s)) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
}

/**
 * Render a workbook (or a named sheet) to CSV text. If `sheetName` is omitted,
 * the active sheet is used. Cells containing commas, quotes, or newlines are
 * quoted per RFC 4180.
 */
export function exportCsv(model: WorkbookModel, sheetName?: string): string {
  const sheet = sheetName
    ? model.sheets.find((s) => s.name === sheetName)
    : model.sheets[model.activeSheet];
  if (!sheet) return "";

  return sheet.rows
    .map((row) => row.map((cell) => csvEscape(String(cell?.v ?? ""))).join(","))
    .join("\n");
}

/**
 * Parse an xlsx `ArrayBuffer` into a model (+ validation report). Shared by
 * `importFile` (which reads a `File`) and `loadWorkbook` (which takes a buffer).
 */
export async function loadWorkbookFromBuffer(
  buf: ArrayBuffer
): Promise<{ model: WorkbookModel; imported: SheetModel[]; report: ValidationReport }> {
  const wb = new ExcelJS.Workbook();
  // ExcelJS `xlsx.load` accepts a Node `Buffer` (an `ArrayBuffer` subclass);
  // in the browser it accepts the raw `ArrayBuffer`, so pass it through.
  await wb.xlsx.load(buf as unknown as Buffer);
  const { model, imported } = excelJSToModel(wb);
  // Overwrite the model's column/row pixel geometry with the exact values the
  // file stores (`!cols[].wpx` / `!rows[].hpx`, read via SheetJS — the same
  // approach docentra uses). This keeps positions faithful regardless of the
  // workbook's default font, while ExcelJS still supplies values + styles.
  applyPixelDimensions(model, readSheetPixelDimensions(buf));
  // Replace the per-cell styles with the values read straight from the OOXML
  // (`xl/styles.xml` + each cell's `<c s="..">`), so fonts/sizes/colors/fills/
  // borders/alignment are restored 100% (symmetric with `modelToExcelJS`).
  await applyStylesFromOoxml(model, buf);
  // Resolve theme/indexed colours to explicit argb (keeping theme references),
  // so the display layer can paint themed fills / fonts / borders.
  await materializeThemeColors(model, buf);
  const report = buildValidationReport(wb, model);
  return { model, imported, report };
}

/**
 * Browser import: read a `File` as an ArrayBuffer, parse it into an ExcelJS
 * workbook, map it to a model, and build a validation report. Throws on
 * unparseable input.
 */
export async function importFile(
  file: File
): Promise<{ model: WorkbookModel; imported: SheetModel[]; report: ValidationReport }> {
  const buf = await file.arrayBuffer();
  return loadWorkbookFromBuffer(buf);
}

/**
 * Browser export: build an ExcelJS workbook from the model, write it to a
 * buffer, and trigger a download. Async because ExcelJS's `writeBuffer` is
 * async.
 */
export async function exportXlsx(model: WorkbookModel): Promise<void> {
  const buf = await buildXlsxBuffer(model);
  const blob = new Blob([buf], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "workbook.xlsx";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/** Serialize a model to an xlsx buffer (no download), for tests / reuse. */
export async function buildXlsxBuffer(model: WorkbookModel): Promise<ArrayBuffer> {
  const wb = modelToExcelJS(model);
  const buf = await wb.xlsx.writeBuffer();
  return buf as ArrayBuffer;
}

/** Browser save: write `model` to a downloadable `filename` and resolve. */
export async function saveWorkbook(model: WorkbookModel, filename = "workbook.xlsx"): Promise<void> {
  const buf = await buildXlsxBuffer(model);
  const blob = new Blob([buf], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/** Browser load: read a model from an xlsx `ArrayBuffer`. */
export const loadWorkbook = loadWorkbookFromBuffer;

export { excelJSToModel, modelToExcelJS } from "./workbookAdapter";
