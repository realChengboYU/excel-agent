/**
 * SheetJS import/export + validation report.
 *
 * Import/export around the pure adapters in `./workbookAdapter`. The mapping
 * and comparison logic (`sheetJSToModel`, `modelToSheetJS`, `buildValidationReport`,
 * `exportCsv`) is pure (no DOM, no `File`/`ArrayBuffer`), and is exercised
 * directly by the vitest suite. `importFile`/`exportXlsx` are thin browser
 * wrappers around those pure functions.
 */

import * as XLSX from "xlsx";
import type { WorkbookModel, SheetModel } from "./workbookModel";
import { indexToCol } from "./a1";
import { sheetJSToModel, modelToSheetJS } from "./workbookAdapter";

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
  importedWb: XLSX.WorkBook,
  model: WorkbookModel
): ValidationReport {
  const importedNames = importedWb.SheetNames ?? [];
  const modelNames = model.sheets.map((s) => s.name);

  const perSheet = importedNames.map((name) => {
    const ws = importedWb.Sheets[name];
    const importedRows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null }) as unknown[][];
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
 * Browser import: read a `File` as an ArrayBuffer, parse it into a workbook,
 * map it to a model, and build a validation report. Throws on unparseable
 * input.
 */
export async function importFile(
  file: File
): Promise<{ model: WorkbookModel; imported: SheetModel[]; report: ValidationReport }> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array", cellStyles: true });
  const { model, imported } = sheetJSToModel(wb);
  const report = buildValidationReport(wb, model);
  return { model, imported, report };
}

/**
 * Browser export: build a SheetJS workbook from the model and trigger a
 * download via `XLSX.writeFile`.
 */
export function exportXlsx(model: WorkbookModel): void {
  XLSX.writeFile(modelToSheetJS(model), "workbook.xlsx", {
    bookType: "xlsx",
    cellStyles: true,
  });
}

export { sheetJSToModel, modelToSheetJS } from "./workbookAdapter";
