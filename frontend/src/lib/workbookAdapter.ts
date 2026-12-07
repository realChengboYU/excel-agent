/**
 * SheetJS -> WorkbookModel / WorkbookModel -> SheetJS adapters.
 *
 * Pure TypeScript: no DOM, no Univer. Uses the `xlsx` (SheetJS Community
 * Edition) runtime helpers to convert between a parsed `XLSX.WorkBook` and the
 * app's `WorkbookModel` / `SheetModel` / `Cell` shapes.
 *
 * Row semantics (shared with `./workbookModel`): `rows` is a 0-indexed
 * `Cell[][]`, so `rows[r][c]` maps to Excel cell at row `r + 1`, column `c`.
 *
 * # Styles
 *
 * `Cell.c` (`CellStyle`) is mapped to Univer `IStyleData` (Univer UI) and to
 * SheetJS `cell.s`/`cell.z` (xlsx import/export).
 *
 * IMPORTANT (verified against SheetJS 0.18.5 CE at runtime, see task report):
 * the Community Edition exposes only the *number format* (`cell.z`) on write
 * and only the *fill* object on read (`cell.s`). It cannot write font
 * bold/italic/color, fill, alignment or borders back into the .xlsx, and it
 * does not surface font/alignment/border when reading. The `cell.s` object we
 * build in `modelToSheetJS` is best-effort: a compliant writer would use it,
 * but SheetJS CE drops it. The Univer round-trip preserves the full style set.
 */

import * as XLSX from "xlsx";
import { LocaleType, HorizontalAlign, VerticalAlign, BorderStyleTypes } from "@univerjs/presets";
import type { IWorkbookData, IWorksheetData, ICellData, IStyleData } from "@univerjs/presets";
import type { WorkbookModel, SheetModel, Cell, CellStyle } from "./workbookModel";

/* ------------------------------------------------------------------ */
/* Color normalization (single convention: `#RRGGBB`)                 */
/* ------------------------------------------------------------------ */

const hex2 = (n: number) => n.toString(16).padStart(2, "0").toUpperCase();

/**
 * Normalize any incoming color to `#RRGGBB`. Accepts `#RRGGBB`, raw `RRGGBB`,
 * 8-digit `AARRGGBB` (alpha dropped) and `rgb(r,g,b)` / `rgba(r,g,b,...)`.
 * Used symmetrically: SheetJS reads raw `RRGGBB`, Univer writes `#RRGGBB`.
 */
export function normalizeColor(value?: string | null | undefined | void): string | undefined {
  if (!value) return undefined;
  let s = value.trim();
  if (s.startsWith("#")) s = s.slice(1);
  const m = s.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/);
  if (m) {
    return `#${hex2(Number(m[1]))}${hex2(Number(m[2]))}${hex2(Number(m[3]))}`;
  }
  if (/^[0-9a-fA-F]{8}$/.test(s)) s = s.slice(2); // AARRGGBB -> drop alpha
  if (/^[0-9a-fA-F]{3}$/.test(s)) s = s.split("").map((ch) => ch + ch).join("");
  return `#${s.toUpperCase()}`;
}

/** `#RRGGBB` -> raw `RRGGBB` for SheetJS `color.rgb` (no leading `#`). */
function toSheetJSRgb(color?: string): string | undefined {
  const n = normalizeColor(color);
  return n ? n.slice(1) : undefined;
}

/* ------------------------------------------------------------------ */
/* Alignment / border maps (Univer enum values, verified in .d.ts)    */
/* ------------------------------------------------------------------ */

const HT_TO_UNIVER: Record<NonNullable<CellStyle["align"]>, number> = {
  left: HorizontalAlign.LEFT,
  center: HorizontalAlign.CENTER,
  right: HorizontalAlign.RIGHT,
};
const VT_TO_UNIVER: Record<NonNullable<CellStyle["valign"]>, number> = {
  top: VerticalAlign.TOP,
  middle: VerticalAlign.MIDDLE,
  bottom: VerticalAlign.BOTTOM,
};
const HT_TO_MODEL: Record<number, "left" | "center" | "right"> = {
  [HorizontalAlign.LEFT]: "left",
  [HorizontalAlign.CENTER]: "center",
  [HorizontalAlign.RIGHT]: "right",
};
const VT_TO_MODEL: Record<number, "top" | "middle" | "bottom"> = {
  [VerticalAlign.TOP]: "top",
  [VerticalAlign.MIDDLE]: "middle",
  [VerticalAlign.BOTTOM]: "bottom",
};

/* ------------------------------------------------------------------ */
/* CellStyle <-> Univer IStyleData                                     */
/* ------------------------------------------------------------------ */

/**
 * Convert a single app `Cell` (`{ v, f, c }`) into Univer `ICellData`.
 *
 * Formula cells (`f` starting with `=`) are written as `{ f }` only, matching
 * Univer's `setValue`/`ICellData` semantics (a formula stores its source in `f`
 * and lets the engine compute `v`). Plain cells write their value `v`. The
 * model's `c` style maps into `ICellData.s` (bold `bl`, italic `it`, number
 * format `n.pattern`, font color `cl`, fill `bg`, alignment `ht`/`vt`, border
 * `bd`).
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
    if (cell.c.italic) s.it = 1;
    if (typeof cell.c.numFmt === "string" && cell.c.numFmt.length > 0) {
      s.n = { pattern: cell.c.numFmt };
    }
    const color = normalizeColor(cell.c.color);
    if (color) s.cl = { rgb: color };
    const fill = normalizeColor(cell.c.fill);
    if (fill) s.bg = { rgb: fill };
    if (cell.c.align) s.ht = HT_TO_UNIVER[cell.c.align];
    if (cell.c.valign) s.vt = VT_TO_UNIVER[cell.c.valign];
    if (cell.c.border) s.bd = borderToUniver(cell.c.border);
    if (Object.keys(s).length > 0) out.s = s as IStyleData;
  }
  return out;
}

/** Model border flags -> Univer `bd` (each present side is a thin black line). */
function borderToUniver(border: NonNullable<CellStyle["border"]>): Record<string, unknown> {
  const bd: Record<string, unknown> = {};
  const side = { s: BorderStyleTypes.THIN, cl: { rgb: "#000000" } };
  if (border.top) bd.t = side;
  if (border.bottom) bd.b = side;
  if (border.left) bd.l = side;
  if (border.right) bd.r = side;
  return bd;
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
 * (`bl`), italic (`it`), number format (`n.pattern`), font color (`cl`),
 * fill (`bg`), alignment (`ht`/`vt`) and borders (`bd`).
 */
function styleToCellStyle(
  s: IStyleData | string | null | undefined | void,
  styles: Record<string, IStyleData | null | undefined | void>
): Cell["c"] | undefined {
  const style = typeof s === "string" ? styles[s] : s;
  if (!style) return undefined;
  const out: NonNullable<Cell["c"]> = {};
  if (style.bl) out.bold = Boolean(style.bl);
  if (style.it) out.italic = Boolean(style.it);
  if (style.n?.pattern) out.numFmt = style.n.pattern;
  const color = normalizeColor(style.cl?.rgb);
  if (color) out.color = color;
  const fill = normalizeColor(style.bg?.rgb);
  if (fill) out.fill = fill;
  if (style.ht) {
    const a = HT_TO_MODEL[style.ht as number];
    if (a) out.align = a;
  }
  if (style.vt) {
    const v = VT_TO_MODEL[style.vt as number];
    if (v) out.valign = v;
  }
  if (style.bd) {
    const border: NonNullable<Cell["c"]>["border"] = {};
    if (style.bd.t) border.top = true;
    if (style.bd.b) border.bottom = true;
    if (style.bd.l) border.left = true;
    if (style.bd.r) border.right = true;
    if (Object.keys(border).length > 0) out.border = border;
  }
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

/* ------------------------------------------------------------------ */
/* SheetJS <-> CellStyle                                              */
/* ------------------------------------------------------------------ */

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
 * Read a SheetJS cell's number format (`cell.z`) and fill (`cell.s`) into a
 * `CellStyle`. SheetJS CE 0.18.5 exposes only these two style fields on the
 * read path; font bold/italic/color, alignment and borders are not surfaced.
 */
function sheetCellToStyle(sc: XLSX.CellObject): Cell["c"] | undefined {
  const out: NonNullable<Cell["c"]> = {};
  if (typeof sc.z === "string" && sc.z.length > 0) out.numFmt = sc.z;
  const s = sc.s as
    | { patternType?: string; fgColor?: { rgb?: string }; bgColor?: { rgb?: string } }
    | undefined;
  if (s?.patternType === "solid" && s.fgColor?.rgb) {
    const fill = normalizeColor(s.fgColor.rgb);
    if (fill) out.fill = fill;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

/** Trim trailing rows where every cell is empty (no value, no formula). */
function trimEmptyTrailingRows(rows: Cell[][]): Cell[][] {
  let end = rows.length;
  while (end > 0 && rows[end - 1].every(isEmptyCell)) end--;
  return rows.slice(0, end);
}

/**
 * Read a sheet into a `Cell[][]` grid, reading each cell's value plus any
 * style the parser exposed (number format / fill). Empty trailing rows are
 * dropped.
 */
function readSheetCells(ws: XLSX.WorkSheet): Cell[][] {
  const ref = ws["!ref"];
  if (!ref) return [];
  const range = XLSX.utils.decode_range(ref);
  const rows: Cell[][] = [];
  for (let r = range.s.r; r <= range.e.r; r++) {
    const row: Cell[] = [];
    for (let c = range.s.c; c <= range.e.c; c++) {
      const key = XLSX.utils.encode_cell({ r, c });
      const sc = ws[key];
      if (!sc) {
        row.push({ v: null });
        continue;
      }
      const cell: Cell = { v: sc.v ?? null };
      const style = sheetCellToStyle(sc);
      if (style) cell.c = style;
      row.push(cell);
    }
    rows.push(row);
  }
  return trimEmptyTrailingRows(rows);
}

/**
 * Read an `XLSX.WorkBook` into a `WorkbookModel` (normalized `model`) plus the
 * raw `imported` sheets. Both share the same row order and cell positions; a
 * value is wrapped as `{ v }` with an optional `c` style (numFmt / fill). Empty
 * trailing rows are dropped.
 *
 * NOTE: `sheet_to_json` drops `cell.z`/`cell.s`, so styles are read by walking
 * the worksheet's cells directly. Values/formulas are unchanged.
 */
export function sheetJSToModel(
  wb: XLSX.WorkBook
): { model: WorkbookModel; imported: SheetModel[] } {
  const names = wb.SheetNames ?? [];
  const imported: SheetModel[] = names.map((name) => {
    const ws = wb.Sheets[name];
    const rows = readSheetCells(ws);
    return { name, rows };
  });

  const model: WorkbookModel = {
    sheets: imported,
    activeSheet: 0,
  };

  return { model, imported };
}

/** Build a best-effort SheetJS `cell.s` + `cell.z` from a `CellStyle`.
 *  SheetJS CE only honours `cell.z`; `cell.s` is ignored on write (see module
 *  comment) but is kept so a style-capable writer preserves it. */
function cellStyleToSheetJS(style: CellStyle): { z?: string; s?: Record<string, unknown> } {
  const out: { z?: string; s?: Record<string, unknown> } = {};
  if (typeof style.numFmt === "string" && style.numFmt.length > 0) out.z = style.numFmt;

  const s: Record<string, unknown> = {};
  const font: Record<string, unknown> = {};
  let hasFont = false;
  if (style.bold) {
    font.bold = true;
    hasFont = true;
  }
  if (style.italic) {
    font.italic = true;
    hasFont = true;
  }
  const color = toSheetJSRgb(style.color);
  if (color) {
    font.color = { rgb: color };
    hasFont = true;
  }
  if (hasFont) s.font = font;

  const fill = toSheetJSRgb(style.fill);
  if (fill) s.fill = { patternType: "solid", fgColor: { rgb: fill } };

  const alignment: Record<string, unknown> = {};
  let hasAlign = false;
  if (style.align) {
    alignment.horizontal = style.align;
    hasAlign = true;
  }
  if (style.valign) {
    alignment.vertical = style.valign;
    hasAlign = true;
  }
  if (hasAlign) s.alignment = alignment;

  if (style.border) {
    const border: Record<string, unknown> = {};
    const side = { style: "thin", color: { rgb: "FF000000" } };
    if (style.border.top) border.top = side;
    if (style.border.bottom) border.bottom = side;
    if (style.border.left) border.left = side;
    if (style.border.right) border.right = side;
    if (Object.keys(border).length > 0) s.border = border;
  }

  if (Object.keys(s).length > 0) out.s = s;
  return out;
}

/**
 * Build an `XLSX.WorkBook` from a `WorkbookModel`. Cells whose formula `f`
 * starts with `=` are written as formula cells (`{ f }`); all other cells are
 * written as their value `v`. Cell styles (`c`) are written as `cell.z`
 * (number format, which SheetJS CE preserves) plus a best-effort `cell.s`.
 */
export function modelToSheetJS(model: WorkbookModel): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  for (const sheet of model.sheets) {
    const aoa = sheet.rows.map((row) =>
      row.map((cell): unknown => (cell.f && cell.f.startsWith("=") ? { f: cell.f } : cell.v))
    );
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    sheet.rows.forEach((row, r) => {
      row.forEach((cell, c) => {
        if (!cell.c) return;
        const key = XLSX.utils.encode_cell({ r, c });
        const sc = ws[key];
        if (!sc) return;
        const { z, s } = cellStyleToSheetJS(cell.c);
        if (z != null) sc.z = z;
        if (s) sc.s = s;
      });
    });
    XLSX.utils.book_append_sheet(wb, ws, sheet.name);
  }
  return wb;
}
