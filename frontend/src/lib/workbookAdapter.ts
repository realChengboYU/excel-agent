/**
 * ExcelJS -> WorkbookModel / WorkbookModel -> ExcelJS adapters.
 *
 * Pure TypeScript: no DOM, no Univer. Uses ExcelJS to convert between a loaded
 * `ExcelJS.Workbook` and the app's `WorkbookModel` / `SheetModel` / `Cell`
 * shapes. Unlike SheetJS CE (which only round-trips the number format), ExcelJS
 * reads AND writes the full common style set: font bold/italic/color, number
 * format, solid fill, alignment (horizontal/vertical) and borders.
 *
 * Row semantics (shared with `./workbookModel`): `rows` is a 0-indexed
 * `Cell[][]`, so `rows[r][c]` maps to the Excel cell at row `r + 1`, column
 * `c + 1`.
 *
 * # Styles
 *
 * `Cell.c` (`CellStyle`) is mapped to Univer `IStyleData` (Univer UI) and to
 * ExcelJS `cell.style` (xlsx import/export). `modelToUniver` / `univerToModel`
 * map `CellStyle` <-> `IStyleData` (bold `bl`, italic `it`, number format
 * `n.pattern`, font colour `cl`, fill `bg`, alignment `ht`/`vt`, border `bd`).
 *
 * # Color convention
 *
 * The app's canonical colour for `CellStyle.color` / `.fill` is 6-digit
 * `#RRGGBB` (see `normalizeColor`). Univer uses the same `#RRGGBB` for
 * `cl.rgb` / `bg.rgb`. ExcelJS stores colours as 8-digit ARGB (`FFRRGGBB`);
 * we convert symmetrically: `#RRGGBB` -> `FFRRGGBB` on write (`toExcelJSArgb`)
 * and ARGB -> `#RRGGBB` on read (`normalizeColor` drops the alpha). Borders are
 * written as a thin black line (`FF000000`).
 */

import ExcelJS from "exceljs";
import type {
  Workbook as ExcelWorkbook,
  Worksheet as ExcelWorksheet,
  Cell as ExcelCell,
  Style as ExcelStyle,
  Font as ExcelFont,
  Alignment as ExcelAlignment,
  Borders as ExcelBorders,
  Border,
  FillPattern,
} from "exceljs";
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
 * Used symmetrically: ExcelJS reads 8-digit `AARRGGBB`, Univer reads
 * `#RRGGBB`/`RRGGBB`.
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

/** `#RRGGBB` (model/Univer canonical) -> 8-digit ARGB `FFRRGGBB` for ExcelJS. */
function toExcelJSArgb(color?: string): string | undefined {
  const n = normalizeColor(color);
  return n ? `FF${n.slice(1)}` : undefined;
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
/* ExcelJS <-> CellStyle                                              */
/* ------------------------------------------------------------------ */

/**
 * Read an ExcelJS cell's `style` into a `CellStyle`. ExcelJS surfaces the full
 * common style set on read: font bold/italic/color (`font.color.argb`),
 * number format (`numFmt`), solid fill (`fill.fgColor.argb`), alignment
 * (`alignment.horizontal` / `.vertical`) and borders (`border.<side>.style`).
 */
function excelCellToStyle(style: Partial<ExcelStyle>): Cell["c"] | undefined {
  const out: NonNullable<Cell["c"]> = {};
  if (style.font?.bold) out.bold = true;
  if (style.font?.italic) out.italic = true;
  const color = normalizeColor(style.font?.color?.argb);
  if (color) out.color = color;
  if (typeof style.numFmt === "string" && style.numFmt.length > 0) out.numFmt = style.numFmt;

  const fill = style.fill as FillPattern | undefined;
  if (fill?.type === "pattern") {
    const fillColor = normalizeColor(fill.fgColor?.argb);
    if (fillColor) out.fill = fillColor;
  }

  const h = style.alignment?.horizontal;
  if (h === "left" || h === "center" || h === "right") out.align = h;
  const v = style.alignment?.vertical;
  if (v === "top" || v === "middle" || v === "bottom") out.valign = v;

  const border = style.border;
  if (border) {
    const b: NonNullable<Cell["c"]>["border"] = {};
    if (border.top?.style) b.top = true;
    if (border.bottom?.style) b.bottom = true;
    if (border.left?.style) b.left = true;
    if (border.right?.style) b.right = true;
    if (Object.keys(b).length > 0) out.border = b;
  }

  return Object.keys(out).length > 0 ? out : undefined;
}

/**
 * Read an ExcelJS cell into a model `Cell`. A formula cell (`cell.formula`
 * non-empty, or `cell.value` an object with `formula`) is read as `{ f, v }`
 * where `f` is the `=`-prefixed formula and `v` is the cached result (or null).
 * A plain cell is read as `{ v }`. Style maps via `excelCellToStyle`.
 */
function excelCellToModel(cell: ExcelCell): Cell {
  let v: unknown = null;
  let f: string | undefined;
  const formula = cell.formula;
  if (formula && formula.length > 0) {
    f = `=${formula}`;
    v = cell.result ?? null;
  } else {
    v = cell.value ?? null;
  }
  const out: Cell = { v };
  if (f) out.f = f;
  const c = excelCellToStyle(cell.style);
  if (c) out.c = c;
  return out;
}

/**
 * Read a worksheet's used range into a `Cell[][]` grid, reading each cell's
 * value/formula plus its full style. `rowCount`/`columnCount` are the
 * dimension bounds (they include style-only and gapped cells), and empty
 * trailing rows/columns are dropped via `trimGrid`.
 */
function readSheetCells(ws: ExcelWorksheet): Cell[][] {
  const rowCount = ws.rowCount;
  const columnCount = ws.columnCount;
  const rows: Cell[][] = [];
  for (let r = 1; r <= rowCount; r++) {
    const row: Cell[] = [];
    for (let c = 1; c <= columnCount; c++) {
      row.push(excelCellToModel(ws.getCell(r, c)));
    }
    rows.push(row);
  }
  return trimGrid(rows);
}

/**
 * Read a worksheet's used range into a raw `unknown[][]` grid of values (for
 * `buildValidationReport`). Formula cells unwrap to their cached result.
 */
export function readSheetValues(ws: ExcelWorksheet): unknown[][] {
  const rowCount = ws.rowCount;
  const columnCount = ws.columnCount;
  const rows: unknown[][] = [];
  for (let r = 1; r <= rowCount; r++) {
    const row: unknown[] = [];
    for (let c = 1; c <= columnCount; c++) {
      const cell = ws.getCell(r, c);
      const formula = cell.formula;
      row.push(formula && formula.length > 0 ? (cell.result ?? null) : (cell.value ?? null));
    }
    rows.push(row);
  }
  return rows;
}

/**
 * Read a loaded `ExcelJS.Workbook` into a `WorkbookModel` (normalized `model`)
 * plus the raw `imported` sheets. Both share the same row order and cell
 * positions; a cell is `{ v }` (plus optional `f` formula and `c` style).
 * Empty trailing rows/columns are dropped.
 */
export function excelJSToModel(
  wb: ExcelWorkbook
): { model: WorkbookModel; imported: SheetModel[] } {
  const imported: SheetModel[] = wb.worksheets.map((ws) => ({
    name: ws.name,
    rows: readSheetCells(ws),
  }));

  const model: WorkbookModel = {
    sheets: imported,
    activeSheet: 0,
  };

  return { model, imported };
}

/** Build an ExcelJS `style` object from a `CellStyle`. */
function cellStyleToExcelJS(style: CellStyle): Partial<ExcelStyle> {
  const out: Partial<ExcelStyle> = {};

  const font: Partial<ExcelFont> = {};
  let hasFont = false;
  if (style.bold) {
    font.bold = true;
    hasFont = true;
  }
  if (style.italic) {
    font.italic = true;
    hasFont = true;
  }
  const color = toExcelJSArgb(style.color);
  if (color) {
    font.color = { argb: color };
    hasFont = true;
  }
  if (hasFont) out.font = font;

  if (typeof style.numFmt === "string" && style.numFmt.length > 0) out.numFmt = style.numFmt;

  if (style.fill) {
    const fg = toExcelJSArgb(style.fill);
    if (fg) out.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fg } };
  }

  if (style.align || style.valign) {
    const alignment: Partial<ExcelAlignment> = {};
    if (style.align) alignment.horizontal = style.align;
    if (style.valign) alignment.vertical = style.valign;
    out.alignment = alignment;
  }

  if (style.border) {
    const border: Partial<ExcelBorders> = {};
    const side: Border = { style: "thin", color: { argb: "FF000000" } };
    if (style.border.top) border.top = side;
    if (style.border.bottom) border.bottom = side;
    if (style.border.left) border.left = side;
    if (style.border.right) border.right = side;
    if (Object.keys(border).length > 0) out.border = border;
  }

  return out;
}

/**
 * Build an `ExcelJS.Workbook` from a `WorkbookModel`. Cells whose formula `f`
 * starts with `=` are written as formula cells `{ formula, result }` (the `=`
 * is stripped, matching ExcelJS); all other cells are written as their value
 * `v`. A cell is written only when it has a value, a formula, or a style (so
 * fully-empty model cells don't bloat the file). Cell styles (`c`) are written
 * to `cell.style` (font/numFmt/fill/alignment/border) via `cellStyleToExcelJS`.
 */
export function modelToExcelJS(model: WorkbookModel): ExcelWorkbook {
  const wb = new ExcelJS.Workbook();
  for (const sheet of model.sheets) {
    const ws = wb.addWorksheet(sheet.name);
    sheet.rows.forEach((row, r) => {
      row.forEach((cell, c) => {
        const hasContent =
          cell.v != null || (typeof cell.f === "string" && cell.f.length > 0) || !!cell.c;
        if (!hasContent) return;
        const xcell = ws.getCell(r + 1, c + 1);
        if (typeof cell.f === "string" && cell.f.startsWith("=")) {
          const v = cell.v;
          const result =
            typeof v === "number" || typeof v === "string" || typeof v === "boolean" ? v : undefined;
          xcell.value = { formula: cell.f.slice(1), result };
        } else {
          const v = cell.v;
          let val: ExcelJS.CellValue = null;
          if (v != null) {
            if (typeof v === "number" || typeof v === "string" || typeof v === "boolean") {
              val = v;
            } else if (v instanceof Date) {
              val = v;
            } else {
              val = String(v);
            }
          }
          xcell.value = val;
        }
        if (cell.c) xcell.style = cellStyleToExcelJS(cell.c);
      });
    });
  }
  return wb;
}
