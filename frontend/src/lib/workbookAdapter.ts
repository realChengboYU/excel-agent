/**
 * ExcelJS -> WorkbookModel / WorkbookModel -> ExcelJS adapters.
 *
 * Pure TypeScript: no DOM, no Univer runtime. Uses ExcelJS to convert between a
 * loaded `ExcelJS.Workbook` and the app's `WorkbookModel` / `SheetModel` /
 * `Cell` shapes.
 *
 * # Styles (full fidelity)
 *
 * `Cell.c` (`CellStyle`) is mapped to ExcelJS `cell.style` (xlsx import/export)
 * and back. `excelJSToModel` / `modelToExcelJS` map `CellStyle` <-> ExcelJS
 * `cell.style` and preserve theme/indexed/tint colors, per-side border
 * style+color, wrap/readingOrder and merges.
 *
 * # Color convention
 *
 * The app's canonical colour is `ColorRef` (see `./workbookModel`), which keeps
 * `argb`/`hex`/`theme`/`tint`/`indexed` intact so theme- and indexed-colours
 * round-trip instead of being flattened to rgb. `resolveColor` is the display
 * helper (`#RRGGBB`). ExcelJS uses 8-digit ARGB (`FFRRGGBB`), theme (`theme`),
 * tint (`tint`) and palette (`indexed`). We convert symmetrically.
 */

import ExcelJS from "exceljs";
import * as XLSX from "xlsx";
import type {
  Workbook as ExcelWorkbook,
  Worksheet as ExcelWorksheet,
  Cell as ExcelCell,
  Style as ExcelStyle,
  Font as ExcelFont,
  Alignment as ExcelAlignment,
  Borders as ExcelBorders,
  Border,
  BorderStyle,
  FillPattern,
  Fill,
} from "exceljs";
import type {
  WorkbookModel,
  SheetModel,
  Cell,
  CellStyle,
  ColorRef,
  BorderSide,
} from "./workbookModel";
import { parseRange } from "./a1";

/* ------------------------------------------------------------------ */
/* Color normalization (kept for backward-compat exports)              */
/* ------------------------------------------------------------------ */

const hex2 = (n: number) => n.toString(16).padStart(2, "0").toUpperCase();

/**
 * Normalize any incoming color to `#RRGGBB`. Accepts `#RRGGBB`, raw `RRGGBB`,
 * 8-digit `AARRGGBB` (alpha dropped) and `rgb(r,g,b)` / `rgba(r,g,b,...)`.
 * Retained for backward-compat; new style code goes through `ColorRef`.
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

/* ------------------------------------------------------------------ */
/* ExcelJS width/height <-> pixel conversion                           */
/* ------------------------------------------------------------------ */

// Column width (chars of the default-font "0") -> pixels.
// The source file's default font is SimSun (宋体) 11, whose max digit width
// (MDW) is 8 px — the SAME value docentra reads directly from `!cols[].wpx`
// (e.g. width 12.625 -> 101 px, 42.375 -> 339 px, 55.5 -> 444 px). The OOXML
// formula px = trunc(((256*w + trunc(128/MDW)) / 256) * MDW) simplifies, for
// MDW=8, to floor(8*w + 0.5), which reproduces those wpx values exactly.
export function charWidthToPx(chars: number): number {
  return Math.floor(chars * 8 + 0.5);
}
// Row height -> pixels. Docentra uses the file's `!rows[].hpx` directly, and
// the stored `ht`/`hpx` value already IS the pixel height (it equals `ht`, not
// pt*4/3). Scaling by 4/3 inflated rows and produced the vertical gaps the user
// saw, so the value is used as-is (35.1 -> 35 px, 86.25 -> 86 px).
export function rowHeightToPx(pts: number): number {
  return Math.round(pts);
}
// Inverse for the px->chars direction (modelToExcelJS export): (8*w+0.5)=px.
export function pxToCharWidth(px: number): number {
  return (px - 0.5) / 8;
}
export function pxToRowHeight(px: number): number {
  return px; // row height value is already the pixel height (hpx == ht).
}

/* ------------------------------------------------------------------ */
/* Pixel layout from the raw file (SheetJS, same as docentra)          */
/* ------------------------------------------------------------------ */

export interface SheetPixelDimensions {
  /** 0-based column index -> pixel width, excluding default-width columns. */
  columns: Record<number, number>;
  /** 0-based row index -> pixel height. */
  rows: Record<number, number>;
}

/**
 * Read a workbook's real pixel column widths / row heights straight from the
 * raw OOXML via SheetJS — the same approach docentra's `xlsxImport.ts` uses.
 *
 * ExcelJS only exposes column widths in characters and row heights as the
 * stored `ht` value, so re-deriving pixels from them depends on the default
 * font's max digit width (MDW) and goes wrong when that font isn't the assumed
 * one (e.g. a 宋体/SimSun workbook needs MDW=8, not the 7 a Calibri default
 * implies). SheetJS exposes `!cols[].wpx` / `!rows[].hpx`, which are the exact
 * pixel sizes the file itself stores, so they are used as-is.
 *
 * Cells, values, styles and merges still come from ExcelJS (`excelJSToModel`);
 * this only supplies the authoritative pixel geometry.
 */
export function readSheetPixelDimensions(data: ArrayBuffer): Record<string, SheetPixelDimensions> {
  const wb = XLSX.read(data, { type: "array", cellStyles: true });
  const out: Record<string, SheetPixelDimensions> = {};
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    const columns: Record<number, number> = {};
    const rawCols = ws?.["!cols"] ?? [];
    // The default column width is applied to every trailing column; the file
    // expands `!cols` to one entry per column, so the last entry's wpx is the
    // default. Columns whose wpx differs from it are the explicitly sized ones.
    const defaultWpx = rawCols.length ? (rawCols[rawCols.length - 1]?.wpx ?? 72) : 72;
    for (let i = 0; i < rawCols.length; i++) {
      const wpx = rawCols[i]?.wpx;
      if (typeof wpx === "number" && Math.abs(wpx - defaultWpx) > 1e-9) {
        columns[i] = wpx;
      }
    }

    const rows: Record<number, number> = {};
    const rawRows = ws?.["!rows"] ?? [];
    for (let i = 0; i < rawRows.length; i++) {
      const hpx = rawRows[i]?.hpx;
      if (typeof hpx === "number") rows[i] = hpx;
    }

    out[name] = { columns, rows };
  }
  return out;
}

/**
 * Overwrite a model's per-sheet pixel geometry with the exact values read from
 * the file by `readSheetPixelDimensions`. `defaultColumnWidth` / `defaultRowHeight`
 * are left as `excelJSToModel` computed them (from the sheet's sheetFormatPr);
 * only the explicitly-sized columns / rows are replaced so the grid matches the
 * source file's real pixel layout.
 */
export function applyPixelDimensions(
  model: WorkbookModel,
  dims: Record<string, SheetPixelDimensions>
): void {
  for (const sheet of model.sheets) {
    const d = dims[sheet.name];
    if (!d) continue;
    if (Object.keys(d.columns).length > 0) sheet.columnWidths = d.columns;
    if (Object.keys(d.rows).length > 0) sheet.rowHeights = d.rows;
  }
}

/* ------------------------------------------------------------------ */
/* ColorRef <-> ExcelJS                                               */
/* ------------------------------------------------------------------ */

/** A loose ExcelJS color (its `Color` type only declares argb/theme). */
type ExcelColor = { argb?: string; theme?: number; tint?: number; indexed?: number };

/** Read an ExcelJS color object into a `ColorRef`, or `undefined` if empty. */
function colorRefFromExcel(color?: Partial<ExcelColor> | null): ColorRef | undefined {
  if (!color) return undefined;
  const r: ColorRef = {};
  if (color.argb != null) r.argb = color.argb;
  if (color.theme != null) r.theme = color.theme;
  if (color.tint != null) r.tint = color.tint;
  if (color.indexed != null) r.indexed = color.indexed;
  return Object.keys(r).length > 0 ? r : undefined;
}

/** Build an ExcelJS color object from a `ColorRef`, or `undefined` if empty. */
function colorRefToExcel(color?: ColorRef): ExcelColor | undefined {
  if (!color) return undefined;
  const out: ExcelColor = {};
  if (color.argb != null) out.argb = color.argb;
  if (color.hex != null) {
    let s = color.hex.trim().replace(/^#/, "");
    if (/^[0-9a-fA-F]{3}$/.test(s)) s = s.split("").map((ch) => ch + ch).join("");
    out.argb = `FF${s.toUpperCase()}`;
  }
  if (color.theme != null) out.theme = color.theme;
  if (color.tint != null) out.tint = color.tint;
  if (color.indexed != null) out.indexed = color.indexed;
  return Object.keys(out).length > 0 ? out : undefined;
}

/** Build an ExcelJS border side object from a model side. */
function borderModelToExcelJS(side?: BorderSide): Partial<Border> | undefined {
  if (!side?.style) return undefined;
  const b: Partial<Border> = { style: side.style as BorderStyle };
  const color = colorRefToExcel(side.color);
  if (color) b.color = color;
  return b;
}

/* ------------------------------------------------------------------ */
/* Cell grid helpers                                                  */
/* ------------------------------------------------------------------ */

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
 * Visit every cell of each merged range (A1 strings) EXCEPT the top-left master
 * cell, calling `visit(row, col)` (0-based indices) for each. Used by the
 * import path to dedupe merged values: ExcelJS returns the master's value for
 * EVERY cell in a merged range, so without this the model repeats the value
 * (e.g. a title across A1:G1) and renders as garbled/overlapping text when the
 * merge is applied (Task 12 root cause #1).
 */
function visitMergedNonMasterCells(merges: string[], visit: (row: number, col: number) => void): void {
  for (const a1 of merges) {
    const rng = parseRange(a1);
    if (!rng) continue;
    const startRow = rng.start.row - 1;
    const endRow = rng.end.row - 1;
    const startCol = rng.start.col;
    const endCol = rng.end.col;
    for (let r = startRow; r <= endRow; r++) {
      for (let c = startCol; c <= endCol; c++) {
        if (r === startRow && c === startCol) continue; // master keeps its value
        visit(r, c);
      }
    }
  }
}

/* ------------------------------------------------------------------ */
/* ExcelJS <-> CellStyle                                              */
/* ------------------------------------------------------------------ */

/**
 * Read an ExcelJS cell's `style` into a `CellStyle`. Preserves the full common
 * style set: font name/size/bold/italic/underline/strike/color (argb/theme/
 * tint/indexed), number format, fill (type/pattern/fgColor), alignment
 * (horizontal/vertical/wrapText/readingOrder) and borders (per side
 * style+color).
 *
 * `hasContent` tells us whether the cell has a value/formula. For blank cells
 * we return `undefined` when the style is just a default font (no bold/italic/
 * underline/strike, no fill, no border, no alignment, no numFmt) so the model
 * isn't bloated with a style on every blank cell.
 */
function excelCellToStyle(style: Partial<ExcelStyle>, hasContent: boolean): Cell["c"] | undefined {
  const out: NonNullable<Cell["c"]> = {};
  // `fontOnly` stays true for blank cells until a non-font style shows up.
  let fontOnly = true;

  const font = style.font;
  if (font?.bold) {
    out.bold = true;
    fontOnly = false;
  }
  if (font?.italic) {
    out.italic = true;
    fontOnly = false;
  }
  if (font?.underline && font.underline !== "none") {
    out.underline = font.underline === true ? true : (font.underline as string);
    fontOnly = false;
  }
  if (font?.strike) {
    out.strike = true;
    fontOnly = false;
  }
  if (font?.name) out.fontFamily = font.name;
  if (font?.size != null) out.fontSize = font.size;
  const color = colorRefFromExcel(font?.color);
  if (color) out.color = color;

  if (typeof style.numFmt === "string" && style.numFmt.length > 0) {
    out.numFmt = style.numFmt;
    fontOnly = false;
  }

  const fill = style.fill as FillPattern | undefined;
  if (fill?.type === "pattern" && fill.pattern && fill.pattern !== "none") {
    out.fillType = "pattern";
    out.fillPattern = fill.pattern;
    const fg = colorRefFromExcel(fill.fgColor);
    if (fg) out.fill = fg;
    fontOnly = false;
  }

  const a = style.alignment;
  if (a) {
    if (a.horizontal) {
      out.align = a.horizontal as CellStyle["align"];
      fontOnly = false;
    }
    if (a.vertical) {
      out.valign = a.vertical as CellStyle["valign"];
      fontOnly = false;
    }
    if (a.wrapText != null) {
      out.wrapText = a.wrapText;
      fontOnly = false;
    }
    if (a.readingOrder) {
      out.readingOrder = a.readingOrder;
      fontOnly = false;
    }
  }

  const border = style.border;
  if (border) {
    const b: NonNullable<Cell["c"]>["border"] = {};
    (["top", "bottom", "left", "right"] as const).forEach((side) => {
      const s = border[side];
      if (s?.style) {
        const sideObj: BorderSide = { style: s.style };
        const col = colorRefFromExcel(s.color);
        if (col) sideObj.color = col;
        b[side] = sideObj;
        fontOnly = false;
      }
    });
    if (Object.keys(b).length > 0) out.border = b;
  }

  if (Object.keys(out).length === 0) return undefined;
  // A blank cell with only a default font carries no visible formatting.
  if (!hasContent && fontOnly) return undefined;
  return out;
}

/**
 * Unwrap an ExcelJS cell value into a primitive the model can carry (or `null`
 * for empty). ExcelJS stores several rich value shapes as objects, and passing
 * those straight to a renderer displays `[object Object]`
 * (Task 11 root cause #1). Handling:
 *   - `null`/`undefined` -> `null`.
 *   - `string`/`number`/`boolean` -> as-is.
 *   - `Date` -> as-is (kept as a Date so the Excel date cell survives).
 *   - `{ richText: [...] }` -> join each run's `text` (String) for all runs.
 *   - `{ text, hyperlink }` (or any `{ text }` value wrapper) -> `text`.
 *   - `{ error }` -> `String(error)`.
 *   - `{ formula, result }` -> `result ?? null`.
 *   - anything else -> returned as-is (fallback; note in report).
 */
export function unwrapExcelValue(v: unknown): unknown {
  if (v == null) return null;
  const t = typeof v;
  if (t === "string" || t === "number" || t === "boolean") return v;
  if (v instanceof Date) return v;
  if (t === "object") {
    const o = v as Record<string, unknown>;
    if (Array.isArray(o.richText)) {
      return o.richText
        .map((run) => String((run as { text?: unknown })?.text ?? ""))
        .join("");
    }
    if (typeof o.text === "string") return o.text;
    if (o.error != null) return String(o.error);
    if (o.formula != null) return o.result ?? null;
  }
  return v;
}

/**
 * Read an ExcelJS cell into a model `Cell`. A formula cell (`cell.formula`
 * non-empty, or `cell.value` an object with `formula`) is read as `{ f, v }`
 * where `f` is the `=`-prefixed formula and `v` is the unwrapped cached result
 * (or null). A plain cell is read as `{ v }` with `v` unwrapped so rich text /
 * hyperlinks / errors never render as `[object Object]`. Style maps via
 * `excelCellToStyle`.
 */
function excelCellToModel(cell: ExcelCell): Cell {
  let v: unknown = null;
  let f: string | undefined;
  const formula = cell.formula;
  if (formula && formula.length > 0) {
    f = `=${formula}`;
    v = unwrapExcelValue(cell.result ?? null);
  } else {
    v = unwrapExcelValue(cell.value ?? null);
  }
  const hasContent = v != null || (typeof f === "string" && f.length > 0);
  const out: Cell = { v };
  if (f) out.f = f;
  const c = excelCellToStyle(cell.style, hasContent);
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
 * Read a worksheet's column widths / row heights into the `SheetModel` layout
 * fields (Task 11 root cause #2). Only non-default widths/heights are stored so
 * a sheet that uses the default everywhere doesn't carry 16384 width entries.
 *
 * `defaultColumnWidth` falls back to 9 when the worksheet doesn't declare one
 * (the ExcelJS default), and `defaultRowHeight` falls back to 15.
 */
function readSheetLayout(
  ws: ExcelWorksheet
): Pick<SheetModel, "columnWidths" | "rowHeights" | "defaultColumnWidth" | "defaultRowHeight"> {
  const defaultColumnWidth = charWidthToPx(
    typeof ws.properties.defaultColWidth === "number" ? ws.properties.defaultColWidth : 9
  );
  const defaultRowHeight = rowHeightToPx(
    typeof ws.properties.defaultRowHeight === "number" ? ws.properties.defaultRowHeight : 15
  );

  const columnWidths: Record<number, number> = {};
  const cols = ws.columns ?? [];
  for (let i = 0; i < cols.length; i++) {
    const w = cols[i]?.width;
    if (typeof w === "number") {
      const px = charWidthToPx(w);
      if (Math.abs(px - defaultColumnWidth) > 1e-9) {
        columnWidths[i] = px;
      }
    }
  }

  const rowHeights: Record<number, number> = {};
  for (let r = 1; r <= ws.rowCount; r++) {
    const h = ws.getRow(r).height;
    if (typeof h === "number") {
      const px = rowHeightToPx(h);
      if (Math.abs(px - defaultRowHeight) > 1e-9) {
        rowHeights[r - 1] = px;
      }
    }
  }

  const layout: Pick<
    SheetModel,
    "columnWidths" | "rowHeights" | "defaultColumnWidth" | "defaultRowHeight"
  > = { defaultColumnWidth, defaultRowHeight };
  if (Object.keys(columnWidths).length > 0) layout.columnWidths = columnWidths;
  if (Object.keys(rowHeights).length > 0) layout.rowHeights = rowHeights;
  return layout;
}

/**
 * Read a worksheet's used range into a raw `unknown[][]` grid of values (for
 * `buildValidationReport` / `exportCsv`). Formula cells unwrap to their cached
 * result, and every value is unwrapped so rich text / hyperlinks / errors come
 * through as primitives (never `[object Object]`).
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
      row.push(
        unwrapExcelValue(
          formula && formula.length > 0 ? (cell.result ?? null) : (cell.value ?? null)
        )
      );
    }
    rows.push(row);
  }
  // Dedupe the merged non-master cells to match the deduped model grid, so the
  // validation report (imported vs model) doesn't report false mismatches for a
  // merged range (Task 12).
  const merges: string[] = ws.model.merges?.length ? ws.model.merges.map(String) : [];
  if (merges.length) {
    visitMergedNonMasterCells(merges, (r, c) => {
      if (rows[r]) rows[r][c] = null;
    });
  }
  return rows;
}

/**
 * Read a loaded `ExcelJS.Workbook` into a `WorkbookModel` (normalized `model`)
 * plus the raw `imported` sheets. Both share the same row order and cell
 * positions; a cell is `{ v }` (plus optional `f` formula and `c` style).
 * Empty trailing rows/columns are dropped. Merged ranges are collected from
 * `ws.model.merges` (already A1 strings).
 */
export function excelJSToModel(
  wb: ExcelWorkbook
): { model: WorkbookModel; imported: SheetModel[] } {
  const imported: SheetModel[] = wb.worksheets.map((ws) => {
    const merges: string[] = ws.model.merges?.length ? ws.model.merges.map(String) : [];
    // `readSheetCells` trims while the duplicate merged values are still present
    // (so the merged columns are retained), then we null every non-master cell
    // to keep the value only at the top-left master (Task 12).
    const rows = readSheetCells(ws);
    if (merges.length) {
      visitMergedNonMasterCells(merges, (r, c) => {
        const cell = rows[r]?.[c];
        if (cell) {
          cell.v = null;
          cell.f = undefined;
        }
      });
    }
    return {
      name: ws.name,
      rows,
      ...(merges.length ? { merges } : {}),
      ...readSheetLayout(ws),
    };
  });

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
  if (style.underline) {
    font.underline = style.underline === true ? true : (style.underline as NonNullable<ExcelFont["underline"]>);
    hasFont = true;
  }
  if (style.strike) {
    font.strike = true;
    hasFont = true;
  }
  if (style.fontSize != null) {
    font.size = style.fontSize;
    hasFont = true;
  }
  if (style.fontFamily) {
    font.name = style.fontFamily;
    hasFont = true;
  }
  if (style.eastAsiaFontFamily && !style.fontFamily) {
    font.name = style.eastAsiaFontFamily;
    hasFont = true;
  }
  const color = colorRefToExcel(style.color);
  if (color) {
    (font as { color?: ExcelColor }).color = color;
    hasFont = true;
  }
  if (hasFont) out.font = font;

  if (typeof style.numFmt === "string" && style.numFmt.length > 0) out.numFmt = style.numFmt;

  if (style.fillType !== "none" && (style.fill != null || style.fillPattern)) {
    const pattern = (style.fillPattern ?? "solid") as FillPattern["pattern"];
    const fill: Partial<FillPattern> = { type: "pattern", pattern };
    const fg = colorRefToExcel(style.fill);
    if (fg) fill.fgColor = fg;
    out.fill = fill as Fill;
  }

  if (style.align || style.valign || style.wrapText != null || style.readingOrder) {
    const alignment: Partial<ExcelAlignment> = {};
    if (style.align) alignment.horizontal = style.align;
    if (style.valign) alignment.vertical = style.valign;
    if (style.wrapText != null) alignment.wrapText = style.wrapText;
    if (style.readingOrder) alignment.readingOrder = style.readingOrder as "rtl" | "ltr";
    out.alignment = alignment;
  }

  if (style.border) {
    const border: Partial<ExcelBorders> = {};
    (["top", "bottom", "left", "right"] as const).forEach((side) => {
      const s = borderModelToExcelJS(style.border?.[side]);
      if (s) border[side] = s;
    });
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
 * to `cell.style` via `cellStyleToExcelJS`. Merged ranges are written with
 * `ws.mergeCells`.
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

    if (sheet.merges?.length) {
      // `ws.mergeCells` copies the master cell's full style onto every cell in
      // the range, clobbering interior cells' own borders. So we merge first
      // (after values are written) and then re-apply each merged cell's own
      // style from the model to keep per-cell borders intact.
      for (const m of sheet.merges) {
        const rng = parseRange(m);
        if (!rng) continue;
        try {
          ws.mergeCells(m);
        } catch {
          // A malformed range should not abort the whole export.
          continue;
        }
        for (let rr = rng.start.row; rr <= rng.end.row; rr++) {
          for (let cc = rng.start.col; cc <= rng.end.col; cc++) {
            const modelCell = sheet.rows[rr - 1]?.[cc];
            if (modelCell?.c) {
              ws.getCell(rr, cc + 1).style = cellStyleToExcelJS(modelCell.c);
            }
          }
        }
      }
    }

    // Write layout: sheet defaults + non-default column widths / row heights so
    // the imported sizing isn't collapsed or wrapped on export (Task 11). The
    // model stores pixels; convert back to ExcelJS chars (for widths) / the
    // height value (already px, == ht) so ExcelJS writes a faithful file.
    if (sheet.defaultColumnWidth != null) {
      ws.properties.defaultColWidth = pxToCharWidth(sheet.defaultColumnWidth);
    }
    if (sheet.defaultRowHeight != null) {
      ws.properties.defaultRowHeight = pxToRowHeight(sheet.defaultRowHeight);
    }
    if (sheet.columnWidths) {
      for (const [c, w] of Object.entries(sheet.columnWidths)) {
        ws.getColumn(Number(c) + 1).width = pxToCharWidth(w);
      }
    }
    if (sheet.rowHeights) {
      for (const [r, h] of Object.entries(sheet.rowHeights)) {
        ws.getRow(Number(r) + 1).height = h;
      }
    }
  }
  return wb;
}
