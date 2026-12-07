/**
 * ExcelJS -> WorkbookModel / WorkbookModel -> ExcelJS adapters.
 *
 * Pure TypeScript: no DOM, no Univer runtime. Uses ExcelJS to convert between a
 * loaded `ExcelJS.Workbook` and the app's `WorkbookModel` / `SheetModel` /
 * `Cell` shapes.
 *
 * # Styles (full fidelity)
 *
 * `Cell.c` (`CellStyle`) is mapped to Univer `IStyleData` (Univer UI) and to
 * ExcelJS `cell.style` (xlsx import/export). `modelToUniver` / `univerToModel`
 * map `CellStyle` <-> `IStyleData` (bold `bl`, italic `it`, underline `ul`,
 * strike `st`, font size `fs`, font family `ff`/`eastAsiaFontFamily`, number
 * format `n.pattern`, font colour `cl`, fill `bg`, alignment `ht`/`vt`, wrap
 * `tb`, border `bd`). `excelJSToModel` / `modelToExcelJS` map `CellStyle` <->
 * ExcelJS `cell.style` and preserve theme/indexed/tint colors, per-side border
 * style+color, wrap/readingOrder and merges.
 *
 * # Color convention
 *
 * The app's canonical colour is `ColorRef` (see `./workbookModel`), which keeps
 * `argb`/`hex`/`theme`/`tint`/`indexed` intact so theme- and indexed-colours
 * round-trip instead of being flattened to rgb. `resolveColor` is the display
 * helper (`#RRGGBB`). ExcelJS uses 8-digit ARGB (`FFRRGGBB`), theme (`theme`),
 * tint (`tint`) and palette (`indexed`); Univer uses `#RRGGBB` (`rgb`) and
 * theme (`th`). We convert symmetrically.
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
  BorderStyle,
  FillPattern,
  Fill,
} from "exceljs";
import {
  LocaleType,
  HorizontalAlign,
  VerticalAlign,
  BorderStyleTypes,
  WrapStrategy,
  TextDecoration,
} from "@univerjs/presets";
import type {
  IWorkbookData,
  IWorksheetData,
  ICellData,
  IStyleData,
  IRange,
  IColorStyle,
} from "@univerjs/presets";
import type {
  WorkbookModel,
  SheetModel,
  Cell,
  CellStyle,
  ColorRef,
  BorderSide,
} from "./workbookModel";
import { resolveColor } from "./workbookModel";
import { indexToCol, parseRange } from "./a1";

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
/* ExcelJS <-> Univer unit conversion (Task 12b)                       */
/* ------------------------------------------------------------------ */

// ExcelJS column width (characters of the default-font "0") -> Univer pixels.
// Excel's default column is 8.43 chars -> 64 px, so MDW (max digit width) is
// ~7 px plus 5 px padding. Applied only at the Univer boundary; the model keeps
// native char widths so modelToExcelJS round-trips losslessly.
export function charWidthToPx(chars: number): number {
  return Math.round(chars * 7) + 5;
}
// ExcelJS row height (points) -> Univer pixels (96 dpi: 1 pt = 4/3 px). 15 pt -> 20 px.
export function rowHeightToPx(pts: number): number {
  return Math.round((pts * 4) / 3);
}
// Inverse for univerToModel, so rebuilt models stay in native chars/pt:
export function pxToCharWidth(px: number): number {
  return (px - 5) / 7;
}
export function pxToRowHeight(px: number): number {
  return (px * 3) / 4;
}

/* ------------------------------------------------------------------ */
/* ColorRef <-> ExcelJS / Univer                                       */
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

/** Build a Univer `IColorStyle` from a `ColorRef` (theme token when present). */
function colorRefToUniver(color?: ColorRef): IColorStyle | undefined {
  if (!color) return undefined;
  if (color.theme != null) return { th: color.theme };
  const rgb = resolveColor(color);
  if (rgb) return { rgb };
  return undefined; // indexed-only has no Univer equivalent; drop for display
}

/** Read a Univer `IColorStyle` back into a `ColorRef`. */
function univerColorToModel(color?: IColorStyle | null | undefined | void): ColorRef | undefined {
  if (!color) return undefined;
  const r: ColorRef = {};
  if (color.th != null) r.theme = color.th;
  if (color.rgb) r.argb = `FF${color.rgb.replace(/^#/, "").toUpperCase()}`;
  return Object.keys(r).length > 0 ? r : undefined;
}

/* ------------------------------------------------------------------ */
/* Alignment / border maps (Univer enum values, verified in .d.ts)    */
/* ------------------------------------------------------------------ */

const HT_TO_UNIVER: Record<string, number> = {
  left: HorizontalAlign.LEFT,
  center: HorizontalAlign.CENTER,
  right: HorizontalAlign.RIGHT,
  justify: HorizontalAlign.JUSTIFIED,
  fill: HorizontalAlign.DISTRIBUTED,
  centerContinuous: HorizontalAlign.CENTER,
  distributed: HorizontalAlign.DISTRIBUTED,
};
const VT_TO_UNIVER: Record<string, number> = {
  top: VerticalAlign.TOP,
  middle: VerticalAlign.MIDDLE,
  bottom: VerticalAlign.BOTTOM,
};
const HT_TO_MODEL: Record<number, CellStyle["align"]> = {
  [HorizontalAlign.LEFT]: "left",
  [HorizontalAlign.CENTER]: "center",
  [HorizontalAlign.RIGHT]: "right",
  [HorizontalAlign.JUSTIFIED]: "justify",
  [HorizontalAlign.DISTRIBUTED]: "distributed",
};
const VT_TO_MODEL: Record<number, CellStyle["valign"]> = {
  [VerticalAlign.TOP]: "top",
  [VerticalAlign.MIDDLE]: "middle",
  [VerticalAlign.BOTTOM]: "bottom",
};

/** ExcelJS border style string -> Univer `BorderStyleTypes`. */
const BORDER_STYLE_TO_UNIVER: Record<string, BorderStyleTypes> = {
  thin: BorderStyleTypes.THIN,
  hair: BorderStyleTypes.HAIR,
  dotted: BorderStyleTypes.DOTTED,
  dashed: BorderStyleTypes.DASHED,
  dashDot: BorderStyleTypes.DASH_DOT,
  dashDotDot: BorderStyleTypes.DASH_DOT_DOT,
  double: BorderStyleTypes.DOUBLE,
  medium: BorderStyleTypes.MEDIUM,
  mediumDashed: BorderStyleTypes.MEDIUM_DASHED,
  mediumDashDot: BorderStyleTypes.MEDIUM_DASH_DOT,
  mediumDashDotDot: BorderStyleTypes.MEDIUM_DASH_DOT_DOT,
  slantDashDot: BorderStyleTypes.SLANT_DASH_DOT,
  thick: BorderStyleTypes.THICK,
};
/** Univer `BorderStyleTypes` -> ExcelJS border style string. */
const UNIVER_TO_BORDER_STYLE: Record<number, string> = Object.fromEntries(
  Object.entries(BORDER_STYLE_TO_UNIVER).map(([k, v]) => [v, k])
);

function borderStyleToUniver(style: string): BorderStyleTypes {
  return BORDER_STYLE_TO_UNIVER[style] ?? BorderStyleTypes.THIN;
}
function borderStyleToModel(style: number): string | undefined {
  return style === BorderStyleTypes.NONE ? undefined : (UNIVER_TO_BORDER_STYLE[style] ?? "thin");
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
/* CellStyle <-> Univer IStyleData                                     */
/* ------------------------------------------------------------------ */

/** Map a model underline flag/type to a Univer `ITextDecoration`. */
function underlineToUniver(u: boolean | string): Record<string, unknown> {
  if (u === "double" || u === "doubleAccounting") return { s: TextDecoration.DOUBLE, c: 1 };
  return { s: TextDecoration.SINGLE, c: 1 };
}
/** Map a Univer `ITextDecoration` (under-/strike) back to a model flag/type. */
function decorationToModel(d: { s?: number } | null | undefined): boolean | string | undefined {
  if (!d) return undefined;
  if (d.s === TextDecoration.DOUBLE) return "double";
  return true;
}

/**
 * Convert a single app `Cell` (`{ v, f, c }`) into Univer `ICellData`.
 *
 * Formula cells (`f` starting with `=`) are written as `{ f }` only, matching
 * Univer's `setValue`/`ICellData` semantics (a formula stores its source in `f`
 * and lets the engine compute `v`). Plain cells write their value `v`. The
 * model's `c` style maps into `ICellData.s`.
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
    if (cell.c.underline) s.ul = underlineToUniver(cell.c.underline);
    if (cell.c.strike) s.st = { s: TextDecoration.SINGLE, c: 1 };
    if (typeof cell.c.numFmt === "string" && cell.c.numFmt.length > 0) {
      s.n = { pattern: cell.c.numFmt };
    }
    if (cell.c.fontSize != null) s.fs = cell.c.fontSize;
    if (cell.c.fontFamily) s.ff = cell.c.fontFamily;
    if (cell.c.eastAsiaFontFamily) s.eastAsiaFontFamily = cell.c.eastAsiaFontFamily;
    const cl = colorRefToUniver(cell.c.color);
    if (cl) s.cl = cl;
    const bg = colorRefToUniver(cell.c.fill);
    if (bg) s.bg = bg;
    if (cell.c.align) s.ht = HT_TO_UNIVER[cell.c.align];
    if (cell.c.valign) s.vt = VT_TO_UNIVER[cell.c.valign];
    if (cell.c.wrapText != null) s.tb = cell.c.wrapText ? WrapStrategy.WRAP : WrapStrategy.CLIP;
    if (cell.c.border) s.bd = borderToUniver(cell.c.border);
    if (Object.keys(s).length > 0) out.s = s as IStyleData;
  }
  return out;
}

/** Model per-side borders -> Univer `bd` (only sides with a style are emitted). */
function borderToUniver(border: NonNullable<CellStyle["border"]>): Record<string, unknown> {
  const bd: Record<string, unknown> = {};
  const keyMap: Record<keyof NonNullable<CellStyle["border"]>, string> = {
    top: "t",
    bottom: "b",
    left: "l",
    right: "r",
  };
  (Object.keys(keyMap) as Array<keyof NonNullable<CellStyle["border"]>>).forEach((side) => {
    const s = border[side];
    if (s?.style) {
      bd[keyMap[side]] = {
        s: borderStyleToUniver(s.style),
        cl: colorRefToUniver(s.color) ?? { rgb: "#000000" },
      };
    }
  });
  return bd;
}

/**
 * Convert a `WorkbookModel` into Univer's `IWorkbookData` snapshot shape.
 *
 * Univer's `IWorksheetData.cellData` is an `IObjectMatrixPrimitiveType<ICellData>`
 * — a two-level object keyed by zero-based row, then zero-based column
 * (`{ [row]: { [col]: ICellData } }`). Merged ranges are emitted as
 * `mergeData` (Univer `IRange`, 0-based, end-exclusive).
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

    const out: Partial<IWorksheetData> = {
      id: sheetId,
      name: sheet.name,
      rowCount,
      columnCount,
      cellData,
    };
    if (sheet.merges?.length) {
      out.mergeData = sheet.merges
        .map(a1ToRange)
        .filter((r): r is IRange => r !== null);
    }
    // Column widths / row heights -> Univer `columnData` / `rowData`, plus the
    // sheet default size, so the imported layout isn't collapsed (Task 11).
    // Univer expects pixels; the model stores native ExcelJS chars/pt, so convert
    // at this boundary only (Task 12b) — modelToExcelJS keeps the native units.
    if (sheet.columnWidths) {
      const colData: Record<number, { w: number }> = {};
      for (const [c, w] of Object.entries(sheet.columnWidths)) {
        colData[Number(c)] = { w: charWidthToPx(w) };
      }
      out.columnData = colData;
    }
    if (sheet.rowHeights) {
      const rowData: Record<number, { h: number }> = {};
      for (const [r, h] of Object.entries(sheet.rowHeights)) {
        rowData[Number(r)] = { h: rowHeightToPx(h) };
      }
      out.rowData = rowData;
    }
    if (sheet.defaultColumnWidth != null) out.defaultColumnWidth = charWidthToPx(sheet.defaultColumnWidth);
    if (sheet.defaultRowHeight != null) out.defaultRowHeight = rowHeightToPx(sheet.defaultRowHeight);

    sheets[sheetId] = out;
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
 * `styles` map. Handle both. Read back the fields the model carries.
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
  if (style.ul) out.underline = decorationToModel(style.ul);
  if (style.st) out.strike = true;
  if (style.n?.pattern) out.numFmt = style.n.pattern;
  if (style.fs != null) out.fontSize = style.fs;
  if (style.ff) out.fontFamily = style.ff;
  if (style.eastAsiaFontFamily) out.eastAsiaFontFamily = style.eastAsiaFontFamily;
  const color = univerColorToModel(style.cl);
  if (color) out.color = color;
  const fill = univerColorToModel(style.bg);
  if (fill) out.fill = fill;
  if (style.ht) {
    const a = HT_TO_MODEL[style.ht as number];
    if (a) out.align = a;
  }
  if (style.vt) {
    const v = VT_TO_MODEL[style.vt as number];
    if (v) out.valign = v;
  }
  if (style.tb != null) out.wrapText = style.tb === WrapStrategy.WRAP;
  if (style.bd) {
    const border: NonNullable<Cell["c"]>["border"] = {};
    const keyMap: Record<"t" | "b" | "l" | "r", "top" | "bottom" | "left" | "right"> = {
      t: "top",
      b: "bottom",
      l: "left",
      r: "right",
    };
    (["t", "b", "l", "r"] as const).forEach((k) => {
      const side = style.bd?.[k];
      if (side?.s) {
        const sideObj: BorderSide = { style: borderStyleToModel(side.s) };
        const col = univerColorToModel(side.cl);
        if (col) sideObj.color = col;
        border[keyMap[k]] = sideObj;
      }
    });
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
 * should set it on the returned model.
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

    const merges = ws?.mergeData?.map(rangeToA1).filter(Boolean) as string[] | undefined;
    const sheet: SheetModel = { name, rows: trimGrid(rows) };
    if (merges?.length) sheet.merges = merges;

    // Read back column widths / row heights / default size from the snapshot so
    // a model built from Univer keeps the imported layout (Task 11). Univer stores
    // pixels; convert back to native ExcelJS chars/pt so a later modelToExcelJS
    // writes correct values (Task 12b). Round-trip is approximate for widths.
    const columnWidths: Record<number, number> = {};
    if (ws?.columnData) {
      for (const [c, col] of Object.entries(ws.columnData)) {
        if (col?.w != null) columnWidths[Number(c)] = pxToCharWidth(col.w);
      }
    }
    const rowHeights: Record<number, number> = {};
    if (ws?.rowData) {
      for (const [r, row] of Object.entries(ws.rowData)) {
        if (row?.h != null) rowHeights[Number(r)] = pxToRowHeight(row.h);
      }
    }
    if (Object.keys(columnWidths).length > 0) sheet.columnWidths = columnWidths;
    if (Object.keys(rowHeights).length > 0) sheet.rowHeights = rowHeights;
    if (ws?.defaultColumnWidth != null) sheet.defaultColumnWidth = pxToCharWidth(ws.defaultColumnWidth);
    if (ws?.defaultRowHeight != null) sheet.defaultRowHeight = pxToRowHeight(ws.defaultRowHeight);
    return sheet;
  });

  return { sheets, activeSheet: 0 };
}

/* ------------------------------------------------------------------ */
/* Merge range helpers (A1 string <=> Univer IRange)                   */
/* ------------------------------------------------------------------ */

/** Univer `IRange` (0-based, end-exclusive) -> A1 string like `A1:C1`. */
function rangeToA1(r: IRange): string {
  return `${indexToCol(r.startColumn)}${r.startRow + 1}:${indexToCol(Math.max(r.startColumn, r.endColumn - 1))}${r.endRow}`;
}
/** A1 string like `A1:C1` -> Univer `IRange` (0-based, end-exclusive). */
function a1ToRange(a1: string): IRange | null {
  const r = parseRange(a1);
  if (!r) return null;
  return {
    startRow: r.start.row - 1,
    startColumn: r.start.col,
    endRow: r.end.row,
    endColumn: r.end.col + 1,
  };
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
 * Unwrap an ExcelJS cell value into a primitive that Univer can render (or
 * `null` for empty). ExcelJS stores several rich value shapes as objects, and
 * passing those straight to Univer's `String()` renders `[object Object]`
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
  const defaultColumnWidth =
    typeof ws.properties.defaultColWidth === "number" ? ws.properties.defaultColWidth : 9;
  const defaultRowHeight =
    typeof ws.properties.defaultRowHeight === "number" ? ws.properties.defaultRowHeight : 15;

  const columnWidths: Record<number, number> = {};
  const cols = ws.columns ?? [];
  for (let i = 0; i < cols.length; i++) {
    const w = cols[i]?.width;
    if (typeof w === "number" && Math.abs(w - defaultColumnWidth) > 1e-9) {
      columnWidths[i] = w;
    }
  }

  const rowHeights: Record<number, number> = {};
  for (let r = 1; r <= ws.rowCount; r++) {
    const h = ws.getRow(r).height;
    if (typeof h === "number" && Math.abs(h - defaultRowHeight) > 1e-9) {
      rowHeights[r - 1] = h;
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
    // the imported sizing isn't collapsed or wrapped on export (Task 11).
    if (sheet.defaultColumnWidth != null) {
      ws.properties.defaultColWidth = sheet.defaultColumnWidth;
    }
    if (sheet.defaultRowHeight != null) {
      ws.properties.defaultRowHeight = sheet.defaultRowHeight;
    }
    if (sheet.columnWidths) {
      for (const [c, w] of Object.entries(sheet.columnWidths)) {
        ws.getColumn(Number(c) + 1).width = w;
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
