/**
 * Direct OOXML style importer (the "reliable" path).
 *
 * ExcelJS reads cell styles through its own xlsx loader, which can drop some
 * fidelity (theme colors, per-side border colors, east-asian font names, some
 * fills). To restore a workbook's styles 100% we do what docentra-style import
 * needs and stay symmetric with the export side (`cellStyleToExcelJS`): read
 * the raw XLSX (a ZIP) and parse `xl/styles.xml` plus each worksheet's
 * `<c s="..">` cell-style index directly.
 *
 *   - `xl/styles.xml`  -> `fonts`, `fills`, `borders`, `numFmts`, `cellXfs`
 *   - `xl/workbook.xml`+`_rels` -> sheet name -> `xl/worksheets/sheetN.xml`
 *   - each `<c r="A1" s="5">`  -> `cellXfs[5]` -> a `CellStyle`
 *
 * The parser produces the same `CellStyle` shape the model/Univer/export use,
 * so a style imported this way round-trips through `modelToExcelJS` losslessly.
 *
 * This module is pure TS (no DOM / Univer), uses `fast-xml-parser` (cross
 * environment) and `jszip` (ZIP reading), so it runs in the browser and in
 * vitest/node.
 */
import JSZip from "jszip";
import { XMLParser } from "fast-xml-parser";
import type { BorderSide, Cell, CellStyle, ColorRef, SheetModel, WorkbookModel } from "./workbookModel";
import { parseA1 } from "./a1";

/* ------------------------------------------------------------------ */
/* fast-xml-parser helpers                                             */
/* ------------------------------------------------------------------ */

const xml = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  parseTagValue: false,
  parseAttributeValue: false,
});

function toArray(x: unknown): unknown[] {
  if (x == null) return [];
  return Array.isArray(x) ? x : [x];
}

/** Read an attribute off a parsed node, tolerating numbers-as-strings. */
function attr(node: Record<string, unknown> | undefined | null, name: string): string | undefined {
  const v = node?.[`@_${name}`];
  if (v == null) return undefined;
  return String(v);
}

function numAttr(node: Record<string, unknown> | undefined | null, name: string): number | undefined {
  const v = attr(node, name);
  if (v === undefined) return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

/* ------------------------------------------------------------------ */
/* Style tables from `xl/styles.xml`                                   */
/* ------------------------------------------------------------------ */

interface FontSpec {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean | string;
  strike?: boolean;
  size?: number;
  color?: ColorRef;
  name?: string;
  eastAsia?: string;
  charset?: number;
}
interface FillSpec {
  type?: "pattern" | "gradient" | "none";
  pattern?: string;
  fg?: ColorRef;
}
interface BorderSpec {
  left?: { style: string; color?: ColorRef };
  right?: { style: string; color?: ColorRef };
  top?: { style: string; color?: ColorRef };
  bottom?: { style: string; color?: ColorRef };
}
interface AlignmentSpec {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
}
interface XfSpec {
  numFmtId?: number;
  fontId?: number;
  fillId?: number;
  borderId?: number;
  alignment?: AlignmentSpec;
}

interface StyleTables {
  numFmts: Record<number, string>;
  fonts: FontSpec[];
  fills: FillSpec[];
  borders: BorderSpec[];
  cellXfs: XfSpec[];
  /** sheet display name -> `xl/worksheets/sheetN.xml` path. */
  sheetXml: Record<string, string>;
}

/** Standard built-in number-format codes (Excel `numFmtId` -> `formatCode`). */
const BUILTIN_NUMFMT: Record<number, string> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  5: "$#,##0_);($#,##0)",
  6: "$#,##0_);[Red]($#,##0)",
  7: "$#,##0.00_);($#,##0.00)",
  8: "$#,##0.00_);[Red]($#,##0.00)",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "m/d/yyyy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yyyy h:mm",
  37: "#,##0_);(#,##0)",
  38: "#,##0_);[Red](#,##0)",
  39: "#,##0.00_);(#,##0.00)",
  40: "#,##0.00_);[Red](#,##0.00)",
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mm:ss.0",
  48: "##0.0E+0",
  49: "@",
};

function parseColor(node: Record<string, unknown> | undefined | null): ColorRef | undefined {
  if (!node) return undefined;
  const rgb = attr(node, "rgb");
  if (rgb) return { argb: rgb.length === 6 ? `FF${rgb}` : rgb };
  const theme = numAttr(node, "theme");
  if (theme !== undefined) {
    const tint = numAttr(node, "tint");
    return tint !== undefined ? { theme, tint } : { theme };
  }
  const indexed = numAttr(node, "indexed");
  if (indexed !== undefined) return { indexed };
  return undefined;
}

function parseFont(node: Record<string, unknown>): FontSpec {
  const out: FontSpec = {};
  if (node.b != null) out.bold = true;
  if (node.i != null) out.italic = true;
  if (node.u != null) {
    const val = attr(node.u as Record<string, unknown>, "val");
    out.underline = val === undefined ? true : val;
  }
  if (node.strike != null) out.strike = true;
  const size = numAttr(node.sz as Record<string, unknown>, "val");
  if (size !== undefined) out.size = size;
  const color = parseColor(node.color as Record<string, unknown>);
  if (color) out.color = color;
  const name = attr(node.name as Record<string, unknown>, "val");
  if (name) out.name = name;
  const charset = numAttr(node.charset as Record<string, unknown>, "val");
  if (charset !== undefined) out.charset = charset;
  return out;
}

function parseFill(node: Record<string, unknown>): FillSpec {
  const out: FillSpec = {};
  const pf = node.patternFill as Record<string, unknown> | undefined;
  if (pf) {
    out.type = "pattern";
    out.pattern = attr(pf, "patternType") ?? "solid";
    const fg = parseColor(pf.fgColor as Record<string, unknown>);
    if (fg) out.fg = fg;
  } else if (node.gradientFill != null) {
    out.type = "gradient";
  } else {
    out.type = "none";
  }
  return out;
}

function parseBorder(node: Record<string, unknown>): BorderSpec {
  const out: BorderSpec = {};
  for (const side of ["left", "right", "top", "bottom"] as const) {
    const s = node[side] as Record<string, unknown> | undefined;
    if (!s) continue;
    const style = attr(s, "style");
    if (style) {
      const sideObj: { style: string; color?: ColorRef } = { style };
      const color = parseColor(s.color as Record<string, unknown>);
      if (color) sideObj.color = color;
      out[side] = sideObj;
    }
  }
  return out;
}

function parseAlignment(node: Record<string, unknown> | undefined | null): AlignmentSpec {
  const out: AlignmentSpec = {};
  if (!node) return out;
  const h = attr(node, "horizontal");
  if (h) out.horizontal = h;
  const v = attr(node, "vertical");
  if (v) out.vertical = v;
  const wrap = attr(node, "wrapText");
  if (wrap !== undefined) out.wrapText = wrap === "1" || wrap === "true";
  return out;
}

function parseXf(node: Record<string, unknown>): XfSpec {
  const out: XfSpec = {};
  const numFmtId = numAttr(node, "numFmtId");
  if (numFmtId !== undefined) out.numFmtId = numFmtId;
  const fontId = numAttr(node, "fontId");
  if (fontId !== undefined) out.fontId = fontId;
  const fillId = numAttr(node, "fillId");
  if (fillId !== undefined) out.fillId = fillId;
  const borderId = numAttr(node, "borderId");
  if (borderId !== undefined) out.borderId = borderId;
  const alignment = parseAlignment(node.alignment as Record<string, unknown> | undefined);
  if (Object.keys(alignment).length) out.alignment = alignment;
  return out;
}

/** Parse `xl/styles.xml` into indexable style tables. */
function parseStyles(xmlText: string): Pick<StyleTables, "numFmts" | "fonts" | "fills" | "borders" | "cellXfs"> {
  const doc = xml.parse(xmlText) as Record<string, unknown>;
  const ss = doc.styleSheet as Record<string, unknown> | undefined;

  const numFmts: Record<number, string> = {};
  for (const nf of toArray((ss?.numFmts as Record<string, unknown> | undefined)?.numFmt)) {
    const id = numAttr(nf as Record<string, unknown>, "numFmtId");
    const code = attr(nf as Record<string, unknown>, "formatCode");
    if (id !== undefined && code) numFmts[id] = code;
  }

  const nfNode = (ss?.numFmts as Record<string, unknown> | undefined);
  void nfNode;
  const fonts: FontSpec[] = toArray((ss?.fonts as Record<string, unknown> | undefined)?.font).map((f) =>
    parseFont(f as Record<string, unknown>)
  );
  const fills: FillSpec[] = toArray((ss?.fills as Record<string, unknown> | undefined)?.fill).map((f) =>
    parseFill(f as Record<string, unknown>)
  );
  const borders: BorderSpec[] = toArray((ss?.borders as Record<string, unknown> | undefined)?.border).map((b) =>
    parseBorder(b as Record<string, unknown>)
  );
  const cellXfs: XfSpec[] = toArray((ss?.cellXfs as Record<string, unknown> | undefined)?.xf).map((x) =>
    parseXf(x as Record<string, unknown>)
  );

  return { numFmts, fonts, fills, borders, cellXfs };
}

/** Parse `xl/workbook.xml` + `_rels` to map each sheet's display name to its worksheet XML path. */
function parseSheetPaths(
  workbookXml: string,
  relsXml: string
): Record<string, string> {
  const doc = xml.parse(workbookXml) as Record<string, unknown>;
  const relDoc = xml.parse(relsXml) as Record<string, unknown>;

  const relMap: Record<string, string> = {};
  for (const rel of toArray((relDoc.Relationships as Record<string, unknown> | undefined)?.Relationship)) {
    const id = attr(rel as Record<string, unknown>, "Id");
    const target = attr(rel as Record<string, unknown>, "Target");
    if (id && target) relMap[id] = target.replace(/^\//, "");
  }

  const out: Record<string, string> = {};
  const sheets = toArray(
    ((doc.workbook as Record<string, unknown> | undefined)?.sheets as Record<string, unknown> | undefined)?.sheet
  );
  for (const sheet of sheets) {
    const name = attr(sheet as Record<string, unknown>, "name");
    // `r:id` is a namespaced attribute; fast-xml-parser exposes it as `@_r:id`.
    const rid: string | undefined =
      ((sheet as Record<string, unknown>)["@_r:id"] as string | undefined) ??
      attr(sheet as Record<string, unknown>, "id");
    if (name && rid && relMap[rid]) out[name] = `xl/${relMap[rid]}`;
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* xf index -> `CellStyle`                                             */
/* ------------------------------------------------------------------ */

/** Build a `CellStyle` from the `cellXfs[xfIndex]` reference. */
export function styleFromXf(xfIndex: number, tables: StyleTables): CellStyle | undefined {
  const xf = tables.cellXfs[xfIndex];
  if (!xf) return undefined;

  const out: CellStyle = {};

  // Font (skip the default font index 0, which carries no visual styling).
  if (xf.fontId != null && xf.fontId !== 0) {
    const f = tables.fonts[xf.fontId];
    if (f) {
      if (f.bold) out.bold = true;
      if (f.italic) out.italic = true;
      if (f.underline !== undefined) out.underline = f.underline;
      if (f.strike) out.strike = true;
      if (f.size !== undefined) out.fontSize = f.size;
      if (f.color) out.color = f.color;
      if (f.name) out.fontFamily = f.name;
    }
  }

  // Fill (skip default fills 0/1).
  if (xf.fillId != null && xf.fillId > 1) {
    const fl = tables.fills[xf.fillId];
    if (fl && fl.type !== "none") {
      out.fillType = fl.type;
      if (fl.pattern) out.fillPattern = fl.pattern;
      if (fl.fg) out.fill = fl.fg;
    }
  }

  // Border (skip default border 0).
  if (xf.borderId != null && xf.borderId !== 0) {
    const b = tables.borders[xf.borderId];
    if (b) {
      const border: NonNullable<Cell["c"]>["border"] = {};
      for (const side of ["left", "right", "top", "bottom"] as const) {
        const s = b[side];
        if (s) {
          const sideObj: BorderSide = { style: s.style };
          if (s.color) sideObj.color = s.color;
          border[side] = sideObj;
        }
      }
      if (Object.keys(border).length) out.border = border;
    }
  }

  // Number format (skip "General" id 0).
  if (xf.numFmtId != null && xf.numFmtId !== 0) {
    const code = tables.numFmts[xf.numFmtId] ?? BUILTIN_NUMFMT[xf.numFmtId];
    if (code) out.numFmt = code;
  }

  // Alignment.
  if (xf.alignment) {
    if (xf.alignment.horizontal) out.align = xf.alignment.horizontal as CellStyle["align"];
    if (xf.alignment.vertical) out.valign = xf.alignment.vertical as CellStyle["valign"];
    if (xf.alignment.wrapText !== undefined) out.wrapText = xf.alignment.wrapText;
  }

  return Object.keys(out).length > 0 ? out : undefined;
}

/* ------------------------------------------------------------------ */
/* Apply styles to a model sheet from its worksheet XML                */
/* ------------------------------------------------------------------ */

function applySheetStyles(sheet: SheetModel, sheetXml: string, tables: StyleTables): void {
  const doc = xml.parse(sheetXml) as Record<string, unknown>;
  const sheetData = (doc.worksheet as Record<string, unknown> | undefined)?.sheetData;
  if (!sheetData) return;

  for (const row of toArray((sheetData as Record<string, unknown>).row)) {
    for (const cell of toArray((row as Record<string, unknown>).c)) {
      const ref = attr(cell as Record<string, unknown>, "r");
      const sIdx = numAttr(cell as Record<string, unknown>, "s");
      if (!ref || sIdx === undefined) continue;
      const parsed = parseA1(ref);
      if (!parsed) continue;
      // `parseA1` is 1-based; the model grid is 0-based.
      const r = parsed.row - 1;
      const c = parsed.col;
      // Ensure the cell exists (a styled-but-not-valued cell may have been
      // trimmed by `readSheetCells`).
      sheet.rows[r] ??= [];
      const cellEntry = (sheet.rows[r][c] ??= { v: null });
      const style = styleFromXf(sIdx, tables);
      if (style) cellEntry.c = style;
      else delete cellEntry.c;
    }
  }
}

/* ------------------------------------------------------------------ */
/* Public entry point                                                  */
/* ------------------------------------------------------------------ */

/**
 * Overwrite the model's per-cell styles with the values read directly from the
 * XLSX (ZIP) OOXML, so fonts / sizes / colors / fills / borders / alignment are
 * restored 100% (symmetric with `modelToExcelJS`). Values, merges and layout
 * stay as ExcelJS produced them in `excelJSToModel`; this only replaces the
 * style (`Cell.c`) on cells that reference a style.
 */
export async function applyStylesFromOoxml(model: WorkbookModel, data: ArrayBuffer): Promise<void> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(data);
  } catch {
    // Not a ZIP (unsupported input): leave styles as ExcelJS read them.
    return;
  }

  const stylesFile = zip.file("xl/styles.xml");
  const workbookFile = zip.file("xl/workbook.xml");
  const relsFile = zip.file("xl/_rels/workbook.xml.rels");
  if (!stylesFile || !workbookFile) return;

  const [stylesXml, workbookXml, relsXml] = await Promise.all([
    stylesFile.async("string"),
    workbookFile.async("string"),
    relsFile ? relsFile.async("string") : Promise.resolve(""),
  ]);

  const tables: StyleTables = {
    ...parseStyles(stylesXml),
    sheetXml: parseSheetPaths(workbookXml, relsXml),
  };

  for (const sheet of model.sheets) {
    const path = tables.sheetXml[sheet.name];
    if (!path) continue;
    const file = zip.file(path);
    if (!file) continue;
    const sheetXml = await file.async("string");
    applySheetStyles(sheet, sheetXml, tables);
  }
}

/* ------------------------------------------------------------------ */
/* Theme / indexed color materialization                               */
/* ------------------------------------------------------------------ */

/**
 * The classic Office theme color slots (index -> slot name). Theme indices in
 * OOXML references are 0=Background 1 (lt1), 1=Text 1 (dk1), 2=Background 2
 * (lt2), 3=Text 2 (dk2), 4-9=accent1-6, 10=hlink, 11=folHlink.
 */
const THEME_SLOT: string[] = [
  "lt1", "dk1", "lt2", "dk2",
  "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
  "hlink", "folHlink",
];

/** Fallback theme palette (Office 2007, matching the source file's theme). */
const DEFAULT_THEME: string[] = [
  "FFFFFF", "000000", "EEECE1", "1F497D",
  "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646",
  "0000FF", "800080",
];

/** Standard 32-entry Excel indexed palette (extends to 64 with gray ROMB). */
const INDEXED_COLORS: string[] = [
  "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
  "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
  "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
  "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
  "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
  "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
  "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
  "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
];

function hexToInt(hex: string): number {
  return parseInt(hex, 16);
}

/** Apply an Excel tint (luminance adjustment) to a `#RRGGBB`-ish numeric colour. */
function applyTint(rgb: number, tint: number): number {
  let r = (rgb >> 16) & 0xff;
  let g = (rgb >> 8) & 0xff;
  let b = rgb & 0xff;
  if (tint > 0) {
    r += (255 - r) * tint;
    g += (255 - g) * tint;
    b += (255 - b) * tint;
  } else if (tint < 0) {
    r *= (1 + tint);
    g *= (1 + tint);
    b *= (1 + tint);
  }
  const rr = Math.max(0, Math.min(255, Math.round(r)));
  const gg = Math.max(0, Math.min(255, Math.round(g)));
  const bb = Math.max(0, Math.min(255, Math.round(b)));
  return (rr << 16) | (gg << 8) | bb;
}

function intToARGB(rgb: number): string {
  return "FF" + rgb.toString(16).padStart(6, "0").toUpperCase();
}

/** Parse `xl/theme/theme1.xml`, returning the 12-slot palette as `#RRGGBB` strings. */
async function parseThemePalette(zip: JSZip): Promise<string[] | undefined> {
  const file = zip.file("xl/theme/theme1.xml");
  if (!file) return undefined;
  const xmlText = await file.async("string");
  const doc = xml.parse(xmlText) as Record<string, unknown>;
  const theme = (doc["a:theme"] ?? doc.theme) as Record<string, unknown> | undefined;
  const clrScheme = (theme?.["a:clrScheme"] ?? theme?.clrScheme) as Record<string, unknown> | undefined;
  if (!clrScheme) return undefined;

  const palette = [...DEFAULT_THEME];
  let found = false;
  for (const [idx, slot] of THEME_SLOT.entries()) {
    const node = (clrScheme[`a:${slot}`] ?? clrScheme[slot]) as Record<string, unknown> | undefined;
    if (!node) continue;
    let hex: string | undefined;
    const srgb = (node["a:srgbClr"] ?? node.srgbClr) as Record<string, unknown> | undefined;
    if (srgb) hex = attr(srgb, "val");
    else {
      const sys = (node["a:sysClr"] ?? node.sysClr) as Record<string, unknown> | undefined;
      if (sys) hex = attr(sys, "lastClr");
    }
    if (hex && /^[0-9a-fA-F]{6}$/.test(hex)) {
      palette[idx] = hex.toUpperCase();
      found = true;
    }
  }
  return found ? palette : undefined;
}

/** Materialize a single `ColorRef` in place: resolve theme/indexed -> `argb`. */
function materializeColorRef(c: ColorRef | undefined, palette: string[] | undefined): void {
  if (!c) return;
  if (c.argb || c.hex) return;
  let rgb: number | undefined;
  if (c.theme != null) {
    const hex = (palette ?? DEFAULT_THEME)[c.theme] ?? DEFAULT_THEME[c.theme];
    if (hex) {
      let v = hexToInt(hex);
      if (c.tint != null && c.tint !== 0) v = applyTint(v, c.tint);
      rgb = v;
    }
  } else if (c.indexed != null) {
    const hex = INDEXED_COLORS[c.indexed];
    if (hex) {
      let v = hexToInt(hex);
      if (c.tint != null && c.tint !== 0) v = applyTint(v, c.tint);
      rgb = v;
    }
  }
  if (rgb != null) c.argb = intToARGB(rgb);
}

/**
 * Walk every styled cell and turn theme/indexed `ColorRef`s into explicit
 * `argb` colours (keeping the `theme`/`tint` references so export round-trips).
 * This makes `resolveColor` work so the grid can paint themed fills/fonts/
 * borders. Reads the workbook's own `theme1.xml` palette; falls back to the
 * classic Office theme and the standard indexed palette otherwise.
 */
export async function materializeThemeColors(model: WorkbookModel, data: ArrayBuffer): Promise<void> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(data);
  } catch {
    return;
  }
  const palette = await parseThemePalette(zip);
  for (const sheet of model.sheets) {
    for (const row of sheet.rows) {
      if (!row) continue;
      for (const cell of row) {
        if (!cell?.c) continue;
        materializeColorRef(cell.c.color, palette);
        materializeColorRef(cell.c.fill, palette);
        const b = cell.c.border;
        if (!b) continue;
        for (const side of ["left", "right", "top", "bottom"] as const) {
          materializeColorRef(b[side]?.color, palette);
        }
      }
    }
  }
}
