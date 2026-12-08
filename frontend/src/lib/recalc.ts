import { parseA1, parseRange, indexToCol } from "./a1";
import { computeFormula, type FormulaContext, type CellValue } from "./formula";
import type { SheetModel } from "./workbookModel";

function isFormula(cell: { f?: string } | undefined): cell is { f: string; v: unknown } {
  return !!cell && typeof cell.f === "string" && cell.f.trim() !== "";
}

/**
 * Recompute the displayed value of every formula cell in a sheet. Non-formula
 * values are left untouched. Formulas are resolved by reading the sheet's own
 * cells (other formula cells are resolved lazily and cached), and a circular
 * reference between cells yields "#REF!" rather than recursing forever.
 */
export function recalcSheet(sheet: SheetModel): SheetModel {
  const rows = sheet.rows.map((r) => r.map((c) => ({ ...c })));
  const computed = new Map<string, CellValue>();
  const inProgress = new Set<string>();

  const ctx: FormulaContext = {
    getCell: (a1) => {
      if (inProgress.has(a1)) return "#REF!";
      if (computed.has(a1)) return computed.get(a1);
      const ref = parseA1(a1);
      if (!ref) return undefined;
      const cell = rows[ref.row - 1]?.[ref.col];
      if (!cell) return undefined;
      if (isFormula(cell)) {
        inProgress.add(a1);
        const v = computeFormula(cell.f, ctx);
        inProgress.delete(a1);
        computed.set(a1, v);
        return v;
      }
      return cell.v as CellValue;
    },
    getRange: (range) => {
      const p = parseRange(range);
      if (!p) return [];
      const out: CellValue[] = [];
      for (let r = p.start.row - 1; r <= p.end.row - 1; r++) {
        for (let c = p.start.col; c <= p.end.col; c++) {
          out.push(ctx.getCell(`${indexToCol(c)}${r + 1}`));
        }
      }
      return out;
    },
    sheet: sheet.name,
    activeSheet: sheet.name,
  };

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (isFormula(cell)) {
        const key = `${indexToCol(c)}${r + 1}`;
        cell.v = ctx.getCell(key);
      }
    }
  }

  return { ...sheet, rows };
}
