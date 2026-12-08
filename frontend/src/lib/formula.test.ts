import { computeFormula, type FormulaContext, type CellValue } from "./formula";
import { parseRange, indexToCol } from "./a1";

const ctx = (cells: Record<string, CellValue>): FormulaContext => ({
  getCell: (a) => cells[a],
  getRange: (range) => {
    const p = parseRange(range);
    if (!p) return [];
    const out: CellValue[] = [];
    for (let r = p.start.row - 1; r <= p.end.row - 1; r++) {
      for (let c = p.start.col; c <= p.end.col; c++) {
        const key = `${indexToCol(c)}${r + 1}`;
        out.push(cells[key]);
      }
    }
    return out;
  },
  sheet: "S",
  activeSheet: "S",
});

describe("computeFormula", () => {
  it("sums a range", () => {
    const c = ctx({ A1: 1, A2: 2, A3: 3 });
    expect(computeFormula("=SUM(A1:A3)", c)).toBe(6);
  });
  it("does arithmetic with precedence and parens", () => {
    const c = ctx({});
    expect(computeFormula("=1+2*3", c)).toBe(7);
    expect(computeFormula("=(1+2)*3", c)).toBe(9);
  });
  it("evaluates IF with a comparison", () => {
    const c = ctx({ A1: 10 });
    expect(computeFormula('=IF(A1>5,"high","low")', c)).toBe("high");
    expect(computeFormula('=IF(A1>5,"high","low")', ctx({ A1: 2 }))).toBe("low");
  });
  it("rounds to a number of digits", () => {
    expect(computeFormula("=ROUND(2.345,2)", ctx({}))).toBeCloseTo(2.35, 2);
  });
  it("returns error strings instead of throwing", () => {
    expect(computeFormula("=1/0", ctx({}))).toBe("#DIV/0!");
    expect(computeFormula("=FOO(1)", ctx({}))).toBe("#NAME?");
    expect(computeFormula("=1+", ctx({}))).toBe("#VALUE!");
  });
  it("reads a single cell reference", () => {
    const c = ctx({ A1: 5 });
    expect(computeFormula("=A1+10", c)).toBe(15);
  });
  it("detects a circular reference", () => {
    const c = ctx({ A1: "=A1+1" });
    expect(computeFormula("=A1", c)).toBe("#REF!");
  });
  it("supports text functions", () => {
    const c = ctx({});
    expect(computeFormula('=UPPER("hi")', c)).toBe("HI");
    expect(computeFormula('=LEN("abcd")', c)).toBe(4);
    expect(computeFormula('=LEFT("hello",2)', c)).toBe("he");
  });
  it("returns the expression itself when it is not a formula", () => {
    expect(computeFormula("hello", ctx({}))).toBe("hello");
  });
});
