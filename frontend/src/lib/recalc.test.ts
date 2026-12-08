import { recalcSheet } from "./recalc";
import type { SheetModel } from "./workbookModel";

const sheet = (rows: Array<Array<{ v?: unknown; f?: string }>>, name = "S"): SheetModel => ({
  name,
  rows: rows.map((r) => r.map((c) => ({ v: c.v ?? "", ...(c.f ? { f: c.f } : {}) }))),
});

describe("recalcSheet", () => {
  it("computes a single formula cell from a range", () => {
    const s = sheet([[{ v: 1 }, { v: 2 }, { v: 3 }, { f: "=SUM(A1:C1)" }]]);
    const out = recalcSheet(s);
    expect(out.rows[0][3].v).toBe(6);
  });
  it("resolves chained formulas", () => {
    const s = sheet([[{ v: 1 }, { f: "=A1+1" }, { f: "=B1+2" }]]);
    const out = recalcSheet(s);
    expect(out.rows[0][1].v).toBe(2);
    expect(out.rows[0][2].v).toBe(4);
  });
  it("marks a circular reference as #REF!", () => {
    const s = sheet([[{ f: "=B1" }, { f: "=A1" }]]);
    const out = recalcSheet(s);
    expect(out.rows[0][0].v).toBe("#REF!");
    expect(out.rows[0][1].v).toBe("#REF!");
  });
  it("leaves non-formula values untouched", () => {
    const s = sheet([[{ v: 10 }]]);
    const out = recalcSheet(s);
    expect(out.rows[0][0].v).toBe(10);
  });
  it("sums a range that contains a formula cell", () => {
    const s = sheet([[{ v: 1 }, { f: "=SUM(A1:A2)" }], [{ f: "=2" }]]);
    const out = recalcSheet(s);
    expect(out.rows[0][1].v).toBe(3);
    expect(out.rows[1][0].v).toBe(2);
  });
  it("does not mutate the input sheet", () => {
    const s = sheet([[{ v: 1 }, { f: "=A1+1" }]]);
    recalcSheet(s);
    expect(s.rows[0][1].v).toBe("");
  });
});
