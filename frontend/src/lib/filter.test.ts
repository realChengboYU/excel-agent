import { collectUnique } from "./filter";
import type { Cell } from "./workbookModel";

const cell = (v: unknown, f?: string): Cell => (f ? { v, f } : { v });

describe("collectUnique", () => {
  it("collects distinct values with counts", () => {
    const rows: Cell[][] = [[cell("a"), cell(1)], [cell("b"), cell(2)], [cell("a"), cell(3)]];
    const uniq = collectUnique(rows, 0);
    expect(uniq).toEqual([
      { value: "a", count: 2 },
      { value: "b", count: 1 },
    ]);
  });
  it("drops null/empty values", () => {
    const rows: Cell[][] = [[cell("")], [cell(null)], [cell("x")]];
    const uniq = collectUnique(rows, 0);
    expect(uniq).toEqual([{ value: "x", count: 1 }]);
  });
  it("records the raw formula for formula cells", () => {
    const rows: Cell[][] = [
      [cell(6, "=SUM(A1:A2)"), cell("x")],
      [cell(6, "=SUM(A1:A2)"), cell("x")],
      [cell(7, "=SUM(A1:A3)"), cell("y")],
    ];
    const uniq = collectUnique(rows, 0);
    expect(uniq).toEqual([
      { value: 6, count: 2, raw: "=SUM(A1:A2)" },
      { value: 7, count: 1, raw: "=SUM(A1:A3)" },
    ]);
  });
});
