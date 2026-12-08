import { parseA1, parseRange, indexToCol, colToIndex, parseColumn } from "./a1";

describe("a1", () => {
  it("parses a single A1 cell to 0-indexed row/col", () => {
    expect(parseA1("B3")).toEqual({ row: 3, col: 1 });
    expect(parseA1("A1")).toEqual({ row: 1, col: 0 });
    expect(parseA1("$C$5")).toEqual({ row: 5, col: 2 });
  });
  it("returns null for invalid cell refs", () => {
    expect(parseA1("3B")).toBeNull();
    expect(parseA1("")).toBeNull();
    expect(parseA1("ZZZ99999")).toEqual({ row: 99999, col: 18277 });
  });
  it("parses a range A1:C3", () => {
    expect(parseRange("A1:C3")).toEqual({ start: { row: 1, col: 0 }, end: { row: 3, col: 2 } });
  });
  it("treats a single A1 cell as a 1x1 range", () => {
    expect(parseRange("B2")).toEqual({ start: { row: 2, col: 1 }, end: { row: 2, col: 1 } });
  });
  it("converts column indexes/letters", () => {
    expect(indexToCol(0)).toBe("A");
    expect(indexToCol(26)).toBe("AA");
    expect(colToIndex("AA")).toBe(26);
    expect(parseColumn("C")).toBe(2);
    expect(parseColumn("C:C")).toBe(2);
  });
});
