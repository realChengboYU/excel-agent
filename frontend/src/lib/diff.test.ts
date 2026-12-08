import { diffSheets } from "./diff";
import type { SheetModel } from "./workbookModel";

const sheet = (rows: unknown[][], name = "S"): SheetModel => ({
  name,
  rows: rows.map((r) => r.map((v) => ({ v }))),
});

describe("diffSheets", () => {
  it("returns entries for changed cells with before/after values", () => {
    const before = [sheet([["a", 1], ["b", 2]])];
    const after = [sheet([["a", 1], ["b", 99]])];
    const diff = diffSheets(before, after);
    expect(diff).toEqual([{ sheet: "S", a1: "B2", before: 2, after: 99 }]);
  });

  it("returns empty when snapshots are equal", () => {
    const s = [sheet([["a", 1]])];
    expect(diffSheets(s, s)).toEqual([]);
  });

  it("detects added rows/columns", () => {
    const before = [sheet([["a"]])];
    const after = [sheet([["a", "new"]])];
    expect(diffSheets(before, after)).toContainEqual({ sheet: "S", a1: "B1", before: undefined, after: "new" });
  });

  it("matches sheets by name and ignores removed sheets", () => {
    const before = [sheet([["a"]], "A"), sheet([["x"]], "B")];
    const after = [sheet([["a"]], "A")];
    const diff = diffSheets(before, after);
    expect(diff.some((d) => d.sheet === "B")).toBe(false);
  });
});
