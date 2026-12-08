import { describe, it, expect } from "vitest";
import { copyRange, pasteCells, clearRange, insertRows, insertCols, deleteRows, deleteCols, CellRect } from "./editOps";
import type { WorkbookModel } from "./workbookModel";

function model(): WorkbookModel {
  return {
    activeSheet: 0,
    sheets: [
      {
        name: "S",
        rows: [
          [{ v: "a" }, { v: "b" }],
          [{ v: "c" }, { v: "d", c: { bold: true } }],
          [{ v: "e" }, { v: "f" }],
        ],
        merges: ["A1:B1", "B2:B3"],
      },
    ],
  };
}

const rect = (s: number, sc: number, e: number, ec: number): CellRect => ({ startRow: s, startCol: sc, endRow: e, endCol: ec });

describe("copyRange / pasteCells / clearRange", () => {
  it("copies a block, empty cells become {v:''}", () => {
    const m = model();
    const cells = copyRange(m.sheets[0], rect(0, 0, 1, 1));
    expect(cells).toHaveLength(2);
    expect(cells[0][0].v).toBe("a");
    expect(cells[1][1].v).toBe("d");
    expect(cells[1][1].c?.bold).toBe(true);
  });

  it("pasteCells writes a block at a new top-left immutably", () => {
    const m = model();
    const cells = copyRange(m.sheets[0], rect(0, 0, 0, 1)); // ["a","b"]
    const next = pasteCells(m, 0, 2, 0, cells);
    expect(next).not.toBe(m);
    expect(next.sheets[0].rows[2][0].v).toBe("a");
    expect(next.sheets[0].rows[2][1].v).toBe("b");
    // original untouched
    expect(m.sheets[0].rows[2][0].v).toBe("e");
  });

  it("clearRange clears value+formula, keeps style", () => {
    const m = model();
    const next = clearRange(m, 0, rect(1, 1, 1, 1));
    expect(next.sheets[0].rows[1][1].v).toBe("");
    expect(next.sheets[0].rows[1][1].c?.bold).toBe(true);
  });
});

describe("insertRows / deleteRows (merge remap)", () => {
  it("insertRows shifts merges below the insertion point and extends spanning merges", () => {
    const m = model(); // merges A1:B1, B2:B3
    const next = insertRows(m, 0, 1, 1); // insert empty row at array index 1
    expect(next.sheets[0].rows).toHaveLength(4);
    expect(next.sheets[0].rows[1].length).toBe(0);
    // A1:B1 (row0) unaffected; B2:B3 (rows1-2) shift down one -> B3:B4
    expect(next.sheets[0].merges).toContain("A1:B1");
    expect(next.sheets[0].merges).toContain("B3:B4");
  });

  it("deleteRows removes rows and collapses a fully-deleted merge", () => {
    const m = { activeSheet: 0, sheets: [{ name: "S", rows: [[{ v: 1 }], [{ v: 2 }], [{ v: 3 }]], merges: ["A1:A3"] }] } as WorkbookModel;
    const next = deleteRows(m, 0, 0, 2); // delete rows 1-2 of A1:A3 -> leaves A1:A1
    expect(next.sheets[0].rows).toHaveLength(1);
    expect(next.sheets[0].merges).toEqual(["A1:A1"]);
  });

  it("deleteRows remaps merges fully below the deleted block", () => {
    const next = deleteRows(model(), 0, 1, 1); // delete array index 1 (row2)
    expect(next.sheets[0].rows).toHaveLength(2);
    // B2:B3 (rows1-2) loses row 1 -> now B2:B2
    expect(next.sheets[0].merges).toContain("B2:B2");
  });
});

describe("insertCols / deleteCols", () => {
  it("insertCols inserts empty columns and shifts merges", () => {
    const next = insertCols(model(), 0, 1, 1);
    expect(next.sheets[0].rows[0]).toHaveLength(3);
    expect(next.sheets[0].merges).toContain("A1:C1"); // A1:B1 extended across inserted col
    expect(next.sheets[0].merges).toContain("C2:C3");
  });

  it("deleteCols removes columns", () => {
    const next = deleteCols(model(), 0, 0, 1);
    expect(next.sheets[0].rows[0]).toHaveLength(1);
  });
});
