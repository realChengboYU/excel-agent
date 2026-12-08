import { describe, it, expect } from "vitest";
import { fillSeries, applyFill } from "./fill";
import type { WorkbookModel } from "./workbookModel";

describe("fillSeries", () => {
  it("extends an arithmetic numeric series", () => {
    expect(fillSeries([1, 2, 3])).toEqual([4, 5, 6]);
  });
  it("repeats non-numeric values", () => {
    expect(fillSeries(["x", "x"])).toEqual(["x", "x"]);
  });
  it("handles a single value by repeating", () => {
    expect(fillSeries([7])).toEqual([7]);
  });
});

describe("applyFill", () => {
  function m(): WorkbookModel {
    return {
      activeSheet: 0,
      sheets: [
        {
          name: "S",
          rows: [
            [{ v: 1 }, { v: 2 }, { v: 3 }],
            [{ v: 4 }, { v: 5 }, { v: 6 }],
          ],
        },
      ],
    };
  }
  it("fills down an arithmetic series from a vertical source column", () => {
    const mm = { activeSheet: 0, sheets: [{ name: "S", rows: [[{ v: 1 }], [{ v: 2 }], [{ v: 3 }]] }] };
    const src = { startRow: 0, startCol: 0, endRow: 2, endCol: 0 };
    const dst = { startRow: 0, startCol: 0, endRow: 4, endCol: 0 };
    const next = applyFill(mm, 0, src, dst);
    expect(next.sheets[0].rows[3][0].v).toBe(4);
    expect(next.sheets[0].rows[4][0].v).toBe(5);
  });
  it("fills right copying text values", () => {
    const mm = { activeSheet: 0, sheets: [{ name: "S", rows: [[{ v: "tag" }]] }] };
    const next = applyFill(mm, 0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { startRow: 0, startCol: 0, endRow: 0, endCol: 2 });
    expect(next.sheets[0].rows[0][1].v).toBe("tag");
    expect(next.sheets[0].rows[0][2].v).toBe("tag");
  });
});
