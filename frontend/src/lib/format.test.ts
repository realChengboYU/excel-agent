import { describe, it, expect } from "vitest";
import { setCellFormat, duplicateSheet } from "./format";
import type { WorkbookModel } from "./workbookModel";

function m(): WorkbookModel {
  return {
    activeSheet: 0,
    sheets: [
      {
        name: "S",
        rows: [
          [{ v: "a", c: { bold: true, color: { argb: "FFFF0000" } } }, { v: "b" }],
          [{ v: "c" }, { v: "d" }],
        ],
      },
    ],
  };
}

describe("setCellFormat", () => {
  it("applies a partial style to the range and preserves other style", () => {
    const next = setCellFormat(m(), 0, { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { italic: true, fontSize: 16 });
    expect(next).not.toBe(m());
    const cell = next.sheets[0].rows[0][0];
    expect(cell.c?.bold).toBe(true); // preserved
    expect(cell.c?.italic).toBe(true); // applied
    expect(cell.c?.fontSize).toBe(16);
    expect(cell.c?.color?.argb).toBe("FFFF0000"); // preserved
    // untouched cell
    expect(next.sheets[0].rows[1][0].c).toBeUndefined();
  });

  it("creates intermediate rows/cols and fills empty cells", () => {
    const next = setCellFormat(m(), 0, { startRow: 2, startCol: 0, endRow: 2, endCol: 2 }, { bold: true });
    expect(next.sheets[0].rows[2][2].v).toBe("");
    expect(next.sheets[0].rows[2][2].c?.bold).toBe(true);
  });
});

describe("duplicateSheet", () => {
  it("clones the sheet with a 副本 suffix and appends it", () => {
    const next = duplicateSheet(m(), 0);
    expect(next.sheets).toHaveLength(2);
    expect(next.sheets[1].name).toBe("S 副本");
    expect(next.sheets[1].rows[0][0].v).toBe("a");
    expect(next.sheets[1]).not.toBe(next.sheets[0]);
  });
});
