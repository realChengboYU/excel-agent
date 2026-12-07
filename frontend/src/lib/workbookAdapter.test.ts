import { modelToUniver, univerToModel } from "./workbookAdapter";
import type { WorkbookModel } from "./workbookModel";

describe("modelToUniver / univerToModel", () => {
  it("round-trips a 2x2 model into univer data and back", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Sheet1",
          rows: [
            [{ v: "Name" }, { v: "Age" }],
            [{ v: "Ada", f: "=A1" }, { v: 36 }],
          ],
        },
      ],
    };

    const data = modelToUniver(model);

    // Snapshot shape: one sheet, sheetOrder mirrors it, cellData keyed by row/col.
    expect(data.sheetOrder).toEqual(["sheet-1"]);
    const sheet = data.sheets["sheet-1"];
    expect(sheet?.name).toBe("Sheet1");
    expect(sheet?.rowCount).toBe(2);
    expect(sheet?.columnCount).toBe(2);
    // Cells land at numeric row/col keys; formula cells carry only `f`.
    expect(sheet?.cellData?.[0]?.[0]?.v).toBe("Name");
    expect(sheet?.cellData?.[1]?.[0]?.f).toBe("=A1");
    expect(sheet?.cellData?.[1]?.[1]?.v).toBe(36);

    // Round-trip back into a WorkbookModel.
    const back = univerToModel(data);
    expect(back.sheets).toHaveLength(1);
    expect(back.sheets[0].name).toBe("Sheet1");
    expect(back.sheets[0].rows[0][0].v).toBe("Name");
    expect(back.sheets[0].rows[0][1].v).toBe("Age");
    expect(back.sheets[0].rows[1][0].f).toBe("=A1");
    expect(back.sheets[0].rows[1][1].v).toBe(36);
  });

  it("carries a numeric value through round-trip", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [{ name: "Data", rows: [[{ v: 42 }]] }],
    };
    const back = univerToModel(modelToUniver(model));
    expect(back.sheets[0].rows[0][0].v).toBe(42);
  });

  it("preserves cell style (bold + numFmt) through round-trip", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Styling",
          rows: [[{ v: 12345, c: { bold: true, numFmt: "#,##0" } }]],
        },
      ],
    };

    // Write side: model `c` -> Univer `s` (bl = bold, n = number-format).
    const data = modelToUniver(model);
    const cell = data.sheets["sheet-1"]?.cellData?.[0]?.[0];
    expect(cell?.s).toEqual({ bl: 1, n: { pattern: "#,##0" } });

    // Read side: Univer `s` -> model `c` so the style survives.
    const back = univerToModel(data);
    expect(back.sheets[0].rows[0][0].c).toEqual({ bold: true, numFmt: "#,##0" });
  });
});
