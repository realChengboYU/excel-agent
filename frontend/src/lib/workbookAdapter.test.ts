import { modelToUniver, univerToModel, modelToExcelJS, excelJSToModel } from "./workbookAdapter";
import type { WorkbookModel } from "./workbookModel";
import ExcelJS from "exceljs";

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

  it("round-trips a full CellStyle (bold/italic/numFmt/color/fill/align/valign/border) through Univer", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Full",
          rows: [
            [
              {
                v: "styled",
                c: {
                  bold: true,
                  italic: true,
                  numFmt: "#,##0.00",
                  color: "#FF0000",
                  fill: "#FFFF00",
                  align: "center",
                  valign: "middle",
                  border: { top: true, bottom: true, left: true, right: true },
                },
              },
            ],
          ],
        },
      ],
    };

    // Write side: model `c` -> Univer `s` (full style set).
    const data = modelToUniver(model);
    const cell = data.sheets["sheet-1"]?.cellData?.[0]?.[0];
    expect(cell?.s).toEqual({
      bl: 1,
      it: 1,
      n: { pattern: "#,##0.00" },
      cl: { rgb: "#FF0000" },
      bg: { rgb: "#FFFF00" },
      ht: 2,
      vt: 2,
      bd: {
        t: { s: 1, cl: { rgb: "#000000" } },
        b: { s: 1, cl: { rgb: "#000000" } },
        l: { s: 1, cl: { rgb: "#000000" } },
        r: { s: 1, cl: { rgb: "#000000" } },
      },
    });

    // Read side: Univer `s` -> model `c` so the full style survives.
    const back = univerToModel(data);
    expect(back.sheets[0].rows[0][0].c).toEqual({
      bold: true,
      italic: true,
      numFmt: "#,##0.00",
      color: "#FF0000",
      fill: "#FFFF00",
      align: "center",
      valign: "middle",
      border: { top: true, bottom: true, left: true, right: true },
    });
  });
});

describe("ExcelJS <-> WorkbookModel", () => {
  it("excelJSToModel reads number format and fill from worksheet cells", () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Data");
    const c = ws.getCell("A1");
    c.value = 12345.678;
    c.style = {
      numFmt: "#,##0.00",
      fill: { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } },
    };
    const { model } = excelJSToModel(wb);
    expect(model.sheets[0].rows[0][0].v).toBe(12345.678);
    expect(model.sheets[0].rows[0][0].c).toEqual({ numFmt: "#,##0.00", fill: "#FFFF00" });
  });

  it("model -> ExcelJS write -> read-back preserves the number format", async () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        { name: "S", rows: [[{ v: 12345.678, c: { numFmt: "#,##0.00" } }]] },
      ],
    };
    const wb = modelToExcelJS(model);
    const buf = await wb.xlsx.writeBuffer();
    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buf);
    const { model: back } = excelJSToModel(wb2);
    expect(back.sheets[0].rows[0][0].v).toBe(12345.678);
    expect(back.sheets[0].rows[0][0].c?.numFmt).toBe("#,##0.00");
  });

  it("model -> ExcelJS write -> read-back preserves a full CellStyle (bold/italic/numFmt/color/fill/align/valign/border)", async () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Full",
          rows: [
            [
              {
                v: 12345.678,
                c: {
                  bold: true,
                  italic: true,
                  numFmt: "#,##0.00",
                  color: "#FF0000",
                  fill: "#FFFF00",
                  align: "center",
                  valign: "middle",
                  border: { top: true, bottom: true, left: true, right: true },
                },
              },
            ],
          ],
        },
      ],
    };

    const wb = modelToExcelJS(model);
    const buf = await wb.xlsx.writeBuffer();
    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buf);

    const { model: back } = excelJSToModel(wb2);
    const cell = back.sheets[0].rows[0][0];
    expect(cell.v).toBe(12345.678);
    expect(cell.c).toEqual({
      bold: true,
      italic: true,
      numFmt: "#,##0.00",
      color: "#FF0000",
      fill: "#FFFF00",
      align: "center",
      valign: "middle",
      border: { top: true, bottom: true, left: true, right: true },
    });
  });

  it("model -> ExcelJS write -> read-back preserves values and formulas", async () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Data",
          rows: [
            [{ v: "Name" }, { v: "Age" }],
            [{ v: 10, f: "=B1+1" }, { v: 36 }],
          ],
        },
      ],
    };

    const wb = modelToExcelJS(model);
    const buf = await wb.xlsx.writeBuffer();
    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buf);

    const { model: back } = excelJSToModel(wb2);
    const sheet = back.sheets[0];
    expect(sheet.rows[0][0].v).toBe("Name");
    expect(sheet.rows[0][1].v).toBe("Age");
    expect(sheet.rows[1][0].f).toBe("=B1+1");
    expect(sheet.rows[1][0].v).toBe(10); // cached result survives
    expect(sheet.rows[1][1].v).toBe(36);
  });
});
