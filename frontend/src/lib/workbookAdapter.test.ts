import {
  modelToUniver,
  univerToModel,
  modelToExcelJS,
  excelJSToModel,
  unwrapExcelValue,
  readSheetValues,
  charWidthToPx,
  rowHeightToPx,
  pxToCharWidth,
  pxToRowHeight,
} from "./workbookAdapter";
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
                  color: { argb: "FFFF0000" },
                  fill: { argb: "FFFFFF00" },
                  align: "center",
                  valign: "middle",
                  border: {
                    top: { style: "thin", color: { argb: "FF000000" } },
                    bottom: { style: "thin", color: { argb: "FF000000" } },
                    left: { style: "thin", color: { argb: "FF000000" } },
                    right: { style: "thin", color: { argb: "FF000000" } },
                  },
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
      color: { argb: "FFFF0000" },
      fill: { argb: "FFFFFF00" },
      align: "center",
      valign: "middle",
      border: {
        top: { style: "thin", color: { argb: "FF000000" } },
        bottom: { style: "thin", color: { argb: "FF000000" } },
        left: { style: "thin", color: { argb: "FF000000" } },
        right: { style: "thin", color: { argb: "FF000000" } },
      },
    });
  });

  it("round-trips theme colors + wrap through Univer (cl/bg th, tb wrap)", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Theme",
          rows: [[{ v: "x", c: { fill: { theme: 4, tint: 0.7999 }, color: { theme: 1 }, wrapText: true } }]],
        },
      ],
    };
    const cell = modelToUniver(model).sheets["sheet-1"]?.cellData?.[0]?.[0];
    // Theme colors are carried as Univer `th`, not flattened to rgb; wrap -> tb WRAP.
    expect(cell?.s).toEqual({ cl: { th: 1 }, bg: { th: 4 }, tb: 3 });
    const back = univerToModel(modelToUniver(model));
    // Univer has no tint; the theme color comes back (tint is an ExcelJS-only facet).
    expect(back.sheets[0].rows[0][0].c).toEqual({ fill: { theme: 4 }, color: { theme: 1 }, wrapText: true });
  });

  it("round-trips merges through Univer (mergeData -> model.merges)", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [{ name: "M", rows: [[{ v: "title" }], [{ v: null }], [{ v: null }]], merges: ["A1:C1"] }],
    };
    const data = modelToUniver(model);
    expect(data.sheets["sheet-1"]?.mergeData).toEqual([
      { startRow: 0, startColumn: 0, endRow: 1, endColumn: 3 },
    ]);
    const back = univerToModel(data);
    expect(back.sheets[0].merges).toEqual(["A1:C1"]);
  });

  it("modelToUniver emits the merged value only at the master cell (Task 12)", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "M",
          rows: [[{ v: "标题" }, { v: null }, { v: null }]],
          merges: ["A1:C1"],
        },
      ],
    };
    const data = modelToUniver(model);
    const sheet = data.sheets["sheet-1"];
    expect(sheet?.mergeData).toEqual([{ startRow: 0, startColumn: 0, endRow: 1, endColumn: 3 }]);
    // The value appears only at the master (A1); B1/C1 have no cell data.
    expect(sheet?.cellData?.[0]?.[0]?.v).toBe("标题");
    expect(sheet?.cellData?.[0]?.[1]).toBeUndefined();
    expect(sheet?.cellData?.[0]?.[2]).toBeUndefined();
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
    const cell = model.sheets[0].rows[0][0];
    expect(cell.v).toBe(12345.678);
    expect(cell.c?.numFmt).toBe("#,##0.00");
    expect(cell.c?.fill).toEqual({ argb: "FFFFFF00" });
    expect(cell.c?.fillType).toBe("pattern");
    expect(cell.c?.fillPattern).toBe("solid");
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

  it("model -> ExcelJS write -> read-back preserves borders (style+color) and theme fill", async () => {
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
                  fill: { theme: 4, tint: 0.7999 },
                  color: { indexed: 8 },
                  border: {
                    top: { style: "mediumDashDot", color: { argb: "FF000000" } },
                    bottom: { style: "thin" },
                    left: { style: "medium", color: { argb: "FF00FF00" } },
                    right: { style: "thin" },
                  },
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
    const c = back.sheets[0].rows[0][0].c;
    // theme+tint fill round-trips; indexed font color round-trips; border styles + colors round-trip.
    expect(c?.fill).toEqual({ theme: 4, tint: 0.7999 });
    expect(c?.fillType).toBe("pattern");
    expect(c?.fillPattern).toBe("solid");
    expect(c?.color).toEqual({ indexed: 8 });
    expect(c?.border?.top).toEqual({ style: "mediumDashDot", color: { argb: "FF000000" } });
    expect(c?.border?.bottom).toEqual({ style: "thin" });
    expect(c?.border?.left).toEqual({ style: "medium", color: { argb: "FF00FF00" } });
    expect(c?.border?.right).toEqual({ style: "thin" });
  });

  it("model -> ExcelJS write -> read-back preserves wrapText/readingOrder and font family/size", async () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Wrap",
          rows: [
            [
              {
                v: "wrap me long",
                c: { wrapText: true, readingOrder: "ltr", fontFamily: "微软雅黑", fontSize: 11, align: "center", valign: "middle", underline: true, strike: true },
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
    const c = back.sheets[0].rows[0][0].c;
    expect(c?.wrapText).toBe(true);
    expect(c?.readingOrder).toBe("ltr");
    expect(c?.fontFamily).toBe("微软雅黑");
    expect(c?.fontSize).toBe(11);
    expect(c?.align).toBe("center");
    expect(c?.valign).toBe("middle");
    expect(c?.underline).toBe(true);
    expect(c?.strike).toBe(true);
  });

  it("model -> ExcelJS write -> read-back preserves numFmt \"0%\"", async () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [{ name: "S", rows: [[{ v: 0.35, c: { numFmt: "0%" } }]] }],
    };
    const wb = modelToExcelJS(model);
    const buf = await wb.xlsx.writeBuffer();
    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buf);
    const { model: back } = excelJSToModel(wb2);
    expect(back.sheets[0].rows[0][0].v).toBe(0.35);
    expect(back.sheets[0].rows[0][0].c?.numFmt).toBe("0%");
  });

  it("merges round-trip through excelJSToModel / modelToExcelJS", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    ws.mergeCells("A1:C1");
    ws.getCell("A1").value = "merged";
    const { model } = excelJSToModel(wb);
    expect(model.sheets[0].merges).toEqual(["A1:C1"]);

    const wb2 = modelToExcelJS(model);
    const buf = await wb2.xlsx.writeBuffer();
    const wb3 = new ExcelJS.Workbook();
    await wb3.xlsx.load(buf);
    const { model: back } = excelJSToModel(wb3);
    expect(back.sheets[0].merges).toEqual(["A1:C1"]);
  });

  it("dedupes merged-cell values so only the master holds the value (Task 12)", () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    // A horizontal merge: ExcelJS returns the master's value for EVERY cell in
    // the range, so A1/C1 would otherwise all carry "标题".
    ws.mergeCells("A1:C1");
    ws.getCell("A1").value = "标题";
    const { model } = excelJSToModel(wb);
    const sheet = model.sheets[0];
    expect(sheet.merges).toEqual(["A1:C1"]);
    expect(sheet.rows[0][0].v).toBe("标题");
    expect(sheet.rows[0][1].v).toBeNull();
    expect(sheet.rows[0][2].v).toBeNull();
  });

  it("readSheetValues dedupes merged non-master cells (keeps validation report clean)", () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("S");
    ws.mergeCells("A1:B1");
    ws.getCell("A1").value = "title";
    const values = readSheetValues(ws);
    expect(values[0][0]).toBe("title");
    expect(values[0][1]).toBeNull();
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

describe("unwrapExcelValue (Task 11: no [object Object])", () => {
  it("returns primitives and Dates as-is and null/undefined as null", () => {
    expect(unwrapExcelValue(null)).toBeNull();
    expect(unwrapExcelValue(undefined)).toBeNull();
    expect(unwrapExcelValue("hello")).toBe("hello");
    expect(unwrapExcelValue(42)).toBe(42);
    expect(unwrapExcelValue(true)).toBe(true);
    const d = new Date("2024-01-15");
    expect(unwrapExcelValue(d)).toBe(d);
  });

  it("joins richText runs into a single string", () => {
    expect(
      unwrapExcelValue({ richText: [{ text: "a", font: { bold: true } }, { text: "b" }] })
    ).toBe("ab");
    expect(unwrapExcelValue({ richText: [] })).toBe("");
  });

  it("unwraps hyperlink / text wrappers, errors and formula results", () => {
    expect(unwrapExcelValue({ text: "link", hyperlink: "https://x" })).toBe("link");
    expect(unwrapExcelValue({ text: "plain", value: 1 })).toBe("plain");
    expect(unwrapExcelValue({ error: "#DIV/0!" })).toBe("#DIV/0!");
    expect(unwrapExcelValue({ formula: "A1+B1", result: 7 })).toBe(7);
    expect(unwrapExcelValue({ formula: "A1+B1", result: null })).toBeNull();
  });

  it("returns unknown object shapes as-is (fallback)", () => {
    const raw = { foo: "bar" };
    expect(unwrapExcelValue(raw)).toBe(raw);
  });
});

describe("Task 11: rich-text/hyperlink cells import as strings, not objects", () => {
  it("imports rich-text and hyperlink cells into primitive string values", () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Rich");
    ws.getCell("A1").value = { richText: [{ text: "标题", font: { bold: true } }, { text: " 说明" }] };
    ws.getCell("A2").value = { text: "点我", hyperlink: "https://example.com" };
    ws.getCell("A3").value = { error: "#REF!" };
    ws.getCell("A4").value = { formula: "SUM(1,2)", result: 3 };

    const { model } = excelJSToModel(wb);
    const sheet = model.sheets[0];
    expect(sheet.rows[0][0].v).toBe("标题 说明");
    expect(sheet.rows[1][0].v).toBe("点我");
    expect(sheet.rows[2][0].v).toBe("#REF!");
    // A4 is a formula cell: `v` is the unwrapped cached result, `f` the formula.
    expect(sheet.rows[3][0].v).toBe(3);
    expect(sheet.rows[3][0].f).toBe("=SUM(1,2)");
  });

  it("never stores a non-primitive cell value (regression guard for [object Object])", () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Mixed");
    ws.getCell("A1").value = { richText: [{ text: "a" }, { text: "b" }] };
    ws.getCell("B1").value = { text: "link", hyperlink: "https://x" };
    ws.getCell("C1").value = 5;
    ws.getCell("A2").value = { error: "#N/A" };
    ws.getCell("B2").value = { formula: "1+1", result: 2 };

    const { model } = excelJSToModel(wb);
    for (const row of model.sheets[0].rows) {
      for (const cell of row) {
        if (cell.v == null) continue;
        const t = typeof cell.v;
        // No non-primitive objects (Dates are allowed).
        expect(["string", "number", "boolean"]).toContain(t);
      }
    }
  });
});

describe("Task 11: column widths / row heights round-trip", () => {
  it("reads non-default column widths and row heights into the model", () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Layout");
    ws.getColumn(3).width = 42.375; // 0-based col index 2 ("C")
    ws.getColumn(4).width = 55.5; // 0-based col index 3 ("D")
    ws.getRow(2).height = 30; // 0-based row index 1
    ws.getRow(3).height = 45;
    ws.getCell("A1").value = "x"; // give it content so the grid isn't empty

    const { model } = excelJSToModel(wb);
    const sheet = model.sheets[0];
    expect(sheet.columnWidths?.[2]).toBeCloseTo(42.375, 5);
    expect(sheet.columnWidths?.[3]).toBeCloseTo(55.5, 5);
    expect(sheet.rowHeights?.[1]).toBeCloseTo(30, 5);
    expect(sheet.rowHeights?.[2]).toBeCloseTo(45, 5);
    expect(sheet.defaultColumnWidth).toBe(9);
  });

  it("model -> ExcelJS write -> read-back round-trips widths and heights", async () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Layout",
          rows: [
            [{ v: "a" }, { v: "b" }, { v: "c" }],
            [{ v: 1 }, { v: 2 }, { v: 3 }],
          ],
          defaultColumnWidth: 9,
          defaultRowHeight: 15,
          columnWidths: { 2: 42.375, 3: 55.5 },
          rowHeights: { 1: 30, 2: 45 },
        },
      ],
    };

    const wb = modelToExcelJS(model);
    const buf = await wb.xlsx.writeBuffer();
    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buf);

    const { model: back } = excelJSToModel(wb2);
    const sheet = back.sheets[0];
    expect(sheet.columnWidths?.[2]).toBeCloseTo(42.375, 5);
    expect(sheet.columnWidths?.[3]).toBeCloseTo(55.5, 5);
    expect(sheet.rowHeights?.[1]).toBeCloseTo(30, 5);
    expect(sheet.rowHeights?.[2]).toBeCloseTo(45, 5);
    expect(sheet.defaultColumnWidth).toBe(9);
    expect(sheet.defaultRowHeight).toBe(15);
  });

  it("round-trips columnData / rowData / defaults through Univer in px (Task 12b)", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "U",
          rows: [[{ v: "x" }]],
          defaultColumnWidth: 9,
          defaultRowHeight: 16,
          columnWidths: { 2: 42.375, 3: 55.5 },
          rowHeights: { 1: 30 },
        },
      ],
    };

    const data = modelToUniver(model);
    const sheet = data.sheets["sheet-1"];
    // Univer receives pixels (8.43 chars -> 64 px, 15pt -> 20px).
    expect(sheet?.columnData).toEqual({ 2: { w: charWidthToPx(42.375) }, 3: { w: charWidthToPx(55.5) } });
    expect(sheet?.rowData).toEqual({ 1: { h: rowHeightToPx(30) } });
    expect(sheet?.defaultColumnWidth).toBe(charWidthToPx(9));
    expect(sheet?.defaultRowHeight).toBe(rowHeightToPx(16));

    // Round-trip back into a model in NATIVE units (chars/pt). Width round-trips
    // are approximate (px integer rounding); heights round-trip exactly.
    const back = univerToModel(data);
    expect(back.sheets[0].columnWidths?.[2]).toBeCloseTo(pxToCharWidth(charWidthToPx(42.375)), 6);
    expect(back.sheets[0].columnWidths?.[3]).toBeCloseTo(pxToCharWidth(charWidthToPx(55.5)), 6);
    expect(back.sheets[0].columnWidths?.[2]).toBeCloseTo(42.375, 0); // ≈ original (within 0.5)
    expect(back.sheets[0].columnWidths?.[3]).toBeCloseTo(55.5, 0);
    expect(back.sheets[0].rowHeights?.[1]).toBeCloseTo(30, 6);
    expect(back.sheets[0].defaultColumnWidth).toBeCloseTo(9, 6);
    expect(back.sheets[0].defaultRowHeight).toBeCloseTo(pxToRowHeight(rowHeightToPx(16)), 6);
  });
});

describe("Task 12b: ExcelJS <-> Univer unit conversion helpers", () => {
  it("charWidthToPx / rowHeightToPx map Excel defaults to px", () => {
    expect(charWidthToPx(8.43)).toBe(64); // Excel default 8.43 chars
    expect(rowHeightToPx(15)).toBe(20); // Excel default 15pt rows
  });

  it("pxToCharWidth / pxToRowHeight invert the forward conversion", () => {
    expect(pxToCharWidth(64)).toBeCloseTo(8.43, 1);
    expect(pxToRowHeight(20)).toBeCloseTo(15, 6);
  });

  it("modelToUniver emits column widths / row heights in px, univerToModel round-trips to native units", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Layout",
          rows: [[{ v: "a" }, { v: "b" }]],
          columnWidths: { 2: 42.375 },
          rowHeights: { 1: 30 },
        },
      ],
    };

    const data = modelToUniver(model);
    const sheet = data.sheets["sheet-1"];
    // 42.375 chars -> 302 px; 30pt -> 40 px.
    expect(sheet?.columnData?.[2]?.w).toBe(302);
    expect(sheet?.rowData?.[1]?.h).toBe(40);

    const back = univerToModel(data);
    expect(back.sheets[0].columnWidths?.[2]).toBeCloseTo(42.375, 0);
    expect(back.sheets[0].rowHeights?.[1]).toBeCloseTo(30, 6);
  });
});
