import { sheetJSToModel, modelToSheetJS, buildValidationReport, exportCsv } from "./fileIo";
import * as XLSX from "xlsx";
import type { WorkbookModel } from "./workbookModel";

const sampleWorkbook = () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["Name", "Age"],
    ["Ada", 36],
    ["Linus", 55],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Data");
  return wb;
};

describe("fileIo", () => {
  it("sheetJSToModel reads a workbook into a WorkbookModel", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    expect(model.sheets[0].name).toBe("Data");
    expect(model.sheets[0].rows[0][0].v).toBe("Name");
    expect(model.sheets[0].rows[1][1].v).toBe(36);
  });
  it("modelToSheetJS round-trips values", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    const wb = modelToSheetJS(model);
    const ws = wb.Sheets[wb.SheetNames[0]];
    expect(ws["B2"].v).toBe(36);
  });
  it("exportCsv renders a sheet with header + rows, comma-separated", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    const csv = exportCsv(model, "Data");
    expect(csv.split("\n")[0]).toBe("Name,Age");
    expect(csv.split("\n")[1]).toBe("Ada,36");
  });
  it("buildValidationReport reports a row-count mismatch", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    model.sheets[0].rows.push([{ v: "extra" }, { v: 1 }]);
    const report = buildValidationReport(sampleWorkbook(), model);
    expect(report.sheetNamesMatch).toBe(true);
    expect(report.perSheet[0].rows).toBe(3);
    expect(report.perSheet[0].mismatches.length).toBeGreaterThan(0);
  });
  it("buildValidationReport catches a changed cell value", () => {
    const { model } = sheetJSToModel(sampleWorkbook());
    model.sheets[0].rows[1][1] = { v: 99 };
    const report = buildValidationReport(sampleWorkbook(), model);
    expect(report.perSheet[0].mismatches.some((m) => m.cell === "B2")).toBe(true);
  });
});
