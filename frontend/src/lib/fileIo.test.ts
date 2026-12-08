import { excelJSToModel, modelToExcelJS, buildValidationReport, exportCsv, buildXlsxBuffer, loadWorkbook } from "./fileIo";
import ExcelJS from "exceljs";

function sampleWorkbook(): ExcelJS.Workbook {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Data");
  const rows = [
    ["Name", "Age"],
    ["Ada", 36],
    ["Linus", 55],
  ];
  rows.forEach((row, r) =>
    row.forEach((v, c) => {
      ws.getCell(r + 1, c + 1).value = v as never;
    })
  );
  return wb;
}

describe("fileIo", () => {
  it("excelJSToModel reads a workbook into a WorkbookModel", () => {
    const { model } = excelJSToModel(sampleWorkbook());
    expect(model.sheets[0].name).toBe("Data");
    expect(model.sheets[0].rows[0][0].v).toBe("Name");
    expect(model.sheets[0].rows[1][1].v).toBe(36);
  });
  it("modelToExcelJS round-trips values", async () => {
    const { model } = excelJSToModel(sampleWorkbook());
    const wb = modelToExcelJS(model);
    const ws = wb.getWorksheet("Data")!;
    expect(ws.getCell("B2").value).toBe(36);
  });
  it("exportCsv renders a sheet with header + rows, comma-separated", () => {
    const { model } = excelJSToModel(sampleWorkbook());
    const csv = exportCsv(model, "Data");
    expect(csv.split("\n")[0]).toBe("Name,Age");
    expect(csv.split("\n")[1]).toBe("Ada,36");
  });
  it("buildXlsxBuffer round-trips through loadWorkbook", async () => {
    const { model } = excelJSToModel(sampleWorkbook());
    const buf = await buildXlsxBuffer(model);
    const r = await loadWorkbook(buf);
    expect(r.model.sheets[0].name).toBe("Data");
    expect(r.model.sheets[0].rows[0][0].v).toBe("Name");
    expect(r.model.sheets[0].rows[1][1].v).toBe(36);
  });
  it("buildValidationReport reports a row-count mismatch", () => {
    const { model } = excelJSToModel(sampleWorkbook());
    model.sheets[0].rows.push([{ v: "extra" }, { v: 1 }]);
    const report = buildValidationReport(sampleWorkbook(), model);
    expect(report.sheetNamesMatch).toBe(true);
    expect(report.perSheet[0].rows).toBe(3);
    expect(report.perSheet[0].mismatches.length).toBeGreaterThan(0);
  });
  it("buildValidationReport catches a changed cell value", () => {
    const { model } = excelJSToModel(sampleWorkbook());
    model.sheets[0].rows[1][1] = { v: 99 };
    const report = buildValidationReport(sampleWorkbook(), model);
    expect(report.perSheet[0].mismatches.some((m) => m.cell === "B2")).toBe(true);
  });
});
