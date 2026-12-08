import { newCollection, switchWorkbook, addWorkbook, applyToActive } from "./workbooks";
import type { WorkbookModel } from "./workbookModel";

const wb0 = (): WorkbookModel => ({
  activeSheet: 0,
  sheets: [{ name: "A", rows: [[{ v: "x" }]] }],
});
const wb1 = (): WorkbookModel => ({
  activeSheet: 0,
  sheets: [{ name: "B", rows: [[{ v: "y" }]] }],
});

describe("WorkbookCollection", () => {
  it("newCollection starts with one active workbook", () => {
    const c = newCollection(wb0());
    expect(c.workbooks).toHaveLength(1);
    expect(c.active).toBe(0);
  });
  it("switchWorkbook changes the active index and rejects out-of-range", () => {
    const c = addWorkbook(newCollection(wb0()), wb1());
    expect(switchWorkbook(c, 1).active).toBe(1);
    expect(switchWorkbook(c, 5).active).toBe(0);
  });
  it("addWorkbook appends a workbook", () => {
    const c = addWorkbook(newCollection(wb0()), wb1());
    expect(c.workbooks).toHaveLength(2);
  });
  it("applyToActive only mutates the active workbook", () => {
    const c = addWorkbook(newCollection(wb0()), wb1());
    const sw = switchWorkbook(c, 1);
    const out = applyToActive(sw, [{ type: "edit_cell", sheet: "B", cell: "A1", value: "edited" }]);
    expect(out.applied).toBe(1);
    // The active workbook (index 1) got the edit.
    expect(out.collection.workbooks[1].sheets[0].rows[0][0].v).toBe("edited");
    // The other workbook (index 0) is untouched.
    expect(out.collection.workbooks[0].sheets[0].rows[0][0].v).toBe("x");
  });
  it("applyToActive does not mutate the original workbook object", () => {
    const original = wb0();
    const c = newCollection(original);
    applyToActive(c, [{ type: "edit_cell", sheet: "A", cell: "A1", value: "zzz" }]);
    expect(original.sheets[0].rows[0][0].v).toBe("x");
  });
});
