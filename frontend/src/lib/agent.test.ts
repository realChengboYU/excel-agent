import { buildAgentSnapshot, normalizeAgentAction } from "./agent";
import type { WorkbookModel } from "./workbookModel";

describe("normalizeAgentAction", () => {
  it("maps edit_cell args to an edit_cell AgentAction", () => {
    expect(
      normalizeAgentAction("edit_cell", { sheet: "Sheet1", cell: "B2", value: 41 })
    ).toEqual({ type: "edit_cell", sheet: "Sheet1", cell: "B2", value: 41 });
  });

  it("defaults sort_range direction to asc", () => {
    expect(normalizeAgentAction("sort_range", { sheet: 0, range: "A1:C3", column: "B" })).toEqual({
      type: "sort_range",
      sheet: 0,
      range: "A1:C3",
      column: "B",
      direction: "asc",
    });
  });

  it("returns null for an unknown tool name", () => {
    expect(normalizeAgentAction("delete_column", { sheet: "Sheet1", cell: "A1" })).toBeNull();
  });
});

describe("buildAgentSnapshot", () => {
  it("includes headers and caps sample rows per sheet", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [
        {
          name: "Sheet1",
          rows: [
            [{ v: "Name" }, { v: "Age" }],
            [{ v: "Ada" }, { v: 36 }],
            [{ v: "Linus" }, { v: 55 }],
            [{ v: "Grace" }, { v: 40 }],
            [{ v: "Margaret" }, { v: 33 }],
            [{ v: "Ken" }, { v: 28 }],
            [{ v: "Tom" }, { v: 61 }],
          ],
        },
      ],
    };
    const snap = buildAgentSnapshot(model);
    expect(snap.sheets).toHaveLength(1);
    expect(snap.sheets[0].name).toBe("Sheet1");
    expect(snap.sheets[0].header).toEqual(["Name", "Age"]);
    expect(snap.sheets[0].sample_rows).toHaveLength(5); // capped at SAMPLE_ROWS_CAP
    expect(snap.sheets[0].sample_rows[0]).toEqual(["Ada", 36]);
    expect(snap.sheets[0].total_rows).toBe(7);
  });

  it("handles a header-only sheet (no sample rows)", () => {
    const model: WorkbookModel = {
      activeSheet: 0,
      sheets: [{ name: "Sheet1", rows: [[{ v: "A" }, { v: "B" }]] }],
    };
    const snap = buildAgentSnapshot(model);
    expect(snap.sheets[0].header).toEqual(["A", "B"]);
    expect(snap.sheets[0].sample_rows).toEqual([]);
    expect(snap.sheets[0].total_rows).toBe(1);
  });
});
