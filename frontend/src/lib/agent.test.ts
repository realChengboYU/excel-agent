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
    expect(normalizeAgentAction("copy_range", { sheet: "Sheet1", cell: "A1" })).toBeNull();
  });

  it("maps set_range args to a set_range AgentAction", () => {
    expect(normalizeAgentAction("set_range", { sheet: 0, start: "A2", data: [[1, 2], [3, 4]] })).toEqual({
      type: "set_range",
      sheet: 0,
      start: "A2",
      data: [[1, 2], [3, 4]],
    });
  });

  it("maps clear_cells args", () => {
    expect(normalizeAgentAction("clear_cells", { sheet: "S", range: "A1:B2" })).toEqual({
      type: "clear_cells",
      sheet: "S",
      range: "A1:B2",
    });
  });

  it("maps add_column args (with values)", () => {
    expect(normalizeAgentAction("add_column", { sheet: 0, at: "C", values: [1, 2] })).toEqual({
      type: "add_column",
      sheet: 0,
      at: "C",
      values: [1, 2],
    });
  });

  it("maps delete_column args", () => {
    expect(normalizeAgentAction("delete_column", { sheet: "S", col: "B" })).toEqual({
      type: "delete_column",
      sheet: "S",
      col: "B",
    });
  });

  it("maps format_cells args", () => {
    expect(normalizeAgentAction("format_cells", { sheet: 0, range: "A1:B2", format: { bold: true } })).toEqual({
      type: "format_cells",
      sheet: 0,
      range: "A1:B2",
      format: { bold: true },
    });
  });

  it("maps set_formula args", () => {
    expect(normalizeAgentAction("set_formula", { sheet: 0, cell: "C1", formula: "SUM(A1:B1)" })).toEqual({
      type: "set_formula",
      sheet: 0,
      cell: "C1",
      formula: "SUM(A1:B1)",
    });
  });

  it("maps create_sheet args", () => {
    expect(normalizeAgentAction("create_sheet", { name: "New" })).toEqual({ type: "create_sheet", name: "New" });
  });

  it("maps activate_sheet args", () => {
    expect(normalizeAgentAction("activate_sheet", { sheet: 0 })).toEqual({ type: "activate_sheet", sheet: 0 });
  });

  it("maps rename_sheet args", () => {
    expect(normalizeAgentAction("rename_sheet", { sheet: "S", name: "Renamed" })).toEqual({
      type: "rename_sheet",
      sheet: "S",
      name: "Renamed",
    });
  });

  it("maps duplicate_sheet args", () => {
    expect(normalizeAgentAction("duplicate_sheet", { sheet: 0, new_name: "Copy" })).toEqual({
      type: "duplicate_sheet",
      sheet: 0,
      newName: "Copy",
    });
  });

  it("maps delete_sheet args", () => {
    expect(normalizeAgentAction("delete_sheet", { sheet: "S" })).toEqual({ type: "delete_sheet", sheet: "S" });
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

  it("includes active_sheet and a rows 2D array for data reads", () => {
    const model: WorkbookModel = {
      activeSheet: 1,
      sheets: [
        { name: "S0", rows: [[{ v: "A" }, { v: "B" }], [{ v: 1 }, { v: 2 }]] },
        { name: "S1", rows: [[{ v: "X" }]] },
      ],
    };
    const snap = buildAgentSnapshot(model);
    expect(snap.active_sheet).toBe(1);
    expect(snap.sheets[0].rows).toEqual([["A", "B"], [1, 2]]);
  });

  it("caps snapshot rows at 200", () => {
    const rows = [];
    for (let i = 0; i < 250; i++) rows.push([{ v: i }]);
    const model: WorkbookModel = { activeSheet: 0, sheets: [{ name: "S", rows }] };
    const snap = buildAgentSnapshot(model);
    expect(snap.sheets[0].rows).toHaveLength(200);
  });
});
