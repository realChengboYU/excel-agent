import { applyAgentActions, applyAgentActions as apply, getFreeze } from "./workbookModel";
import type { WorkbookModel } from "./workbookModel";

const model = (): WorkbookModel => ({
  activeSheet: 0,
  sheets: [{ name: "Sheet1", rows: [
    [{ v: "Name" }, { v: "Age" }],
    [{ v: "Ada" }, { v: 36 }],
    [{ v: "Linus" }, { v: 55 }],
  ]}],
});

describe("applyAgentActions", () => {
  it("edit_cell sets a cell by sheet name + A1", () => {
    const m = model();
    const r = apply(m, [{ type: "edit_cell", sheet: "Sheet1", cell: "B2", value: 41 }]);
    expect(r.applied).toBe(1);
    expect(r.skipped).toBe(0);
    expect(m.sheets[0].rows[1][1].v).toBe(41);
  });
  it("edit to an unknown sheet/cell is skipped", () => {
    const m = model();
    const r = apply(m, [
      { type: "edit_cell", sheet: "Nope", cell: "A1", value: 1 },
      { type: "edit_cell", sheet: "Sheet1", cell: "Z99", value: 1 },
    ]);
    expect(r.skipped).toBe(2);
  });
  it("empty string and zero are applied, not skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "edit_cell", sheet: 0, cell: "B2", value: "" }]).applied).toBe(1);
    expect(m.sheets[0].rows[1][1].v).toBe("");
    expect(apply(m, [{ type: "edit_cell", sheet: 0, cell: "B2", value: 0 }]).applied).toBe(1);
    expect(m.sheets[0].rows[1][1].v).toBe(0);
  });
  it("applyAgentActions reports changedCells for edited cells", () => {
    const m = model();
    const r = apply(m, [{ type: "edit_cell", sheet: 0, cell: "B2", value: 41 }]);
    expect(Array.isArray(r.changedCells)).toBe(true);
    expect(r.changedCells).toContain("B2");
  });
  it("changedCells lists every cell whose value changed", () => {
    const m = model();
    apply(m, [{ type: "edit_cell", sheet: 0, cell: "A1", value: "Title" }]);
    const r = apply(m, [
      { type: "edit_cell", sheet: 0, cell: "A2", value: 1 },
      { type: "edit_cell", sheet: 0, cell: "B3", value: "x" },
    ]);
    expect(r.changedCells).toEqual(expect.arrayContaining(["A2", "B3"]));
    expect(r.changedCells).not.toContain("A1");
  });
  it("set_formula computes the value after applyAgentActions", () => {
    const m = model();
    apply(m, [{ type: "edit_cell", sheet: "Sheet1", cell: "B2", value: 4 }]);
    apply(m, [{ type: "set_formula", sheet: "Sheet1", cell: "B3", formula: "=B2*2" }]);
    expect(m.sheets[0].rows[2][1].v).toBe(8);
  });
  it("changedCells is empty when nothing changed", () => {
    const m = model();
    const r = apply(m, [{ type: "edit_cell", sheet: 0, cell: "B2", value: 36 }]);
    expect(r.changedCells).toEqual([]);
  });
  it("sheet freeze is preserved through applyAgentActions", () => {
    const m = model();
    m.sheets[0].freeze = { rows: 1, cols: 0 };
    apply(m, [{ type: "edit_cell", sheet: 0, cell: "A1", value: "x" }]);
    expect(m.sheets[0].freeze).toEqual({ rows: 1, cols: 0 });
  });
  it("a new sheet defaults to no freeze", () => {
    const m = model();
    apply(m, [{ type: "create_sheet", name: "New" }]);
    expect(m.sheets[1].freeze).toBeUndefined();
  });
  it("getFreeze defaults to {rows:0, cols:0} and reads a set value", () => {
    expect(getFreeze(undefined)).toEqual({ rows: 0, cols: 0 });
    const m = model();
    expect(getFreeze(m.sheets[0])).toEqual({ rows: 0, cols: 0 });
    m.sheets[0].freeze = { rows: 2, cols: 1 };
    expect(getFreeze(m.sheets[0])).toEqual({ rows: 2, cols: 1 });
  });
  it("add_row inserts a row after Excel row `at` (1-based)", () => {
    const m = model();
    const r = apply(m, [{ type: "add_row", sheet: 0, at: 2, values: ["Grace", 40] }]);
    expect(r.applied).toBe(1);
    // Excel row 2 is array index 1 (Ada); the new row lands at array index 2.
    expect(m.sheets[0].rows[2].map((c) => c.v)).toEqual(["Grace", 40]);
    expect(m.sheets[0].rows).toHaveLength(4);
  });
  it("delete_row removes the Excel row `row` (1-based)", () => {
    const m = model();
    // Excel row 2 = array index 1 (Ada) -> delete it, header stays at index 0.
    apply(m, [{ type: "delete_row", sheet: 0, row: 2 }]);
    expect(m.sheets[0].rows).toHaveLength(2);
    expect(m.sheets[0].rows[0][0].v).toBe("Name");
  });
  it("sort_range sorts rows in a range by a column (A1)", () => {
    const m = model();
    apply(m, [{ type: "sort_range", sheet: 0, range: "A2:B3", column: "B", direction: "desc" }]);
    expect(m.sheets[0].rows[1][1].v).toBe(55); // Linus first (age desc)
  });
  it("filter records a non-destructive column filter on the sheet", () => {
    const m = model();
    apply(m, [{ type: "filter", sheet: 0, range: "A1:B3", column: "B", value: 36 }]);
    expect(m.sheets[0].filter).toEqual({ column: "B", value: 36 });
    expect(m.sheets[0].rows).toHaveLength(3); // rows unchanged
  });
  it("applies a batch and reports applied/skipped, never throws", () => {
    const m = model();
    expect(() =>
      apply(m, [
        { type: "edit_cell", sheet: 0, cell: "A1", value: "X" },
        { type: "delete_row", sheet: 0, row: 99 },
      ])
    ).not.toThrow();
  });
  it("set_range writes a 2D block and expands rows/columns", () => {
    const m = model();
    const r = apply(m, [{ type: "set_range", sheet: 0, start: "B2", data: [[1, 2], [3, 4]] }]);
    expect(r.applied).toBe(1);
    expect(m.sheets[0].rows[1][1].v).toBe(1);
    expect(m.sheets[0].rows[1][2].v).toBe(2);
    expect(m.sheets[0].rows[2][1].v).toBe(3);
    expect(m.sheets[0].rows[2][2].v).toBe(4);
  });
  it("set_range with an invalid start is skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "set_range", sheet: 0, start: "nope", data: [[1]] }]).skipped).toBe(1);
  });
  it("clear_cells clears cell values in a range", () => {
    const m = model();
    apply(m, [{ type: "clear_cells", sheet: 0, range: "A1:B2" }]);
    expect(m.sheets[0].rows[0][0].v).toBe("");
    expect(m.sheets[0].rows[1][1].v).toBe("");
    expect(m.sheets[0].rows[2][0].v).toBe("Linus"); // untouched
  });
  it("clear_cells with an invalid range is skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "clear_cells", sheet: 0, range: "A" }]).skipped).toBe(1);
  });
  it("add_column inserts a column after the letter and fills values", () => {
    const m = model();
    const r = apply(m, [{ type: "add_column", sheet: 0, at: "A", values: ["H", 1, 2] }]);
    expect(r.applied).toBe(1);
    // Insert after A => new column B, header row gets "H", data rows get 1,2.
    expect(m.sheets[0].rows[0][1].v).toBe("H");
    expect(m.sheets[0].rows[1][1].v).toBe(1);
    expect(m.sheets[0].rows[2][1].v).toBe(2);
  });
  it("add_column with a bad letter is skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "add_column", sheet: 0, at: "1", values: [] }]).skipped).toBe(1);
  });
  it("delete_column removes a column by letter", () => {
    const m = model();
    apply(m, [{ type: "delete_column", sheet: 0, col: "B" }]);
    // After deleting B, rows[1] used to be [Ada, 36] -> [Ada].
    expect(m.sheets[0].rows[1][0].v).toBe("Ada");
    expect(m.sheets[0].rows[1]).toHaveLength(1);
  });
  it("delete_column with a bad letter is skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "delete_column", sheet: 0, col: "1" }]).skipped).toBe(1);
  });
  it("format_cells applies format props to a range", () => {
    const m = model();
    const r = apply(m, [{ type: "format_cells", sheet: 0, range: "A1:B2", format: { bold: true } }]);
    expect(r.applied).toBe(1);
    expect(m.sheets[0].rows[0][0].c?.bold).toBe(true);
    expect(m.sheets[0].rows[1][1].c?.bold).toBe(true);
    expect(m.sheets[0].rows[2][0].c?.bold).toBeUndefined();
  });
  it("format_cells with an invalid range is skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "format_cells", sheet: 0, range: "A", format: {} }]).skipped).toBe(1);
  });
  it("set_formula sets the cell formula", () => {
    const m = model();
    const r = apply(m, [{ type: "set_formula", sheet: 0, cell: "C1", formula: "SUM(A1:B1)" }]);
    expect(r.applied).toBe(1);
    expect(m.sheets[0].rows[0][2].f).toBe("SUM(A1:B1)");
  });
  it("set_formula to an invalid cell is skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "set_formula", sheet: 0, cell: "1A", formula: "x" }]).skipped).toBe(1);
  });

  it("create_sheet appends a new sheet and does not switch active", () => {
    const m = model();
    const r = apply(m, [{ type: "create_sheet", name: "New" }]);
    expect(r.applied).toBe(1);
    expect(m.sheets).toHaveLength(2);
    expect(m.sheets[1].name).toBe("New");
    expect(m.activeSheet).toBe(0);
  });
  it("create_sheet with a blank name is skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "create_sheet", name: "   " }]).skipped).toBe(1);
  });
  it("activate_sheet switches the active sheet", () => {
    const m = model();
    apply(m, [{ type: "create_sheet", name: "New" }]);
    expect(apply(m, [{ type: "activate_sheet", sheet: "New" }]).applied).toBe(1);
    expect(m.activeSheet).toBe(1);
  });
  it("activate_sheet with an unknown sheet is skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "activate_sheet", sheet: "Nope" }]).skipped).toBe(1);
  });
  it("rename_sheet renames a sheet", () => {
    const m = model();
    expect(apply(m, [{ type: "rename_sheet", sheet: 0, name: "Renamed" }]).applied).toBe(1);
    expect(m.sheets[0].name).toBe("Renamed");
  });
  it("rename_sheet refuses a name that already exists", () => {
    const m = model();
    apply(m, [{ type: "create_sheet", name: "New" }]);
    expect(apply(m, [{ type: "rename_sheet", sheet: 0, name: "New" }]).skipped).toBe(1);
    expect(m.sheets[0].name).toBe("Sheet1");
  });
  it("duplicate_sheet duplicates a sheet with an optional new name", () => {
    const m = model();
    const r = apply(m, [{ type: "duplicate_sheet", sheet: 0, newName: "Copy" }]);
    expect(r.applied).toBe(1);
    expect(m.sheets).toHaveLength(2);
    expect(m.sheets[1].name).toBe("Copy");
    expect(m.sheets[1].rows).toEqual(m.sheets[0].rows);
  });
  it("delete_sheet removes a sheet", () => {
    const m = model();
    apply(m, [{ type: "create_sheet", name: "New" }]);
    expect(m.sheets).toHaveLength(2);
    expect(apply(m, [{ type: "delete_sheet", sheet: "New" }]).applied).toBe(1);
    expect(m.sheets).toHaveLength(1);
    expect(m.sheets[0].name).toBe("Sheet1");
  });
  it("delete_sheet refuses to delete the last sheet", () => {
    const m = model();
    expect(apply(m, [{ type: "delete_sheet", sheet: 0 }]).skipped).toBe(1);
  });
  it("clear_cells and format_cells accept a single-cell range (A1)", () => {
    const m = model();
    expect(apply(m, [{ type: "clear_cells", sheet: 0, range: "B2" }]).applied).toBe(1);
    expect(m.sheets[0].rows[1][1].v).toBe("");
    expect(apply(m, [{ type: "format_cells", sheet: 0, range: "A1", format: { bold: true } }]).applied).toBe(1);
    expect(m.sheets[0].rows[0][0].c?.bold).toBe(true);
  });

  it("delete_sheet fixes activeSheet when the active sheet is removed", () => {
    const m = model();
    apply(m, [{ type: "create_sheet", name: "New" }]);
    apply(m, [{ type: "activate_sheet", sheet: "New" }]);
    expect(m.activeSheet).toBe(1);
    apply(m, [{ type: "delete_sheet", sheet: "New" }]);
    expect(m.sheets).toHaveLength(1);
    expect(m.activeSheet).toBe(0);
  });

  it("create_sheet refuses a duplicate name", () => {
    const m = model();
    apply(m, [{ type: "create_sheet", name: "New" }]);
    expect(apply(m, [{ type: "create_sheet", name: "New" }]).skipped).toBe(1);
    expect(m.sheets).toHaveLength(2);
  });
  it("duplicate_sheet refuses a newName that collides", () => {
    const m = model();
    apply(m, [{ type: "create_sheet", name: "New" }]);
    expect(apply(m, [{ type: "duplicate_sheet", sheet: 0, newName: "New" }]).skipped).toBe(1);
    expect(m.sheets).toHaveLength(2);
  });
  it("duplicate_sheet dedupes the default 副本 name", () => {
    const m = model();
    apply(m, [{ type: "duplicate_sheet", sheet: 0 }]);
    expect(m.sheets).toHaveLength(2);
    expect(m.sheets[1].name).toBe("Sheet1 副本");
    const r = apply(m, [{ type: "duplicate_sheet", sheet: 0 }]);
    expect(r.applied).toBe(1);
    expect(m.sheets[2].name).toBe("Sheet1 副本 2");
  });

  it("delete_column remaps merges and shifts columnWidths", () => {
    const m: WorkbookModel = {
      activeSheet: 0,
      sheets: [{ name: "S", rows: [[{ v: "A" }, { v: "B" }, { v: "C" }]], merges: ["B1:C1"], columnWidths: { 0: 10, 1: 20, 2: 30 } }],
    };
    apply(m, [{ type: "delete_column", sheet: 0, col: "A" }]);
    expect(m.sheets[0].merges).toEqual(["A1:B1"]);
    expect(m.sheets[0].columnWidths).toEqual({ 0: 20, 1: 30 });
  });
  it("add_column remaps merges and shifts columnWidths", () => {
    const m: WorkbookModel = {
      activeSheet: 0,
      sheets: [{ name: "S", rows: [[{ v: "A" }, { v: "B" }]], merges: ["A1:B1"], columnWidths: { 0: 10, 1: 20 } }],
    };
    apply(m, [{ type: "add_column", sheet: 0, at: "A", values: [] }]);
    expect(m.sheets[0].merges).toEqual(["A1:C1"]);
    expect(m.sheets[0].columnWidths).toEqual({ 0: 10, 2: 20 });
  });
  it("never throws and skips malformed actions", () => {
    const m = model();
    type A = Parameters<typeof apply>[1][number];
    const r = apply(m, [
      { type: "edit_cell" } as unknown as A,
      { type: "edit_cell", sheet: "Sheet1" } as unknown as A,
      { type: "set_range", start: "X9", data: [[1]] } as unknown as A,
      { type: "filter", range: "A1:B2", value: 5 } as unknown as A,
    ]);
    expect(r.applied).toBeGreaterThanOrEqual(0);
    expect(r.skipped).toBeGreaterThan(0);
    expect(m.sheets[0].rows[0][0].v).toBe("Name");
  });
});
